/*
 * MDX: the page's half. The host reads each workbook's Data Model PivotTables and their named
 * sets, writes sets through Excel's object model, reads the cube's shape and the engine's
 * functions, and runs queries through the model's own connection (AddInSession.Mdx.cs); this keeps
 * them, the sets' drafts and the MDX queries, and the Explorer's and the tabs' actions.
 *
 * A set's tab edits its formula, which reaches the PivotTable when applied (Ctrl+S); a query's
 * tab holds MDX that runs (F5) and is kept by the page. Requests go over the Names channel with an
 * "mdx." prefix; the tabs are the item tabs with the "mdx" face, under the workbook's project.
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { MDX_FACE, isMdxFace, type DocumentId, type DocumentStore } from "../documents.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import { confirmDeleteSet } from "../names/nameDialogs.js";
import type { PowerQueryPreviewReply } from "../powerquery/pqStore.js";
import type { CodeBarItemInfo } from "../dax/daxbar.js";
import { analyzeMdx, type MdxCheckContext, type MdxCubeInfo } from "./mdxAnalysis.js";
import { formatMdx } from "./mdxFormat.js";
import { MDX_URI_SCHEME, markMdxRefusal, revalidateMdxModels, setMdxContextProvider, validateMdxModel } from "./mdxLanguage.js";
import {
  MdxStore,
  bracketed,
  isSetTab,
  setNameOf,
  setPlaceOf,
  setTabName,
  type MdxFunctionsReply,
  type MdxListReply,
  type MdxMutationReply,
  type MdxPivot,
  type MdxSchemaReply,
} from "./mdxStore.js";

export interface MdxEditorDeps {
  readonly bridge: EditorBridge;
  readonly documents: DocumentStore;
  readonly shell: () => Shell | undefined;
  readonly workspace: () => Workspace | undefined;
  readonly replaceText: (model: monaco.editor.ITextModel, text: string) => void;
  readonly prompt: (title: string, label: string, initial: string, confirm: string, submit: (value: string) => Promise<void>) => void;
  readonly reportDirty: () => void;
  readonly formatIndent: () => number;
}

export interface ExplorerMdxHandlers {
  openItem(project: string, fullName: string): void;
  newQuery(project: string): void;
  sectionContext(project: string, x: number, y: number): void;
  pivotContext(project: string, sheet: string, pivot: string, x: number, y: number): void;
  setContext(project: string, fullName: string, x: number, y: number): void;
  queryContext(project: string, name: string, x: number, y: number): void;
}

/** A set's name Excel takes, inside its brackets: not blank, no spaces at either end. */
const SET_NAME = /^[^\s](?:.*[^\s])?$/;

/** How long a cube read stays good before a refresh reads it again. */
const CUBE_STALE_MS = 30_000;

/**
 * When Excel answers busy (its Data Model engine starting or working: AddInSession.Mdx.cs), how
 * long to wait before asking again, and how many times in a row.
 */
const BUSY_RETRY_MS = 2_500;
const BUSY_RETRIES = 12;

export class MdxEditor {
  readonly store = new MdxStore();
  private refreshSeq = 0;
  private suppressEcho = false;
  private functionsAsked = false;
  private readonly cubeAsked = new Map<string, number>();
  private readonly cubeWaits = new Map<string, Promise<MdxCubeInfo | null>>();
  private busyRefreshes = 0;
  private busyTimer: ReturnType<typeof setTimeout> | null = null;
  private busyFunctions = 0;
  private readonly busyCubes = new Map<string, number>();

  constructor(private readonly deps: MdxEditorDeps) {
    setMdxContextProvider((model) => this.contextFor(model), (model, name) => this.setFormulaFor(model, name));
    this.store.onChanged(() => revalidateMdxModels());
  }

  private contextFor(model: monaco.editor.ITextModel): MdxCheckContext | null {
    if (model.uri.scheme !== MDX_URI_SCHEME) return null;
    const id = this.deps.documents.idOf(model);
    if (!id || !id.project) return null;
    const isSet = isSetTab(id.module);
    const place = isSet ? setPlaceOf(id.module) : null;
    const self = setNameOf(id.module).toLowerCase();
    return {
      cube: this.store.cubeOf(id.project),
      functions: this.store.functionMapOf(),
      kind: isSet ? "set" : "query",
      sets: place ? this.store.setNamesOn(id.project, place.sheet, place.pivot).filter((one) => one.toLowerCase() !== self) : [],
    };
  }

  /** A set's formula, for the hover of its name in another of its PivotTable's sets. */
  private setFormulaFor(model: monaco.editor.ITextModel, name: string): string | null {
    const id = this.deps.documents.idOf(model);
    const place = id ? setPlaceOf(id.module) : null;
    if (!id?.project || !place) return null;
    const fullName = setTabName(name, place.sheet, place.pivot);
    return this.store.findSet(id.project, fullName) || this.store.isNewSet(id.project, fullName)
      ? this.store.getEffective(this.store.canonicalProject(id.project), fullName)
      : null;
  }

  private request(args: Record<string, string>, body = ""): Promise<MdxMutationReply> {
    return this.deps.bridge.requestNames(args, body) as unknown as Promise<MdxMutationReply>;
  }

  private notify(text: string): void {
    this.deps.shell()?.notify(text);
  }

  private idOf(project: string, fullName: string): DocumentId {
    return { module: fullName, project, face: MDX_FACE };
  }

  private modelOf(project: string, fullName: string): monaco.editor.ITextModel | null {
    const model = this.deps.documents.get(fullName, this.store.canonicalProject(project), MDX_FACE);
    return model && !model.isDisposed() ? model : null;
  }

  private adopt(model: monaco.editor.ITextModel, text: string): void {
    if (model.getValue() === text) return;
    this.suppressEcho = true;
    try {
      this.deps.replaceText(model, text);
    } finally {
      this.suppressEcho = false;
    }
  }

  private syncCleanModels(): void {
    for (const wb of this.store.getWorkbooks()) {
      for (const set of wb.sets) {
        const model = this.modelOf(wb.display, set.fullName);
        if (model && !this.store.isDirty(wb.display, set.fullName)) this.adopt(model, set.formula);
      }
    }
  }

  /** Asks for the list again in a moment: Excel was busy. */
  private refreshLater(): void {
    if (this.busyTimer !== null || this.busyRefreshes >= BUSY_RETRIES) return;
    this.busyRefreshes++;
    this.busyTimer = setTimeout(() => {
      this.busyTimer = null;
      void this.refresh();
    }, BUSY_RETRY_MS);
  }

  private take(reply: MdxMutationReply | undefined): void {
    if (reply?.workbook?.busy) {
      this.refreshLater();
      return;
    }
    if (reply?.workbook) {
      this.store.replaceWorkbook(reply.workbook);
      this.syncCleanModels();
    }
  }

  async refresh(): Promise<void> {
    const seq = ++this.refreshSeq;
    const raw = await this.deps.bridge.requestNames({ action: "mdx.list" });
    if (seq !== this.refreshSeq) return;
    const reply = raw as unknown as MdxListReply;
    if (reply && reply.ok && Array.isArray(reply.workbooks)) {
      // A workbook Excel was too busy to read keeps what was read of it before, and is asked for again.
      const busy = reply.workbooks.some((one) => one.busy);
      if (busy) this.refreshLater();
      else this.busyRefreshes = 0;
      const workbooks = reply.workbooks.map((one) => (one.busy ? this.store.findWorkbook(one.display) ?? one : one));
      this.store.setSnapshot({ ...reply, workbooks });
      this.syncCleanModels();
      if (!this.store.hasFunctions() && this.store.anyModel() && !this.functionsAsked) void this.loadFunctions();
      // A cube read a while ago may be out of date: the model may have changed since.
      for (const wb of reply.workbooks) {
        const asked = this.cubeAsked.get(wb.display.toLowerCase());
        if (asked !== undefined && Date.now() - asked > CUBE_STALE_MS) void this.loadCube(wb.display);
      }
    }
  }

  private async loadFunctions(): Promise<void> {
    this.functionsAsked = true;
    const reply = await this.deps.bridge.requestNames({ action: "mdx.functions" }) as unknown as MdxFunctionsReply;
    if (reply?.ok && Array.isArray(reply.functions)) {
      this.store.setFunctions(reply.functions);
      return;
    }
    this.functionsAsked = false;
    if (reply?.busy && this.busyFunctions++ < BUSY_RETRIES) {
      setTimeout(() => { if (!this.store.hasFunctions()) void this.loadFunctions(); }, BUSY_RETRY_MS);
    }
  }

  /** A workbook's cube, read from the engine once and kept; the read in flight is shared. */
  private ensureCube(project: string): Promise<MdxCubeInfo | null> {
    const cube = this.store.cubeOf(project);
    if (cube) return Promise.resolve(cube);
    return this.loadCube(project);
  }

  private loadCube(project: string): Promise<MdxCubeInfo | null> {
    const canon = this.store.canonicalProject(project);
    const k = canon.toLowerCase();
    const waiting = this.cubeWaits.get(k);
    if (waiting) return waiting;
    if (!this.store.findWorkbook(canon)?.hasModel) return Promise.resolve(null);
    this.cubeAsked.set(k, Date.now());
    const wait = (async () => {
      try {
        const reply = await this.deps.bridge.requestNames({ action: "mdx.schema", project: canon }) as unknown as MdxSchemaReply;
        if (reply?.busy) {
          const tries = this.busyCubes.get(k) ?? 0;
          if (tries < BUSY_RETRIES) {
            this.busyCubes.set(k, tries + 1);
            setTimeout(() => { if (!this.store.cubeOf(canon)) void this.loadCube(canon); }, BUSY_RETRY_MS);
          }
          return null;
        }
        if (!reply?.ok) return null;
        this.busyCubes.delete(k);
        const cube: MdxCubeInfo = { cube: reply.cube, dimensions: reply.dimensions, hierarchies: reply.hierarchies, measures: reply.measures };
        this.store.setCube(canon, cube);
        return cube;
      } finally {
        this.cubeWaits.delete(k);
      }
    })();
    this.cubeWaits.set(k, wait);
    return wait;
  }

  ensureModel(id: DocumentId): monaco.editor.ITextModel | null {
    if (!isMdxFace(id)) return null;
    const project = this.store.canonicalProject(id.project ?? "") || id.project || "";
    void this.ensureCube(project);
    if (!this.store.hasFunctions() && !this.functionsAsked) void this.loadFunctions();
    if (isSetTab(id.module)) {
      const model = this.deps.documents.openMdx(id.module, project, this.store.getEffective(project, id.module));
      this.deps.workspace()?.setFaceDirty(id, this.store.isDirty(project, id.module));
      return model;
    }
    if (!this.store.hasQuery(project, id.module)) this.store.setQuery(project, id.module, this.starterQuery(project));
    return this.deps.documents.openMdx(id.module, project, this.store.queryText(project, id.module) ?? "");
  }

  canReopen(id: DocumentId): boolean {
    if (!id.project) return false;
    return isSetTab(id.module)
      ? this.store.findSet(id.project, id.module) !== undefined || this.store.isDirty(id.project, id.module)
      : this.store.hasQuery(id.project, id.module);
  }

  isDirty(id: DocumentId): boolean {
    return !!id.project && isSetTab(id.module) && this.store.isDirty(id.project, id.module);
  }

  open(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    const allowNew = !isSetTab(fullName) || this.store.isNewSet(canon, fullName);
    void this.request({ action: "mdx.open", project: canon, name: fullName, ...(allowNew ? { allowNew: "1" } : {}) }).then((reply) => {
      if (reply && reply.ok === false) {
        this.take(reply);
        if (reply.refusal) this.notify(reply.refusal);
      }
    });
  }

  onTextChanged(fullName: string, project: string | null, model: monaco.editor.ITextModel): void {
    if (this.suppressEcho) return;
    const canon = this.store.canonicalProject(project ?? "");
    if (!canon) return;
    if (!isSetTab(fullName)) {
      this.store.setQuery(canon, fullName, model.getValue());
      return;
    }
    const dirty = this.store.setDraft(canon, fullName, model.getValue());
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, fullName), dirty || this.store.isNewSet(canon, fullName));
    this.deps.reportDirty();
  }

  textOf(project: string, fullName: string): string {
    const model = this.modelOf(project, fullName);
    if (model) return model.getValue();
    return isSetTab(fullName) ? this.store.getEffective(this.store.canonicalProject(project), fullName) : this.store.queryText(project, fullName) ?? "";
  }

  /** What the code bar says over a set's tab. */
  itemInfo(project: string, fullName: string): CodeBarItemInfo | null {
    if (!isSetTab(fullName)) return null;
    const saved = this.store.findSet(project, fullName);
    const started = this.store.newSetOf(project, fullName);
    const place = setPlaceOf(fullName);
    if ((!saved && !started) || !place) return null;
    const dirty = this.store.isDirty(project, fullName);
    const meta = [
      `set of ${place.pivot} on ${place.sheet}`,
      (saved?.dynamic ?? started?.dynamic) ? "dynamic" : "static",
      saved?.displayFolder ? `in ${saved.displayFolder}` : "",
      saved ? (saved.placed ? "on the PivotTable" : "not placed") : "",
      started ? "new, not in Excel yet" : dirty ? "not applied" : "",
    ].filter(Boolean).join(" · ");
    return { meta, dirty };
  }

  /**
   * Applies a workbook's set changes. Excel checks each formula when it takes it and says where it
   * is wrong; the page's own checks stop an apply that has errors first.
   */
  async applyWorkbook(project: string): Promise<boolean> {
    const canon = this.store.canonicalProject(project);
    const pending = this.store.dirtySets(canon);
    if (pending.length === 0) return true;

    const changes: Record<string, unknown>[] = [];
    const sent = new Map<string, string>();
    for (const { fullName } of pending) {
      const text = this.textOf(canon, fullName).trim();
      const name = setNameOf(fullName);
      const place = setPlaceOf(fullName);
      if (!place) continue;
      if (text.length === 0) {
        this.notify(`${name} has no formula yet; write one before applying.`);
        return false;
      }
      const model = this.modelOf(canon, fullName);
      const errors = model ? validateMdxModel(model).filter((one) => one.severity === "error")
        : analyzeMdx(text, { cube: this.store.cubeOf(canon), functions: this.store.functionMapOf(), kind: "set" }).problems.filter((one) => one.severity === "error");
      if (errors.length > 0) {
        this.notify(`${name} has ${errors.length} error${errors.length === 1 ? "" : "s"} (the red squiggles); fix ${errors.length === 1 ? "it" : "them"} before applying. First: ${errors[0]!.message}`);
        if (!model) this.open(canon, fullName);
        return false;
      }
      sent.set(fullName, text);
      const started = this.store.newSetOf(canon, fullName);
      changes.push(started
        ? { create: true, sheet: place.sheet, pivot: place.pivot, newName: started.name, formula: text, dynamic: started.dynamic }
        : { sheet: place.sheet, pivot: place.pivot, name, formula: text, base: this.store.findSet(canon, fullName)?.hash ?? "" });
    }

    const reply = await this.request({ action: "mdx.apply", project: canon }, JSON.stringify({ changes }));
    this.settle(canon, sent, reply);
    if (!reply?.ok) {
      const refused = [...sent.keys()].find((one) => reply?.name && setNameOf(one).toLowerCase() === bracketed(reply.name).toLowerCase()) ?? null;
      const model = refused ? this.modelOf(canon, refused) : null;
      if (model && reply?.line && reply.column) markMdxRefusal(model, reply.refusal ?? "Excel refused this set.", reply.line, reply.column);
      if (refused && !model) this.open(canon, refused);
      this.notify(reply?.refusal ?? `The sets of ${canon} were not applied.`);
      return false;
    }
    this.notify(reply.detail ?? `Applied the sets of ${canon}.`);
    return true;
  }

  /** After an apply: every set whose formula in Excel is now what was sent is Excel's, so its draft goes. */
  private settle(project: string, sent: ReadonlyMap<string, string>, reply: MdxMutationReply | undefined): void {
    this.take(reply);
    const normal = (text: string): string => text.replace(/\r\n?/g, "\n").trim();
    for (const [fullName, text] of sent) {
      const now = this.store.findSet(project, fullName);
      if (now && normal(now.formula) === normal(text)) {
        this.store.forgetNewSet(project, fullName);
        const typedSince = this.textOf(project, fullName);
        if (normal(typedSince) === normal(text)) this.store.clearDraft(project, fullName);
        else this.store.setDraft(project, fullName, typedSince);
      }
      this.deps.workspace()?.setFaceDirty(this.idOf(project, fullName), this.store.isDirty(project, fullName));
    }
    this.deps.reportDirty();
  }

  async applyAll(): Promise<boolean> {
    for (const project of this.store.dirtyWorkbooks()) {
      if (!(await this.applyWorkbook(project))) return false;
    }
    return true;
  }

  discardDraft(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    if (this.store.isNewSet(canon, fullName)) {
      this.store.dropNewSet(canon, fullName);
      void this.request({ action: "mdx.close", project: canon, name: fullName });
    } else {
      this.store.clearDraft(canon, fullName);
      const model = this.modelOf(canon, fullName);
      const saved = this.store.findSet(canon, fullName);
      if (model && saved) this.adopt(model, saved.formula);
    }
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, fullName), false);
    this.deps.reportDirty();
  }

  // ---- sets ----

  private setNameProblem(project: string, sheet: string, pivot: string, name: string, except?: string): string | null {
    const inner = name.startsWith("[") && name.endsWith("]") ? name.slice(1, -1) : name;
    if (!inner) return "A set needs a name.";
    if (!SET_NAME.test(inner)) return `"${name}" cannot name a set: no spaces at either end.`;
    const full = bracketed(name).toLowerCase();
    if (except && full === except.toLowerCase()) return null;
    if (this.store.setsOn(project, sheet, pivot).some((one) => one.name.toLowerCase() === full)) return `${pivot} already has a set called ${bracketed(name)}.`;
    const cube = this.store.cubeOf(project);
    if (cube?.dimensions.some((one) => one.name.toLowerCase() === inner.toLowerCase())) return `The cube has a dimension called [${inner}]; a set cannot share its name.`;
    return null;
  }

  /** A set's starter formula: the members of the cube's first table column, when the cube is known. */
  private starterSet(project: string): string {
    const cube = this.store.cubeOf(project);
    const h = cube?.hierarchies.find((one) => one.levels.length > 1);
    const level = h?.levels[h.levels.length - 1];
    const measure = cube?.measures.find((one) => one.visible);
    if (!h || !level) return "";
    return measure
      ? `TOPCOUNT(${level.uniqueName}.Members, 10, ${measure.uniqueName})`
      : `{ ${level.uniqueName}.Members }`;
  }

  /** Asks for a name, then starts a set on a PivotTable: written to it by the next apply. */
  newSet(project: string, pivot?: MdxPivot, x?: number, y?: number): void {
    const canon = this.store.canonicalProject(project);
    const pivots = this.store.pivotsOf(canon);
    if (pivots.length === 0) {
      this.notify(`${canon} has no PivotTable on its Data Model to keep a set on. Insert one first (Insert > PivotTable > From Data Model).`);
      return;
    }
    if (!pivot && pivots.length > 1 && x !== undefined && y !== undefined) {
      setTimeout(() => showContextMenu(x, y, [
        { label: "Keep the New Set on Which PivotTable?", enabled: false, run: () => {} },
        {},
        ...pivots.map((one) => ({ label: `${one.name} on ${one.sheet}`, run: () => this.newSet(canon, one) })),
      ]), 0);
      return;
    }
    const home = pivot ?? pivots[0]!;
    void this.ensureCube(canon).then(() => {
      this.deps.prompt("New Set", `Set name (kept on ${home.name}, ${home.sheet})`, "", "Create", async (raw) => {
        const name = raw.trim();
        const problem = this.setNameProblem(canon, home.sheet, home.name, name);
        if (problem) {
          this.notify(problem);
          return;
        }
        const fullName = this.store.startSet(canon, { name, sheet: home.sheet, pivot: home.name, dynamic: true }, this.starterSet(canon));
        this.deps.reportDirty();
        this.open(canon, fullName);
        this.notify(`Write ${bracketed(name)}'s formula, then apply it (Ctrl+S). Until then it is only in this tab. Excel lists it with the PivotTable's fields, to put on rows or columns.`);
      });
    });
  }

  private renameSet(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    const old = setNameOf(fullName);
    const place = setPlaceOf(fullName);
    if (!place) return;
    this.deps.prompt("Rename Set", "Set name", old.slice(1, -1), "Rename", async (raw) => {
      const name = raw.trim();
      if (!name || bracketed(name) === old) return;
      const problem = this.setNameProblem(canon, place.sheet, place.pivot, name, old);
      if (problem) {
        this.notify(problem);
        return;
      }
      const started = this.store.newSetOf(canon, fullName);
      if (started) {
        const text = this.textOf(canon, fullName);
        this.store.dropNewSet(canon, fullName);
        void this.request({ action: "mdx.close", project: canon, name: fullName });
        const renamed = this.store.startSet(canon, { ...started, name }, text);
        this.deps.reportDirty();
        this.open(canon, renamed);
        return;
      }
      const reply = await this.request({ action: "mdx.apply", project: canon },
        JSON.stringify({ changes: [{ sheet: place.sheet, pivot: place.pivot, name: old, newName: bracketed(name), base: this.store.findSet(canon, fullName)?.hash ?? "" }] }));
      if (reply?.ok) this.store.renameDraft(canon, fullName, setTabName(name, place.sheet, place.pivot));
      this.take(reply);
      this.deps.reportDirty();
      this.notify(reply?.ok ? `Renamed ${old} to ${bracketed(name)}.` : (reply?.refusal ?? "The set was not renamed."));
    });
  }

  private async deleteSet(project: string, fullName: string): Promise<void> {
    const canon = this.store.canonicalProject(project);
    const name = setNameOf(fullName);
    const place = setPlaceOf(fullName);
    if (!place) return;
    if (this.store.isNewSet(canon, fullName)) {
      this.discardDraft(canon, fullName);
      this.notify(`Discarded the new set ${name}.`);
      return;
    }
    if (!(await confirmDeleteSet(name, place.pivot, canon))) return;
    const reply = await this.request({ action: "mdx.apply", project: canon }, JSON.stringify({ changes: [{ sheet: place.sheet, pivot: place.pivot, name, delete: true }] }));
    if (reply?.ok) this.store.clearDraft(canon, fullName);
    this.take(reply);
    this.deps.reportDirty();
    this.notify(reply?.ok ? `Deleted ${name} from ${place.pivot}.` : (reply?.refusal ?? "The set was not deleted."));
  }

  /** Changes a set's other settings (dynamic, display folder): Excel takes them only as a new set. */
  private changeSet(project: string, fullName: string, change: { dynamic?: boolean; displayFolder?: string }, done: string): void {
    const canon = this.store.canonicalProject(project);
    const place = setPlaceOf(fullName);
    const saved = this.store.findSet(canon, fullName);
    if (!place || !saved) return;
    void this.request({ action: "mdx.apply", project: canon },
      JSON.stringify({ changes: [{ sheet: place.sheet, pivot: place.pivot, name: saved.name, base: saved.hash, ...change }] })).then((reply) => {
      this.take(reply);
      this.notify(reply?.ok ? done : (reply?.refusal ?? "The set was not changed."));
    });
  }

  private setFolder(project: string, fullName: string): void {
    const saved = this.store.findSet(project, fullName);
    if (!saved) return;
    this.deps.prompt("Display Folder", `The folder ${saved.name} shows in, in the PivotTable's field list (empty for none)`, saved.displayFolder ?? "", "Set", async (raw) => {
      this.changeSet(project, fullName, { displayFolder: raw.trim() }, raw.trim() ? `${saved.name} shows in ${raw.trim()} now.` : `${saved.name} is in no folder now.`);
    });
  }

  // ---- queries ----

  private starterQuery(project: string): string {
    const cube = this.store.cubeOf(project);
    const measure = cube?.measures.find((one) => one.visible);
    const h = cube?.hierarchies.find((one) => one.levels.length > 1);
    const level = h?.levels[h.levels.length - 1];
    const columns = measure ? `{ ${measure.uniqueName} } ON COLUMNS` : "{} ON COLUMNS";
    const rows = level ? `,\n    NON EMPTY ${level.uniqueName}.Members ON ROWS` : "";
    return `-- F5 runs the query, or the part of it that is selected.\nSELECT\n    ${columns}${rows}\nFROM [${cube?.cube ?? "Model"}]\n`;
  }

  /** Opens a new query tab in a workbook, with the text given or a starter. */
  newQuery(project: string, text?: string): void {
    const canon = this.store.canonicalProject(project);
    void (text !== undefined ? Promise.resolve(null) : this.ensureCube(canon)).then(() => {
      const name = this.store.nextQueryName(canon);
      this.store.setQuery(canon, name, text ?? this.starterQuery(canon));
      this.open(canon, name);
    });
  }

  private renameQuery(project: string, name: string): void {
    const canon = this.store.canonicalProject(project);
    this.deps.prompt("Rename Query", "Query name", name, "Rename", async (raw) => {
      const next = raw.trim().replace(/[[\]]/g, "");
      if (!next || next === name) return;
      if (next.includes(" @ ")) {
        this.notify("A query's name cannot hold \" @ \": that marks a set's tab.");
        return;
      }
      if (this.store.queriesOf(canon).some((one) => one.toLowerCase() === next.toLowerCase())) {
        this.notify(`${canon} already has a query called ${next}.`);
        return;
      }
      const text = this.textOf(canon, name);
      void this.request({ action: "mdx.close", project: canon, name });
      this.store.renameQuery(canon, name, next);
      this.store.setQuery(canon, next, text);
      this.open(canon, next);
    });
  }

  private deleteQuery(project: string, name: string): void {
    const canon = this.store.canonicalProject(project);
    void this.request({ action: "mdx.close", project: canon, name });
    this.store.removeQuery(canon, name);
    this.notify(`Deleted the query ${name}.`);
  }

  async runQuery(project: string, text: string, maxRows: number): Promise<PowerQueryPreviewReply> {
    const canon = this.store.canonicalProject(project);
    const reply = await this.deps.bridge.requestNames({ action: "mdx.query", project: canon }, JSON.stringify({ query: text, maxRows })) as unknown as PowerQueryPreviewReply;
    // The host runs MDX as it runs DAX, through the model's connection; the badge says which.
    return reply && reply.source === "dax" ? { ...reply, source: "mdx" } : reply;
  }

  /**
   * The query a set's tab runs: its members on rows, as typed, so a draft is tried before it is
   * applied. A measure goes on columns, the cube's first, else its default: with nothing on
   * columns the engine answers the row fields and no rows (seen 2026-12-20).
   */
  itemQuery(project: string, _fullName: string, text: string): string {
    const measure = this.store.cubeOf(project)?.measures.find((one) => one.visible)?.uniqueName ?? "[Measures].DefaultMember";
    return `SELECT\n    { ${measure} } ON COLUMNS,\n    {\n${indent(text.trim(), 8)}\n    } DIMENSION PROPERTIES MEMBER_CAPTION, MEMBER_UNIQUE_NAME ON ROWS\nFROM [Model]\n`;
  }

  /** A PivotTable's own query, in a new query tab, formatted. */
  private pivotQuery(project: string, pivot: MdxPivot): void {
    const mdx = this.store.pivotsOf(project).find((one) => one.sheet === pivot.sheet && one.name === pivot.name)?.mdx ?? pivot.mdx;
    if (!mdx) {
      this.notify(`${pivot.name} has no query yet: put a field on it first.`);
      return;
    }
    this.newQuery(project, `-- The query ${pivot.name} on ${pivot.sheet} runs.\n${formatMdx(mdx, { indent: this.deps.formatIndent() })}\n`);
  }

  formatItem(project: string, fullName: string): void {
    const model = this.modelOf(project, fullName);
    if (!model) {
      this.open(project, fullName);
      return;
    }
    const text = model.getValue();
    const formatted = formatMdx(text, { indent: this.deps.formatIndent() });
    if (formatted === text) {
      this.notify(text.trim() ? "Already formatted." : "Nothing to format.");
      return;
    }
    this.deps.replaceText(model, formatted);
  }

  private copy(text: string, what: string): void {
    void navigator.clipboard?.writeText(text).then(() => this.notify(`Copied ${what}.`)).catch(() => this.notify("The clipboard did not take it."));
  }

  /** Reads the cube again, and the PivotTables. */
  private reload(project: string): void {
    this.store.forgetCube(project);
    void Promise.all([this.refresh(), this.loadCube(project)]).then(() => this.notify("Reloaded the PivotTables and the cube from Excel."));
  }

  explorerHandlers(): ExplorerMdxHandlers {
    // Excel's engine takes no WHERE on these rowsets; every cube's rows come (the model's is [Model]).
    const dmv = (rowset: string): string => `SELECT *\nFROM $SYSTEM.${rowset}\n`;
    return {
      openItem: (project, fullName) => this.open(project, fullName),
      newQuery: (project) => this.newQuery(project),
      sectionContext: (project, x, y) => {
        const wb = this.store.findWorkbook(project);
        const dirty = this.store.dirtySets(project).length > 0;
        showContextMenu(x, y, [
          { label: "New MDX Query", run: () => this.newQuery(project) },
          { label: "New Set...", enabled: (wb?.pivots.length ?? 0) > 0, run: () => this.newSet(project, undefined, x, y) },
          {},
          { label: "Apply Sets to Excel", enabled: dirty, run: () => { void this.applyWorkbook(project); } },
          {},
          { label: "Query the Cube's Hierarchies (DMV)", enabled: !!wb?.hasModel, run: () => this.newQuery(project, dmv("MDSCHEMA_HIERARCHIES")) },
          { label: "Query the Cube's Levels (DMV)", enabled: !!wb?.hasModel, run: () => this.newQuery(project, dmv("MDSCHEMA_LEVELS")) },
          { label: "Query the Cube's Measures (DMV)", enabled: !!wb?.hasModel, run: () => this.newQuery(project, dmv("MDSCHEMA_MEASURES")) },
          { label: "Query the MDX Functions (DMV)", enabled: !!wb?.hasModel, run: () => this.newQuery(project, "SELECT FUNCTION_NAME, PARAMETER_LIST, RETURN_TYPE, ORIGIN, INTERFACE_NAME, DESCRIPTION\nFROM $SYSTEM.MDSCHEMA_FUNCTIONS\n") },
          {},
          { label: "Reload PivotTables and Cube", run: () => this.reload(project) },
        ]);
      },
      pivotContext: (project, sheet, pivotName, x, y) => {
        const pivot = this.store.pivotsOf(project).find((one) => one.sheet === sheet && one.name === pivotName);
        if (!pivot) return;
        showContextMenu(x, y, [
          { label: "New Set on This PivotTable...", run: () => this.newSet(project, pivot) },
          { label: "Open Its MDX as a Query", enabled: !!pivot.mdx, run: () => this.pivotQuery(project, pivot) },
          {},
          { label: `Copy ${pivot.name}'s MDX`, enabled: !!pivot.mdx, run: () => this.copy(pivot.mdx ?? "", "the PivotTable's MDX") },
        ]);
      },
      setContext: (project, fullName, x, y) => {
        const name = setNameOf(fullName);
        const isNew = this.store.isNewSet(project, fullName);
        const dirty = this.store.isDirty(project, fullName);
        const saved = this.store.findSet(project, fullName);
        showContextMenu(x, y, [
          { label: "Open", run: () => this.open(project, fullName) },
          { label: "Apply to Excel", enabled: dirty, run: () => { void this.applyWorkbook(project); } },
          { label: isNew ? "Discard New Set" : "Discard Changes", enabled: dirty, run: () => this.discardDraft(project, fullName) },
          {},
          { label: "Query Its Members", run: () => this.newQuery(project, this.itemQuery(project, fullName, this.textOf(project, fullName))) },
          {
            label: saved?.dynamic ? "Make Static (Evaluated Once)" : "Make Dynamic (Follows the Filters)",
            enabled: !!saved && !dirty,
            run: () => this.changeSet(project, fullName, { dynamic: !saved!.dynamic }, `${name} is ${saved!.dynamic ? "static" : "dynamic"} now.`),
          },
          { label: "Display Folder...", enabled: !!saved && !dirty, run: () => this.setFolder(project, fullName) },
          { label: "Rename...", enabled: !dirty || isNew, run: () => this.renameSet(project, fullName) },
          { label: isNew ? "Discard" : "Delete...", run: () => { void this.deleteSet(project, fullName); } },
          {},
          { label: `Copy ${name}`, run: () => this.copy(name, name) },
        ]);
      },
      queryContext: (project, name, x, y) => {
        showContextMenu(x, y, [
          { label: "Open", run: () => this.open(project, name) },
          { label: "Duplicate", run: () => this.newQuery(project, this.textOf(project, name)) },
          { label: "Rename...", run: () => this.renameQuery(project, name) },
          { label: "Delete", run: () => this.deleteQuery(project, name) },
          {},
          { label: "Copy MDX", run: () => this.copy(this.textOf(project, name), "the query") },
        ]);
      },
    };
  }

  tabMenuItems(project: string, fullName: string): ContextMenuItem[] {
    if (!isSetTab(fullName)) {
      return [
        { label: "Format MDX", run: () => this.formatItem(project, fullName) },
        { label: "Rename Query...", run: () => this.renameQuery(project, fullName) },
      ];
    }
    return [
      { label: "Apply to Excel", enabled: this.store.isDirty(project, fullName), run: () => { void this.applyWorkbook(project); } },
      { label: "Format MDX", run: () => this.formatItem(project, fullName) },
      { label: "Query Its Members", run: () => this.newQuery(project, this.itemQuery(project, fullName, this.textOf(project, fullName))) },
      { label: "Rename Set...", run: () => this.renameSet(project, fullName) },
    ];
  }
}

function indent(text: string, by: number): string {
  const pad = " ".repeat(by);
  return text.split(/\r?\n/).map((line) => (line.trim() ? pad + line : line)).join("\n");
}
