/*
 * DAX: the page's half. The host reads each workbook's Data Model and writes measures through
 * Excel's object model, and runs queries through the model's own connection (AddInSession.Dax.cs);
 * this keeps the model, the measures' drafts and the queries, and the Explorer's and the tabs'
 * actions - what DAX Studio's metadata pane, query window and results grid do.
 *
 * A measure's tab edits its formula, which reaches Excel when applied (Ctrl+S); a query's tab
 * holds DAX that runs (F5) and is kept by the page. Requests go over the Names channel with a
 * "dax." prefix; the tabs are the item tabs with the "dax" face, under the workbook's project.
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { DAX_FACE, isDaxFace, type DocumentId, type DocumentStore } from "../documents.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import { confirmDeleteMeasure } from "../names/nameDialogs.js";
import type { PowerQueryPreviewReply } from "../powerquery/pqStore.js";
import { analyzeDax, type DaxCheckContext } from "./daxAnalysis.js";
import { formatDax } from "./daxFormat.js";
import { DAX_URI_SCHEME, markExcelRefusal, revalidateDaxModels, setDaxContextProvider, validateDaxModel } from "./daxLanguage.js";
import { bracketRef, tableRef } from "./daxLexer.js";
import {
  DaxStore,
  isMeasureTab,
  measureNameOf,
  measureTabName,
  type DaxFunctionsReply,
  type DaxListReply,
  type DaxMutationReply,
} from "./daxStore.js";

export interface DaxEditorDeps {
  readonly bridge: EditorBridge;
  readonly documents: DocumentStore;
  readonly shell: () => Shell | undefined;
  readonly workspace: () => Workspace | undefined;
  /** Replaces a model's text as one undoable edit. */
  readonly replaceText: (model: monaco.editor.ITextModel, text: string) => void;
  readonly prompt: (title: string, label: string, initial: string, confirm: string, submit: (value: string) => Promise<void>) => void;
  /** Tells the host whether anything holds unapplied text. */
  readonly reportDirty: () => void;
  /** How far the formatter indents. */
  readonly formatIndent: () => number;
}

export interface ExplorerDaxHandlers {
  openItem(project: string, fullName: string): void;
  newQuery(project: string): void;
  sectionContext(project: string, x: number, y: number): void;
  tableContext(project: string, table: string, x: number, y: number): void;
  columnContext(project: string, table: string, column: string, x: number, y: number): void;
  measureContext(project: string, fullName: string, x: number, y: number): void;
  queryContext(project: string, name: string, x: number, y: number): void;
}

/** What the code bar shows above a measure's tab. */
export interface DaxMeasureInfo {
  readonly name: string;
  readonly table: string;
  readonly format: string | null;
  readonly isNew: boolean;
  readonly dirty: boolean;
}

/** A measure's name Excel takes: no brackets, not blank, no spaces at either end. */
const MEASURE_NAME = /^[^[\]\s](?:[^[\]]*[^[\]\s])?$/;

/** The query-only measure a draft is evaluated as, so Excel's own measure is not shadowed. */
const DRAFT_MEASURE = "__xlide draft";

export class DaxEditor {
  readonly store = new DaxStore();
  private refreshSeq = 0;
  private suppressEcho = false;
  private functionsAsked = false;

  constructor(private readonly deps: DaxEditorDeps) {
    setDaxContextProvider((model) => this.contextFor(model));
    this.store.onChanged(() => revalidateDaxModels());
  }

  /** What a model's text is checked against: its workbook's model, the engine's functions, and what kind of text it is. */
  private contextFor(model: monaco.editor.ITextModel): DaxCheckContext | null {
    if (model.uri.scheme !== DAX_URI_SCHEME) return null;
    const id = this.deps.documents.idOf(model);
    if (!id || !id.project) return null;
    const measure = isMeasureTab(id.module);
    return {
      model: this.store.modelOf(id.project),
      functions: this.store.functionMapOf(),
      kind: measure ? "measure" : "query",
      self: measure ? measureNameOf(id.module) : null,
    };
  }

  private request(args: Record<string, string>, body = ""): Promise<DaxMutationReply> {
    return this.deps.bridge.requestNames(args, body) as unknown as Promise<DaxMutationReply>;
  }

  private notify(text: string): void {
    this.deps.shell()?.notify(text);
  }

  private idOf(project: string, fullName: string): DocumentId {
    return { module: fullName, project, face: DAX_FACE };
  }

  private modelOf(project: string, fullName: string): monaco.editor.ITextModel | null {
    const model = this.deps.documents.get(fullName, this.store.canonicalProject(project), DAX_FACE);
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

  /** Open measure tabs with nothing typed follow Excel. */
  private syncCleanModels(): void {
    for (const wb of this.store.getWorkbooks()) {
      for (const measure of wb.measures) {
        const model = this.modelOf(wb.display, measure.fullName);
        if (model && !this.store.isDirty(wb.display, measure.fullName)) this.adopt(model, measure.formula);
      }
    }
  }

  private take(reply: DaxMutationReply | undefined): void {
    if (reply?.workbook) {
      this.store.replaceWorkbook(reply.workbook);
      this.syncCleanModels();
    }
  }

  async refresh(): Promise<void> {
    const seq = ++this.refreshSeq;
    const raw = await this.deps.bridge.requestNames({ action: "dax.list" });
    if (seq !== this.refreshSeq) return;
    const reply = raw as unknown as DaxListReply;
    if (reply && reply.ok && Array.isArray(reply.workbooks)) {
      this.store.setSnapshot(reply);
      this.syncCleanModels();
      if (!this.store.hasFunctions() && this.store.anyModel() && !this.functionsAsked) {
        void this.loadFunctions();
      }
    }
  }

  /** The engine's functions, asked for once a workbook with a model is open. */
  private async loadFunctions(): Promise<void> {
    this.functionsAsked = true;
    const reply = await this.deps.bridge.requestNames({ action: "dax.functions" }) as unknown as DaxFunctionsReply;
    if (reply?.ok && Array.isArray(reply.functions)) {
      this.store.setFunctions(reply.functions);
    } else {
      this.functionsAsked = false;
    }
  }

  ensureModel(id: DocumentId): monaco.editor.ITextModel | null {
    if (!isDaxFace(id)) return null;
    const project = this.store.canonicalProject(id.project ?? "") || id.project || "";
    if (isMeasureTab(id.module)) {
      const model = this.deps.documents.openDax(id.module, project, this.store.getEffective(project, id.module));
      this.deps.workspace()?.setFaceDirty(id, this.store.isDirty(project, id.module));
      return model;
    }
    if (!this.store.hasQuery(project, id.module)) this.store.setQuery(project, id.module, this.starterQuery(project));
    return this.deps.documents.openDax(id.module, project, this.store.queryText(project, id.module) ?? "");
  }

  canReopen(id: DocumentId): boolean {
    if (!id.project) return false;
    return isMeasureTab(id.module)
      ? this.store.findMeasure(id.project, id.module) !== undefined || this.store.isDirty(id.project, id.module)
      : this.store.hasQuery(id.project, id.module);
  }

  isDirty(id: DocumentId): boolean {
    return !!id.project && isMeasureTab(id.module) && this.store.isDirty(id.project, id.module);
  }

  open(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    const allowNew = !isMeasureTab(fullName) || this.store.isNewMeasure(canon, fullName);
    void this.request({ action: "dax.open", project: canon, name: fullName, ...(allowNew ? { allowNew: "1" } : {}) }).then((reply) => {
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
    if (!isMeasureTab(fullName)) {
      this.store.setQuery(canon, fullName, model.getValue());
      return;
    }
    const dirty = this.store.setDraft(canon, fullName, model.getValue());
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, fullName), dirty || this.store.isNewMeasure(canon, fullName));
    this.deps.reportDirty();
  }

  /** What a measure's or query's tab holds: its model's text, else the draft or Excel's formula. */
  textOf(project: string, fullName: string): string {
    const model = this.modelOf(project, fullName);
    if (model) return model.getValue();
    return isMeasureTab(fullName) ? this.store.getEffective(this.store.canonicalProject(project), fullName) : this.store.queryText(project, fullName) ?? "";
  }

  measureInfo(project: string, fullName: string): DaxMeasureInfo | null {
    if (!isMeasureTab(fullName)) return null;
    const saved = this.store.findMeasure(project, fullName);
    const started = this.store.newMeasureOf(project, fullName);
    if (!saved && !started) return null;
    return {
      name: measureNameOf(fullName),
      table: saved?.table ?? started?.table ?? "",
      format: saved?.format ?? null,
      isNew: !saved,
      dirty: this.store.isDirty(project, fullName),
    };
  }

  /**
   * Applies a workbook's measure changes. Excel checks each formula's syntax and says where it is
   * wrong; names it does not check, so the page's checks stop an apply that has errors first.
   */
  async applyWorkbook(project: string): Promise<boolean> {
    const canon = this.store.canonicalProject(project);
    const pending = this.store.dirtyMeasures(canon);
    if (pending.length === 0) return true;
    const wb = this.store.findWorkbook(canon);
    if (!wb?.hasModel) {
      this.notify(`${canon} has nothing in its Data Model, so it has nowhere to keep measures.`);
      return false;
    }

    const changes: Record<string, unknown>[] = [];
    const sent = new Map<string, string>();
    for (const { fullName } of pending) {
      const text = this.textOf(canon, fullName);
      const name = measureNameOf(fullName);
      if (text.trim().length === 0) {
        this.notify(`[${name}] has no formula yet; write one before applying.`);
        return false;
      }
      const model = this.modelOf(canon, fullName);
      const errors = model ? validateDaxModel(model).filter((one) => one.severity === "error")
        : analyzeDax(text, { model: this.store.modelOf(canon), functions: this.store.functionMapOf(), kind: "measure", self: name }).problems.filter((one) => one.severity === "error");
      if (errors.length > 0) {
        this.notify(`[${name}] has ${errors.length} error${errors.length === 1 ? "" : "s"} (the red squiggles); fix ${errors.length === 1 ? "it" : "them"} before applying. First: ${errors[0]!.message}`);
        if (!model) this.open(canon, fullName);
        return false;
      }
      sent.set(fullName, text);
      const started = this.store.newMeasureOf(canon, fullName);
      changes.push(started
        ? { create: true, newName: started.name, table: started.table, formula: text }
        : { name, formula: text, base: this.store.findMeasure(canon, fullName)?.hash ?? "" });
    }

    const reply = await this.request({ action: "dax.apply", project: canon }, JSON.stringify({ changes }));
    this.settle(canon, sent, reply);
    if (!reply?.ok) {
      const refused = reply?.name ? measureTabName(reply.name) : null;
      const model = refused ? this.modelOf(canon, refused) : null;
      if (model && reply?.line && reply.column) markExcelRefusal(model, reply.refusal ?? "Excel refused this formula.", reply.line, reply.column);
      if (refused && !model) this.open(canon, refused);
      this.notify(reply?.refusal ?? `The measures of ${canon} were not applied.`);
      return false;
    }
    this.notify(reply.detail ?? `Applied the measures of ${canon}.`);
    return true;
  }

  /**
   * After an apply, applied or not: every measure whose formula in Excel is now what was sent
   * is Excel's, so its draft goes - an apply refused halfway keeps the ones not made.
   */
  private settle(project: string, sent: ReadonlyMap<string, string>, reply: DaxMutationReply | undefined): void {
    this.take(reply);
    const normal = (text: string): string => text.replace(/\r\n?/g, "\n").trimEnd();
    for (const [fullName, text] of sent) {
      const now = this.store.findMeasure(project, fullName);
      if (now && normal(now.formula) === normal(text)) {
        this.store.forgetNewMeasure(project, fullName);
        const typedSince = this.textOf(project, fullName);
        if (normal(typedSince) === normal(text)) this.store.clearDraft(project, fullName);
        else this.store.setDraft(project, fullName, typedSince);
      }
      this.deps.workspace()?.setFaceDirty(this.idOf(project, fullName), this.store.isDirty(project, fullName));
    }
    this.deps.reportDirty();
  }

  /** Applies every workbook with changed measures; false at the first not applied. */
  async applyAll(): Promise<boolean> {
    for (const project of this.store.dirtyWorkbooks()) {
      if (!(await this.applyWorkbook(project))) return false;
    }
    return true;
  }

  /** Drops what was typed into a measure (its tab's close asked to); a measure started here goes. */
  discardDraft(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    if (this.store.isNewMeasure(canon, fullName)) {
      this.store.dropNewMeasure(canon, fullName);
      void this.request({ action: "dax.close", project: canon, name: fullName });
    } else {
      this.store.clearDraft(canon, fullName);
      const model = this.modelOf(canon, fullName);
      const saved = this.store.findMeasure(canon, fullName);
      if (model && saved) this.adopt(model, saved.formula);
    }
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, fullName), false);
    this.deps.reportDirty();
  }

  /** Asks for a name, then starts a measure on a table: written to Excel by the next apply. */
  newMeasure(project: string, table?: string, x?: number, y?: number): void {
    const canon = this.store.canonicalProject(project);
    const wb = this.store.findWorkbook(canon);
    if (!wb?.hasModel || wb.tables.length === 0) {
      this.notify(`${canon} has no tables in its Data Model to keep a measure on. Add one first (Power Pivot > Add to Data Model, or load a query to the Data Model).`);
      return;
    }
    if (!table && wb.tables.length > 1 && x !== undefined && y !== undefined) {
      setTimeout(() => showContextMenu(x, y, [
        { label: "Keep the New Measure on Which Table?", enabled: false, run: () => {} },
        {},
        ...wb.tables.map((one) => ({ label: one.name, run: () => this.newMeasure(canon, one.name) })),
      ]), 0);
      return;
    }
    const home = table ?? wb.tables[0]!.name;
    this.deps.prompt("New Measure", `Measure name (kept on ${home})`, "", "Create", async (raw) => {
      const name = raw.trim();
      const problem = this.measureNameProblem(canon, name);
      if (problem) {
        this.notify(problem);
        return;
      }
      this.store.startMeasure(canon, name, home, "");
      this.deps.reportDirty();
      this.open(canon, measureTabName(name));
      this.notify(`Write [${name}]'s formula, then apply it (Ctrl+S). Until then it is only in this tab.`);
    });
  }

  private measureNameProblem(project: string, name: string, except?: string): string | null {
    if (!name) return "A measure needs a name.";
    if (!MEASURE_NAME.test(name)) return `"${name}" cannot name a measure: no brackets, and no spaces at either end.`;
    const lower = name.toLowerCase();
    if (except && lower === except.toLowerCase()) return null;
    const wb = this.store.findWorkbook(project);
    if (wb?.measures.some((one) => one.name.toLowerCase() === lower) || this.store.isNewMeasure(project, measureTabName(name))) {
      return `${project} already has a measure called [${name}].`;
    }
    const clash = wb?.tables.find((one) => one.columns.some((col) => col.name.toLowerCase() === lower));
    return clash ? `'${clash.name}' has a column called ${name}; a measure cannot share a column's name.` : null;
  }

  private renameMeasure(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    const old = measureNameOf(fullName);
    this.deps.prompt("Rename Measure", "Measure name", old, "Rename", async (raw) => {
      const name = raw.trim();
      if (!name || name === old) return;
      const problem = this.measureNameProblem(canon, name, old);
      if (problem) {
        this.notify(problem);
        return;
      }
      const started = this.store.newMeasureOf(canon, fullName);
      if (started) {
        const text = this.textOf(canon, fullName);
        this.store.dropNewMeasure(canon, fullName);
        void this.request({ action: "dax.close", project: canon, name: fullName });
        this.store.startMeasure(canon, name, started.table, text);
        this.deps.reportDirty();
        this.open(canon, measureTabName(name));
        return;
      }
      const reply = await this.request({ action: "dax.apply", project: canon }, JSON.stringify({ changes: [{ name: old, newName: name }] }));
      if (reply?.ok) this.store.renameDraft(canon, fullName, measureTabName(name));
      this.take(reply);
      this.deps.reportDirty();
      this.notify(reply?.ok ? `Renamed [${old}] to [${name}]. Formulas that used the old name now say the new one.` : (reply?.refusal ?? "The measure was not renamed."));
    });
  }

  private async deleteMeasure(project: string, fullName: string): Promise<void> {
    const canon = this.store.canonicalProject(project);
    const name = measureNameOf(fullName);
    if (this.store.isNewMeasure(canon, fullName)) {
      this.discardDraft(canon, fullName);
      this.notify(`Discarded the new measure [${name}].`);
      return;
    }
    if (!(await confirmDeleteMeasure(name, canon))) return;
    const reply = await this.request({ action: "dax.apply", project: canon }, JSON.stringify({ changes: [{ name, delete: true }] }));
    if (reply?.ok) this.store.clearDraft(canon, fullName);
    this.take(reply);
    this.deps.reportDirty();
    this.notify(reply?.ok ? `Deleted [${name}] from ${canon}.` : (reply?.refusal ?? "The measure was not deleted."));
  }

  private editDescription(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    const saved = this.store.findMeasure(canon, fullName);
    if (!saved) {
      this.notify("Apply the new measure first; its description is set on Excel's measure.");
      return;
    }
    this.deps.prompt("Measure Description", `What [${saved.name}] shows as its description`, saved.description ?? "", "Set", async (raw) => {
      const reply = await this.request({ action: "dax.apply", project: canon }, JSON.stringify({ changes: [{ name: saved.name, description: raw.trim() }] }));
      this.take(reply);
      this.notify(reply?.ok ? `Set the description of [${saved.name}].` : (reply?.refusal ?? "The description was not set."));
    });
  }

  private moveMeasure(project: string, fullName: string, table: string): void {
    const canon = this.store.canonicalProject(project);
    const name = measureNameOf(fullName);
    void this.request({ action: "dax.apply", project: canon }, JSON.stringify({ changes: [{ name, table }] })).then((reply) => {
      this.take(reply);
      this.notify(reply?.ok ? `[${name}] is kept on '${table}' now.` : (reply?.refusal ?? "The measure was not moved."));
    });
  }

  private setFormat(project: string, fullName: string, kind: string, decimals?: number, symbol?: string): void {
    const canon = this.store.canonicalProject(project);
    const name = measureNameOf(fullName);
    void this.request({ action: "dax.format", project: canon }, JSON.stringify({ name, kind, decimals, thousands: true, ...(symbol ? { symbol } : {}) })).then((reply) => {
      this.take(reply);
      this.notify(reply?.ok ? (reply.detail ?? `Formatted [${name}].`) : (reply?.refusal ?? "The format was not set."));
    });
  }

  private formatMenu(project: string, fullName: string): ContextMenuItem[] {
    const saved = this.store.findMeasure(project, fullName);
    const kind = saved?.formatKind ?? "";
    const places = saved?.decimals ?? 2;
    const mark = (wanted: string, label: string): string => (kind === wanted ? `${label} (now)` : label);
    return [
      { label: mark("general", "General"), run: () => this.setFormat(project, fullName, "general") },
      { label: mark("whole", "Whole Number (1,234)"), run: () => this.setFormat(project, fullName, "whole") },
      { label: mark("decimal", `Decimal Number (1,234.${"0".repeat(places)})`), run: () => this.setFormat(project, fullName, "decimal", places) },
      { label: "Decimal Number, 0 Places", run: () => this.setFormat(project, fullName, "decimal", 0) },
      { label: mark("percentage", "Percentage (12.34%)"), run: () => this.setFormat(project, fullName, "percentage", 2) },
      { label: mark("currency", "Currency ($1,234.00)"), run: () => this.setFormat(project, fullName, "currency", 2, "$") },
      { label: mark("scientific", "Scientific (1.23E+03)"), run: () => this.setFormat(project, fullName, "scientific", 2) },
      { label: mark("boolean", "True/False"), run: () => this.setFormat(project, fullName, "boolean") },
    ];
  }

  // ---- queries ----

  private starterQuery(project: string): string {
    const first = this.store.findWorkbook(project)?.tables[0];
    return `// F5 runs the query, or the part of it that is selected.\nEVALUATE\n${first ? `TOPN ( 100, ${tableRef(first.name)} )` : ""}\n`;
  }

  /** Opens a new query tab in a workbook, with the text given or a starter. */
  newQuery(project: string, text?: string): void {
    const canon = this.store.canonicalProject(project);
    const name = this.store.nextQueryName(canon);
    this.store.setQuery(canon, name, text ?? this.starterQuery(canon));
    this.open(canon, name);
  }

  private renameQuery(project: string, name: string): void {
    const canon = this.store.canonicalProject(project);
    this.deps.prompt("Rename Query", "Query name", name, "Rename", async (raw) => {
      const next = raw.trim().replace(/[[\]]/g, "");
      if (!next || next === name) return;
      if (this.store.queriesOf(canon).some((one) => one.toLowerCase() === next.toLowerCase())) {
        this.notify(`${canon} already has a query called ${next}.`);
        return;
      }
      const text = this.textOf(canon, name);
      void this.request({ action: "dax.close", project: canon, name });
      this.store.renameQuery(canon, name, next);
      this.store.setQuery(canon, next, text);
      this.open(canon, next);
    });
  }

  private deleteQuery(project: string, name: string): void {
    const canon = this.store.canonicalProject(project);
    void this.request({ action: "dax.close", project: canon, name });
    this.store.removeQuery(canon, name);
    this.notify(`Deleted the query ${name}.`);
  }

  /** Runs DAX against a workbook's model and answers the rows, as the grid shows them. */
  async runQuery(project: string, text: string, maxRows: number): Promise<PowerQueryPreviewReply> {
    const canon = this.store.canonicalProject(project);
    const reply = await this.deps.bridge.requestNames({ action: "dax.query", project: canon }, JSON.stringify({ query: text, maxRows }));
    return reply as unknown as PowerQueryPreviewReply;
  }

  /**
   * The query a measure's tab runs: the measure as typed, defined for the query alone, so a draft
   * is tried before it is applied and Excel's own measure stays as it was.
   */
  measureQuery(project: string, fullName: string, text: string): string {
    const canon = this.store.canonicalProject(project);
    const name = measureNameOf(fullName);
    const table = this.store.findMeasure(canon, fullName)?.table ?? this.store.newMeasureOf(canon, fullName)?.table
      ?? this.store.findWorkbook(canon)?.tables[0]?.name ?? "";
    const label = `"${name.replace(/"/g, '""')}"`;
    return `DEFINE\n    MEASURE ${tableRef(table)}${bracketRef(DRAFT_MEASURE)} =\n${indent(text.trim(), 8)}\nEVALUATE\nROW ( ${label}, ${bracketRef(DRAFT_MEASURE)} )\n`;
  }

  /** A measure's definition put into a query, as DAX Studio's Define Measure does. */
  private defineMeasure(project: string, fullName: string, into?: { project: string; name: string }): void {
    const canon = this.store.canonicalProject(project);
    const name = measureNameOf(fullName);
    const table = this.store.findMeasure(canon, fullName)?.table ?? this.store.newMeasureOf(canon, fullName)?.table ?? "";
    const definition = `    MEASURE ${tableRef(table)}${bracketRef(name)} =\n${indent(this.textOf(canon, fullName).trim(), 8)}`;
    const target = into && into.project.toLowerCase() === canon.toLowerCase() ? into.name : null;
    const model = target ? this.modelOf(canon, target) : null;
    if (!target || !model) {
      this.newQuery(canon, `DEFINE\n${definition}\nEVALUATE\nROW ( "${name.replace(/"/g, '""')}", ${bracketRef(name)} )\n`);
      return;
    }
    const text = model.getValue();
    const define = /^\s*DEFINE\b[^\n]*\n?/im.exec(text);
    const next = define
      ? text.slice(0, define.index + define[0].length) + definition + "\n" + text.slice(define.index + define[0].length)
      : `DEFINE\n${definition}\n${text}`;
    this.deps.replaceText(model, next);
    this.notify(`Defined [${name}] in ${target}: the query uses this definition, not Excel's, while it runs.`);
  }

  /** The active tab when it is a query of this workbook, for Define Measure to write into. */
  private activeQuery(project: string): { project: string; name: string } | undefined {
    const active = this.deps.workspace()?.activeDocument();
    return active && isDaxFace(active) && active.project && !isMeasureTab(active.module)
      && active.project.toLowerCase() === project.toLowerCase()
      ? { project: active.project, name: active.module }
      : undefined;
  }

  /** Formats a measure's or query's text in its tab, as one undoable edit. */
  formatItem(project: string, fullName: string): void {
    const model = this.modelOf(project, fullName);
    if (!model) {
      this.open(project, fullName);
      return;
    }
    const text = model.getValue();
    const formatted = formatDax(text, { indent: this.deps.formatIndent() });
    if (formatted === text) {
      this.notify(text.trim() ? "Already formatted." : "Nothing to format.");
      return;
    }
    this.deps.replaceText(model, formatted);
  }

  private copy(text: string, what: string): void {
    void navigator.clipboard?.writeText(text).then(() => this.notify(`Copied ${what}.`)).catch(() => this.notify("The clipboard did not take it."));
  }

  /** The Explorer's handlers. */
  explorerHandlers(): ExplorerDaxHandlers {
    return {
      openItem: (project, fullName) => this.open(project, fullName),
      newQuery: (project) => this.newQuery(project),
      sectionContext: (project, x, y) => {
        const wb = this.store.findWorkbook(project);
        const dirty = this.store.dirtyMeasures(project).length > 0;
        showContextMenu(x, y, [
          { label: "New DAX Query", run: () => this.newQuery(project) },
          { label: "New Measure...", enabled: !!wb?.hasModel, run: () => this.newMeasure(project, undefined, x, y) },
          {},
          { label: "Apply Measures to Excel", enabled: dirty, run: () => { void this.applyWorkbook(project); } },
          {},
          { label: "Query the Model's Measures (DMV)", enabled: !!wb?.hasModel, run: () => this.newQuery(project, "SELECT *\nFROM $SYSTEM.MDSCHEMA_MEASURES\n") },
          { label: "Query the Model's Dependencies (DMV)", enabled: !!wb?.hasModel, run: () => this.newQuery(project, "SELECT *\nFROM $SYSTEM.DISCOVER_CALC_DEPENDENCY\n") },
          {},
          { label: "Reload the Data Model", run: () => { void this.refresh().then(() => this.notify("Reloaded the Data Model from Excel.")); } },
        ]);
      },
      tableContext: (project, table, x, y) => {
        const ref = tableRef(table);
        showContextMenu(x, y, [
          { label: "Query This Table", run: () => this.newQuery(project, `EVALUATE\nTOPN ( 100, ${ref} )\n`) },
          { label: "Count Its Rows", run: () => this.newQuery(project, `EVALUATE\nROW ( "Rows", COUNTROWS ( ${ref} ) )\n`) },
          { label: "New Measure on This Table...", run: () => this.newMeasure(project, table) },
          {},
          { label: `Copy ${ref}`, run: () => this.copy(ref, ref) },
        ]);
      },
      columnContext: (project, table, column, x, y) => {
        const ref = `${tableRef(table)}${bracketRef(column)}`;
        showContextMenu(x, y, [
          { label: "Query Its Distinct Values", run: () => this.newQuery(project, `EVALUATE\nVALUES ( ${ref} )\nORDER BY ${ref}\n`) },
          { label: "Query Its Values with Counts", run: () => this.newQuery(project, `EVALUATE\nSUMMARIZECOLUMNS ( ${ref}, "Rows", COUNTROWS ( ${tableRef(table)} ) )\nORDER BY ${ref}\n`) },
          {},
          { label: `Copy ${ref}`, run: () => this.copy(ref, ref) },
        ]);
      },
      measureContext: (project, fullName, x, y) => {
        const name = measureNameOf(fullName);
        const wb = this.store.findWorkbook(project);
        const isNew = this.store.isNewMeasure(project, fullName);
        const dirty = this.store.isDirty(project, fullName);
        const into = this.activeQuery(project);
        showContextMenu(x, y, [
          { label: "Open", run: () => this.open(project, fullName) },
          { label: "Apply to Excel", enabled: dirty, run: () => { void this.applyWorkbook(project); } },
          { label: isNew ? "Discard New Measure" : "Discard Changes", enabled: dirty, run: () => this.discardDraft(project, fullName) },
          {},
          { label: "Evaluate", run: () => this.newQuery(project, this.measureQuery(project, fullName, this.textOf(project, fullName))) },
          { label: into ? `Define in ${into.name}` : "Define in a New Query", run: () => this.defineMeasure(project, fullName, into) },
          {},
          { label: "Format", enabled: !isNew, run: () => setTimeout(() => showContextMenu(x, y, this.formatMenu(project, fullName)), 0) },
          { label: "Description...", enabled: !isNew, run: () => this.editDescription(project, fullName) },
          {
            label: "Keep on Table",
            enabled: !isNew && (wb?.tables.length ?? 0) > 1,
            run: () => setTimeout(() => showContextMenu(x, y, (wb?.tables ?? []).map((one) => ({
              label: one.name,
              enabled: one.name.toLowerCase() !== this.store.findMeasure(project, fullName)?.table.toLowerCase(),
              run: () => this.moveMeasure(project, fullName, one.name),
            }))), 0),
          },
          { label: "Rename...", run: () => this.renameMeasure(project, fullName) },
          { label: isNew ? "Discard" : "Delete...", run: () => { void this.deleteMeasure(project, fullName); } },
          {},
          { label: `Copy ${bracketRef(name)}`, run: () => this.copy(bracketRef(name), bracketRef(name)) },
        ]);
      },
      queryContext: (project, name, x, y) => {
        showContextMenu(x, y, [
          { label: "Open", run: () => this.open(project, name) },
          { label: "Duplicate", run: () => this.newQuery(project, this.textOf(project, name)) },
          { label: "Rename...", run: () => this.renameQuery(project, name) },
          { label: "Delete", run: () => this.deleteQuery(project, name) },
          {},
          { label: "Copy DAX", run: () => this.copy(this.textOf(project, name), "the query") },
        ]);
      },
    };
  }

  /** The menu a measure's or query's tab adds. */
  tabMenuItems(project: string, fullName: string, x: number, y: number): ContextMenuItem[] {
    if (!isMeasureTab(fullName)) {
      return [
        { label: "Format DAX", run: () => this.formatItem(project, fullName) },
        { label: "Rename Query...", run: () => this.renameQuery(project, fullName) },
      ];
    }
    const isNew = this.store.isNewMeasure(project, fullName);
    return [
      { label: "Apply to Excel", enabled: this.store.isDirty(project, fullName), run: () => { void this.applyWorkbook(project); } },
      { label: "Format DAX", run: () => this.formatItem(project, fullName) },
      { label: "Define in a New Query", run: () => this.defineMeasure(project, fullName) },
      { label: "Number Format", enabled: !isNew, run: () => setTimeout(() => showContextMenu(x, y, this.formatMenu(project, fullName)), 0) },
      { label: "Rename Measure...", run: () => this.renameMeasure(project, fullName) },
    ];
  }
}

/** Every line of a text moved in by some spaces. */
function indent(text: string, by: number): string {
  const pad = " ".repeat(by);
  return text.split(/\r?\n/).map((line) => (line.trim() ? pad + line : line)).join("\n");
}
