/*
 * RIBBON XML: the page's half. The host reads each workbook's custom UI parts from its file and
 * writes them back (AddInSession.Ribbon.cs); this keeps the parts, the tabs' drafts, the
 * pictures added or removed, and the Explorer's and the tabs' actions.
 *
 * Nothing reaches the file until the ribbon is applied (Ctrl+S, or Apply Ribbon to Excel), and
 * an apply closes and reopens the workbook, so every one is asked first, and a workbook's
 * changes - its parts and its pictures - all go in the one apply.
 *
 * Requests go over the Names channel with a "ribbon." prefix; the tabs are the item tabs with the
 * "rbx" face, under the workbook's project.
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { RIBBON_FACE, isRibbonFace, type DocumentId, type DocumentStore } from "../documents.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import { confirmApplyRibbon, confirmRemoveRibbonPart } from "../names/nameDialogs.js";
import { callbacksOf, callbacksText } from "./ribbonCallbacks.js";
import { revalidateRibbonModels, setRibbonContextProvider, validateRibbonModel, RIBBON_URI_SCHEME } from "./ribbonLanguage.js";
import { SAMPLES, sampleText, starterText } from "./ribbonSamples.js";
import {
  PART_2007,
  PART_2010,
  RibbonStore,
  kindOfPart,
  type RibbonListReply,
  type RibbonMutationReply,
} from "./ribbonStore.js";

export interface RibbonEditorDeps {
  readonly bridge: EditorBridge;
  readonly documents: DocumentStore;
  readonly shell: () => Shell | undefined;
  readonly workspace: () => Workspace | undefined;
  /** Replaces a model's text as one undoable edit. */
  readonly replaceText: (model: monaco.editor.ITextModel, text: string) => void;
  readonly prompt: (title: string, label: string, initial: string, confirm: string, submit: (value: string) => Promise<void>) => void;
  /** Tells the host whether anything holds unapplied text. */
  readonly reportDirty: () => void;
}

export interface ExplorerRibbonHandlers {
  openPart(project: string, part: string): void;
  addPart(project: string, x: number, y: number): void;
  partContext(project: string, part: string, x: number, y: number): void;
  imageContext(project: string, part: string, id: string, x: number, y: number): void;
  sectionContext(project: string, x: number, y: number): void;
}

/** The picture kinds a ribbon takes, as the file chooser offers them. */
const IMAGE_ACCEPT = ".png,.jpg,.jpeg,.gif,.bmp,.ico";
/** The largest picture taken: ribbon icons are 16 or 32 pixels, so anything near this is a mistake. */
const MOST_IMAGE_BYTES = 4 * 1024 * 1024;

export class RibbonEditor {
  readonly store = new RibbonStore();
  private refreshSeq = 0;
  private suppressEcho = false;

  constructor(private readonly deps: RibbonEditorDeps) {
    setRibbonContextProvider((model) => {
      if (model.uri.scheme !== RIBBON_URI_SCHEME) return null;
      const id = this.deps.documents.idOf(model);
      if (!id || !id.project) return null;
      return {
        kind: kindOfPart(id.module),
        images: this.store.findWorkbook(id.project) ? this.store.imagesOf(id.project, id.module).map((one) => one.id) : null,
      };
    });
    this.store.onChanged(() => revalidateRibbonModels());
  }

  private request(args: Record<string, string>, body = ""): Promise<RibbonMutationReply> {
    return this.deps.bridge.requestNames(args, body) as unknown as Promise<RibbonMutationReply>;
  }

  private notify(text: string): void {
    this.deps.shell()?.notify(text);
  }

  private idOf(project: string, part: string): DocumentId {
    return { module: part, project, face: RIBBON_FACE };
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

  /** Open tabs with nothing typed follow the file. */
  private syncCleanModels(): void {
    for (const wb of this.store.getWorkbooks()) {
      for (const part of wb.parts) {
        const model = this.deps.documents.get(part.fullName, wb.display, RIBBON_FACE);
        if (model && !this.store.isDirty(wb.display, part.fullName)) this.adopt(model, part.text);
      }
    }
  }

  private take(reply: RibbonMutationReply | undefined): void {
    if (reply?.workbook) {
      this.store.replaceWorkbook(reply.workbook);
      this.syncCleanModels();
    }
  }

  async refresh(): Promise<void> {
    const seq = ++this.refreshSeq;
    const raw = await this.deps.bridge.requestNames({ action: "ribbon.list" });
    if (seq !== this.refreshSeq) return;
    const reply = raw as unknown as RibbonListReply;
    if (reply && reply.ok && Array.isArray(reply.workbooks)) {
      this.store.setSnapshot(reply);
      this.syncCleanModels();
    }
  }

  ensureModel(id: DocumentId): monaco.editor.ITextModel | null {
    if (!isRibbonFace(id)) return null;
    const project = this.store.canonicalProject(id.project ?? "");
    const model = this.deps.documents.openRibbon(id.module, project || id.project, this.store.getEffective(project, id.module));
    this.deps.workspace()?.setFaceDirty(id, this.store.isDirty(project, id.module));
    return model;
  }

  canReopen(id: DocumentId): boolean {
    return this.store.findPart(id.project, id.module) !== undefined
      || (!!id.project && this.store.isDirty(id.project, id.module));
  }

  isDirty(id: DocumentId): boolean {
    return !!id.project && this.store.isDirty(id.project, id.module);
  }

  open(project: string, part: string): void {
    const canon = this.store.canonicalProject(project);
    const allowNew = this.store.isNewPart(canon, part);
    void this.request({ action: "ribbon.open", project: canon, part, ...(allowNew ? { allowNew: "1" } : {}) }).then((reply) => {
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
    const dirty = this.store.setDraft(canon, fullName, model.getValue());
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, fullName), dirty);
    this.deps.reportDirty();
  }

  /** The text a part will be written with: its open tab's, else its draft, else the file's. */
  private textOf(project: string, part: string): string {
    const model = this.deps.documents.get(part, project, RIBBON_FACE);
    return model && !model.isDisposed() ? model.getValue() : this.store.getEffective(project, part);
  }

  /**
   * Applies a workbook's changes, after asking: the host saves, closes, writes and reopens it.
   * True when written (or when there was nothing to write); false when refused or declined.
   */
  async applyWorkbook(project: string, ask = true): Promise<boolean> {
    const canon = this.store.canonicalProject(project);
    if (!this.store.isWorkbookDirty(canon)) return true;
    const wb = this.store.findWorkbook(canon);
    if (wb?.note) {
      this.notify(wb.note);
      return false;
    }

    // The parts' problems first: a part Office cannot read is not worth closing a workbook for.
    const pending = this.store.pendingOf(canon);
    const texts: Record<string, string> = {};
    for (const { project: p, fullName } of this.store.dirtyItems()) {
      if (p.toLowerCase() !== canon.toLowerCase() || this.store.isPartRemoved(canon, fullName)) continue;
      texts[fullName] = this.textOf(canon, fullName);
      const model = this.deps.documents.get(fullName, canon, RIBBON_FACE);
      const errors = model ? validateRibbonModel(model).filter((one) => one.severity === "error") : [];
      if (errors.length > 0) {
        this.notify(`${fullName} in ${canon} has ${errors.length} error${errors.length === 1 ? "" : "s"} (the red squiggles); fix ${errors.length === 1 ? "it" : "them"} before applying. First: ${errors[0]!.message}`);
        return false;
      }
    }

    if (ask && !(await confirmApplyRibbon(canon))) return false;

    const base: Record<string, string> = {};
    for (const part of wb?.parts ?? []) base[part.fullName] = part.hash;
    for (const name of Object.keys(texts)) base[name] ??= "";

    const sent = { ...texts };
    const reply = await this.request({ action: "ribbon.apply", project: canon }, JSON.stringify({
      texts,
      removeParts: pending.removeParts,
      addImages: pending.addImages.map((one) => ({ part: one.part, id: one.id, extension: one.extension, data: one.data })),
      removeImages: pending.removeImages,
      renameImages: pending.renameImages,
      base,
    }));
    if (!reply?.ok) {
      if (reply?.workbook) this.store.replaceWorkbook(reply.workbook);
      this.notify(reply?.refusal ?? `The ribbon of ${canon} was not applied.`);
      return false;
    }

    // Applied: what was sent is the file now. Anything typed since stays a draft.
    const typedSince = Object.entries(sent).filter(([name, text]) => this.textOf(canon, name) !== text).map(([name]) => name);
    const keep = new Map(typedSince.map((name) => [name, this.textOf(canon, name)]));
    this.store.clearWorkbook(canon);
    this.take(reply);
    for (const [name, text] of keep) this.store.setDraft(canon, name, text);
    for (const name of Object.keys(sent)) {
      this.deps.workspace()?.setFaceDirty(this.idOf(canon, name), this.store.isDirty(canon, name));
    }
    this.deps.reportDirty();
    this.notify(reply.detail ?? `Applied the ribbon to ${canon}.`);
    return true;
  }

  /** Applies every workbook with changes, one question each; false at the first not applied. */
  async applyAll(): Promise<boolean> {
    for (const project of this.store.dirtyWorkbooks()) {
      if (!(await this.applyWorkbook(project))) return false;
    }
    return true;
  }

  /** Drops everything not applied in a workbook, and shows the file's parts again. */
  discardWorkbook(project: string): void {
    const canon = this.store.canonicalProject(project);
    const parts = this.store.partsOf(canon);
    this.store.clearWorkbook(canon);
    for (const part of parts) {
      const model = this.deps.documents.get(part, canon, RIBBON_FACE);
      const saved = this.store.findPart(canon, part);
      if (model && saved) this.adopt(model, saved.text);
      this.deps.workspace()?.setFaceDirty(this.idOf(canon, part), false);
      if (!saved) void this.request({ action: "ribbon.close", project: canon, part });
    }
    this.deps.reportDirty();
  }

  /** Drops what was typed into one part (its tab's close asked to). */
  discardDraft(project: string, part: string): void {
    const canon = this.store.canonicalProject(project);
    this.store.clearDraft(canon, part);
    const model = this.deps.documents.get(part, canon, RIBBON_FACE);
    const saved = this.store.findPart(canon, part);
    if (model && saved) this.adopt(model, saved.text);
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, part), false);
    this.deps.reportDirty();
  }

  /** Adds a part, starting from a sample custom tab; one that exists already is opened. */
  addPart(project: string, part: string): void {
    const canon = this.store.canonicalProject(project);
    const wb = this.store.findWorkbook(canon);
    if (wb?.note) {
      this.notify(wb.note);
      return;
    }
    if (this.store.partsOf(canon).some((one) => one.toLowerCase() === part.toLowerCase())) {
      this.open(canon, part);
      return;
    }
    const saved = this.store.findPart(canon, part);
    this.store.startNewPart(canon, part, saved?.text ?? starterText(kindOfPart(part)));
    this.deps.reportDirty();
    this.open(canon, part);
    this.notify(`Write the ${part === PART_2007 ? "Office 2007" : "Office 2010 and later"} ribbon for ${canon}, then apply it (Ctrl+S). Applying saves, closes and reopens the workbook.`);
  }

  private async removePart(project: string, part: string): Promise<void> {
    if (!(await confirmRemoveRibbonPart(part, project))) return;
    const isNew = this.store.isNewPart(project, part);
    this.store.removePart(project, part);
    this.deps.reportDirty();
    void this.request({ action: "ribbon.close", project, part });
    this.notify(isNew
      ? `Discarded the new ${part}.`
      : `${part} goes when the ribbon of ${project} is applied (Ctrl+S).`);
  }

  /** Puts a sample into a part's tab, as one undoable edit. */
  private insertSample(project: string, part: string, x: number, y: number): void {
    const kind = kindOfPart(part);
    const items: ContextMenuItem[] = SAMPLES.filter((one) => !one.only || one.only === kind).map((sample) => ({
      label: sample.label,
      run: () => {
        const model = this.deps.documents.get(part, this.store.canonicalProject(project), RIBBON_FACE);
        if (!model) {
          this.open(project, part);
          this.notify(`Open ${part} first, then insert the sample.`);
          return;
        }
        this.deps.replaceText(model, sampleText(sample, kind));
        this.notify(`Replaced ${part} with the "${sample.label}" sample. Undo (Ctrl+Z) brings back what was there.`);
      },
    }));
    setTimeout(() => showContextMenu(x, y, items), 0);
  }

  /** Writes the callbacks the part names into the workbook's RibbonCallbacks module. */
  async generateCallbacks(project: string, part: string): Promise<void> {
    const stubs = callbacksOf(this.textOf(this.store.canonicalProject(project), part));
    if (stubs.length === 0) {
      this.notify(`${part} names no callbacks (onAction, getLabel and the like).`);
      return;
    }
    const reply = await this.request({ action: "ribbon.callbacks", project: this.store.canonicalProject(project) },
      JSON.stringify({ stubs: stubs.map((one) => ({ name: one.name, code: one.code.replace(/\n/g, "\r\n") })) }));
    this.notify(reply?.ok ? (reply.detail ?? "Added the callbacks.") : (reply?.refusal ?? "The callbacks were not added."));
  }

  private copyCallbacks(project: string, part: string): void {
    const stubs = callbacksOf(this.textOf(this.store.canonicalProject(project), part));
    if (stubs.length === 0) {
      this.notify(`${part} names no callbacks.`);
      return;
    }
    void navigator.clipboard?.writeText(callbacksText(stubs).replace(/\n/g, "\r\n"))
      .then(() => this.notify(`Copied ${stubs.length} callback${stubs.length === 1 ? "" : "s"} as VBA.`))
      .catch(() => this.notify("The clipboard did not take the callbacks."));
  }

  /** Checks a part now and says what it found. */
  validate(project: string, part: string): void {
    const canon = this.store.canonicalProject(project);
    const model = this.deps.documents.get(part, canon, RIBBON_FACE);
    if (!model) {
      this.open(canon, part);
      return;
    }
    const problems = validateRibbonModel(model);
    const errors = problems.filter((one) => one.severity === "error").length;
    const warnings = problems.length - errors;
    this.notify(problems.length === 0
      ? `${part} is well formed and matches the custom UI schema as far as xlide knows it. If the ribbon still does not show, tick File > Options > Advanced > "Show add-in user interface errors" and reopen the workbook: Excel then says why.`
      : `${part}: ${errors} error${errors === 1 ? "" : "s"}, ${warnings} warning${warnings === 1 ? "" : "s"}; the squiggles show where. First: ${problems[0]!.message}`);
  }

  /** Asks for picture files and adds them to a part, named after their files. */
  private insertIcons(project: string, part: string): void {
    const canon = this.store.canonicalProject(project);
    const input = document.createElement("input");
    input.type = "file";
    input.multiple = true;
    input.accept = IMAGE_ACCEPT;
    input.style.display = "none";
    input.addEventListener("change", () => {
      const files = [...(input.files ?? [])];
      input.remove();
      void this.addImageFiles(canon, part, files);
    });
    document.body.appendChild(input);
    input.click();
  }

  private async addImageFiles(project: string, part: string, files: File[]): Promise<void> {
    const taken = new Set(this.store.imagesOf(project, part).map((one) => one.id.toLowerCase()));
    const added: string[] = [];
    for (const file of files) {
      const extension = (file.name.split(".").pop() ?? "").toLowerCase();
      if (!IMAGE_ACCEPT.split(",").includes(`.${extension}`)) {
        this.notify(`${file.name} is not a picture a ribbon can use (.png, .jpg, .gif, .bmp or .ico).`);
        continue;
      }
      if (file.size > MOST_IMAGE_BYTES) {
        this.notify(`${file.name} is ${(file.size / 1024 / 1024).toFixed(1)} MB; a ribbon icon is a few kilobytes.`);
        continue;
      }
      let id = imageIdOf(file.name);
      for (let n = 2; taken.has(id.toLowerCase()); n++) id = `${imageIdOf(file.name)}${n}`;
      taken.add(id.toLowerCase());
      const data = await readBase64(file);
      const mime = extension === "jpg" || extension === "jpeg" ? "image/jpeg" : extension === "ico" ? "image/x-icon" : `image/${extension}`;
      this.store.addImage(project, { part, id, extension, data, dataUrl: `data:${mime};base64,${data}`, size: file.size });
      added.push(id);
    }
    this.deps.reportDirty();
    if (added.length > 0) {
      this.notify(`Added ${added.map((one) => `"${one}"`).join(", ")} to ${part}: use image="${added[0]}" on a control. They are written when the ribbon is applied.`);
    }
  }

  private renameImage(project: string, part: string, id: string): void {
    this.deps.prompt("Rename Picture", "Picture name (what image=\"...\" uses)", id, "Rename", async (raw) => {
      const name = raw.trim();
      if (!name || name === id) return;
      if (!/^[A-Za-z_][A-Za-z0-9_.-]*$/.test(name)) {
        this.notify(`"${name}" cannot name a picture: start with a letter, then letters, digits and underscores.`);
        return;
      }
      if (this.store.imagesOf(project, part).some((one) => one.id.toLowerCase() === name.toLowerCase())) {
        this.notify(`${part} already has a picture called "${name}".`);
        return;
      }
      this.store.renameImage(project, part, id, name);
      this.deps.reportDirty();
      this.notify(`Renamed "${id}" to "${name}". Change image="${id}" in the XML to match; it is written when the ribbon is applied.`);
    });
  }

  /** The Explorer's handlers. */
  explorerHandlers(): ExplorerRibbonHandlers {
    const addMenu = (project: string, x: number, y: number): void => {
      const parts = this.store.partsOf(project).map((one) => one.toLowerCase());
      showContextMenu(x, y, [
        { label: `Add Office 2010+ Part (${PART_2010})`, enabled: !parts.includes(PART_2010.toLowerCase()), run: () => this.addPart(project, PART_2010) },
        { label: `Add Office 2007 Part (${PART_2007})`, enabled: !parts.includes(PART_2007.toLowerCase()), run: () => this.addPart(project, PART_2007) },
      ]);
    };
    return {
      openPart: (project, part) => this.open(project, part),
      addPart: (project, x, y) => addMenu(project, x, y),
      partContext: (project, part, x, y) => {
        const dirty = this.store.isWorkbookDirty(project);
        showContextMenu(x, y, [
          { label: "Open", run: () => this.open(project, part) },
          { label: "Apply Ribbon to Excel", enabled: dirty, run: () => { void this.applyWorkbook(project); } },
          { label: "Discard Ribbon Changes", enabled: dirty, run: () => this.discardWorkbook(project) },
          {},
          { label: "Validate", run: () => this.validate(project, part) },
          { label: "Generate Callbacks in RibbonCallbacks", run: () => { void this.generateCallbacks(project, part); } },
          { label: "Copy Callbacks as VBA", run: () => this.copyCallbacks(project, part) },
          { label: "Insert Sample...", run: () => this.insertSample(project, part, x, y) },
          {},
          { label: "Insert Icons...", run: () => this.insertIcons(project, part) },
          { label: "Copy XML", run: () => { void navigator.clipboard?.writeText(this.textOf(this.store.canonicalProject(project), part)).catch(() => {}); } },
          {},
          { label: "Remove Part...", run: () => { void this.removePart(project, part); } },
        ]);
      },
      imageContext: (project, part, id, x, y) => {
        showContextMenu(x, y, [
          { label: "Copy Picture Name", run: () => { void navigator.clipboard?.writeText(id).catch(() => {}); } },
          { label: `Copy image="${id}"`, run: () => { void navigator.clipboard?.writeText(`image="${id}"`).catch(() => {}); } },
          {},
          { label: "Rename Picture...", run: () => this.renameImage(project, part, id) },
          {
            label: "Remove Picture",
            run: () => {
              this.store.removeImage(project, part, id);
              this.deps.reportDirty();
              this.notify(`"${id}" goes when the ribbon is applied.`);
            },
          },
        ]);
      },
      sectionContext: (project, x, y) => {
        const dirty = this.store.isWorkbookDirty(project);
        const parts = this.store.partsOf(project).map((one) => one.toLowerCase());
        showContextMenu(x, y, [
          { label: `Add Office 2010+ Part (${PART_2010})`, enabled: !parts.includes(PART_2010.toLowerCase()), run: () => this.addPart(project, PART_2010) },
          { label: `Add Office 2007 Part (${PART_2007})`, enabled: !parts.includes(PART_2007.toLowerCase()), run: () => this.addPart(project, PART_2007) },
          {},
          { label: "Apply Ribbon to Excel", enabled: dirty, run: () => { void this.applyWorkbook(project); } },
          { label: "Discard Ribbon Changes", enabled: dirty, run: () => this.discardWorkbook(project) },
          {},
          { label: "Reload Ribbon from the File", run: () => { void this.refresh().then(() => this.notify("Reloaded the ribbon XML from the workbooks' files.")); } },
        ]);
      },
    };
  }

  /** The menu a ribbon part's tab adds: what applies to the part being edited. */
  tabMenuItems(project: string, part: string, x: number, y: number): ContextMenuItem[] {
    const dirty = this.store.isWorkbookDirty(project);
    return [
      { label: "Apply Ribbon to Excel", enabled: dirty, run: () => { void this.applyWorkbook(project); } },
      { label: "Validate", run: () => this.validate(project, part) },
      { label: "Generate Callbacks in RibbonCallbacks", run: () => { void this.generateCallbacks(project, part); } },
      { label: "Copy Callbacks as VBA", run: () => this.copyCallbacks(project, part) },
      { label: "Insert Sample...", run: () => this.insertSample(project, part, x, y) },
      { label: "Insert Icons...", run: () => this.insertIcons(project, part) },
    ];
  }
}

/** A picture's name from its file's: letters, digits and underscores, starting with a letter. */
function imageIdOf(fileName: string): string {
  const stem = fileName.replace(/\.[^.]*$/, "").replace(/[^A-Za-z0-9_]+/g, "_").replace(/^_+|_+$/g, "");
  const id = /^[A-Za-z_]/.test(stem) ? stem : `img_${stem}`;
  return id.length > 0 && id !== "img_" ? id.slice(0, 64) : "icon";
}

function readBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const url = String(reader.result ?? "");
      resolve(url.slice(url.indexOf(",") + 1));
    };
    reader.onerror = () => reject(reader.error ?? new Error("unreadable"));
    reader.readAsDataURL(file);
  });
}
