/*
 * THE CODE LIBRARY: the page's half. The host keeps the library in a local SQLite database
 * (AddInSession.Library.cs, CodeLibrary in Core); this keeps the list, the tabs' drafts and the
 * Explorer's actions.
 *
 * Code comes in with "Save to Library" (on any editor tab, and on name, Python and script rows),
 * is edited in a tab of its own and saved back with Ctrl+S, and goes out with "Insert into...":
 * a VBA item becomes a module (the host makes it), and the other kinds go through the editors
 * that already make them, which main.ts hands in as callbacks.
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { LIBRARY_FACE, LIBRARY_PROJECT, isLibraryFace, type DocumentId, type DocumentStore } from "../documents.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import { confirmDeleteLibraryItem } from "../names/nameDialogs.js";
import { LibraryStore, libraryKindLabel, type LibraryItem, type LibraryKind, type LibraryListReply, type LibraryMutationReply } from "./libraryStore.js";

/** What "Insert into..." needs from the editors that make each kind of thing. */
export interface LibraryInserters {
  /** The Excel workbooks a name, query or Python cell can go into. */
  workbooks(): string[];
  /** The VBA projects a module can go into. */
  vbaProjects(): string[];
  insertName(project: string, name: string, refersTo: string, comment: string): Promise<void>;
  insertQuery(project: string, name: string, formula: string, description: string): Promise<void>;
  insertPython(project: string, code: string): void;
  insertScript(name: string, body: string): void;
}

export interface CodeLibraryDeps {
  readonly bridge: EditorBridge;
  readonly documents: DocumentStore;
  readonly shell: () => Shell | undefined;
  readonly workspace: () => Workspace | undefined;
  readonly replaceText: (model: monaco.editor.ITextModel, text: string) => void;
  readonly prompt: (title: string, label: string, initial: string, confirm: string, submit: (value: string) => Promise<void>) => void;
  readonly reportDirty: () => void;
  readonly inserters: LibraryInserters;
}

export interface ExplorerLibraryHandlers {
  openItem(fullName: string): void;
  itemContext(fullName: string, x: number, y: number): void;
  sectionContext(x: number, y: number): void;
}

export class CodeLibrary {
  readonly store = new LibraryStore();
  private refreshSeq = 0;
  private suppressEcho = false;

  constructor(private readonly deps: CodeLibraryDeps) {}

  private request(args: Record<string, string>, body = ""): Promise<LibraryMutationReply> {
    return this.deps.bridge.requestNames(args, body) as unknown as Promise<LibraryMutationReply>;
  }

  private notify(text: string): void {
    this.deps.shell()?.notify(text);
  }

  private idOf(fullName: string): DocumentId {
    return { module: fullName, project: LIBRARY_PROJECT, face: LIBRARY_FACE };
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
    for (const item of this.store.folder()?.items ?? []) {
      const model = this.deps.documents.get(item.fullName, LIBRARY_PROJECT, LIBRARY_FACE);
      if (model && !this.store.isDirty(LIBRARY_PROJECT, item.fullName)) {
        this.adopt(model, item.content);
      }
    }
  }

  private take(reply: LibraryMutationReply | undefined): void {
    if (reply?.workbook) {
      this.store.replaceWorkbook(reply.workbook);
      this.syncCleanModels();
    }
  }

  async refresh(): Promise<void> {
    const seq = ++this.refreshSeq;
    const raw = await this.deps.bridge.requestNames({ action: "library.list" });
    if (seq !== this.refreshSeq) return;
    const reply = raw as unknown as LibraryListReply;
    if (reply && reply.ok && Array.isArray(reply.workbooks)) {
      this.store.setSnapshot(reply);
      this.syncCleanModels();
    } else if (reply?.refusal) {
      this.notify(reply.refusal);
    }
  }

  ensureModel(id: DocumentId): monaco.editor.ITextModel | null {
    if (!isLibraryFace(id)) return null;
    const item = this.store.findLibraryItem(id.module);
    const model = this.deps.documents.openLibrary(id.module, item?.kind ?? "vba", this.store.getEffective(LIBRARY_PROJECT, id.module));
    this.deps.workspace()?.setFaceDirty(id, this.store.isDirty(LIBRARY_PROJECT, id.module));
    return model;
  }

  canReopen(id: DocumentId): boolean {
    return this.store.findLibraryItem(id.module) !== undefined || this.store.isDirty(LIBRARY_PROJECT, id.module);
  }

  isDirty(id: DocumentId): boolean {
    return this.store.isDirty(LIBRARY_PROJECT, id.module);
  }

  open(fullName: string): void {
    void this.request({ action: "library.open", item: fullName }).then((reply) => {
      if (reply && reply.ok === false) {
        this.take(reply);
        if (reply.refusal) this.notify(reply.refusal);
      }
    });
  }

  onTextChanged(fullName: string, model: monaco.editor.ITextModel): void {
    if (this.suppressEcho) return;
    const dirty = this.store.setDraft(LIBRARY_PROJECT, fullName, model.getValue());
    this.deps.workspace()?.setFaceDirty(this.idOf(fullName), dirty);
    this.deps.reportDirty();
  }

  async applyDraft(fullName: string): Promise<boolean> {
    const model = this.deps.documents.get(fullName, LIBRARY_PROJECT, LIBRARY_FACE);
    const sent = model && !model.isDisposed() ? model.getValue() : this.store.getEffective(LIBRARY_PROJECT, fullName);
    const reply = await this.request({ action: "library.update", item: fullName }, JSON.stringify({ content: sent }));
    if (!reply?.ok) {
      if (reply?.workbook) this.store.replaceWorkbook(reply.workbook);
      this.notify(reply?.refusal ?? `'${fullName}' was not saved to the library.`);
      return false;
    }
    this.take(reply);
    const saved = this.store.findLibraryItem(fullName);
    const typedSince = model !== null && !model.isDisposed() && model.getValue() !== sent;
    if (typedSince && model) {
      this.store.setDraft(LIBRARY_PROJECT, fullName, model.getValue());
    } else {
      this.store.clearDraft(LIBRARY_PROJECT, fullName);
      if (model && saved) this.adopt(model, saved.content);
    }
    this.deps.workspace()?.setFaceDirty(this.idOf(fullName), this.store.isDirty(LIBRARY_PROJECT, fullName));
    this.deps.reportDirty();
    this.notify(reply.detail ?? `Saved '${fullName}' in the library.`);
    return true;
  }

  discardDraft(fullName: string): void {
    this.store.clearDraft(LIBRARY_PROJECT, fullName);
    const model = this.deps.documents.get(fullName, LIBRARY_PROJECT, LIBRARY_FACE);
    const saved = this.store.findLibraryItem(fullName);
    if (model && saved) this.adopt(model, saved.content);
    this.deps.workspace()?.setFaceDirty(this.idOf(fullName), false);
    this.deps.reportDirty();
  }

  async applyAll(): Promise<boolean> {
    for (const pending of this.store.dirtyLibraryItems()) {
      if (!(await this.applyDraft(pending.fullName))) return false;
    }
    return true;
  }

  /**
   * "Save to Library": asks for the name to keep the code under (the item's own name to start
   * with), then keeps it. A name the kind already has is saved over, with the old text kept.
   */
  saveToLibrary(kind: LibraryKind, suggestedName: string, content: string, description: string, source: string): void {
    const existing = this.store.folder()?.items.some((one) => one.kind === kind && one.name.toLowerCase() === suggestedName.toLowerCase());
    this.deps.prompt(
      `Save ${libraryKindLabel(kind)} to Library`,
      existing ? "Name (the library has one by this name: saving keeps its old text as a version)" : "Name in the library",
      suggestedName,
      "Save",
      async (raw) => {
        const name = raw.trim();
        if (!name) return;
        const reply = await this.request({ action: "library.save" }, JSON.stringify({ kind, name, content, description, source }));
        this.take(reply);
        this.notify(reply?.ok ? (reply.detail ?? `Saved '${name}' to the library.`) : (reply?.refusal ?? `'${name}' was not saved to the library.`));
      },
    );
  }

  private rename(fullName: string): void {
    if (this.store.isDirty(LIBRARY_PROJECT, fullName)) {
      this.notify(`Save or discard the changes to '${fullName}' before renaming it.`);
      return;
    }
    const item = this.store.findLibraryItem(fullName);
    this.deps.prompt("Rename Library Item", "New name", item?.name ?? fullName, "Rename", async (raw) => {
      const name = raw.trim();
      if (!name) return;
      const reply = await this.request({ action: "library.rename", item: fullName, newName: name });
      this.take(reply);
      this.notify(reply?.ok ? (reply.detail ?? `Renamed '${fullName}'.`) : (reply?.refusal ?? `'${fullName}' was not renamed.`));
    });
  }

  private async remove(fullName: string): Promise<void> {
    const item = this.store.findLibraryItem(fullName);
    if (!(await confirmDeleteLibraryItem(item?.name ?? fullName, item?.versions ?? 0))) return;
    this.store.clearDraft(LIBRARY_PROJECT, fullName);
    this.deps.reportDirty();
    const reply = await this.request({ action: "library.delete", item: fullName });
    this.take(reply);
    this.notify(reply?.ok ? (reply.detail ?? `Deleted '${fullName}'.`) : (reply?.refusal ?? `'${fullName}' was not deleted.`));
  }

  private async restore(fullName: string): Promise<void> {
    if (this.store.isDirty(LIBRARY_PROJECT, fullName)) {
      this.notify(`Save or discard the changes to '${fullName}' first.`);
      return;
    }
    const reply = await this.request({ action: "library.restore", item: fullName });
    this.take(reply);
    this.notify(reply?.ok ? (reply.detail ?? `Restored '${fullName}'.`) : (reply?.refusal ?? `'${fullName}' was not restored.`));
  }

  /** The text an insert uses: what the tab holds when it is open, else what the library holds. */
  private currentText(item: LibraryItem): string {
    return this.store.getEffective(LIBRARY_PROJECT, item.fullName);
  }

  /** A second menu at the same place: which workbook or project the item goes into. */
  private chooseTarget(x: number, y: number, targets: string[], what: string, run: (target: string) => void): void {
    if (targets.length === 0) {
      this.notify(`No open ${what} to put it in.`);
      return;
    }
    showContextMenu(x, y, targets.map((target) => ({ label: target, run: () => run(target) })));
  }

  private insertItems(item: LibraryItem, x: number, y: number): ContextMenuItem[] {
    const ins = this.deps.inserters;
    const text = (): string => this.currentText(item);
    switch (item.kind) {
      case "vba":
        return [
          { label: "Insert as Module into...", run: () => this.chooseTarget(x, y, ins.vbaProjects(), "VBA project", (project) => { void this.insertVba(item, project, 1); }) },
          { label: "Insert as Class Module into...", run: () => this.chooseTarget(x, y, ins.vbaProjects(), "VBA project", (project) => { void this.insertVba(item, project, 2); }) },
        ];
      case "name":
        return [{ label: "Define in Workbook...", run: () => this.chooseTarget(x, y, ins.workbooks(), "Excel workbook", (project) => { void ins.insertName(project, item.name, text(), item.description); }) }];
      case "pq":
        return [{ label: "Add Query to Workbook...", run: () => this.chooseTarget(x, y, ins.workbooks(), "Excel workbook", (project) => { void ins.insertQuery(project, item.name, text(), item.description); }) }];
      case "python":
        return [{ label: "New Python Cell in Workbook...", run: () => this.chooseTarget(x, y, ins.workbooks(), "Excel workbook", (project) => ins.insertPython(project, text())) }];
      case "script":
        return [{ label: "New Office Script from This...", run: () => ins.insertScript(item.name, text()) }];
      default:
        return [];
    }
  }

  private async insertVba(item: LibraryItem, project: string, componentKind: 1 | 2): Promise<void> {
    if (this.store.isDirty(LIBRARY_PROJECT, item.fullName)) {
      this.notify(`Save or discard the changes to '${item.name}' first: the module is made from what the library holds.`);
      return;
    }
    const reply = await this.request({ action: "library.insertvba", item: item.fullName, project, componentKind: String(componentKind) });
    this.notify(reply?.ok ? (reply.detail ?? `Made a module from '${item.name}'.`) : (reply?.refusal ?? `No module was made from '${item.name}'.`));
  }

  explorerHandlers(): ExplorerLibraryHandlers {
    return {
      openItem: (fullName) => this.open(fullName),
      itemContext: (fullName, x, y) => {
        const item = this.store.findLibraryItem(fullName);
        const dirty = this.store.isDirty(LIBRARY_PROJECT, fullName);
        showContextMenu(x, y, [
          { label: "Open", run: () => this.open(fullName) },
          { label: "Save to Library", enabled: dirty, run: () => { void this.applyDraft(fullName); } },
          { label: "Discard Changes", enabled: dirty, run: () => this.discardDraft(fullName) },
          {},
          ...(item ? this.insertItems(item, x, y) : []),
          {},
          { label: item && item.versions > 0 ? `Restore Previous Version (${item.versions} kept)` : "Restore Previous Version", enabled: !!item && item.versions > 0, run: () => { void this.restore(fullName); } },
          { label: "Rename...", enabled: !!item, run: () => this.rename(fullName) },
          { label: "Copy Code", enabled: !!item, run: () => { void navigator.clipboard?.writeText(item ? this.currentText(item) : "").catch(() => {}); } },
          {},
          { label: "Delete...", enabled: !!item, run: () => { void this.remove(fullName); } },
        ]);
      },
      sectionContext: (x, y) => {
        const path = this.store.folder()?.path;
        showContextMenu(x, y, [
          { label: "Reload Library", run: () => { void this.refresh().then(() => this.notify("Reloaded the code library.")); } },
          { label: "Copy Database Path", enabled: !!path, run: () => { void navigator.clipboard?.writeText(path ?? "").catch(() => {}); } },
        ]);
      },
    };
  }
}
