/*
 * PYTHON IN EXCEL CELLS: the page's half. The host finds every =PY(...) cell and writes code back
 * (AddInSession.Python.cs); this keeps the list, the tabs' drafts and the Explorer's actions.
 *
 * Code typed into a cell's tab stays a draft until it is applied (Ctrl+S, Apply to Excel, or
 * Save when the tab closes), because applying is what makes Excel run it, in Microsoft's cloud.
 * Running it on every key would send every half-typed line. After an apply the cell shows #BUSY!
 * until the answer comes back, so the page asks about that one cell until it shows something
 * else, and then says what.
 *
 * Requests go over the Names channel with a "python." prefix; the tabs are the Names tabs with
 * the "py" face.
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import { showContextMenu } from "../contextmenu.js";
import { PYTHON_FACE, isPythonFace, type DocumentId, type DocumentStore } from "../documents.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import { confirmClearPythonCell } from "../names/nameDialogs.js";
import {
  PythonStore,
  isPythonBusy,
  isPythonError,
  type PythonListReply,
  type PythonMutationReply,
  type PythonOutput,
} from "./pythonStore.js";

export interface PythonCellsDeps {
  readonly bridge: EditorBridge;
  readonly documents: DocumentStore;
  readonly shell: () => Shell | undefined;
  readonly workspace: () => Workspace | undefined;
  /** Replaces a model's text as one undoable edit. */
  readonly replaceText: (model: monaco.editor.ITextModel, text: string) => void;
  readonly prompt: (title: string, label: string, initial: string, confirm: string, submit: (value: string) => Promise<void>) => void;
  /** Tells the host whether any name or Python cell holds unapplied text. */
  readonly reportDirty: () => void;
  /** Keeps a cell's code in the code library. */
  readonly saveToLibrary?: (name: string, code: string, source: string) => void;
}

/** How long a #BUSY! cell is watched, and how often it is asked about. */
const BUSY_WATCH_MS = 120_000;
const BUSY_POLL_MS = 1_500;

export class PythonCells {
  readonly store = new PythonStore();
  private refreshSeq = 0;
  private suppressEcho = false;
  private readonly watching = new Set<string>();
  /** When Excel last refused something here: a result arriving later must not hide it. */
  private lastRefusalAt = 0;

  constructor(private readonly deps: PythonCellsDeps) {}

  private request(args: Record<string, string>, body = ""): Promise<PythonMutationReply> {
    return this.deps.bridge.requestNames(args, body) as unknown as Promise<PythonMutationReply>;
  }

  private notify(text: string): void {
    this.deps.shell()?.notify(text);
  }

  private idOf(project: string, fullName: string): DocumentId {
    return { module: fullName, project, face: PYTHON_FACE };
  }

  /** Puts Excel's code into an open model, as Excel's own change rather than a typed one. */
  private adopt(model: monaco.editor.ITextModel, text: string): void {
    if (model.getValue() === text) return;
    this.suppressEcho = true;
    try {
      this.deps.replaceText(model, text);
    } finally {
      this.suppressEcho = false;
    }
  }

  /** Open tabs with nothing typed follow Excel: code changed in Excel's own editor shows here. */
  private syncCleanModels(): void {
    for (const wb of this.store.getWorkbooks()) {
      for (const cell of wb.cells) {
        const model = this.deps.documents.get(cell.fullName, wb.display, PYTHON_FACE);
        if (model && !this.store.isDirty(wb.display, cell.fullName)) {
          this.adopt(model, cell.code);
        }
      }
    }
  }

  private take(reply: PythonMutationReply | undefined): void {
    if (reply?.workbook) {
      this.store.replaceWorkbook(reply.workbook);
      this.syncCleanModels();
    }
  }

  async refresh(): Promise<void> {
    const seq = ++this.refreshSeq;
    const raw = await this.deps.bridge.requestNames({ action: "python.list" });
    if (seq !== this.refreshSeq) return;
    const reply = raw as unknown as PythonListReply;
    if (reply && reply.ok && Array.isArray(reply.workbooks)) {
      this.store.setSnapshot(reply);
      this.syncCleanModels();
    }
  }

  ensureModel(id: DocumentId): monaco.editor.ITextModel | null {
    if (!isPythonFace(id)) return null;
    const project = this.store.canonicalProject(id.project ?? "");
    const model = this.deps.documents.openPython(id.module, project || id.project, this.store.getEffective(project, id.module));
    this.deps.workspace()?.setFaceDirty(id, this.store.isDirty(project, id.module));
    return model;
  }

  /** A tab can come back (after a reload) while its cell holds Python, or while it is a draft. */
  canReopen(id: DocumentId): boolean {
    return this.store.findCell(id.project, id.module) !== undefined
      || (!!id.project && this.store.isDirty(id.project, id.module));
  }

  isDirty(id: DocumentId): boolean {
    return !!id.project && this.store.isDirty(id.project, id.module);
  }

  open(project: string, fullName: string, allowEmpty = false): void {
    const canon = this.store.canonicalProject(project);
    void this.request({ action: "python.open", project: canon, cell: fullName, ...(allowEmpty ? { allowEmpty: "1" } : {}) })
      .then((reply) => {
        if (reply && reply.ok === false && reply.refusal) {
          this.notify(reply.refusal);
          void this.refresh();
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

  /** Sends one cell's draft to Excel. True when Excel took it (or there was nothing to send). */
  async applyDraft(project: string, fullName: string): Promise<boolean> {
    const canon = this.store.canonicalProject(project);
    const model = this.deps.documents.get(fullName, canon, PYTHON_FACE);
    const sent = model && !model.isDisposed() ? model.getValue() : this.store.getEffective(canon, fullName);
    const reply = await this.request({ action: "python.update", project: canon, cell: fullName }, JSON.stringify({ code: sent }));
    this.take(reply);
    if (!reply?.ok) {
      this.lastRefusalAt = Date.now();
      this.notify(reply?.refusal ?? `Excel did not take the code for ${fullName}.`);
      return false;
    }

    const typedSince = model !== null && !model.isDisposed() && model.getValue() !== sent;
    if (typedSince && model) {
      this.store.setDraft(canon, fullName, model.getValue());
    } else {
      this.store.clearDraft(canon, fullName);
      const saved = this.store.findCell(canon, fullName)?.code;
      if (model && saved !== undefined) {
        this.adopt(model, saved);
      }
    }
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, fullName), this.store.isDirty(canon, fullName));
    this.deps.reportDirty();
    this.notify(reply.detail ?? `Applied ${fullName}.`);
    this.watchWhileBusy(canon, fullName);
    return true;
  }

  discardDraft(project: string, fullName: string): void {
    const canon = this.store.canonicalProject(project);
    this.store.clearDraft(canon, fullName);
    const model = this.deps.documents.get(fullName, canon, PYTHON_FACE);
    const saved = this.store.findCell(canon, fullName)?.code;
    if (model && saved !== undefined) {
      this.adopt(model, saved);
    }
    this.deps.workspace()?.setFaceDirty(this.idOf(canon, fullName), false);
    this.deps.reportDirty();
  }

  /** Applies every cell with a draft, in order; false at the first Excel refuses. */
  async applyAll(): Promise<{ ok: boolean; project?: string }> {
    let project: string | undefined;
    for (const pending of this.store.dirtyCells()) {
      if (!(await this.applyDraft(pending.project, pending.fullName))) {
        return { ok: false };
      }
      project ??= pending.project;
    }
    return { ok: true, ...(project ? { project } : {}) };
  }

  /**
   * Asks about a cell while it shows #BUSY!, then says what it shows. Excel's answer comes back
   * from the cloud in its own time; without this the tree would show #BUSY! until something
   * else happened to refresh it.
   */
  private watchWhileBusy(project: string, fullName: string): void {
    const key = `${project.toLowerCase()}\0${fullName.toLowerCase()}`;
    if (this.watching.has(key)) return;
    const cell = this.store.findCell(project, fullName);
    if (!cell) return;
    if (!isPythonBusy(cell.shown)) {
      this.sayResult(fullName, cell.shown);
      return;
    }

    this.watching.add(key);
    const started = Date.now();
    // A refusal said after this watch began stays on screen: the result is in the tree anyway.
    const stillWorthSaying = (): boolean => this.lastRefusalAt < started;
    const tick = async (): Promise<void> => {
      const reply = await this.request({ action: "python.peek", project, cell: fullName });
      const shown = reply?.ok ? reply.shown : undefined;
      if (reply?.ok && !isPythonBusy(shown)) {
        this.watching.delete(key);
        // Its answer may have changed the cells after it, which run in turn: read them all again.
        await this.refresh();
        if (stillWorthSaying()) this.sayResult(fullName, shown);
        return;
      }
      if (!reply?.ok || Date.now() - started > BUSY_WATCH_MS) {
        this.watching.delete(key);
        if (reply?.ok && stillWorthSaying()) {
          this.notify(`${fullName} still shows #BUSY! after ${Math.round(BUSY_WATCH_MS / 1000)} seconds. It shows here when Excel has its answer.`);
        }
        return;
      }
      setTimeout(() => { void tick(); }, BUSY_POLL_MS);
    };
    setTimeout(() => { void tick(); }, BUSY_POLL_MS);
  }

  private sayResult(fullName: string, shown: string | null | undefined): void {
    if (shown === undefined || shown === null) return;
    if (isPythonError(shown)) {
      this.notify(shown.trim() === "#PYTHON!"
        ? `${fullName} shows #PYTHON!: the code raised an error. Excel's Python diagnostics pane has Python's message.`
        : `${fullName} shows ${shown}.`);
      return;
    }
    this.notify(`${fullName} shows ${shown.length > 80 ? `${shown.slice(0, 80)}...` : shown}.`);
  }

  /** New Python Cell: asks which cell, starting from the one selected in Excel. */
  async newCell(project: string, code = ""): Promise<void> {
    const canon = this.store.canonicalProject(project);
    const suggestion = await this.request({ action: "python.check", project: canon, cell: "" });
    const initial = suggestion?.cell ?? "Sheet1!A1";
    this.deps.prompt("New Python Cell", "Cell (Sheet1!B2), empty or already Python", initial, "Open", async (raw) => {
      const asked = raw.trim();
      if (!asked) return;
      const check = await this.request({ action: "python.check", project: canon, cell: asked });
      if (!check?.ok || !check.cell) {
        this.notify(check?.refusal ?? `${asked} cannot take Python.`);
        return;
      }
      if (check.empty === false) {
        // It holds Python already: open what is there rather than start over.
        this.open(canon, check.cell);
        return;
      }
      this.store.startNewCell(canon, check.cell, code);
      this.deps.reportDirty();
      this.open(canon, check.cell, true);
      this.notify(`Write the Python for ${check.cell}, then apply it (Ctrl+S). Excel runs it when it is applied.`);
    });
  }

  private async setOutput(project: string, fullName: string, output: PythonOutput): Promise<void> {
    const reply = await this.request({ action: "python.update", project, cell: fullName }, JSON.stringify({ output }));
    this.take(reply);
    this.notify(reply?.ok ? (reply.detail ?? `${fullName} changed.`) : (reply?.refusal ?? `${fullName} did not change.`));
    if (reply?.ok) this.watchWhileBusy(project, fullName);
  }

  private async clear(project: string, fullName: string): Promise<void> {
    if (!(await confirmClearPythonCell(fullName, project))) return;
    this.store.clearDraft(project, fullName);
    this.deps.reportDirty();
    const reply = await this.request({ action: "python.clear", project, cell: fullName });
    this.take(reply);
    this.notify(reply?.ok ? (reply.detail ?? `Cleared ${fullName}.`) : (reply?.refusal ?? `${fullName} was not cleared.`));
  }

  private async show(project: string, fullName: string): Promise<void> {
    const reply = await this.request({ action: "python.show", project, cell: fullName });
    if (!reply?.ok) this.notify(reply?.refusal ?? `Excel could not go to ${fullName}.`);
  }

  /** The Explorer's handlers: open, make, the cell's menu and the folder's. */
  explorerHandlers(): {
    openCell(project: string, fullName: string): void;
    newCell(project: string): void;
    cellContext(project: string, fullName: string, x: number, y: number): void;
    sectionContext(project: string, x: number, y: number): void;
  } {
    return {
      openCell: (project, fullName) => this.open(project, fullName),
      newCell: (project) => { void this.newCell(project); },
      cellContext: (project, fullName, x, y) => {
        const cell = this.store.findCell(project, fullName);
        const dirty = this.store.isDirty(project, fullName);
        showContextMenu(x, y, [
          { label: "Open", run: () => this.open(project, fullName) },
          { label: "Apply to Excel", enabled: dirty, run: () => { void this.applyDraft(project, fullName); } },
          { label: "Discard Changes", enabled: dirty, run: () => this.discardDraft(project, fullName) },
          {},
          { label: "Return Python Object", enabled: !!cell, checked: cell?.output === 1, run: () => { void this.setOutput(project, fullName, 1); } },
          { label: "Return Excel Values", enabled: !!cell, checked: cell?.output === 0, run: () => { void this.setOutput(project, fullName, 0); } },
          {},
          { label: "Show in Excel", run: () => { void this.show(project, fullName); } },
          { label: "Copy Cell Address", run: () => { void navigator.clipboard?.writeText(fullName).catch(() => {}); } },
          { label: "Copy Code", enabled: !!cell, run: () => { void navigator.clipboard?.writeText(cell?.code ?? "").catch(() => {}); } },
          { label: "Save to Library...", enabled: !!cell && !!this.deps.saveToLibrary, run: () => this.deps.saveToLibrary?.(fullName, this.store.getEffective(project, fullName), project) },
          {},
          { label: "Clear Cell...", enabled: !!cell, run: () => { void this.clear(project, fullName); } },
        ]);
      },
      sectionContext: (project, x, y) => {
        showContextMenu(x, y, [
          { label: "New Python Cell...", run: () => { void this.newCell(project); } },
          {},
          { label: "Reload Python Cells from Excel", run: () => { void this.refresh().then(() => this.notify("Reloaded the Python cells from Excel.")); } },
        ]);
      },
    };
  }
}
