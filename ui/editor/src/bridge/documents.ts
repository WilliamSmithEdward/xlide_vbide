import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  HISTORY_URI_SCHEME,
  docKeyOf,
  isPowerQueryFace,
  type DocumentId,
  type DocumentStore,
} from "../documents.js";
import { takeFormattingMark } from "../format.js";
import { isImmediateModel } from "../immediateentry.js";
import { widenIfEmpty } from "../markerspan.js";
import { getModelMParse } from "../powerquery/mLanguage.js";
import { PQ_MODAL_URI_SCHEME } from "../powerquery/pqmodal.js";
import { procedureAt, scanProceduresLines, type ProcedureRange } from "../procedureat.js";
import type { Shell } from "../shell.js";
import { visualColumnAt } from "../visualcolumn.js";
import type { Workspace } from "../workspace.js";
import { fromMonacoRange, MARKER_OWNER, markersEqual, SEVERITY } from "../bridgeHelpers.js";
import type { HostLocation, HostMarker, HostTextChange, HostTransport } from "../bridgeTypes.js";
import { shouldPreserveControlFocus } from "./focusGuard.js";

export interface PendingCaret {
  module: string;
  project: string | null;
  line: number;
  column: number;
  selectLine: boolean;
  end?: { line: number; column: number };
  preserveFocus?: boolean;
}

export interface DocumentSyncHooks {
  readonly transport: HostTransport;
  readonly documents: DocumentStore;
  getShell(): Shell | null;
  getWorkspace(): Workspace | null;
  activeEditor(): monaco.editor.IStandaloneCodeEditor | null;
  trace(text: string): void;
  onModelAdopted(id: DocumentId, model: monaco.editor.ITextModel): void;
  onDocumentTextChanged(module: string, project: string | null): void;
  onPowerQueryTextChanged(
    queryName: string,
    project: string | null,
    model: monaco.editor.ITextModel,
  ): void;
  onModelLinesChanged?(id: DocumentId, model: monaco.editor.ITextModel): void;
  onClearAll(): void;
}

/**
 * Manages live document text synchronization, host sequence tracking, Monaco markers,
 * pending caret navigation, and cached procedure/Power Query outlines.
 */
export class BridgeDocumentSync {
  private readonly hooks: DocumentSyncHooks;

  /**
   * The squiggles the host last sent, per document.
   *
   * Kept because replacing a model's text drags every marker to the end of the replacement.
   * Markers are anchored to positions in the text, and a whole-document edit is, as far as the
   * editor is concerned, the entire text being deleted and different text arriving: everything
   * anchored inside it collapses to one point. They are set again afterwards, at the positions the
   * host gave, which are still correct because the text either did not change or changed only in
   * ways that do not move lines.
   */
  private readonly markersByDoc = new Map<string, HostMarker[]>();

  /** Monotonic counters over locally originated edits, one per document. */
  private readonly revisions = new Map<string, number>();

  /**
   * The number of the last text the host sent each document, an open or a sync. Every edit is
   * stamped with it, so the host can tell an edit made against the text it holds from one typed
   * while a newer text was on its way, whose ranges point into text it has replaced (#105).
   */
  private readonly hostSeqs = new Map<string, number>();

  /** Echo suppression: true while a host edit is being written into the model. */
  private applyingHostEdit = false;

  /** Models currently applying VBE-adopted line rewrites so the host marks them cleanly without re-dirtying (#658). */
  private readonly adoptingModels = new WeakSet<monaco.editor.ITextModel>();

  /**
   * A caret waiting for its module to be shown; applied when the active document matches. With
   * an `end` it lands as a selection from the caret to there.
   */
  private pendingCaret: PendingCaret | null = null;

  /**
   * One stub gesture awaiting its landing: when the host's next setCaret arrives - the stub's
   * real line - the bridge routes it through navigate, which fronts the CODE face and focuses
   * the Sub. Set by the designer's eventStub dep; consumed by the first setCaret after it.
   */
  private stubReveal: { module: string; project: string | null; expiresAt: number } | null = null;

  /** Documents asked for and not yet arrived, so a second ask joins the first. */
  private readonly pendingDocuments = new Map<string, Promise<monaco.editor.ITextModel | null>>();

  /** Callbacks waiting on a document's text, by document key. */
  private readonly documentWaiters = new Map<string, () => void>();

  /**
   * The procedures of a model's text, scanned once per version. A caret moves far more often
   * than the text changes, and a 65,000-line module is not re-read for each arrow key.
   */
  private readonly procedureIndex = new WeakMap<
    monaco.editor.ITextModel,
    { version: number; ranges: ProcedureRange[] }
  >();

  private readonly pqOutlineIndex = new WeakMap<
    monaco.editor.ITextModel,
    {
      version: number;
      outline: readonly { name: string; line: number; endLine: number }[];
    }
  >();

  private caretRescanTimer: ReturnType<typeof setTimeout> | undefined;

  constructor(hooks: DocumentSyncHooks) {
    this.hooks = hooks;
  }

  get isApplyingHostEdit(): boolean {
    return this.applyingHostEdit;
  }

  pendingDocumentKeys(): string[] {
    return [...this.pendingDocuments.keys()];
  }

  onModelCreated(id: DocumentId, model: monaco.editor.ITextModel): void {
    if (!isPowerQueryFace(id)) {
      const key = docKeyOf(id.module, id.project);
      this.revisions.set(key, 0);
      const cached = this.markersByDoc.get(key);
      if (cached && cached.length > 0) {
        this.applyMarkers(model, cached);
      }
    }
    model.onDidChangeContent((event) =>
      this.onModelContentChanged(this.hooks.documents.idOf(model) ?? id, model, event),
    );
  }

  onModelClosing(id: DocumentId): void {
    if (!isPowerQueryFace(id)) {
      const key = docKeyOf(id.module, id.project);
      this.revisions.delete(key);
      this.markersByDoc.delete(key);
      this.hostSeqs.delete(key);
    }
  }

  dispose(): void {
    if (this.caretRescanTimer !== undefined) {
      window.clearTimeout(this.caretRescanTimer);
      this.caretRescanTimer = undefined;
    }
  }

  /** Clears a pending stub reveal if switching to another module or on notice refusal. */
  clearStubReveal(unlessModule?: string): void {
    if (!this.stubReveal) {
      return;
    }
    if (
      unlessModule === undefined ||
      this.stubReveal.module.toLowerCase() !== unlessModule.toLowerCase()
    ) {
      this.stubReveal = null;
    }
  }

  expectStubReveal(module: string, project: string | null): void {
    this.stubReveal = { module, project, expiresAt: Date.now() + 8000 };
  }

  consumeStubReveal(module: string | undefined): { module: string; project: string | null } | null {
    if (!this.stubReveal) {
      return null;
    }
    const reveal = this.stubReveal;
    this.stubReveal = null;
    const matchesTarget =
      module === undefined || module.toLowerCase() === reveal.module.toLowerCase();
    if (Date.now() <= reveal.expiresAt && matchesTarget) {
      return { module: reveal.module, project: reveal.project };
    }
    return null;
  }

  setPendingCaret(caret: PendingCaret): void {
    this.pendingCaret = caret;
  }

  /**
   * Asks the host to go to a place: a finding, or a procedure picked in the tree. The host
   * shows the module and moves the native caret; the surface's own caret is placed here, the
   * moment the module is the one showing, so the click ends with the cursor at the target and
   * the editor focused, ready to type. A procedure asks for its whole line, so where the block
   * starts is visible at a glance.
   */
  navigate(
    module: string,
    line: number,
    column: number,
    selectLine = false,
    project?: string,
    endColumn?: number,
  ): void {
    this.pendingCaret = {
      module,
      project: project ?? null,
      line,
      column,
      selectLine,
      ...(endColumn !== undefined && endColumn > column
        ? { end: { line, column: endColumn } }
        : {}),
    };
    this.hooks.transport.post({
      type: "navigate",
      module,
      line,
      column,
      ...(endColumn !== undefined && endColumn > column ? { endColumn } : {}),
      ...(project ? { project } : {}),
    });
    this.applyPendingCaret();
  }

  /**
   * Places the waiting caret if the shown module is the one it belongs to. A navigation that
   * named no project matches the module by name alone - a finding that could not say still
   * navigates - and one that named it must match both parts.
   */
  applyPendingCaret(): void {
    const pending = this.pendingCaret;
    const editor = this.hooks.activeEditor();
    const model = editor?.getModel() ?? null;
    if (!pending || !model || this.hooks.getWorkspace()?.activeDocument()?.face) {
      return;
    }

    const shown = this.hooks.documents.idOf(model);
    if (
      !shown ||
      shown.module.toLowerCase() !== pending.module.toLowerCase() ||
      (pending.project !== null &&
        (shown.project ?? "").toLowerCase() !== pending.project.toLowerCase())
    ) {
      return;
    }

    this.pendingCaret = null;
    if (!editor) {
      return;
    }

    const line = Math.min(Math.max(pending.line, 1), model.getLineCount());
    const column = Math.min(Math.max(pending.column, 1), model.getLineMaxColumn(line));
    if (pending.selectLine) {
      editor.setSelection(new monaco.Selection(line, 1, line, model.getLineMaxColumn(line)));
    } else if (pending.end) {
      const endLine = Math.min(Math.max(pending.end.line, line), model.getLineCount());
      const endColumn = Math.min(Math.max(pending.end.column, 1), model.getLineMaxColumn(endLine));
      editor.setSelection(new monaco.Selection(line, column, endLine, endColumn));
    } else {
      editor.setPosition({ lineNumber: line, column });
    }
    editor.revealLineInCenterIfOutsideViewport(line);
    if (
      !pending.preserveFocus ||
      !shouldPreserveControlFocus(document.activeElement, editor.getDomNode())
    ) {
      editor.focus();
    }
  }

  /** The model a host location names, or null when that module has no tab open. */
  modelForLocation(location: HostLocation): monaco.editor.ITextModel | null {
    return this.hooks.documents.get(location.module, location.project ?? null);
  }

  /**
   * Makes sure the page has a module's text, asking the host if it does not.
   *
   * The page holds a module's text once it has been ACTIVATED - not because its pane is open - so
   * a workspace opened onto eight modules holds one. Anything that DRAWS a module without going
   * to it needs this: the editor's peek window resolves each result to a model, and with no model
   * it draws an empty window (2026-08-07).
   *
   * Resolves with whatever the page has when it settles, including null: a module that cannot be
   * read is one result that will not preview, not a reason to answer nothing.
   */
  ensureDocument(module: string, project: string | null): Promise<monaco.editor.ITextModel | null> {
    const held = this.hooks.documents.get(module, project);
    if (held) {
      return Promise.resolve(held);
    }

    const key = docKeyOf(module, project);
    const already = this.pendingDocuments.get(key);
    if (already) {
      return already;
    }

    const waiting = new Promise<monaco.editor.ITextModel | null>((resolve) => {
      const timer = setTimeout(() => {
        this.documentWaiters.delete(key);
        this.pendingDocuments.delete(key);
        resolve(this.hooks.documents.get(module, project));
      }, 4000);

      this.documentWaiters.set(key, () => {
        clearTimeout(timer);
        this.documentWaiters.delete(key);
        this.pendingDocuments.delete(key);
        resolve(this.hooks.documents.get(module, project));
      });

      this.hooks.transport.post({
        type: "requestDocument",
        module,
        ...(project ? { project } : {}),
      });
    });

    this.pendingDocuments.set(key, waiting);
    return waiting;
  }

  /**
   * How many text models exist in the page, against how many documents are open.
   *
   * The two must match. A model that outlives the document it belonged to is the leak this
   * surface is most likely to grow - models are created per open module and disposed when
   * its pane closes, and nothing else would notice one that stayed. Monaco is bundled
   * rather than global, so a probe cannot count them without this.
   */
  modelCensus(): { models: number; documents: number } {
    // A past-version tab's model is not a document: it lives and dies with its tab, which the
    // host lists, and counting it here would read every open history tab as a leaked module.
    // Nor is the Immediate entry line's (#97): one model for the page's life, never a module.
    return {
      models: monaco.editor
        .getModels()
        .filter(
          (model) =>
            model.uri.scheme !== HISTORY_URI_SCHEME &&
            model.uri.scheme !== PQ_MODAL_URI_SCHEME &&
            !isImmediateModel(model),
        ).length,
      documents: this.hooks.documents.all().length,
    };
  }

  /** Shows the empty workspace: every pane is closed and the editor should say so. */
  clearDocuments(): void {
    this.markersByDoc.clear();
    this.hostSeqs.clear();
    this.hooks.onClearAll();

    this.applyingHostEdit = true;
    try {
      this.hooks.getWorkspace()?.clear();
      this.hooks.documents.clear();
    } finally {
      this.applyingHostEdit = false;
    }

    this.pendingCaret = null;
    this.hooks.getShell()?.setWorkspaceEmpty(true);
  }

  /**
   * A module is open: its model exists from here until its pane closes. Idempotent - a model
   * that already exists adopts the text in place (the host re-opens everything after a page
   * reload, and re-sends a clean document whose module changed underneath), keeping its undo
   * stack and caret. Which group shows it is the workspace's business, decided when the tab
   * list arrives.
   */
  openDocument(moduleName: string, project: string | null, text: string): void {
    let adoptedExisting = false;
    this.hooks.documents.open(moduleName, project, text, (model, adopted) => {
      adoptedExisting = true;
      this.adoptText(model, adopted);
    });
    this.hooks.getShell()?.setWorkspaceEmpty(false);

    // A group left with nothing to show asked for this; now it can.
    this.hooks.getWorkspace()?.documentOpened(moduleName, project);
    this.applyPendingCaret();

    // If a new model arrived after an outline request raced it, let Explorer and Outline refresh (#562).
    if (!adoptedExisting) {
      this.hooks.onDocumentTextChanged(moduleName, project);
    }

    // And anything that asked for the text itself rather than for a tab.
    this.documentWaiters.get(docKeyOf(moduleName, project))?.();
  }

  /**
   * Adopts the host's version of a document in place.
   *
   * The host owns the text; this surface is a view of it. When the two differ the host is right,
   * and the difference is usually its own doing: it respells keywords as it takes a module in.
   *
   * Applied as one edit rather than by setting the value, so the undo stack survives and the
   * caret stays where the developer left it. Setting the value discards both, and doing that
   * while somebody is typing moves them to the top of the module mid-word.
   */
  private adoptText(model: monaco.editor.ITextModel, text: string): void {
    const showing = this.hooks.getWorkspace()?.editorShowing(model) ?? null;
    const selections = showing?.getSelections() ?? null;

    this.applyingHostEdit = true;
    try {
      // ITS OWN UNDO STEP. Monaco appends an edit to the last undo element while that element
      // is open, and nothing here ever closed one, so a host edit landing after another host
      // edit shared its step: a module's first text after its pane opened, then the members a
      // refactor wrote, and one Ctrl+Z after the refactor emptied the module
      // (implement-interface.mjs, 2026-09-08). Closed on both sides, a host edit undoes alone,
      // and whatever was typed before it stays a step of its own.
      model.pushStackElement();
      model.pushEditOperations(
        selections,
        [{ range: model.getFullModelRange(), text, forceMoveMarkers: false }],
        () => selections,
      );
      model.pushStackElement();
    } finally {
      this.applyingHostEdit = false;
    }

    if (showing && selections) {
      // Clamped by Monaco to the new text, so a position past the end lands at the end rather
      // than being rejected.
      showing.setSelections(selections);
    }

    const adoptedId = this.hooks.documents.idOf(model);
    if (adoptedId) {
      this.hooks.onModelAdopted(adoptedId, model);
      this.hooks.onDocumentTextChanged(adoptedId.module, adoptedId.project);
      // Set again, because replacing the text collapsed them all onto its end. Without this a
      // defect reported on line six is drawn under the last line of the module.
      this.applyMarkers(
        model,
        this.markersByDoc.get(docKeyOf(adoptedId.module, adoptedId.project)) ?? [],
      );
    }
  }

  noteHostSeq(moduleName: string, project: string | null, seq: number | undefined): void {
    if (typeof seq === "number") {
      this.hostSeqs.set(docKeyOf(moduleName, project), seq);
    }
  }

  /**
   * The VBE's own spelling of lines it has just been given: it respaces operators, closes a string
   * left open at the end of a line, writes `1.0` as `1#` and `?` as `Print`, as the native editor
   * shows the moment a line is left. Applied line by line, and only where the line still reads
   * exactly what was written and the caret is not on it, so nothing typed since is touched. It
   * goes through the ordinary edit path, which carries it to the host's copy and the engine's.
   */
  adoptLines(
    moduleName: string,
    project: string | null,
    seq: number,
    lines: { line: number; expected: string; text: string }[],
  ): void {
    const model = this.hooks.documents.get(moduleName, project);
    if (!model || model.isDisposed() || this.hostSeqs.get(docKeyOf(moduleName, project)) !== seq) {
      return;
    }

    const caretLines = new Set<number>();
    const workspace = this.hooks.getWorkspace();
    const showing = workspace?.editorShowing(model) ?? null;
    const isActiveCodeEditor =
      showing !== null &&
      showing === workspace?.activeEditor() &&
      workspace?.activeDocument()?.face === undefined;
    if (isActiveCodeEditor) {
      for (const selection of showing.getSelections() ?? []) {
        for (let line = selection.startLineNumber; line <= selection.endLineNumber; line++) {
          caretLines.add(line);
        }
      }
    }

    const edits = lines
      .filter(
        (one) =>
          one.line >= 1 &&
          one.line <= model.getLineCount() &&
          !caretLines.has(one.line) &&
          model.getLineContent(one.line) === one.expected,
      )
      .map((one) => ({
        range: new monaco.Range(one.line, 1, one.line, model.getLineMaxColumn(one.line)),
        text: one.text,
      }));
    if (edits.length === 0) {
      return;
    }

    const selections = showing?.getSelections() ?? null;
    this.adoptingModels.add(model);
    try {
      model.pushEditOperations(selections, edits, () => selections);
    } finally {
      this.adoptingModels.delete(model);
    }
  }

  /** The host has lost track of a document's text and asks for all of it. */
  resendDocument(moduleName: string, project: string | null): void {
    const model = this.hooks.documents.get(moduleName, project);
    const seq = this.hostSeqs.get(docKeyOf(moduleName, project));
    if (!model || model.isDisposed() || seq === undefined) {
      return;
    }
    this.hooks.trace(
      `resendDocument: ${moduleName}, ${model.getValueLength()} character(s) against text ${seq}`,
    );
    this.hooks.transport.post({
      type: "documentText",
      moduleName,
      ...(project === null ? {} : { project }),
      seq,
      text: model.getValue(),
    });
  }

  syncDocument(moduleName: string, project: string | null, text: string): void {
    const model = this.hooks.documents.get(moduleName, project);
    if (model && model.getValue() !== text) {
      this.adoptText(model, text);
    }
  }

  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextLow = newProject.trim().toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }
    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextLow}\0`;
    const rekeyMap = <T>(map: Map<string, T>): void => {
      for (const [k, val] of [...map]) {
        if (k.startsWith(prefix)) {
          map.delete(k);
          map.set(`${nextPrefix}${k.slice(prefix.length)}`, val);
        }
      }
    };
    rekeyMap(this.revisions);
    rekeyMap(this.markersByDoc);
    rekeyMap(this.hostSeqs);
    rekeyMap(this.pendingDocuments);
    if (this.stubReveal && (this.stubReveal.project ?? "").toLowerCase() === oldLow) {
      this.stubReveal = { ...this.stubReveal, project: newProject.trim() };
    }
  }

  private onModelContentChanged(
    id: DocumentId,
    model: monaco.editor.ITextModel,
    event: monaco.editor.IModelContentChangedEvent,
  ): void {
    if (model.isDisposed() || this.applyingHostEdit) {
      return;
    }
    if (!isPowerQueryFace(id)) {
      this.hooks.onModelLinesChanged?.(id, model);
    }

    if (isPowerQueryFace(id)) {
      if (model === this.hooks.activeEditor()?.getModel()) {
        this.scheduleCaretRescan();
      }
      this.hooks.onPowerQueryTextChanged(id.module, id.project, model);
      return;
    }

    const key = docKeyOf(id.module, id.project);
    const revision = (this.revisions.get(key) ?? 0) + 1;
    const hostSeq = this.hostSeqs.get(key);
    this.revisions.set(key, revision);

    // The procedure under a still caret can change with the text above it; debounce so typing in
    // large modules does not rescan every line on each keystroke.
    if (model === this.hooks.activeEditor()?.getModel()) {
      this.scheduleCaretRescan();
    }
    this.hooks.onDocumentTextChanged(id.module, id.project);

    // Monaco reports changes bottom-up so that earlier ranges stay valid; the order is
    // preserved here and the host must apply them in the same order.
    const changes: HostTextChange[] = event.changes.map((change) => ({
      ...fromMonacoRange(change.range),
      text: change.text,
    }));

    // The changes are the message, for every module at every size; the host rebuilds its
    // shadow by applying them. Small modules used to ship their whole text as well and the
    // host preferred that copy, which quietly inverted the coverage: the rebuild - the path
    // whose drift would corrupt the write-back - ran only above 64,000 characters, where
    // nothing tested it, while every keystroke paid an O(document) build, serialize and
    // parse for information the ranges already carry (the audit's C14, measured 2026-08-12:
    // 88ms against 68ms for the same typing). The length rides along so a divergence is
    // seen the moment it happens rather than believed impossible. The message names its
    // document (decision 12): the edit belongs to the module it changed, whichever editor
    // made it.
    // WHERE THE CHANGE CAME FROM, when it was not the keyboard. The host holds back findings
    // about a line while it is being typed, and tells typing from anything else by the shape of
    // the change: one line, no newline. A format that moves a single line has that shape, and
    // running one made the squiggle on that line vanish until the caret was moved off it. The
    // editor's change event carries no source, so the formatter marks its own edit.
    const editSource: "format" | "adopt" | undefined = this.adoptingModels.has(model)
      ? "adopt"
      : takeFormattingMark(model)
        ? "format"
        : undefined;

    this.hooks.transport.post({
      type: "contentChanged",
      moduleName: id.module,
      ...(id.project === null ? {} : { project: id.project }),
      revision,
      changes,
      fullLength: model.getValueLength(),
      ...(hostSeq === undefined ? {} : { seq: hostSeq }),
      ...(editSource === undefined ? {} : { source: editSource }),
    });
  }

  private scheduleCaretRescan(): void {
    if (this.caretRescanTimer !== undefined) {
      clearTimeout(this.caretRescanTimer);
    }
    this.caretRescanTimer = setTimeout(() => {
      this.caretRescanTimer = undefined;
      this.announceCaret();
    }, 250);
  }

  /** The procedures of a model's text as it stands, scanned once per text version. */
  proceduresIn(model: monaco.editor.ITextModel): readonly ProcedureRange[] {
    return this.proceduresOf(model);
  }

  private proceduresOf(model: monaco.editor.ITextModel): ProcedureRange[] {
    const version = model.getVersionId();
    const held = this.procedureIndex.get(model);
    if (held && held.version === version) {
      return held.ranges;
    }
    const ranges = scanProceduresLines(model.getLineCount(), (line) => model.getLineContent(line));
    this.procedureIndex.set(model, { version, ranges });
    return ranges;
  }

  /**
   * Tells the shell where the caret is and which procedure that is in, from the active editor.
   *
   * Three things move the answer and all three come here: the caret, the text under a still
   * caret (a Sub renamed above it), and the active editor itself. A designer face is a form's
   * markup and has no procedures, so it reports none.
   */
  announceCaret(tellHost = false): void {
    const shell = this.hooks.getShell();
    const activeDoc = this.hooks.getWorkspace()?.activeDocument();
    if (activeDoc && isPowerQueryFace(activeDoc)) {
      const editor = this.hooks.activeEditor();
      const model = editor?.getModel() ?? null;
      const position = editor?.getPosition() ?? null;
      if (!editor || !model || !position) {
        if (this.caretRescanTimer !== undefined) {
          clearTimeout(this.caretRescanTimer);
          this.caretRescanTimer = undefined;
        }
        shell?.setPowerQueryCaret(null, null, 1, null);
        return;
      }
      const version = model.getVersionId();
      const cached = this.pqOutlineIndex.get(model);
      let outline: readonly { name: string; line: number; endLine: number }[];
      if (!cached || cached.version === version || !tellHost) {
        if (this.caretRescanTimer !== undefined) {
          clearTimeout(this.caretRescanTimer);
          this.caretRescanTimer = undefined;
        }
        if (cached && cached.version === version) {
          outline = cached.outline;
        } else {
          outline = getModelMParse(model).outline;
          this.pqOutlineIndex.set(model, { version, outline });
        }
      } else {
        // Text version moved while typing: reuse the cached outline now and let caretRescanTimer
        // refresh after typing pauses instead of re-lexing/re-parsing on every character.
        outline = cached.outline;
        if (this.caretRescanTimer === undefined) {
          this.scheduleCaretRescan();
        }
      }
      let activeStepName: string | null = null;
      let activeStepLine = position.lineNumber;
      for (const item of outline) {
        if (position.lineNumber >= item.line && position.lineNumber <= item.endLine) {
          activeStepName = item.name;
          activeStepLine = item.line;
          break;
        }
      }
      shell?.setPowerQueryCaret(
        activeDoc.project,
        activeDoc.module,
        activeStepLine,
        activeStepName,
        position.lineNumber,
      );
      const selection = editor.getSelection() ?? monaco.Selection.fromPositions(position, position);
      let selectedChars = 0;
      let selectedLines = 0;
      if (!selection.isEmpty()) {
        selectedChars = model.getValueLengthInRange(selection);
        selectedLines = selection.endLineNumber - selection.startLineNumber + 1;
      }
      const visualCol = visualColumnAt(
        model.getLineContent(selection.positionLineNumber),
        selection.positionColumn,
      );
      shell?.setPosition(
        selection.positionLineNumber,
        visualCol,
        selectedChars,
        selectedLines,
        selection.positionColumn,
      );
      return;
    }
    if (this.caretRescanTimer !== undefined) {
      clearTimeout(this.caretRescanTimer);
      this.caretRescanTimer = undefined;
    }
    if (activeDoc?.face) {
      shell?.setCaret(null, null, 1, null);
      return;
    }

    const editor = this.hooks.activeEditor();
    const model = editor?.getModel() ?? null;
    const position = editor?.getPosition() ?? null;
    if (!editor || !model || !position) {
      shell?.setCaret(null, null, 1, null);
      return;
    }

    const id = this.hooks.documents.idOf(model);
    const procedure =
      id && !id.face ? procedureAt(this.proceduresOf(model), position.lineNumber) : null;
    shell?.setCaret(
      id?.face ? null : (id?.module ?? null),
      id?.project ?? null,
      position.lineNumber,
      procedure,
    );

    // THE HOST HEARS THE CARET ONLY FROM HERE, and a caret that did not move says nothing:
    // switching to a module whose caret already sits at line 1 fires no selection event, so
    // the host went on holding the previous module's line - and answered ProcOfLine for it on
    // the new module (the folders suite, 2026-09-05, on the first line of a fresh launch). So
    // the active editor's selection is announced whenever the active editor changes, as well
    // as whenever it moves.
    if (tellHost) {
      const selection = editor.getSelection() ?? monaco.Selection.fromPositions(position, position);
      let selectedChars = 0;
      let selectedLines = 0;
      if (!selection.isEmpty()) {
        selectedChars = model.getValueLengthInRange(selection);
        selectedLines = selection.endLineNumber - selection.startLineNumber + 1;
      }
      const visualCol = visualColumnAt(
        model.getLineContent(selection.positionLineNumber),
        selection.positionColumn,
      );
      shell?.setPosition(
        selection.positionLineNumber,
        visualCol,
        selectedChars,
        selectedLines,
        selection.positionColumn,
      );
      this.hooks.transport.post({
        type: "selectionChanged",
        startLine: selection.startLineNumber,
        startColumn: selection.startColumn,
        endLine: selection.endLineNumber,
        endColumn: selection.endColumn,
      });
    }
  }

  setDiagnostics(moduleName: string, project: string | null, markers: HostMarker[]): boolean {
    const key = docKeyOf(moduleName, project);
    const prev = this.markersByDoc.get(key) ?? [];
    if (markersEqual(prev, markers)) {
      return false;
    }
    if (markers.length === 0) {
      this.markersByDoc.delete(key);
    } else {
      this.markersByDoc.set(key, markers);
    }

    const model = this.hooks.documents.get(moduleName, project);
    if (model) {
      this.applyMarkers(model, markers);
    }
    return true;
  }

  /** Drops cached diagnostics for closed, deleted, or renamed modules that are not open. */
  pruneMarkers(exists: (projectKey: string, module: string) => boolean): void {
    for (const key of [...this.markersByDoc.keys()]) {
      const sep = key.indexOf("\0");
      if (sep < 0) {
        continue;
      }
      const projectKey = key.slice(0, sep);
      const rest = key.slice(sep + 1);
      const faceSep = rest.indexOf("\0");
      const module = faceSep >= 0 ? rest.slice(0, faceSep) : rest;
      if (!exists(projectKey, module) && !this.hooks.documents.get(module, projectKey || null)) {
        this.markersByDoc.delete(key);
      }
    }
  }

  private applyMarkers(model: monaco.editor.ITextModel, markers: HostMarker[]): void {
    const converted: monaco.editor.IMarkerData[] = markers.map((marker) => {
      // A marker with no width has no defined rendering; see markerspan.ts.
      const { endLine, endColumn } = widenIfEmpty(
        {
          lineCount: () => model.getLineCount(),
          lastNonWhitespaceColumn: (line) => model.getLineLastNonWhitespaceColumn(line),
        },
        marker,
      );

      return {
        // Translated on the way in (pageSeverity), so this lookup always lands. Info if it ever
        // does not: an unknown severity drawn as an ERROR is the defect this replaced.
        severity: SEVERITY[marker.severity] ?? monaco.MarkerSeverity.Info,
        message: marker.message,
        startLineNumber: marker.startLine,
        startColumn: marker.startColumn,
        endLineNumber: endLine,
        endColumn,
        ...(marker.code === undefined ? {} : { code: marker.code }),
        // THE TAG IS THE WHOLE OF IT. Monaco hangs `squiggly-inline-unnecessary` on the range
        // and fades it from its own `editorUnnecessaryCode.opacity` colour, whose dark default
        // is #000a - the 0.667 a rendered line measures. This page adds no CSS for it: a rule
        // of ours lost to monaco's injected one anyway, and the lever, if the strength is ever
        // wrong, is that theme colour in theme.ts rather than a stylesheet fighting it.
        ...(marker.tag === "unnecessary" ? { tags: [monaco.MarkerTag.Unnecessary] } : {}),
      };
    });
    monaco.editor.setModelMarkers(model, MARKER_OWNER, converted);
  }
}
