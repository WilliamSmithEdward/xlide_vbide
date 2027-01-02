import * as monaco from "monaco-editor/editor/editor.api.js";
import { CommandsRegistry } from "monaco-editor/platform/commands/common/commands.js";
import type { CodeTagItem } from "./codetags.js";
import { DocumentStore, docKeyOf, isPowerQueryFace, type DocumentId } from "./documents.js";
import { uiT } from "./i18n.js";
import type { ProcedureRange } from "./procedureat.js";
import type { ProductivityToolsApi } from "./productivityTools.js";
import type { ReferenceMapData } from "./referencemap.js";
import type { SearchWidget } from "./searchwidget.js";
import type { EditorSettings } from "./settings.js";
import type { Shell } from "./shell.js";
import {
  defineCustomThemes,
  effectiveTheme,
  showTheme,
  themeGround,
  themeIsLight,
  themeName,
  type ThemeSetting,
} from "./theme.js";
import type { CommandRef } from "./toolbar.js";
import type { Workspace } from "./workspace.js";
export type {
  AnalysisStatus,
  BootTimings,
  ClientMessage,
  FormMarkupApplied,
  FormMarkupBox,
  FormMarkupControl,
  FormMarkupDraft,
  FormMarkupKind,
  FormMarkupLintFinding,
  FormMarkupPayload,
  FormMarkupPicture,
  FormMarkupProperty,
  HostAnalysisRule,
  HostAnalysisRules,
  HostCodeAction,
  HostCodeObject,
  HostCompletionItem,
  HostEncapsulateAnswer,
  HostExtractAnswer,
  HostExtractVariableAnswer,
  HostHoverPayload,
  HostImplementAnswer,
  HostInlineVariableAnswer,
  HostIntroduceParameterAnswer,
  HostLocation,
  HostMarker,
  HostMessage,
  HostMoveToModuleAnswer,
  HostOutlinePayload,
  HostProcedure,
  HostRange,
  HostRefactorCandidate,
  HostRefactorVerdict,
  HostRenameAnswer,
  HostSearchMatch,
  HostSemanticToken,
  HostSeverity,
  HostSignatureInfo,
  HostSignatureParameter,
  HostTextChange,
  HostTextEdit,
  HostTransport,
  ObLibrary,
  ObMember,
  ObType,
  SetTestsState,
  TestFileState,
  TestRow,
} from "./bridgeTypes.js";
export { demoTransport } from "./bridgeDemo.js";
export { MARKER_OWNER, webView2Transport } from "./bridgeHelpers.js";
import type {
  AnalysisStatus,
  BootTimings,
  FormMarkupApplied,
  FormMarkupDraft,
  FormMarkupKind,
  FormMarkupLintFinding,
  FormMarkupPayload,
  HostAnalysisRules,
  HostCodeAction,
  HostCodeObject,
  HostCompletionItem,
  HostEncapsulateAnswer,
  HostExtractAnswer,
  HostExtractVariableAnswer,
  HostHoverPayload,
  HostImplementAnswer,
  HostInlineVariableAnswer,
  HostIntroduceParameterAnswer,
  HostLocation,
  HostMessage,
  HostMoveToModuleAnswer,
  HostOutlinePayload,
  HostProcedure,
  HostRefactorCandidate,
  HostRenameAnswer,
  HostSemanticToken,
  HostSignatureInfo,
  HostTextEdit,
  HostTransport,
  SetTestsState,
  TestRow,
} from "./bridgeTypes.js";
import type { BreakpointEntry, BreakpointRule } from "./breakpoints.js";
import { BridgeDebugger } from "./bridge/debugging.js";
import { BridgeDocumentSync } from "./bridge/documents.js";
import {
  handleHostMessage,
  PendingRequests,
  type HostMessageContext,
  type ResumeDocumentDragPayload,
} from "./bridge/hostMessages.js";
import { BridgeLanguageAndDesigner } from "./bridge/languageAndDesigner.js";
import { BridgeRefactorings } from "./bridge/refactorings.js";

export class EditorBridge {
  private readonly transport: HostTransport;

  /** The open documents, one live model each. Public: the workspace shows them. */
  readonly documents: DocumentStore;

  /**
   * The frame and the editor grid, assigned right after construction and before the ready
   * message lets the host speak. Assigned rather than constructor-taken because the three -
   * bridge, workspace, shell - reference each other, and the bridge is built first.
   */
  shell: Shell | null = null;
  workspace: Workspace | null = null;

  /**
   * Fired (if hung) whenever fresh diagnostics arrive, because semantic colouring derives from
   * the same analysis: the provider's registrar debounces this into monaco's onDidChange, which
   * re-queries tokens for visible models. Without it, tokens computed before the project seeded
   * stood until the developer edited (2026-08-19).
   */
  semanticsMayHaveMoved: (() => void) | null = null;

  /** Fires whenever a module's live text changes (user edit or host adoption), so Outline stays current. */
  onDocumentTextChanged: ((module: string, project: string | null) => void) | null = null;

  /** Fires just before an open document's Monaco model is disposed. */
  onDocumentClosed: ((id: DocumentId, model: monaco.editor.ITextModel) => void) | null = null;

  /** Fires when the host clears all open documents. */
  onDocumentsCleared: (() => void) | null = null;

  /** The floating search widget; assigned after construction, the same way openSettings is.
   * Search answers from the host route here - the widget owns the whole search UI. */
  searchWidget: SearchWidget | null = null;

  /** The Tests pane's whole picture arrived; the pane repaints from it. */
  testsChanged: ((tests: SetTestsState) => void) | null = null;

  /** Project-wide comment tags arrived; the Tags pane repaints from them. */
  tagsChanged: ((tags: CodeTagItem[]) => void) | null = null;

  /** Active module's breakpoints arrived; the Breakpoints pane updates its project-wide store. */
  breakpointsChanged:
    | ((
        project: string | null,
        module: string,
        lines: number[],
        model: monaco.editor.ITextModel | null,
        lineShifts?: ReadonlyMap<number, number>,
      ) => void)
    | null = null;

  /** Fired when live model edits shift tracked breakpoint decorations (including muted ones). */
  breakpointLinesShifted:
    | ((
        project: string | null,
        module: string,
        model: monaco.editor.ITextModel,
        lineShifts: ReadonlyMap<number, number>,
      ) => void)
    | null = null;

  /** Fired when an unsaved project is saved under a new file name (Save As, #658). */
  projectRenamed: ((oldProject: string, newProject: string) => void) | null = null;

  /** Fired when `setModules` updates the host-active document (#637). */
  hostActiveChanged: ((active: DocumentId | null) => void) | null = null;

  /** Fired when all breakpoints across the session are cleared. */
  breakpointsClearedAll: (() => void) | null = null;

  /** Fired when the user toggles a single breakpoint's enabled/disabled state. */
  toggleBreakpointEnabledRequested:
    ((project: string | null, module: string, line: number) => void) | null = null;

  /** Fired when the user toggles Disable All / Enable All across tracked breakpoints. */
  toggleAllBreakpointsEnabledRequested: (() => void) | null = null;

  /** Queries current tracked breakpoint counts for margin menus. */
  breakpointSummaryLookup: (() => { total: number; anyEnabled: boolean }) | null = null;

  /** Steps caret/tab to the next (`1`) or previous (`-1`) tracked breakpoint. */
  stepBreakpointRequested: ((direction: 1 | -1) => void) | null = null;

  /** Break-mode context updated; the Call Stack pane updates its active frame. */
  breakContextChanged:
    ((stopped: boolean, context: string | null, line: number | null) => void) | null = null;

  /** Fired when an execution command resumes or steps out of the current paused statement. */
  executionStepped: (() => void) | null = null;

  /** Host-pushed full native Call Stack snapshot (#560). */
  callStackChanged:
    | ((
        stopped: boolean,
        frames: {
          index: number;
          project: string | null;
          module: string;
          procedure: string;
          line: number | null;
          raw: string;
          navigable?: boolean;
        }[],
        activeIndex: number,
        fullChain: boolean,
      ) => void)
    | null = null;

  /** High-level VBA productivity tools (Call Hierarchy, Dependency Graph, Profiler, Health). */
  productivity?: ProductivityToolsApi;

  /** Called by the host to drive an internal drag after an external OLE drag re-enters the XLIDE window. */
  onResumeDocumentDrag?: (payload: ResumeDocumentDragPayload) => void;

  /**
   * Called when the host has recorded a change. The Changes pane uses it to say its numbers are
   * a reading rather than a live count - it does NOT make the pane re-read, which is the whole
   * point of the pane being asked rather than pushed.
   */
  changesStamped: ((stamp: number) => void) | undefined;

  /**
   * Called when the host saw the repository or the export folder move: a save exported, a
   * commit landed, a branch changed, a file was edited from outside. The pane and the blame
   * layer re-read a moment later; nothing is pushed.
   */
  scmStamped: ((stamp: number) => void) | undefined;

  /** Called when the host bumped its Power Query mutation stamp. */
  powerQueryStamped: ((stamp: number) => void) | undefined;

  /** Called when the host's Ctrl+S asks an active Power Query code tab to apply its draft before saving. */
  powerQueryApplySaveRequested: ((queryName: string, project: string | null) => void) | undefined;

  /** Called when the host's Ctrl+S asks the page to format the active VBA module before saving (#570). */
  formatBeforeSaveRequested: ((moduleName: string, project: string | null) => void) | undefined;

  /** Called when the user edits a Power Query M code tab model. */
  onPowerQueryTextChanged:
    | ((queryName: string, project: string | null, model: monaco.editor.ITextModel) => void)
    | undefined;

  /** Called once per page session when the analysis engine first pushes language facts. */
  onEngineReady: (() => void) | undefined;

  /** Opens the settings dialog; wired by the page's entry point, which owns the dialog. */
  openSettings: (() => void) | null = null;

  /** The document the host says is active - the one its native active pane shows. */
  private hostActive: DocumentId | null = null;

  /** The revision of the last tab list the host sent, which a fallback activation answers. */
  private modulesRevision: number | null = null;

  /** The runner's tests as it last sent them; empty until it has said anything. */
  private testRows: readonly TestRow[] = [];

  private engineReadyNotified = false;
  private analysisStatusState: AnalysisStatus = "ready";
  private analysisStatusDetailState: string | null = null;

  /** Whether the host has been told a theme yet: the first one goes whether or not it moved. */
  private themeReported = false;

  private nextSearchId = 1;

  private readonly pending = new PendingRequests();
  private readonly docSync: BridgeDocumentSync;
  private readonly debug: BridgeDebugger;
  private readonly refactorings: BridgeRefactorings;
  private readonly lang: BridgeLanguageAndDesigner;
  private readonly messageCtx: HostMessageContext;

  constructor(transport: HostTransport, documents: DocumentStore = new DocumentStore()) {
    this.transport = transport;
    this.documents = documents;

    this.refactorings = new BridgeRefactorings({
      transport,
      documents,
      pending: this.pending,
      getShell: () => this.shell,
      getWorkspace: () => this.workspace,
    });

    this.lang = new BridgeLanguageAndDesigner({
      transport,
      documents,
      pending: this.pending,
      notifySemanticsMayHaveMoved: () => this.semanticsMayHaveMoved?.(),
    });

    this.debug = new BridgeDebugger({
      transport,
      getShell: () => this.shell,
      getWorkspace: () => this.workspace,
      activeEditor: () => this.ed(),
      hostActiveModel: () => this.hostActiveModel(),
      hostActiveCodeModel: () => this.hostActiveCodeModel(),
      hostActiveDocument: () => this.hostActive,
      resolveModel: (module, project) => this.documents.get(module, project),
      getModelModuleName: (model) => this.documents.idOf(model)?.module ?? null,
      onSelectionChanged: () => this.announceCaret(true),
      runCommand: (command) => this.runCommand(command),
      onBreakpointsChanged: (project, module, lines, model, lineShifts) => {
        this.breakpointsChanged?.(project, module, lines, model, lineShifts);
      },
      onModelBreakpointLinesShifted: (project, module, model, lineShifts) => {
        this.breakpointLinesShifted?.(project, module, model, lineShifts);
      },
      onBreakpointsClearedAll: () => {
        this.breakpointsClearedAll?.();
      },
      onBreakContextChanged: (stopped, context, line) => {
        this.breakContextChanged?.(stopped, context, line);
      },
      onExecutionStepped: () => {
        this.executionStepped?.();
      },
    });

    this.docSync = new BridgeDocumentSync({
      transport,
      documents,
      getShell: () => this.shell,
      getWorkspace: () => this.workspace,
      activeEditor: () => this.ed(),
      trace: (text) => this.trace(text),
      onModelAdopted: (id, model) => {
        this.refactorings.noteModelAdopted(id, model);
        this.debug.refreshBreakpointDecorations();
      },
      onDocumentTextChanged: (module, project) => this.onDocumentTextChanged?.(module, project),
      onPowerQueryTextChanged: (queryName, project, model) =>
        this.onPowerQueryTextChanged?.(queryName, project, model),
      onModelLinesChanged: (id, model) => this.debug.onModelContentChanged(id, model),
      onClearAll: () => {
        this.lang.clearCaches();
        this.refactorings.clearUndoable();
        this.hostActive = null;
        this.debug.setCurrentLine(null);
        this.debug.setBreakpoints([]);
        this.onDocumentsCleared?.();
      },
    });

    this.messageCtx = {
      transport,
      documents,
      pending: this.pending,
      getShell: () => this.shell,
      getWorkspace: () => this.workspace,
      getSearchWidget: () => this.searchWidget,
      activeEditor: () => this.ed(),
      openDocument: (moduleName, project, text) =>
        this.docSync.openDocument(moduleName, project, text),
      noteHostSeq: (moduleName, project, seq) => this.docSync.noteHostSeq(moduleName, project, seq),
      resendDocument: (moduleName, project) => this.docSync.resendDocument(moduleName, project),
      adoptLines: (moduleName, project, seq, lines) =>
        this.docSync.adoptLines(moduleName, project, seq, lines),
      clearDocuments: () => this.docSync.clearDocuments(),
      renameProject: (oldProject, newProject) => {
        this.documents.renameProject(oldProject, newProject);
        this.docSync.renameProject(oldProject, newProject);
        this.lang.renameProject(oldProject, newProject);
        this.debug.renameProject(oldProject, newProject);
        if (
          this.hostActive &&
          (this.hostActive.project ?? "").toLowerCase() === oldProject.trim().toLowerCase()
        ) {
          this.hostActive = { ...this.hostActive, project: newProject.trim() };
        }
        this.projectRenamed?.(oldProject, newProject);
        this.workspace?.renameProject(oldProject, newProject);
      },
      syncDocument: (moduleName, project, text) =>
        this.docSync.syncDocument(moduleName, project, text),
      clearStubReveal: () => this.docSync.clearStubReveal(),
      consumeStubReveal: (module) => this.docSync.consumeStubReveal(module),
      setPendingCaret: (caret) => this.docSync.setPendingCaret(caret),
      applyPendingCaret: () => this.docSync.applyPendingCaret(),
      navigate: (module, line, column, selectLine, project, endColumn) =>
        this.docSync.navigate(module, line, column, selectLine, project, endColumn),
      runEditorCommand: (id) => this.runEditorCommand(id),
      runCommand: (command) => this.runCommand(command),
      setHostActive: (active, revision) => {
        this.hostActive = active;
        this.modulesRevision = revision;
        this.debug.onHostActiveChanged();
        this.hostActiveChanged?.(active);
      },
      setAnalysisStatus: (status, detail) => {
        const previous = this.analysisStatusState;
        const normalizedDetail = detail?.trim() ? detail.trim() : null;
        this.analysisStatusState = status;
        this.analysisStatusDetailState = status === "unavailable" ? normalizedDetail : null;
        this.shell?.setAnalysisStatus(status, this.analysisStatusDetailState ?? undefined);
        if (status === "ready" && previous !== "ready") {
          this.lang.onAnalysisMoved();
          this.shell?.refreshExplorerOutline(undefined, undefined, true);
        }
      },
      setDiagnostics: (moduleName, project, markers) =>
        this.docSync.setDiagnostics(moduleName, project, markers),
      invalidateDocCaches: (docKey) => this.lang.invalidateDocCaches(docKey),
      scheduleSemanticsMoved: () => this.lang.scheduleSemanticsMoved(),
      onAnalysisMoved: () => this.lang.onAnalysisMoved(),
      setCurrentLine: (line) => this.debug.setCurrentLine(line),
      setBreakpoints: (lines, target) => this.debug.setBreakpoints(lines, target),
      dispatchFormMarkup: (moduleName, project, payload) =>
        this.lang.dispatchFormMarkup(moduleName, project, payload),
      dispatchFormMarkupApplied: (moduleName, project, outcome) =>
        this.lang.dispatchFormMarkupApplied(moduleName, project, outcome),
      dispatchFormMarkupLint: (moduleName, project, findings, draft) =>
        this.lang.dispatchFormMarkupLint(moduleName, project, findings, draft),
      dispatchFormMarkupVocabulary: (kinds) => this.lang.dispatchFormMarkupVocabulary(kinds),
      dispatchDesignerApplySave: (moduleName, project, run) =>
        this.lang.dispatchDesignerApplySave(moduleName, project, run),
      onResumeDocumentDrag: (payload) => this.onResumeDocumentDrag?.(payload),
      onChangesStamped: (stamp) => this.changesStamped?.(stamp),
      onScmStamped: (stamp) => this.scmStamped?.(stamp),
      onPowerQueryStamped: (stamp) => this.powerQueryStamped?.(stamp),
      onPowerQueryApplySave: (queryName, project) =>
        this.powerQueryApplySaveRequested?.(queryName, project),
      onFormatBeforeSave: (moduleName, project) =>
        this.formatBeforeSaveRequested?.(moduleName, project),
      notifyEngineReady: () => {
        if (!this.engineReadyNotified) {
          this.engineReadyNotified = true;
          this.shell?.refreshExplorerOutline(undefined, undefined, true);
          this.onEngineReady?.();
        }
      },
      setLocals: (stopped, context, rows) => this.debug.setLocals(stopped, context, rows),
      setCallStack: (stopped, frames, activeIndex, fullChain) => {
        this.debug.setCallStack(stopped, frames, activeIndex);
        this.callStackChanged?.(stopped, frames, activeIndex, fullChain);
      },
      setDebugState: (mode, pendingEdits, blockingModule, blockingReason) =>
        this.debug.setDebugState(mode, pendingEdits, blockingModule, blockingReason),
      setTests: (state, rows) => {
        this.testRows = rows;
        this.testsChanged?.(state);
      },
      setTags: (tags) => this.tagsChanged?.(tags),
    };

    // Content listeners ride the MODEL, not the editor: an edit is attributed to the document
    // it changed, whichever editor made it, which is what lets several models live at once.
    this.documents.onModelCreated = (id, model) => this.docSync.onModelCreated(id, model);

    this.documents.onModelClosing = (id, model) => {
      this.docSync.onModelClosing(id);
      if (!isPowerQueryFace(id)) {
        const key = docKeyOf(id.module, id.project);
        this.lang.invalidateDocCaches(key);
        this.lang.deleteDocEpoch(key);
      }
      this.debug.onModelClosing(model);
      this.onDocumentClosed?.(id, model);
    };

    transport.subscribe((message) => this.handle(message));
  }

  /** The active group's editor, which is what "the editor" means bridge-wide. */
  private ed(): monaco.editor.IStandaloneCodeEditor | null {
    return this.workspace?.activeEditor() ?? null;
  }

  attachEditor(editor: monaco.editor.IStandaloneCodeEditor): void {
    this.debug.attachEditor(editor);
  }

  start(timings?: BootTimings): void {
    this.transport.post(timings ? { type: "ready", timings } : { type: "ready" });
  }

  /** Asks the host to review pending Break-Mode edits that require Reset (#607). */
  reviewBreakEdit(): void {
    this.transport.post({ type: "reviewBreakEdit" });
  }

  /** Asks the host to show a module. The tree names the project it means; a tab cannot yet.
   * face "design" asks for a form's designer tab instead of its code pane. `fallback` marks the
   * page's own choice in answer to the latest tab list, which the host drops once that list is
   * out of date. */
  activateModule(moduleName: string, project?: string, face?: string, fallback = false): void {
    // Switching explicitly to a non-code face (for example back to [Design] right after a
    // double-click stub gesture on the same UserForm) must cancel any pending stubReveal so a
    // trailing setCaret cannot bounce navigate back to the code face and clear _activeDesignerTab.
    this.docSync.clearStubReveal(face ? undefined : moduleName);
    this.transport.post({
      type: "activateModule",
      moduleName,
      ...(project ? { project } : {}),
      ...(face ? { face } : {}),
      ...(fallback && this.modulesRevision !== null ? { answering: this.modulesRevision } : {}),
    });
  }

  // --- Form Designer ---

  requestFormMarkup(module: string, project: string | null): void {
    this.lang.requestFormMarkup(module, project);
  }

  onFormMarkup(
    module: string,
    project: string | null,
    watcher: (payload: FormMarkupPayload) => void,
  ): () => void {
    return this.lang.onFormMarkup(module, project, watcher);
  }

  applyFormMarkup(module: string, project: string | null, markup: string): void {
    this.lang.applyFormMarkup(module, project, markup);
  }

  onFormMarkupApplied(
    module: string,
    project: string | null,
    watcher: (outcome: FormMarkupApplied) => void,
  ): () => void {
    return this.lang.onFormMarkupApplied(module, project, watcher);
  }

  lintFormMarkup(module: string, project: string | null, markup: string): void {
    this.lang.lintFormMarkup(module, project, markup);
  }

  requestFormMarkupVocabulary(module: string, project: string | null): void {
    this.lang.requestFormMarkupVocabulary(module, project);
  }

  onFormMarkupVocabulary(watcher: (kinds: FormMarkupKind[]) => void): () => void {
    return this.lang.onFormMarkupVocabulary(watcher);
  }

  onFormMarkupLint(
    module: string,
    project: string | null,
    watcher: (findings: FormMarkupLintFinding[], draft: FormMarkupDraft | null) => void,
  ): () => void {
    return this.lang.onFormMarkupLint(module, project, watcher);
  }

  onDesignerApplySave(
    module: string,
    project: string | null,
    watcher: (run: boolean) => void,
  ): () => void {
    return this.lang.onDesignerApplySave(module, project, watcher);
  }

  designerEventStub(module: string, project: string | null, control: string | null): void {
    this.lang.designerEventStub(module, project, control);
  }

  designerZOrder(module: string, project: string | null, control: string, front: boolean): void {
    this.lang.designerZOrder(module, project, control, front);
  }

  designerSetProperty(
    module: string,
    project: string | null,
    control: string,
    property: string,
    value: string,
  ): void {
    this.lang.designerSetProperty(module, project, control, property, value);
  }

  designerSelection(module: string, project: string | null, control: string | null): void {
    this.lang.designerSelection(module, project, control);
  }

  requestDesignerAutoSize(
    module: string,
    project: string | null,
    control: string,
  ): Promise<{ width: number; height: number } | null> {
    return this.lang.requestDesignerAutoSize(module, project, control);
  }

  // --- Tests, Tags, Panels, Menus, Properties & Settings ---

  testsAction(
    action: string,
    test?: string,
    file?: string,
    tags?: string,
    outcomes?: string,
  ): void {
    this.transport.post({
      type: "testsAction",
      action,
      ...(test ? { test } : {}),
      ...(file ? { file } : {}),
      ...(tags ? { tags } : {}),
      ...(outcomes ? { outcomes } : {}),
    });
  }

  tests(): readonly TestRow[] {
    return this.testRows;
  }

  /** Asks the host for project-wide comment tags; `refresh: true` forces a fresh scan. */
  requestTags(refresh = false): void {
    this.transport.post({ type: "requestTags", ...(refresh ? { refresh: true } : {}) });
  }

  /** Tells the host which panel is showing, so it only watches what is being looked at. */
  panelChanged(name: string, open: boolean): void {
    this.transport.post({ type: "panel", name, open });
  }

  /** Asks the host to evaluate a line entered in the Immediate panel. */
  evaluate(text: string): void {
    this.transport.post({ type: "evaluate", text });
  }

  /** Asks the host to assign a new value to a paused Locals variable during Break Mode (#549). */
  setLocalValue(expression: string, value: string): Promise<{ ok: boolean; error?: string }> {
    return this.lang.setLocalValue(expression, value);
  }

  openExternal(url: string): void {
    this.transport.post({ type: "openExternal", url });
  }

  update(action: string): void {
    this.transport.post({ type: "update", action });
  }

  navigate(
    module: string,
    line: number,
    column: number,
    selectLine = false,
    project?: string,
    endColumn?: number,
  ): void {
    this.docSync.navigate(module, line, column, selectLine, project, endColumn);
  }

  expectStubReveal(module: string, project: string | null): void {
    this.docSync.expectStubReveal(module, project);
  }

  /** Asks the host for a menu's items; [] is the bar itself. */
  requestMenu(path: number[]): void {
    this.transport.post({ type: "menu", path });
  }

  /** Asks the host to run the menu item a position chain leads to. */
  executeMenu(path: number[]): void {
    this.transport.post({ type: "menuExecute", path });
  }

  /** Asks the host to write a property the developer edited. */
  editProperty(component: string, name: string, value: string): void {
    this.transport.post({ type: "editProperty", component, name, value });
  }

  /** Asks the host to raise the machine's file dialog for a picture row. */
  pickPicture(component: string, name: string): void {
    this.transport.post({ type: "pickPicture", component, name });
  }

  /** Tells the host the explorer's selection changed, which the properties panel follows. */
  selectComponent(name: string, project?: string | null): void {
    this.transport.post(
      project ? { type: "selectComponent", name, project } : { type: "selectComponent", name },
    );
  }

  closeModule(name: string, project?: string, action?: string, face?: string): void {
    this.transport.post({
      type: "closeModule",
      name,
      ...(project ? { project } : {}),
      ...(action ? { action } : {}),
      ...(face ? { face } : {}),
    });
  }

  changeSetting<K extends keyof EditorSettings>(key: K, value: EditorSettings[K]): void {
    this.transport.post({ type: "updateSettings", [key]: value } as {
      type: "updateSettings";
    } & Partial<EditorSettings>);
  }

  /** Asks the host to jump to a caller frame via VBE7's native Call Stack (#560). */
  selectCallStackFrame(index: number): void {
    this.transport.post({ type: "selectCallStackFrame", index });
  }

  /** Posts multiple setting fields atomically in one `updateSettings` message. */
  changeSettings(patch: Partial<EditorSettings>): void {
    this.transport.post({ type: "updateSettings", ...patch });
  }

  /** Restores all settings, custom themes, hotkeys, toolbar pins, and pane layouts to defaults (#475). */
  resetAllSettings(): void {
    this.transport.post({ type: "resetAllSettings" });
  }

  insertComponent(kind: number, project?: string): void {
    this.transport.post({ type: "insertComponent", kind, ...(project ? { project } : {}) });
  }

  removeComponent(name: string, project?: string, exportFirst = false): void {
    this.transport.post({
      type: "removeComponent",
      name,
      ...(project ? { project } : {}),
      ...(exportFirst ? { exportFirst: true } : {}),
    });
  }

  /** Asks the host to export a single component to disk (#453). */
  exportComponent(name: string, project?: string): void {
    this.transport.post({
      type: "exportComponent",
      name,
      ...(project ? { project } : {}),
    });
  }

  /** Requests a computed project reference map from the host (#494). */
  requestReferenceMap(project?: string): Promise<{ map: ReferenceMapData | null; error?: string }> {
    return this.pending.referenceMaps.ask(
      () => ({ map: null, error: uiT("ui.vbide.bridge.refMapTimedOut") }),
      10000,
      (id) => this.transport.post({ type: "referenceMap", id, ...(project ? { project } : {}) }),
    );
  }

  /** Opens the native Save dialog to write a formatted reference map file (#494). */
  saveReferenceMap(project: string, ext: string, content: string): void {
    this.transport.post({ type: "saveReferenceMap", project, ext, content });
  }

  /** Initiates an external Windows file drag of a full project reference map .txt (#494). */
  dragProjectReferenceMap(project: string): void {
    this.transport.post({ type: "dragProjectReferenceMap", project });
  }

  /** Copies an exportable module/class/form from one open project into another (#493). */
  copyComponentToProject(
    name: string,
    sourceProject: string | undefined,
    targetProject: string,
  ): void {
    this.transport.post({
      type: "copyComponentToProject",
      name,
      ...(sourceProject ? { sourceProject } : {}),
      targetProject,
    });
  }

  /** Hands off a component or procedure row drag that left the window to a native Windows OLE drag (#453). */
  dragExportComponent(
    name: string,
    project?: string,
    asText = false,
    line?: number,
    member?: string,
  ): void {
    this.transport.post({
      type: "dragExportComponent",
      name,
      ...(project ? { project } : {}),
      ...(asText ? { asText: true } : {}),
      ...(line !== undefined ? { line } : {}),
      ...(member ? { member } : {}),
    });
  }

  hostAction(command: string, args: (string | null | undefined)[]): void {
    this.transport.post({ type: "hostAction", command, arguments: args.map((one) => one ?? null) });
  }

  /** Asks the host to toggle the breakpoint on a line, same as clicking the margin. */
  toggleBreakpoint(line: number): void {
    this.transport.post({ type: "breakpointToggleRequested", line });
  }

  /** Toggles a breakpoint on `model` at `line`, deferring cleanly if `model` is activating in a split pane. */
  toggleBreakpointForModel(model: monaco.editor.ITextModel, line: number): void {
    this.debug.toggleBreakpointOnModel(model, line);
  }

  /** True when `line` on the current host-active module carries a breakpoint. */
  hasBreakpointOnLine(line: number): boolean {
    return this.debug.hasBreakpointOnLine(line);
  }

  /** True when `line` on `model` currently carries a live breakpoint decoration. */
  hasBreakpointOnModelLine(model: monaco.editor.ITextModel | null, line: number): boolean {
    return this.debug.hasBreakpointOnModelLine(model, line);
  }

  /** True when `line` on `model` carries an enabled (armed) breakpoint rather than a muted one. */
  isBreakpointEnabledOnModelLine(model: monaco.editor.ITextModel | null, line: number): boolean {
    return this.debug.isBreakpointEnabledOnModelLine(model, line);
  }

  /** Disarms all native VBE breakpoints in one shot while keeping muted entries in `BreakpointStore`. */
  disarmAllHostBreakpointsForMute(): void {
    this.debug.disarmAllHostBreakpointsForMute();
  }

  /** Toggles Enabled <-> Disabled (muted) on an existing breakpoint. */
  toggleBreakpointEnabled(project: string | null, module: string, line: number): void {
    this.toggleBreakpointEnabledRequested?.(project, module, line);
  }

  /** Toggles Disable All <-> Enable All across tracked breakpoints. */
  toggleAllBreakpointsEnabled(): void {
    this.toggleAllBreakpointsEnabledRequested?.();
  }

  /** Returns summary counts of tracked breakpoints for context menus. */
  breakpointSummary(): { total: number; anyEnabled: boolean } {
    return this.breakpointSummaryLookup?.() ?? { total: 0, anyEnabled: false };
  }

  /** Navigates to the next (`1`) or previous (`-1`) tracked breakpoint across modules. */
  stepBreakpoint(direction: 1 | -1): void {
    this.stepBreakpointRequested?.(direction);
  }

  /** Wires conditional/logpoint rule lookup and modal opener into gutter decorations (#637). */
  setBreakpointRuleHandlers(
    lookup: (project: string | null, module: string, line: number) => BreakpointRule | null,
    editRule: (
      project: string | null,
      module: string,
      line: number,
      initialFocus?: "condition" | "hitCount" | "logMessage",
    ) => void,
    linesLookup?: (project: string | null, module: string) => readonly number[],
    extras?: {
      entriesLookup?: (project: string | null, module: string) => readonly BreakpointEntry[];
      toggleEnabled?: (project: string | null, module: string, line: number) => void;
      removeDisabled?: (project: string | null, module: string, line: number) => void;
    },
  ): void {
    this.debug.setRuleHandlers(lookup, editRule, linesLookup, extras);
  }

  /** Opens the Condition / Hit Count / Logpoint modal for `(project, module, line)`. */
  openBreakpointRuleEditor(
    project: string | null,
    module: string,
    line: number,
    initialFocus?: "condition" | "hitCount" | "logMessage",
  ): void {
    this.debug.openRuleEditor(project, module, line, initialFocus);
  }

  /** Re-applies active breakpoint decorations after a rule change or locale change. */
  refreshBreakpointDecorations(): void {
    this.debug.refreshBreakpointDecorations();
  }

  /** Tells the host the developer is back in the editor: a sheet tab renamed meanwhile shows (#98). */
  surfaceFocused(): void {
    this.transport.post({ type: "surfaceFocused" });
  }

  /** Pauses or resumes host-level accelerator interception while recording a custom shortcut. */
  setHotkeyRecording(active: boolean): void {
    this.transport.post({ type: "hotkeyRecording", active });
  }

  // --- Language Intelligence ---

  requestCompletions(offset: number, triggerCharacter?: string): Promise<HostCompletionItem[]> {
    return this.lang.requestCompletions(offset, triggerCharacter);
  }

  requestImmediateCompletions(
    text: string,
    offset: number,
    triggerCharacter?: string,
  ): Promise<HostCompletionItem[]> {
    return this.lang.requestImmediateCompletions(text, offset, triggerCharacter);
  }

  requestImmediateHover(text: string, offset: number): Promise<HostHoverPayload | null> {
    return this.lang.requestImmediateHover(text, offset);
  }

  requestImmediateSignatureHelp(text: string, offset: number): Promise<HostSignatureInfo | null> {
    return this.lang.requestImmediateSignatureHelp(text, offset);
  }

  requestHover(offset: number): Promise<HostHoverPayload | null> {
    return this.lang.requestHover(offset);
  }

  requestSignatureHelp(offset: number): Promise<HostSignatureInfo | null> {
    return this.lang.requestSignatureHelp(offset);
  }

  requestCodeObjects(
    module: string,
    project: string | undefined,
    text: string,
  ): Promise<HostCodeObject[] | null> {
    return this.lang.requestCodeObjects(module, project, text);
  }

  goToEventHandler(module: string, project: string | null, object: string, event: string): void {
    this.lang.goToEventHandler(module, project, object, event);
  }

  requestOutlineFull(module: string, project?: string): Promise<HostOutlinePayload | null> {
    return this.lang.requestOutlineFull(module, project);
  }

  requestOutline(module: string, project?: string): Promise<HostProcedure[] | null> {
    return this.lang.requestOutline(module, project);
  }

  requestOutlineSymbols(module: string, project?: string): Promise<HostProcedure[] | null> {
    return this.lang.requestOutlineSymbols(module, project);
  }

  requestNavigation(
    offset: number,
    references: boolean,
    includeDeclaration = true,
    of?: DocumentId | null,
    excludeReturnAssignments = false,
  ): Promise<HostLocation[]> {
    return this.lang.requestNavigation(
      offset,
      references,
      includeDeclaration,
      of,
      excludeReturnAssignments,
    );
  }

  requestReferenceCount(model: monaco.editor.ITextModel, offset: number): Promise<number | null> {
    return this.lang.requestReferenceCount(model, offset);
  }

  requestSemanticTokens(
    model: monaco.editor.ITextModel,
    accept?: (tokens: HostSemanticToken[]) => boolean,
  ): Promise<HostSemanticToken[] | null> {
    return this.lang.requestSemanticTokens(model, accept);
  }

  // --- Analysis & Refactorings ---

  requestAnalysisRules(): Promise<HostAnalysisRules | null> {
    return this.refactorings.requestAnalysisRules();
  }

  setRuleSeverity(code: string, severity: string): void {
    this.refactorings.setRuleSeverity(code, severity);
  }

  suppressFinding(module: string, project: string | null, line: number, code: string): void {
    this.refactorings.suppressFinding(module, project, line, code);
  }

  requestCodeActions(
    start: number,
    end: number,
    target?: { module: string; project: string | null },
  ): Promise<HostCodeAction[]> {
    return this.refactorings.requestCodeActions(start, end, target);
  }

  requestRefactorings(candidates: HostRefactorCandidate[]): Promise<(string | null)[] | null> {
    return this.refactorings.requestRefactorings(candidates);
  }

  requestCanonicalCase(
    start: number,
    end: number,
    fullLength: number,
    options: { single?: boolean; completeHeader?: boolean } = {},
  ): Promise<HostTextEdit[]> {
    return this.refactorings.requestCanonicalCase(start, end, fullLength, options);
  }

  renameIsNextUndo(model: monaco.editor.ITextModel): boolean {
    return this.refactorings.renameIsNextUndo(model);
  }

  requestRenameUndo(): Promise<HostRenameAnswer> {
    return this.refactorings.requestRenameUndo();
  }

  undoRename(): Promise<void> {
    return this.refactorings.undoRename();
  }

  undoOnSurface(editor: monaco.editor.IStandaloneCodeEditor): void {
    this.refactorings.undoOnSurface(editor);
  }

  requestModuleRename(
    module: string,
    project: string | null,
    newName: string,
  ): Promise<HostRenameAnswer> {
    return this.refactorings.requestModuleRename(module, project, newName);
  }

  requestExtractMethod(
    startLine: number,
    endLine: number,
    newName: string,
  ): Promise<HostExtractAnswer> {
    return this.refactorings.requestExtractMethod(startLine, endLine, newName);
  }

  requestImplementInterface(interfaceName?: string): Promise<HostImplementAnswer> {
    return this.refactorings.requestImplementInterface(interfaceName);
  }

  requestEncapsulateField(fieldName: string): Promise<HostEncapsulateAnswer> {
    return this.refactorings.requestEncapsulateField(fieldName);
  }

  requestExtractVariable(
    startOffset: number,
    endOffset: number,
    newName: string,
  ): Promise<HostExtractVariableAnswer> {
    return this.refactorings.requestExtractVariable(startOffset, endOffset, newName);
  }

  requestInlineVariable(offset: number): Promise<HostInlineVariableAnswer> {
    return this.refactorings.requestInlineVariable(offset);
  }

  requestMoveToModule(offset: number, targetModule: string): Promise<HostMoveToModuleAnswer> {
    return this.refactorings.requestMoveToModule(offset, targetModule);
  }

  requestIntroduceParameter(offset: number): Promise<HostIntroduceParameterAnswer> {
    return this.refactorings.requestIntroduceParameter(offset);
  }

  requestRename(offset: number, newName: string): Promise<HostRenameAnswer> {
    return this.refactorings.requestRename(offset, newName);
  }

  // --- Host Services (Sync, Changes, SCM, Power Query, API) ---

  requestSync(args: Record<string, string>, body = ""): Promise<Record<string, unknown>> {
    return this.pending.syncs.ask(
      () => ({ error: uiT("ui.vbide.bridge.editorTimedOut") }),
      120000,
      (id) => this.transport.post({ type: "sync", id, body, ...args }),
    );
  }

  requestChanges(args: Record<string, string>): Promise<Record<string, unknown>> {
    return this.pending.changes.ask(
      () => ({ error: uiT("ui.vbide.bridge.editorTimedOut") }),
      30000,
      (id) => this.transport.post({ type: "changes", id, ...args }),
    );
  }

  requestScm(args: Record<string, string | number>, body = ""): Promise<Record<string, unknown>> {
    const strings: Record<string, string> = {};
    for (const [name, value] of Object.entries(args)) {
      strings[name] = String(value);
    }

    return this.pending.scm.ask(
      () => ({ error: uiT("ui.vbide.bridge.editorTimedOut") }),
      120000,
      (id) => this.transport.post({ type: "scm", id, body, ...strings }),
    );
  }

  /** Calls the host's Power Query service (Excel Workbook.Queries / Connections / DataMashup). */
  requestPowerQuery(
    args: Record<string, string | number>,
    body = "",
  ): Promise<Record<string, unknown>> {
    const strings: Record<string, string> = {};
    for (const [name, value] of Object.entries(args)) {
      strings[name] = String(value);
    }

    return this.pending.powerQuery.ask(
      () => ({ ok: false, refusal: uiT("ui.vbide.bridge.pqTimedOut") }),
      60000,
      (id) => this.transport.post({ type: "powerQuery", id, body, ...strings }),
    );
  }

  /** Tells the host whether the Power Query modal workbench is currently open so Ctrl+S applies modal edits. */
  notifyPowerQueryModalState(open: boolean): void {
    this.transport.post({ type: "pqModalState", open });
  }

  /** Tells the host whether any Power Query drafts have unapplied edits so Save always flushes them first. */
  notifyPowerQueryDirtyState(dirty: boolean): void {
    this.transport.post({ type: "pqDirtyState", dirty });
  }

  requestApi(args: Record<string, string>): Promise<Record<string, unknown>> {
    return this.pending.api.ask(
      () => ({ error: uiT("ui.vbide.bridge.editorTimedOut") }),
      10000,
      (id) => this.transport.post({ type: "api", id, ...args }),
    );
  }

  // --- Debugging, Documents, Search, Commands & Diagnostics ---

  isInBreakMode(): boolean {
    return this.debug.isInBreakMode();
  }

  localValue(
    model: monaco.editor.ITextModel,
    name: string,
    lineNumber?: number,
  ): { value: string; kind: string } | null {
    return this.debug.localValue(model, name, lineNumber);
  }

  modelForLocation(location: HostLocation): monaco.editor.ITextModel | null {
    return this.docSync.modelForLocation(location);
  }

  ensureDocument(module: string, project: string | null): Promise<monaco.editor.ITextModel | null> {
    return this.docSync.ensureDocument(module, project);
  }

  /** True while a host edit is being written into the model, so listeners can tell it from typing. */
  get isApplyingHostEdit(): boolean {
    return this.docSync.isApplyingHostEdit;
  }

  runCommand(command: CommandRef): void {
    if (command.target === "host") {
      if (command.id === "toggleBreakpoint") {
        const model = this.hostActiveCodeModel();
        const ed = this.ed();
        const pos = ed?.getPosition();
        if (
          model &&
          pos &&
          ed?.getModel() === model &&
          this.debug.hasBreakpointOnModelLine(model, pos.lineNumber) &&
          !this.debug.isBreakpointEnabledOnModelLine(model, pos.lineNumber)
        ) {
          this.debug.toggleBreakpointOnModel(model, pos.lineNumber);
          return;
        }
      }
      if (command.id === "clearAllBreakpoints") {
        this.breakpointsClearedAll?.();
      }
      this.debug.noteExecutionCommand(command.id);
      this.transport.post({
        type: "command",
        name: command.id,
        ...(command.project ? { project: command.project } : {}),
      });
      return;
    }

    this.runEditorCommand(command.id);
  }

  dispose(): void {
    this.docSync.dispose();
    this.debug.dispose();
  }

  handle(message: HostMessage): void {
    handleHostMessage(this.messageCtx, message);
  }

  applyTheme(setting: ThemeSetting, { report = true }: { report?: boolean } = {}): void {
    defineCustomThemes();
    const theme = effectiveTheme(setting);
    monaco.editor.setTheme(theme);
    const changed = showTheme(theme);
    // Not before the host's settings have arrived: the boot guess is the shipped "system", and a
    // developer who chose dark under a light Windows would see the title bar flip twice.
    if (report && (changed || !this.themeReported)) {
      this.themeReported = true;
      this.transport.post({
        type: "themeShown",
        light: themeIsLight(theme),
        theme: themeName(theme),
        ground: themeGround(theme),
      });
    }
  }

  /** Sends a search to the host; the answer returns as a searchResult with the same id. */
  requestSearch(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    scope: string,
  ): number {
    const id = this.nextSearchId++;
    this.transport.post({
      type: "search",
      id,
      query,
      matchCase,
      wholeWord,
      regex,
      codeOnly,
      scope,
    });
    return id;
  }

  /** Sends a replace-all; the answer lists what remained matched, plus the replaced count. */
  requestReplaceAll(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    preserveCase: boolean,
    scope: string,
    replacement: string,
    targets?: readonly {
      project?: string | undefined;
      module: string;
      line: number;
      column: number;
    }[],
    excludeTargets?: readonly {
      project?: string | undefined;
      module: string;
      line: number;
      column: number;
    }[],
  ): number {
    const id = this.nextSearchId++;
    this.transport.post({
      type: "replaceAll",
      id,
      query,
      matchCase,
      wholeWord,
      regex,
      codeOnly,
      preserveCase,
      scope,
      replacement,
      ...(targets ? { targets } : {}),
      ...(excludeTargets ? { excludeTargets } : {}),
    });
    return id;
  }

  /** Sends a single-match replace in Project or All scope; answers with that module's updated matches. */
  requestReplaceMatch(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    preserveCase: boolean,
    scope: string,
    replacement: string,
    target: {
      project?: string | undefined;
      module: string;
      line: number;
      column: number;
    },
  ): number {
    const id = this.nextSearchId++;
    this.transport.post({
      type: "replaceMatch",
      id,
      query,
      matchCase,
      wholeWord,
      regex,
      codeOnly,
      preserveCase,
      scope,
      replacement,
      targetModule: target.module,
      ...(target.project ? { targetProject: target.project } : {}),
      targetLine: target.line,
      targetColumn: target.column,
    });
    return id;
  }

  trace(text: string): void {
    this.transport.post({ type: "trace", text });
  }

  private runEditorCommand(rawId: string): void {
    this.trace(`editorCommand ${rawId}`);

    if (rawId === "xlide.openSettings") {
      this.openSettings?.();
      return;
    }

    if (rawId === "xlide.panel.immediate") {
      this.shell?.toggleImmediateFocus();
      return;
    }

    if (rawId === "xlide.panel.locals") {
      this.shell?.showLocalsPanel();
      return;
    }

    if (rawId === "xlide.panel.properties") {
      this.shell?.revealProperties();
      return;
    }

    if (rawId === "xlide.panel.explorer") {
      this.shell?.showExplorer();
      return;
    }

    if (rawId === "xlide.tab.close") {
      this.workspace?.closeActive();
      return;
    }

    if (rawId === "xlide.tab.next" || rawId === "xlide.tab.previous") {
      const target = this.workspace?.cycleTab(rawId === "xlide.tab.next" ? 1 : -1);
      this.trace(`cycle -> ${target ?? "(nothing)"}`);
      return;
    }

    if (rawId === "xlide.split.right" || rawId === "xlide.split.down") {
      this.workspace?.splitActive(rawId === "xlide.split.right" ? "right" : "down");
      return;
    }

    if ((rawId === "undo" || rawId === "redo") && this.workspace?.runActiveDesignerCommand(rawId)) {
      return;
    }

    const editor = this.ed();
    if (!editor) {
      return;
    }

    // Focus first. An editor action taken while a toolbar button has focus operates on an editor
    // that does not have it, and the ones that open a widget put it somewhere the developer cannot type.
    editor.focus();

    if (rawId === "undo") {
      this.undoOnSurface(editor);
      return;
    }

    if (rawId === "redo") {
      editor.trigger("xlide", rawId, null);
      return;
    }

    const activeDoc = this.workspace?.activeDocument() ?? null;
    const isCodeOrPq = activeDoc === null || !activeDoc.face || isPowerQueryFace(activeDoc);
    const id =
      isCodeOrPq && rawId === "actions.find"
        ? "xlide.search.open"
        : isCodeOrPq && rawId === "editor.action.startFindReplaceAction"
          ? "xlide.search.replace"
          : rawId;

    const action = editor.getAction(id);
    if (action) {
      void action.run();
      return;
    }

    if (CommandsRegistry.getCommand(id)) {
      editor.trigger("xlide", id, null);
    }
  }

  modelCensus(): { models: number; documents: number } {
    return this.docSync.modelCensus();
  }

  currentLineDrawn(): number | null {
    return this.debug.currentLineDrawn();
  }

  waitingOn(): { documents: string[]; hostActive: DocumentId | null; stoppedRows: number } {
    return {
      documents: this.docSync.pendingDocumentKeys(),
      hostActive: this.hostActive ? { ...this.hostActive } : null,
      stoppedRows: this.debug.stoppedRowCount(),
    };
  }

  /** Current lifecycle status of the background analysis engine (#567). */
  analysisStatus(): AnalysisStatus {
    return this.analysisStatusState;
  }

  /** Technical diagnostic detail when the analysis engine failed to start (#576). */
  analysisStatusDetail(): string | null {
    return this.analysisStatusDetailState;
  }

  /** The host-active document's model, which is what engine answers are computed against. */
  hostActiveModel(): monaco.editor.ITextModel | null {
    return this.hostActive && !isPowerQueryFace(this.hostActive)
      ? this.documents.get(this.hostActive.module, this.hostActive.project)
      : null;
  }

  /** The host-active live VBA code face model (null when a designer, history, or PQ tab holds focus). */
  hostActiveCodeModel(): monaco.editor.ITextModel | null {
    return this.hostActive && !this.hostActive.face
      ? this.documents.get(this.hostActive.module, this.hostActive.project)
      : null;
  }

  /** Known host-armed breakpoint lines most recently reported for `(project, module)`. */
  activeHostBreakpointLines(project: string | null, module: string): readonly number[] {
    return this.debug.activeBreakpointLinesFor(project, module);
  }

  traceNotHostActive(feature: string, model: monaco.editor.ITextModel): void {
    const host = this.hostActiveModel();
    const active = this.workspace?.activeEditor().getModel() ?? null;
    const named = this.hostActive
      ? `${this.hostActive.project ?? "(no project)"}/${this.hostActive.module}` +
        (this.hostActive.face ? ` (${this.hostActive.face})` : "")
      : "nothing";
    this.trace(
      `${feature}: refused ${model.uri.toString()}, which is not the host-active model. ` +
        `Tab list ${this.modulesRevision ?? "(none)"} named ${named}, whose model here is ` +
        `${host ? host.uri.toString() : "not open"}; the active editor holds ` +
        `${active ? active.uri.toString() : "nothing"}.`,
    );
  }

  proceduresIn(model: monaco.editor.ITextModel): readonly ProcedureRange[] {
    return this.docSync.proceduresIn(model);
  }

  announceCaret(tellHost = false): void {
    this.docSync.announceCaret(tellHost);
  }

  pruneMarkers(exists: (projectKey: string, module: string) => boolean): void {
    this.docSync.pruneMarkers(exists);
  }
}
