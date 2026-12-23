import * as monaco from "monaco-editor/editor/editor.api.js";
import { isImmediateModel } from "./immediateentry.js";
import {
  DocumentStore,
  HISTORY_URI_SCHEME,
  docKeyOf,
  isPowerQueryFace,
  knownFace,
  type DocumentId,
} from "./documents.js";
import { getModelMParse } from "./powerquery/mLanguage.js";
import { PQ_MODAL_URI_SCHEME } from "./powerquery/pqmodal.js";
import type { CodeTagItem } from "./codetags.js";
import { setSystemColours } from "./colourpicker.js";
import { setInstallPath } from "./helpdialog.js";
import { applyUpdateState } from "./updatedialog.js";
import type { ReferenceMapData } from "./referencemap.js";
import type { Shell } from "./shell.js";
import type { SearchWidget } from "./searchwidget.js";
import type { ToolbarCommand } from "./toolbar.js";
import type { Workspace } from "./workspace.js";
import { markNotTyped, takeFormattingMark } from "./format.js";
import { applySettings, type EditorSettings } from "./settings.js";
import { procedureAt, scanProceduresLines, type ProcedureRange } from "./procedureat.js";
import { visualColumnAt } from "./visualcolumn.js";
import { widenIfEmpty } from "./markerspan.js";
import {
  defineCustomThemes,
  effectiveTheme,
  showTheme,
  themeGround,
  themeIsLight,
  themeName,
  type ThemeSetting,
} from "./theme.js";
import { updateVbaLanguageFacts } from "./vba.js";
import { restoreUiPreferences } from "./preferences.js";
export type * from "./bridgeTypes.js";
export { demoTransport } from "./bridgeDemo.js";
import type {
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
  HostMarker,
  HostMessage,
  HostMoveToModuleAnswer,
  HostOutlinePayload,
  HostProcedure,
  HostRange,
  HostRefactorCandidate,
  HostRefactorVerdict,
  HostRenameAnswer,
  HostSemanticToken,
  HostSeverity,
  HostSignatureInfo,
  HostTextChange,
  HostTextEdit,
  HostTransport,
  SetTestsState,
  TestRow,
} from "./bridgeTypes.js";

interface WebView2Host {
  postMessage(message: unknown): void;
  addEventListener(type: "message", handler: (event: { data: unknown }) => void): void;
}

declare global {
  interface Window {
    chrome?: { webview?: WebView2Host };
  }
}

/** The owner the surface sets its squiggles under; anything else on a model is not ours. */
export const MARKER_OWNER = "xlide";

const SEVERITY: Record<HostSeverity, monaco.MarkerSeverity> = {
  error: monaco.MarkerSeverity.Error,
  warning: monaco.MarkerSeverity.Warning,
  info: monaco.MarkerSeverity.Info,
  hint: monaco.MarkerSeverity.Hint,
};

/** Severity words this page has already said it does not know, so each is reported once. */
const unknownSeverities = new Set<string>();

/**
 * A host severity in this page's own vocabulary, translated ONCE where findings enter the page.
 *
 * The analyzer calls its third severity `information`; this page says `info` - the marker map
 * above, the Problems pane's rank and its three toggles. The word was never translated, so each
 * consumer guessed, and they guessed differently: the pane's grouping fell through to Messages,
 * which happened to be right; its sort rank came back undefined; and the marker map fell back to
 * ERROR. Every `information` finding was drawn in the editor as a red error squiggle - since
 * `event-handler-module-scope` arrived, and then the four dead-code rules in 8.3.0, which would
 * have put an error on every unused variable in a project (2026-09-19).
 *
 * And a word nobody here knows is NOT an error. Guessing the most alarming reading is what made
 * a vocabulary mismatch look like broken code on valid lines, so an unknown severity is drawn as
 * information and said once in the console, the way an unhandled host message is.
 */
function pageSeverity(severity: string): HostSeverity {
  switch (severity) {
    case "error":
    case "warning":
    case "info":
    case "hint":
      return severity;
    case "information":
      return "info";
    default:
      if (!unknownSeverities.has(severity)) {
        unknownSeverities.add(severity);
        console.warn("[xlide] unknown finding severity, drawn as information", severity);
      }
      return "info";
  }
}

/** How many answers the colouring and outline caches hold: a tab strip a developer moves in. */
const ANSWERS_HELD = 8;

/**
 * Keeps an answer under its key, holding the last few. Insertion order is the eviction order,
 * which for tab switching is the same as least recently answered.
 */
function remember<T>(held: Map<string, T>, key: string, answer: T): void {
  held.set(key, answer);
  while (held.size > ANSWERS_HELD) {
    const oldest = held.keys().next();
    if (oldest.done) {
      return;
    }
    held.delete(oldest.value);
  }
}

function markersEqual(a: readonly HostMarker[], b: readonly HostMarker[]): boolean {
  if (a.length !== b.length) {
    return false;
  }
  for (let i = 0; i < a.length; i++) {
    const left = a[i]!;
    const right = b[i]!;
    if (
      left.startLine !== right.startLine ||
      left.startColumn !== right.startColumn ||
      left.endLine !== right.endLine ||
      left.endColumn !== right.endColumn ||
      left.severity !== right.severity ||
      left.message !== right.message ||
      (left.code ?? "") !== (right.code ?? "") ||
      (left.tag ?? "") !== (right.tag ?? "")
    ) {
      return false;
    }
  }
  return true;
}

function fromMonacoRange(range: monaco.IRange): HostRange {
  return {
    startLine: range.startLineNumber,
    startColumn: range.startColumn,
    endLine: range.endLineNumber,
    endColumn: range.endColumn,
  };
}

/**
 * One pending host round trip's bookkeeping: allocate an id, arm the timeout that resolves the
 * fallback, remember the resolver, and settle or expire exactly once.
 *
 * This table was hand-copied ten times across the bridge - ten maps, ten counters, twelve
 * request bodies and ten resolve blocks all carrying the same eight lines - and a missed
 * clearTimeout or a wrong map in one copy is a leaked timer or a promise that resolves empty
 * after the budget, both of which read as a slow host rather than a bug (the audit's B15).
 * The timeout and the fallback stay per-call on purpose: 2s for the keystroke-riding asks, 8s
 * where the host thread legitimately stalls while a large module is shown, 30s for renames,
 * 120s for a sync that can include a person choosing a folder. Those budgets are deliberate
 * and must not collapse into one constant.
 *
 * The fallback is a function so every expiry resolves a FRESH value - the rename fallback is
 * an object a caller could hold onto, and sharing one instance across timeouts would let one
 * caller's reading leak into another's.
 */
class RequestTable<T> {
  private readonly waiting = new Map<
    number,
    {
      resolve: (value: T) => void;
      timer: ReturnType<typeof setTimeout>;
    }
  >();

  private nextId = 1;

  /** Sends one request via `post`, which receives the allocated id to put on the wire. */
  ask(fallback: () => T, timeoutMs: number, post: (id: number) => void): Promise<T> {
    const id = this.nextId++;

    return new Promise<T>((resolve) => {
      const timer = setTimeout(() => {
        this.waiting.delete(id);
        resolve(fallback());
      }, timeoutMs);

      this.waiting.set(id, { resolve, timer });
      post(id);
    });
  }

  /** Settles one id with its answer. An id already expired changes nothing, by design. */
  settle(id: number, value: T): void {
    const waiter = this.waiting.get(id);
    if (waiter) {
      this.waiting.delete(id);
      clearTimeout(waiter.timer);
      waiter.resolve(value);
    }
  }

  /** Settles every currently pending request with a fresh fallback (e.g. superseded hover). */
  settleAll(fallback: () => T): void {
    for (const [id, waiter] of this.waiting) {
      this.waiting.delete(id);
      clearTimeout(waiter.timer);
      waiter.resolve(fallback());
    }
  }
}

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

  /** The floating search widget; assigned after construction, the same way openSettings is.
   * Search answers from the host route here - the widget owns the whole search UI. */
  searchWidget: SearchWidget | null = null;
  private readonly disposables: monaco.IDisposable[] = [];

  /**
   * Debug decorations - the stopped line and the breakpoint dots - ride the host-active
   * document's MODEL, not an editor: they are visible in whichever group shows that model,
   * and they survive the model moving between groups.
   */
  private currentLineDecor: { model: monaco.editor.ITextModel; ids: string[] } | null = null;

  /** The line the execution-point arrow was pressed on, while it may be being dragged. */
  private arrowDragFrom: number | null = null;
  private breakpointDecor: { model: monaco.editor.ITextModel; ids: string[] } | null = null;

  /** Lines that already carry a breakpoint, so the hover dot is not drawn over a real one. */
  private breakpointLines = new Set<number>();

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

  /** The document the host says is active - the one its native active pane shows. */
  private hostActive: DocumentId | null = null;

  /** The revision of the last tab list the host sent, which a fallback activation answers. */
  private modulesRevision: number | null = null;

  // One pending-request table per host round trip; the three rename methods share one, the
  // way they always shared a counter. Budgets and fallbacks live at the call sites.
  private readonly pendingCompletions = new RequestTable<HostCompletionItem[]>();
  private readonly pendingHovers = new RequestTable<HostHoverPayload | null>();
  private readonly pendingSignatures = new RequestTable<HostSignatureInfo | null>();
  private readonly pendingCanonicalCases = new RequestTable<HostTextEdit[]>();
  private readonly pendingCodeActions = new RequestTable<HostCodeAction[]>();
  /** The lightbulb's verdicts. An empty answer is no answer, and offers nothing. */
  private readonly pendingRefactorings = new RequestTable<HostRefactorVerdict[]>();
  private readonly pendingAnalysisRules = new RequestTable<HostAnalysisRules | null>();
  private readonly pendingSemanticTokens = new RequestTable<HostSemanticToken[] | null>();
  private readonly pendingNavigations = new RequestTable<HostLocation[]>();
  /** A lens's count of uses. Null is a count nobody could give, which the lens says in words. */
  private readonly pendingReferenceCounts = new RequestTable<number | null>();
  private readonly pendingRenames = new RequestTable<HostRenameAnswer>();
  private readonly pendingExtracts = new RequestTable<HostExtractAnswer>();
  private readonly pendingImplements = new RequestTable<HostImplementAnswer>();
  private readonly pendingEncapsulations = new RequestTable<HostEncapsulateAnswer>();
  private readonly pendingVariables = new RequestTable<HostExtractVariableAnswer>();
  private readonly pendingInlines = new RequestTable<HostInlineVariableAnswer>();
  private readonly pendingMoves = new RequestTable<HostMoveToModuleAnswer>();
  private readonly pendingParameters = new RequestTable<HostIntroduceParameterAnswer>();
  private readonly pendingOutlines = new RequestTable<HostOutlinePayload | null>();
  private readonly pendingReferenceMaps = new RequestTable<{
    map: ReferenceMapData | null;
    error?: string;
  }>();
  private readonly pendingCodeObjects = new RequestTable<HostCodeObject[] | null>();
  private readonly pendingAutoSize = new RequestTable<{ width: number; height: number } | null>();
  private readonly pendingSyncs = new RequestTable<Record<string, unknown>>();
  private readonly pendingChanges = new RequestTable<Record<string, unknown>>();
  private readonly pendingScm = new RequestTable<Record<string, unknown>>();
  private readonly pendingPowerQuery = new RequestTable<Record<string, unknown>>();
  private readonly pendingApi = new RequestTable<Record<string, unknown>>();
  /** Echo suppression: true while a host edit is being written into the model. */
  private applyingHostEdit = false;
  /** Once the host names a theme, the OS preference stops overriding it. */

  constructor(transport: HostTransport, documents: DocumentStore = new DocumentStore()) {
    this.transport = transport;
    this.documents = documents;

    // Content listeners ride the MODEL, not the editor: an edit is attributed to the document
    // it changed, whichever editor made it, which is what lets several models live at once.
    this.documents.onModelCreated = (id, model) => {
      if (!isPowerQueryFace(id)) {
        const key = docKeyOf(id.module, id.project);
        this.revisions.set(key, 0);
        const cached = this.markersByDoc.get(key);
        if (cached && cached.length > 0) {
          this.applyMarkers(model, cached);
        }
      }
      model.onDidChangeContent((event) => this.onModelContentChanged(id, model, event));
    };

    this.documents.onModelClosing = (id, model) => {
      if (!isPowerQueryFace(id)) {
        const key = docKeyOf(id.module, id.project);
        this.revisions.delete(key);
        this.markersByDoc.delete(key);
        this.hostSeqs.delete(key);
        this.invalidateDocCaches(key);
        this.docAnalysisEpoch.delete(key);
      }
      if (this.currentLineDecor?.model === model) {
        this.currentLineDecor = null;
      }
      if (this.breakpointDecor?.model === model) {
        this.breakpointDecor = null;
      }
    };

    transport.subscribe((message) => this.handle(message));
  }

  /** The active group's editor, which is what "the editor" means bridge-wide. */
  private ed(): monaco.editor.IStandaloneCodeEditor | null {
    return this.workspace?.activeEditor() ?? null;
  }

  /**
   * Wires one group's editor into the bridge: the caret authority, the breakpoint margin,
   * and its hover preview. Called once per editor as the workspace creates groups.
   *
   * Only the ACTIVE group's caret reaches the host - the caret decides what a Run acts on,
   * and there is one native caret - and only the active group's margin toggles breakpoints,
   * because the toggle targets the host-active module and a background group's margin would
   * aim at the wrong one.
   */
  attachEditor(editor: monaco.editor.IStandaloneCodeEditor): void {
    const hover = editor.createDecorationsCollection([]);
    const hoverState: GlyphHoverState = {
      active: false,
      kind: "none",
      line: -1,
      model: null,
      version: -1,
      breakable: false,
    };
    const clearHover = (): void => {
      if (hoverState.active) {
        hover.clear();
        hoverState.active = false;
        hoverState.kind = "none";
        hoverState.line = -1;
        hoverState.model = null;
        hoverState.version = -1;
      }
    };

    let mouseDownInEditor = false;
    const releaseStuckMouseDown = (): void => {
      if (!mouseDownInEditor) {
        return;
      }
      mouseDownInEditor = false;
      if (this.arrowDragFrom !== null) {
        this.arrowDragFrom = null;
        clearHover();
      }
      // Monaco's ContentHoverController and GlyphHoverController set mouseDown=true on
      // editor.onMouseDown and only clear it on editor.onMouseUp. When a mousedown inside the
      // editor (such as clicking a CodeLens) opens a modal or menu before mouseup, mouseup
      // lands outside the editor and hovers stay suppressed until the next click inside Monaco.
      const domNode = editor.getDomNode();
      if (domNode?.isConnected) {
        domNode.dispatchEvent(new PointerEvent("pointerup", { bubbles: false }));
        domNode.dispatchEvent(new MouseEvent("mouseup", { bubbles: false }));
      }
    };
    const onWindowMouseUp = (): void => {
      if (!mouseDownInEditor) {
        return;
      }
      // Defer past the current DOM event so a normal mouseup inside Monaco runs editor.onMouseUp
      // first; if mouseDownInEditor is still set afterwards, mouseup was diverted outside Monaco.
      queueMicrotask(releaseStuckMouseDown);
    };

    const attached: monaco.IDisposable[] = [
      editor.onDidChangeCursorSelection(() => {
        if (editor === this.ed()) {
          this.onSelectionChanged();
        }
      }),
      editor.onMouseDown((event) => {
        mouseDownInEditor = true;
        if (editor === this.ed()) {
          this.onMouseDown(event);
        }
      }),
      editor.onMouseUp((event) => {
        mouseDownInEditor = false;
        if (editor === this.ed()) {
          this.onMouseUp(editor, event, clearHover);
        }
      }),
      editor.onMouseMove((event) => {
        if (editor === this.ed()) {
          this.onMouseMove(event, hover, hoverState, clearHover);
        } else {
          clearHover();
        }
      }),
      editor.onMouseLeave(() => clearHover()),
    ];

    const cancelDragOnBlur = (): void => {
      if (this.arrowDragFrom !== null) {
        this.arrowDragFrom = null;
        clearHover();
      }
      releaseStuckMouseDown();
    };
    window.addEventListener("blur", cancelDragOnBlur);
    window.addEventListener("mouseup", onWindowMouseUp, true);
    window.addEventListener("pointerup", onWindowMouseUp, true);
    attached.push(
      { dispose: () => window.removeEventListener("blur", cancelDragOnBlur) },
      { dispose: () => window.removeEventListener("mouseup", onWindowMouseUp, true) },
      { dispose: () => window.removeEventListener("pointerup", onWindowMouseUp, true) },
    );

    const disposeSub = editor.onDidDispose(() => {
      disposeSub.dispose();
      for (const one of attached) {
        one.dispose();
        const at = this.disposables.indexOf(one);
        if (at >= 0) {
          this.disposables.splice(at, 1);
        }
      }
      const subAt = this.disposables.indexOf(disposeSub);
      if (subAt >= 0) {
        this.disposables.splice(subAt, 1);
      }
    });

    this.disposables.push(...attached, disposeSub);
  }

  start(timings?: BootTimings): void {
    this.transport.post(timings ? { type: "ready", timings } : { type: "ready" });
  }

  /** Asks the host to show a module. The tree names the project it means; a tab cannot yet.
   * face "design" asks for a form's designer tab instead of its code pane. `fallback` marks the
   * page's own choice in answer to the latest tab list, which the host drops once that list is
   * out of date. */
  activateModule(moduleName: string, project?: string, face?: string, fallback = false): void {
    if (this.stubReveal && this.stubReveal.module.toLowerCase() !== moduleName.toLowerCase()) {
      this.stubReveal = null;
    }
    this.transport.post({
      type: "activateModule",
      moduleName,
      ...(project ? { project } : {}),
      ...(face ? { face } : {}),
      ...(fallback && this.modulesRevision !== null ? { answering: this.modulesRevision } : {}),
    });
  }

  /**
   * Asks the host for a form's projection - the markup text and the spec it prints - and
   * routes the answer to whoever watches that form. The answer is a broadcast rather than a
   * reply: an apply, a later request, or another view of the same form all land here, and the
   * designer tab wants each one, not only the one it asked for.
   */
  requestFormMarkup(module: string, project: string | null): void {
    this.transport.post({ type: "requestFormMarkup", module, ...(project ? { project } : {}) });
  }

  /** Watches a form's projection answers; returns the unwatch. One watcher per form. */
  onFormMarkup(
    module: string,
    project: string | null,
    watcher: (payload: FormMarkupPayload) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.formMarkupWatchers.set(key, watcher);
    return () => {
      if (this.formMarkupWatchers.get(key) === watcher) {
        this.formMarkupWatchers.delete(key);
      }
    };
  }

  private readonly formMarkupWatchers = new Map<string, (payload: FormMarkupPayload) => void>();

  /** Applies the designer tab's document to the form; the outcome and a fresh projection
   * come back through the watchers. */
  applyFormMarkup(module: string, project: string | null, markup: string): void {
    this.transport.post({
      type: "applyFormMarkup",
      module,
      ...(project ? { project } : {}),
      markup,
    });
  }

  /** Watches a form's apply outcomes; returns the unwatch. One watcher per form. */
  onFormMarkupApplied(
    module: string,
    project: string | null,
    watcher: (outcome: FormMarkupApplied) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.formMarkupAppliedWatchers.set(key, watcher);
    return () => {
      if (this.formMarkupAppliedWatchers.get(key) === watcher) {
        this.formMarkupAppliedWatchers.delete(key);
      }
    };
  }

  private readonly formMarkupAppliedWatchers = new Map<
    string,
    (outcome: FormMarkupApplied) => void
  >();

  /** Asks the host to lint the document as it stands; findings return through the watcher. */
  lintFormMarkup(module: string, project: string | null, markup: string): void {
    this.transport.post({
      type: "lintFormMarkup",
      module,
      ...(project ? { project } : {}),
      markup,
    });
  }

  /** Asks for the markup language's vocabulary - every kind and its properties, measured. Not
   * keyed by form: the answer is the same for every document, and the module travels only so
   * the host can describe the Form itself from a live one. */
  requestFormMarkupVocabulary(module: string, project: string | null): void {
    this.transport.post({
      type: "requestFormMarkupVocabulary",
      module,
      ...(project ? { project } : {}),
    });
  }

  /** Watches for the vocabulary; returns the unwatch. Every designer view listens, because any
   * of them may be the one whose request is answered. */
  onFormMarkupVocabulary(watcher: (kinds: FormMarkupKind[]) => void): () => void {
    this.formMarkupVocabularyWatchers.add(watcher);
    return () => {
      this.formMarkupVocabularyWatchers.delete(watcher);
    };
  }

  private readonly formMarkupVocabularyWatchers = new Set<(kinds: FormMarkupKind[]) => void>();

  /**
   * The Tests pane pressed something: refresh, install, run, runFile, runModule, runOne,
   * runFailed or debug. `file` scopes the verb to one open file the way the pane's scope
   * selector does - without it a verb means every file that has tests. `tags` and `outcomes`
   * are the pane's filter facets as comma lists; a run verb carrying them runs exactly what
   * the filtered pane is showing, which is the whole of the Run Displayed button.
   */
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

  /** The Tests pane's whole picture arrived; the pane repaints from it. */
  testsChanged: ((tests: SetTestsState) => void) | null = null;

  /** Asks the host for project-wide comment tags; `refresh: true` forces a fresh scan. */
  requestTags(refresh = false): void {
    this.transport.post({ type: "requestTags", ...(refresh ? { refresh: true } : {}) });
  }

  /** Project-wide comment tags arrived; the Tags pane repaints from them. */
  tagsChanged: ((tags: CodeTagItem[]) => void) | null = null;

  /** A canvas double-click: the host writes or shows the control's default event handler.
   * A null control means the form itself. */
  designerEventStub(module: string, project: string | null, control: string | null): void {
    this.transport.post({
      type: "designerEventStub",
      module,
      ...(project ? { project } : {}),
      ...(control ? { control } : {}),
    });
  }

  /**
   * Bring to Front / Send to Back: MSForms' ZOrder, on the MODEL rather than on the document.
   *
   * The one canvas gesture that does not go through the text, because the dialect cannot say
   * what it does - the Controls collection a projection walks is not in z-order and does not
   * move when ZOrder is called. So this lands like a Properties panel edit: at once, with no
   * Ctrl+S in between.
   */
  designerZOrder(module: string, project: string | null, control: string, front: boolean): void {
    this.transport.post({
      type: "designerZOrder",
      module,
      ...(project ? { project } : {}),
      control,
      front,
    });
  }

  /** One of a control's properties, written straight at the model through the host's own
   * SetControlProperty - the same call the Properties panel and the api route make. The tab-order
   * dialog is what asks: a Move Up is a TabIndex write, and MSForms renumbers the rest. */
  designerSetProperty(
    module: string,
    project: string | null,
    control: string,
    property: string,
    value: string,
  ): void {
    this.transport.post({
      type: "designerSetProperty",
      module,
      ...(project ? { project } : {}),
      control,
      property,
      value,
    });
  }

  /** The canvas selection changed: the Properties panel follows it host-side. A null
   * control is the form's ground - the component itself. */
  designerSelection(module: string, project: string | null, control: string | null): void {
    this.transport.post({
      type: "designerSelection",
      module,
      ...(project ? { project } : {}),
      ...(control ? { control } : {}),
    });
  }

  /** Watches a form's lint answers; returns the unwatch. One watcher per form. */
  onFormMarkupLint(
    module: string,
    project: string | null,
    watcher: (findings: FormMarkupLintFinding[], draft: FormMarkupDraft | null) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.formMarkupLintWatchers.set(key, watcher);
    return () => {
      if (this.formMarkupLintWatchers.get(key) === watcher) {
        this.formMarkupLintWatchers.delete(key);
      }
    };
  }

  private readonly formMarkupLintWatchers = new Map<
    string,
    (findings: FormMarkupLintFinding[], draft: FormMarkupDraft | null) => void
  >();

  /** The host's Ctrl+S asking a designer tab to apply-then-save; keyed by the form. `run` is
   * F5 asking for the same apply with the form launched INSTEAD of the save - Run never
   * writes the file. */
  onDesignerApplySave(
    module: string,
    project: string | null,
    watcher: (run: boolean) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.designerApplySaveWatchers.set(key, watcher);
    return () => {
      if (this.designerApplySaveWatchers.get(key) === watcher) {
        this.designerApplySaveWatchers.delete(key);
      }
    };
  }

  private readonly designerApplySaveWatchers = new Map<string, (run: boolean) => void>();

  /** Tells the host which panel is showing, so it only watches what is being looked at. */
  panelChanged(name: string, open: boolean): void {
    this.transport.post({ type: "panel", name, open });
  }

  /** Asks the host to evaluate a line entered in the Immediate panel. */
  evaluate(text: string): void {
    this.transport.post({ type: "evaluate", text });
  }

  /**
   * Asks the host to open an address outside the surface.
   *
   * This page may not navigate anywhere, by policy - the whole point of it is that it is a fixed
   * document over a host, not a browser. The host has no such restriction and opens the address
   * in whatever the machine uses, but only if it is one of the few it holds: what is sent from
   * here is a request, not an instruction.
   */
  openExternal(url: string): void {
    this.transport.post({ type: "openExternal", url });
  }

  /**
   * The update dialog's choice, for the host to act on: it checks, downloads, verifies and
   * starts the installer, and says where it stands with setUpdate as it goes.
   */
  update(action: string): void {
    this.transport.post({ type: "update", action });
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
  ): void {
    this.pendingCaret = { module, project: project ?? null, line, column, selectLine };
    this.transport.post({
      type: "navigate",
      module,
      line,
      column,
      ...(project ? { project } : {}),
    });
    this.applyPendingCaret();
  }

  /**
   * A caret waiting for its module to be shown; applied when the active document matches. With
   * an `end` it lands as a selection from the caret to there.
   */
  private pendingCaret: {
    module: string;
    project: string | null;
    line: number;
    column: number;
    selectLine: boolean;
    end?: { line: number; column: number };
  } | null = null;

  /**
   * One stub gesture awaiting its landing: when the host's next setCaret arrives - the stub's
   * real line - the bridge routes it through navigate, which fronts the CODE face and focuses
   * the Sub. Set by the designer's eventStub dep; consumed by the first setCaret after it.
   */
  private stubReveal: { module: string; project: string | null; expiresAt: number } | null = null;

  expectStubReveal(module: string, project: string | null): void {
    this.stubReveal = { module, project, expiresAt: Date.now() + 8000 };
  }

  /**
   * Places the waiting caret if the shown module is the one it belongs to. A navigation that
   * named no project matches the module by name alone - a finding that could not say still
   * navigates - and one that named it must match both parts.
   */
  private applyPendingCaret(): void {
    const pending = this.pendingCaret;
    const model = this.model();
    if (!pending || !model || this.workspace?.activeDocument()?.face) {
      return;
    }

    const shown = this.documents.idOf(model);
    if (
      !shown ||
      shown.module.toLowerCase() !== pending.module.toLowerCase() ||
      (pending.project !== null &&
        (shown.project ?? "").toLowerCase() !== pending.project.toLowerCase())
    ) {
      return;
    }

    this.pendingCaret = null;
    const editor = this.ed();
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
    editor.focus();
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

  /** Asks the host to raise the machine's file dialog for a picture row, and to write whatever
   * the developer chooses. A page cannot produce a path, so this is the host's to do. */
  pickPicture(component: string, name: string): void {
    this.transport.post({ type: "pickPicture", component, name });
  }

  /** Tells the host the explorer's selection changed, which the properties panel follows. */
  selectComponent(name: string, project?: string | null): void {
    this.transport.post(
      project ? { type: "selectComponent", name, project } : { type: "selectComponent", name },
    );
  }

  /** Asks the host to close a module's pane, which is what closes its tab. The host holds a
   * close whose module has unsaved changes and asks back with confirmClose; the developer's
   * choice returns through the same message as the action - "save" or "discard". face
   * "design" closes a form's designer tab, which has no unsaved-text question host-side. */
  closeModule(name: string, project?: string, action?: string, face?: string): void {
    this.transport.post({
      type: "closeModule",
      name,
      ...(project ? { project } : {}),
      ...(action ? { action } : {}),
      ...(face ? { face } : {}),
    });
  }

  /**
   * Asks the host to adopt and persist one setting. The host echoes the whole set back as
   * setSettings once written, and the echo is what the page applies: a choice is real when the
   * file has it.
   *
   * ONE KEY, not the object. Every caller used to post the settings whole, built from the last
   * echo, so the second of two changes made inside one round trip carried the first one's old
   * value and took the first change back. The host leaves a field it was not sent as it is.
   */
  changeSetting<K extends keyof EditorSettings>(key: K, value: EditorSettings[K]): void {
    this.transport.post({ type: "updateSettings", [key]: value } as {
      type: "updateSettings";
    } & Partial<EditorSettings>);
  }

  /** Posts multiple setting fields atomically in one `updateSettings` message (for example language + welcome dismissal). */
  changeSettings(patch: Partial<EditorSettings>): void {
    this.transport.post({ type: "updateSettings", ...patch });
  }

  /** Restores all settings, custom themes, hotkeys, toolbar pins, and pane layouts to defaults (#475). */
  resetAllSettings(): void {
    this.transport.post({ type: "resetAllSettings" });
  }

  /**
   * Asks the host for a new component: 1 module, 2 class module, 3 form. Named project when
   * the request came from a project's own menu; the active project otherwise.
   */
  insertComponent(kind: number, project?: string): void {
    this.transport.post({ type: "insertComponent", kind, ...(project ? { project } : {}) });
  }

  /**
   * Asks the host to remove a component, the developer having already been asked whether they
   * mean it. The page does not close the tab first: the host prunes it from the pane list it
   * republishes, so the tab goes because the component went, in that order and once.
   */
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

  /** Called by the host to drive an internal drag after an external OLE drag re-enters the XLIDE window. */
  onResumeDocumentDrag?: (payload: {
    phase: "start" | "move" | "drop" | "cancel";
    module: string;
    project?: string;
    line?: number;
    member?: string;
    kind?: number;
    isProjectMap: boolean;
    clientX: number;
    clientY: number;
  }) => void;

  /** Requests a computed project reference map from the host (#494). */
  requestReferenceMap(project?: string): Promise<{ map: ReferenceMapData | null; error?: string }> {
    return this.pendingReferenceMaps.ask(
      () => ({ map: null, error: "Timed out building reference map." }),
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

  /**
   * Asks the host to perform an action of its own: a quick fix that is not a text edit, or a
   * menu item that changes the project rather than the text. `applyAttributes` with a module and
   * its project is the first; the host names the rest in its own table.
   */
  hostAction(command: string, args: (string | null | undefined)[]): void {
    this.transport.post({ type: "hostAction", command, arguments: args.map((one) => one ?? null) });
  }

  /** Asks the host to toggle the breakpoint on a line, same as clicking the margin. */
  toggleBreakpoint(line: number): void {
    this.transport.post({ type: "breakpointToggleRequested", line });
  }

  /**
   * Asks the host what can be typed at an offset. Resolves empty rather than rejecting when the
   * host is slow or gone, because a completion that fails is a list that does not open, not an
   * error anybody should see.
   */
  requestCompletions(offset: number, triggerCharacter?: string): Promise<HostCompletionItem[]> {
    return this.pendingCompletions.ask(
      () => [],
      2000,
      (id) =>
        this.transport.post(
          triggerCharacter
            ? { type: "completion", id, offset, triggerCharacter }
            : { type: "completion", id, offset },
        ),
    );
  }

  /**
   * The same three questions about the Immediate pane's entry line (#97). The host answers them
   * in the scope the line will run in - the stopped procedure in break mode, the module on screen
   * otherwise - so `text` travels with the request and offsets are into it. The replies come
   * back the way the code window's do, on the same ids.
   */
  /** Tells the host the developer is back in the editor: a sheet tab renamed meanwhile shows (#98). */
  surfaceFocused(): void {
    this.transport.post({ type: "surfaceFocused" });
  }

  /** Pauses or resumes host-level accelerator interception while recording a custom shortcut. */
  setHotkeyRecording(active: boolean): void {
    this.transport.post({ type: "hotkeyRecording", active });
  }

  requestImmediateCompletions(
    text: string,
    offset: number,
    triggerCharacter?: string,
  ): Promise<HostCompletionItem[]> {
    return this.pendingCompletions.ask(
      () => [],
      2000,
      (id) =>
        this.transport.post(
          triggerCharacter
            ? { type: "immediateCompletion", id, text, offset, triggerCharacter }
            : { type: "immediateCompletion", id, text, offset },
        ),
    );
  }

  requestImmediateHover(text: string, offset: number): Promise<HostHoverPayload | null> {
    return this.pendingHovers.ask(
      () => null,
      2000,
      (id) => this.transport.post({ type: "immediateHover", id, text, offset }),
    );
  }

  requestImmediateSignatureHelp(text: string, offset: number): Promise<HostSignatureInfo | null> {
    return this.pendingSignatures.ask(
      () => null,
      2000,
      (id) => this.transport.post({ type: "immediateSignatureHelp", id, text, offset }),
    );
  }

  /**
   * Asks the host what the identifier at an offset is. Resolves null rather than rejecting when
   * the host is slow or gone: a hover that fails is a tooltip that does not appear, not an error.
   */
  requestHover(offset: number): Promise<HostHoverPayload | null> {
    this.pendingHovers.settleAll(() => null);
    return this.pendingHovers.ask(
      () => null,
      2000,
      (id) => this.transport.post({ type: "hover", id, offset }),
    );
  }

  /**
   * Asks the host for the call tip at an offset. Resolves null rather than rejecting: a tip that
   * fails is a tip that does not show.
   */
  requestSignatureHelp(offset: number): Promise<HostSignatureInfo | null> {
    return this.pendingSignatures.ask(
      () => null,
      2000,
      (id) => this.transport.post({ type: "signatureHelp", id, offset }),
    );
  }

  /**
   * Asks the host what can be fixed over a span. Resolves empty rather than rejecting: a fix that
   * fails is a lightbulb that does not appear, which is what an unfixable line looks like anyway.
   */
  /**
   * Asks the host for the analyzer rule catalog and the machine's standing overrides. Null when
   * the engine is not up yet - which is "not yet", never "no rules", so a caller keeps what it
   * has rather than rendering an empty catalog as the truth.
   */
  requestAnalysisRules(): Promise<HostAnalysisRules | null> {
    return this.pendingAnalysisRules.ask(
      () => null,
      5000,
      (id) => this.transport.post({ type: "analysisRules", id }),
    );
  }

  /**
   * Changes one analyzer rule's severity for this machine: off, warning, error, information, or
   * "default" to clear the override. The host validates against the analyzer's own guard, saves
   * to the settings file, and provokes the reanalysis that moves every pane's findings.
   */
  setRuleSeverity(code: string, severity: string): void {
    this.transport.post({ type: "setRuleSeverity", code, severity });
  }

  /**
   * Asks the host to write an inline suppression - `' @xlide-analysis-disable-next-line <code>`
   * above the finding's line - into a module by name, open or not. The host flushes the active
   * editor first, so the directive lands in the text as typed.
   */
  suppressFinding(module: string, project: string | null, line: number, code: string): void {
    this.transport.post({ type: "suppressFinding", module, project, line, code });
  }

  /**
   * The fixes the host offers over a span. Of the shown module by default; the Problems pane
   * names a finding's module, which need not be the shown one.
   */
  requestCodeActions(
    start: number,
    end: number,
    target?: { module: string; project: string | null },
  ): Promise<HostCodeAction[]> {
    return this.pendingCodeActions.ask(
      () => [],
      2000,
      (id) =>
        this.transport.post({
          type: "codeAction",
          id,
          start,
          end,
          ...(target ? { module: target.module, project: target.project } : {}),
        }),
    );
  }

  /**
   * Asks the host which of the lightbulb's candidate refactorings would go through, before any is
   * offered: one verdict per candidate, in order - null where it would, the planner's refusal
   * where it would not. Null for the whole answer when none came back or it does not line up
   * with what was asked, which the lightbulb reads as nothing vouched for.
   */
  requestRefactorings(candidates: HostRefactorCandidate[]): Promise<(string | null)[] | null> {
    return this.pendingRefactorings
      .ask(
        () => [],
        2000,
        (id) => this.transport.post({ type: "refactorings", id, candidates }),
      )
      .then((verdicts) =>
        verdicts.length !== candidates.length
          ? null
          : verdicts.map((one) =>
              one.applies === true ? null : (one.refused ?? "Refused without a reason."),
            ),
      );
  }

  /**
   * Asks the host for the case corrections over a span. Resolves empty rather than rejecting: a
   * recase that fails is a line left as typed, and the next pass over it will ask again.
   *
   * `fullLength` is the length of the text the offsets belong to. The host answers from its own
   * shadow of this model, rebuilt from the changes posted above, and offsets carry no evidence
   * of which text they were taken from: against the wrong one they land inside other words. The
   * host compares the two and refuses rather than answering about a text it does not hold
   * (lessons.md 83).
   */
  requestCanonicalCase(
    start: number,
    end: number,
    fullLength: number,
    options: { single?: boolean; completeHeader?: boolean } = {},
  ): Promise<HostTextEdit[]> {
    return this.pendingCanonicalCases.ask(
      () => [],
      2000,
      (id) =>
        this.transport.post({
          type: "canonicalCase",
          id,
          start,
          end,
          fullLength,
          ...(options.single ? { single: true } : {}),
          ...(options.completeHeader ? { completeHeader: true } : {}),
        }),
    );
  }

  /**
   * Asks the host for a module's procedures, for its node in the tree. Resolves null - never
   * empty - when no answer comes: a timeout is not a statement that the module has no
   * procedures, and the difference decides whether the tree keeps what it already shows. The
   * window is generous because the host thread legitimately stalls for seconds while a large
   * module is being shown, and the answer queued behind that stall is still a good answer.
   */
  /**
   * Asks the host what an import or export would do, or asks for it to be done.
   *
   * The arguments go through untouched and the answer comes back as the host's own JSON, because
   * the host answers this and the xlide api's `sync` route from the SAME call. Shaping it here
   * would be a second opinion about what a plan is, and second opinions drift.
   *
   * Resolves to an object carrying `error` rather than rejecting: a folder that has gone away is
   * something the dialog says, not something that throws.
   */
  requestSync(args: Record<string, string>, body = ""): Promise<Record<string, unknown>> {
    // The budget is long because it covers reading every module of a project and, for a
    // browse, a developer deciding where to put them.
    return this.pendingSyncs.ask(
      () => ({ error: "The editor did not answer in time. Try again." }),
      120000,
      (id) => this.transport.post({ type: "sync", id, body, ...args }),
    );
  }

  /**
   * Asks the change log something. Read-only, always: there is no verb here that writes.
   *
   * The budget is generous because the answer compares whole module texts to work out its counts
   * - which is exactly why this is asked when a developer opens the pane and never on a write.
   */
  requestChanges(args: Record<string, string>): Promise<Record<string, unknown>> {
    return this.pendingChanges.ask(
      () => ({ error: "The editor did not answer in time. Try again." }),
      30000,
      (id) => this.transport.post({ type: "changes", id, ...args }),
    );
  }

  /**
   * Asks about the api door, or moves it: `{action: "state"}` reads, `{action: "on"|"off"}` opens
   * or shuts it and answers the state that resulted.
   *
   * NOT ASKED THROUGH THE API ITSELF, which would be a door whose only handle is inside the room.
   * This rides the page's own channel to the host - the same one settings and the change log use -
   * so it answers whether the door is open or shut.
   */
  /**
   * Called when the host has recorded a change. The Changes pane uses it to say its numbers are
   * a reading rather than a live count - it does NOT make the pane re-read, which is the whole
   * point of the pane being asked rather than pushed.
   */
  changesStamped: ((stamp: number) => void) | undefined;

  /**
   * Asks the source control brain something, or tells it to do something: the same words the
   * xlide api's `scm` route takes, with the body carrying module names one per line where an
   * action wants them.
   *
   * The budget is long because the answer may run git and a save of the file before it -
   * a push to a remote is bounded at two minutes host-side, and the page must outwait it rather
   * than report a timeout over an action that then lands. Every value is posted as a string,
   * because the host copies only string fields into the route's arguments.
   */
  requestScm(args: Record<string, string | number>, body = ""): Promise<Record<string, unknown>> {
    const strings: Record<string, string> = {};
    for (const [name, value] of Object.entries(args)) {
      strings[name] = String(value);
    }

    return this.pendingScm.ask(
      () => ({ error: "The editor did not answer in time. Try again." }),
      120000,
      (id) => this.transport.post({ type: "scm", id, body, ...strings }),
    );
  }

  /**
   * Called when the host saw the repository or the export folder move: a save exported, a
   * commit landed, a branch changed, a file was edited from outside. The pane and the blame
   * layer re-read a moment later; nothing is pushed.
   */
  scmStamped: ((stamp: number) => void) | undefined;

  /** Calls the host's Power Query service (Excel Workbook.Queries / Connections / DataMashup). */
  requestPowerQuery(
    args: Record<string, string | number>,
    body = "",
  ): Promise<Record<string, unknown>> {
    const strings: Record<string, string> = {};
    for (const [name, value] of Object.entries(args)) {
      strings[name] = String(value);
    }

    return this.pendingPowerQuery.ask(
      () => ({ ok: false, refusal: "Power Query did not answer in time. Try again." }),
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

  /** Called when the host bumped its Power Query mutation stamp. */
  powerQueryStamped: ((stamp: number) => void) | undefined;

  /** Called when the host's Ctrl+S asks an active Power Query code tab to apply its draft before saving. */
  powerQueryApplySaveRequested: ((queryName: string, project: string | null) => void) | undefined;

  /** Called when the user edits a Power Query M code tab model. */
  onPowerQueryTextChanged:
    | ((queryName: string, project: string | null, model: monaco.editor.ITextModel) => void)
    | undefined;

  /** Called once per page session when the analysis engine first pushes language facts. */
  onEngineReady: (() => void) | undefined;
  private engineReadyNotified = false;

  requestApi(args: Record<string, string>): Promise<Record<string, unknown>> {
    return this.pendingApi.ask(
      () => ({ error: "The editor did not answer in time. Try again." }),
      10000,
      (id) => this.transport.post({ type: "api", id, ...args }),
    );
  }

  /**
   * The objects a module can handle events of, for the code window's Object list (#101): its
   * own object, a form's controls, its WithEvents variables, each with its events. Null when no
   * answer came, which the lists read as "keep what is shown".
   */
  /**
   * The objects a module can handle events of, read from the text on screen: a WithEvents line
   * typed a moment ago is in the list before the host has seen it.
   */
  requestCodeObjects(
    module: string,
    project: string | undefined,
    text: string,
  ): Promise<HostCodeObject[] | null> {
    return this.pendingCodeObjects.ask(
      () => null,
      8000,
      (id) =>
        this.transport.post({
          type: "codeObjects",
          id,
          module,
          ...(project ? { project } : {}),
          text,
        }),
    );
  }

  /** An event picked in the Procedure list: the host goes to its handler, writing it first if need be. */
  goToEventHandler(module: string, project: string | null, object: string, event: string): void {
    this.transport.post({
      type: "eventHandler",
      module,
      ...(project ? { project } : {}),
      object,
      event,
    });
  }

  /** In-flight outline requests keyed by document+version+epoch so Explorer and Outline share one RPC. */
  private readonly inFlightOutlines = new Map<string, Promise<HostOutlinePayload | null>>();

  requestOutlineFull(module: string, project?: string): Promise<HostOutlinePayload | null> {
    // Held the same way the colouring is, and for the same measurement: a 7,200-procedure module
    // answers 343,317 characters, and the tree asked for it again on every activation.
    const model = this.documents.get(module, project ?? null);
    const docKey = docKeyOf(module, project ?? null);
    const epoch = this.analysisEpoch;
    const docEpoch = this.docAnalysisEpoch.get(docKey) ?? 0;
    const key = model ? `${docKey}@${model.getVersionId()}#${epoch}:${docEpoch}` : null;
    if (key) {
      const held = this.outlineByDoc.get(key);
      if (held) {
        return Promise.resolve(held);
      }
      const pending = this.inFlightOutlines.get(key);
      if (pending) {
        return pending;
      }
    }

    const request = this.pendingOutlines
      .ask(
        () => null,
        8000,
        (id) =>
          this.transport.post({ type: "outline", id, module, ...(project ? { project } : {}) }),
      )
      .then((payload) => {
        if (
          key &&
          payload &&
          this.analysisEpoch === epoch &&
          (this.docAnalysisEpoch.get(docKey) ?? 0) === docEpoch
        ) {
          remember(this.outlineByDoc, key, payload);
        }

        return payload;
      })
      .finally(() => {
        if (key && this.inFlightOutlines.get(key) === request) {
          this.inFlightOutlines.delete(key);
        }
      });

    if (key) {
      this.inFlightOutlines.set(key, request);
    }
    return request;
  }

  requestOutline(module: string, project?: string): Promise<HostProcedure[] | null> {
    return this.requestOutlineFull(module, project).then((payload) =>
      payload ? payload.procedures : null,
    );
  }

  requestOutlineSymbols(module: string, project?: string): Promise<HostProcedure[] | null> {
    return this.requestOutlineFull(module, project).then((payload) =>
      payload ? payload.symbols : null,
    );
  }

  /**
   * What MSForms' own AutoSize would make a control, for the canvas's "Size to Fit".
   *
   * The host measures and puts the control straight back; nothing is changed by asking. Null is
   * a control with no natural size - an AutoSize it does not have, or one it would not answer -
   * and the caller says so rather than resizing anything to nothing.
   */
  requestDesignerAutoSize(
    module: string,
    project: string | null,
    control: string,
  ): Promise<{ width: number; height: number } | null> {
    return this.pendingAutoSize.ask(
      () => null,
      8000,
      (id) =>
        this.transport.post({
          type: "designerAutoSize",
          id,
          module,
          control,
          ...(project ? { project } : {}),
        }),
    );
  }

  /**
   * Asks the host where the symbol at an offset is declared, or everywhere in the project it is
   * used. Resolves empty rather than rejecting: navigation that fails is a click that does not
   * move the cursor.
   */
  requestNavigation(
    offset: number,
    references: boolean,
    includeDeclaration = true,
    of?: DocumentId | null,
  ): Promise<HostLocation[]> {
    // NAMED, when the asker knows which module it means. Unnamed, the host answers for the
    // module it is showing, which is right for a key pressed in the focused editor and wrong for
    // a lens clicked in the other half of a split: the click and the activation it causes are
    // two messages, and the question must not depend on which one the host reads first.
    const named = of ? { module: of.module, ...(of.project ? { project: of.project } : {}) } : {};
    return this.pendingNavigations.ask(
      () => [],
      8000,
      (id) =>
        this.transport.post(
          references
            ? { type: "references", id, offset, includeDeclaration, ...named }
            : { type: "definition", id, offset },
        ),
    );
  }

  /**
   * Asks the host how many places in the project use the symbol at an offset of one module, its
   * declaration aside. Named by module, the way colouring is: a split draws lenses in two modules
   * at once, and a count for "whichever the host is showing" would land over the wrong one.
   * Null is a count nobody could give - no engine, no such module, or no answer in time.
   */
  requestReferenceCount(model: monaco.editor.ITextModel, offset: number): Promise<number | null> {
    const shown = this.documents.idOf(model);
    if (!shown) {
      return Promise.resolve(null);
    }

    return this.pendingReferenceCounts.ask(
      () => null,
      8000,
      (id) =>
        this.transport.post({
          type: "referenceCount",
          id,
          module: shown.module,
          ...(shown.project ? { project: shown.project } : {}),
          offset,
        }),
    );
  }

  /** The runner's tests as it last sent them; empty until it has said anything. */
  private testRows: readonly TestRow[] = [];

  tests(): readonly TestRow[] {
    return this.testRows;
  }

  /**
   * Asks the host to rename a symbol everywhere it is used in the project.
   *
   * The HOST does the renaming, not the page: modules with no tab open have no model to edit,
   * and they are exactly the ones a rename must not miss. So nothing comes back but a summary,
   * and the open tabs are refreshed by the ordinary document sync.
   */
  /**
   * Asks the host to put the last rename back.
   *
   * The host holds it, not the page: a rename edits several modules and the editor's undo stack
   * is per model, so Ctrl+Z in the module you are looking at would reverse that module's share
   * and leave every other one renamed - a half-renamed project, which is worse than no undo.
   */
  /**
   * The rename Ctrl+Z would take back, while it is still the next thing to undo.
   *
   * `settled` holds, per module the rename touched, the version id that module reached once the
   * host's new text arrived. Monaco returns an alternative version id to an earlier value when
   * the developer undoes back to that state, so comparing against it answers "has anything been
   * typed here since the rename" without keeping a copy of the text.
   */
  private renameUndoable: {
    modules: Set<string>;
    project: string | null;
    settled: Map<string, number>;
  } | null = null;

  /**
   * Is the last rename the next thing an undo in this model should reverse?
   *
   * Both halves matter. The module must be one the rename WROTE - undoing in a module it never
   * touched is an ordinary undo - and that module must be exactly where the rename left it, so
   * anything typed since is taken back first, in the order it was done.
   *
   * Matched on the project as well as the name, because two projects can both hold a Module1
   * and only one of them was renamed.
   */
  renameIsNextUndo(model: monaco.editor.ITextModel): boolean {
    const pending = this.renameUndoable;
    const id = this.documents.idOf(model);
    if (!pending || !id || id.face || (pending.project ?? null) !== (id.project ?? null)) {
      return false;
    }

    const settled = pending.settled.get(id.module.toLowerCase());
    return settled !== undefined && settled === model.getAlternativeVersionId();
  }

  /**
   * A rename landed: from here until it is undone or superseded, Ctrl+Z means put it back.
   *
   * THE NEW TEXT HAS ALREADY ARRIVED BY NOW. The host sends each rewritten module and only then
   * answers the request - measured in the message log, the texts at seq 501 and the result at
   * 502 - so recording the settle point only as text arrives recorded nothing at all, and undo
   * fell through to monaco's, reversing one module's share of the rename and leaving the rest
   * (the first cut of this, 2026-08-30). Read here, where the models are already updated, and
   * again on any later adopt, so neither order can miss it.
   */
  private renameLanded(answer: HostRenameAnswer, project: string | null): HostRenameAnswer {
    if (answer.refused || answer.modules.length === 0) {
      // Preserve an existing undoable multi-module rename when a later attempt is refused,
      // matching the host's _undoableRename lifecycle.
      return answer;
    }

    const settled = new Map<string, number>();
    for (const module of answer.modules) {
      const model = this.documents.get(module, project);
      if (model) {
        settled.set(module.toLowerCase(), model.getAlternativeVersionId());
      }
    }

    this.renameUndoable = {
      modules: new Set(answer.modules.map((one) => one.toLowerCase())),
      project,
      settled,
    };
    return answer;
  }

  /** The project the rename is about: whichever one the developer is renaming in. */
  private activeProject(): string | null {
    const model = this.workspace?.activeEditor().getModel() ?? null;
    return (model ? this.documents.idOf(model)?.project : null) ?? null;
  }

  requestRenameUndo(): Promise<HostRenameAnswer> {
    // Clear synchronously before posting so a rapid double Ctrl+Z cannot dispatch a duplicate
    // undoRename while the first is still in flight, and so a stale reply cannot clear a newer rename.
    this.renameUndoable = null;
    return this.pendingRenames.ask(
      () => ({ modules: [], replaced: 0, refused: "The undo timed out, so nothing changed." }),
      30000,
      (id) => this.transport.post({ type: "undoRename", id }),
    );
  }

  /**
   * The host's whole-project reversal of the last rename, saying what it did.
   *
   * Said out loud because there is no dialog and no diff: several modules the developer may not
   * have open just changed back, and "nothing appeared to happen" is the only other report.
   */
  async undoRename(): Promise<void> {
    const answer = await this.requestRenameUndo();
    this.shell?.notify(
      answer.refused ??
        `Rename put back: ${answer.modules.length} module` +
          `${answer.modules.length === 1 ? "" : "s"}.`,
    );
  }

  /**
   * What undo means on this surface: the rename, when that is what the developer just did, and
   * monaco's own undo the rest of the time.
   *
   * The question is narrow on purpose. Only when the model in front of them is one the last
   * rename WROTE, and is still exactly where that rename left it, does undo mean the rename.
   * Type one character first and Ctrl+Z takes that character back, in the order it was done,
   * like anywhere else.
   */
  undoOnSurface(editor: monaco.editor.IStandaloneCodeEditor): void {
    const model = editor.getModel();
    if (model && this.renameIsNextUndo(model)) {
      void this.undoRename();
      return;
    }

    editor.trigger("xlide", "undo", null);
  }

  requestModuleRename(
    module: string,
    project: string | null,
    newName: string,
  ): Promise<HostRenameAnswer> {
    return this.pendingRenames
      .ask(
        () => ({ modules: [], replaced: 0, refused: "The rename timed out, so nothing changed." }),
        30000,
        (id) =>
          this.transport.post({
            type: "renameModule",
            id,
            module,
            newName,
            ...(project ? { project } : {}),
          }),
      )
      .then((answer) => this.renameLanded(answer, project ?? this.activeProject()));
  }

  /**
   * Lifts the selected lines into their own procedure, through the host.
   *
   * The HOST does the writing, the way rename does, so nothing is edited here: the module comes
   * back through the ordinary document sync. What is recorded here is that the next Ctrl+Z means
   * put it back - an edit the host made is not on this editor's undo stack, and without this the
   * key would take back whatever the developer typed before it instead.
   */
  requestExtractMethod(
    startLine: number,
    endLine: number,
    newName: string,
  ): Promise<HostExtractAnswer> {
    const project = this.activeProject();
    return this.pendingExtracts
      .ask(
        () => ({
          procedure: null,
          from: null,
          signature: null,
          module: null,
          refused: "The extraction timed out, so nothing changed.",
        }),
        30000,
        (id) => this.transport.post({ type: "extractMethod", id, startLine, endLine, newName }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: 1,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Writes the stubs a class owes an interface it declares, through the host.
   *
   * Nothing is asked of the developer, because nothing about the members is theirs to decide: the
   * names and signatures are the interface's. Undo is armed the way an extraction's is.
   */
  requestImplementInterface(interfaceName?: string): Promise<HostImplementAnswer> {
    const project = this.activeProject();
    return this.pendingImplements
      .ask(
        () => ({
          interfaces: [],
          added: [],
          module: null,
          refused: "The request timed out, so nothing changed.",
        }),
        30000,
        (id) =>
          this.transport.post({
            type: "implementInterface",
            id,
            ...(interfaceName ? { interfaceName } : {}),
          }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: answer.added.length,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Puts a property pair in front of one module variable, through the host.
   *
   * Nothing outside the module changes, because the property keeps the variable's name - which is
   * also why there is nothing to ask the developer. Undo is armed the way the others are.
   */
  requestEncapsulateField(fieldName: string): Promise<HostEncapsulateAnswer> {
    const project = this.activeProject();
    return this.pendingEncapsulations
      .ask(
        () => ({
          field: null,
          backingField: null,
          accessors: [],
          module: null,
          refused: "The request timed out, so nothing changed.",
        }),
        30000,
        (id) => this.transport.post({ type: "encapsulateField", id, fieldName }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: answer.accessors.length,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Gives a selected expression a name, through the host.
   *
   * OFFSETS, not lines: an expression is part of a line. The type and whether the assignment
   * needs `Set` are the analyzer's answers, so nothing here decides them.
   */
  requestExtractVariable(
    startOffset: number,
    endOffset: number,
    newName: string,
  ): Promise<HostExtractVariableAnswer> {
    const project = this.activeProject();
    return this.pendingVariables
      .ask(
        () => ({
          variable: null,
          declaredType: null,
          isObject: false,
          expression: null,
          module: null,
          refused: "The extraction timed out, so nothing changed.",
        }),
        30000,
        (id) =>
          this.transport.post({ type: "extractVariable", id, startOffset, endOffset, newName }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: 1,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Replaces a local with what it was assigned, through the host. Nothing to ask the developer:
   * what the name stands for is already in the code.
   */
  requestInlineVariable(offset: number): Promise<HostInlineVariableAnswer> {
    const project = this.activeProject();
    return this.pendingInlines
      .ask(
        () => ({
          variable: null,
          value: null,
          replaced: 0,
          module: null,
          refused: "The request timed out, so nothing changed.",
        }),
        30000,
        (id) => this.transport.post({ type: "inlineVariable", id, offset }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: answer.replaced,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Moves a procedure into another module, through the host. Several modules can be rewritten -
   * the two it moves between, and anything holding a qualified call - so the undo slot is armed
   * with all of them, the way a rename's is.
   */
  requestMoveToModule(offset: number, targetModule: string): Promise<HostMoveToModuleAnswer> {
    const project = this.activeProject();
    return this.pendingMoves
      .ask(
        () => ({
          moved: null,
          from: null,
          to: null,
          modules: [],
          requalified: 0,
          refused: "The move timed out, so nothing changed.",
        }),
        30000,
        (id) => this.transport.post({ type: "moveToModule", id, offset, targetModule }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused ? [] : answer.modules,
            replaced: answer.modules.length,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Turns a local into a parameter, through the host. Every caller is rewritten too, so the undo
   * slot is armed with all of them.
   */
  requestIntroduceParameter(offset: number): Promise<HostIntroduceParameterAnswer> {
    const project = this.activeProject();
    return this.pendingParameters
      .ask(
        () => ({
          parameter: null,
          declaredType: null,
          value: null,
          procedure: null,
          modules: [],
          callSites: 0,
          refused: "The request timed out, so nothing changed.",
        }),
        30000,
        (id) => this.transport.post({ type: "introduceParameter", id, offset }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused ? [] : answer.modules,
            replaced: answer.callSites,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  requestRename(offset: number, newName: string): Promise<HostRenameAnswer> {
    const project = this.activeProject();
    return this.pendingRenames
      .ask(
        () => ({ modules: [], replaced: 0, refused: "The rename timed out, so nothing changed." }),
        30000,
        (id) => this.transport.post({ type: "rename", id, offset, newName }),
      )
      .then((answer) => this.renameLanded(answer, project));
  }

  /**
   * The variables in scope where execution is stopped, or empty when it is not stopped.
   *
   * The Locals panel's own reading, kept so a hover can answer with a value. Empty the moment
   * execution resumes, because a value from a frame that has gone is worse than no value: it
   * looks current and is not.
   */
  private stoppedLocals: { expression: string; value: string; kind: string; depth?: number }[] = [];

  /**
   * What the debugger says this name is worth right now, or null when nothing is stopped, the
   * name is not in scope, or the caret is not in the module execution stopped in.
   *
   * That last guard matters. The Locals panel holds ONE frame, and a name in some other module
   * can easily match one of its variables; showing that value on a hover in a procedure that is
   * not running would be a confident lie. The stopped module is the one the surface is showing,
   * because the host brings it forward when it breaks.
   */
  localValue(
    model: monaco.editor.ITextModel,
    name: string,
  ): { value: string; kind: string } | null {
    if (this.stoppedLocals.length === 0 || model !== this.hostActiveModel()) {
      return null;
    }

    const wanted = name.toLowerCase();
    const found = this.stoppedLocals.find(
      (row) => (row.depth ?? 0) === 0 && row.expression.toLowerCase() === wanted,
    );

    // A row with no value is a parent node in the panel's tree, not a reading.
    return found && found.value.length > 0 ? { value: found.value, kind: found.kind } : null;
  }

  /** The model a host location names, or null when that module has no tab open. */
  modelForLocation(location: HostLocation): monaco.editor.ITextModel | null {
    return this.documents.get(location.module, location.project ?? null);
  }

  /** Documents asked for and not yet arrived, so a second ask joins the first. */
  private readonly pendingDocuments = new Map<string, Promise<monaco.editor.ITextModel | null>>();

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
    const held = this.documents.get(module, project);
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
        resolve(this.documents.get(module, project));
      }, 4000);

      this.documentWaiters.set(key, () => {
        clearTimeout(timer);
        this.documentWaiters.delete(key);
        this.pendingDocuments.delete(key);
        resolve(this.documents.get(module, project));
      });

      this.transport.post({
        type: "requestDocument",
        module,
        ...(project ? { project } : {}),
      });
    });

    this.pendingDocuments.set(key, waiting);
    return waiting;
  }

  /** Callbacks waiting on a document's text, by document key. */
  private readonly documentWaiters = new Map<string, () => void>();

  /**
   * Asks the host to colour a model. Addressed by the model's own document, not by whichever is
   * host-active: the editor colours every model it is showing, and a split shows two.
   *
   * Resolves null rather than empty when the host cannot answer, so the caller can keep the
   * colouring already on screen - a module that suddenly loses its analysed colours reads as the
   * analysis having broken, which is exactly what it would be lying about.
   */
  requestSemanticTokens(
    model: monaco.editor.ITextModel,
    accept?: (tokens: HostSemanticToken[]) => boolean,
  ): Promise<HostSemanticToken[] | null> {
    const shown = this.documents.idOf(model);
    if (!shown) {
      return Promise.resolve(null);
    }

    // ANSWERED FROM HERE WHEN NOTHING CAN HAVE CHANGED IT. The editor asks its provider every
    // time a model is shown, so switching to a tab re-fetched the whole module's colouring: on a
    // 64,802-line module that is 1,328,608 characters across the bridge for an answer identical
    // to the one already painted, and it made every switch cost a third of a second with the
    // host's message pump stalling inside it (measured 2026-08-21).
    //
    // Two things change the answer and both are known here: the model's own version, which moves
    // on every edit, and the analysis moving under it, which is exactly what semanticsMayHaveMoved
    // announces - and that clears this.
    const askedVersion = model.getVersionId();
    const docKey = docKeyOf(shown.module, shown.project ?? null);
    const epoch = this.analysisEpoch;
    const docEpoch = this.docAnalysisEpoch.get(docKey) ?? 0;
    const key = `${docKey}@${askedVersion}#${epoch}:${docEpoch}`;
    const held = this.colouringByDoc.get(key);
    if (held) {
      return Promise.resolve(held);
    }

    return this.pendingSemanticTokens
      .ask(
        () => null,
        8000,
        (id) =>
          this.transport.post({
            type: "semanticTokens",
            id,
            module: shown.module,
            ...(shown.project ? { project: shown.project } : {}),
          }),
      )
      .then((tokens) => {
        // Null is "the host could not answer", which the caller turns into "keep what is
        // painted". Holding on to that would keep the module uncoloured until something else
        // moved, so only a real answer matching the current version, epoch, and text is kept.
        if (
          tokens &&
          !model.isDisposed() &&
          model.getVersionId() === askedVersion &&
          this.analysisEpoch === epoch &&
          (this.docAnalysisEpoch.get(docKey) ?? 0) === docEpoch &&
          (!accept || accept(tokens))
        ) {
          remember(this.colouringByDoc, key, tokens);
        }

        return tokens;
      });
  }

  /** Bumped whenever analysis moves so in-flight pre-analysis replies cannot poison caches. */
  private analysisEpoch = 0;
  private readonly docAnalysisEpoch = new Map<string, number>();
  private semanticsMoveQueued = false;

  private invalidateDocCaches(docKey: string): void {
    this.docAnalysisEpoch.set(docKey, (this.docAnalysisEpoch.get(docKey) ?? 0) + 1);
    const prefix = `${docKey}@`;
    for (const k of this.colouringByDoc.keys()) {
      if (k.startsWith(prefix)) this.colouringByDoc.delete(k);
    }
    for (const k of this.outlineByDoc.keys()) {
      if (k.startsWith(prefix)) this.outlineByDoc.delete(k);
    }
    for (const k of this.inFlightOutlines.keys()) {
      if (k.startsWith(prefix)) this.inFlightOutlines.delete(k);
    }
  }

  private scheduleSemanticsMoved(): void {
    if (this.semanticsMoveQueued) {
      return;
    }
    this.semanticsMoveQueued = true;
    queueMicrotask(() => {
      this.semanticsMoveQueued = false;
      this.semanticsMayHaveMoved?.();
    });
  }

  /**
   * The colouring last answered for a document at a version. A FEW of them, not one: the whole
   * point is switching between tabs, and a cache holding only the newest answer misses every
   * time two modules alternate, which is the case that was reported.
   */
  private readonly colouringByDoc = new Map<string, HostSemanticToken[]>();

  /** The last outline answered for one module at one version, for the same reason. */
  private readonly outlineByDoc = new Map<string, HostOutlinePayload>();

  /** True while a host edit is being written into the model, so listeners can tell it from typing. */
  get isApplyingHostEdit(): boolean {
    return this.applyingHostEdit;
  }

  /**
   * Runs a toolbar command.
   *
   * An editor command is run here; a host command is sent on. The editor's caret has to reach the
   * host before a host command runs, because the host runs the procedure its own caret is in, and
   * it is sent by the same selection message the caret already produces.
   */
  runCommand(command: ToolbarCommand): void {
    if (command.target === "host") {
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
    if (this.caretRescanTimer !== undefined) {
      window.clearTimeout(this.caretRescanTimer);
      this.caretRescanTimer = undefined;
    }
    for (const disposable of this.disposables) {
      disposable.dispose();
    }
    this.disposables.length = 0;
  }

  handle(message: HostMessage): void {
    switch (message.type) {
      case "openDocument":
        this.openDocument(message.moduleName, message.project ?? null, message.text);
        this.noteHostSeq(message.moduleName, message.project ?? null, message.seq);
        return;
      case "resendDocument":
        this.resendDocument(message.moduleName, message.project ?? null);
        return;
      case "adoptLines":
        this.adoptLines(message.moduleName, message.project ?? null, message.seq, message.lines);
        return;
      case "clearDocuments":
        this.clearDocuments();
        return;
      case "syncDocument":
        this.syncDocument(message.moduleName, message.project ?? null, message.text);
        this.noteHostSeq(message.moduleName, message.project ?? null, message.seq);
        return;
      case "notice":
        // A refusal notice from OnDesignerEventStub means no setCaret will follow.
        this.stubReveal = null;
        this.shell?.notify(message.text, message.sticky === true);
        return;
      case "editorCommand":
        this.runEditorCommand(message.id);
        return;
      case "immediateResult":
        this.shell?.appendImmediate(message.text, message.failed ? "failed" : "result");
        return;
      case "setModules": {
        // The open list is the models' truth too: a pane closed anywhere disposes its model
        // here, undo history and all, the same moment its tab leaves the strip. Designer and
        // history tabs ride the list wearing their face; their keys differ from the code
        // panes', so the model store - which only ever holds code documents - is untouched.
        const open: DocumentId[] = message.modules.map((module, index) => {
          const face = knownFace((message.faces ?? [])[index]);
          return {
            module,
            project: (message.projects ?? [])[index] ?? null,
            ...(face ? { face } : {}),
          };
        });
        this.documents.closeMissing(open.filter((id) => !id.face || isPowerQueryFace(id)));

        const activeFace = knownFace(message.activeFace);
        this.hostActive = message.active
          ? {
              module: message.active,
              project: message.activeProject ?? null,
              ...(activeFace ? { face: activeFace } : {}),
            }
          : null;

        // Before setOpen, which is where the page answers this list when it answers at all.
        this.modulesRevision = typeof message.revision === "number" ? message.revision : null;

        this.workspace?.setOpen(open, message.dirty ?? [], this.hostActive);
        this.shell?.setWorkspaceEmpty(open.length === 0);
        const resolvedActive = this.hostActive ?? this.workspace?.activeDocument() ?? null;
        this.shell?.setActiveModule(
          resolvedActive?.module ?? null,
          resolvedActive?.project ?? null,
          resolvedActive?.face ?? null,
        );

        // A navigation whose module just became the shown one lands its caret now.
        this.applyPendingCaret();
        return;
      }
      case "setFindings": {
        const mapped = message.findings.map((finding) => ({
          ...finding,
          severity: pageSeverity(finding.severity),
        }));
        this.shell?.setFindings(mapped);
        this.workspace?.setFindings(mapped);
        return;
      }
      case "setProjects":
        this.shell?.setProjects(message.projects, message.host);
        return;
      case "setDiagnostics": {
        const docKey = docKeyOf(message.moduleName, message.project ?? null);
        const changed = this.setDiagnostics(
          message.moduleName,
          message.project ?? null,
          message.markers.map((marker) => ({ ...marker, severity: pageSeverity(marker.severity) })),
        );
        // Semantics ride the same analysis the markers do, and monaco re-queries tokens only
        // on EDITS - so colouring computed before the project seeded stood stale until the
        // developer happened to type (caught 2026-08-19: NameBox.SetFocus plain in a fresh
        // session while hover called it a method; a reload painted it). Whoever registers
        // the provider hangs a refresh here.
        if (changed) {
          this.invalidateDocCaches(docKey);
          this.scheduleSemanticsMoved();
        }
        return;
      }
      case "analysisMoved":
        this.analysisEpoch += 1;
        this.colouringByDoc.clear();
        this.outlineByDoc.clear();
        this.semanticsMayHaveMoved?.();
        return;
      case "setCurrentLine":
        this.setCurrentLine(message.line);
        return;
      case "setBreakpoints":
        this.setBreakpoints(message.lines);
        return;
      case "confirmClose":
        this.shell?.confirmClose(message.name, message.project ?? null);
        return;
      case "confirmBreakEdit":
        this.shell?.confirmBreakEdit(message.name, () =>
          this.runCommand({ id: "reset", target: "host", icon: "debug-stop", label: "Reset" }),
        );
        return;
      case "formMarkup":
        // Keyed by the FORM, not the tab: the answer describes the module, and whoever draws
        // it - today the designer tab's two halves - subscribes under the form's own key.
        this.formMarkupWatchers.get(docKeyOf(message.moduleName, message.project ?? null))?.(
          message,
        );
        return;
      case "formMarkupApplied":
        this.formMarkupAppliedWatchers.get(docKeyOf(message.moduleName, message.project ?? null))?.(
          message,
        );
        return;
      case "formMarkupLint":
        this.formMarkupLintWatchers.get(docKeyOf(message.moduleName, message.project ?? null))?.(
          message.findings,
          message.draft ? { form: message.draftForm ?? null, controls: message.draft } : null,
        );
        return;
      case "formMarkupVocabulary":
        // Not keyed by form: the vocabulary is the LANGUAGE's, so every listener hears it and
        // the first designer tab to open pays for all of them.
        for (const watcher of this.formMarkupVocabularyWatchers) {
          watcher(message.kinds);
        }
        return;
      case "designerApplySave":
        this.designerApplySaveWatchers.get(docKeyOf(message.moduleName, message.project ?? null))?.(
          message.run === true,
        );
        return;
      case "revealLine":
        this.ed()?.revealLineInCenterIfOutsideViewport(message.line);
        return;
      case "setCaret":
        // A stub gesture's landing: the host just wrote (or found) the handler and this caret
        // is its line, so the reveal happens NOW, with the real line, through the same
        // navigate the row menu's Go-to rides - code face fronted, Sub focused. One writer,
        // nothing to race (2026-08-19; the placeholder this replaces lost by 5ms).
        if (this.stubReveal) {
          const reveal = this.stubReveal;
          this.stubReveal = null;
          const matchesTarget =
            message.module === undefined ||
            message.module.toLowerCase() === reveal.module.toLowerCase();
          if (Date.now() <= reveal.expiresAt && matchesTarget) {
            this.navigate(
              reveal.module,
              message.line,
              message.column,
              true,
              reveal.project ?? undefined,
            );
            return;
          }
        }

        // NAMED WITH ITS MODULE, the caret waits for that module to be the one showing: the
        // host has just asked for it, and the page activates documents on its own time, so a
        // caret placed at once lands in whichever editor is still active. With an end it is a
        // SELECTION - the token a compile error named, selected as the native editor selects it
        // after the error box closes (#86).
        if (message.module !== undefined) {
          this.pendingCaret = {
            module: message.module,
            project: message.project ?? null,
            line: message.line,
            column: message.column,
            selectLine: false,
            ...(message.endLine !== undefined && message.endColumn !== undefined
              ? { end: { line: message.endLine, column: message.endColumn } }
              : {}),
          };
          this.applyPendingCaret();
          return;
        }

        // The caret decides what an editor command acts on, and the host copies it into the
        // native pane before running one, so this is how anything outside the page aims a
        // Run or a Step at a particular procedure. With an end, it is a selection.
        if (message.endLine !== undefined && message.endColumn !== undefined) {
          const span = new monaco.Range(
            message.line,
            message.column,
            message.endLine,
            message.endColumn,
          );
          this.ed()?.setSelection(span);
          this.ed()?.revealRangeInCenterIfOutsideViewport(span);
          return;
        }
        this.ed()?.setPosition({ lineNumber: message.line, column: message.column });
        this.ed()?.revealLineInCenterIfOutsideViewport(message.line);
        return;
      case "setMenu":
        this.shell?.setMenu(message.path, message.items);
        return;
      case "setChrome":
        this.shell?.setMenuBarVisible(message.menuBar);
        return;
      case "setNativeImmediate":
        this.shell?.setNativeImmediateOpen(message.open);
        return;
      case "resumeDocumentDrag":
        this.onResumeDocumentDrag?.({
          phase: message.phase,
          module: message.module,
          ...(message.project ? { project: message.project } : {}),
          ...(typeof message.line === "number" ? { line: message.line } : {}),
          ...(message.member ? { member: message.member } : {}),
          ...(typeof message.kind === "number" ? { kind: message.kind } : {}),
          isProjectMap: Boolean(message.isProjectMap),
          clientX: message.clientX,
          clientY: message.clientY,
        });
        return;
      case "setInstallPath":
        setInstallPath(message.path);
        return;
      case "setUpdate":
        applyUpdateState(message.state, message.open);
        return;
      case "setSystemColours":
        // What this machine calls a button face today: the colour picker's System half, which
        // only the host can answer.
        setSystemColours(message.colours);
        return;
      case "setProperties":
        this.shell?.setProperties(message.component, message.kind, message.properties);
        return;
      case "completionResult":
        this.pendingCompletions.settle(message.id, message.items);
        return;
      case "hoverResult":
        this.pendingHovers.settle(message.id, message.hover);
        return;
      case "signatureHelpResult":
        this.pendingSignatures.settle(message.id, message.signature);
        return;
      case "canonicalCaseResult":
        this.pendingCanonicalCases.settle(message.id, message.edits);
        return;
      case "analysisRulesResult":
        this.pendingAnalysisRules.settle(
          message.id,
          message.failed ? null : { rules: message.rules, overrides: message.overrides },
        );
        break;

      case "codeActionResult":
        this.pendingCodeActions.settle(message.id, message.actions);
        return;
      case "refactoringsResult":
        this.pendingRefactorings.settle(message.id, message.verdicts ?? []);
        return;
      case "renameResult":
        this.pendingRenames.settle(message.id, {
          modules: message.modules,
          replaced: message.replaced,
          refused: message.refused ?? null,
        });
        return;
      case "introduceParameterResult":
        this.pendingParameters.settle(message.id, {
          parameter: message.parameter ?? null,
          declaredType: message.declaredType ?? null,
          value: message.value ?? null,
          procedure: message.procedure ?? null,
          modules: message.modules,
          callSites: message.callSites,
          refused: message.refused ?? null,
        });
        return;
      case "moveToModuleResult":
        this.pendingMoves.settle(message.id, {
          moved: message.moved ?? null,
          from: message.from ?? null,
          to: message.to ?? null,
          modules: message.modules,
          requalified: message.requalified,
          refused: message.refused ?? null,
        });
        return;
      case "inlineVariableResult":
        this.pendingInlines.settle(message.id, {
          variable: message.variable ?? null,
          value: message.value ?? null,
          replaced: message.replaced,
          module: message.module ?? null,
          refused: message.refused ?? null,
        });
        return;
      case "extractVariableResult":
        this.pendingVariables.settle(message.id, {
          variable: message.variable ?? null,
          declaredType: message.declaredType ?? null,
          isObject: message.isObject,
          expression: message.expression ?? null,
          module: message.module ?? null,
          refused: message.refused ?? null,
        });
        return;
      case "encapsulateResult":
        this.pendingEncapsulations.settle(message.id, {
          field: message.field ?? null,
          backingField: message.backingField ?? null,
          accessors: message.accessors,
          module: message.module ?? null,
          refused: message.refused ?? null,
        });
        return;
      case "implementResult":
        this.pendingImplements.settle(message.id, {
          interfaces: message.interfaces,
          added: message.added,
          module: message.module ?? null,
          refused: message.refused ?? null,
        });
        return;
      case "extractResult":
        this.pendingExtracts.settle(message.id, {
          procedure: message.procedure ?? null,
          from: message.from ?? null,
          signature: message.signature ?? null,
          module: message.module ?? null,
          refused: message.refused ?? null,
        });
        return;
      case "navigationResult":
        this.pendingNavigations.settle(message.id, message.locations);
        return;
      case "referenceCountResult":
        // Below zero is the host saying it could not ask: no engine, or no such module.
        this.pendingReferenceCounts.settle(message.id, message.count >= 0 ? message.count : null);
        return;
      case "semanticTokensResult":
        // A failed answer is a shrug, not a statement of colourlessness.
        this.pendingSemanticTokens.settle(message.id, message.failed ? null : message.tokens);
        return;
      case "syncResult": {
        let answer: Record<string, unknown>;
        try {
          answer = JSON.parse(message.json) as Record<string, unknown>;
        } catch {
          answer = { error: "the host's answer could not be read" };
        }
        this.pendingSyncs.settle(message.id, answer);
        return;
      }
      case "changesResult": {
        let answer: Record<string, unknown>;
        try {
          answer = JSON.parse(message.json) as Record<string, unknown>;
        } catch {
          answer = { error: "the host's answer could not be read" };
        }
        this.pendingChanges.settle(message.id, answer);
        return;
      }
      case "changesStamp": {
        // Carries no counts, so there is nothing to apply - only somebody to tell.
        this.changesStamped?.(message.stamp);
        return;
      }
      case "scmResult": {
        let answer: Record<string, unknown>;
        try {
          answer = JSON.parse(message.json) as Record<string, unknown>;
        } catch {
          answer = { error: "the host's answer could not be read" };
        }
        this.pendingScm.settle(message.id, answer);
        return;
      }
      case "scmStamp": {
        this.scmStamped?.(message.stamp);
        return;
      }
      case "powerQueryResult": {
        let answer: Record<string, unknown>;
        try {
          answer = JSON.parse(message.json) as Record<string, unknown>;
        } catch {
          answer = { ok: false, refusal: "the host's Power Query answer could not be read" };
        }
        this.pendingPowerQuery.settle(message.id, answer);
        return;
      }
      case "powerQueryStamp": {
        this.powerQueryStamped?.(message.stamp);
        return;
      }
      case "powerQueryApplySave": {
        this.powerQueryApplySaveRequested?.(message.queryName, message.project ?? null);
        return;
      }
      case "apiResult": {
        let answer: Record<string, unknown>;
        try {
          answer = JSON.parse(message.json) as Record<string, unknown>;
        } catch {
          answer = { error: "the host's answer could not be read" };
        }
        this.pendingApi.settle(message.id, answer);
        return;
      }
      case "referenceMapResult":
        this.pendingReferenceMaps.settle(message.id, {
          map: message.map ?? null,
          ...(message.error ? { error: message.error } : {}),
        });
        return;
      case "outlineResult":
        // A failed answer is a shrug, not a statement of emptiness.
        this.pendingOutlines.settle(
          message.id,
          message.failed
            ? null
            : {
                procedures: message.procedures,
                symbols: message.symbols ?? message.procedures,
              },
        );
        return;
      case "codeObjectsResult":
        this.pendingCodeObjects.settle(message.id, message.failed ? null : message.objects);
        return;
      case "designerAutoSizeResult":
        this.pendingAutoSize.settle(
          message.id,
          message.width === null || message.height === null
            ? null
            : { width: message.width, height: message.height },
        );
        return;
      case "setLanguageFacts":
        updateVbaLanguageFacts(message.types, message.procedures);
        if (!this.engineReadyNotified) {
          this.engineReadyNotified = true;
          this.onEngineReady?.();
        }
        return;
      case "searchResult":
        this.searchWidget?.showSearchResults(
          message.id,
          message.matches,
          message.truncated,
          message.replaced ?? 0,
          message.invalid ?? false,
        );
        return;
      case "setLocals":
        // Kept as well as shown. The panel draws them; the hover uses them for data tips, which
        // is the same reading answering a different question.
        this.stoppedLocals = (message.stopped ?? false) ? (message.rows ?? []) : [];
        this.shell?.setLocals(
          message.stopped ?? false,
          message.context ?? null,
          message.rows ?? [],
        );
        return;
      case "setWatches":
        this.shell?.setWatches(message.stopped, message.rows ?? []);
        return;
      case "setDebugState":
        // Leaving break mode drops the values immediately, without waiting for a locals push to
        // say so. Reset produced no such push, so a hover went on reporting `label = "twin"`
        // from a frame that no longer existed: a reading that looks current and is not is worse
        // than none at all (2026-08-07).
        if (message.mode !== "break") {
          this.stoppedLocals = [];
        }

        this.shell?.setDebugMode(message.mode);
        return;
      case "setTests":
        this.testRows = message.rows;
        this.testsChanged?.(message);
        return;
      case "setTags":
        this.tagsChanged?.(message.tags);
        return;
      case "obLibrariesResult":
      case "obTypesResult":
      case "obMembersResult":
      case "setTheme":
        // The Object Browser is its own page in its own window now; its answers never
        // arrive on the editor's transport. Its theme is told to it, not to the editor.
        return;
      case "setSettings":
        // Handed over whole. Coercing here as well as in applySettings meant two normalisations
        // of the same six values, and the second one silently decided what a missing field meant.
        applySettings(message);
        return;
      case "setUiState":
        restoreUiPreferences(
          message.values,
          (key, value) => this.transport.post({ type: "uiStateChanged", key, value }),
          message.preferShared,
        );
        return;
      default: {
        const unknown: never = message;
        console.warn("[xlide] unhandled host message", unknown);
      }
    }
  }

  /**
   * Shows the theme the developer's Theme setting comes to: the code editor's colours, the
   * document's `data-theme` (the light surface keys on it), and the host, which dresses the title
   * bar to match (#114). Called at boot, when the setting changes, and when Windows changes mode -
   * which only moves anything under "system" and "high-contrast".
   */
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

  /** Whether the host has been told a theme yet: the first one goes whether or not it moved. */
  private themeReported = false;

  /**
   * Runs a command the host named: one of Monaco's actions, or one of the surface's own.
   *
   * The host reaches for this when a route it owns lands on something the surface owns: a claimed
   * key, or a menu item whose native version acts on the covered pane. Undo and redo are built
   * into the editor rather than registered, so they are triggered by name; the panel commands are
   * not editor commands at all and go to the shell.
   */
  /**
   * Writes a line into the host's log, because the page has no log of its own that support can
   * read. For the moments when the question is which side of the bridge went quiet.
   */
  private nextSearchId = 1;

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
    });
    return id;
  }
  trace(text: string): void {
    this.transport.post({ type: "trace", text });
  }

  /** Opens the settings dialog; wired by the page's entry point, which owns the dialog. */
  openSettings: (() => void) | null = null;

  private runEditorCommand(id: string): void {
    this.trace(`editorCommand ${id}`);

    if (id === "xlide.openSettings") {
      this.openSettings?.();
      return;
    }

    if (id === "xlide.panel.immediate") {
      this.shell?.toggleImmediateFocus();
      return;
    }

    if (id === "xlide.panel.locals") {
      this.shell?.showLocalsPanel();
      return;
    }

    if (id === "xlide.panel.properties") {
      this.shell?.revealProperties();
      return;
    }

    if (id === "xlide.panel.explorer") {
      this.shell?.showExplorer();
      return;
    }

    // Tab cycling arrives from the host because the browser swallows Ctrl+PageDown for its own
    // tab switching before the page could ever see the key. Cycling is within the active group.
    if (id === "xlide.tab.close") {
      // The workspace knows which tab is active and which project it belongs to, so nothing has
      // to be guessed from a name. It goes through the same gate the tab's own X uses, so a
      // module with unsaved changes still gets the question.
      this.workspace?.closeActive();
      return;
    }

    if (id === "xlide.tab.next" || id === "xlide.tab.previous") {
      const target = this.workspace?.cycleTab(id === "xlide.tab.next" ? 1 : -1);
      this.trace(`cycle -> ${target ?? "(nothing)"}`);
      return;
    }

    if (id === "xlide.split.right" || id === "xlide.split.down") {
      this.workspace?.splitActive(id === "xlide.split.right" ? "right" : "down");
      return;
    }

    if ((id === "undo" || id === "redo") && this.workspace?.runActiveDesignerCommand(id)) {
      return;
    }

    const editor = this.ed();
    if (!editor) {
      return;
    }

    // Focus first. An editor action taken while a toolbar button has focus operates on an editor
    // that does not have it, and the ones that open a widget put it somewhere the developer cannot type.
    editor.focus();

    if (id === "undo") {
      this.undoOnSurface(editor);
      return;
    }

    if (id === "redo") {
      editor.trigger("xlide", id, null);
      return;
    }

    editor.getAction(id)?.run();
  }

  private model(): monaco.editor.ITextModel | null {
    return this.ed()?.getModel() ?? null;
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
      documents: this.documents.all().length,
    };
  }

  /**
   * The line the current-statement marker is on, or null when none is drawn.
   *
   * Read from the DECORATION rather than from the number that was last sent, because those are
   * different claims: the marker follows the model's own edits once it is placed, and the one
   * worth reporting is where it actually sits. Issue #9's photograph is this marker on an `Enum`
   * member of a module that had never run, and nothing could ask the surface where it was.
   */
  currentLineDrawn(): number | null {
    const held = this.currentLineDecor;
    const [first] = held?.ids ?? [];
    if (!held || first === undefined) {
      return null;
    }

    return held.model.getDecorationRange(first)?.startLineNumber ?? null;
  }

  /**
   * What the page is still waiting on, for the xlide api's `ui` route.
   *
   * A document request that never comes home fails as a four-second silence, and the surface
   * shows nothing while it does. Without this, "the tab is blank" and "the text has not arrived
   * yet" look identical from outside, which is two rounds of reading the wrong code.
   */
  waitingOn(): { documents: string[]; hostActive: DocumentId | null; stoppedRows: number } {
    return {
      documents: [...this.pendingDocuments.keys()],
      hostActive: this.hostActive ? { ...this.hostActive } : null,
      stoppedRows: this.stoppedLocals.length,
    };
  }

  /** The host-active document's model, which is what engine answers are computed against. */
  hostActiveModel(): monaco.editor.ITextModel | null {
    return this.hostActive && !isPowerQueryFace(this.hostActive)
      ? this.documents.get(this.hostActive.module, this.hostActive.project)
      : null;
  }

  /**
   * Says in the host's log what each side held when a provider refused a model because it is not
   * the host-active one.
   *
   * The 0.20.0 gate's fifth run met "Rename works in the module the editor is showing" once, and
   * five replays and a stress loop of late page answers could not produce it again. Nothing in the
   * log said which side had moved, because the page never said what it believed. So a refusal on
   * this check names the model it refused, the module the last tab list named active and which
   * list that was, the model that resolves to here, and what the active editor holds: enough to
   * tell a twin workbook's module, a fallback the host never took and a text that never arrived
   * apart (2026-09-23).
   */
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

  /** Shows the empty workspace: every pane is closed and the editor should say so. */
  private clearDocuments(): void {
    this.markersByDoc.clear();
    this.colouringByDoc.clear();
    this.outlineByDoc.clear();
    this.inFlightOutlines.clear();
    this.hostSeqs.clear();
    this.renameUndoable = null;
    this.setCurrentLine(null);
    this.setBreakpoints([]);

    this.applyingHostEdit = true;
    try {
      this.workspace?.clear();
      this.documents.clear();
    } finally {
      this.applyingHostEdit = false;
    }

    this.hostActive = null;
    this.pendingCaret = null;
    this.shell?.setWorkspaceEmpty(true);
  }

  /**
   * A module is open: its model exists from here until its pane closes. Idempotent - a model
   * that already exists adopts the text in place (the host re-opens everything after a page
   * reload, and re-sends a clean document whose module changed underneath), keeping its undo
   * stack and caret. Which group shows it is the workspace's business, decided when the tab
   * list arrives.
   */
  private openDocument(moduleName: string, project: string | null, text: string): void {
    this.documents.open(moduleName, project, text, (model, adopted) =>
      this.adoptText(model, adopted),
    );
    this.shell?.setWorkspaceEmpty(false);

    // A group left with nothing to show asked for this; now it can.
    this.workspace?.documentOpened(moduleName, project);
    this.applyPendingCaret();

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
    const showing = this.workspace?.editorShowing(model) ?? null;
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

    // WHERE THE RENAME LEFT THIS MODULE. A rename is applied by the host and arrives here as
    // ordinary adopted text, so this is the moment its edit is on the module's undo stack and
    // the version id can be taken. Anything typed afterwards moves the id away from this value,
    // which is how Ctrl+Z knows to take that back first.
    const renamed = this.renameUndoable;
    const adoptedId = this.documents.idOf(model);
    if (
      renamed &&
      adoptedId &&
      (renamed.project ?? null) === (adoptedId.project ?? null) &&
      renamed.modules.has(adoptedId.module.toLowerCase())
    ) {
      renamed.settled.set(adoptedId.module.toLowerCase(), model.getAlternativeVersionId());
    }

    if (adoptedId) {
      this.onDocumentTextChanged?.(adoptedId.module, adoptedId.project);
    }

    // Set again, because replacing the text collapsed them all onto its end. Without this a
    // defect reported on line six is drawn under the last line of the module.
    const id = this.documents.idOf(model);
    if (id) {
      this.applyMarkers(model, this.markersByDoc.get(docKeyOf(id.module, id.project)) ?? []);
    }
  }

  private noteHostSeq(moduleName: string, project: string | null, seq: number | undefined): void {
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
  private adoptLines(
    moduleName: string,
    project: string | null,
    seq: number,
    lines: { line: number; expected: string; text: string }[],
  ): void {
    const model = this.documents.get(moduleName, project);
    if (!model || model.isDisposed() || this.hostSeqs.get(docKeyOf(moduleName, project)) !== seq) {
      return;
    }

    const caretLines = new Set<number>();
    const showing = this.workspace?.editorShowing(model) ?? null;
    for (const selection of showing?.getSelections() ?? []) {
      for (let line = selection.startLineNumber; line <= selection.endLineNumber; line++) {
        caretLines.add(line);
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

    markNotTyped(model);
    const selections = showing?.getSelections() ?? null;
    model.pushEditOperations(selections, edits, () => selections);
  }

  /** The host has lost track of a document's text and asks for all of it. */
  private resendDocument(moduleName: string, project: string | null): void {
    const model = this.documents.get(moduleName, project);
    const seq = this.hostSeqs.get(docKeyOf(moduleName, project));
    if (!model || model.isDisposed() || seq === undefined) {
      return;
    }
    this.trace(
      `resendDocument: ${moduleName}, ${model.getValueLength()} character(s) against text ${seq}`,
    );
    this.transport.post({
      type: "documentText",
      moduleName,
      ...(project === null ? {} : { project }),
      seq,
      text: model.getValue(),
    });
  }

  private syncDocument(moduleName: string, project: string | null, text: string): void {
    const model = this.documents.get(moduleName, project);
    if (model && model.getValue() !== text) {
      this.adoptText(model, text);
    }
  }

  private onModelContentChanged(
    id: DocumentId,
    model: monaco.editor.ITextModel,
    event: monaco.editor.IModelContentChangedEvent,
  ): void {
    if (this.applyingHostEdit || model.isDisposed()) {
      return;
    }

    if (isPowerQueryFace(id)) {
      if (model === this.ed()?.getModel()) {
        this.scheduleCaretRescan();
      }
      this.onPowerQueryTextChanged?.(id.module, id.project, model);
      return;
    }

    const key = docKeyOf(id.module, id.project);
    const revision = (this.revisions.get(key) ?? 0) + 1;
    const hostSeq = this.hostSeqs.get(key);
    this.revisions.set(key, revision);

    // The procedure under a still caret can change with the text above it; debounce so typing in
    // large modules does not rescan every line on each keystroke.
    if (model === this.ed()?.getModel()) {
      this.scheduleCaretRescan();
    }
    this.onDocumentTextChanged?.(id.module, id.project);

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
    this.transport.post({
      type: "contentChanged",
      moduleName: id.module,
      ...(id.project === null ? {} : { project: id.project }),
      revision,
      changes,
      fullLength: model.getValueLength(),
      ...(hostSeq === undefined ? {} : { seq: hostSeq }),
      ...(takeFormattingMark(model) ? { source: "format" as const } : {}),
    });
  }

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
    const activeDoc = this.workspace?.activeDocument();
    if (activeDoc && isPowerQueryFace(activeDoc)) {
      const editor = this.ed();
      const model = editor?.getModel() ?? null;
      const position = editor?.getPosition() ?? null;
      if (!editor || !model || !position) {
        if (this.caretRescanTimer !== undefined) {
          clearTimeout(this.caretRescanTimer);
          this.caretRescanTimer = undefined;
        }
        this.shell?.setPowerQueryCaret(null, null, 1, null);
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
      this.shell?.setPowerQueryCaret(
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
      this.shell?.setPosition(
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
      this.shell?.setCaret(null, null, 1, null);
      return;
    }

    const editor = this.ed();
    const model = editor?.getModel() ?? null;
    const position = editor?.getPosition() ?? null;
    if (!editor || !model || !position) {
      this.shell?.setCaret(null, null, 1, null);
      return;
    }

    const id = this.documents.idOf(model);
    const procedure =
      id && !id.face ? procedureAt(this.proceduresOf(model), position.lineNumber) : null;
    this.shell?.setCaret(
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
      this.shell?.setPosition(
        selection.positionLineNumber,
        visualCol,
        selectedChars,
        selectedLines,
        selection.positionColumn,
      );
      this.transport.post({
        type: "selectionChanged",
        startLine: selection.startLineNumber,
        startColumn: selection.startColumn,
        endLine: selection.endLineNumber,
        endColumn: selection.endColumn,
      });
    }
  }

  /** The active editor's selection moved: the shell and the host both hear the new caret. */
  private onSelectionChanged(): void {
    this.announceCaret(true);
  }

  private onMouseDown(event: monaco.editor.IEditorMouseEvent): void {
    if (!event.event.leftButton) {
      return;
    }
    // A drag released outside the editor never saw its mouse-up; it ends with the next press.
    this.arrowDragFrom = null;
    if (event.target.type !== monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN) {
      return;
    }
    if (isPowerQueryFace(this.workspace?.activeDocument() ?? {})) {
      return;
    }
    const line = event.target.position?.lineNumber;
    if (line === undefined) {
      return;
    }

    // A press on the yellow arrow may be the start of a drag to a new execution point, as in the
    // native editor (issue #82). Whether it was is known only on release, so the breakpoint
    // toggle waits for the mouse-up: released on the same line it is a click and toggles.
    if (
      line === this.currentLineDrawn() &&
      this.currentLineDecor?.model === this.ed()?.getModel()
    ) {
      this.arrowDragFrom = line;
      return;
    }

    // The page never toggles the breakpoint itself; the host owns the set and answers with
    // setBreakpoints.
    this.transport.post({ type: "breakpointToggleRequested", line });
  }

  /**
   * Ends a drag of the execution-point arrow. Dropped on another line, the caret goes there and
   * the host's own Set Next Statement runs, which validates the line exactly as Ctrl+F9 would
   * (it refuses a line outside the stopped procedure). The caret is announced first on the same
   * transport, so the host acts on the dropped line.
   */
  private onMouseUp(
    editor: monaco.editor.IStandaloneCodeEditor,
    event: monaco.editor.IEditorMouseEvent,
    clearHover: () => void,
  ): void {
    if (!event.event.leftButton) {
      return;
    }
    const from = this.arrowDragFrom;
    if (from === null) {
      return;
    }
    this.arrowDragFrom = null;
    clearHover();

    const to = event.target.position?.lineNumber;
    if (to === undefined) {
      return;
    }
    if (to === from) {
      this.transport.post({ type: "breakpointToggleRequested", line: from });
      return;
    }

    editor.setPosition({
      lineNumber: to,
      column: editor.getModel()?.getLineFirstNonWhitespaceColumn(to) || 1,
    });
    this.runCommand({
      id: "setNextStatement",
      target: "host",
      icon: "",
      label: "Set Next Statement",
    });
  }

  private setDiagnostics(
    moduleName: string,
    project: string | null,
    markers: HostMarker[],
  ): boolean {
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

    const model = this.documents.get(moduleName, project);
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
      if (!exists(projectKey, module) && !this.documents.get(module, projectKey || null)) {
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

  /**
   * Replaces one held set of model decorations. Clears the previous model's when the target
   * moved - the stopped line must not survive on a module the debugger has left - and applies
   * the new set on the model that carries it now.
   */
  private applyModelDecor(
    held: { model: monaco.editor.ITextModel; ids: string[] } | null,
    model: monaco.editor.ITextModel | null,
    decorations: monaco.editor.IModelDeltaDecoration[],
  ): { model: monaco.editor.ITextModel; ids: string[] } | null {
    if (held && held.model !== model && !held.model.isDisposed()) {
      held.model.deltaDecorations(held.ids, []);
    }

    if (!model) {
      return null;
    }

    const previous = held && held.model === model ? held.ids : [];
    return { model, ids: model.deltaDecorations(previous, decorations) };
  }

  private setCurrentLine(line: number | null): void {
    const model = line === null ? null : this.hostActiveModel();
    this.currentLineDecor = this.applyModelDecor(
      this.currentLineDecor,
      model,
      line === null || model === null
        ? []
        : [
            {
              range: new monaco.Range(line, 1, line, 1),
              options: {
                isWholeLine: true,
                className: "xlide-current-line",
                glyphMarginClassName: "xlide-current-line-glyph",
                overviewRuler: {
                  color: "#ffd24a",
                  position: monaco.editor.OverviewRulerLane.Full,
                },
                stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
              },
            },
          ],
    );
  }

  private onMouseMove(
    event: monaco.editor.IEditorMouseEvent,
    hover: monaco.editor.IEditorDecorationsCollection,
    hoverState: GlyphHoverState,
    clearHover: () => void,
  ): void {
    // While the arrow is being dragged, the preview is the arrow on the line it would land on.
    if (this.arrowDragFrom !== null) {
      if ((event.event.buttons & 1) === 0) {
        this.arrowDragFrom = null;
        clearHover();
        return;
      }
      const target = event.target.position?.lineNumber;
      if (target === undefined || target === this.arrowDragFrom) {
        clearHover();
        return;
      }
      if (hoverState.active && hoverState.kind === "drag" && hoverState.line === target) {
        return;
      }
      hover.set([
        {
          range: new monaco.Range(target, 1, target, 1),
          options: {
            isWholeLine: true,
            glyphMarginClassName: "xlide-current-line-glyph xlide-current-line-drag",
          },
        },
      ]);
      hoverState.active = true;
      hoverState.kind = "drag";
      hoverState.line = target;
      return;
    }

    const line =
      event.target.type === monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN
        ? event.target.position?.lineNumber
        : undefined;

    // Power Query tabs do not support VBA breakpoints; never paint breakpoint hover glyphs.
    if (isPowerQueryFace(this.workspace?.activeDocument() ?? {})) {
      clearHover();
      return;
    }

    // Nothing under the pointer, or a line that already has one: either way there is nothing
    // useful to preview.
    if (line === undefined || this.breakpointLines.has(line)) {
      clearHover();
      return;
    }

    const model = this.model();
    const version = model?.getVersionId() ?? -1;
    if (
      hoverState.active &&
      hoverState.kind === "breakpoint" &&
      hoverState.line === line &&
      hoverState.model === model &&
      hoverState.version === version
    ) {
      return;
    }

    // The preview tells the truth before the click: a dim dot where a breakpoint can go, an
    // orange cross where one cannot - and a click on a refused line does nothing at all, so
    // the red dot only ever appears where it is real (the developer's design, 2026-08-04).
    const breakable = model ? modelCanCarryBreakpoint(model, line) : false;

    hover.set([
      {
        range: new monaco.Range(line, 1, line, 1),
        options: breakable
          ? {
              isWholeLine: false,
              glyphMarginClassName: "xlide-breakpoint-hover",
              stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
            }
          : {
              isWholeLine: false,
              glyphMarginClassName: "xlide-breakpoint-refused codicon codicon-close",
              stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
            },
      },
    ]);
    hoverState.active = true;
    hoverState.kind = "breakpoint";
    hoverState.line = line;
    hoverState.model = model;
    hoverState.version = version;
    hoverState.breakable = breakable;
  }

  private setBreakpoints(lines: number[]): void {
    const sorted = [...new Set(lines)].sort((a, b) => a - b);
    this.breakpointLines = new Set(sorted);

    this.breakpointDecor = this.applyModelDecor(
      this.breakpointDecor,
      this.hostActiveModel(),
      sorted.map((line) => ({
        range: new monaco.Range(line, 1, line, 1),
        options: {
          isWholeLine: false,
          glyphMarginClassName: "xlide-breakpoint-glyph",
          glyphMarginHoverMessage: { value: "Breakpoint" },
          overviewRuler: {
            color: "#e51400",
            position: monaco.editor.OverviewRulerLane.Left,
          },
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        },
      })),
    );
  }
}

export function webView2Transport(): HostTransport | null {
  // window.chrome exists in any Chromium browser; only the webview member proves a host.
  const webview = window.chrome?.webview;
  if (!webview) {
    return null;
  }
  return {
    post(message) {
      webview.postMessage(message);
    },
    subscribe(handler) {
      webview.addEventListener("message", (event) => {
        const data = event.data;
        const parsed = typeof data === "string" ? safeParse(data) : data;
        if (isHostMessage(parsed)) {
          handler(parsed);
        } else {
          console.warn("[xlide] dropped malformed host message", data);
        }
      });
    },
  };
}

function safeParse(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return null;
  }
}

interface GlyphHoverState {
  active: boolean;
  kind: "none" | "drag" | "breakpoint";
  line: number;
  model: monaco.editor.ITextModel | null;
  version: number;
  breakable: boolean;
}

const declBlockCache = new WeakMap<
  monaco.editor.ITextModel,
  { version: number; blocks: [number, number][] }
>();

/**
 * Whether a line in `model` can carry a breakpoint, without copying the whole document on every
 * mousemove pixel. `Type` and `Enum` block intervals are cached per `(model, versionId)` so each
 * hover query does an O(blocks) interval check plus a single-line inspection.
 */
function modelCanCarryBreakpoint(model: monaco.editor.ITextModel, line: number): boolean {
  const count = model.getLineCount();
  if (line < 1 || line > count) {
    return false;
  }

  const version = model.getVersionId();
  let cached = declBlockCache.get(model);
  if (!cached || cached.version !== version) {
    const blocks: [number, number][] = [];
    let openAt = -1;
    for (let at = 1; at <= count; at++) {
      const code = model.getLineContent(at).trim();
      if (openAt >= 0) {
        if (/^end\s+(type|enum)\b/i.test(code)) {
          blocks.push([openAt, at]);
          openAt = -1;
        }
        continue;
      }

      if (opensDeclarationBlock(code)) {
        openAt = at;
      }
    }
    if (openAt >= 0) {
      blocks.push([openAt, count]);
    }
    cached = { version, blocks };
    declBlockCache.set(model, cached);
  }

  for (const [start, end] of cached.blocks) {
    if (line < start) {
      break;
    }
    if (line <= end) {
      return false;
    }
  }

  return lineCanCarryAlone(model.getLineContent(line).trim());
}

/** True for a line that opens a `Type` or `Enum` block, with or without modifiers. */
function opensDeclarationBlock(code: string): boolean {
  let rest = code;
  for (const modifier of ["Public", "Private", "Friend", "Global"]) {
    if (startsWithWord(rest, modifier)) {
      rest = rest.slice(modifier.length).trimStart();
      break;
    }
  }

  return startsWithWord(rest, "Type", "Enum");
}

/** What the line says about itself, ignoring where it sits. */
function lineCanCarryAlone(code: string): boolean {
  if (code.length === 0 || code.startsWith("'") || startsWithWord(code, "Rem")) {
    return false;
  }

  if (
    startsWithWord(code, "Option", "Attribute", "Declare", "Dim", "Const", "Type", "Enum") ||
    /^end\s+(type|enum)\b/i.test(code)
  ) {
    return false;
  }

  for (const modifier of ["Public", "Private", "Friend", "Static", "Global"]) {
    if (startsWithWord(code, modifier)) {
      let rest = code.slice(modifier.length).trimStart();
      if (
        (modifier === "Public" || modifier === "Private" || modifier === "Friend") &&
        startsWithWord(rest, "Static")
      ) {
        rest = rest.slice(6).trimStart();
      }
      return startsWithWord(rest, "Sub", "Function", "Property");
    }
  }

  return true;
}

function startsWithWord(text: string, ...words: string[]): boolean {
  for (const word of words) {
    if (!text.toLowerCase().startsWith(word.toLowerCase())) {
      continue;
    }
    const next = text[word.length];
    if (next === undefined || !/[A-Za-z0-9_]/.test(next)) {
      return true;
    }
  }
  return false;
}

function isHostMessage(value: unknown): value is HostMessage {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as { type?: unknown }).type === "string"
  );
}
