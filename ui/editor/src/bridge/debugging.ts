import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  breakpointGlyphClassForRule,
  computeGutterPreview,
  formatBreakpointHoverMarkdown,
  isMarginHoverActiveOrScheduled,
  sameBreakpointProject,
  type BreakpointEntry,
  type BreakpointRule,
  type MarginHoverWidgetState,
} from "../breakpoints.js";
import { parseCallStackFrame } from "../callstack.js";
import { HISTORY_URI_SCHEME, isPowerQueryFace, type DocumentId } from "../documents.js";
import { onDidChangeUiLanguage, uiT } from "../i18n.js";
import {
  computeInlineValues,
  isLineInActiveBreakScope,
  resolveInlineValuesLine,
  type BreakFrameReference,
} from "../inlinevalues.js";
import { readUiPreference, watchUiPreference, writeUiPreference } from "../preferences.js";
import type { Shell } from "../shell.js";
import type { CommandRef } from "../toolbar.js";
import type { Workspace } from "../workspace.js";
import { modelCanCarryBreakpoint, type GlyphHoverState } from "../bridgeHelpers.js";
import type { HostTransport } from "../bridgeTypes.js";

interface MarginHoverContribution {
  hideGlyphHover?: () => void;
  _reactToEditorMouseMove?: (mouseEvent: monaco.editor.IEditorMouseEvent) => void;
  _glyphWidget?: MarginHoverWidgetState | undefined;
}

function getMarginHoverContribution(
  editor: monaco.editor.IStandaloneCodeEditor,
): MarginHoverContribution | null {
  return editor.getContribution("editor.contrib.marginHover") as MarginHoverContribution | null;
}

/**
 * Re-arms Monaco's GlyphHoverController after decorations change under a stationary pointer
 * (for example, clicking the glyph margin or pressing F9 while hovering it). On mousedown,
 * Monaco's GlyphHoverController hides the hover and clears its active options without restarting
 * on mouseup, so without re-arming, the tooltip stays stale until a 1-pixel mouse move (#637).
 */
function rearmMarginHover(
  editor: monaco.editor.IStandaloneCodeEditor,
  mouseEvent: monaco.editor.IEditorMouseEvent,
): void {
  const contrib = getMarginHoverContribution(editor);
  if (!contrib) {
    return;
  }
  let effectiveEvent = mouseEvent;
  if (
    mouseEvent.target.type === monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN &&
    mouseEvent.target.detail.glyphMarginLane !== monaco.editor.GlyphMarginLane.Center
  ) {
    effectiveEvent = {
      event: mouseEvent.event,
      target: {
        type: mouseEvent.target.type,
        element: mouseEvent.target.element,
        position: mouseEvent.target.position,
        mouseColumn: mouseEvent.target.mouseColumn,
        range: mouseEvent.target.range,
        detail: {
          ...mouseEvent.target.detail,
          glyphMarginLane: monaco.editor.GlyphMarginLane.Center,
        },
      },
    } as monaco.editor.IEditorMouseEvent;
  }
  contrib.hideGlyphHover?.();
  contrib._reactToEditorMouseMove?.(effectiveEvent);
}

export interface DebugHooks {
  readonly transport: HostTransport;
  getShell(): Shell | null;
  getWorkspace(): Workspace | null;
  activeEditor(): monaco.editor.IStandaloneCodeEditor | null;
  hostActiveModel(): monaco.editor.ITextModel | null;
  hostActiveCodeModel?(): monaco.editor.ITextModel | null;
  hostActiveDocument?(): DocumentId | null;
  resolveModel?(module: string, project: string | null): monaco.editor.ITextModel | null;
  getModelModuleName?(model: monaco.editor.ITextModel): string | null;
  onSelectionChanged(): void;
  runCommand(command: CommandRef): void;
  onBreakpointsChanged?(
    project: string | null,
    module: string,
    lines: number[],
    model: monaco.editor.ITextModel | null,
    lineShifts?: ReadonlyMap<number, number>,
  ): void;
  onModelBreakpointLinesShifted?(
    project: string | null,
    module: string,
    model: monaco.editor.ITextModel,
    lineShifts: ReadonlyMap<number, number>,
  ): void;
  onBreakpointsClearedAll?(): void;
  onBreakContextChanged?(stopped: boolean, context: string | null, line: number | null): void;
  onExecutionStepped?(): void;
}

/**
 * Manages debug decorations (execution-point line, breakpoints), gutter hover previews,
 * execution-point arrow dragging, editor mouse/selection wiring, and break-mode locals.
 */
export class BridgeDebugger {
  private readonly hooks: DebugHooks;
  private readonly disposables: monaco.IDisposable[] = [];

  /**
   * Debug decorations - the stopped line and the breakpoint dots - ride the host-active
   * document's MODEL, not an editor: they are visible in whichever group shows that model,
   * and they survive the model moving between groups.
   */
  private currentLineDecor: { model: monaco.editor.ITextModel; ids: string[] } | null = null;

  /** The line the execution-point arrow was pressed on, while it may be being dragged. */
  private arrowDragFrom: number | null = null;
  private readonly breakpointDecors = new Map<
    monaco.editor.ITextModel,
    { originLine: number; id: string; enabled: boolean }[]
  >();
  private inlineValuesDecor: { model: monaco.editor.ITextModel; ids: string[] } | null = null;
  private inlineValuesEnabled = readUiPreference("debugInlineValues") !== "false";

  /** Fallback lines for the current target module before decorations are mounted on a model. */
  private breakpointLines = new Set<number>();
  private lastBreakpointLines: number[] = [];
  private breakpointTarget: { module: string; project: string | null } | null = null;
  private suppressStoreRefresh = false;
  private mutingAllExpiresAt = 0;

  /** Attached per-editor gutter controllers so setBreakpoints can sync stationary hover state (#637). */
  private readonly editorGutters = new Set<{
    syncPreview: (rearmTooltip: boolean, forceReset?: boolean) => void;
  }>();

  /**
   * Deferred gutter click from a split EditorGroup whose module was not yet host-active when
   * `pointerdown` focused it, preventing a toggle from misfiring onto the previous module (#637).
   */
  private pendingCrossGroupToggle: {
    model: monaco.editor.ITextModel;
    line: number;
    shiftKey: boolean;
    altKey: boolean;
    breakpointsReady: boolean;
    expiresAt: number;
  } | null = null;

  private ruleLookup:
    ((project: string | null, module: string, line: number) => BreakpointRule | null) | null = null;
  private editRuleHandler:
    | ((
        project: string | null,
        module: string,
        line: number,
        initialFocus?: "condition" | "hitCount" | "logMessage",
      ) => void)
    | null = null;
  private linesLookup: ((project: string | null, module: string) => readonly number[]) | null =
    null;
  private entriesLookup:
    ((project: string | null, module: string) => readonly BreakpointEntry[]) | null = null;
  private toggleEnabledHandler:
    ((project: string | null, module: string, line: number) => void) | null = null;
  private removeDisabledHandler:
    ((project: string | null, module: string, line: number) => void) | null = null;

  /**
   * The variables in scope where execution is stopped, or empty when it is not stopped.
   *
   * The Locals panel's own reading, kept so a hover can answer with a value. Empty the moment
   * execution resumes, because a value from a frame that has gone is worse than no value: it
   * looks current and is not.
   */
  private stoppedLocals: { expression: string; value: string; kind: string; depth?: number }[] = [];
  private localsStopped = false;
  private lastStoppedContext: string | null = null;
  private stoppedContext: string | null = null;
  private activeCallStackFrame: BreakFrameReference | null = null;
  private debugMode = "design";

  constructor(hooks: DebugHooks) {
    this.hooks = hooks;
    watchUiPreference("debugInlineValues", (value) => {
      this.inlineValuesEnabled = value !== "false";
      this.refreshInlineValues();
    });
    const unsubLang = onDidChangeUiLanguage(() => {
      this.renderAllOpenBreakpointDecorations();
      this.syncAllGutterPreviews(true, true);
    });
    this.disposables.push({ dispose: unsubLang });
  }

  private hostCodeModel(): monaco.editor.ITextModel | null {
    return this.hooks.hostActiveCodeModel
      ? this.hooks.hostActiveCodeModel()
      : this.hooks.hostActiveModel();
  }

  /**
   * Reads the live line numbers of breakpoint decorations currently tracked on `model`, so edits
   * that insert or delete lines above a breakpoint keep hover previews and context menus aligned
   * immediately before the host write-back round-trips.
   */
  private liveBreakpointLinesOnModel(model: monaco.editor.ITextModel): Set<number> {
    if (model.isDisposed()) {
      return new Set();
    }
    const held = this.breakpointDecors.get(model);
    if (held) {
      const live = new Set<number>();
      for (const item of held) {
        const range = model.getDecorationRange(item.id);
        if (range) {
          live.add(range.startLineNumber);
        }
      }
      return live;
    }
    if (model === this.resolveBreakpointModel()) {
      return this.breakpointLines;
    }
    const docId = this.hooks.getWorkspace()?.documents.idOf(model) ?? null;
    if (docId && !docId.face && this.linesLookup) {
      return new Set(this.linesLookup(docId.project ?? null, docId.module));
    }
    return new Set();
  }

  hasBreakpointOnModelLine(model: monaco.editor.ITextModel | null, line: number): boolean {
    if (!model || model.isDisposed()) {
      return false;
    }
    return this.liveBreakpointLinesOnModel(model).has(line);
  }

  isBreakpointEnabledOnModelLine(model: monaco.editor.ITextModel | null, line: number): boolean {
    if (!model || model.isDisposed()) {
      return false;
    }
    const held = this.breakpointDecors.get(model);
    if (held) {
      for (const item of held) {
        const range = model.getDecorationRange(item.id);
        if (range && range.startLineNumber === line) {
          return item.enabled;
        }
      }
      return false;
    }
    const docId = this.hooks.getWorkspace()?.documents.idOf(model) ?? null;
    if (docId && !docId.face && this.entriesLookup) {
      const entry = this.entriesLookup(docId.project ?? null, docId.module).find(
        (e) => e.line === line,
      );
      return Boolean(entry && entry.enabled !== false);
    }
    return this.hasBreakpointOnModelLine(model, line);
  }

  hasBreakpointOnLine(line: number): boolean {
    const model = this.hostCodeModel();
    return model ? this.hasBreakpointOnModelLine(model, line) : this.breakpointLines.has(line);
  }

  /**
   * Disarms all native VBE breakpoints in one shot when muting ("Disable All"), intercepting the
   * host's resulting `clearAll` echo so muted entries and rules remain in `BreakpointStore`.
   */
  disarmAllHostBreakpointsForMute(): void {
    this.mutingAllExpiresAt = Date.now() + 3000;
    this.hooks.transport.post({ type: "command", name: "clearAllBreakpoints" });
  }

  toggleBreakpointOnModel(model: monaco.editor.ITextModel, line: number): void {
    if (model.isDisposed()) {
      return;
    }
    if (
      this.hasBreakpointOnModelLine(model, line) &&
      !this.isBreakpointEnabledOnModelLine(model, line)
    ) {
      const docId = this.hooks.getWorkspace()?.documents.idOf(model) ?? null;
      if (docId && !docId.face && this.removeDisabledHandler) {
        this.removeDisabledHandler(docId.project ?? null, docId.module, line);
        return;
      }
    }
    if (model !== this.hostCodeModel()) {
      this.pendingCrossGroupToggle = {
        model,
        line,
        shiftKey: false,
        altKey: false,
        breakpointsReady:
          this.resolveBreakpointModel() === model || this.breakpointDecors.has(model),
        expiresAt: Date.now() + 2000,
      };
      return;
    }
    this.hooks.transport.post({ type: "breakpointToggleRequested", line });
  }

  noteExecutionCommand(commandId: string): void {
    if (
      commandId === "run" ||
      commandId === "stepInto" ||
      commandId === "stepOver" ||
      commandId === "stepOut" ||
      commandId === "runToCursor" ||
      commandId === "setNextStatement" ||
      commandId === "reset"
    ) {
      this.localsStopped = false;
      this.hooks.onExecutionStepped?.();
    }
  }

  setRuleHandlers(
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
    this.ruleLookup = lookup;
    this.editRuleHandler = editRule;
    this.linesLookup = linesLookup ?? null;
    this.entriesLookup = extras?.entriesLookup ?? null;
    this.toggleEnabledHandler = extras?.toggleEnabled ?? null;
    this.removeDisabledHandler = extras?.removeDisabled ?? null;
    this.renderAllOpenBreakpointDecorations();
  }

  openRuleEditor(
    project: string | null,
    module: string,
    line: number,
    initialFocus?: "condition" | "hitCount" | "logMessage",
  ): void {
    this.editRuleHandler?.(project, module, line, initialFocus);
  }

  refreshBreakpointDecorations(): void {
    if (this.suppressStoreRefresh) {
      return;
    }
    this.renderAllOpenBreakpointDecorations();
    this.syncAllGutterPreviews(true);
  }

  onHostActiveChanged(): void {
    this.renderAllOpenBreakpointDecorations();
    this.syncAllGutterPreviews(false);
    this.trySettlePendingCrossGroupToggle();
  }

  activeBreakpointLinesFor(project: string | null, module: string): readonly number[] {
    if (
      this.breakpointTarget &&
      this.breakpointTarget.module.toLowerCase() === module.toLowerCase() &&
      (!project ||
        !this.breakpointTarget.project ||
        sameBreakpointProject(this.breakpointTarget.project, project))
    ) {
      return this.lastBreakpointLines;
    }
    return [];
  }

  onModelClosing(model: monaco.editor.ITextModel): void {
    if (this.currentLineDecor?.model === model) {
      this.currentLineDecor = null;
    }
    this.breakpointDecors.delete(model);
    if (this.inlineValuesDecor?.model === model) {
      this.inlineValuesDecor = null;
    }
  }

  dispose(): void {
    for (const disposable of this.disposables) {
      disposable.dispose();
    }
    this.disposables.length = 0;
    this.editorGutters.clear();
  }

  private syncAllGutterPreviews(rearmTooltip: boolean, forceReset = false): void {
    for (const gutter of this.editorGutters) {
      gutter.syncPreview(rearmTooltip, forceReset);
    }
  }

  /** Whether the host debugger is currently paused in Break Mode. */
  isInBreakMode(): boolean {
    return this.debugMode === "break";
  }

  stoppedRowCount(): number {
    return this.stoppedLocals.length;
  }

  inlineValuesActive(): boolean {
    return this.inlineValuesEnabled;
  }

  setInlineValuesEnabled(enabled: boolean): void {
    this.inlineValuesEnabled = enabled;
    writeUiPreference("debugInlineValues", enabled ? "true" : "false");
    this.refreshInlineValues();
  }

  inlineValueCount(): number {
    return this.inlineValuesDecor?.ids.length ?? 0;
  }

  setLocals(
    stopped: boolean,
    context: string | null,
    rows: { expression: string; value: string; kind: string; depth?: number }[],
  ): void {
    // Kept as well as shown. The panel draws them; the hover uses them for data tips, which
    // is the same reading answering a different question.
    this.localsStopped = stopped;
    this.lastStoppedContext = stopped ? context : null;
    this.stoppedLocals = stopped ? rows : [];
    this.stoppedContext = stopped ? context : null;
    this.hooks.getShell()?.setLocals(stopped, context, rows);
    this.hooks.onBreakContextChanged?.(stopped, this.lastStoppedContext, this.currentLineDrawn());
    this.refreshInlineValues();
  }

  setCallStack(
    stopped: boolean,
    frames: readonly {
      module: string;
      procedure: string;
      line: number | null;
    }[],
    activeIndex: number,
  ): void {
    if (!stopped || frames.length === 0) {
      this.activeCallStackFrame = null;
    } else {
      const clamped = Math.max(0, Math.min(activeIndex, frames.length - 1));
      const frame = frames[clamped];
      this.activeCallStackFrame = frame
        ? { module: frame.module, procedure: frame.procedure, line: frame.line }
        : null;
    }
    this.refreshInlineValues();
  }

  setDebugState(
    mode: string,
    pendingEdits?: string | null,
    blockingModule?: string | null,
    blockingReason?: string | null,
  ): void {
    this.debugMode = mode;
    // Leaving break mode drops the values immediately, without waiting for a locals push to
    // say so. Reset produced no such push, so a hover went on reporting `label = "twin"`
    // from a frame that no longer existed: a reading that looks current and is not is worse
    // than none at all (2026-08-07).
    if (mode !== "break") {
      this.localsStopped = false;
      this.lastStoppedContext = null;
      this.stoppedLocals = [];
      this.stoppedContext = null;
      this.activeCallStackFrame = null;
      this.hooks.onBreakContextChanged?.(false, null, null);
    }
    this.hooks.getShell()?.setDebugMode(mode, pendingEdits, blockingModule, blockingReason);
    this.refreshInlineValues();
  }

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
    lineNumber?: number,
  ): { value: string; kind: string } | null {
    if (this.stoppedLocals.length === 0 || model !== this.hooks.hostActiveModel()) {
      return null;
    }

    const modelModule = this.hooks.getModelModuleName?.(model) ?? null;
    if (
      !isLineInActiveBreakScope(
        model.getLinesContent(),
        lineNumber,
        this.currentLineDrawn(),
        this.stoppedContext,
        modelModule,
      )
    ) {
      return null;
    }

    const wanted = name.toLowerCase();
    const found = this.stoppedLocals.find(
      (row) => (row.depth ?? 0) === 0 && row.expression.toLowerCase() === wanted,
    );

    if (!found) {
      return null;
    }

    const val = found.value.trim();
    if (
      val.length === 0 ||
      val === "Not read (time limit)" ||
      (val.length >= 3 && val.startsWith("<") && val.endsWith(">"))
    ) {
      return null;
    }

    // A row with no value is a parent node in the panel's tree, not a reading.
    return { value: found.value, kind: found.kind };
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
    };
    let pointerTargetLine: number | undefined;
    let pointerGutterLine: number | undefined;
    let lastGutterMouseEvent: monaco.editor.IEditorMouseEvent | null = null;
    let mouseDownInEditor = false;
    let stuckMouseUpTimer: number | null = null;
    let rearmGuardFrame: number | null = null;
    let rearmGuardTimer: number | null = null;

    const cancelStuckMouseUpTimer = (): void => {
      if (stuckMouseUpTimer !== null) {
        window.clearTimeout(stuckMouseUpTimer);
        stuckMouseUpTimer = null;
      }
    };

    const cancelRearmGuard = (): void => {
      if (rearmGuardFrame !== null) {
        window.cancelAnimationFrame(rearmGuardFrame);
        rearmGuardFrame = null;
      }
      if (rearmGuardTimer !== null) {
        window.clearTimeout(rearmGuardTimer);
        rearmGuardTimer = null;
      }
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

    const clearPointer = (): void => {
      cancelRearmGuard();
      pointerTargetLine = undefined;
      pointerGutterLine = undefined;
      lastGutterMouseEvent = null;
    };

    const updatePointerFromEvent = (event: monaco.editor.IEditorMouseEvent): void => {
      pointerTargetLine = event.target.position?.lineNumber;
      if (
        event.target.type === monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN &&
        event.target.position?.lineNumber !== undefined
      ) {
        const gutterLine = event.target.position.lineNumber;
        if (pointerGutterLine !== gutterLine) {
          cancelRearmGuard();
        }
        pointerGutterLine = gutterLine;
        if (
          event.target.detail.glyphMarginLane ||
          !lastGutterMouseEvent ||
          lastGutterMouseEvent.target.position?.lineNumber !== gutterLine
        ) {
          lastGutterMouseEvent = event;
        }
      } else {
        cancelRearmGuard();
        pointerGutterLine = undefined;
        lastGutterMouseEvent = null;
      }
    };

    const scheduleRearmGuard = (
      expectedModel: monaco.editor.ITextModel,
      expectedLine: number,
    ): void => {
      cancelRearmGuard();
      const verifyStillArmed = (): void => {
        const currentModel = editor.getModel();
        if (
          !currentModel ||
          currentModel.isDisposed() ||
          currentModel !== expectedModel ||
          currentModel !== this.hostCodeModel() ||
          mouseDownInEditor ||
          this.arrowDragFrom !== null ||
          lastGutterMouseEvent === null ||
          pointerGutterLine !== expectedLine
        ) {
          return;
        }
        const stillNeedsTooltip =
          this.hasBreakpointOnModelLine(currentModel, expectedLine) ||
          (hoverState.active && hoverState.kind === "refused" && hoverState.line === expectedLine);
        if (!stillNeedsTooltip) {
          return;
        }
        const contrib = getMarginHoverContribution(editor);
        if (!isMarginHoverActiveOrScheduled(contrib?._glyphWidget, expectedLine)) {
          rearmMarginHover(editor, lastGutterMouseEvent);
        }
      };

      // Self-heal once after Monaco commits glyph-margin lanes / layout and once just past the
      // hover delay if an async layout/font/scroll tick cancelled the tooltip while stationary.
      rearmGuardFrame = window.requestAnimationFrame(() => {
        rearmGuardFrame = null;
        verifyStillArmed();
      });
      const hoverDelay = editor.getOption(monaco.editor.EditorOption.hover).delay ?? 120;
      rearmGuardTimer = window.setTimeout(() => {
        rearmGuardTimer = null;
        verifyStillArmed();
      }, hoverDelay + 80);
    };

    const syncPreview = (rearmTooltip: boolean, forceReset = false): void => {
      const model = editor.getModel();
      const validModel = model !== null && !model.isDisposed();
      const isHostActiveModel = validModel && model === this.hostCodeModel();
      const lineCount = validModel ? model.getLineCount() : 0;
      const version = validModel ? model.getVersionId() : -1;
      const docId = validModel ? (this.hooks.getWorkspace()?.documents.idOf(model) ?? null) : null;
      const isNonBreakableSurface =
        editor.getOption(monaco.editor.EditorOption.readOnly) ||
        (validModel && model.uri.scheme === HISTORY_URI_SCHEME) ||
        Boolean(docId?.face) ||
        isPowerQueryFace(docId ?? this.hooks.getWorkspace()?.activeDocument() ?? {});
      const hasBreakpoint =
        validModel &&
        pointerGutterLine !== undefined &&
        this.hasBreakpointOnModelLine(model, pointerGutterLine);
      const breakable =
        validModel &&
        !isNonBreakableSurface &&
        pointerGutterLine !== undefined &&
        pointerGutterLine >= 1 &&
        pointerGutterLine <= lineCount &&
        !hasBreakpoint
          ? modelCanCarryBreakpoint(model, pointerGutterLine)
          : false;

      const next = computeGutterPreview({
        isHostActiveModel,
        isPowerQuery: isNonBreakableSurface,
        arrowDragFrom: this.arrowDragFrom,
        pointerTargetLine,
        pointerGutterLine,
        lineCount,
        hasBreakpoint,
        breakable,
      });

      let didMountRefusedTooltip = false;
      if (next.kind === "none") {
        clearHover();
      } else if (next.kind === "drag") {
        if (
          forceReset ||
          !(hoverState.active && hoverState.kind === "drag" && hoverState.line === next.line)
        ) {
          hover.set([
            {
              range: new monaco.Range(next.line, 1, next.line, 1),
              options: {
                isWholeLine: true,
                glyphMarginClassName: "xlide-current-line-glyph xlide-current-line-drag",
              },
            },
          ]);
          hoverState.active = true;
          hoverState.kind = "drag";
          hoverState.line = next.line;
          hoverState.model = model;
          hoverState.version = version;
        }
      } else if (
        forceReset ||
        !(
          hoverState.active &&
          hoverState.kind === next.kind &&
          hoverState.line === next.line &&
          hoverState.model === model &&
          hoverState.version === version
        )
      ) {
        // The preview tells the truth before the click: a dim dot where a breakpoint can go, an
        // orange cross (with explanation tooltip) where one cannot - and a click on a refused line
        // does nothing at all, so the red dot only ever appears where it is real (2026-08-04).
        hover.set([
          {
            range: new monaco.Range(next.line, 1, next.line, 1),
            options:
              next.kind === "hover"
                ? {
                    isWholeLine: false,
                    glyphMarginClassName: "xlide-breakpoint-hover",
                    stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
                  }
                : {
                    isWholeLine: false,
                    glyphMarginClassName: "xlide-breakpoint-refused codicon codicon-close",
                    glyphMarginHoverMessage: {
                      value: uiT("ui.vbide.editor.breakpointRefusedHover"),
                    },
                    stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
                  },
          },
        ]);
        hoverState.active = true;
        hoverState.kind = next.kind;
        hoverState.line = next.line;
        hoverState.model = model;
        hoverState.version = version;
        didMountRefusedTooltip = next.kind === "refused";
      }

      if (
        (rearmTooltip || didMountRefusedTooltip) &&
        isHostActiveModel &&
        !mouseDownInEditor &&
        this.arrowDragFrom === null &&
        lastGutterMouseEvent !== null &&
        pointerGutterLine !== undefined
      ) {
        rearmMarginHover(editor, lastGutterMouseEvent);
        if (validModel && (hasBreakpoint || next.kind === "refused")) {
          scheduleRearmGuard(model, pointerGutterLine);
        } else {
          cancelRearmGuard();
        }
      }
    };

    const gutterHandle = { syncPreview };
    this.editorGutters.add(gutterHandle);

    const releaseStuckMouseDown = (): void => {
      cancelStuckMouseUpTimer();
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
      if (!mouseDownInEditor || stuckMouseUpTimer !== null) {
        return;
      }
      // Defer to the next macrotask (not a microtask) so a normal Chromium pointerup -> mouseup
      // click completes editor.onMouseUp first without injecting duplicate synthetic events.
      stuckMouseUpTimer = window.setTimeout(releaseStuckMouseDown, 0);
    };

    const attached: monaco.IDisposable[] = [
      editor.onDidChangeCursorSelection(() => {
        if (editor === this.hooks.activeEditor()) {
          this.hooks.onSelectionChanged();
        }
      }),
      editor.onMouseDown((event) => {
        cancelStuckMouseUpTimer();
        cancelRearmGuard();
        mouseDownInEditor = true;
        updatePointerFromEvent(event);
        this.onMouseDown(editor, event);
        syncPreview(false);
      }),
      editor.onMouseUp((event) => {
        cancelStuckMouseUpTimer();
        mouseDownInEditor = false;
        updatePointerFromEvent(event);
        if (editor === this.hooks.activeEditor()) {
          this.onMouseUp(editor, event);
        }
        syncPreview(true);
      }),
      editor.onMouseMove((event) => {
        if (this.arrowDragFrom !== null && (event.event.buttons & 1) === 0) {
          this.arrowDragFrom = null;
        }
        updatePointerFromEvent(event);
        syncPreview(false);
      }),
      editor.onMouseLeave(() => {
        clearPointer();
        clearHover();
      }),
      editor.onDidChangeModel(() => {
        cancelRearmGuard();
        const nextModel = editor.getModel();
        if (nextModel && !nextModel.isDisposed() && !this.breakpointDecors.has(nextModel)) {
          this.renderBreakpointsOnModel(nextModel);
        }
        if (pointerGutterLine !== undefined || pointerTargetLine !== undefined) {
          syncPreview(true);
        } else {
          clearHover();
        }
      }),
      editor.onDidChangeModelContent(() => {
        if (pointerGutterLine !== undefined || pointerTargetLine !== undefined) {
          syncPreview(false);
        }
      }),
    ];

    const cancelDragOnBlur = (): void => {
      this.arrowDragFrom = null;
      clearPointer();
      clearHover();
      releaseStuckMouseDown();
    };
    window.addEventListener("blur", cancelDragOnBlur);
    window.addEventListener("mouseup", onWindowMouseUp, true);
    window.addEventListener("pointerup", onWindowMouseUp, true);
    attached.push(
      { dispose: () => window.removeEventListener("blur", cancelDragOnBlur) },
      { dispose: () => window.removeEventListener("mouseup", onWindowMouseUp, true) },
      { dispose: () => window.removeEventListener("pointerup", onWindowMouseUp, true) },
      { dispose: () => cancelStuckMouseUpTimer() },
      { dispose: () => cancelRearmGuard() },
      { dispose: () => this.editorGutters.delete(gutterHandle) },
    );

    const disposeSub = editor.onDidDispose(() => {
      disposeSub.dispose();
      this.editorGutters.delete(gutterHandle);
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

  private onMouseDown(
    editor: monaco.editor.IStandaloneCodeEditor,
    event: monaco.editor.IEditorMouseEvent,
  ): void {
    if (!event.event.leftButton) {
      return;
    }
    // A drag released outside the editor never saw its mouse-up; it ends with the next press.
    this.arrowDragFrom = null;
    if (event.target.type !== monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN) {
      return;
    }
    const model = editor.getModel();
    if (!model || model.isDisposed()) {
      return;
    }
    if (
      editor.getOption(monaco.editor.EditorOption.readOnly) ||
      model.uri.scheme === HISTORY_URI_SCHEME
    ) {
      return;
    }
    const docId = this.hooks.getWorkspace()?.documents.idOf(model) ?? null;
    if (
      docId?.face ||
      isPowerQueryFace(docId ?? this.hooks.getWorkspace()?.activeDocument() ?? {})
    ) {
      return;
    }
    const line = event.target.position?.lineNumber;
    if (line === undefined) {
      return;
    }

    // When clicking the margin of an unfocused split group showing another module, EditorGroup's
    // capture-phase pointerdown just focused this group and posted activateModule to the host,
    // while hostCodeModel() still names the previous group's module (or a design/history face).
    // Defer the toggle until both setModules and setBreakpoints arrive for this model (#637).
    if (model !== this.hostCodeModel()) {
      this.pendingCrossGroupToggle = {
        model,
        line,
        shiftKey: Boolean(event.event.shiftKey),
        altKey: Boolean(event.event.altKey),
        breakpointsReady:
          this.resolveBreakpointModel() === model || this.breakpointDecors.has(model),
        expiresAt: Date.now() + 2000,
      };
      return;
    }
    this.pendingCrossGroupToggle = null;

    const hasBp = this.hasBreakpointOnModelLine(model, line);

    // Alt+Click on an existing breakpoint toggles Enabled <-> Disabled (muted) while keeping rules.
    if (
      event.event.altKey &&
      !event.event.shiftKey &&
      hasBp &&
      docId &&
      this.toggleEnabledHandler
    ) {
      this.toggleEnabledHandler(docId.project ?? null, docId.module, line);
      return;
    }

    // Shift+Click on a breakable line or active breakpoint opens the Condition / Logpoint modal.
    if (event.event.shiftKey && this.editRuleHandler && docId) {
      const canBreak = modelCanCarryBreakpoint(model, line);
      if (!hasBp && canBreak) {
        this.hooks.transport.post({ type: "breakpointToggleRequested", line });
      }
      if (hasBp || canBreak) {
        this.editRuleHandler(docId.project ?? null, docId.module, line);
      }
      return;
    }

    // A press on the yellow arrow may be the start of a drag to a new execution point, as in the
    // native editor (issue #82). Whether it was is known only on release, so the breakpoint
    // toggle waits for the mouse-up: released on the same line it is a click and toggles.
    if (line === this.currentLineDrawn() && this.currentLineDecor?.model === model) {
      this.arrowDragFrom = line;
      return;
    }

    // Clicking a disabled (muted) breakpoint removes it from the store without posting to VBE.
    if (
      hasBp &&
      !this.isBreakpointEnabledOnModelLine(model, line) &&
      docId &&
      this.removeDisabledHandler
    ) {
      this.removeDisabledHandler(docId.project ?? null, docId.module, line);
      return;
    }

    // The page never toggles the breakpoint itself; the host owns the set and answers with
    // setBreakpoints.
    this.hooks.transport.post({ type: "breakpointToggleRequested", line });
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
  ): void {
    if (!event.event.leftButton) {
      return;
    }
    const from = this.arrowDragFrom;
    if (from === null) {
      return;
    }
    this.arrowDragFrom = null;

    const to = event.target.position?.lineNumber;
    if (to === undefined) {
      return;
    }
    if (to === from) {
      const model = editor.getModel();
      if (
        model &&
        this.hasBreakpointOnModelLine(model, from) &&
        !this.isBreakpointEnabledOnModelLine(model, from)
      ) {
        const docId = this.hooks.getWorkspace()?.documents.idOf(model) ?? null;
        if (docId && !docId.face && this.removeDisabledHandler) {
          this.removeDisabledHandler(docId.project ?? null, docId.module, from);
          return;
        }
      }
      this.hooks.transport.post({ type: "breakpointToggleRequested", line: from });
      return;
    }

    editor.setPosition({
      lineNumber: to,
      column: editor.getModel()?.getLineFirstNonWhitespaceColumn(to) || 1,
    });
    this.hooks.runCommand({
      id: "setNextStatement",
      target: "host",
    });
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

  setCurrentLine(line: number | null): void {
    const model = line === null ? null : this.hooks.hostActiveModel();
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
                  color:
                    getComputedStyle(document.documentElement)
                      .getPropertyValue("--vscode-editor-stackFrameHighlightBackground")
                      .trim() || "#ffd24a",
                  position: monaco.editor.OverviewRulerLane.Full,
                },
                stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
              },
            },
          ],
    );
    this.syncAllGutterPreviews(false);
    this.refreshInlineValues();
    if (line === null) {
      this.localsStopped = false;
      this.hooks.onExecutionStepped?.();
    } else if (this.localsStopped) {
      const activeDoc = this.hooks.hostActiveDocument?.() ?? null;
      const parsed = this.lastStoppedContext
        ? parseCallStackFrame(this.lastStoppedContext, line)
        : null;
      const matchesActive =
        !parsed?.module ||
        !activeDoc?.module ||
        parsed.module.toLowerCase() === activeDoc.module.toLowerCase();
      this.hooks.onBreakContextChanged?.(
        true,
        matchesActive ? this.lastStoppedContext : null,
        this.currentLineDrawn(),
      );
    }
  }

  /**
   * Renders subtle end-of-line ghost-text variable values for the active procedure while paused
   * in Break Mode, powered by the cached Locals snapshot with zero extra COM round-trips.
   */
  refreshInlineValues(): void {
    const model = this.hooks.hostActiveModel();
    if (
      !this.inlineValuesEnabled ||
      this.debugMode !== "break" ||
      !model ||
      model.isDisposed() ||
      this.stoppedLocals.length === 0
    ) {
      this.inlineValuesDecor = this.applyModelDecor(this.inlineValuesDecor, null, []);
      return;
    }

    const lines = model.getLinesContent();
    const currentLine = this.currentLineDecor?.model === model ? this.currentLineDrawn() : null;
    const modelModule = this.hooks.getModelModuleName?.(model) ?? null;
    const targetLine = resolveInlineValuesLine(
      lines,
      currentLine,
      this.stoppedContext,
      modelModule,
      this.activeCallStackFrame,
    );
    if (targetLine === null) {
      this.inlineValuesDecor = this.applyModelDecor(this.inlineValuesDecor, null, []);
      return;
    }

    const specs = computeInlineValues(lines, targetLine, this.stoppedLocals);
    const decorations: monaco.editor.IModelDeltaDecoration[] = specs.map((spec) => {
      const col = model.getLineMaxColumn(spec.lineNumber);
      return {
        range: new monaco.Range(spec.lineNumber, col, spec.lineNumber, col),
        options: {
          after: {
            content: spec.text,
            inlineClassName: "xlide-inline-value",
            cursorStops: monaco.editor.InjectedTextCursorStops.None,
          },
          // LOAD-BEARING: Monaco drops `after` injected text on empty (collapsed) ranges unless
          // `showIfCollapsed: true` is set (textModel.getInjectedTextInInterval). Without it,
          // decorations attach to the model while rendering zero DOM spans on screen.
          showIfCollapsed: true,
          hoverMessage: { value: "```vba\n" + spec.hoverTitle + "\n```" },
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        },
      };
    });
    this.inlineValuesDecor = this.applyModelDecor(this.inlineValuesDecor, model, decorations);
  }

  private resolveBreakpointModel(): monaco.editor.ITextModel | null {
    if (this.breakpointTarget && this.hooks.resolveModel) {
      const explicit = this.hooks.resolveModel(
        this.breakpointTarget.module,
        this.breakpointTarget.project,
      );
      if (explicit && !explicit.isDisposed()) {
        return explicit;
      }
    }
    return this.hostCodeModel();
  }

  /**
   * Reconciles tracked breakpoint decorations (including shifted lines, muted `enabled: false`
   * breakpoints that receive no VBE `setBreakpoints` echo, and same-line statement text edits so
   * `ui-state.json` anchors stay accurate on reopen) whenever a model changes (#637).
   */
  onModelContentChanged(id: DocumentId, model: monaco.editor.ITextModel): void {
    if (id.face || model.isDisposed()) {
      return;
    }
    const held = this.breakpointDecors.get(model);
    if (!held || held.length === 0) {
      return;
    }
    const shifts = new Map<number, number>();
    for (const item of held) {
      const range = model.getDecorationRange(item.id);
      if (range) {
        shifts.set(range.startLineNumber, item.originLine);
      }
    }
    if (shifts.size === 0) {
      return;
    }
    for (const item of held) {
      const range = model.getDecorationRange(item.id);
      if (range) {
        item.originLine = range.startLineNumber;
      }
    }
    this.hooks.onModelBreakpointLinesShifted?.(id.project ?? null, id.module, model, shifts);
  }

  private captureModelLineShifts(
    model: monaco.editor.ITextModel | null,
  ): Map<number, number> | undefined {
    if (!model || model.isDisposed()) {
      return undefined;
    }
    const held = this.breakpointDecors.get(model);
    if (!held || held.length === 0) {
      return undefined;
    }
    const shifts = new Map<number, number>();
    for (const item of held) {
      const range = model.getDecorationRange(item.id);
      if (range) {
        shifts.set(range.startLineNumber, item.originLine);
      }
    }
    return shifts.size > 0 ? shifts : undefined;
  }

  private clearAllBreakpointDecorations(): void {
    for (const [model, held] of this.breakpointDecors) {
      if (!model.isDisposed() && held.length > 0) {
        model.deltaDecorations(
          held.map((h) => h.id),
          [],
        );
      }
    }
    this.breakpointDecors.clear();
  }

  private renderBreakpointsOnModel(
    model: monaco.editor.ITextModel,
    explicitDoc?: { module: string; project: string | null } | null,
    explicitLines?: readonly number[],
  ): void {
    if (model.isDisposed() || model.uri.scheme === HISTORY_URI_SCHEME) {
      return;
    }
    const wsDoc = this.hooks.getWorkspace()?.documents.idOf(model) ?? null;
    if (wsDoc?.face) {
      return;
    }
    const docId =
      explicitDoc ?? (wsDoc ? { module: wsDoc.module, project: wsDoc.project ?? null } : null);
    const rawEntries: BreakpointEntry[] =
      docId && this.entriesLookup
        ? [...this.entriesLookup(docId.project, docId.module)]
        : (
            explicitLines ??
            (docId && this.linesLookup
              ? this.linesLookup(docId.project, docId.module)
              : model === this.resolveBreakpointModel()
                ? this.lastBreakpointLines
                : [])
          ).map((line) => ({
            project: docId?.project ?? null,
            module: docId?.module ?? "",
            line,
            text: "",
          }));

    const styles = getComputedStyle(document.documentElement);
    const activeRulerColor =
      styles.getPropertyValue("--vscode-debugIcon-breakpointForeground").trim() || "#e51400";
    const logpointRulerColor =
      styles.getPropertyValue("--vscode-editorWarning-foreground").trim() || "#d18616";
    const disabledRulerColor =
      styles.getPropertyValue("--vscode-debugIcon-breakpointDisabledForeground").trim() ||
      "#848484";
    const activeHoverTitle = uiT("ui.vbide.editor.breakpointHover");
    const disabledHoverTitle = uiT("ui.vbide.breakpoints.disabledHover");
    const maxLine = model.getLineCount();
    const validEntries = rawEntries.filter((entry) => entry.line >= 1 && entry.line <= maxLine);

    const prevIds = (this.breakpointDecors.get(model) ?? []).map((h) => h.id);
    const nextIds = model.deltaDecorations(
      prevIds,
      validEntries.map((entry) => {
        const line = entry.line;
        const isEnabled = entry.enabled !== false;
        const rule: BreakpointRule | null =
          entry.condition || entry.hitCount !== undefined || entry.logMessage
            ? {
                ...(entry.condition ? { condition: entry.condition } : {}),
                ...(entry.hitCount !== undefined ? { hitCount: entry.hitCount } : {}),
                ...(entry.hitCount !== undefined && entry.hitCountMode
                  ? { hitCountMode: entry.hitCountMode }
                  : {}),
                ...(entry.logMessage ? { logMessage: entry.logMessage } : {}),
              }
            : docId && this.ruleLookup
              ? this.ruleLookup(docId.project ?? null, docId.module, line)
              : null;
        const pills: string[] = [];
        if (rule?.condition) {
          pills.push(uiT("ui.vbide.breakpoints.pillCondition", { expr: rule.condition }));
        }
        if (rule?.hitCount !== undefined) {
          const hitKey =
            rule.hitCountMode === "eq"
              ? "ui.vbide.breakpoints.pillHitCountEq"
              : rule.hitCountMode === "mod"
                ? "ui.vbide.breakpoints.pillHitCountMod"
                : "ui.vbide.breakpoints.pillHitCount";
          pills.push(uiT(hitKey, { count: String(rule.hitCount) }));
        }
        if (rule?.logMessage) {
          pills.push(uiT("ui.vbide.breakpoints.pillLogpoint", { expr: rule.logMessage }));
        }
        if (entry.hits && entry.hits > 0) {
          pills.push(
            rule?.hitCount !== undefined && !rule.hitCountMode
              ? uiT("ui.vbide.breakpoints.pillHitsTarget", {
                  hits: String(entry.hits),
                  count: String(rule.hitCount),
                })
              : uiT("ui.vbide.breakpoints.pillHits", { hits: String(entry.hits) }),
          );
        }
        const rulerColor = !isEnabled
          ? disabledRulerColor
          : rule?.logMessage
            ? logpointRulerColor
            : activeRulerColor;
        return {
          range: new monaco.Range(line, 1, line, 1),
          options: {
            isWholeLine: false,
            glyphMarginClassName: breakpointGlyphClassForRule(rule, isEnabled),
            glyphMarginHoverMessage: {
              value: formatBreakpointHoverMarkdown(
                isEnabled ? activeHoverTitle : disabledHoverTitle,
                pills,
              ),
            },
            overviewRuler: {
              color: rulerColor,
              position: monaco.editor.OverviewRulerLane.Left,
            },
            minimap: {
              color: rulerColor,
              position: monaco.editor.MinimapPosition.Gutter,
            },
            stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
          },
        };
      }),
    );

    if (nextIds.length === 0) {
      this.breakpointDecors.delete(model);
    } else {
      this.breakpointDecors.set(
        model,
        validEntries.map((entry, idx) => ({
          originLine: entry.line,
          id: nextIds[idx]!,
          enabled: entry.enabled !== false,
        })),
      );
    }
  }

  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    if (!oldLow || !nextTrimmed || oldLow === nextTrimmed.toLowerCase()) {
      return;
    }
    if (this.breakpointTarget && (this.breakpointTarget.project ?? "").toLowerCase() === oldLow) {
      this.breakpointTarget = { ...this.breakpointTarget, project: nextTrimmed };
    }
  }

  private renderAllOpenBreakpointDecorations(): void {
    const activeModel = this.resolveBreakpointModel();
    const docs = this.hooks.getWorkspace()?.documents;
    const seen = new Set<monaco.editor.ITextModel>();
    if (activeModel && !activeModel.isDisposed()) {
      const wsDoc = docs?.idOf(activeModel) ?? null;
      const targetDoc =
        wsDoc && !wsDoc.face
          ? { module: wsDoc.module, project: wsDoc.project ?? null }
          : this.breakpointTarget;
      this.renderBreakpointsOnModel(activeModel, targetDoc, this.lastBreakpointLines);
      seen.add(activeModel);
    }
    if (docs && (this.entriesLookup || this.linesLookup)) {
      for (const id of docs.all()) {
        if (id.face) {
          continue;
        }
        const m = docs.get(id.module, id.project, null);
        if (m && !m.isDisposed() && !seen.has(m)) {
          this.renderBreakpointsOnModel(m, { module: id.module, project: id.project ?? null });
          seen.add(m);
        }
      }
    }
    for (const m of [...this.breakpointDecors.keys()]) {
      if (m.isDisposed()) {
        this.breakpointDecors.delete(m);
      } else if (!seen.has(m)) {
        this.renderBreakpointsOnModel(m);
      }
    }
  }

  private trySettlePendingCrossGroupToggle(): void {
    const pending = this.pendingCrossGroupToggle;
    if (!pending) {
      return;
    }
    if (Date.now() > pending.expiresAt) {
      this.pendingCrossGroupToggle = null;
      return;
    }
    const hostModel = this.hostCodeModel();
    if (!pending.breakpointsReady || !hostModel || pending.model !== hostModel) {
      return;
    }
    this.pendingCrossGroupToggle = null;
    const docId = this.hooks.getWorkspace()?.documents.idOf(hostModel) ?? null;
    const hasBp = this.hasBreakpointOnModelLine(hostModel, pending.line);
    const canBreak = modelCanCarryBreakpoint(hostModel, pending.line);
    if (pending.altKey && !pending.shiftKey && hasBp && docId && this.toggleEnabledHandler) {
      this.toggleEnabledHandler(docId.project ?? null, docId.module, pending.line);
      return;
    }
    if (pending.shiftKey && this.editRuleHandler && docId) {
      if (!hasBp && canBreak) {
        this.hooks.transport.post({ type: "breakpointToggleRequested", line: pending.line });
      }
      if (hasBp || canBreak) {
        this.editRuleHandler(docId.project ?? null, docId.module, pending.line);
      }
    } else if (
      hasBp &&
      !this.isBreakpointEnabledOnModelLine(hostModel, pending.line) &&
      docId &&
      this.removeDisabledHandler
    ) {
      this.removeDisabledHandler(docId.project ?? null, docId.module, pending.line);
    } else if (hasBp || canBreak) {
      this.hooks.transport.post({ type: "breakpointToggleRequested", line: pending.line });
    }
  }

  setBreakpoints(
    lines: number[],
    target?: { module?: string | null; project?: string | null; clearAll?: boolean },
  ): void {
    const sorted = [...new Set(lines)].sort((a, b) => a - b);
    this.lastBreakpointLines = sorted;
    this.breakpointLines = new Set(sorted);

    if (target?.clearAll) {
      if (Date.now() < this.mutingAllExpiresAt) {
        this.mutingAllExpiresAt = 0;
        this.renderAllOpenBreakpointDecorations();
        this.syncAllGutterPreviews(true);
        return;
      }
      if (!target.module) {
        this.breakpointTarget = null;
      } else {
        this.breakpointTarget = { module: target.module, project: target.project ?? null };
      }
      this.clearAllBreakpointDecorations();
      this.syncAllGutterPreviews(true);
      this.suppressStoreRefresh = true;
      try {
        this.hooks.onBreakpointsClearedAll?.();
      } finally {
        this.suppressStoreRefresh = false;
      }
      return;
    }

    if (target?.module) {
      this.breakpointTarget = { module: target.module, project: target.project ?? null };
    } else {
      const hostDoc = this.hooks.hostActiveDocument?.() ?? null;
      this.breakpointTarget =
        hostDoc && !hostDoc.face
          ? { module: hostDoc.module, project: hostDoc.project ?? null }
          : null;
    }

    const model = this.resolveBreakpointModel();
    const lineShifts = this.captureModelLineShifts(model);

    this.suppressStoreRefresh = true;
    try {
      if (this.breakpointTarget) {
        this.hooks.onBreakpointsChanged?.(
          this.breakpointTarget.project,
          this.breakpointTarget.module,
          sorted,
          model,
          lineShifts,
        );
      }
    } finally {
      this.suppressStoreRefresh = false;
    }

    if (model && !model.isDisposed()) {
      this.renderBreakpointsOnModel(model, this.breakpointTarget, sorted);
    }
    this.syncAllGutterPreviews(true);

    if (this.pendingCrossGroupToggle && model && this.pendingCrossGroupToggle.model === model) {
      this.pendingCrossGroupToggle.breakpointsReady = true;
    }
    this.trySettlePendingCrossGroupToggle();
  }
}
