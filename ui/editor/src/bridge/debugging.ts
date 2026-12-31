import * as monaco from "monaco-editor/editor/editor.api.js";
import { isPowerQueryFace } from "../documents.js";
import { uiT } from "../i18n.js";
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

export interface DebugHooks {
  readonly transport: HostTransport;
  getShell(): Shell | null;
  getWorkspace(): Workspace | null;
  activeEditor(): monaco.editor.IStandaloneCodeEditor | null;
  hostActiveModel(): monaco.editor.ITextModel | null;
  getModelModuleName?(model: monaco.editor.ITextModel): string | null;
  onSelectionChanged(): void;
  runCommand(command: CommandRef): void;
  onBreakpointsChanged?(lines: number[], model: monaco.editor.ITextModel | null): void;
  onBreakContextChanged?(stopped: boolean, context: string | null, line: number | null): void;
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
  private breakpointDecor: { model: monaco.editor.ITextModel; ids: string[] } | null = null;
  private inlineValuesDecor: { model: monaco.editor.ITextModel; ids: string[] } | null = null;
  private inlineValuesEnabled = readUiPreference("debugInlineValues") !== "false";

  /** Lines that already carry a breakpoint, so the hover dot is not drawn over a real one. */
  private breakpointLines = new Set<number>();

  /**
   * The variables in scope where execution is stopped, or empty when it is not stopped.
   *
   * The Locals panel's own reading, kept so a hover can answer with a value. Empty the moment
   * execution resumes, because a value from a frame that has gone is worse than no value: it
   * looks current and is not.
   */
  private stoppedLocals: { expression: string; value: string; kind: string; depth?: number }[] = [];
  private stoppedContext: string | null = null;
  private activeCallStackFrame: BreakFrameReference | null = null;
  private debugMode = "design";

  constructor(hooks: DebugHooks) {
    this.hooks = hooks;
    watchUiPreference("debugInlineValues", (value) => {
      this.inlineValuesEnabled = value !== "false";
      this.refreshInlineValues();
    });
  }

  onModelClosing(model: monaco.editor.ITextModel): void {
    if (this.currentLineDecor?.model === model) {
      this.currentLineDecor = null;
    }
    if (this.breakpointDecor?.model === model) {
      this.breakpointDecor = null;
    }
    if (this.inlineValuesDecor?.model === model) {
      this.inlineValuesDecor = null;
    }
  }

  dispose(): void {
    for (const disposable of this.disposables) {
      disposable.dispose();
    }
    this.disposables.length = 0;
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
    this.stoppedLocals = stopped ? rows : [];
    this.stoppedContext = stopped ? context : null;
    this.hooks.getShell()?.setLocals(stopped, context, rows);
    this.hooks.onBreakContextChanged?.(stopped, context, this.currentLineDrawn());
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
        if (editor === this.hooks.activeEditor()) {
          this.hooks.onSelectionChanged();
        }
      }),
      editor.onMouseDown((event) => {
        mouseDownInEditor = true;
        if (editor === this.hooks.activeEditor()) {
          this.onMouseDown(event);
        }
      }),
      editor.onMouseUp((event) => {
        mouseDownInEditor = false;
        if (editor === this.hooks.activeEditor()) {
          this.onMouseUp(editor, event, clearHover);
        }
      }),
      editor.onMouseMove((event) => {
        if (editor === this.hooks.activeEditor()) {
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

  private onMouseDown(event: monaco.editor.IEditorMouseEvent): void {
    if (!event.event.leftButton) {
      return;
    }
    // A drag released outside the editor never saw its mouse-up; it ends with the next press.
    this.arrowDragFrom = null;
    if (event.target.type !== monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN) {
      return;
    }
    if (isPowerQueryFace(this.hooks.getWorkspace()?.activeDocument() ?? {})) {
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
      this.currentLineDecor?.model === this.hooks.activeEditor()?.getModel()
    ) {
      this.arrowDragFrom = line;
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
    if (isPowerQueryFace(this.hooks.getWorkspace()?.activeDocument() ?? {})) {
      clearHover();
      return;
    }

    // Nothing under the pointer, or a line that already has one: either way there is nothing
    // useful to preview.
    if (line === undefined || this.breakpointLines.has(line)) {
      clearHover();
      return;
    }

    const model = this.hooks.activeEditor()?.getModel() ?? null;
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
    this.refreshInlineValues();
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

  setBreakpoints(lines: number[]): void {
    const sorted = [...new Set(lines)].sort((a, b) => a - b);
    this.breakpointLines = new Set(sorted);

    const model = this.hooks.hostActiveModel();
    this.breakpointDecor = this.applyModelDecor(
      this.breakpointDecor,
      model,
      sorted.map((line) => ({
        range: new monaco.Range(line, 1, line, 1),
        options: {
          isWholeLine: false,
          glyphMarginClassName: "xlide-breakpoint-glyph",
          glyphMarginHoverMessage: { value: uiT("ui.vbide.editor.breakpointHover") },
          overviewRuler: {
            color:
              getComputedStyle(document.documentElement)
                .getPropertyValue("--vscode-debugIcon-breakpointForeground")
                .trim() || "#e51400",
            position: monaco.editor.OverviewRulerLane.Left,
          },
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        },
      })),
    );
    this.hooks.onBreakpointsChanged?.(sorted, model);
  }
}
