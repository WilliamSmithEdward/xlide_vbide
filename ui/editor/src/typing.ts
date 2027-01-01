// VBA typing automation: Smart Enter, Smart Tab, Smart Backspace, canonical casing, and loop
// iterator sync - the extension's typing feel, re-created over Monaco.
//
// The structural half runs HERE, in the page, on the extension's own pure helpers, bundled
// straight from its source: what Enter leaves behind, what Tab means at this caret, what
// Backspace does to an empty comment continuation, which `Next` renames with its `For`. The
// extension computes these beside the document and applies them within a frame, and that
// immediacy is the feature; a round trip to the host's engine put an answer's latency between
// Enter and its `End If`, and under analysis load the wait was visible. Text the page already
// holds needs no round trip to describe.
//
// Canonical casing stays in the engine: respelling an identifier needs the project's
// declarations, and only the engine holds every module.

import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  commentContinuationForLine,
  detectSmartBlockOpener,
  isSmartBlockClosedAhead,
  openSmartBlockClosersBefore,
  procedureHeaderParensEdit,
  smartBlockInsertion,
  withMemberContinuationText,
} from "xlide-spec/vbaSmartEnter";
import { lexerStrippedLine, lexerStrippedLines } from "xlide-spec/analyzer/lexer/strippedLines";
import { smartTabShouldIndentLine } from "xlide-spec/vbaSmartTab";
import type { EditorBridge, HostTextEdit } from "./bridge.js";
import {
  filterCanonicalEditsAwayFromCarets,
  filterCanonicalEditsByPolicy,
  identifierRangeTouchingColumn,
  isSameIdentifierSpan,
  liveCanonicalCasePolicy,
  mergeDisjointCanonicalEdits,
  type OffsetSpan,
} from "./canonicalcaseguard.js";
import { autoStyleCommittedLine } from "./codestyle/engine.js";
import { isLineContinuationCursor } from "./completiongate.js";
import { markNotTyped } from "./format.js";
import {
  detectAutoOutdentKeyword,
  editTouchesAutoOutdentKeyword,
  hasEnclosingBlockForKeyword,
  isKeywordIdentifierContinuation,
  resolveSelectCaseLineIndent,
  shouldIndentCaseArms,
  type AutoOutdentKeyword,
} from "./selectcaseindent.js";
import { currentSettings } from "./settings.js";
import {
  applyNextVariableOption,
  buildOnErrorGoto0Insertion,
  indentComfyPaddingLines,
  isForLoopOpenerLine,
  isOnErrorGoto0Ahead,
  isOnErrorResumeNextLine,
  resolveContinuationEnterPlan,
  resolveForLoopIteratorSyncEdit,
} from "./smartenteroptions.js";
import { VBA_LANGUAGE_ID, vbaLanguageConfiguration } from "./vba.js";

/** Maximum line span of a paste recased in a single batch pass. */
const MAX_PASTE_RECASE_LINES = 128;

/** How long a touched line rests before its recase pass, the extension's own figure. */
const CANONICAL_LINE_IDLE_DELAY_MS = 200;

/**
 * Yields until the dispatch that woke us has finished, so every listener of that event has run
 * and the bridge has posted the change it carries.
 *
 * An offset means nothing to the host until the change it belongs to has reached it, and Monaco
 * calls listeners in registration order: this controller's editor listeners can run ahead of the
 * bridge's model listener, so a request posted inline overtakes the push describing the edit it
 * was computed against. The host then answers from the previous text, where the same offsets sit
 * inside other words - which is how a quick fix's `Option Explicit` came back as
 * `Option Explicit()`, with the procedure header it was inserted above eaten (xlide_vbide#25 and
 * #27, lessons.md 83). A microtask runs after the whole dispatch, which is why the Enter pass
 * below is queued rather than called.
 */
function settled(): Promise<void> {
  return new Promise((resolve) => {
    queueMicrotask(resolve);
  });
}

/**
 * One indent level: that many spaces, the width the developer asked for.
 *
 * The same width the editor's own `tabSize`/`indentSize` follow, so everything that indents
 * agrees. Never a tab: VBA's code store will not hold one, and expands any it is handed.
 */
function indentUnitOf(): string {
  const s = currentSettings();
  const width = s.codeStyle?.indentWidth ?? s.formatIndentSize;
  return " ".repeat(Math.min(16, Math.max(1, Math.round(width || 4))));
}

/** The change a plain Enter makes: a newline plus whatever indent the editor added. */
const PLAIN_ENTER = /^\r?\n[ \t]*$/;

/** Distinguishes each editor's key rules from every other editor's. See the scope key below. */
let nextEditorScope = 1;

/**
 * The closers Smart Enter wrote, per model: a whole-line decoration that rides edits above it,
 * with the text the line held when it was written. A closer whose line no longer reads that text
 * has been edited by hand and is the developer's, so it is never typed over.
 */
const insertedClosers = new WeakMap<monaco.editor.ITextModel, Map<string, string>>();

function trackInsertedCloser(model: monaco.editor.ITextModel, line: number): void {
  const [id] = model.deltaDecorations(
    [],
    [
      {
        range: new monaco.Range(line, 1, line, 1),
        options: {
          isWholeLine: true,
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        },
      },
    ],
  );
  if (!id) {
    return;
  }
  const held = insertedClosers.get(model) ?? new Map<string, string>();
  held.set(id, model.getLineContent(line));
  insertedClosers.set(model, held);
}

function forgetInsertedCloser(model: monaco.editor.ITextModel, id: string): void {
  insertedClosers.get(model)?.delete(id);
  model.deltaDecorations([id], []);
}

/**
 * The nearest closer Smart Enter wrote below a line, of the given kind, still as written, with
 * only blank lines between - or none.
 */
function insertedCloserBelow(
  model: monaco.editor.ITextModel,
  typedLine: number,
  kind: string,
): { id: string; line: number } | null {
  const held = insertedClosers.get(model);
  if (!held || held.size === 0) {
    return null;
  }

  let best: { id: string; line: number } | null = null;
  for (const [id, written] of [...held]) {
    const range = model.getDecorationRange(id);
    if (!range || model.getLineContent(range.startLineNumber) !== written) {
      // Gone, or edited by hand: the developer's now.
      forgetInsertedCloser(model, id);
      continue;
    }
    const line = range.startLineNumber;
    if (
      line > typedLine &&
      (!best || line < best.line) &&
      closerKind(lexerStrippedLine(written)) === kind
    ) {
      best = { id, line };
    }
  }
  if (!best) {
    return null;
  }

  for (let between = typedLine + 1; between < best.line; between++) {
    if (model.getLineContent(between).trim().length > 0) {
      return null;
    }
  }
  return best;
}

/**
 * What a line closes, spelled one way: `end if` for `End If`, `endif` or `End  If`; `next` for
 * `Next` and `Next i`; `loop` for any Loop. Null for a line that is not a closer.
 */
function closerKind(line: string): string | null {
  const text = line.trim().toLowerCase().replace(/\s+/g, " ");
  if (text === "endif") {
    return "end if";
  }
  if (/^#\s*end\s*if(?![\p{L}\p{M}\p{N}_])/u.test(text)) {
    return "#end if";
  }
  const end = /^end (if|select|with|sub|function|property|type|enum)(?![\p{L}\p{M}\p{N}_])/u.exec(
    text,
  );
  if (end) {
    return `end ${end[1]}`;
  }
  const word = /^(wend|loop|next)(?![\p{L}\p{M}\p{N}_])/u.exec(text);
  return word ? word[1]! : null;
}

/** The procedure kinds whose closers balance across the whole module rather than within one. */
const PROCEDURE_CLOSERS = new Set([
  "end sub",
  "end function",
  "end property",
  "end type",
  "end enum",
]);

/**
 * Whether the code around a typed closer now holds more closers of its kind than openers - the
 * proof that one of them is a duplicate. Counted within the enclosing procedure for block
 * closers, and across the module for procedure closers; openers are what Smart Enter itself
 * recognises, so the two agree on what a block is.
 */
function closersOutnumberOpeners(
  model: monaco.editor.ITextModel,
  typedLine: number,
  kind: string,
): boolean {
  const lines = lexerStrippedLines(model.getValue());
  let from = 0;
  let to = lines.length - 1;

  if (!PROCEDURE_CLOSERS.has(kind)) {
    const header =
      /^\s*(?:(?:public|private|friend|static)\s+)*(?:sub|function|property\s+(?:get|let|set))(?![\p{L}\p{M}\p{N}_])/iu;
    const footer = /^\s*end\s+(?:sub|function|property)(?![\p{L}\p{M}\p{N}_])/iu;
    for (let at = typedLine - 1; at >= 0; at--) {
      if (header.test(lines[at] ?? "")) {
        from = at;
        break;
      }
      if (at < typedLine - 1 && footer.test(lines[at] ?? "")) {
        from = at + 1;
        break;
      }
    }
    for (let at = typedLine - 1; at < lines.length; at++) {
      if (at > typedLine - 1 && header.test(lines[at] ?? "")) {
        to = at - 1;
        break;
      }
    }
  }

  let openers = 0;
  let closers = 0;
  for (let at = from; at <= to; at++) {
    const line = lines[at] ?? "";
    const opener = detectSmartBlockOpener(line);
    if (opener && closerKind(opener.endKeyword) === kind) {
      openers++;
    }
    if (closerKind(line) === kind) {
      closers++;
    }
  }
  return closers > openers;
}

// The extension reads these from settings, and so does this surface now: the host loads the
// developer's file, the page applies what arrives, and every Enter reads the choice as it
// stands. See settings.ts for the store and settingsdialog.ts for where choices are made.

/** What the rest of the page may ask of an editor's typing automation. */
export interface TypingAutomationHandle {
  /**
   * True while one of the automation's own edits is going into the model: a closer Smart Enter
   * wrote, a recase. Vim mode asks, so that text the developer never typed is not replayed as
   * typing by a repeat (#173).
   */
  isApplying(): boolean;
}

export function installTypingAutomation(
  editor: monaco.editor.IStandaloneCodeEditor,
  bridge: EditorBridge,
): TypingAutomationHandle {
  const automation = new TypingAutomation(editor, bridge);
  return { isApplying: () => automation.isApplying };
}

class TypingAutomation {
  /** True while one of this controller's own edits is going into the model. */
  private applying = false;

  get isApplying(): boolean {
    return this.applying;
  }

  /** Lines the developer has touched, by model and line: the gate every recase runs behind. */
  private readonly touched = new Set<string>();

  /** Touched lines awaiting the coalesced idle recase pass on the active model (#669). */
  private readonly pendingIdleLines = new Set<number>();

  /** Single coalesced idle timer so multi-cursor edits apply atomically without self-invalidating. */
  private idleTimer: ReturnType<typeof setTimeout> | null = null;

  /** Immediate (0 ms) timers for lines just departed via plain Enter. */
  private readonly immediateTimers = new Map<number, ReturnType<typeof setTimeout>>();

  /** True while a CJK or dead-key IME composition session is active in this editor (#669). */
  private composing = false;

  /** Edit epoch recorded if editor blur arrived mid-IME composition, to settle on `compositionend` if no newer edit landed. */
  private pendingBlurEpoch: number | null = null;

  /** Incremented on every user edit, focus, or explicit cursor move so stale blur flushes never race resumed editing (#669). */
  private activityEpoch = 0;

  /** Model version at which completeHeader recasing already settled for a touched line (#638). */
  private readonly settledHeaderVersion = new Map<string, number>();

  /**
   * Where the caret(s) last rested (with model version and all active selection lines), so lines
   * departed by single- or multi-cursor moves settle behind them while edit-induced cursor updates
   * never fire spurious same-line recasing (#669).
   */
  private candidate: {
    model: monaco.editor.ITextModel;
    position: monaco.Position;
    positions: readonly { lineNumber: number; column: number }[];
    documentVersion: number;
    lines: number[];
  } | null = null;

  /**
   * Model owning `lastAutoOutdents` and `prevLineIndents`. Tracking per-line maps keeps
   * single-cursor and multi-cursor (`Ctrl+Alt+Down`) typing, Backspace recovery, and stray
   * outdent reversion consistent across every active line (#652, #667).
   */
  private autoOutdentModel: monaco.editor.ITextModel | null = null;

  /**
   * Records automatic keyword outdents (`Case`, `Next`, `Loop`, `Wend`, `Else`, `ElseIf`, `EndIf`)
   * per 1-based line number so continuing into an identifier (`caseCount`, `nextItem`, `loopCount`,
   * `wendy`, `elseValue`, `elseIfCount`, `endIfCount`, Unicode `case数`) or pressing Backspace
   * immediately restores the original body indent (#652, #667).
   */
  private readonly lastAutoOutdents = new Map<
    number,
    {
      keyword: AutoOutdentKeyword;
      fromIndent: string;
      toIndent: string;
    }
  >();

  /** Leading whitespace seen on each active line before a keyword auto-outdent fired (#652, #667). */
  private readonly prevLineIndents = new Map<number, string>();

  constructor(
    private readonly editor: monaco.editor.IStandaloneCodeEditor,
    private readonly bridge: EditorBridge,
  ) {
    editor.onDidChangeModelContent((event) => this.onContentChanged(event));
    editor.onDidPaste((event) => this.onDidPaste(event));
    editor.onDidChangeCursorPosition((event) => this.onCursorChanged(event));
    editor.onDidBlurEditorText(() => this.flushCandidateLine());
    editor.onDidFocusEditorText?.(() => {
      this.activityEpoch += 1;
      this.pendingBlurEpoch = null;
    });
    editor.onDidChangeModel(() => this.reset());
    editor.onDidCompositionStart?.(() => this.onCompositionStart());
    editor.onDidCompositionEnd?.(() => this.onCompositionEnd());

    // Use `getContainerDomNode()` because `getDomNode()` returns `null` before a model is attached.
    const domNode = editor.getContainerDomNode?.() ?? editor.getDomNode?.() ?? null;
    const onDomCompStart = (): void => this.onCompositionStart();
    const onDomCompEnd = (): void => this.onCompositionEnd();
    domNode?.addEventListener("compositionstart", onDomCompStart, true);
    domNode?.addEventListener("compositionend", onDomCompEnd, true);

    // Tab and Backspace, rebound under the extension's own when-clauses. Both fall through to
    // the editor's stock command whenever the smart answer is "nothing", so the keys never go
    // dead - they only gain the VBE-flavoured cases.
    //
    // The scope key is what makes them safe with more than one editor group. A standalone
    // editor's addCommand registers into a keybinding service SHARED by every editor on the
    // page, and the when-clause is the only scoping there is: with two groups, two identical
    // Backspace rules matched, the later one won everywhere, and its handler deleted in ITS
    // editor - so Backspace looked dead in the group being typed in (2026-08-06). A context
    // key created on THIS editor is true only in this editor's context, so each rule matches
    // exactly the editor it belongs to.
    const scope = `xlideTypingScope${nextEditorScope++}`;
    const tabCommand = `xlide.typing.tab.${scope}`;
    const backspaceCommand = `xlide.typing.backspace.${scope}`;
    editor.createContextKey(scope, true);

    // Also exclude `!inReferenceSearchEditor && !isInEmbeddedEditor` (#538): Monaco's Peek
    // Definition (`EmbeddedCodeEditorWidget`) creates a child context inheriting the outer
    // editor's `scope` key and sets `inReferenceSearchEditor` (not `isInEmbeddedEditor`, which
    // Monaco only sets for walkthrough/chat URIs). Without `!inReferenceSearchEditor`, Tab and
    // Backspace inside Peek Definition matched the outer editor's rule and mutated the outer file.
    const registrations: monaco.IDisposable[] = [
      monaco.editor.registerCommand(tabCommand, () => this.smartTab()),
      monaco.editor.addKeybindingRule({
        keybinding: monaco.KeyCode.Tab,
        command: tabCommand,
        when:
          `${scope} && !inReferenceSearchEditor && !isInEmbeddedEditor && editorLangId == vba && editorTextFocus && !editorReadonly && !suggestWidgetVisible && !inSnippetMode` +
          " && !editorTabMovesFocus && !inlineSuggestionVisible",
      }),
      monaco.editor.registerCommand(backspaceCommand, () => this.smartBackspace()),
      monaco.editor.addKeybindingRule({
        keybinding: monaco.KeyCode.Backspace,
        command: backspaceCommand,
        when: `${scope} && !inReferenceSearchEditor && !isInEmbeddedEditor && editorLangId == vba && editorTextFocus && !editorReadonly && !suggestWidgetVisible && !inSnippetMode`,
      }),
    ];

    editor.onDidDispose(() => {
      domNode?.removeEventListener("compositionstart", onDomCompStart, true);
      domNode?.removeEventListener("compositionend", onDomCompEnd, true);
      this.reset();
      for (const reg of registrations) {
        reg.dispose();
      }
    });

    const model = editor.getModel();
    const position = editor.getPosition();
    this.candidate = model && position ? this.makeCandidate(model, position) : null;
    if (model) {
      this.captureLandingLineIndents(model);
    }
  }

  /**
   * True when this editor owns interactive typing automation for its model. When the same module
   * is open in multiple split panes, every pane's Monaco editor receives `onDidChangeModelContent`
   * on the shared model; only the active split pane may run Smart Enter, idle/paste recasing,
   * loop sync, and indent guards so background split panes never race it or bump `versionId`
   * behind an in-flight paste/idle recase.
   */
  private isOwnerEditor(): boolean {
    const active = this.bridge.workspace?.activeEditor?.();
    return !active || active === this.editor;
  }

  private onContentChanged(event: monaco.editor.IModelContentChangedEvent): void {
    const model = this.editor.getModel();
    if (!model || model.getLanguageId() !== VBA_LANGUAGE_ID) {
      return;
    }

    if (
      this.bridge.isApplyingHostEdit ||
      event.isUndoing ||
      event.isRedoing ||
      event.isFlush ||
      !this.isOwnerEditor()
    ) {
      // The host rewrote text under us, Monaco is replaying undo/redo/flush, or another split pane
      // edited the shared model: do not fire Smart Enter, recase, or loop-sync on top of it, and
      // forget stale line touches.
      this.clearLineIndentTracking(model);
      this.forgetModel(model);
      return;
    }

    if (this.applying) {
      return;
    }

    this.activityEpoch += 1;
    this.pendingBlurEpoch = null;
    this.trackForRecase(model, event.changes);

    // Dismiss an already-open suggest widget (for example an enum or value list opened by a
    // preceding space/comma/equals trigger whose items contain `_`, such as `Status_Open`) when
    // typing, pasting, replacing a selection, or multi-cursor inserting a standalone
    // line-continuation `_`, so pressing Enter continues the line cleanly (#650).
    const typedUnderscoreContinuation = event.changes.some((c) => {
      if (!c.text.endsWith("_") || /[\r\n]/.test(c.text)) {
        return false;
      }
      const lineNumber = c.range.startLineNumber;
      if (lineNumber < 1 || lineNumber > model.getLineCount()) {
        return false;
      }
      const col = c.range.startColumn + c.text.length;
      const linePrefix = model.getLineContent(lineNumber).slice(0, col - 1);
      return isLineContinuationCursor(linePrefix);
    });
    if (typedUnderscoreContinuation) {
      this.editor.trigger("xlide", "hideSuggestWidget", null);
      queueMicrotask(() => {
        if (this.editor.getModel() !== model || model.isDisposed()) {
          return;
        }
        const pos = this.editor.getPosition();
        if (!pos) {
          return;
        }
        const currentPrefix = model.getLineContent(pos.lineNumber).slice(0, pos.column - 1);
        if (isLineContinuationCursor(currentPrefix)) {
          this.editor.trigger("xlide", "hideSuggestWidget", null);
        }
      });
    }

    if (event.changes.length === 0) {
      return;
    }

    const singleChange = event.changes.length === 1 ? event.changes[0] : null;
    if (
      singleChange &&
      singleChange.range.startLineNumber === singleChange.range.endLineNumber &&
      PLAIN_ENTER.test(singleChange.text)
    ) {
      // After the event settles, the way the extension's document listener runs after the
      // editor's own Enter: the editor's auto-indent is already on the body line, and editing
      // from inside a content event would re-enter this listener mid-flight.
      this.clearLineIndentTracking(model);
      const openerLineNumber = singleChange.range.startLineNumber;
      const isPlainEndEnter = singleChange.rangeLength === 0;
      queueMicrotask(() => this.smartEnter(model, openerLineNumber, isPlainEndEnter));
      return;
    }

    const touchesLineCount = event.changes.some(
      (c) => /[\r\n]/.test(c.text) || c.range.startLineNumber !== c.range.endLineNumber,
    );
    if (!touchesLineCount) {
      if (this.autoOutdentModel !== model) {
        this.clearLineIndentTracking(model);
      }
      const version = model.getVersionId();
      const scheduled: {
        lineNumber: number;
        change: monaco.editor.IModelContentChange;
      }[] = [];
      const seenLines = new Set<number>();

      for (const change of event.changes) {
        const lineNumber = change.range.startLineNumber;
        if (seenLines.has(lineNumber) || lineNumber < 1 || lineNumber > model.getLineCount()) {
          continue;
        }
        seenLines.add(lineNumber);
        if (this.shouldScheduleLineIndentGuard(model, lineNumber, change)) {
          scheduled.push({ lineNumber, change });
        } else if (!this.lastAutoOutdents.has(lineNumber)) {
          const lineText = model.getLineContent(lineNumber);
          if (!detectAutoOutdentKeyword(lineText)) {
            this.prevLineIndents.set(lineNumber, /^[ \t]*/.exec(lineText)?.[0] ?? "");
          }
        }
      }

      if (scheduled.length > 0) {
        queueMicrotask(() => this.applyLineIndentGuards(model, scheduled));
      }
      if (singleChange) {
        queueMicrotask(() => this.maybeLoopSync(model, singleChange, version));
      }
    } else {
      this.clearLineIndentTracking(model);
    }
  }

  /**
   * Marks the lines a change touched and schedules their recase: at once for the line an Enter
   * departed, after a coalesced idle rest for lines still being typed on.
   */
  private trackForRecase(
    model: monaco.editor.ITextModel,
    changes: readonly monaco.editor.IModelContentChange[],
  ): void {
    const touchedIdle: number[] = [];
    const immediate = new Set<number>();

    for (const change of changes) {
      const line = Math.min(change.range.startLineNumber, model.getLineCount());
      const key = this.lineKey(model, line);
      this.touched.add(key);
      this.settledHeaderVersion.delete(key);

      if (change.rangeLength === 0 && PLAIN_ENTER.test(change.text)) {
        immediate.add(line);
        this.scheduleImmediateRecase(model, line);
      } else {
        touchedIdle.push(line);
      }
    }

    let queuedIdle = false;
    for (const line of touchedIdle) {
      if (!immediate.has(line)) {
        this.pendingIdleLines.add(line);
        queuedIdle = true;
      }
    }
    if (queuedIdle) {
      this.scheduleIdleRecase(model);
    }
  }

  private isComposing(): boolean {
    return this.composing || Boolean(this.editor.inComposition);
  }

  private onCompositionStart(): void {
    this.composing = true;
    this.clearIdleTimer();
  }

  private onCompositionEnd(): void {
    this.composing = false;
    if (this.isComposing()) {
      return;
    }
    const model = this.editor.getModel();
    if (model && !model.isDisposed?.() && model.getLanguageId() === VBA_LANGUAGE_ID) {
      this.restoreAutoOutdentsAfterComposition(model);
    }
    if (this.pendingBlurEpoch !== null) {
      const shouldFlush = this.pendingBlurEpoch === this.activityEpoch;
      this.pendingBlurEpoch = null;
      if (shouldFlush) {
        this.flushCandidateLine();
        return;
      }
    }
    if (model && !model.isDisposed?.() && this.pendingIdleLines.size > 0) {
      this.scheduleIdleRecase(model);
    }
  }

  private clearIdleTimer(): void {
    if (this.idleTimer !== null) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
  }

  private cancelRecase(line: number): void {
    this.pendingIdleLines.delete(line);
    const immediate = this.immediateTimers.get(line);
    if (immediate !== undefined) {
      clearTimeout(immediate);
      this.immediateTimers.delete(line);
    }
    if (this.pendingIdleLines.size === 0) {
      this.clearIdleTimer();
    }
  }

  private scheduleImmediateRecase(model: monaco.editor.ITextModel, line: number): void {
    this.pendingIdleLines.delete(line);
    const existing = this.immediateTimers.get(line);
    if (existing !== undefined) {
      clearTimeout(existing);
    }
    this.immediateTimers.set(
      line,
      setTimeout(() => {
        this.immediateTimers.delete(line);
        void this.recaseLines(model, [line], false);
      }, 0),
    );
  }

  private scheduleIdleRecase(model: monaco.editor.ITextModel): void {
    this.clearIdleTimer();
    if (this.isComposing() || this.pendingIdleLines.size === 0) {
      return;
    }
    this.idleTimer = setTimeout(() => {
      this.idleTimer = null;
      if (this.isComposing() || this.editor.getModel() !== model || model.isDisposed?.()) {
        return;
      }
      const lines = [...this.pendingIdleLines].sort((a, b) => a - b);
      this.pendingIdleLines.clear();
      if (lines.length > 0) {
        void this.recaseLines(model, lines, false);
      }
    }, CANONICAL_LINE_IDLE_DELAY_MS);
  }

  /**
   * Canonical-cases every line of a bounded multi-line paste in one engine request (#607) so
   * lines 2..N of a pasted block receive the same keyword and declaration casing as line 1.
   */
  private onDidPaste(event: monaco.editor.IPasteEvent): void {
    const model = this.editor.getModel();
    if (
      !model ||
      model.getLanguageId() !== VBA_LANGUAGE_ID ||
      this.applying ||
      this.bridge.isApplyingHostEdit ||
      !this.isOwnerEditor() ||
      this.isComposing()
    ) {
      return;
    }

    const startLine = Math.max(1, Math.min(event.range.startLineNumber, model.getLineCount()));
    const endLine = Math.max(startLine, Math.min(event.range.endLineNumber, model.getLineCount()));
    const span = endLine - startLine + 1;
    if (span <= 1 || span > MAX_PASTE_RECASE_LINES) {
      return;
    }

    for (let ln = startLine; ln <= endLine; ln++) {
      const key = this.lineKey(model, ln);
      this.touched.add(key);
      this.settledHeaderVersion.delete(key);
      this.cancelRecase(ln);
    }

    void this.recaseRange(model, startLine, endLine);
  }

  private async recaseRange(
    model: monaco.editor.ITextModel,
    startLine: number,
    endLine: number,
  ): Promise<void> {
    const prePolicy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    if (!prePolicy.keywordCase && !prePolicy.identifierCase) {
      return;
    }

    await settled();
    const policy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    if (
      (!policy.keywordCase && !policy.identifierCase) ||
      !this.isOwnerEditor() ||
      this.editor.getModel() !== model ||
      model !== this.bridge.hostActiveModel() ||
      this.isComposing() ||
      startLine < 1 ||
      endLine > model.getLineCount() ||
      startLine > endLine
    ) {
      return;
    }

    const start = model.getOffsetAt({ lineNumber: startLine, column: 1 });
    const end = model.getOffsetAt({ lineNumber: endLine, column: model.getLineMaxColumn(endLine) });
    const version = model.getVersionId();

    const rawEdits = await this.bridge.requestCanonicalCase(start, end, model.getValueLength(), {});
    if (rawEdits.length === 0 || this.isComposing() || model.isDisposed?.()) {
      return;
    }

    const applyPolicy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    const edits = filterCanonicalEditsByPolicy(model.getValue(), rawEdits, applyPolicy, {
      allowHeaderCompletion: false,
    });
    if (edits.length === 0) {
      return;
    }

    this.applyIfCurrent(model, version, edits, "typing: paste recase");
  }

  /**
   * Asks for case corrections across one or more touched lines and applies them atomically.
   *
   * On idle passes (`completeHeader === false`), edits whose token is still touching an active
   * caret or selection are excluded so unfinished identifiers (e.g. `next|Item`, `case|数`) are
   * never capitalized mid-word while already-delimited tokens earlier on the line still recase.
   * Leaving a line or blurring (`completeHeader === true`) settles every token on the line and
   * completes bare procedure headers (`Sub Foo` -> `Sub Foo()`).
   *
   * Live keyword/identifier recasing honors Code Style (`enabled`, `autoStyle.onLineCommit`,
   * `autoStyle.lineCommitRules`, and rule enablement for `keyword-case` / `identifier-case`).
   * Bare procedure header paren completion (`Sub Foo` -> `Sub Foo()`) still runs on line leave
   * or blur even when casing rules are turned off (#673).
   */
  private async recaseLines(
    model: monaco.editor.ITextModel,
    rawLines: readonly number[],
    completeHeader: boolean,
    options: { fromBlur?: boolean } = {},
  ): Promise<void> {
    const uniqueLines = [...new Set(rawLines)].sort((a, b) => a - b);
    for (const ln of uniqueLines) {
      this.cancelRecase(ln);
    }

    const initialPolicy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    if (!initialPolicy.keywordCase && !initialPolicy.identifierCase && !completeHeader) {
      return;
    }

    if (this.isComposing()) {
      if (!completeHeader) {
        for (const ln of uniqueLines) {
          this.pendingIdleLines.add(ln);
        }
      }
      return;
    }

    const startActivityEpoch = this.activityEpoch;
    const preVersion = model.getVersionId();
    const preEligible = uniqueLines.filter((ln) => {
      if (ln < 1 || ln > model.getLineCount()) {
        return false;
      }
      const key = this.lineKey(model, ln);
      if (!this.touched.has(key)) {
        return false;
      }
      return !(completeHeader && this.settledHeaderVersion.get(key) === preVersion);
    });
    if (preEligible.length === 0) {
      return;
    }

    // The host must already hold the edit these offsets belong to; see settled().
    await settled();
    if (
      this.editor.getModel() !== model ||
      model !== this.bridge.hostActiveModel() ||
      model.isDisposed?.() ||
      (options.fromBlur && this.activityEpoch !== startActivityEpoch)
    ) {
      return;
    }
    if (this.isComposing()) {
      if (!completeHeader) {
        for (const ln of preEligible) {
          this.pendingIdleLines.add(ln);
        }
      }
      return;
    }

    const policy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    if (!policy.keywordCase && !policy.identifierCase && !completeHeader) {
      return;
    }

    const version = model.getVersionId();
    const lineCount = model.getLineCount();
    const lines = preEligible.filter((ln) => {
      if (ln < 1 || ln > lineCount) {
        return false;
      }
      const key = this.lineKey(model, ln);
      if (!this.touched.has(key)) {
        return false;
      }
      return !(completeHeader && this.settledHeaderVersion.get(key) === version);
    });
    if (lines.length === 0) {
      return;
    }

    let rawMerged: HostTextEdit[];
    if (!policy.keywordCase && !policy.identifierCase) {
      // Casing is off, so avoid unnecessary engine IPC and complete bare procedure headers locally.
      const headerOnly: HostTextEdit[] = [];
      for (const ln of lines) {
        const headerEdit = procedureHeaderParensEdit(model.getLineContent(ln));
        if (headerEdit) {
          const lineStart = model.getOffsetAt({ lineNumber: ln, column: 1 });
          headerOnly.push({
            start: lineStart + headerEdit.startCol,
            end: lineStart + headerEdit.endCol,
            text: headerEdit.newText,
          });
        }
      }
      rawMerged = mergeDisjointCanonicalEdits(headerOnly);
    } else {
      const fullLength = model.getValueLength();
      const reqOptions = completeHeader ? { completeHeader: true } : {};
      const perLineEdits = await Promise.all(
        lines.map((ln) => {
          const start = model.getOffsetAt({ lineNumber: ln, column: 1 });
          const end = model.getOffsetAt({ lineNumber: ln, column: model.getLineMaxColumn(ln) });
          return this.bridge.requestCanonicalCase(start, end, fullLength, reqOptions);
        }),
      );

      if (
        this.editor.getModel() !== model ||
        model !== this.bridge.hostActiveModel() ||
        model.isDisposed?.() ||
        (options.fromBlur && this.activityEpoch !== startActivityEpoch)
      ) {
        return;
      }
      if (this.isComposing()) {
        if (!completeHeader) {
          for (const ln of lines) {
            if (ln <= model.getLineCount()) {
              this.pendingIdleLines.add(ln);
            }
          }
        }
        return;
      }

      const applyPolicy = liveCanonicalCasePolicy(currentSettings().codeStyle);
      rawMerged = filterCanonicalEditsByPolicy(
        model.getValue(),
        mergeDisjointCanonicalEdits(perLineEdits.flat()),
        applyPolicy,
        { allowHeaderCompletion: completeHeader },
      );
    }

    // Protect unfinished tokens under active carets on idle passes AND if the user jumped back
    // onto a departed line before a line-leave pass finished. Only a clean blur flush settles
    // directly under the resting caret.
    const edits = options.fromBlur
      ? rawMerged
      : filterCanonicalEditsAwayFromCarets(rawMerged, this.activeSelectionOffsets(model));

    if (edits.length === 0) {
      if (completeHeader && model.getVersionId() === version) {
        for (const ln of lines) {
          this.settledHeaderVersion.set(this.lineKey(model, ln), version);
        }
      }
      return;
    }

    if (!this.applyIfCurrent(model, version, edits, "typing: recase")) {
      // More typing landed while the answer was in flight. The next quiet moment asks again,
      // against the text as it stands then.
      if (this.editor.getModel() === model && !model.isDisposed?.()) {
        let requeued = false;
        for (const ln of lines) {
          if (ln <= model.getLineCount()) {
            this.pendingIdleLines.add(ln);
            requeued = true;
          }
        }
        if (requeued) {
          this.scheduleIdleRecase(model);
        }
      }
    } else if (completeHeader && this.editor.getModel() === model) {
      const settledVersion = model.getVersionId();
      for (const ln of lines) {
        this.settledHeaderVersion.set(this.lineKey(model, ln), settledVersion);
      }
    }
  }

  /** Asks for the single correction of the word ending where the caret rested. */
  private async recaseWordAt(
    model: monaco.editor.ITextModel,
    position: monaco.Position,
  ): Promise<void> {
    if (this.isComposing()) {
      return;
    }
    const prePolicy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    if (!prePolicy.keywordCase && !prePolicy.identifierCase) {
      return;
    }
    // The host must already hold the edit this offset belongs to; see settled().
    await settled();
    const policy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    if (
      (!policy.keywordCase && !policy.identifierCase) ||
      this.editor.getModel() !== model ||
      model !== this.bridge.hostActiveModel() ||
      model.isDisposed?.() ||
      this.isComposing() ||
      !this.touched.has(this.lineKey(model, position.lineNumber))
    ) {
      return;
    }
    if (position.lineNumber > model.getLineCount()) {
      return;
    }

    const column = Math.min(position.column, model.getLineMaxColumn(position.lineNumber));
    const offset = model.getOffsetAt({ lineNumber: position.lineNumber, column });
    const version = model.getVersionId();

    const rawEdits = await this.bridge.requestCanonicalCase(
      offset,
      offset,
      model.getValueLength(),
      {
        single: true,
      },
    );
    if (rawEdits.length === 0 || this.isComposing() || model.isDisposed?.()) {
      return;
    }
    const applyPolicy = liveCanonicalCasePolicy(currentSettings().codeStyle);
    const policyEdits = filterCanonicalEditsByPolicy(model.getValue(), rawEdits, applyPolicy, {
      allowHeaderCompletion: false,
    });
    const edits = filterCanonicalEditsAwayFromCarets(
      policyEdits,
      this.activeSelectionOffsets(model),
    );
    if (edits.length === 0) {
      return;
    }

    // A dropped single-word recase self-heals: the line stays touched and idles again.
    this.applyIfCurrent(model, version, edits, "typing: recase");
  }

  /**
   * What the Enter that just went in should leave behind, decided the way the extension decides
   * it: the block opener completes with its closer and an indented body line, a whole-line
   * comment continues its apostrophes, a `.member` line inside an open With seeds the next dot.
   * The editor-produced auto-indent is kept when it is already deeper than the opener asks.
   */
  private smartEnter(
    model: monaco.editor.ITextModel,
    openerLineNumber: number,
    isPlainEndEnter: boolean = true,
  ): void {
    if (this.editor.getModel() !== model || this.applying || this.bridge.isApplyingHostEdit) {
      return;
    }

    const bodyLineNumber = openerLineNumber + 1;
    if (openerLineNumber < 1 || bodyLineNumber > model.getLineCount()) {
      return;
    }

    // Enter mid-line pushed text down, or something landed on the body line already: normalize
    // continuation indent only when splitting right after a VBA line continuation (` _`) so
    // wrapping an existing signature (`String, _| ByVal b`) stays uniform without staircasing or
    // leaving a stray +1 separator space (#671). Everything else is left untouched.
    const bodyLine = model.getLineContent(bodyLineNumber);
    if (!isPlainEndEnter || !/^[ \t]*$/.test(bodyLine)) {
      const splitPlan = resolveContinuationEnterPlan(
        model.getLinesContent(),
        openerLineNumber - 1,
        indentUnitOf(),
      );
      if (splitPlan?.kind === "continue") {
        const leadingLen = /^[ \t]*/.exec(bodyLine)?.[0].length ?? 0;
        const currentLead = bodyLine.slice(0, leadingLen);
        if (currentLead !== splitPlan.targetIndent) {
          this.applying = true;
          try {
            this.editor.executeEdits("xlide-smart-enter", [
              {
                range: new monaco.Range(bodyLineNumber, 1, bodyLineNumber, leadingLen + 1),
                text: splitPlan.targetIndent,
              },
            ]);
            this.editor.pushUndoStop();
            const caret = new monaco.Position(bodyLineNumber, splitPlan.targetIndent.length + 1);
            this.editor.setPosition(caret);
            this.candidate = this.makeCandidate(model, caret);
          } finally {
            this.applying = false;
          }
        }
      }
      return;
    }

    const settings = currentSettings();
    let activeOpenerLineNumber = openerLineNumber;
    let activeBodyLineNumber = bodyLineNumber;
    const rawOpenerBeforeAutoStyle = model.getLineContent(openerLineNumber);

    // Selective line-commit auto-styling (#570): runs only rules that are both enabled in Code
    // Style and opted into on-Enter line-commit auto-styling. Strictly bounded to lines above
    // the new body line so the caret never jumps while typing. While paused in Break Mode (#607),
    // confine auto-styling to the newly committed line itself (skipping multi-line `align-declarations`
    // over sibling existing `Dim` lines above it, which VBE7 refuses without Reset).
    const inBreakMode = this.bridge.isInBreakMode();
    const effectiveLineCommitConfig = inBreakMode
      ? {
          ...settings.codeStyle,
          autoStyle: {
            ...settings.codeStyle.autoStyle,
            lineCommitRules: settings.codeStyle.autoStyle.lineCommitRules.filter(
              (rule) => rule !== "align-declarations",
            ),
          },
        }
      : settings.codeStyle;
    if (
      effectiveLineCommitConfig.enabled &&
      effectiveLineCommitConfig.autoStyle.onLineCommit &&
      effectiveLineCommitConfig.autoStyle.lineCommitRules.length > 0
    ) {
      const patch = autoStyleCommittedLine(
        model.getValue(),
        activeOpenerLineNumber,
        effectiveLineCommitConfig,
      );
      if (
        patch &&
        patch.endLine < activeBodyLineNumber &&
        (!inBreakMode ||
          (patch.startLine === activeOpenerLineNumber && patch.endLine === activeOpenerLineNumber))
      ) {
        const oldLineCount = patch.endLine - patch.startLine + 1;
        const newLineCount = patch.text.split(/\r?\n/).length;
        const lineDelta = newLineCount - oldLineCount;
        const endCol = model.getLineMaxColumn(patch.endLine);
        const selections = this.editor.getSelections() ?? [];
        this.applying = true;
        try {
          markNotTyped(model);
          model.pushEditOperations(
            selections,
            [
              {
                range: new monaco.Range(patch.startLine, 1, patch.endLine, endCol),
                text: patch.text,
              },
            ],
            () =>
              selections.map(
                (sel) =>
                  new monaco.Selection(
                    sel.selectionStartLineNumber + lineDelta,
                    sel.selectionStartColumn,
                    sel.positionLineNumber + lineDelta,
                    sel.positionColumn,
                  ),
              ),
          );
        } finally {
          this.applying = false;
        }
        activeOpenerLineNumber += lineDelta;
        activeBodyLineNumber += lineDelta;
        if (lineDelta > 0) {
          for (let ln = patch.startLine; ln < patch.startLine + newLineCount; ln++) {
            const key = this.lineKey(model, ln);
            this.touched.add(key);
            this.settledHeaderVersion.delete(key);
            this.scheduleImmediateRecase(model, ln);
          }
        }
      }
    }

    const openerLine = model.getLineContent(activeOpenerLineNumber);
    const activeBodyLine = model.getLineContent(activeBodyLineNumber);

    // Handle VBA line continuations (` _`) structurally: keep line 2+ continuations at a uniform
    // indent (no +4/line staircasing), complete multi-line block openers (`Function`, `Sub`, `If`,
    // `For`, etc.) anchored to line 1's indent, and step back cleanly after non-opener continuations
    // (#671).
    const continuationPlan = resolveContinuationEnterPlan(
      model.getLinesContent(),
      activeOpenerLineNumber - 1,
      indentUnitOf(),
    );
    if (continuationPlan?.kind === "continue") {
      if (activeBodyLine !== continuationPlan.targetIndent) {
        this.applyBodyLine(
          model,
          activeBodyLineNumber,
          activeBodyLine,
          [],
          continuationPlan.targetIndent,
          continuationPlan.targetIndent.length,
          0,
        );
      }
      return;
    }
    if (continuationPlan?.kind === "finish") {
      const rawMultiOpener = detectSmartBlockOpener(continuationPlan.logicalStripped);
      if (rawMultiOpener) {
        const opener = applyNextVariableOption(rawMultiOpener, settings.smartEnterOmitNextVariable);
        const strippedLines = lexerStrippedLines(model.getValue());
        strippedLines[continuationPlan.logicalStartIndex] = continuationPlan.logicalStripped;
        for (let k = continuationPlan.logicalStartIndex + 1; k < activeOpenerLineNumber; k++) {
          strippedLines[k] = "";
        }
        const closedAhead = isSmartBlockClosedAhead(
          strippedLines,
          continuationPlan.logicalStartIndex,
          opener,
        );
        // Pass "" as currentBodyLine so a visually aligned continuation (e.g., paren-aligned col 33)
        // resets cleanly to baseIndent + indentUnit for the block body instead of keeping col 33.
        const rawInsertion = smartBlockInsertion(continuationPlan.baseIndent, "", opener, {
          eol: model.getEOL(),
          insertCloser: !closedAhead,
          layout: settings.blockLayout,
          indentUnit: indentUnitOf(),
        });
        const insertion = indentComfyPaddingLines(rawInsertion, model.getEOL());
        this.applyBodyLine(
          model,
          activeBodyLineNumber,
          activeBodyLine,
          [],
          insertion.replacementText,
          insertion.bodyText.length,
          insertion.bodyLineOffset,
        );
        if (!closedAhead) {
          const closerLine =
            activeBodyLineNumber + insertion.replacementText.split(/\r?\n/).length - 1;
          if (
            closerLine <= model.getLineCount() &&
            closerKind(lexerStrippedLine(model.getLineContent(closerLine))) ===
              closerKind(opener.endKeyword)
          ) {
            trackInsertedCloser(model, closerLine);
          }
        }
        return;
      }

      if (/^[ \t]*\.[ \t]*[\p{L}_[]/u.test(continuationPlan.logicalStripped)) {
        const lineEndOffset = model.getOffsetAt({
          lineNumber: continuationPlan.logicalStartIndex + 1,
          column: model.getLineMaxColumn(continuationPlan.logicalStartIndex + 1),
        });
        if (openSmartBlockClosersBefore(model.getValue(), lineEndOffset).includes("End With")) {
          const withNext = `${continuationPlan.baseIndent}.`;
          this.applyBodyLine(
            model,
            activeBodyLineNumber,
            activeBodyLine,
            [],
            withNext,
            withNext.length,
            0,
          );
          return;
        }
      }

      const increasesNext = vbaLanguageConfiguration.indentationRules?.increaseIndentPattern?.test(
        continuationPlan.logicalStripped,
      );
      const targetIndent = increasesNext
        ? `${continuationPlan.baseIndent}${indentUnitOf()}`
        : continuationPlan.baseIndent;
      if (activeBodyLine !== targetIndent) {
        this.applyBodyLine(
          model,
          activeBodyLineNumber,
          activeBodyLine,
          [],
          targetIndent,
          targetIndent.length,
          0,
        );
      }
      return;
    }

    const headerEdit = procedureHeaderParensEdit(openerLine);
    const normalized = headerEdit
      ? `${openerLine.slice(0, headerEdit.startCol)}${headerEdit.newText}${openerLine.slice(headerEdit.endCol)}`
      : openerLine;

    const strippedOpener = lexerStrippedLine(normalized);
    const rawOpener = detectSmartBlockOpener(strippedOpener);
    if (!rawOpener) {
      // Optional Smart Enter for `On Error Resume Next`: insert a blank line + `On Error GoTo 0`
      // unless a matching `On Error GoTo 0` already appears below in the same procedure (#472).
      if (settings.smartEnterAutoOnErrorGoto0 && isOnErrorResumeNextLine(strippedOpener)) {
        const strippedLines = lexerStrippedLines(model.getValue());
        strippedLines[activeOpenerLineNumber - 1] = strippedOpener;
        if (!isOnErrorGoto0Ahead(strippedLines, activeOpenerLineNumber - 1)) {
          const insertion = buildOnErrorGoto0Insertion(normalized, model.getEOL());
          this.applyBodyLine(
            model,
            activeBodyLineNumber,
            activeBodyLine,
            [],
            insertion.replacementText,
            insertion.bodyText.length,
            insertion.bodyLineOffset,
          );
          return;
        }
      }

      // Not a block: a whole-line comment continues, then a With-member line, in the
      // extension's order. Avoid allocating the full document string on ordinary code lines.
      const trimmed = openerLine.trimStart();
      const maybeComment = settings.continueCommentOnNewline && trimmed.startsWith("'");
      const maybeWith = trimmed.startsWith(".");
      if (!maybeComment && !maybeWith) {
        return;
      }

      // If `trailing-whitespace` trimmed an empty comment prefix (`'   ` or `Rem   ` -> `'`),
      // read the pre-trim comment spacing so `mirrorCommentSpacing` preserves the developer's gap (#673).
      const normalizedRawComment = /^([ \t]*)rem(?=[ \t]*$)/i.test(rawOpenerBeforeAutoStyle)
        ? rawOpenerBeforeAutoStyle.replace(/^([ \t]*)rem/i, "$1'")
        : rawOpenerBeforeAutoStyle;
      const commentSourceLine =
        activeOpenerLineNumber === openerLineNumber &&
        normalizedRawComment.trimStart().startsWith("'") &&
        openerLine === normalizedRawComment.trimEnd()
          ? normalizedRawComment
          : openerLine;
      const continuation = maybeComment
        ? commentContinuationForLine(commentSourceLine, settings.mirrorCommentSpacing)
        : undefined;
      const lineText =
        continuation ??
        (maybeWith
          ? withMemberContinuationText(model.getValue(), activeOpenerLineNumber - 1)
          : undefined);
      if (!lineText) {
        return;
      }

      this.applyBodyLine(
        model,
        activeBodyLineNumber,
        activeBodyLine,
        [],
        lineText,
        lineText.length,
        0,
      );
      return;
    }

    const opener = applyNextVariableOption(rawOpener, settings.smartEnterOmitNextVariable);
    const source = model.getValue();
    const strippedLines = lexerStrippedLines(source);
    strippedLines[activeOpenerLineNumber - 1] = strippedOpener;
    const closedAhead = isSmartBlockClosedAhead(strippedLines, activeOpenerLineNumber - 1, opener);

    const rawInsertion = smartBlockInsertion(normalized, activeBodyLine, opener, {
      eol: model.getEOL(),
      insertCloser: !closedAhead,
      layout: settings.blockLayout,

      // THE DEVELOPER'S INDENT, not the analyzer's default.
      //
      // smartBlockInsertion takes an indentUnit and this call never passed one, so a block body
      // was indented with the analyzer's fallback - a tab - whatever the setting said. With
      // "indent with tabs" OFF, pressing Enter after a plain line gave spaces and pressing it
      // after `If ... Then` gave a tab, in the same file, from the same key (2026-08-08).
      indentUnit: indentUnitOf(),
    });
    const insertion = indentComfyPaddingLines(rawInsertion, model.getEOL());

    const headerOperations: monaco.editor.IIdentifiedSingleEditOperation[] = headerEdit
      ? [
          {
            range: new monaco.Range(
              activeOpenerLineNumber,
              headerEdit.startCol + 1,
              activeOpenerLineNumber,
              headerEdit.endCol + 1,
            ),
            text: headerEdit.newText,
          },
        ]
      : [];

    this.applyBodyLine(
      model,
      activeBodyLineNumber,
      activeBodyLine,
      headerOperations,
      insertion.replacementText,
      insertion.bodyText.length,
      insertion.bodyLineOffset,
    );

    // The closer this Enter wrote is remembered, so a developer who types the same closer
    // above it has typed over it rather than written a second one (see absorbDuplicateCloser).
    if (!closedAhead) {
      const closerLine = activeBodyLineNumber + insertion.replacementText.split(/\r?\n/).length - 1;
      if (
        closerLine <= model.getLineCount() &&
        closerKind(lexerStrippedLine(model.getLineContent(closerLine))) ===
          closerKind(opener.endKeyword)
      ) {
        trackInsertedCloser(model, closerLine);
      }
    }
  }

  /**
   * TYPING OVER THE CLOSER SMART ENTER WROTE (found 2026-10-13). Enter after `If x Then`
   * writes the `End If`; a developer used to the native editor, which writes none, then types
   * their own - and had two, which does not compile. When the line just left is a closer, the
   * nearest closer this controller inserted below it is untouched, only blank lines lie between
   * them, and the procedure now holds more closers of that kind than openers, the inserted one
   * goes: one closer remains, at the inserted one's indent, with the caret on a fresh line below
   * it, as the native editor leaves it. A closer that balances the code is never touched - typing
   * `End If` for an inner block Smart Enter left open is a closer the code needs.
   */
  private absorbDuplicateCloser(model: monaco.editor.ITextModel, typedLine: number): boolean {
    if (typedLine < 1 || typedLine > model.getLineCount()) {
      return false;
    }

    const rawLine = model.getLineContent(typedLine);
    const stripped = lexerStrippedLine(rawLine);
    // Do not absorb a closer line that chains another statement with `:`, as it may hold extra
    // code or open another block on the same line.
    if (stripped.includes(":")) {
      return false;
    }

    const kind = closerKind(stripped);
    if (!kind) {
      return false;
    }

    const inserted = insertedCloserBelow(model, typedLine, kind);
    if (!inserted) {
      return false;
    }

    if (!closersOutnumberOpeners(model, typedLine, kind)) {
      return false;
    }

    const closerText = model.getLineContent(inserted.line);
    const indent = /^[ \t]*/.exec(closerText)?.[0] ?? "";
    const typedRaw = rawLine.trim();
    const normalizedTyped = typedRaw.toLowerCase().replace(/\s+/g, " ");
    const bareCloser = closerText.trim().toLowerCase();
    // Preserve extra text typed on the closer (such as Loop Until/While conditions, Next var, or
    // trailing comments); only substitute the canonical auto-inserted bare closer when equivalent.
    const keptLine =
      normalizedTyped === bareCloser ||
      (bareCloser === "end if" && normalizedTyped === "endif") ||
      (bareCloser === "#end if" && /^#\s*end\s*if$/.test(normalizedTyped))
        ? closerText
        : `${indent}${typedRaw}`;
    const caret = this.editor.getModel() === model ? this.editor.getPosition() : null;
    const caretBetween =
      caret !== null && caret.lineNumber > typedLine && caret.lineNumber <= inserted.line;
    const eol = model.getEOL();

    this.applying = true;
    try {
      forgetInsertedCloser(model, inserted.id);
      this.editor.pushUndoStop();
      this.editor.executeEdits("xlide-closer-typed-over", [
        {
          range: new monaco.Range(
            typedLine,
            1,
            inserted.line,
            model.getLineMaxColumn(inserted.line),
          ),
          text: caretBetween ? `${keptLine}${eol}${indent}` : keptLine,
        },
      ]);
      this.editor.pushUndoStop();
      if (caretBetween) {
        const at = new monaco.Position(typedLine + 1, indent.length + 1);
        this.editor.setPosition(at);
        this.candidate = this.makeCandidate(model, at);
      } else {
        const pos = this.editor.getPosition();
        this.candidate = pos ? this.makeCandidate(model, pos) : null;
      }
    } finally {
      this.applying = false;
    }

    return true;
  }

  /**
   * Replaces the editor-created body line and places the caret at the end of the editable body
   * text, `bodyLineOffset` lines below it. Grouped with the Enter itself on the undo stack: one
   * undo returns the developer to the line as typed.
   */
  private applyBodyLine(
    model: monaco.editor.ITextModel,
    bodyLineNumber: number,
    bodyLine: string,
    extraOperations: monaco.editor.IIdentifiedSingleEditOperation[],
    replacementText: string,
    caretColumnOffset: number,
    bodyLineOffset: number,
  ): void {
    const operations: monaco.editor.IIdentifiedSingleEditOperation[] = [
      ...extraOperations,
      {
        range: new monaco.Range(bodyLineNumber, 1, bodyLineNumber, bodyLine.length + 1),
        text: replacementText,
      },
    ];

    this.applying = true;
    try {
      this.editor.executeEdits("xlide-smart-enter", operations);
      this.editor.pushUndoStop();

      const caretLine = bodyLineNumber + bodyLineOffset;
      if (caretLine <= model.getLineCount()) {
        const caret = new monaco.Position(caretLine, caretColumnOffset + 1);
        this.editor.setPosition(caret);
        this.candidate = this.makeCandidate(model, caret);
      }
    } finally {
      this.applying = false;
    }
  }

  /**
   * Tab, the way the extension's Smart Tab reads it: at a blank line, in the leading
   * whitespace, or over a multi-line selection it indents the line; inside line content it
   * stays an ordinary tab. An empty continued-comment marker is cleared first either way.
   */
  private smartTab(): void {
    if (!this.editor.hasTextFocus()) {
      return;
    }
    const model = this.editor.getModel();
    if (!model || model.getLanguageId() !== VBA_LANGUAGE_ID) {
      this.editor.trigger("xlide", "tab", null);
      return;
    }

    this.clearEmptyContinuedComment(model);

    const selection = this.editor.getSelection();
    if (!selection) {
      this.editor.trigger("xlide", "tab", null);
      return;
    }

    const position = selection.getPosition();
    const lineText = model.getLineContent(position.lineNumber);
    const selections = this.editor.getSelections() ?? [selection];
    const spansLines = selections.some((s) => s.startLineNumber !== s.endLineNumber);

    // The helper counts columns from zero, the way the extension's editor does.
    if (smartTabShouldIndentLine(lineText, position.column - 1, selection.isEmpty(), spansLines)) {
      this.editor.trigger("xlide", "editor.action.indentLines", null);
    } else {
      this.editor.trigger("xlide", "tab", null);
    }
  }

  /**
   * Backspace on the empty marker a continued comment left behind clears the whole marker, so
   * leaving a comment is one keystroke rather than one per apostrophe. Backspace on a line that
   * is nothing but indent clears all of it, so leaving one is one keystroke rather than one per
   * level. Anything else stays an ordinary Backspace.
   */
  private smartBackspace(): void {
    if (!this.editor.hasTextFocus()) {
      return;
    }
    const model = this.editor.getModel();
    if (!model || model.getLanguageId() !== VBA_LANGUAGE_ID) {
      this.editor.trigger("xlide", "deleteLeft", null);
      return;
    }

    if (this.clearEmptyContinuedComment(model) || this.clearBlankLineIndent(model)) {
      return;
    }

    this.editor.trigger("xlide", "deleteLeft", null);
  }

  /**
   * A caret at the end of a line that holds only whitespace: Backspace takes the whole indent,
   * not one level of it. True when it did.
   *
   * Backspace in leading whitespace already goes back a whole level rather than a single space
   * (useTabStops), but a blank line two or three levels in still costs a press per level to
   * clear - and clearing it is what the developer is doing, since there is nothing else on the
   * line to keep (the owner, 2026-08-21).
   *
   * The line is left in place, empty. Joining it to the line above is what the NEXT Backspace
   * does, which is the ordinary rule and is what a developer who wanted the line gone would
   * press anyway.
   */
  private clearBlankLineIndent(model: monaco.editor.ITextModel): boolean {
    const selections = this.editor.getSelections();
    if (!selections || selections.length !== 1) {
      return false;
    }

    const selection = selections[0];
    if (!selection || !selection.isEmpty()) {
      return false;
    }

    const position = selection.getPosition();
    const line = model.getLineContent(position.lineNumber);

    // Only whitespace, and the caret past the start of it: at column 1 there is nothing here to
    // take and Backspace means the line above.
    if (line.length === 0 || position.column === 1 || !/^[ \t]+$/.test(line)) {
      return false;
    }

    // And only from the END of it. A caret parked mid-indent is a developer aiming at part of
    // it, and taking the lot would be this rule guessing.
    if (position.column !== line.length + 1) {
      return false;
    }

    this.applying = true;
    try {
      this.editor.executeEdits("xlide-smart-backspace", [
        {
          range: new monaco.Range(position.lineNumber, 1, position.lineNumber, position.column),
          text: "",
        },
      ]);
    } finally {
      this.applying = false;
    }

    this.editor.setPosition({ lineNumber: position.lineNumber, column: 1 });
    return true;
  }

  /**
   * The extension's clearEmptyContinuedComment: a caret at the end of a line that holds only a
   * comment marker continued from the line above deletes the marker. True when it did.
   */
  private clearEmptyContinuedComment(model: monaco.editor.ITextModel): boolean {
    const selections = this.editor.getSelections();
    if (!selections || selections.length !== 1) {
      return false;
    }

    const selection = selections[0];
    if (!selection || !selection.isEmpty()) {
      return false;
    }

    const position = selection.getPosition();
    if (position.lineNumber === 1) {
      return false;
    }

    const line = model.getLineContent(position.lineNumber);
    const before = line.slice(0, position.column - 1);
    const after = line.slice(position.column - 1);
    if (after.trim().length > 0) {
      return false;
    }

    // Any apostrophe run, mirroring commentContinuationText's capture, so 2- and
    // 4+-apostrophe continued comments clear too.
    const match = /^(\s*)('+) ?$/.exec(before);
    const indent = match?.[1];
    const apostrophes = match?.[2];
    if (indent === undefined || apostrophes === undefined) {
      return false;
    }

    const previous = model.getLineContent(position.lineNumber - 1).trimStart();
    if (!previous.startsWith(apostrophes)) {
      return false;
    }

    const markerStart = indent.length;
    this.applying = true;
    try {
      this.editor.executeEdits("xlide-smart-backspace", [
        {
          range: new monaco.Range(
            position.lineNumber,
            markerStart + 1,
            position.lineNumber,
            position.column,
          ),
          text: "",
        },
      ]);
    } finally {
      this.applying = false;
    }
    return true;
  }

  /**
   * Synchronous gate for `alignSelectCaseClause` so that if Monaco fires a follow-up whitespace
   * auto-indent event in the same tick (for example on `End Select`), the queued structural pass
   * still runs against the final line text without being canceled by the intermediate version bump.
   */
  private shouldScheduleLineIndentGuard(
    model: monaco.editor.ITextModel,
    lineNumber: number,
    change: monaco.editor.IModelContentChange,
  ): boolean {
    if (lineNumber < 1 || lineNumber > model.getLineCount()) {
      this.lastAutoOutdents.delete(lineNumber);
      return false;
    }
    if (this.autoOutdentModel === model && this.lastAutoOutdents.has(lineNumber)) {
      return true;
    }
    const lineText = model.getLineContent(lineNumber);
    const detected = detectAutoOutdentKeyword(lineText);
    if (!detected) {
      return false;
    }
    return editTouchesAutoOutdentKeyword(change.range.startColumn, change.text, detected);
  }

  /**
   * Aligns `Case` / `End Select` structurally to their enclosing `Select Case` opener (#652),
   * reverts eager Monaco `decreaseIndentPattern` outdents when no matching block is open (such as
   * `nextItem`, `loopCount`, `wendy`, `elseValue`, `endIfCount`, `Case `, or stray `End Select`
   * outside their block), and restores the original body indent if the next keystroke continues an
   * identifier or presses Backspace across single-cursor and multi-cursor edits (#667).
   */
  private applyLineIndentGuards(
    model: monaco.editor.ITextModel,
    entries: readonly {
      lineNumber: number;
      change: monaco.editor.IModelContentChange;
    }[],
  ): void {
    if (
      this.editor.getModel() !== model ||
      model.isDisposed() ||
      this.applying ||
      this.bridge.isApplyingHostEdit ||
      this.isComposing()
    ) {
      return;
    }

    if (this.autoOutdentModel !== model) {
      this.clearLineIndentTracking(model);
    }

    const lines = model.getLinesContent();
    const indentCaseArms = shouldIndentCaseArms(currentSettings().codeStyle);
    const indentUnit = indentUnitOf();
    const edits: monaco.editor.IIdentifiedSingleEditOperation[] = [];

    for (const { lineNumber, change } of entries) {
      if (lineNumber < 1 || lineNumber > lines.length) {
        this.lastAutoOutdents.delete(lineNumber);
        continue;
      }

      const lineText = lines[lineNumber - 1] ?? "";
      const currentIndent = /^[ \t]*/.exec(lineText)?.[0] ?? "";
      const detected = detectAutoOutdentKeyword(lineText);
      const pending = this.lastAutoOutdents.get(lineNumber);

      if (pending) {
        if (
          currentIndent === pending.toIndent &&
          isKeywordIdentifierContinuation(lineText, pending.keyword)
        ) {
          this.lastAutoOutdents.delete(lineNumber);
          this.prevLineIndents.set(lineNumber, pending.fromIndent);
          edits.push({
            range: new monaco.Range(lineNumber, 1, lineNumber, currentIndent.length + 1),
            text: pending.fromIndent,
          });
          continue;
        }

        // Backspace / delete inside the keyword (not deleting leading indentation whitespace)
        // undoes the premature auto-outdent and keeps `prevLineIndents` at the body indent (#667).
        if (
          currentIndent === pending.toIndent &&
          change.text.length === 0 &&
          change.rangeLength > 0 &&
          change.range.startColumn > currentIndent.length &&
          detected?.keyword !== pending.keyword
        ) {
          this.lastAutoOutdents.delete(lineNumber);
          this.prevLineIndents.set(lineNumber, pending.fromIndent);
          edits.push({
            range: new monaco.Range(lineNumber, 1, lineNumber, currentIndent.length + 1),
            text: pending.fromIndent,
          });
          continue;
        }

        if (currentIndent !== pending.toIndent) {
          this.lastAutoOutdents.delete(lineNumber);
          this.prevLineIndents.set(lineNumber, currentIndent);
        } else if (
          !detected ||
          detected.keyword !== pending.keyword ||
          change.range.startColumn > detected.keywordEndColumn + 1
        ) {
          this.lastAutoOutdents.delete(lineNumber);
        }
      }

      if (
        !detected ||
        !editTouchesAutoOutdentKeyword(change.range.startColumn, change.text, detected)
      ) {
        if (!this.lastAutoOutdents.has(lineNumber) && !detected) {
          this.prevLineIndents.set(lineNumber, currentIndent);
        }
        continue;
      }

      const recordedPrevIndent = this.prevLineIndents.get(lineNumber) ?? currentIndent;
      // If the user explicitly inserted or replaced non-whitespace text strictly inside the old
      // leading whitespace (e.g. splitting `"     a"` at column 5 into `"    loop a"`), treat the
      // new leading whitespace as intentional. Require `endColumn <= recordedPrevIndent.length + 1`
      // so Monaco's own eager `decreaseIndentPattern` full-line replacement (`"    next"` -> `"next"`)
      // is never mistaken for an intentional mid-indent edit.
      const prevIndent =
        change.text.trim().length > 0 &&
        change.range.startColumn <= recordedPrevIndent.length &&
        change.range.endColumn <= recordedPrevIndent.length + 1
          ? currentIndent
          : recordedPrevIndent;

      if (detected.keyword === "case" || detected.keyword === "endSelect") {
        const resolution = resolveSelectCaseLineIndent(
          lines,
          lineNumber - 1,
          indentUnit,
          indentCaseArms,
        );
        if (!resolution) {
          // Outside any enclosing `Select Case`: revert any eager outdent back to `prevIndent`.
          this.lastAutoOutdents.delete(lineNumber);
          this.prevLineIndents.set(lineNumber, prevIndent);
          if (currentIndent !== prevIndent) {
            edits.push({
              range: new monaco.Range(lineNumber, 1, lineNumber, currentIndent.length + 1),
              text: prevIndent,
            });
          }
          continue;
        }

        if (resolution.kind === "case") {
          if (resolution.expectedIndent !== prevIndent) {
            this.lastAutoOutdents.set(lineNumber, {
              keyword: "case",
              fromIndent: prevIndent,
              toIndent: resolution.expectedIndent,
            });
          } else {
            this.lastAutoOutdents.delete(lineNumber);
          }
        } else {
          this.lastAutoOutdents.delete(lineNumber);
        }

        if (currentIndent !== resolution.expectedIndent) {
          edits.push({
            range: new monaco.Range(lineNumber, 1, lineNumber, currentIndent.length + 1),
            text: resolution.expectedIndent,
          });
        }
        continue;
      }

      // Single-word block closers / branches (`Next`, `Loop`, `Wend`, `Else`, `ElseIf `, `EndIf`).
      const hasEnclosing = hasEnclosingBlockForKeyword(lines, lineNumber - 1, detected.keyword);
      if (!hasEnclosing) {
        this.lastAutoOutdents.delete(lineNumber);
        this.prevLineIndents.set(lineNumber, prevIndent);
        if (currentIndent !== prevIndent) {
          edits.push({
            range: new monaco.Range(lineNumber, 1, lineNumber, currentIndent.length + 1),
            text: prevIndent,
          });
        }
        continue;
      }

      if (currentIndent !== prevIndent) {
        this.lastAutoOutdents.set(lineNumber, {
          keyword: detected.keyword,
          fromIndent: prevIndent,
          toIndent: currentIndent,
        });
      }
    }

    if (edits.length === 0) {
      return;
    }

    this.applying = true;
    try {
      this.editor.executeEdits("xlide-select-case-indent", edits);
      const pos = this.editor.getPosition();
      if (pos) {
        this.candidate = this.makeCandidate(model, pos);
      }
    } finally {
      this.applying = false;
    }
  }

  /**
   * One-way paired rename when an edit touches a `For` / `For Each` loop iterator (#574):
   * syncs a matching explicit `Next <var>` closer, never mutating the `For` line when editing `Next`.
   */
  private maybeLoopSync(
    model: monaco.editor.ITextModel,
    change: monaco.editor.IModelContentChange,
    version: number,
  ): void {
    if (
      this.editor.getModel() !== model ||
      model !== this.bridge.hostActiveModel() ||
      model.getVersionId() !== version
    ) {
      return;
    }

    const line = Math.min(change.range.startLineNumber, model.getLineCount());
    if (!isForLoopOpenerLine(model.getLineContent(line))) {
      return;
    }

    const column = Math.min(
      change.range.startColumn + change.text.length,
      model.getLineMaxColumn(line),
    );
    const offset = model.getOffsetAt({ lineNumber: line, column });

    const edit = resolveForLoopIteratorSyncEdit(model.getValue(), offset);
    if (!edit) {
      return;
    }

    this.applyIfCurrent(
      model,
      version,
      [{ start: edit.span.start, end: edit.span.end, text: edit.newText }],
      "typing: loop sync",
    );
  }

  /**
   * Restores pending auto-outdent indentation if an IME commit just turned a block closer prefix
   * (such as `next` inside `For`) into a Unicode identifier (such as `next項目`) (#669).
   */
  private restoreAutoOutdentsAfterComposition(model: monaco.editor.ITextModel): void {
    if (
      this.autoOutdentModel !== model ||
      this.lastAutoOutdents.size === 0 ||
      this.applying ||
      this.bridge.isApplyingHostEdit
    ) {
      return;
    }
    const lineCount = model.getLineCount();
    const edits: monaco.editor.IIdentifiedSingleEditOperation[] = [];
    for (const [lineNumber, pending] of [...this.lastAutoOutdents]) {
      if (lineNumber < 1 || lineNumber > lineCount) {
        this.lastAutoOutdents.delete(lineNumber);
        continue;
      }
      const lineText = model.getLineContent(lineNumber);
      const currentIndent = /^[ \t]*/.exec(lineText)?.[0] ?? "";
      if (
        currentIndent === pending.toIndent &&
        isKeywordIdentifierContinuation(lineText, pending.keyword)
      ) {
        this.lastAutoOutdents.delete(lineNumber);
        this.prevLineIndents.set(lineNumber, pending.fromIndent);
        edits.push({
          range: new monaco.Range(lineNumber, 1, lineNumber, currentIndent.length + 1),
          text: pending.fromIndent,
        });
      }
    }
    if (edits.length === 0) {
      return;
    }
    this.applying = true;
    try {
      this.editor.executeEdits("xlide-select-case-indent", edits);
      const pos = this.editor.getPosition();
      if (pos) {
        this.candidate = this.makeCandidate(model, pos);
      }
    } finally {
      this.applying = false;
    }
  }

  /**
   * The recase moments the caret's travel decides: leaving one or more lines recases them and
   * completes bare headers; explicitly navigating away from a word on the same line (without
   * staying inside that identifier or reacting to an edit-induced caret update) recases the word
   * left behind (#669).
   */
  private onCursorChanged(event: monaco.editor.ICursorPositionChangedEvent): void {
    const model = this.editor.getModel();
    if (!model) {
      this.candidate = null;
      return;
    }

    if (this.applying || this.bridge.isApplyingHostEdit) {
      this.candidate = this.makeCandidate(model, event.position);
      return;
    }

    this.activityEpoch += 1;
    this.pendingBlurEpoch = null;
    this.captureLandingLineIndents(model);

    const previous = this.candidate;
    const currentPositions = this.activePositions(event.position);
    const currentLines = this.activeLineNumbers(event.position);
    const currentLineSet = new Set(currentLines);
    const currentVersion = model.getVersionId();

    if (previous && previous.model === model) {
      const departedLines = previous.lines.filter((ln) => !currentLineSet.has(ln));
      if (departedLines.length > 0) {
        // A typed closer over the one Smart Enter wrote replaces that line outright, already in
        // the inserted one's spelling, so there is nothing left of it to recase.
        if (
          previous.lines.length === 1 &&
          departedLines.length === 1 &&
          this.absorbDuplicateCloser(model, departedLines[0]!)
        ) {
          this.cancelRecase(departedLines[0]!);
          return;
        }
        void this.recaseLines(model, departedLines, true);
      }

      const selections = this.editor.getSelections();
      const allEmpty =
        selections && selections.length > 0
          ? selections.every((s) => s.isEmpty())
          : (this.editor.getSelection()?.isEmpty() ?? true);

      if (
        previous.documentVersion === currentVersion &&
        (event.reason === monaco.editor.CursorChangeReason.Explicit ||
          event.reason === monaco.editor.CursorChangeReason.NotSet) &&
        !this.isComposing() &&
        allEmpty
      ) {
        // Same-line navigation or secondary-cursor collapse (`Esc`) without any document edit
        // (keyboard arrows/Home/End, mouse click, or Vim/API `setPosition`/`setSelection` which
        // emit `NotSet`): recase any identifier that a cursor exited and no remaining cursor on
        // that line still touches, never recasing while moving inside an unfinished word (for
        // example pressing Left or Vim `Esc` from `next|` to `nex|t`).
        const lineCount = model.getLineCount();
        const departedSingleWords: { lineNumber: number; endColumn: number }[] = [];
        const departedWordLines = new Set<number>();

        for (const prevPos of previous.positions) {
          const ln = prevPos.lineNumber;
          if (!currentLineSet.has(ln) || ln < 1 || ln > lineCount) {
            continue;
          }
          const lineText = model.getLineContent(ln);
          const prevWord = identifierRangeTouchingColumn(lineText, prevPos.column);
          if (!prevWord) {
            continue;
          }
          const stillTouched = currentPositions.some(
            (cur) =>
              cur.lineNumber === ln && isSameIdentifierSpan(lineText, prevPos.column, cur.column),
          );
          if (!stillTouched) {
            departedSingleWords.push({ lineNumber: ln, endColumn: prevWord.endColumn });
            departedWordLines.add(ln);
          }
        }

        if (
          departedSingleWords.length === 1 &&
          previous.positions.length === 1 &&
          currentPositions.length === 1
        ) {
          const only = departedSingleWords[0]!;
          void this.recaseWordAt(model, new monaco.Position(only.lineNumber, only.endColumn));
        } else if (departedWordLines.size > 0) {
          void this.recaseLines(model, [...departedWordLines], false);
        }
      }
    }

    this.candidate = {
      model,
      position: event.position,
      positions: currentPositions,
      documentVersion: currentVersion,
      lines: currentLines,
    };
  }

  /** The caret is leaving the editor entirely; settle every line it was on. */
  private flushCandidateLine(): void {
    const candidate = this.candidate;
    if (!candidate) {
      return;
    }
    if (this.isComposing()) {
      this.pendingBlurEpoch = this.activityEpoch;
      return;
    }
    void this.recaseLines(candidate.model, candidate.lines, true, { fromBlur: true });
  }

  /**
   * Applies the host's edits if the text is still the text they were computed against, and
   * says so in the host's log when it is not. Offsets convert to ranges only after the version
   * check, so they always mean what the engine meant.
   */
  private applyIfCurrent(
    model: monaco.editor.ITextModel,
    version: number,
    edits: HostTextEdit[],
    label: string,
  ): boolean {
    if (
      this.editor.getModel() !== model ||
      model !== this.bridge.hostActiveModel() ||
      model.getVersionId() !== version
    ) {
      this.bridge.trace(`${label}: ${edits.length} edit(s) stale, dropped`);
      return false;
    }

    const operations = edits.map((edit) => ({
      range: monaco.Range.fromPositions(
        model.getPositionAt(edit.start),
        model.getPositionAt(edit.end),
      ),
      text: edit.text,
    }));

    this.applying = true;
    try {
      // On the undo stack without moving the caret: a recase is not a cursor event.
      model.pushEditOperations(null, operations, () => null);
      // Keep candidate.documentVersion synchronized with our own non-user edit so the very next
      // explicit same-line cursor jump is not mistaken for an edit-induced cursor update.
      const pos = this.editor.getPosition();
      if (pos) {
        this.candidate = this.makeCandidate(model, pos);
      }
    } finally {
      this.applying = false;
    }
    return true;
  }

  /** A model switch is a new world: old line numbers name nothing here. */
  private reset(): void {
    this.clearIdleTimer();
    this.pendingIdleLines.clear();
    for (const timer of this.immediateTimers.values()) {
      clearTimeout(timer);
    }
    this.immediateTimers.clear();
    this.composing = false;
    this.pendingBlurEpoch = null;
    this.touched.clear();
    this.settledHeaderVersion.clear();
    const model = this.editor.getModel();
    this.clearLineIndentTracking(model);

    const position = this.editor.getPosition();
    this.candidate = model && position ? this.makeCandidate(model, position) : null;
    if (model) {
      this.captureLandingLineIndents(model);
    }
  }

  private makeCandidate(
    model: monaco.editor.ITextModel,
    position: monaco.Position,
  ): {
    model: monaco.editor.ITextModel;
    position: monaco.Position;
    positions: readonly { lineNumber: number; column: number }[];
    documentVersion: number;
    lines: number[];
  } {
    return {
      model,
      position,
      positions: this.activePositions(position),
      documentVersion: model.getVersionId(),
      lines: this.activeLineNumbers(position),
    };
  }

  private activePositions(
    fallbackPosition: monaco.Position,
  ): { lineNumber: number; column: number }[] {
    const selections = this.editor.getSelections();
    if (selections && selections.length > 0) {
      return selections.map((sel) => ({
        lineNumber: sel.positionLineNumber,
        column: sel.positionColumn,
      }));
    }
    return [{ lineNumber: fallbackPosition.lineNumber, column: fallbackPosition.column }];
  }

  private activeLineNumbers(fallbackPosition: monaco.Position): number[] {
    const selections = this.editor.getSelections();
    const lines = new Set<number>();
    if (selections && selections.length > 0) {
      for (const sel of selections) {
        lines.add(sel.positionLineNumber);
      }
    } else {
      lines.add(fallbackPosition.lineNumber);
    }
    return [...lines].sort((a, b) => a - b);
  }

  private activeSelectionOffsets(model: monaco.editor.ITextModel): OffsetSpan[] {
    const lineCount = model.getLineCount();
    const clampPos = (
      lineNumber: number,
      column: number,
    ): { lineNumber: number; column: number } => {
      const ln = Math.max(1, Math.min(lineNumber, lineCount));
      const col = Math.max(1, Math.min(column, model.getLineMaxColumn(ln)));
      return { lineNumber: ln, column: col };
    };
    const selections = this.editor.getSelections();
    if (selections && selections.length > 0) {
      return selections.map((sel) => {
        const start = model.getOffsetAt(
          clampPos(sel.selectionStartLineNumber, sel.selectionStartColumn),
        );
        const end = model.getOffsetAt(clampPos(sel.positionLineNumber, sel.positionColumn));
        return { start: Math.min(start, end), end: Math.max(start, end) };
      });
    }
    const pos = this.editor.getPosition();
    if (!pos) {
      return [];
    }
    const offset = model.getOffsetAt(clampPos(pos.lineNumber, pos.column));
    return [{ start: offset, end: offset }];
  }

  private clearLineIndentTracking(model: monaco.editor.ITextModel | null = null): void {
    this.autoOutdentModel = model;
    this.lastAutoOutdents.clear();
    this.prevLineIndents.clear();
  }

  private captureLandingLineIndents(model: monaco.editor.ITextModel): void {
    if (this.autoOutdentModel !== model) {
      this.clearLineIndentTracking(model);
    }
    const selections = this.editor.getSelections();
    const activeLines = new Set<number>();
    if (selections && selections.length > 0) {
      for (const sel of selections) {
        activeLines.add(sel.positionLineNumber);
      }
    } else {
      const pos = this.editor.getPosition();
      if (pos) {
        activeLines.add(pos.lineNumber);
      }
    }

    for (const trackedLine of [...this.lastAutoOutdents.keys()]) {
      if (!activeLines.has(trackedLine)) {
        this.lastAutoOutdents.delete(trackedLine);
      }
    }
    for (const trackedLine of [...this.prevLineIndents.keys()]) {
      if (!activeLines.has(trackedLine)) {
        this.prevLineIndents.delete(trackedLine);
      }
    }

    const lineCount = model.getLineCount();
    for (const lineNumber of activeLines) {
      if (lineNumber < 1 || lineNumber > lineCount || this.lastAutoOutdents.has(lineNumber)) {
        continue;
      }
      const lineText = model.getLineContent(lineNumber);
      if (detectAutoOutdentKeyword(lineText)) {
        continue;
      }
      this.prevLineIndents.set(lineNumber, /^[ \t]*/.exec(lineText)?.[0] ?? "");
    }
  }

  private forgetModel(model: monaco.editor.ITextModel): void {
    if (this.editor.getModel() === model) {
      this.clearIdleTimer();
      this.pendingIdleLines.clear();
      for (const timer of this.immediateTimers.values()) {
        clearTimeout(timer);
      }
      this.immediateTimers.clear();
    }
    const prefix = `${model.uri.toString()}\n`;
    for (const key of [...this.touched]) {
      if (key.startsWith(prefix)) {
        this.touched.delete(key);
      }
    }
    for (const key of [...this.settledHeaderVersion.keys()]) {
      if (key.startsWith(prefix)) {
        this.settledHeaderVersion.delete(key);
      }
    }
  }

  private lineKey(model: monaco.editor.ITextModel, line: number): string {
    return `${model.uri.toString()}\n${line}`;
  }
}
