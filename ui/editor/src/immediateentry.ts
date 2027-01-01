/**
 * The Immediate pane's entry line: a one-line instance of the code editor (#97).
 *
 * It was a plain text box, so everything had to be typed out in full while the native editor's
 * own Immediate window offers the same member lists, quick info and parameter info its code
 * window does. As an editor on the VBA language it gets the colouring and every provider the
 * code window has; the providers recognise this model by its URI scheme and ask the host to
 * answer in the scope the line will run in - the stopped procedure in break mode, the module on
 * screen otherwise.
 *
 * Enter runs the line and Up and Down walk the history, unless the completion list is open,
 * when they belong to the list the way they do in the code window. The line stays one line: a
 * newline pasted in becomes a space.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import "monaco-editor/features/placeholderText/register.js";
import "./i18nCatalog.js";
import { isLineContinuationCursor } from "./completiongate.js";
import { editorHoverOptions } from "./hoverPopup.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import {
  currentSettings,
  editorFontFamilyCss,
  onSettingsApplied,
  toolPaneFontPixels,
} from "./settings.js";
import { VBA_LANGUAGE_ID } from "./vba.js";

/** The scheme the providers recognise the entry line by. */
export const IMMEDIATE_SCHEME = "xlide-immediate";

export const isImmediateModel = (model: monaco.editor.ITextModel): boolean =>
  model.uri.scheme === IMMEDIATE_SCHEME;

export class ImmediateEntry {
  readonly editor: monaco.editor.IStandaloneCodeEditor;
  private readonly model: monaco.editor.ITextModel;
  private readonly history: string[] = [];
  private historyIndex = 0;

  constructor(
    host: HTMLElement,
    private readonly onSubmit: (text: string) => void,
    private readonly onClear?: () => void,
    private readonly onEscapeEmpty?: () => void,
    private readonly onToggleFocus?: () => void,
  ) {
    this.model = monaco.editor.createModel(
      "",
      VBA_LANGUAGE_ID,
      monaco.Uri.parse(`${IMMEDIATE_SCHEME}:/line`),
    );
    this.editor = monaco.editor.create(host, {
      model: this.model,
      automaticLayout: true,
      lineNumbers: "off",
      glyphMargin: false,
      folding: false,
      lineDecorationsWidth: 0,
      lineNumbersMinChars: 0,
      minimap: { enabled: false },
      scrollbar: { vertical: "hidden", horizontal: "hidden", alwaysConsumeMouseWheel: false },
      overviewRulerLanes: 0,
      hideCursorInOverviewRuler: true,
      overviewRulerBorder: false,
      renderLineHighlight: "none",
      scrollBeyondLastLine: false,
      wordWrap: "off",
      contextmenu: false,
      links: false,
      occurrencesHighlight: "off",
      selectionHighlight: false,
      renderWhitespace: "none",
      fontFamily: editorFontFamilyCss(currentSettings()),
      fontSize: toolPaneFontPixels(currentSettings()),
      lineHeight: Math.round(toolPaneFontPixels(currentSettings()) * 1.5),
      padding: { top: 2, bottom: 2 },
      // The lists and tips are taller than the line; drawn fixed they can leave its box.
      fixedOverflowWidgets: true,
      hover: editorHoverOptions(currentSettings().hoverPopup, "design"),
      suggest: { showStatusBar: false },
      wordBasedSuggestions: "off",
      quickSuggestions: { other: true, comments: false, strings: false },
      ariaLabel: uiT("ui.vbide.shell.immediateInputAria"),
      placeholder: "? 1 + 1",
    });
    onDidChangeUiLanguage(() => {
      this.editor.updateOptions({ ariaLabel: uiT("ui.vbide.shell.immediateInputAria") });
    });
    onSettingsApplied((next) => {
      const fontSize = toolPaneFontPixels(next);
      this.editor.updateOptions({
        fontFamily: editorFontFamilyCss(next),
        fontSize,
        lineHeight: Math.round(fontSize * 1.5),
      });
    });

    // ONE LINE. A newline typed or pasted becomes a space: the native window runs one line per
    // Enter, and a line broken in two would be two statements the developer never typed.
    let pendingSingleLine = false;
    this.model.onDidChangeContent((event) => {
      if (!this.programmaticEdit) {
        this.historyIndex = this.history.length;
        const typedUnderscoreContinuation = event.changes.some((change) => {
          if (!change.text.endsWith("_") || /[\r\n]/.test(change.text)) {
            return false;
          }
          const lineNumber = change.range.startLineNumber;
          if (lineNumber < 1 || lineNumber > this.model.getLineCount()) {
            return false;
          }
          const col = change.range.startColumn + change.text.length;
          const linePrefix = this.model.getLineContent(lineNumber).slice(0, col - 1);
          return isLineContinuationCursor(linePrefix);
        });
        if (typedUnderscoreContinuation) {
          this.editor.trigger("xlide", "hideSuggestWidget", null);
          queueMicrotask(() => {
            if (this.model.isDisposed()) {
              return;
            }
            const pos = this.editor.getPosition();
            if (!pos) {
              return;
            }
            const currentPrefix = this.model
              .getLineContent(pos.lineNumber)
              .slice(0, pos.column - 1);
            if (isLineContinuationCursor(currentPrefix)) {
              this.editor.trigger("xlide", "hideSuggestWidget", null);
            }
          });
        }
      }
      if (this.model.getLineCount() > 1 && !pendingSingleLine) {
        pendingSingleLine = true;
        queueMicrotask(() => {
          pendingSingleLine = false;
          if (this.model.isDisposed() || this.model.getLineCount() <= 1) {
            return;
          }
          const edits: monaco.editor.IIdentifiedSingleEditOperation[] = [];
          for (let line = 1; line < this.model.getLineCount(); line++) {
            const endCol = this.model.getLineMaxColumn(line);
            edits.push({
              range: new monaco.Range(line, endCol, line + 1, 1),
              text: " ",
            });
          }
          this.programmaticEdit = true;
          try {
            this.editor.executeEdits("immediate-single-line", edits);
          } finally {
            this.programmaticEdit = false;
          }
        });
      }
    });

    // ONLY ON THIS LINE. Monaco's addCommand registers with the keybinding service every editor on
    // the page shares, and its `when` is the only thing that keeps a binding to one editor. A
    // when of the suggest list alone held in the code editor too, so Enter, Up and Down ran this
    // line's commands there and stopped making lines and moving the caret (#103). A context key
    // set on this editor is true only while the focus is inside it.
    this.editor.createContextKey("xlideImmediateEntry", true);
    const here = "xlideImmediateEntry && editorTextFocus";
    const listClosed = `${here} && !suggestWidgetVisible && !parameterHintsVisible`;
    this.editor.addCommand(
      monaco.KeyCode.Enter,
      () => this.submit(),
      `${here} && !suggestWidgetVisible`,
    );
    this.editor.addCommand(monaco.KeyCode.UpArrow, () => this.walk(-1), listClosed);
    this.editor.addCommand(monaco.KeyCode.DownArrow, () => this.walk(1), listClosed);
    this.editor.addCommand(
      monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyK,
      () => {
        this.onClear?.();
      },
      here,
    );
    this.editor.addCommand(
      monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyG,
      () => {
        this.onToggleFocus?.();
      },
      here,
    );
    this.editor.addCommand(
      monaco.KeyCode.Escape,
      () => {
        if (this.model.getValue().length === 0) {
          this.onEscapeEmpty?.();
          return;
        }
        this.draft = "";
        this.historyIndex = this.history.length;
        this.programmaticEdit = true;
        try {
          this.model.setValue("");
        } finally {
          this.programmaticEdit = false;
        }
      },
      listClosed,
    );
  }

  private draft = "";
  private programmaticEdit = false;

  /** The line as typed. */
  get value(): string {
    return this.model.getValue();
  }

  /** Puts text on the line with the caret at its end. */
  setValue(text: string): void {
    this.programmaticEdit = true;
    try {
      this.model.setValue(text.replace(/\r?\n|\r/g, " "));
      this.editor.setPosition({ lineNumber: 1, column: this.model.getLineMaxColumn(1) });
    } finally {
      this.programmaticEdit = false;
    }
  }

  focus(): void {
    this.editor.focus();
  }

  hasFocus(): boolean {
    return this.editor.hasTextFocus();
  }

  /** The placeholder the host's own idiom suggests. */
  setPlaceholder(text: string): void {
    this.editor.updateOptions({ placeholder: text });
  }

  /** Runs the line, as Enter does. */
  submit(): void {
    const text = this.model.getValue().trim();
    if (text.length === 0) {
      return;
    }

    if (this.history.at(-1) !== text) {
      this.history.push(text);
      if (this.history.length > 500) {
        this.history.splice(0, this.history.length - 500);
      }
    }
    this.historyIndex = this.history.length;
    this.draft = "";
    this.programmaticEdit = true;
    try {
      this.model.setValue("");
    } finally {
      this.programmaticEdit = false;
    }
    this.onSubmit(text);
  }

  /** The last few lines are usually variations on each other, so they are worth walking. */
  private walk(step: number): void {
    if (this.history.length === 0) {
      return;
    }
    if (this.historyIndex === this.history.length && step > 0) {
      return;
    }

    if (this.historyIndex === this.history.length && step < 0) {
      this.draft = this.model.getValue();
    }
    this.historyIndex = Math.min(this.history.length, Math.max(0, this.historyIndex + step));
    this.setValue(
      this.historyIndex === this.history.length
        ? this.draft
        : (this.history[this.historyIndex] ?? ""),
    );
  }
}
