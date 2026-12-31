import * as monacoApi from "monaco-editor/editor/editor.api.js";

import { currentSettings } from "../settings.js";
import type { ActResult, DevSurfaceParts } from "../devsurfaceTypes.js";
import { flag, type ActionMap } from "./shared.js";

/**
 * A keystroke as the page receives one.
 *
 * The chords this product owns are bound on `document` with `capture: true` rather than through
 * monaco's keybinding service, so they are reachable this way and only this way: the shim's
 * `type` route goes through the HOST's keyboard pipeline, which is a different path with a
 * different set of interceptions. Ctrl+W is the case that matters, because it is intercepted on
 * both sides and the two halves have disagreed before.
 */
const LEGACY_KEY_CODES: Readonly<Record<string, number>> = {
  Backspace: 8,
  Tab: 9,
  Enter: 13,
  NumpadEnter: 13,
  Escape: 27,
  Space: 32,
  PageUp: 33,
  PageDown: 34,
  End: 35,
  Home: 36,
  ArrowLeft: 37,
  ArrowUp: 38,
  ArrowRight: 39,
  ArrowDown: 40,
  Insert: 45,
  Delete: 46,
  Semicolon: 186,
  Equal: 187,
  Comma: 188,
  Minus: 189,
  Period: 190,
  Slash: 191,
  Backquote: 192,
  BracketLeft: 219,
  Backslash: 220,
  BracketRight: 221,
  Quote: 222,
};

function inferLegacyKeyCode(code: string): number {
  const direct = LEGACY_KEY_CODES[code];
  if (direct !== undefined) {
    return direct;
  }
  if (/^Key[A-Z]$/.test(code)) {
    return code.charCodeAt(3);
  }
  if (/^Digit[0-9]$/.test(code)) {
    return code.charCodeAt(5);
  }
  const fnMatch = /^F([1-9]|1[0-9]|2[0-4])$/.exec(code);
  if (fnMatch) {
    return 111 + Number(fnMatch[1]);
  }
  return 0;
}

function sendKey(
  args: Record<string, unknown>,
  activeEditor?: () => monacoApi.editor.IStandaloneCodeEditor,
): ActResult {
  const code = String(args.code ?? "");
  if (!code) {
    return { did: false, detail: 'no code given; pass code: "KeyW"' };
  }

  let target: EventTarget;
  if (args.target === "document") {
    target = document;
  } else if (args.target === "editor" && activeEditor) {
    const editor = activeEditor();
    editor.focus();
    target =
      document.activeElement && document.activeElement !== document.body
        ? document.activeElement
        : (editor.getDomNode() ?? document.body);
  } else {
    target = document.activeElement ?? document.body;
  }
  const keyCode =
    typeof args.keyCode === "number" && Number.isFinite(args.keyCode)
      ? args.keyCode
      : inferLegacyKeyCode(code);

  const event = new KeyboardEvent("keydown", {
    code,
    key: String(args.key ?? code.replace(/^Key/, "").toLowerCase()),
    keyCode,
    which: keyCode,
    ctrlKey: flag(args.ctrl, false),
    shiftKey: flag(args.shift, false),
    altKey: flag(args.alt, false),
    metaKey: flag(args.meta, false),
    bubbles: true,
    cancelable: true,
  } as KeyboardEventInit & { keyCode: number; which: number });

  const delivered = target.dispatchEvent(event);
  return {
    did: true,
    detail:
      `${code} sent to ${args.target === "document" ? "document" : args.target === "editor" ? "the active editor" : "the focused element"}` +
      (delivered ? "" : ", and something handled it"),
  };
}

export function createEditorActions(parts: DevSurfaceParts): ActionMap {
  const { workspace } = parts;

  return {
    key: (args) => sendKey(args, () => workspace.activeEditor()),

    /**
     * The code zoom, through the controls a person uses (#201): `how=in|out` clicks the status
     * bar's plus or minus, `how=wheel` turns Ctrl+wheel over the active editor (`notches`, up is
     * positive), `how=menu` clicks the figure and answers the list it opens in `data` - choose
     * from it with chooseMenuItem. No `how` reads: the figure the bar shows, the setting, and
     * the size the active editor is asked to draw at. The keys are editorAction's:
     * xlide.zoomIn, xlide.zoomOut, xlide.zoomReset.
     */
    zoom: (args) => {
      const how = args.how === undefined ? "" : String(args.how);
      const button = (id: string) => document.getElementById(id) as HTMLButtonElement | null;
      const reading = () => ({
        shown: button("status-zoom-level")?.textContent ?? "",
        setting: currentSettings().editorZoom,
        fontSize: workspace.activeEditor().getOption(monacoApi.editor.EditorOption.fontSize),
      });

      if (how === "in" || how === "out") {
        const pressed = button(how === "in" ? "status-zoom-in" : "status-zoom-out");
        if (!pressed || pressed.disabled) {
          return {
            did: false,
            detail: `the ${how} button is ${pressed ? "disabled" : "missing"}`,
            data: reading(),
          };
        }
        pressed.click();
      } else if (how === "wheel") {
        const notches = Math.round(Number(args.notches ?? 1)) || 1;
        const over = workspace.activeEditor().getDomNode()?.querySelector(".view-lines");
        if (!over) {
          return {
            did: false,
            detail: "the active editor has drawn no lines to turn the wheel over",
          };
        }
        for (let i = 0; i < Math.abs(notches); i++) {
          over.dispatchEvent(
            new WheelEvent("wheel", {
              deltaY: notches > 0 ? -100 : 100,
              ctrlKey: true,
              bubbles: true,
              cancelable: true,
            }),
          );
        }
      } else if (how === "menu") {
        const level = button("status-zoom-level");
        if (!level) {
          return { did: false, detail: "the status bar has no zoom figure" };
        }
        level.click();
        const rows = [...document.querySelectorAll<HTMLElement>(".menu-dropdown .menu-item")].map(
          (row) => ({
            label: row.querySelector(".menu-caption")?.textContent ?? "",
            checked: row.getAttribute("aria-checked") === "true",
          }),
        );
        return {
          did: rows.length > 0,
          detail: `${rows.length} levels listed`,
          data: { ...reading(), rows },
        };
      } else if (how !== "") {
        return { did: false, detail: "zoom takes how=in|out|wheel|menu, or nothing to read" };
      }

      const now = reading();
      return { did: true, detail: `the code is at ${now.shown}`, data: now };
    },

    focusEditor: () => {
      workspace.activeEditor().focus();
      return { did: true, detail: "the active editor has focus" };
    },

    /**
     * Scrolls a line into view, which is what a developer does before answering "what colour
     * is that word".
     *
     * Monaco renders spans only for the lines in the viewport, so `ui?line=` can only report a
     * colour for a line that is on screen - and how many lines that is depends on how tall the
     * editor happens to be, which depends on which docks are open. A suite that reads line 22
     * of a twenty-line module was reading nothing at all with every pane open (#17), and said
     * so in the language of the analysis rather than of the viewport.
     *
     * Rendered synchronously on the way out, so the read that follows sees the revealed line
     * rather than the frame before it: this is the alternative to a sleep, not a companion to
     * one. The visible range comes back because that is the observation that proves it worked.
     */
    reveal: (args) => {
      const line = Number(args.line ?? 0);
      const editor = workspace.activeEditor();
      const lineCount = editor.getModel()?.getLineCount() ?? 0;
      if (!Number.isInteger(line) || line < 1 || line > lineCount) {
        return { did: false, detail: `line ${args.line} is not one of this model's ${lineCount}` };
      }

      editor.revealLineInCenterIfOutsideViewport(line);
      editor.render(true);
      const visible = editor.getVisibleRanges()[0];
      return {
        did: true,
        detail: visible
          ? `line ${line} is on screen; lines ${visible.startLineNumber}-${visible.endLineNumber} are`
          : `line ${line} revealed, but nothing is on screen: the editor has no room`,
        data: visible
          ? { firstVisible: visible.startLineNumber, lastVisible: visible.endLineNumber }
          : null,
      };
    },

    /**
     * Find and replace, driven the way the box is.
     *
     * `find` types the query and fires the input event the widget listens for, rather than
     * setting the value and hoping: an input whose value is assigned in script raises no event
     * and the widget would never search. That is the same class of miss as clicking a control
     * that arms on pointerdown.
     */
    search: (args) => {
      const shut = flag(args.close, false);
      if (shut) {
        parts.search.close();
        return { did: true, detail: "the find box is closed" };
      }

      const query = args.query === undefined ? null : String(args.query);
      if (query === null) {
        parts.search.open({
          ...(args.scope ? { scope: String(args.scope) } : {}),
          ...(args.withReplace !== undefined ? { withReplace: flag(args.withReplace, false) } : {}),
          ...(args.autoScope !== undefined ? { autoScope: flag(args.autoScope, false) } : {}),
        });
        return { did: true, detail: "the find box is open" };
      }

      parts.search.find(query, {
        ...(args.scope ? { scope: String(args.scope) } : {}),
        ...(args.withReplace !== undefined ? { withReplace: flag(args.withReplace, false) } : {}),
        matchCase: flag(args.matchCase, false),
        wholeWord: flag(args.wholeWord, false),
        regex: flag(args.regex, false),
        codeOnly: flag(args.codeOnly, false),
        preserveCase: flag(args.preserveCase, false),
      });

      // TYPING IS NOT SEARCHING outside local scopes ("selection", "procedure", "module").
      // `find` raises an `input` event; its handler searches immediately for local scopes and
      // waits for `run` ("findAll" / "replaceAll") under "project" and "all".
      if (args.replacement !== undefined) {
        parts.search.setReplacement(String(args.replacement));
      }

      const run = args.run === undefined ? null : String(args.run).toLowerCase();
      if (run === null) {
        return { did: true, detail: `typed ${JSON.stringify(query)}; nothing was run` };
      }

      const press: Record<string, () => void> = {
        find: () => parts.search.runFindAll(),
        findall: () => parts.search.runFindAll(),
        next: () => parts.search.goToNextMatch(),
        previous: () => parts.search.goToPreviousMatch(),
        replace: () => parts.search.runReplaceCurrent(),
        replaceall: () => parts.search.runReplaceAll(),
        selectall: () => {
          parts.search.selectAllMatches();
        },
      };

      const pressed = press[run];
      if (!pressed) {
        return {
          did: false,
          detail: `run must be findAll, next, previous, replace, replaceAll or selectAll; got ${run}`,
        };
      }

      pressed();
      return { did: true, detail: `${run} for ${JSON.stringify(query)}` };
    },

    /**
     * A SELECTION, which is state the door could not set until Extract Method needed it.
     *
     * `{startLine, endLine}` selects those whole lines; `{clear: 1}` puts the caret back with
     * nothing selected. `caret` moves the caret and selects nothing, and every other way of
     * making a selection - dragging, Shift+arrow - is a gesture no request can perform, so a
     * check about anything that depends on there BEING a selection had no way to set one up.
     */
    select: (args) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      if (!model) {
        return { did: false, detail: "nothing is open" };
      }

      if (args.clear !== undefined) {
        const at =
          args.line !== undefined
            ? new monacoApi.Position(
                Math.min(Math.max(1, Math.trunc(Number(args.line)) || 1), model.getLineCount()),
                Math.max(1, Math.trunc(Number(args.column ?? 1)) || 1),
              )
            : (editor.getPosition() ?? new monacoApi.Position(1, 1));
        editor.setSelection(
          new monacoApi.Range(at.lineNumber, at.column, at.lineNumber, at.column),
        );
        editor.focus();
        return { did: true, detail: `nothing selected, caret at ${at.lineNumber}:${at.column}` };
      }

      if (Array.isArray(args.ranges) && args.ranges.length > 0) {
        const maxLine = model.getLineCount();
        const selections = args.ranges.map((item) => {
          const r = item as Record<string, unknown>;
          const sLine = Math.min(Math.max(1, Math.trunc(Number(r.startLine ?? 1)) || 1), maxLine);
          const eLine = Math.min(
            Math.max(sLine, Math.trunc(Number(r.endLine ?? sLine)) || sLine),
            maxLine,
          );
          const sCol = Math.min(
            Math.max(1, Math.trunc(Number(r.startColumn ?? 1)) || 1),
            model.getLineMaxColumn(sLine),
          );
          const eCol = Math.min(
            Math.max(
              1,
              Math.trunc(Number(r.endColumn ?? model.getLineMaxColumn(eLine))) ||
                model.getLineMaxColumn(eLine),
            ),
            model.getLineMaxColumn(eLine),
          );
          return new monacoApi.Selection(sLine, sCol, eLine, eCol);
        });
        editor.setSelections(selections);
        editor.focus();
        return { did: true, detail: `${selections.length} selection(s) set` };
      }

      const startLine = Number(args.startLine ?? 0);
      const endLine = Number(args.endLine ?? startLine);
      const lines = model.getLineCount();
      if (
        !Number.isInteger(startLine) ||
        startLine < 1 ||
        startLine > lines ||
        !Number.isInteger(endLine) ||
        endLine < startLine ||
        endLine > lines
      ) {
        return {
          did: false,
          detail: `${args.startLine}-${args.endLine} is not a range of this model's ${lines} line(s)`,
        };
      }

      // COLUMNS WHEN GIVEN, whole lines when not. Extract Variable's real case is part of one
      // line - an expression inside a statement - and the lightbulb now asks the engine whether a
      // selection is one before offering the entry, so a whole-line selection is correctly refused
      // and the door needed a way to make the other kind.
      const startColumn = args.startColumn === undefined ? 1 : Number(args.startColumn);
      const endColumn =
        args.endColumn === undefined ? model.getLineMaxColumn(endLine) : Number(args.endColumn);
      if (
        !Number.isInteger(startColumn) ||
        startColumn < 1 ||
        startColumn > model.getLineMaxColumn(startLine) ||
        !Number.isInteger(endColumn) ||
        endColumn < 1 ||
        endColumn > model.getLineMaxColumn(endLine) ||
        (startLine === endLine && endColumn < startColumn)
      ) {
        return {
          did: false,
          detail: `${args.startColumn}-${args.endColumn} are not columns of lines ${startLine}-${endLine}`,
        };
      }

      editor.setSelection(new monacoApi.Range(startLine, startColumn, endLine, endColumn));
      editor.focus();
      return {
        did: true,
        detail:
          args.startColumn === undefined && args.endColumn === undefined
            ? `lines ${startLine}-${endLine} selected`
            : `${startLine}:${startColumn}-${endLine}:${endColumn} selected`,
      };
    },

    /**
     * Undo and redo, the two most state-affecting keys a developer presses and the two that had
     * no way of being driven.
     *
     * `undoRename` existed, and only undoes a rename. Everything else a probe did to a module
     * could be made and never taken back the way a person takes it back, so the one operation
     * most likely to leave the project, the surface and the analyzer holding three different
     * texts was the one operation no check ever performed.
     *
     * UNDO THROUGH `xlide.undo`, WHICH IS WHAT THE KEY RUNS. Monaco's own undo is built in rather
     * than registered, so `getAction("undo")` finds nothing and redo still has to be triggered by
     * name - but undo is this surface's own action now, because it decides between monaco's undo
     * and the host's whole-project reversal of a rename. Triggering the built-in here would drive
     * a path Ctrl+Z no longer takes, and a probe would be proving the wrong one.
     */
    undo: (args) => {
      const editor = workspace.activeEditor();
      const id = args.redo === undefined ? "undo" : flag(args.redo, false) ? "redo" : "undo";
      const times = Math.max(1, Math.min(64, Number(args.times ?? 1) || 1));

      editor.focus();
      for (let step = 0; step < times; step += 1) {
        if (id === "undo") {
          void editor.getAction("xlide.undo")?.run();
        } else {
          editor.trigger("xlide", id, null);
        }
      }

      const at = editor.getPosition();
      return {
        did: true,
        detail: `${id} ×${times}, caret at ${at?.lineNumber}:${at?.column}`,
        data: { line: at?.lineNumber ?? null, column: at?.column ?? null },
      };
    },

    /**
     * Presses a key, as the keyboard would.
     *
     * THE GAP THIS CLOSES. `type` inserts a string, and inserting one is not the same as typing
     * it: Monaco applies its enter rules to a newline TYPED as a single character and not to one
     * that arrives inside a longer string. So every behaviour that hangs off Enter - auto-indent,
     * smart Enter's block layout, comment continuation, comment-spacing mirroring - could not be
     * driven from here at all, and the settings that govern them had no live test. A fix to the
     * indentation rules on 2026-08-09 had to ship reasoned rather than measured for exactly this.
     *
     * `backspace` below is the same idea, added when it was needed and never generalised. It stays
     * because probes name it, and it now goes through here.
     *
     * NOT `key`, WHICH IS A DIFFERENT THING and the reason this is named apart. `key` dispatches a
     * synthetic KeyboardEvent at the document to exercise the chords this product binds there,
     * Ctrl+W above all. Monaco does not act on synthesised events, so `key` cannot type, and this
     * cannot test a chord. Two capabilities, two names, rather than one name that does half of
     * each depending on the argument.
     *
     *   act("press", { key: "Enter" })
     *   act("press", { key: "Tab", times: 2 })
     *
     * Answers the caret and the line it ended on, which is what a caller is checking.
     */
    press: (args) => {
      const editor = workspace.activeEditor();
      const times = Math.max(1, Math.min(64, Number(args.times ?? 1) || 1));
      const wanted = String(args.key ?? "");

      // A newline TYPED, one character at a time, which is what makes the enter rules run. The
      // others are editor commands, because that is how the keybindings reach them.
      const press: Record<string, () => void> = {
        Enter: () => editor.trigger("keyboard", "type", { text: "\n" }),
        Tab: () => editor.trigger("keyboard", "tab", null),
        Backspace: () => editor.trigger("keyboard", "deleteLeft", null),
        Delete: () => editor.trigger("keyboard", "deleteRight", null),
        Escape: () => editor.trigger("keyboard", "cancelSelection", null),
      };

      const stroke = press[wanted];
      if (stroke === undefined) {
        return {
          did: false,
          detail: `no key '${wanted}'; this drives ${Object.keys(press).join(", ")}`,
          data: null,
        };
      }

      editor.focus();
      for (let at = 0; at < times; at += 1) {
        stroke();
      }

      const at = editor.getPosition();
      return {
        did: true,
        detail: `${wanted} ×${times}, caret at ${at?.lineNumber}:${at?.column}`,
        data: {
          line: at?.lineNumber ?? null,
          column: at?.column ?? null,
          text: at ? (editor.getModel()?.getLineContent(at.lineNumber) ?? null) : null,
        },
      };
    },

    /**
     * Types text into the page's editor, without the host seeing it first.
     *
     * `type` on the shim goes through the HOST's keyboard pipeline, and the host normalises what
     * it takes: it respells keywords canonically as they arrive. So text written or typed through
     * the door is already canonical by the time the page has it, and any page behaviour that acts
     * on non-canonical text cannot be reached from outside at all. `formatCanonicalKeywords` is
     * exactly that: a setting whose whole job is respelling keywords, which could not be observed
     * because nothing could hand the page a keyword spelled the other way (2026-08-09).
     *
     * The caret goes where the text ends, as typing does. Multi-line text is inserted rather than
     * typed line by line, so this does NOT run the enter rules: `press` is for that, and the two
     * are separate for the same reason `press` and `key` are.
     */
    insert: (args) => {
      const editor = workspace.activeEditor();
      const text = String(args.text ?? "");
      if (text.length === 0) {
        return { did: false, detail: 'no text given; pass text: "..."', data: null };
      }

      editor.focus();
      editor.trigger("keyboard", "type", { text });

      const at = editor.getPosition();
      return {
        did: true,
        detail: `inserted ${text.length} character(s), caret at ${at?.lineNumber}:${at?.column}`,
        data: {
          line: at?.lineNumber ?? null,
          column: at?.column ?? null,
          text: at ? (editor.getModel()?.getLineContent(at.lineNumber) ?? null) : null,
        },
      };
    },

    /**
     * Backspace, THE KEY - not the editor's deleteLeft command underneath it.
     *
     * Smart Backspace is bound to the key with a when-clause and no command id, which is the
     * only way to rebind a key here without taking it away from every other editor on the page.
     * Nothing can invoke it by name, so driving `deleteLeft` reached the stock command and the
     * product's own rules - the continued comment's marker, a blank line's indent - were
     * untestable from outside, while the checks that used this action read as if they covered
     * them (found 2026-08-21, adding the blank-line rule).
     *
     * A synthesised keydown on the editor's textarea DOES reach the keybinding service, which
     * is where a keybinding lives; it is only the typing path that ignores synthetic events,
     * because that arrives as input rather than as a key. When a rule declines, its handler
     * falls through to deleteLeft, so this stays exactly as useful for the ordinary cases.
     */
    backspace: (args) => {
      const editor = workspace.activeEditor();
      const times = Math.max(1, Math.min(64, Number(args.times ?? 1) || 1));

      editor.focus();
      const area = editor.getDomNode()?.querySelector("textarea");
      for (let press = 0; press < times; press += 1) {
        if (area) {
          area.dispatchEvent(
            new KeyboardEvent("keydown", {
              key: "Backspace",
              code: "Backspace",
              keyCode: 8,
              which: 8,
              bubbles: true,
              cancelable: true,
            }),
          );
        } else {
          editor.trigger("keyboard", "deleteLeft", null);
        }
      }

      const at = editor.getPosition();
      return {
        did: true,
        detail: `Backspace ×${times}, caret at ${at?.lineNumber}:${at?.column}`,
        data: {
          line: at?.lineNumber ?? null,
          column: at?.column ?? null,
          text: at ? (editor.getModel()?.getLineContent(at.lineNumber) ?? null) : null,
        },
      };
    },

    /**
     * Format Module, or Format Selection: the editor's own formatting actions.
     *
     * The third consumer of the indent settings, after typing and smart Enter, and the one where
     * a disagreement is most visible: formatting rewrites the whole module at once.
     */
    format: (args) => {
      const whole = !flag(args.selection, false);
      const id = whole ? "editor.action.formatDocument" : "editor.action.formatSelection";
      const found = workspace.activeEditor().getAction(id);

      if (!found) {
        return { did: false, detail: `${id} is not registered on this editor` };
      }

      // Awaited: formatting replaces the whole model, and a caller reading the text straight
      // after an un-awaited run reads what was there before.
      return found.run().then(() => ({ did: true, detail: `ran ${id}` }));
    },

    /**
     * A bookmark on the caret's line, or a hop between them: the editor's own actions.
     *
     * The argument is `which`, NOT `do`. The route uses `do` to pick the action, so an action
     * that also took `do` had its own value overwrite the selector: `act("bookmark", {do:
     * "toggle"})` became `do=bookmark&do=toggle` and the door answered "unknown action toggle".
     * The client refuses a `do` argument now, so the collision cannot be made silently again.
     */
    bookmark: (args) => {
      const which = String(args.which ?? "toggle").toLowerCase();
      const action = {
        toggle: "xlide.bookmark.toggle",
        next: "xlide.bookmark.next",
        previous: "xlide.bookmark.previous",
        clear: "xlide.bookmark.clearAll",
      }[which];

      if (!action) {
        return {
          did: false,
          detail: `which must be toggle, next, previous or clear; got ${which}`,
        };
      }

      const editor = workspace.activeEditor();
      const found = editor.getAction(action);
      if (!found) {
        return { did: false, detail: `${action} is not registered on this editor` };
      }

      void found.run();
      return { did: true, detail: `ran ${action}` };
    },

    /**
     * Blame on the module on screen: `which` is toggle, on or off. `ui.blame` reads it back.
     * The editor's own action is what toggles; on and off press it only when the layer is not
     * already there, so the act is idempotent where the action is not.
     */
    blame: (args) => {
      const which = String(args.which ?? "toggle").toLowerCase();
      if (which !== "toggle" && which !== "on" && which !== "off") {
        return { did: false, detail: `which must be toggle, on or off; got ${which}` };
      }

      const editor = workspace.activeEditor();
      const model = editor.getModel();
      if (!model) {
        return { did: false, detail: "no module is on screen to blame" };
      }

      const found = editor.getAction("xlide.blame.toggle");
      if (!found) {
        return { did: false, detail: "xlide.blame.toggle is not registered on this editor" };
      }

      const was = parts.blame.blameOn(model).on;
      if ((which === "on" && was) || (which === "off" && !was)) {
        return { did: true, detail: `blame was already ${which}` };
      }

      return Promise.resolve(found.run()).then(() => {
        // A layer that went on and is off again answered the host's refusal in between: the
        // action ran, and the words say why nothing is painted. Only a layer that never moved
        // at all is a model that is nobody's document.
        const after = parts.blame.blameOn(model);
        if (after.on === was) {
          return after.refused
            ? { did: true, detail: `blame ran and the host refused it: ${after.refused}` }
            : {
                did: false,
                detail: "the toggle ran but the layer did not move; the model is nobody's document",
              };
        }

        return { did: true, detail: `blame ${after.on ? "on" : "off"}` };
      });
    },

    /**
     * Any editor action, by the id it is registered under.
     *
     * The actions this product adds are the run() bodies of `editor.addAction` calls, and several
     * of them are reachable ONLY from a context menu or a key: Undo Rename is one, and the door
     * covered it by calling the shim's undo directly, which proves the operation is reversible and
     * not that the menu item works. Anything registered can be driven from here, so a feature
     * whose only surface is an action does not need a route of its own to be tested.
     *
     * Awaited when the action answers a promise, for the reason `format` gives: a caller reading
     * the text straight after an un-awaited run reads what was there before.
     *
     * Not every command is an action. Undo and redo are registered as commands, so `getAction`
     * finds nothing for them - see the note above `undo` for why, and use that action instead.
     */
    editorAction: (args) => {
      const id = String(args.id ?? "").trim();
      if (!id) {
        return { did: false, detail: "editorAction needs an id" };
      }

      const found = workspace.activeEditor().getAction(id);
      if (!found) {
        return { did: false, detail: `${id} is not registered on this editor` };
      }

      // SAID HONESTLY. Monaco's run() silently resolves without executing when the action's
      // precondition is false, so "ran" here used to be a claim this probe could not check -
      // and it reported success for an action that never ran (2026-08-27, the suppression
      // menu items behind their finding-at-cursor key).
      if (!found.isSupported()) {
        return { did: false, detail: `${id} is not available here (its precondition is false)` };
      }

      return Promise.resolve(found.run()).then(() => ({ did: true, detail: `ran ${id}` }));
    },
  };
}
