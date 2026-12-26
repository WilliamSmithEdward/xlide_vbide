/*
 * Keyboard shortcuts catalog, custom hotkey matching, and the dedicated Keyboard Shortcuts modal
 * (#477, #474). Consolidates every shortcut reference previously housed in the About dialog,
 * adds multi-cursor editing reference entries, and lets developers bind custom hotkeys to
 * editor and toolbar commands persisted in `settings.json` (`editor.keybindings`).
 */

import "./i18nCatalog.js";
import { compareLocaleStrings, isImeComposing, uiT } from "./i18n.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import {
  parseJsonSafe,
  readUiPreference,
  watchUiPreference,
  writeUiPreference,
} from "./preferences.js";
import { currentSettings, onSettingsApplied } from "./settings.js";
import { sf } from "./sf.js";

export type HotkeyCategory = "editing" | "navigation" | "debug" | "intellisense" | "panels";
export type HotkeysTab = "quick" | HotkeyCategory | "all" | "customized";

export interface HotkeyEntry {
  /** Stable command identifier matching toolbar/editor actions, or a reference-only id. */
  id: string;
  /** Category for grouping and filtering in the Keyboard Shortcuts modal. */
  category: HotkeyCategory;
  /** Default shortcut string (empty string when unbound by default). */
  defaultKeys: string;
  /** English fallback label when `labelKey` is omitted. */
  label: string;
  /** Optional i18n catalog key for localized display. */
  labelKey?: string;
  /** False for pointer gestures or multi-chord reference entries (e.g. Alt+Click, Shift+Alt+Drag). */
  editable: boolean;
}

const KEY_CODE_ALIASES: Readonly<Record<string, string>> = {
  ArrowUp: "Up",
  ArrowDown: "Down",
  ArrowLeft: "Left",
  ArrowRight: "Right",
  Escape: "Esc",
  Space: "Space",
  " ": "Space",
  Enter: "Enter",
  NumpadEnter: "Enter",
  Tab: "Tab",
  Backspace: "Backspace",
  Delete: "Delete",
  Insert: "Insert",
  Home: "Home",
  End: "End",
  PageUp: "PageUp",
  PageDown: "PageDown",
  Slash: "/",
  Period: ".",
  Comma: ",",
  Semicolon: ";",
  Quote: "'",
  BracketLeft: "[",
  BracketRight: "]",
  Backslash: "\\",
  Minus: "-",
  Equal: "=",
  Backquote: "`",
  NumpadAdd: "+",
  NumpadSubtract: "-",
  NumpadMultiply: "*",
  NumpadDivide: "/",
};

const MODIFIER_KEYS = new Set([
  "Control",
  "Shift",
  "Alt",
  "AltGraph",
  "Meta",
  "Dead",
  "Process",
  "ControlLeft",
  "ControlRight",
  "ShiftLeft",
  "ShiftRight",
  "AltLeft",
  "AltRight",
  "MetaLeft",
  "MetaRight",
]);

function normalizeKeyToken(token: string): string {
  const trimmed = token.trim();
  if (trimmed.length === 0) {
    return "";
  }
  const lower = trimmed.toLowerCase();
  if (lower === "ctrl" || lower === "control" || lower === "cmd" || lower === "ctrlcmd") {
    return "Ctrl";
  }
  if (lower === "shift") {
    return "Shift";
  }
  if (lower === "alt" || lower === "option") {
    return "Alt";
  }
  if (/^f([1-9]|1[0-9]|2[0-4])$/i.test(trimmed)) {
    return trimmed.toUpperCase();
  }
  if (/^[a-z0-9]$/i.test(trimmed)) {
    return trimmed.toUpperCase();
  }
  const alias = Object.entries(KEY_CODE_ALIASES).find(
    ([code, mapped]) => code.toLowerCase() === lower || mapped.toLowerCase() === lower,
  );
  if (alias) {
    return alias[1];
  }
  return trimmed;
}

/**
 * Canonicalizes a keyboard shortcut string to `Ctrl+Shift+Alt+<Key>` order.
 * Returns `""` for empty or modifier-only inputs.
 */
export function normalizeHotkey(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    return "";
  }

  // Handle literal "+" key at the end (e.g. "Ctrl++" or "Ctrl+Shift++").
  const parts: string[] = [];
  let current = "";
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i]!;
    if (ch === "+" && current.trim().length > 0) {
      parts.push(current.trim());
      current = "";
    } else {
      current += ch;
    }
  }
  if (current.trim().length > 0) {
    parts.push(current.trim());
  }

  let ctrl = false;
  let shift = false;
  let alt = false;
  let key = "";

  for (const part of parts) {
    const normalized = normalizeKeyToken(part);
    if (normalized === "Ctrl") {
      ctrl = true;
    } else if (normalized === "Shift") {
      shift = true;
    } else if (normalized === "Alt") {
      alt = true;
    } else if (normalized.length > 0) {
      key = normalized;
    }
  }

  if (key.length === 0) {
    return "";
  }

  const out: string[] = [];
  if (ctrl) out.push("Ctrl");
  if (shift) out.push("Shift");
  if (alt) out.push("Alt");
  out.push(key);
  return out.join("+");
}

/**
 * True when a keyboard event represents AltGr on European Windows keyboards, which sets both
 * `ctrlKey` and `altKey` while typing symbols such as `}`, `{`, `[`, `]`, `@`, `€`, or `ł`.
 */
export function isAltGraphEvent(
  event: Pick<KeyboardEvent, "ctrlKey" | "altKey"> & {
    getModifierState?: (key: string) => boolean;
  },
): boolean {
  return Boolean(event.getModifierState?.("AltGraph"));
}

/**
 * Resolves a layout-aware shortcut key token from a live `KeyboardEvent`.
 * Prefers ASCII Latin `event.key` so AZERTY/QWERTZ/Dvorak layouts keep `Ctrl+Z`, `Ctrl+W`,
 * `Ctrl+A`, etc. on the labeled key, and falls back to physical `event.code` for non-Latin
 * layouts (Cyrillic, Arabic, Hebrew, CJK) or code-only synthetic events.
 */
export function shortcutKeyFromEvent(event: Pick<KeyboardEvent, "key" | "code">): string {
  const rawKey = event.key ?? "";
  const rawCode = event.code ?? "";
  if (MODIFIER_KEYS.has(rawKey) || MODIFIER_KEYS.has(rawCode)) {
    return "";
  }
  if (/^[a-zA-Z]$/.test(rawKey)) {
    return rawKey.toUpperCase();
  }
  if (/^[0-9]$/.test(rawKey)) {
    return rawKey;
  }
  if (/^F([1-9]|1[0-9]|2[0-4])$/.test(rawCode)) {
    return rawCode;
  }
  if (/^F([1-9]|1[0-9]|2[0-4])$/i.test(rawKey)) {
    return rawKey.toUpperCase();
  }
  if (rawKey in KEY_CODE_ALIASES) {
    return KEY_CODE_ALIASES[rawKey]!;
  }
  if (rawKey.length === 1 && rawKey >= "!" && rawKey <= "~") {
    return rawKey.toUpperCase();
  }
  if (/^Key([A-Z])$/.test(rawCode)) {
    return rawCode.slice(3);
  }
  if (/^Digit([0-9])$/.test(rawCode)) {
    return rawCode.slice(5);
  }
  if (rawCode in KEY_CODE_ALIASES) {
    return KEY_CODE_ALIASES[rawCode]!;
  }
  return "";
}

/**
 * Captures a canonical shortcut string from a live `KeyboardEvent`.
 * Returns `null` for bare modifiers, AltGr character input, or unmodified printable keys.
 */
export function hotkeyFromKeyboardEvent(event: KeyboardEvent): string | null {
  if (isAltGraphEvent(event)) {
    return null;
  }
  const key = shortcutKeyFromEvent(event);
  if (key.length === 0) {
    return null;
  }

  const hasModifier = event.ctrlKey || event.altKey || event.shiftKey;
  const isFunctionKey = /^F([1-9]|1[0-9]|2[0-4])$/.test(key);
  // Require Ctrl or Alt, or a function key (F1-F24); Shift+Letter alone would hijack uppercase typing.
  if (!isFunctionKey && !event.ctrlKey && !event.altKey) {
    return null;
  }
  if (!hasModifier && !isFunctionKey) {
    return null;
  }

  const parts: string[] = [];
  if (event.ctrlKey) parts.push("Ctrl");
  if (event.shiftKey) parts.push("Shift");
  if (event.altKey) parts.push("Alt");
  parts.push(key);
  return parts.join("+");
}

/** Complete catalog of XLIDE shortcuts and bindable commands (#474, #477). */
export const HOTKEY_CATALOG: readonly HotkeyEntry[] = [
  // Editing & Multi-cursor
  {
    id: "save",
    category: "editing",
    defaultKeys: "Ctrl+S",
    label: "Save",
    labelKey: "ui.vbide.themes.save",
    editable: true,
  },
  {
    id: "undo",
    category: "editing",
    defaultKeys: "Ctrl+Z",
    label: "Undo",
    labelKey: "ui.vbide.edit.undo",
    editable: true,
  },
  {
    id: "redo",
    category: "editing",
    defaultKeys: "Ctrl+Shift+Z",
    label: "Redo",
    labelKey: "ui.vbide.hotkeys.cmd.redo",
    editable: true,
  },
  {
    id: "editor.action.addCommentLine",
    category: "editing",
    defaultKeys: "",
    label: "Comment lines",
    labelKey: "ui.vbide.toolbar.cmd.commentLines",
    editable: true,
  },
  {
    id: "editor.action.removeCommentLine",
    category: "editing",
    defaultKeys: "",
    label: "Uncomment lines",
    labelKey: "ui.vbide.toolbar.cmd.uncommentLines",
    editable: true,
  },
  {
    id: "editor.action.commentLine",
    category: "editing",
    defaultKeys: "Ctrl+/",
    label: "Toggle comment",
    labelKey: "ui.vbide.hotkeys.cmd.toggleComment",
    editable: true,
  },
  {
    id: "editor.action.indentLines",
    category: "editing",
    defaultKeys: "Tab",
    label: "Indent lines",
    labelKey: "ui.vbide.hotkeys.cmd.indentLines",
    editable: false,
  },
  {
    id: "editor.action.outdentLines",
    category: "editing",
    defaultKeys: "Shift+Tab",
    label: "Outdent lines",
    labelKey: "ui.vbide.hotkeys.cmd.outdentLines",
    editable: false,
  },
  {
    id: "editor.action.formatDocument",
    category: "editing",
    defaultKeys: "Shift+Alt+F",
    label: "Format module",
    labelKey: "ui.vbide.toolbar.cmd.formatModule",
    editable: true,
  },
  {
    id: "xlide.alignAs",
    category: "editing",
    defaultKeys: "",
    label: "Align 'As' keywords",
    labelKey: "ui.vbide.toolbar.cmd.alignAs",
    editable: true,
  },
  {
    id: "xlide.generateDocComment",
    category: "editing",
    defaultKeys: "",
    label: "Generate procedure doc comment",
    labelKey: "ui.vbide.action.generateDocComment",
    editable: true,
  },
  {
    id: "xlide.cutLine",
    category: "editing",
    defaultKeys: "Ctrl+Y",
    label: "Cut the current line",
    labelKey: "ui.vbide.action.cutLine",
    editable: true,
  },
  {
    id: "xlide.toggleWordWrap",
    category: "editing",
    defaultKeys: "Alt+Z",
    label: "Toggle word wrap",
    labelKey: "ui.vbide.hotkeys.cmd.toggleWordWrap",
    editable: true,
  },
  {
    id: "editor.action.insertCursorAbove",
    category: "editing",
    defaultKeys: "Ctrl+Alt+Up",
    label: "Multi-cursor: Add cursor above",
    labelKey: "ui.vbide.hotkeys.cmd.multiCursorAbove",
    editable: true,
  },
  {
    id: "editor.action.insertCursorBelow",
    category: "editing",
    defaultKeys: "Ctrl+Alt+Down",
    label: "Multi-cursor: Add cursor below",
    labelKey: "ui.vbide.hotkeys.cmd.multiCursorBelow",
    editable: true,
  },
  {
    id: "editor.action.addSelectionToNextFindMatch",
    category: "editing",
    defaultKeys: "Ctrl+D",
    label: "Multi-cursor: Add selection to next match",
    labelKey: "ui.vbide.hotkeys.cmd.multiCursorNextMatch",
    editable: true,
  },
  {
    id: "editor.action.selectHighlights",
    category: "editing",
    defaultKeys: "Ctrl+Shift+L",
    label: "Multi-cursor: Select all occurrences",
    labelKey: "ui.vbide.hotkeys.cmd.multiCursorSelectAll",
    editable: true,
  },
  {
    id: "ref.multiCursor.altClick",
    category: "editing",
    defaultKeys: "Alt+Click",
    label: "Multi-cursor: Insert cursor at click",
    labelKey: "ui.vbide.hotkeys.cmd.multiCursorAltClick",
    editable: false,
  },
  {
    id: "ref.multiCursor.boxSelect",
    category: "editing",
    defaultKeys: "Shift+Alt+Drag",
    label: "Multi-cursor: Column / box selection",
    labelKey: "ui.vbide.hotkeys.cmd.multiCursorBoxSelect",
    editable: false,
  },
  {
    id: "ref.zoom",
    category: "editing",
    defaultKeys: "Ctrl+= / Ctrl+- / Ctrl+0",
    label: "Editor zoom in / out / reset",
    labelKey: "ui.vbide.hotkeys.cmd.editorZoom",
    editable: false,
  },

  // Navigation & Search
  {
    id: "xlide.quickOpen",
    category: "navigation",
    defaultKeys: "Ctrl+P",
    label: "Quick open module",
    labelKey: "ui.vbide.hotkeys.cmd.quickOpen",
    editable: true,
  },
  {
    id: "xlide.outline",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+O",
    label: "Outline / Go to symbol in module",
    labelKey: "ui.vbide.action.outlineGoToSymbol",
    editable: true,
  },
  {
    id: "editor.action.gotoLine",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+G",
    label: "Go to line",
    labelKey: "ui.vbide.hotkeys.cmd.gotoLine",
    editable: true,
  },
  {
    id: "editor.action.quickCommand",
    category: "navigation",
    defaultKeys: "F1",
    label: "Command palette",
    labelKey: "ui.vbide.hotkeys.cmd.commandPalette",
    editable: true,
  },
  {
    id: "xlide.search.open",
    category: "navigation",
    defaultKeys: "Ctrl+F",
    label: "Find in this module",
    labelKey: "ui.vbide.hotkeys.cmd.findInModule",
    editable: true,
  },
  {
    id: "xlide.search.replace",
    category: "navigation",
    defaultKeys: "Ctrl+H",
    label: "Replace in this module",
    labelKey: "ui.vbide.hotkeys.cmd.replaceInModule",
    editable: true,
  },
  {
    id: "xlide.search.project",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+F",
    label: "Find across the project",
    labelKey: "ui.vbide.hotkeys.cmd.findInProject",
    editable: true,
  },
  {
    id: "xlide.reopenClosedTab",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+T",
    label: "Reopen closed tab",
    labelKey: "ui.vbide.hotkeys.cmd.reopenClosedTab",
    editable: true,
  },
  {
    id: "xlide.splitEditor",
    category: "navigation",
    defaultKeys: "Ctrl+\\",
    label: "Split the editor",
    labelKey: "ui.vbide.hotkeys.cmd.splitEditor",
    editable: true,
  },
  {
    id: "editor.action.revealDefinition",
    category: "navigation",
    defaultKeys: "Shift+F2",
    label: "Go to definition",
    labelKey: "ui.vbide.hotkeys.cmd.goToDefinition",
    editable: true,
  },
  {
    id: "xlide.findReferences",
    category: "navigation",
    defaultKeys: "Shift+F12",
    label: "Find all references",
    labelKey: "ui.vbide.hotkeys.cmd.findAllReferences",
    editable: true,
  },
  {
    id: "cursorUndo",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+F2",
    label: "Last position",
    labelKey: "ui.vbide.hotkeys.cmd.lastPosition",
    editable: true,
  },
  {
    id: "editor.action.rename",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+R",
    label: "Rename symbol",
    labelKey: "ui.vbide.hotkeys.cmd.renameSymbol",
    editable: true,
  },
  {
    id: "editor.action.quickFix",
    category: "navigation",
    defaultKeys: "Ctrl+.",
    label: "Quick fix",
    labelKey: "ui.vbide.hotkeys.cmd.quickFix",
    editable: true,
  },
  {
    id: "editor.action.marker.next",
    category: "navigation",
    defaultKeys: "Alt+F8",
    label: "Next problem",
    labelKey: "ui.vbide.hotkeys.cmd.nextProblem",
    editable: true,
  },
  {
    id: "editor.action.marker.prev",
    category: "navigation",
    defaultKeys: "Shift+Alt+F8",
    label: "Previous problem",
    labelKey: "ui.vbide.hotkeys.cmd.prevProblem",
    editable: true,
  },
  {
    id: "xlide.bookmark.toggle",
    category: "navigation",
    defaultKeys: "Ctrl+Alt+K",
    label: "Toggle bookmark",
    labelKey: "ui.vbide.margin.toggleBookmark",
    editable: true,
  },
  {
    id: "xlide.bookmark.next",
    category: "navigation",
    defaultKeys: "Ctrl+Alt+N",
    label: "Next bookmark",
    labelKey: "ui.vbide.hotkeys.cmd.nextBookmark",
    editable: true,
  },
  {
    id: "xlide.bookmark.previous",
    category: "navigation",
    defaultKeys: "Ctrl+Alt+P",
    label: "Previous bookmark",
    labelKey: "ui.vbide.hotkeys.cmd.prevBookmark",
    editable: true,
  },
  {
    id: "xlide.bookmark.clearAll",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+Alt+K",
    label: "Clear all bookmarks",
    labelKey: "ui.vbide.hotkeys.cmd.clearAllBookmarks",
    editable: true,
  },
  {
    id: "editor.foldAll",
    category: "navigation",
    defaultKeys: "",
    label: "Fold all",
    labelKey: "ui.vbide.toolbar.cmd.foldAll",
    editable: true,
  },
  {
    id: "editor.unfoldAll",
    category: "navigation",
    defaultKeys: "",
    label: "Unfold all",
    labelKey: "ui.vbide.toolbar.cmd.unfoldAll",
    editable: true,
  },

  // Debug & Run
  {
    id: "compile",
    category: "debug",
    defaultKeys: "Ctrl+Shift+C",
    label: "Compile project",
    labelKey: "ui.vbide.hotkeys.cmd.compileProject",
    editable: true,
  },
  {
    id: "run",
    category: "debug",
    defaultKeys: "F5",
    label: "Run",
    labelKey: "ui.vbide.hotkeys.cmd.run",
    editable: true,
  },
  {
    id: "break",
    category: "debug",
    defaultKeys: "Ctrl+F5",
    label: "Break",
    labelKey: "ui.vbide.hotkeys.cmd.break",
    editable: true,
  },
  {
    id: "reset",
    category: "debug",
    defaultKeys: "Shift+F5",
    label: "Reset",
    labelKey: "ui.vbide.hotkeys.cmd.reset",
    editable: true,
  },
  {
    id: "designMode",
    category: "debug",
    defaultKeys: "",
    label: "Toggle design mode",
    labelKey: "ui.vbide.toolbar.cmd.designMode",
    editable: true,
  },
  {
    id: "stepInto",
    category: "debug",
    defaultKeys: "F8",
    label: "Step into",
    labelKey: "ui.vbide.hotkeys.cmd.stepInto",
    editable: true,
  },
  {
    id: "stepOver",
    category: "debug",
    defaultKeys: "Shift+F8",
    label: "Step over",
    labelKey: "ui.vbide.hotkeys.cmd.stepOver",
    editable: true,
  },
  {
    id: "stepOut",
    category: "debug",
    defaultKeys: "Ctrl+Shift+F8",
    label: "Step out",
    labelKey: "ui.vbide.hotkeys.cmd.stepOut",
    editable: true,
  },
  {
    id: "runToCursor",
    category: "debug",
    defaultKeys: "Ctrl+F8",
    label: "Run to cursor",
    labelKey: "ui.vbide.action.runToCursor",
    editable: true,
  },
  {
    id: "toggleBreakpoint",
    category: "debug",
    defaultKeys: "F9",
    label: "Toggle breakpoint",
    labelKey: "ui.vbide.action.toggleBreakpoint",
    editable: true,
  },
  {
    id: "setNextStatement",
    category: "debug",
    defaultKeys: "Ctrl+F9",
    label: "Set next statement",
    labelKey: "ui.vbide.hotkeys.cmd.setNextStatement",
    editable: true,
  },
  {
    id: "showNextStatement",
    category: "debug",
    defaultKeys: "",
    label: "Show next statement",
    labelKey: "ui.vbide.toolbar.cmd.showNextStatement",
    editable: true,
  },
  {
    id: "clearAllBreakpoints",
    category: "debug",
    defaultKeys: "Ctrl+Shift+F9",
    label: "Clear all breakpoints",
    labelKey: "ui.vbide.margin.clearAllBreakpoints",
    editable: true,
  },
  {
    id: "callStack",
    category: "debug",
    defaultKeys: "Ctrl+L",
    label: "Call stack",
    labelKey: "ui.vbide.action.callStack",
    editable: true,
  },

  // IntelliSense
  {
    id: "editor.action.showHover",
    category: "intellisense",
    defaultKeys: "Ctrl+I",
    label: "Quick info",
    labelKey: "ui.vbide.hotkeys.cmd.quickInfo",
    editable: true,
  },
  {
    id: "editor.action.triggerSuggest",
    category: "intellisense",
    defaultKeys: "Ctrl+J",
    label: "List members",
    labelKey: "ui.vbide.hotkeys.cmd.listMembers",
    editable: true,
  },
  {
    id: "ref.listConstants",
    category: "intellisense",
    defaultKeys: "Ctrl+Shift+J",
    label: "List constants",
    labelKey: "ui.vbide.hotkeys.cmd.listConstants",
    editable: false,
  },
  {
    id: "editor.action.triggerParameterHints",
    category: "intellisense",
    defaultKeys: "Ctrl+Shift+I",
    label: "Parameter info",
    labelKey: "ui.vbide.hotkeys.cmd.parameterInfo",
    editable: true,
  },

  // Panels & Tools
  {
    id: "objectBrowser",
    category: "panels",
    defaultKeys: "F2",
    label: "Object browser",
    labelKey: "ui.vbide.hotkeys.cmd.objectBrowser",
    editable: true,
  },
  {
    id: "xlide.pane.properties",
    category: "panels",
    defaultKeys: "F4",
    label: "Properties pane",
    labelKey: "ui.vbide.action.propertiesWindow",
    editable: true,
  },
  {
    id: "xlide.viewCode",
    category: "panels",
    defaultKeys: "F7",
    label: "View code",
    labelKey: "ui.vbide.action.viewCode",
    editable: true,
  },
  {
    id: "xlide.viewObject",
    category: "panels",
    defaultKeys: "Shift+F7",
    label: "View object",
    labelKey: "ui.vbide.action.viewObject",
    editable: true,
  },
  {
    id: "xlide.pane.explorer",
    category: "panels",
    defaultKeys: "Ctrl+R",
    label: "Explorer pane",
    labelKey: "ui.vbide.action.projectExplorer",
    editable: true,
  },
  {
    id: "xlide.pane.immediate",
    category: "panels",
    defaultKeys: "Ctrl+G",
    label: "Immediate pane",
    labelKey: "ui.vbide.action.immediateWindow",
    editable: true,
  },
  {
    id: "xlide.pane.breakpoints",
    category: "panels",
    defaultKeys: "",
    label: "Breakpoints pane",
    labelKey: "ui.vbide.hotkeys.cmd.paneBreakpoints",
    editable: true,
  },
  {
    id: "xlide.pane.callstack",
    category: "panels",
    defaultKeys: "",
    label: "Call Stack pane",
    labelKey: "ui.vbide.hotkeys.cmd.paneCallStack",
    editable: true,
  },
  {
    id: "xlide.pane.callhierarchy",
    category: "panels",
    defaultKeys: "",
    label: "Call Hierarchy pane",
    labelKey: "ui.vbide.hotkeys.cmd.paneCallHierarchy",
    editable: true,
  },
  {
    id: "xlide.pane.profiler",
    category: "panels",
    defaultKeys: "",
    label: "Profiler pane",
    labelKey: "ui.vbide.hotkeys.cmd.paneProfiler",
    editable: true,
  },
  {
    id: "xlide.showCallHierarchy",
    category: "navigation",
    defaultKeys: "Shift+Alt+H",
    label: "Show Call Hierarchy",
    labelKey: "ui.vbide.action.showCallHierarchy",
    editable: true,
  },
  {
    id: "xlide.moduleDependencyGraph",
    category: "panels",
    defaultKeys: "",
    label: "Module dependency graph",
    labelKey: "ui.vbide.depgraph.title",
    editable: true,
  },
  {
    id: "xlide.profileProcedure",
    category: "debug",
    defaultKeys: "",
    label: "Profile procedure",
    labelKey: "ui.vbide.action.profileProcedure",
    editable: true,
  },
  {
    id: "xlide.workbookHealth",
    category: "panels",
    defaultKeys: "",
    label: "Workbook health audit",
    labelKey: "ui.vbide.health.title",
    editable: true,
  },
  {
    id: "xlide.newModuleFromTemplate",
    category: "editing",
    defaultKeys: "",
    label: "New module from template",
    labelKey: "ui.vbide.templates.title",
    editable: true,
  },
  {
    id: "xlide.projectReplace",
    category: "navigation",
    defaultKeys: "Ctrl+Shift+H",
    label: "Replace across project",
    labelKey: "ui.vbide.projreplace.title",
    editable: true,
  },
  {
    id: "ref.clearImmediate",
    category: "panels",
    defaultKeys: "Ctrl+K",
    label: "Clear Immediate output (in entry)",
    labelKey: "ui.vbide.hotkeys.cmd.clearImmediate",
    editable: false,
  },
  {
    id: "openSync",
    category: "panels",
    defaultKeys: "",
    label: "Import and export modules",
    labelKey: "ui.vbide.toolbar.cmd.openSync",
    editable: true,
  },
  {
    id: "openPowerQuery",
    category: "panels",
    defaultKeys: "",
    label: "Power Query Explorer & Editor",
    labelKey: "ui.vbide.toolbar.cmd.openPowerQuery",
    editable: true,
  },
  {
    id: "openAgent",
    category: "panels",
    defaultKeys: "",
    label: "Work with an AI agent",
    labelKey: "ui.vbide.toolbar.cmd.openAgent",
    editable: true,
  },
  {
    id: "openHotkeys",
    category: "panels",
    defaultKeys: "",
    label: "Keyboard shortcuts",
    labelKey: "ui.vbide.toolbar.cmd.openHotkeys",
    editable: true,
  },
  {
    id: "openCheatSheet",
    category: "panels",
    defaultKeys: "Alt+/",
    label: "Quick Reference cheat sheet",
    labelKey: "ui.vbide.hotkeys.cmd.quickReference",
    editable: true,
  },
  {
    id: "openThemes",
    category: "panels",
    defaultKeys: "",
    label: "Color themes",
    labelKey: "ui.vbide.toolbar.cmd.openThemes",
    editable: true,
  },
  {
    id: "openSettings",
    category: "panels",
    defaultKeys: "",
    label: "Settings",
    labelKey: "ui.vbide.toolbar.cmd.openSettings",
    editable: true,
  },
  {
    id: "openAnalysisRules",
    category: "panels",
    defaultKeys: "",
    label: "Analyzer rules",
    labelKey: "ui.vbide.toolbar.cmd.openAnalysisRules",
    editable: true,
  },
  {
    id: "openSnippets",
    category: "panels",
    defaultKeys: "",
    label: "Code snippets",
    labelKey: "ui.vbide.toolbar.cmd.openSnippets",
    editable: true,
  },
  {
    id: "openReferenceMap",
    category: "panels",
    defaultKeys: "",
    label: "Reference map",
    labelKey: "ui.vbide.toolbar.cmd.openReferenceMap",
    editable: true,
  },
  {
    id: "openHelp",
    category: "panels",
    defaultKeys: "",
    label: "About xlide",
    labelKey: "ui.vbide.toolbar.cmd.openHelp",
    editable: true,
  },
  {
    id: "nativeVbeOptions",
    category: "panels",
    defaultKeys: "",
    label: "Native VBE Options...",
    labelKey: "ui.vbide.toolbar.cmd.nativeVbeOptions",
    editable: true,
  },
  {
    id: "switchToNativeVbe",
    category: "panels",
    defaultKeys: "",
    label: "Switch to native VBE",
    labelKey: "ui.vbide.toolbar.cmd.switchToNativeVbe",
    editable: true,
  },
  {
    id: "toggleNativeImmediate",
    category: "panels",
    defaultKeys: "",
    label: "Toggle native Immediate window",
    labelKey: "ui.vbide.toolbar.cmd.toggleNativeImmediate",
    editable: true,
  },
];

const ENTRY_BY_ID = new Map<string, HotkeyEntry>(HOTKEY_CATALOG.map((entry) => [entry.id, entry]));

/** Returns the active shortcut string for a command id (override if set, otherwise default). */
export function effectiveHotkeyFor(
  id: string,
  overrides: Readonly<Record<string, string>> = currentSettings().editorKeybindings,
): string {
  if (Object.prototype.hasOwnProperty.call(overrides, id)) {
    return normalizeHotkey(overrides[id] ?? "");
  }
  const entry = ENTRY_BY_ID.get(id);
  return entry ? entry.defaultKeys : "";
}

/** Finds another command (editable or locked) currently bound to the same shortcut, if any. */
export function findHotkeyConflict(
  commandId: string,
  shortcut: string,
  overrides: Readonly<Record<string, string>> = currentSettings().editorKeybindings,
): HotkeyEntry | null {
  const normalized = normalizeHotkey(shortcut);
  if (normalized.length === 0) {
    return null;
  }
  for (const entry of HOTKEY_CATALOG) {
    if (entry.id === commandId) {
      continue;
    }
    if (!entry.editable) {
      // Reference entries can list multiple chords separated by " / " (e.g. "Ctrl+= / Ctrl+- / Ctrl+0").
      const parts = entry.defaultKeys
        .split("/")
        .map((part) => normalizeHotkey(part.trim()))
        .filter(Boolean);
      if (parts.includes(normalized)) {
        return entry;
      }
      continue;
    }
    const active = normalizeHotkey(effectiveHotkeyFor(entry.id, overrides));
    if (active === normalized) {
      return entry;
    }
  }
  return null;
}

/**
 * Matches a live `KeyboardEvent` against the user's custom keybinding overrides.
 * Returns the matched command id, or `null` when no custom binding matches.
 */
export function findCustomHotkeyCommand(
  event: KeyboardEvent,
  overrides: Readonly<Record<string, string>> = currentSettings().editorKeybindings,
): string | null {
  const pressed = hotkeyFromKeyboardEvent(event);
  if (pressed === null) {
    return null;
  }
  for (const [id, rawBinding] of Object.entries(overrides)) {
    if (rawBinding.length === 0) {
      continue;
    }
    if (normalizeHotkey(rawBinding) === pressed) {
      return id;
    }
  }
  return null;
}

/**
 * Returns the command id when `event` matches the default shortcut of an editable command that
 * the user has explicitly remapped away or cleared, and no other command currently claims that
 * shortcut; otherwise returns `null`.
 */
export function findDisplacedDefaultHotkey(
  event: KeyboardEvent,
  overrides: Readonly<Record<string, string>> = currentSettings().editorKeybindings,
): string | null {
  const pressed = hotkeyFromKeyboardEvent(event);
  if (pressed === null) {
    return null;
  }
  let displacedId: string | null = null;
  for (const entry of HOTKEY_CATALOG) {
    if (!entry.editable || entry.defaultKeys.length === 0) {
      continue;
    }
    if (
      normalizeHotkey(entry.defaultKeys) === pressed &&
      Object.prototype.hasOwnProperty.call(overrides, entry.id) &&
      normalizeHotkey(overrides[entry.id] ?? "") !== pressed
    ) {
      displacedId = entry.id;
      break;
    }
  }
  if (displacedId === null) {
    return null;
  }
  // If another editable command still actively uses this shortcut (default or custom), do not suppress it.
  for (const entry of HOTKEY_CATALOG) {
    if (!entry.editable) {
      continue;
    }
    if (normalizeHotkey(effectiveHotkeyFor(entry.id, overrides)) === pressed) {
      return null;
    }
  }
  return displacedId;
}

/**
 * Returns true when `event` matches a displaced default shortcut that should be suppressed.
 */
export function isDisplacedDefaultHotkey(
  event: KeyboardEvent,
  overrides: Readonly<Record<string, string>> = currentSettings().editorKeybindings,
): boolean {
  return findDisplacedDefaultHotkey(event, overrides) !== null;
}

/**
 * Whether a custom hotkey command is safe to dispatch while focus is inside the Immediate pane's
 * standalone input/textarea (pane navigation, debug/run, and save; never text-editing actions).
 */
export function canRunCustomHotkeyInImmediate(commandId: string): boolean {
  if (commandId === "save") {
    return true;
  }
  const entry = ENTRY_BY_ID.get(commandId);
  return entry !== undefined && (entry.category === "panels" || entry.category === "debug");
}

function categoryLabel(category: HotkeyCategory): string {
  switch (category) {
    case "editing":
      return uiT("ui.vbide.hotkeys.cat.editing");
    case "navigation":
      return uiT("ui.vbide.hotkeys.cat.navigation");
    case "debug":
      return uiT("ui.vbide.hotkeys.cat.debug");
    case "intellisense":
      return uiT("ui.vbide.hotkeys.cat.intellisense");
    case "panels":
      return uiT("ui.vbide.hotkeys.cat.panels");
  }
}

const HOTKEY_IDS = new Set(HOTKEY_CATALOG.map((entry) => entry.id));

export interface QuickReferenceSectionSpec {
  id: "multiCursor" | "editing" | "navigation" | "debugPanes";
  labelKey:
    | "ui.vbide.hotkeys.quick.multiCursor"
    | "ui.vbide.hotkeys.quick.editing"
    | "ui.vbide.hotkeys.quick.navigation"
    | "ui.vbide.hotkeys.quick.debugPanes";
  entryIds: readonly string[];
}

/** Curated everyday shortcuts shown in the Quick Reference tab (#508). */
export const QUICK_REFERENCE_SECTIONS: readonly QuickReferenceSectionSpec[] = [
  {
    id: "multiCursor",
    labelKey: "ui.vbide.hotkeys.quick.multiCursor",
    entryIds: [
      "editor.action.addSelectionToNextFindMatch",
      "editor.action.insertCursorAbove",
      "editor.action.insertCursorBelow",
      "ref.multiCursor.altClick",
      "ref.multiCursor.boxSelect",
    ],
  },
  {
    id: "editing",
    labelKey: "ui.vbide.hotkeys.quick.editing",
    entryIds: [
      "editor.action.quickFix",
      "editor.action.rename",
      "editor.action.formatDocument",
      "editor.action.commentLine",
    ],
  },
  {
    id: "navigation",
    labelKey: "ui.vbide.hotkeys.quick.navigation",
    entryIds: [
      "xlide.quickOpen",
      "editor.action.revealDefinition",
      "xlide.findReferences",
      "xlide.outline",
    ],
  },
  {
    id: "debugPanes",
    labelKey: "ui.vbide.hotkeys.quick.debugPanes",
    entryIds: ["run", "stepInto", "toggleBreakpoint", "xlide.pane.immediate"],
  },
];

/** Parses a stored JSON pin list, keeping only unique valid catalog command ids (#508). */
export function parsePinnedHotkeys(raw: string | null): string[] {
  const parsed = parseJsonSafe<unknown>(raw, null);
  if (!Array.isArray(parsed)) {
    return [];
  }
  const seen = new Set<string>();
  const out: string[] = [];
  for (const item of parsed) {
    if (typeof item !== "string" || !HOTKEY_IDS.has(item) || seen.has(item)) {
      continue;
    }
    seen.add(item);
    out.push(item);
  }
  return out;
}

let cachedPinnedHotkeys: string[] | null = null;

/** Returns the user's pinned Quick Reference shortcut ids, persisted across sessions (#508). */
export function readPinnedHotkeys(): string[] {
  if (cachedPinnedHotkeys === null) {
    cachedPinnedHotkeys = parsePinnedHotkeys(readUiPreference("hotkeyPins"));
  }
  return [...cachedPinnedHotkeys];
}

/** Toggles a shortcut id in the user's pinned Quick Reference list and persists it (#508). */
export function togglePinnedHotkey(id: string): string[] {
  if (!HOTKEY_IDS.has(id)) {
    return readPinnedHotkeys();
  }
  const current = readPinnedHotkeys();
  const next = current.includes(id) ? current.filter((item) => item !== id) : [...current, id];
  cachedPinnedHotkeys = next;
  writeUiPreference("hotkeyPins", JSON.stringify(next));
  return [...next];
}

watchUiPreference("hotkeyPins", (raw) => {
  cachedPinnedHotkeys = parsePinnedHotkeys(raw);
  activeHotkeysController?.refresh();
});

export interface QuickReferenceGroup {
  id: string;
  labelKey:
    | "ui.vbide.hotkeys.quick.pinned"
    | "ui.vbide.hotkeys.quick.multiCursor"
    | "ui.vbide.hotkeys.quick.editing"
    | "ui.vbide.hotkeys.quick.navigation"
    | "ui.vbide.hotkeys.quick.debugPanes";
  entries: HotkeyEntry[];
}

/**
 * Builds the Quick Reference groups: a Pinned group at top (when non-empty) followed by the
 * curated sections deduplicated against pinned entries (#508).
 */
export function buildQuickReferenceGroups(pins: readonly string[]): QuickReferenceGroup[] {
  const byId = new Map(HOTKEY_CATALOG.map((entry) => [entry.id, entry]));
  const pinnedSet = new Set<string>();
  const pinnedEntries: HotkeyEntry[] = [];
  for (const id of pins) {
    const entry = byId.get(id);
    if (entry && !pinnedSet.has(id)) {
      pinnedSet.add(id);
      pinnedEntries.push(entry);
    }
  }

  const groups: QuickReferenceGroup[] = [];
  if (pinnedEntries.length > 0) {
    groups.push({
      id: "pinned",
      labelKey: "ui.vbide.hotkeys.quick.pinned",
      entries: pinnedEntries,
    });
  }

  for (const section of QUICK_REFERENCE_SECTIONS) {
    const entries: HotkeyEntry[] = [];
    for (const id of section.entryIds) {
      if (pinnedSet.has(id)) {
        continue;
      }
      const entry = byId.get(id);
      if (entry) {
        entries.push(entry);
      }
    }
    if (entries.length > 0) {
      groups.push({
        id: section.id,
        labelKey: section.labelKey,
        entries,
      });
    }
  }

  return groups;
}

interface HotkeysController {
  activeTab: () => HotkeysTab;
  isRecording: () => boolean;
  selectTab: (tab: HotkeysTab) => void;
  refresh: () => void;
  dismiss: () => void;
}

let activeHotkeysController: HotkeysController | null = null;

/** True while the Keyboard Shortcuts modal is actively recording a new keystroke. */
export function isHotkeysRecording(): boolean {
  return activeHotkeysController?.isRecording() ?? false;
}

/**
 * Toggles the Keyboard Shortcuts modal directly on the Quick Reference tab (#508):
 * closes it if already showing Quick Reference, switches to Quick Reference if open on another
 * tab, or opens it on Quick Reference if closed.
 */
export function toggleQuickReferenceHotkeys(
  saveKeybindings: (next: Record<string, string>) => void,
  closed?: () => void,
  onRecordingChange?: (active: boolean) => void,
): void {
  if (activeHotkeysController) {
    if (activeHotkeysController.activeTab() === "quick") {
      activeHotkeysController.dismiss();
    } else {
      activeHotkeysController.selectTab("quick");
    }
    return;
  }
  openHotkeysDialog(saveKeybindings, closed, onRecordingChange, "quick");
}

/**
 * Opens the dedicated Keyboard Shortcuts modal (#477, #474, #508).
 * One at a time: opening while already open selects `initialTab` (if given) and focuses search.
 */
export function openHotkeysDialog(
  saveKeybindings: (next: Record<string, string>) => void,
  closed?: () => void,
  onRecordingChange?: (active: boolean) => void,
  initialTab: HotkeysTab = "all",
): void {
  if (focusExistingModal("hotkeys-card", "#hotkeys-filter")) {
    activeHotkeysController?.selectTab(initialTab);
    return;
  }

  let stopSettings = (): void => {};
  let recordingId: string | null = null;
  let activeCategory: HotkeysTab = initialTab;
  let conflictMessage = "";

  const stopRecording = (): void => {
    if (recordingId !== null) {
      recordingId = null;
      document.removeEventListener("keydown", onRecordKey, true);
      onRecordingChange?.(false);
    }
  };

  const { card, dismiss } = openModal({
    backdropId: "hotkeys-backdrop",
    cardId: "hotkeys-card",
    label: uiT("ui.vbide.hotkeys.title"),
    closed: () => {
      activeHotkeysController = null;
      stopRecording();
      stopSettings();
      closed?.();
    },
  });

  const head = document.createElement("div");
  head.id = "hotkeys-head";
  head.className = "modal-head";

  const title = document.createElement("span");
  title.textContent = uiT("ui.vbide.hotkeys.title");

  const close = createModalCloseButton({
    id: "hotkeys-close",
    ariaLabel: uiT("ui.vbide.settings.closeAria"),
    onClose: dismiss,
  });

  head.append(title, close);
  card.appendChild(head);

  const controls = document.createElement("div");
  controls.className = "hotkeys-controls";

  const filterInput = document.createElement("input");
  filterInput.id = "hotkeys-filter";
  filterInput.type = "search";
  filterInput.className = "settings-filter-input";
  filterInput.placeholder = uiT("ui.vbide.help.filterShortcuts");
  filterInput.setAttribute("aria-label", uiT("ui.vbide.help.filterShortcuts"));
  filterInput.dataset.escapeClear = "true";

  const tabs = document.createElement("div");
  tabs.className = "hotkeys-tabs";
  tabs.setAttribute("role", "tablist");

  const tabSpecs: { id: HotkeysTab; label: string }[] = [
    { id: "quick", label: uiT("ui.vbide.hotkeys.cat.quick") },
    { id: "all", label: uiT("ui.vbide.hotkeys.cat.all") },
    { id: "editing", label: categoryLabel("editing") },
    { id: "navigation", label: categoryLabel("navigation") },
    { id: "debug", label: categoryLabel("debug") },
    { id: "intellisense", label: categoryLabel("intellisense") },
    { id: "panels", label: categoryLabel("panels") },
    { id: "customized", label: uiT("ui.vbide.hotkeys.cat.customized") },
  ];

  const tabButtons = new Map<string, HTMLButtonElement>();
  const selectTab = (tab: HotkeysTab): void => {
    stopRecording();
    activeCategory = tab;
    for (const [id, button] of tabButtons) {
      const isCurrent = id === activeCategory;
      button.classList.toggle("active", isCurrent);
      button.setAttribute("aria-selected", String(isCurrent));
    }
    render();
  };

  for (const spec of tabSpecs) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "hotkeys-tab" + (spec.id === activeCategory ? " active" : "");
    btn.setAttribute("role", "tab");
    btn.setAttribute("aria-selected", String(spec.id === activeCategory));
    btn.textContent = spec.label;
    btn.addEventListener("click", () => selectTab(spec.id));
    tabButtons.set(spec.id, btn);
    tabs.appendChild(btn);
  }

  const notice = document.createElement("div");
  notice.id = "hotkeys-notice";
  notice.className = "hotkeys-notice";
  notice.hidden = true;

  controls.append(filterInput, tabs, notice);
  card.appendChild(controls);

  const list = document.createElement("div");
  list.id = "hotkeys-list";
  list.className = "hotkeys-list";
  card.appendChild(list);

  const foot = document.createElement("div");
  foot.id = "hotkeys-foot";
  foot.className = "hotkeys-foot";

  const summary = document.createElement("span");
  summary.className = "hotkeys-summary";

  const resetAll = document.createElement("button");
  resetAll.type = "button";
  resetAll.id = "hotkeys-reset-all";
  resetAll.className = "settings-list-remove";
  resetAll.textContent = uiT("ui.vbide.hotkeys.resetAll");
  resetAll.addEventListener("click", () => {
    stopRecording();
    conflictMessage = "";
    saveKeybindings({});
  });

  foot.append(summary, resetAll);
  card.appendChild(foot);

  const commitBinding = (id: string, value: string | null): void => {
    const next = { ...currentSettings().editorKeybindings };
    const entry = ENTRY_BY_ID.get(id);
    if (
      value === null ||
      (entry && normalizeHotkey(value) === normalizeHotkey(entry.defaultKeys))
    ) {
      delete next[id];
      conflictMessage = "";
    } else {
      const normalized = normalizeHotkey(value);
      const conflict = normalized.length > 0 ? findHotkeyConflict(id, normalized, next) : null;
      conflictMessage = conflict
        ? uiT("ui.vbide.hotkeys.conflictWarning", {
            key: normalized,
            command: conflict.labelKey ? uiT(conflict.labelKey) : conflict.label,
          })
        : "";
      next[id] = normalized;
    }
    saveKeybindings(next);
  };

  const onRecordKey = (event: KeyboardEvent): void => {
    if (recordingId === null) {
      return;
    }
    if (isImeComposing(event)) {
      return;
    }
    event.preventDefault();
    event.stopPropagation();

    if (event.key === "Escape") {
      stopRecording();
      render();
      return;
    }

    if (
      (event.key === "Backspace" || event.key === "Delete") &&
      !event.ctrlKey &&
      !event.altKey &&
      !event.shiftKey
    ) {
      const targetId = recordingId;
      stopRecording();
      commitBinding(targetId, "");
      render();
      return;
    }

    const captured = hotkeyFromKeyboardEvent(event);
    if (captured === null) {
      return;
    }

    const targetId = recordingId;
    stopRecording();
    commitBinding(targetId, captured);
    render();
  };

  const startRecording = (id: string): void => {
    stopRecording();
    recordingId = id;
    conflictMessage = "";
    document.addEventListener("keydown", onRecordKey, true);
    onRecordingChange?.(true);
    render();
  };

  const render = (): void => {
    const overrides = currentSettings().editorKeybindings;
    const pinnedIds = readPinnedHotkeys();
    const pinnedSet = new Set(pinnedIds);
    const customCount = Object.keys(overrides).length;
    summary.textContent =
      customCount > 0
        ? uiT("ui.vbide.hotkeys.customCount", { count: String(customCount) })
        : uiT("ui.vbide.hotkeys.hint");
    resetAll.disabled = customCount === 0;

    notice.hidden = conflictMessage.length === 0;
    notice.textContent = conflictMessage;

    const needle = filterInput.value.trim().toLowerCase();

    const entryLabel = (entry: HotkeyEntry): string =>
      entry.labelKey ? uiT(entry.labelKey) : entry.label;

    const makePinButton = (entry: HotkeyEntry, isPinned: boolean): HTMLButtonElement => {
      const pinBtn = document.createElement("button");
      pinBtn.type = "button";
      pinBtn.dataset.sf = sf("xl-icon-btn", "md");
      pinBtn.className = "hotkeys-pin-btn" + (isPinned ? " pinned" : "");
      const tip = isPinned ? uiT("ui.vbide.hotkeys.unpin") : uiT("ui.vbide.hotkeys.pin");
      pinBtn.title = tip;
      pinBtn.setAttribute("aria-label", `${tip}: ${entryLabel(entry)}`);
      pinBtn.setAttribute("aria-pressed", String(isPinned));
      pinBtn.innerHTML = `<span class="codicon codicon-${isPinned ? "pinned" : "pin"}" aria-hidden="true"></span>`;
      pinBtn.addEventListener("click", () => {
        togglePinnedHotkey(entry.id);
        render();
      });
      return pinBtn;
    };

    card.classList.toggle("is-quickref", activeCategory === "quick");

    if (activeCategory === "quick") {
      const groups = buildQuickReferenceGroups(pinnedIds);
      const fragment = document.createDocumentFragment();
      const grid = document.createElement("div");
      grid.className = "hotkeys-quick-grid";

      let shownCount = 0;
      for (const group of groups) {
        const filteredEntries =
          needle.length === 0
            ? group.entries
            : group.entries.filter((entry) => {
                const activeKeys = effectiveHotkeyFor(entry.id, overrides);
                const haystack =
                  `${entryLabel(entry)} ${entry.label} ${entry.id} ${activeKeys} ${entry.defaultKeys}`.toLowerCase();
                return haystack.includes(needle);
              });
        if (filteredEntries.length === 0) {
          continue;
        }
        shownCount += filteredEntries.length;

        const section = document.createElement("section");
        section.className = "hotkeys-quick-section" + (group.id === "pinned" ? " pinned" : "");

        const heading = document.createElement("h3");
        heading.dataset.sf = sf("xl-section-head");
        heading.className = "hotkeys-quick-head";
        heading.textContent = uiT(group.labelKey);
        section.appendChild(heading);

        const rows = document.createElement("div");
        rows.className = "hotkeys-quick-rows";

        for (const entry of filteredEntries) {
          const isPinned = pinnedSet.has(entry.id);
          const activeKeys = effectiveHotkeyFor(entry.id, overrides);

          const item = document.createElement("div");
          item.className = "hotkeys-quick-item";
          item.dataset.hotkeyId = entry.id;

          const label = document.createElement("span");
          label.className = "hotkeys-quick-label";
          label.textContent = entry.labelKey ? uiT(entry.labelKey) : entry.label;

          const right = document.createElement("span");
          right.className = "hotkeys-quick-right";

          if (activeKeys.length > 0) {
            const kbd = document.createElement("kbd");
            kbd.className = "hotkeys-quick-kbd";
            kbd.dir = "ltr";
            kbd.textContent = activeKeys;
            right.appendChild(kbd);
          } else {
            const unbound = document.createElement("span");
            unbound.className = "hotkeys-unbound";
            unbound.textContent = uiT("ui.vbide.hotkeys.unbound");
            right.appendChild(unbound);
          }

          right.appendChild(makePinButton(entry, isPinned));
          item.append(label, right);
          rows.appendChild(item);
        }

        section.appendChild(rows);
        grid.appendChild(section);
      }

      if (shownCount === 0) {
        const empty = document.createElement("div");
        empty.className = "hotkeys-empty";
        empty.textContent = uiT("ui.vbide.hotkeys.noMatches", { query: filterInput.value.trim() });
        fragment.appendChild(empty);
      } else {
        fragment.appendChild(grid);
      }

      list.replaceChildren(fragment);
      return;
    }

    const matched = HOTKEY_CATALOG.filter((entry) => {
      const isCustom = Object.prototype.hasOwnProperty.call(overrides, entry.id);
      if (activeCategory === "customized" && !isCustom) {
        return false;
      }
      if (
        activeCategory !== "all" &&
        activeCategory !== "customized" &&
        entry.category !== activeCategory
      ) {
        return false;
      }
      if (needle.length === 0) {
        return true;
      }
      const activeKeys = effectiveHotkeyFor(entry.id, overrides);
      const haystack =
        `${entryLabel(entry)} ${entry.label} ${entry.id} ${categoryLabel(entry.category)} ${activeKeys} ${entry.defaultKeys}`.toLowerCase();
      return haystack.includes(needle);
    });

    const fragment = document.createDocumentFragment();
    if (matched.length === 0) {
      const empty = document.createElement("div");
      empty.className = "hotkeys-empty";
      const query = filterInput.value.trim();
      empty.textContent =
        query.length === 0 && activeCategory === "customized"
          ? uiT("ui.vbide.hotkeys.noCustomized")
          : uiT("ui.vbide.hotkeys.noMatches", { query });
      fragment.appendChild(empty);
      list.replaceChildren(fragment);
      return;
    }

    const appendRow = (entry: HotkeyEntry): void => {
      const isCustom = Object.prototype.hasOwnProperty.call(overrides, entry.id);
      const isRecording = recordingId === entry.id;
      const activeKeys = effectiveHotkeyFor(entry.id, overrides);

      const row = document.createElement("div");
      row.className =
        "hotkeys-row" +
        (isCustom ? " customized" : "") +
        (isRecording ? " recording" : "") +
        (!entry.editable ? " readonly" : "");
      row.dataset.hotkeyId = entry.id;

      const info = document.createElement("div");
      info.className = "hotkeys-info";

      const name = document.createElement("span");
      name.className = "hotkeys-label";
      name.textContent = entry.labelKey ? uiT(entry.labelKey) : entry.label;

      const cat = document.createElement("span");
      cat.className = "hotkeys-cat";
      cat.textContent = categoryLabel(entry.category);

      info.append(name, cat);

      const actions = document.createElement("div");
      actions.className = "hotkeys-actions";

      if (entry.editable) {
        const keyBtn = document.createElement("button");
        keyBtn.type = "button";
        keyBtn.className =
          "hotkeys-key-btn" + (isCustom ? " customized" : "") + (isRecording ? " recording" : "");
        keyBtn.title = isRecording
          ? uiT("ui.vbide.hotkeys.recordingPrompt")
          : uiT("ui.vbide.hotkeys.clickToBind");
        keyBtn.setAttribute(
          "aria-label",
          `${entry.label}: ${activeKeys || uiT("ui.vbide.hotkeys.unbound")}`,
        );
        if (isRecording) {
          keyBtn.textContent = uiT("ui.vbide.hotkeys.recordingPrompt");
        } else if (activeKeys.length > 0) {
          const kbd = document.createElement("kbd");
          kbd.dir = "ltr";
          kbd.textContent = activeKeys;
          keyBtn.appendChild(kbd);
        } else {
          const unbound = document.createElement("span");
          unbound.className = "hotkeys-unbound";
          unbound.textContent = uiT("ui.vbide.hotkeys.unbound");
          keyBtn.appendChild(unbound);
        }
        keyBtn.addEventListener("click", () => {
          if (isRecording) {
            stopRecording();
            render();
          } else {
            startRecording(entry.id);
          }
        });
        actions.appendChild(keyBtn);

        if (isCustom) {
          const resetBtn = document.createElement("button");
          resetBtn.type = "button";
          resetBtn.dataset.sf = sf("xl-icon-btn", "md");
          resetBtn.className = "hotkeys-reset-btn";
          resetBtn.title = uiT("ui.vbide.hotkeys.resetOne");
          resetBtn.setAttribute("aria-label", uiT("ui.vbide.hotkeys.resetOne"));
          resetBtn.innerHTML = '<span class="codicon codicon-discard" aria-hidden="true"></span>';
          resetBtn.addEventListener("click", () => {
            stopRecording();
            commitBinding(entry.id, null);
            render();
          });
          actions.appendChild(resetBtn);
        }
      } else {
        const refKbd = document.createElement("span");
        refKbd.className = "hotkeys-ref-kbd";
        refKbd.title = uiT("ui.vbide.hotkeys.readonlyTooltip");
        refKbd.setAttribute("aria-disabled", "true");

        const lock = document.createElement("span");
        lock.className = "codicon codicon-lock hotkeys-ref-lock";
        lock.setAttribute("aria-hidden", "true");

        const kbd = document.createElement("kbd");
        kbd.dir = "ltr";
        kbd.textContent = entry.defaultKeys;

        refKbd.append(lock, kbd);
        actions.appendChild(refKbd);
      }

      actions.appendChild(makePinButton(entry, pinnedSet.has(entry.id)));
      row.append(info, actions);
      fragment.appendChild(row);
    };

    const CATEGORY_ORDER: Record<HotkeyCategory, number> = {
      editing: 0,
      navigation: 1,
      debug: 2,
      intellisense: 3,
      panels: 4,
    };
    const compareWithinCategory = (a: HotkeyEntry, b: HotkeyEntry): number => {
      const catDiff = CATEGORY_ORDER[a.category] - CATEGORY_ORDER[b.category];
      if (catDiff !== 0) {
        return catDiff;
      }
      const labelA = a.labelKey ? uiT(a.labelKey) : a.label;
      const labelB = b.labelKey ? uiT(b.labelKey) : b.label;
      return compareLocaleStrings(labelA, labelB);
    };

    const editableEntries = matched.filter((entry) => entry.editable).sort(compareWithinCategory);
    const readonlyEntries = matched.filter((entry) => !entry.editable).sort(compareWithinCategory);

    for (const entry of editableEntries) {
      appendRow(entry);
    }

    if (readonlyEntries.length > 0) {
      const heading = document.createElement("div");
      heading.dataset.sf = sf("xl-section-head", "band");
      heading.className = "hotkeys-section-head";
      heading.textContent = uiT("ui.vbide.hotkeys.sectionReadonly");
      fragment.appendChild(heading);

      for (const entry of readonlyEntries) {
        appendRow(entry);
      }
    }

    list.replaceChildren(fragment);
  };

  filterInput.addEventListener("input", render);
  filterInput.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape" && filterInput.value.length > 0) {
      event.preventDefault();
      event.stopPropagation();
      filterInput.value = "";
      render();
    }
  });

  activeHotkeysController = {
    activeTab: () => activeCategory,
    isRecording: () => recordingId !== null,
    selectTab,
    refresh: render,
    dismiss,
  };

  stopSettings = onSettingsApplied(render);
  render();
  filterInput.focus();
}
