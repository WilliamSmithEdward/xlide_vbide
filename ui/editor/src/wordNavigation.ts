import type * as monaco from "monaco-editor";
import type { WordNavigationStyle } from "./settings.js";

/**
 * Matches Monaco's built-in word navigation `kbExpr` so dynamic start-of-word rules only
 * fire when an editor text input has focus and leave Windows screen-reader accessibility
 * navigation (`CursorWordAccessibilityRight` / `Left`) untouched (#634).
 */
export const WORD_NAVIGATION_WHEN = "textInputFocus && !(accessibilityModeEnabled && isWindows)";

export interface WordNavigationKeyCodes {
  readonly CtrlCmd: number;
  readonly Shift: number;
  readonly RightArrow: number;
  readonly LeftArrow: number;
}

/**
 * Builds the dynamic Monaco keybinding rules for Windows / Excel VBE start-of-word navigation
 * (#634). When disposed (`wordNavigation === "wordEnd"`), Monaco falls back to its built-in
 * VS Code end-of-next-word bindings (`cursorWordEndRight` / `cursorWordEndRightSelect`).
 */
export function buildWordStartKeybindingRules(
  keys: WordNavigationKeyCodes,
): monaco.editor.IKeybindingRule[] {
  return [
    {
      keybinding: keys.CtrlCmd | keys.RightArrow,
      command: "cursorWordStartRight",
      when: WORD_NAVIGATION_WHEN,
    },
    {
      keybinding: keys.CtrlCmd | keys.Shift | keys.RightArrow,
      command: "cursorWordStartRightSelect",
      when: WORD_NAVIGATION_WHEN,
    },
    {
      keybinding: keys.CtrlCmd | keys.LeftArrow,
      command: "cursorWordStartLeft",
      when: WORD_NAVIGATION_WHEN,
    },
    {
      keybinding: keys.CtrlCmd | keys.Shift | keys.LeftArrow,
      command: "cursorWordStartLeftSelect",
      when: WORD_NAVIGATION_WHEN,
    },
  ];
}

export interface WordNavigationController {
  apply(style: WordNavigationStyle): void;
  activeStyle(): WordNavigationStyle | null;
  dispose(): void;
}

/**
 * Manages the global Monaco keybinding rules for `editor.wordNavigation` across all editor
 * instances (code tabs, split groups, Immediate, UserForm markup, Power Query, and Diff views).
 */
export function createWordNavigationController(
  keys: WordNavigationKeyCodes,
  addRules: (rules: monaco.editor.IKeybindingRule[]) => monaco.IDisposable,
): WordNavigationController {
  let current: WordNavigationStyle | null = null;
  let activeDisposable: monaco.IDisposable | null = null;

  const clear = (): void => {
    if (activeDisposable !== null) {
      activeDisposable.dispose();
      activeDisposable = null;
    }
  };

  return {
    apply(style: WordNavigationStyle): void {
      const normalized: WordNavigationStyle = style === "wordEnd" ? "wordEnd" : "wordStart";
      if (current === normalized) {
        return;
      }
      clear();
      current = normalized;
      if (normalized === "wordStart") {
        activeDisposable = addRules(buildWordStartKeybindingRules(keys));
      }
    },
    activeStyle(): WordNavigationStyle | null {
      return current;
    },
    dispose(): void {
      clear();
      current = null;
    },
  };
}
