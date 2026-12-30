// Unit tests for editor.wordNavigation keybinding rules and dynamic controller (#634).

import assert from "node:assert/strict";
import path from "node:path";
import { editorRoot, importTsSource } from "./_bundle.mjs";

const wordNav = await importTsSource(`export * from "./wordNavigation.ts";\n`, {
  resolveDir: path.join(editorRoot, "src"),
});

const KEYS = {
  CtrlCmd: 2048,
  Shift: 1024,
  LeftArrow: 15,
  RightArrow: 17,
};

const rules = wordNav.buildWordStartKeybindingRules(KEYS);
assert.equal(rules.length, 4);
assert.deepEqual(rules, [
  {
    keybinding: KEYS.CtrlCmd | KEYS.RightArrow,
    command: "cursorWordStartRight",
    when: "textInputFocus && !(accessibilityModeEnabled && isWindows)",
  },
  {
    keybinding: KEYS.CtrlCmd | KEYS.Shift | KEYS.RightArrow,
    command: "cursorWordStartRightSelect",
    when: "textInputFocus && !(accessibilityModeEnabled && isWindows)",
  },
  {
    keybinding: KEYS.CtrlCmd | KEYS.LeftArrow,
    command: "cursorWordStartLeft",
    when: "textInputFocus && !(accessibilityModeEnabled && isWindows)",
  },
  {
    keybinding: KEYS.CtrlCmd | KEYS.Shift | KEYS.LeftArrow,
    command: "cursorWordStartLeftSelect",
    when: "textInputFocus && !(accessibilityModeEnabled && isWindows)",
  },
]);
console.log(
  "ok   buildWordStartKeybindingRules binds Ctrl(+Shift)+Right/Left to WordStart commands",
);

let registerCount = 0;
let disposeCount = 0;
let activeRules = null;

const controller = wordNav.createWordNavigationController(KEYS, (incoming) => {
  registerCount++;
  activeRules = incoming;
  return {
    dispose() {
      disposeCount++;
      activeRules = null;
    },
  };
});

assert.equal(controller.activeStyle(), null);

// 1. Default Windows / VBE wordStart installs dynamic keybinding rules once.
controller.apply("wordStart");
assert.equal(controller.activeStyle(), "wordStart");
assert.equal(registerCount, 1);
assert.equal(disposeCount, 0);
assert.equal(activeRules?.length, 4);

// 2. Re-applying wordStart is idempotent (no churn).
controller.apply("wordStart");
assert.equal(registerCount, 1);
assert.equal(disposeCount, 0);

// 3. Switching to VS Code wordEnd disposes dynamic rules so Monaco's built-in WordEnd rules take over.
controller.apply("wordEnd");
assert.equal(controller.activeStyle(), "wordEnd");
assert.equal(registerCount, 1);
assert.equal(disposeCount, 1);
assert.equal(activeRules, null);

// 4. Re-applying wordEnd is idempotent.
controller.apply("wordEnd");
assert.equal(registerCount, 1);
assert.equal(disposeCount, 1);

// 5. Case-insensitive and alias inputs ("WORDEND", "vscode", "vbe", "windows") normalize identically.
controller.apply("VSCODE");
assert.equal(controller.activeStyle(), "wordEnd");
assert.equal(activeRules, null);
controller.apply("WORDEND");
assert.equal(controller.activeStyle(), "wordEnd");
controller.apply("VBE");
assert.equal(controller.activeStyle(), "wordStart");
assert.equal(registerCount, 2);
assert.equal(activeRules?.length, 4);
controller.apply("WINDOWS");
assert.equal(controller.activeStyle(), "wordStart");
assert.equal(registerCount, 2);

// 6. Disposing controller cleans up active rules and resets state.
controller.dispose();
assert.equal(controller.activeStyle(), null);
assert.equal(disposeCount, 2);
assert.equal(activeRules, null);
console.log(
  "ok   createWordNavigationController normalizes aliases, toggles, and disposes cleanly",
);
