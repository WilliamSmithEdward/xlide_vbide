import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { importTsModule } from "./_bundle.mjs";

const hotkeys = await importTsModule("src/hotkeys.ts");

assert.equal(hotkeys.normalizeHotkey("alt+ctrl+c"), "Ctrl+Alt+C");
assert.equal(hotkeys.normalizeHotkey("shift + ctrl + f8"), "Ctrl+Shift+F8");
assert.equal(hotkeys.normalizeHotkey("  f5 "), "F5");
assert.equal(hotkeys.normalizeHotkey("ctrl+shift"), "");
assert.equal(hotkeys.normalizeHotkey(""), "");
console.log("ok   normalizeHotkey canonicalizes modifier order and key tokens");

assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "c",
    code: "KeyC",
    ctrlKey: true,
    altKey: true,
    shiftKey: false,
  }),
  "Ctrl+Alt+C",
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "F5",
    code: "F5",
    ctrlKey: false,
    altKey: false,
    shiftKey: false,
  }),
  "F5",
);
// Plain typing keys and Shift+Letter must not be captured as hotkeys
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "a",
    code: "KeyA",
    ctrlKey: false,
    altKey: false,
    shiftKey: false,
  }),
  null,
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "A",
    code: "KeyA",
    ctrlKey: false,
    altKey: false,
    shiftKey: true,
  }),
  null,
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "Control",
    code: "ControlLeft",
    ctrlKey: true,
    altKey: false,
    shiftKey: false,
  }),
  null,
);
console.log("ok   hotkeyFromKeyboardEvent captures valid combos and rejects bare typing/modifiers");

const overrides = {
  "editor.action.addCommentLine": "Ctrl+Alt+C",
  save: "",
};
assert.equal(hotkeys.effectiveHotkeyFor("editor.action.addCommentLine", overrides), "Ctrl+Alt+C");
assert.equal(hotkeys.effectiveHotkeyFor("save", overrides), "");
assert.equal(hotkeys.effectiveHotkeyFor("compile", overrides), "Ctrl+Shift+C");

const conflict = hotkeys.findHotkeyConflict(
  "editor.action.removeCommentLine",
  "Ctrl+Alt+C",
  overrides,
);
assert.equal(conflict?.id, "editor.action.addCommentLine");
assert.equal(
  hotkeys.findHotkeyConflict("editor.action.addCommentLine", "Ctrl+Alt+C", overrides),
  null,
);

const matched = hotkeys.findCustomHotkeyCommand(
  { key: "c", code: "KeyC", ctrlKey: true, altKey: true, shiftKey: false },
  overrides,
);
assert.equal(matched, "editor.action.addCommentLine");
console.log("ok   effectiveHotkeyFor, conflict detection, and custom hotkey dispatch work cleanly");

const multiCursorEntries = hotkeys.HOTKEY_CATALOG.filter(
  (e) => e.id.startsWith("ref.multiCursor") || e.labelKey.includes("multiCursor"),
);
assert.ok(
  multiCursorEntries.length >= 6,
  "Expected >=6 multi-cursor quick-reference entries (#474)",
);
console.log("ok   HOTKEY_CATALOG includes multi-cursor reference entries (#474)");

// Locked (read-only) shortcut conflicts must also be surfaced, including compound "/" entries
assert.equal(hotkeys.findHotkeyConflict("save", "Ctrl+K", {})?.id, "ref.clearImmediate");
assert.equal(hotkeys.findHotkeyConflict("save", "Ctrl+=", {})?.id, "ref.zoom");
assert.equal(hotkeys.findHotkeyConflict("save", "Ctrl+0", {})?.id, "ref.zoom");
console.log(
  "ok   findHotkeyConflict warns on locked reference shortcuts including compound entries",
);

// Displaced default hotkey detection
const remapped = {
  "xlide.pane.immediate": "Alt+I",
  run: "",
  "editor.action.formatDocument": "Ctrl+Shift+M",
};
assert.equal(
  hotkeys.isDisplacedDefaultHotkey(
    { key: "g", code: "KeyG", ctrlKey: true, altKey: false, shiftKey: false },
    remapped,
  ),
  true,
);
assert.equal(
  hotkeys.isDisplacedDefaultHotkey(
    { key: "F5", code: "F5", ctrlKey: false, altKey: false, shiftKey: false },
    remapped,
  ),
  true,
);
assert.equal(
  hotkeys.isDisplacedDefaultHotkey(
    { key: "F", code: "KeyF", ctrlKey: false, altKey: true, shiftKey: true },
    remapped,
  ),
  true,
);
// If another command takes Ctrl+G, Ctrl+G is not displaced
assert.equal(
  hotkeys.isDisplacedDefaultHotkey(
    { key: "g", code: "KeyG", ctrlKey: true, altKey: false, shiftKey: false },
    { ...remapped, "editor.action.gotoLine": "Ctrl+G" },
  ),
  false,
);
// Unmodified defaults are never displaced
assert.equal(
  hotkeys.isDisplacedDefaultHotkey(
    { key: "r", code: "KeyR", ctrlKey: true, altKey: false, shiftKey: false },
    remapped,
  ),
  false,
);
console.log(
  "ok   isDisplacedDefaultHotkey suppresses remapped/cleared defaults without blocking reassigned keys",
);

// Immediate-pane custom hotkey allowlist
assert.equal(hotkeys.canRunCustomHotkeyInImmediate("xlide.pane.immediate"), true);
assert.equal(hotkeys.canRunCustomHotkeyInImmediate("run"), true);
assert.equal(hotkeys.canRunCustomHotkeyInImmediate("compile"), true);
assert.equal(hotkeys.canRunCustomHotkeyInImmediate("save"), true);
assert.equal(hotkeys.canRunCustomHotkeyInImmediate("undo"), false);
assert.equal(hotkeys.canRunCustomHotkeyInImmediate("editor.action.commentLine"), false);
console.log(
  "ok   canRunCustomHotkeyInImmediate allows panels/debug/save and excludes text-editing actions",
);

// Quick Reference cheat sheet & hotkey pinning (#508)
assert.equal(hotkeys.effectiveHotkeyFor("openCheatSheet", {}), "Alt+/");
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "/",
    code: "Slash",
    ctrlKey: false,
    altKey: true,
    shiftKey: false,
  }),
  "Alt+/",
);
assert.deepEqual(hotkeys.parsePinnedHotkeys(null), []);
assert.deepEqual(hotkeys.parsePinnedHotkeys("not json"), []);
assert.deepEqual(
  hotkeys.parsePinnedHotkeys(
    JSON.stringify(["editor.action.quickFix", "unknown.cmd", "editor.action.quickFix", 42, "save"]),
  ),
  ["editor.action.quickFix", "save"],
);

const defaultGroups = hotkeys.buildQuickReferenceGroups([]);
assert.deepEqual(
  defaultGroups.map((g) => g.id),
  ["multiCursor", "editing", "navigation", "debugPanes"],
);
const pinnedGroups = hotkeys.buildQuickReferenceGroups(["editor.action.quickFix", "save"]);
assert.equal(pinnedGroups[0].id, "pinned");
assert.deepEqual(
  pinnedGroups[0].entries.map((e) => e.id),
  ["editor.action.quickFix", "save"],
);
// Pinned curated entry must not be duplicated in its original section
const editingGroup = pinnedGroups.find((g) => g.id === "editing");
assert.ok(editingGroup);
assert.equal(
  editingGroup.entries.some((e) => e.id === "editor.action.quickFix"),
  false,
);
console.log(
  "ok   Quick Reference cheat sheet groups, Alt+/ default, and pin deduplication work cleanly (#508)",
);

// #538 regression guard: Monaco Peek Definition sets `inReferenceSearchEditor` (not only
// `isInEmbeddedEditor`) and uses `.native-edit-context` inside `.zone-widget`/`.peekview-widget`.
// Ensure scoped outer-editor keybindings exclude Peek Definition and verify live focus before editing.
const here = dirname(fileURLToPath(import.meta.url));
const typingSrc = readFileSync(resolve(here, "../src/typing.ts"), "utf8");
assert.ok(
  typingSrc.includes("!inReferenceSearchEditor && !isInEmbeddedEditor"),
  "typing.ts Tab/Backspace keybinding rules must exclude Peek Definition (inReferenceSearchEditor)",
);
assert.ok(
  (typingSrc.match(/!inReferenceSearchEditor && !isInEmbeddedEditor/g) ?? []).length >= 2,
  "both Tab and Backspace rules in typing.ts must exclude Peek Definition",
);
assert.ok(
  (typingSrc.match(/if \(!this\.editor\.hasTextFocus\(\)\)/g) ?? []).length >= 2,
  "smartTab and smartBackspace must verify outer editor text focus before mutating",
);
const designerSrc = readFileSync(resolve(here, "../src/designerview.ts"), "utf8");
assert.ok(
  designerSrc.includes("!inReferenceSearchEditor && !isInEmbeddedEditor"),
  "designerview.ts Ctrl+S rule must exclude Peek Definition",
);
const inputHotkeysSrc = readFileSync(resolve(here, "../src/main/inputAndHotkeys.ts"), "utf8");
assert.ok(
  inputHotkeysSrc.includes('.closest(".peekview-widget")') &&
    inputHotkeysSrc.includes('.closest(".zone-widget")') &&
    inputHotkeysSrc.includes('.contains("native-edit-context")'),
  "inputAndHotkeys.ts must guard Monaco inline/Peek widgets including NativeEditContext",
);
console.log(
  "ok   Peek Definition and embedded editor keybinding isolation guards are intact (#538)",
);

// #588 regression guard: Monaco registers EditorAction2 commands (including Go to Definition
// `editor.action.revealDefinition` and Quick Fix `editor.action.quickFix`) in CommandsRegistry
// rather than editor._actions, so editor.getAction(id) returns null and custom hotkeys must fall
// back to CommandsRegistry.getCommand(id) + editor.trigger("xlide", commandId, null).
assert.ok(
  inputHotkeysSrc.includes("CommandsRegistry.getCommand(commandId)") &&
    inputHotkeysSrc.includes('editor.trigger("xlide", commandId, null)'),
  "inputAndHotkeys.ts must dispatch EditorAction2 commands via CommandsRegistry + editor.trigger (#588)",
);
const bridgeSrc = readFileSync(resolve(here, "../src/bridge.ts"), "utf8");
assert.ok(
  bridgeSrc.includes("CommandsRegistry.getCommand(id)") &&
    bridgeSrc.includes('editor.trigger("xlide", id, null)'),
  "bridge.ts runEditorCommand must also fall back to CommandsRegistry + editor.trigger (#588)",
);
const mainSrc = readFileSync(resolve(here, "../src/main.ts"), "utf8");
assert.ok(
  mainSrc.includes('editor.trigger("xlide", "editor.action.quickFix", null)'),
  "main.ts onQuickFixAt must trigger editor.action.quickFix via editor.trigger (#588)",
);
const customRevealOverrides = {
  "editor.action.revealDefinition": "Ctrl+Alt+D",
  "editor.action.quickFix": "Ctrl+Alt+Q",
};
assert.equal(
  hotkeys.findCustomHotkeyCommand(
    { key: "d", code: "KeyD", ctrlKey: true, altKey: true, shiftKey: false },
    customRevealOverrides,
  ),
  "editor.action.revealDefinition",
);
assert.equal(
  hotkeys.findCustomHotkeyCommand(
    { key: "q", code: "KeyQ", ctrlKey: true, altKey: true, shiftKey: false },
    customRevealOverrides,
  ),
  "editor.action.quickFix",
);
assert.equal(
  hotkeys.findDisplacedDefaultHotkey(
    { key: "F2", code: "F2", ctrlKey: false, altKey: false, shiftKey: true },
    customRevealOverrides,
  ),
  "editor.action.revealDefinition",
);
assert.equal(
  hotkeys.findDisplacedDefaultHotkey(
    { key: ".", code: "Period", ctrlKey: true, altKey: false, shiftKey: false },
    customRevealOverrides,
  ),
  "editor.action.quickFix",
);
console.log(
  "ok   EditorAction2 custom hotkey dispatch and displaced-default checks are intact (#588)",
);

// Non-US keyboard layouts (AZERTY, QWERTZ, Cyrillic, Arabic) & AltGr protection
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "z",
    code: "KeyW",
    ctrlKey: true,
    altKey: false,
    shiftKey: false,
  }),
  "Ctrl+Z",
  "French AZERTY Ctrl+Z (physical KeyW) must resolve to Ctrl+Z, not Ctrl+W",
);
assert.equal(
  hotkeys.shortcutKeyFromEvent({ key: "w", code: "KeyZ" }),
  "W",
  "French AZERTY W key (physical KeyZ) must resolve to W",
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "z",
    code: "KeyY",
    ctrlKey: true,
    altKey: false,
    shiftKey: false,
  }),
  "Ctrl+Z",
  "German QWERTZ Ctrl+Z (physical KeyY) must resolve to Ctrl+Z, not Ctrl+Y",
);
assert.equal(
  hotkeys.shortcutKeyFromEvent({ key: "#", code: "Backslash" }),
  "#",
  "German QWERTZ '#' on physical Backslash must not masquerade as '\\'",
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "я",
    code: "KeyZ",
    ctrlKey: true,
    altKey: false,
    shiftKey: false,
  }),
  "Ctrl+Z",
  "Russian Cyrillic Ctrl+Я (physical KeyZ) must fall back to Ctrl+Z",
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "ئ",
    code: "KeyZ",
    ctrlKey: true,
    altKey: false,
    shiftKey: false,
  }),
  "Ctrl+Z",
  "Arabic Ctrl+ئ (physical KeyZ) must fall back to Ctrl+Z",
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "à",
    code: "Digit0",
    ctrlKey: true,
    altKey: false,
    shiftKey: false,
  }),
  "Ctrl+0",
  "French AZERTY unshifted Digit0 ('à') must fall back to Ctrl+0",
);
assert.equal(
  hotkeys.hotkeyFromKeyboardEvent({
    key: "}",
    code: "KeyN",
    ctrlKey: true,
    altKey: true,
    shiftKey: false,
    getModifierState: (mod) => mod === "AltGraph",
  }),
  null,
  "European AltGr character input (ctrlKey+altKey+AltGraph) must never trigger Ctrl+Alt shortcuts",
);
console.log("ok   non-US keyboard layouts (AZERTY/QWERTZ/Cyrillic/Arabic) and AltGr guard work");
