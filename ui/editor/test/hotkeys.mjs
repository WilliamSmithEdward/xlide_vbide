import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-hotkeys-"));
const compiled = path.join(scratch, "hotkeys.mjs");
await build({
  entryPoints: [path.join(root, "src/hotkeys.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const hotkeys = await import(pathToFileURL(compiled).href);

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
  console.log(
    "ok   hotkeyFromKeyboardEvent captures valid combos and rejects bare typing/modifiers",
  );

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
  console.log(
    "ok   effectiveHotkeyFor, conflict detection, and custom hotkey dispatch work cleanly",
  );

  const multiCursorEntries = hotkeys.HOTKEY_CATALOG.filter((e) =>
    e.label.toLowerCase().includes("multi-cursor"),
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
      JSON.stringify([
        "editor.action.quickFix",
        "unknown.cmd",
        "editor.action.quickFix",
        42,
        "save",
      ]),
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
} finally {
  await rm(scratch, { recursive: true, force: true });
}
