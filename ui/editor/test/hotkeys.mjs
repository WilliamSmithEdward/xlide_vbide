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
    hotkeys.hotkeyFromKeyboardEvent({ key: "c", code: "KeyC", ctrlKey: true, altKey: true, shiftKey: false }),
    "Ctrl+Alt+C",
  );
  assert.equal(
    hotkeys.hotkeyFromKeyboardEvent({ key: "F5", code: "F5", ctrlKey: false, altKey: false, shiftKey: false }),
    "F5",
  );
  // Plain typing keys and Shift+Letter must not be captured as hotkeys
  assert.equal(
    hotkeys.hotkeyFromKeyboardEvent({ key: "a", code: "KeyA", ctrlKey: false, altKey: false, shiftKey: false }),
    null,
  );
  assert.equal(
    hotkeys.hotkeyFromKeyboardEvent({ key: "A", code: "KeyA", ctrlKey: false, altKey: false, shiftKey: true }),
    null,
  );
  assert.equal(
    hotkeys.hotkeyFromKeyboardEvent({ key: "Control", code: "ControlLeft", ctrlKey: true, altKey: false, shiftKey: false }),
    null,
  );
  console.log("ok   hotkeyFromKeyboardEvent captures valid combos and rejects bare typing/modifiers");

  const overrides = {
    "editor.action.addCommentLine": "Ctrl+Alt+C",
    "save": "",
  };
  assert.equal(hotkeys.effectiveHotkeyFor("editor.action.addCommentLine", overrides), "Ctrl+Alt+C");
  assert.equal(hotkeys.effectiveHotkeyFor("save", overrides), "");
  assert.equal(hotkeys.effectiveHotkeyFor("compile", overrides), "Ctrl+Shift+C");

  const conflict = hotkeys.findHotkeyConflict("editor.action.removeCommentLine", "Ctrl+Alt+C", overrides);
  assert.equal(conflict?.id, "editor.action.addCommentLine");
  assert.equal(hotkeys.findHotkeyConflict("editor.action.addCommentLine", "Ctrl+Alt+C", overrides), null);

  const matched = hotkeys.findCustomHotkeyCommand(
    { key: "c", code: "KeyC", ctrlKey: true, altKey: true, shiftKey: false },
    overrides,
  );
  assert.equal(matched, "editor.action.addCommentLine");
  console.log("ok   effectiveHotkeyFor, conflict detection, and custom hotkey dispatch work cleanly");

  const multiCursorEntries = hotkeys.HOTKEY_CATALOG.filter((e) => e.label.toLowerCase().includes("multi-cursor"));
  assert.ok(multiCursorEntries.length >= 6, "Expected >=6 multi-cursor quick-reference entries (#474)");
  console.log("ok   HOTKEY_CATALOG includes multi-cursor reference entries (#474)");
} finally {
  await rm(scratch, { recursive: true, force: true });
}
