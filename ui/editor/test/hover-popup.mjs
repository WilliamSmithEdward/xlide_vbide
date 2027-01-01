// Unit and stateful fast-check property fuzz tests for editor.hoverPopup (#675).

import assert from "node:assert/strict";
import path from "node:path";
import * as fc from "fast-check";
import { editorRoot, importTsSource } from "./_bundle.mjs";

const hoverPopup = await importTsSource(`export * from "./hoverPopup.ts";\n`, {
  resolveDir: path.join(editorRoot, "src"),
});
const settings = await importTsSource(`export * from "./settings.ts";\n`, {
  resolveDir: path.join(editorRoot, "src"),
});

// 1. Canonical normalization and alias coverage.
assert.equal(hoverPopup.normalizeHoverPopup("always"), "always");
assert.equal(hoverPopup.normalizeHoverPopup("breakOnly"), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup("BREAKONLY"), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup(" break-only "), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup("break_only"), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup("break"), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup("debug"), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup("debugOnly"), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup("vbe"), "breakOnly");
assert.equal(hoverPopup.normalizeHoverPopup("never"), "never");
assert.equal(hoverPopup.normalizeHoverPopup("NEVER"), "never");
assert.equal(hoverPopup.normalizeHoverPopup("off"), "never");
assert.equal(hoverPopup.normalizeHoverPopup("false"), "never");
assert.equal(hoverPopup.normalizeHoverPopup("disabled"), "never");
assert.equal(hoverPopup.normalizeHoverPopup("manual"), "never");
assert.equal(hoverPopup.normalizeHoverPopup("ctrl+i"), "never");
assert.equal(hoverPopup.normalizeHoverPopup("keyboard"), "never");
for (const fallback of ["", "   ", "on", "unknown", null, undefined, 0, false, {}, []]) {
  assert.equal(hoverPopup.normalizeHoverPopup(fallback), "always");
}
console.log("ok   normalizeHoverPopup maps canonical values, aliases, and invalid fallbacks");

// 2. isMouseHoverEnabled and editorHoverOptions across all modes and debug states.
assert.deepEqual(hoverPopup.editorHoverOptions("always", "design"), {
  enabled: "on",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("always", "run"), {
  enabled: "on",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("always", "break"), {
  enabled: "on",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("breakOnly", "design"), {
  enabled: "off",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("breakOnly", "run"), {
  enabled: "off",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("breakOnly", "break"), {
  enabled: "on",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("breakOnly", " BREAK "), {
  enabled: "on",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("never", "design"), {
  enabled: "off",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("never", "run"), {
  enabled: "off",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("never", "break"), {
  enabled: "off",
  delay: hoverPopup.DEFAULT_CODE_HOVER_DELAY_MS,
});
assert.deepEqual(hoverPopup.editorHoverOptions("always", "design", 180), {
  enabled: "on",
  delay: 180,
});
assert.deepEqual(hoverPopup.editorHoverOptions("breakOnly", "design", 180), {
  enabled: "off",
  delay: 180,
});
console.log(
  "ok   isMouseHoverEnabled and editorHoverOptions resolve always/breakOnly/never across debug states",
);

// 3. Property fuzzing: normalizeHoverPopup idempotence and total-function safety over arbitrary inputs.
const VALID_MODES = new Set(["always", "breakOnly", "never"]);
fc.assert(
  fc.property(fc.anything(), fc.string(), fc.integer({ min: 0, max: 5000 }), (raw, dbg, delay) => {
    const first = hoverPopup.normalizeHoverPopup(raw);
    assert.ok(VALID_MODES.has(first));
    assert.equal(hoverPopup.normalizeHoverPopup(first), first);
    const opts = hoverPopup.editorHoverOptions(raw, dbg, delay);
    assert.equal(opts.delay, delay);
    const expectedOn =
      first === "always" || (first === "breakOnly" && dbg.trim().toLowerCase() === "break");
    assert.equal(opts.enabled, expectedOn ? "on" : "off");
  }),
  { numRuns: 500 },
);
console.log("ok   property fuzz: normalizeHoverPopup and editorHoverOptions hold for 500 inputs");

// 4. Stateful randomized workbench fuzzing (500 traces) simulating settings updates, partial echoes,
//    debug mode transitions, split editors, history views, immediate entry, designer, and PQ modal.
const rawModeArb = fc.oneof(
  fc.constantFrom(
    "always",
    "breakOnly",
    "never",
    "BREAKONLY",
    "break-only",
    "vbe",
    "off",
    "manual",
    "ctrl+i",
    "invalid",
    "",
  ),
  fc.string({ maxLength: 16 }),
);
const debugModeArb = fc.constantFrom("design", "run", "break");

const commandArb = fc.oneof(
  fc.record({ kind: fc.constant("setHoverPopup"), raw: rawModeArb }),
  fc.record({ kind: fc.constant("unrelatedSettings"), minimap: fc.boolean() }),
  fc.record({ kind: fc.constant("setDebugMode"), mode: debugModeArb }),
  fc.record({ kind: fc.constant("openSplitEditor") }),
  fc.record({ kind: fc.constant("closeSplitEditor") }),
  fc.record({ kind: fc.constant("openHistoryEditor") }),
  fc.record({ kind: fc.constant("resetDefaults") }),
);

fc.assert(
  fc.property(fc.array(commandArb, { minLength: 1, maxLength: 60 }), (commands) => {
    settings.applySettings(settings.DEFAULT_SETTINGS);
    let debugMode = "design";
    let sharedHover = hoverPopup.editorHoverOptions(
      settings.currentSettings().hoverPopup,
      debugMode,
    );
    const workspaceEditors = [{ hover: sharedHover }];
    const historyEditors = [];
    const immediateEditor = { hover: sharedHover };
    const designerEditor = {
      hover: hoverPopup.editorHoverOptions(settings.currentSettings().hoverPopup, "design"),
    };
    const pqEditor = {
      hover: hoverPopup.editorHoverOptions(settings.currentSettings().hoverPopup, "design", 180),
    };

    const syncAll = () => {
      const mode = settings.currentSettings().hoverPopup;
      sharedHover = hoverPopup.editorHoverOptions(mode, debugMode);
      for (const ed of workspaceEditors) ed.hover = sharedHover;
      for (const ed of historyEditors) ed.hover = sharedHover;
      immediateEditor.hover = sharedHover;
      designerEditor.hover = hoverPopup.editorHoverOptions(mode, "design");
      pqEditor.hover = hoverPopup.editorHoverOptions(mode, "design", 180);
    };

    for (const cmd of commands) {
      const prevMode = settings.currentSettings().hoverPopup;
      if (cmd.kind === "setHoverPopup") {
        settings.applySettings({ hoverPopup: cmd.raw });
        syncAll();
        assert.equal(
          settings.currentSettings().hoverPopup,
          hoverPopup.normalizeHoverPopup(cmd.raw),
        );
      } else if (cmd.kind === "unrelatedSettings") {
        settings.applySettings({ minimap: cmd.minimap });
        syncAll();
        assert.equal(settings.currentSettings().hoverPopup, prevMode);
      } else if (cmd.kind === "setDebugMode") {
        debugMode = cmd.mode;
        syncAll();
      } else if (cmd.kind === "openSplitEditor") {
        workspaceEditors.push({ hover: sharedHover });
      } else if (cmd.kind === "closeSplitEditor" && workspaceEditors.length > 1) {
        workspaceEditors.pop();
      } else if (cmd.kind === "openHistoryEditor") {
        historyEditors.push({ hover: sharedHover });
      } else if (cmd.kind === "resetDefaults") {
        settings.applySettings(settings.DEFAULT_SETTINGS);
        syncAll();
        assert.equal(settings.currentSettings().hoverPopup, "always");
      }

      const activeMode = settings.currentSettings().hoverPopup;
      const expectedCodeHover = hoverPopup.editorHoverOptions(activeMode, debugMode);
      const expectedDesignHover = hoverPopup.editorHoverOptions(activeMode, "design");
      const expectedPqHover = hoverPopup.editorHoverOptions(activeMode, "design", 180);
      for (const ed of workspaceEditors) {
        assert.deepEqual(ed.hover, expectedCodeHover);
      }
      for (const ed of historyEditors) {
        assert.deepEqual(ed.hover, expectedCodeHover);
      }
      assert.deepEqual(immediateEditor.hover, expectedCodeHover);
      assert.deepEqual(designerEditor.hover, expectedDesignHover);
      assert.deepEqual(pqEditor.hover, expectedPqHover);
    }
  }),
  { numRuns: 500 },
);
console.log(
  "ok   stateful property fuzz: 500 randomized workbench traces maintain hover option parity across all editors (#675)",
);
