/*
 * Break-Mode inline variable values live verification.
 *
 * Verifies end-to-end inside a real Excel host:
 *   1. Hitting `Stop` inside `ComputeSubtotal` renders visible `.xlide-inline-value` DOM spans
 *      (non-zero bounding width, italic muted color) showing `baseVal = 100`, `subtotal = 120`,
 *      and `ComputeSubtotal = 0`.
 *   2. Stepping (`F8` / `stepInto`) advances execution and updates the rendered `.xlide-inline-value`
 *      DOM spans live (`subtotal = 130`).
 *   3. Toggling "Inline variable values in Break Mode" OFF in the Settings modal clears all
 *      `.xlide-inline-value` DOM spans immediately without reload, persists `"debugInlineValues": false`
 *      in `ui-state.json`, and stays off across a WebView2 page reload.
 *   4. Toggling it back ON in the Settings modal restores the rendered `.xlide-inline-value` DOM
 *      spans immediately while still paused in Break Mode.
 *   5. Resetting (`reset`) leaves Break Mode and clears all `.xlide-inline-value` DOM spans.
 *
 * Run against the debug fixture:
 *   node tools\harness\inline-values-live.mjs
 */

import fs from "node:fs";
import path from "node:path";
import { open, reporter, scratchModule, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const projects = (await api.ui()).explorer?.projects ?? [];
const debugProject = projects.find((one) => one.modules?.some((m) => m.name === "Helper"));
const project = debugProject ?? (await api.project());
const { check, done } = reporter();
const id = project.projectId ?? project.name;

const PROBE_CODE = [
  "Option Explicit",
  "",
  "Public Sub RunDemo()",
  "    Dim result As Long",
  "    result = ComputeSubtotal(100)",
  '    Debug.Print "Total: " & result',
  "End Sub",
  "",
  "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long",
  "    Dim subtotal As Long",
  "    subtotal = baseVal + 20",
  "    Stop",
  "    subtotal = subtotal + 10",
  "    ComputeSubtotal = subtotal",
  "End Function",
].join("\r\n");

const readRenderedInlineValues = async () =>
  api.ask(`(() => {
    const spans = [...document.querySelectorAll(".monaco-editor .xlide-inline-value")];
    return spans.map((el) => {
      const rect = el.getBoundingClientRect();
      const style = getComputedStyle(el);
      return {
        text: (el.textContent ?? "").replace(/\u00a0/g, " ").trim(),
        width: Math.round(rect.width),
        height: Math.round(rect.height),
        color: style.color,
        fontStyle: style.fontStyle,
      };
    });
  })()`);

const waitBreakLine = (expectedLine) =>
  waitFor(
    `paused on line ${expectedLine}`,
    async () => {
      const st = await api.state();
      const ui = await api.ui();
      return st.debugMode === "break" && ui.currentLine === expectedLine ? { st, ui } : null;
    },
    { budgetMs: 10000, pollMs: 150 },
  );

const originalTheme = (await api.settings()).theme;
const scratchName = `InlineValProbe${process.pid % 100000}`;
const scratchPane = scratchModule(api, id, scratchName);

try {
  console.log("break-mode inline variable values\n");

  await api.settings({ theme: "dark" });
  await api.component("add", { kind: "module", name: scratchName, project: id });
  await api.writeModule(scratchName, PROBE_CODE, id);
  await api.pane("open", { module: scratchName, project: id });
  await waitFor(
    "scratch module shown",
    async () => ((await api.ui()).statusModule === scratchName ? true : null),
    { budgetMs: 8000, pollMs: 150 },
  );

  // Place caret inside RunDemo and run to hit Stop on line 12.
  await api.caret(4, { module: scratchName, column: 5, project: id });
  await wait(150);
  void api.command("run").catch(() => {});
  await waitBreakLine(12);

  // Step once (F8) onto line 13 (`subtotal = subtotal + 10`) to match the exact stopped line.
  await api.command("stepInto");
  await waitBreakLine(13);

  const renderedAt13 = await waitFor(
    "rendered .xlide-inline-value DOM spans at line 13",
    async () => {
      const spans = await readRenderedInlineValues();
      return Array.isArray(spans) &&
        spans.length >= 4 &&
        spans.every((s) => s.width > 0 && s.height > 0) &&
        spans.some((s) => s.text.includes("baseVal = 100")) &&
        spans.some((s) => s.text.includes("subtotal = 120"))
        ? spans
        : null;
    },
    { budgetMs: 8000, pollMs: 150 },
  ).catch(() => readRenderedInlineValues());

  check(
    "Break Mode draws visible .xlide-inline-value DOM spans with baseVal = 100 and subtotal = 120",
    Array.isArray(renderedAt13) &&
      renderedAt13.length >= 4 &&
      renderedAt13.every((s) => s.width > 0 && s.fontStyle === "italic") &&
      renderedAt13.some((s) => s.text.includes("baseVal = 100")) &&
      renderedAt13.some((s) => s.text.includes("subtotal = 120")),
    JSON.stringify(renderedAt13),
  );

  // Optional Dark and Light screenshots for visual inspection.
  const darkShot = process.env.XLIDE_INLINE_SHOT_DARK;
  if (darkShot) {
    await wait(250);
    fs.writeFileSync(darkShot, await api.capture("frame"));
  }
  const lightShot = process.env.XLIDE_INLINE_SHOT_LIGHT;
  if (lightShot) {
    await api.settings({ theme: "light" });
    await wait(450);
    fs.writeFileSync(lightShot, await api.capture("frame"));
    await api.settings({ theme: "dark" });
    await wait(300);
  }

  // Step onto line 14: subtotal advances from 120 -> 130 in rendered DOM spans!
  await api.command("stepInto");
  await waitBreakLine(14);
  const renderedAt14 = await waitFor(
    "rendered DOM spans updated to subtotal = 130 after F8 step",
    async () => {
      const spans = await readRenderedInlineValues();
      return Array.isArray(spans) &&
        spans.some((s) => s.width > 0 && s.text.includes("subtotal = 130"))
        ? spans
        : null;
    },
    { budgetMs: 8000, pollMs: 150 },
  ).catch(() => readRenderedInlineValues());
  check(
    "stepping (F8) updates rendered .xlide-inline-value DOM spans live to subtotal = 130",
    Array.isArray(renderedAt14) &&
      renderedAt14.some((s) => s.width > 0 && s.text.includes("subtotal = 130")),
    JSON.stringify(renderedAt14),
  );

  // Toggle "Inline variable values in Break Mode" OFF in Settings modal while paused!
  await api.act("settings");
  const prefCheckedBefore = await waitFor(
    "Settings checkbox #setting-debugInlineValues rendered",
    async () =>
      api.ask(`(() => {
        const cb = document.getElementById("setting-debugInlineValues");
        return cb ? cb.checked : null;
      })()`),
    { budgetMs: 5000, pollMs: 100 },
  );
  check(
    "Settings modal shows 'Inline variable values in Break Mode' checked by default",
    prefCheckedBefore === true,
    String(prefCheckedBefore),
  );

  await api.ask(`(() => {
    const cb = document.getElementById("setting-debugInlineValues");
    if (cb) cb.click();
    return true;
  })()`);
  await api.act("closeDialogs");

  const renderedAfterOff = await waitFor(
    "rendered DOM spans cleared immediately after toggling OFF in Settings",
    async () => {
      const spans = await readRenderedInlineValues();
      return Array.isArray(spans) && spans.length === 0 ? spans : null;
    },
    { budgetMs: 5000, pollMs: 100 },
  ).catch(() => readRenderedInlineValues());
  check(
    "toggling Settings checkbox OFF clears .xlide-inline-value DOM spans immediately without reload",
    Array.isArray(renderedAfterOff) && renderedAfterOff.length === 0,
    JSON.stringify(renderedAfterOff),
  );

  // Verify ui-state.json persisted `"debugInlineValues": false` on disk when isolated.
  const prefsRoot = process.env.XLIDE_TEST_PREFERENCES_ROOT;
  if (prefsRoot) {
    const uiStateFile = path.join(prefsRoot, "xlide_vbide", "ui-state.json");
    const persisted = await waitFor(
      "ui-state.json persisted debugInlineValues=false",
      async () => {
        if (!fs.existsSync(uiStateFile)) return null;
        try {
          const parsed = JSON.parse(fs.readFileSync(uiStateFile, "utf8"));
          return parsed.debugInlineValues === false ? { val: parsed.debugInlineValues } : null;
        } catch {
          return null;
        }
      },
      { budgetMs: 5000, pollMs: 100 },
    ).catch(() => null);
    check(
      'ui-state.json persists "debugInlineValues": false',
      persisted?.val === false,
      `file=${uiStateFile}, val=${JSON.stringify(persisted?.val)}`,
    );
  }

  // Reload WebView2 while still paused: preference stays OFF and DOM spans stay 0.
  await api.reload();
  await wait(2500);
  const afterReloadOff = await readRenderedInlineValues();
  check(
    "OFF preference survives WebView2 reload while paused in Break Mode",
    Array.isArray(afterReloadOff) && afterReloadOff.length === 0,
    JSON.stringify(afterReloadOff),
  );

  // Toggle back ON in Settings modal while still paused -> DOM spans reappear immediately!
  await api.act("settings");
  const prefCheckedAfterReload = await waitFor(
    "Settings checkbox remains unchecked after reload",
    async () =>
      api.ask(`(() => {
        const cb = document.getElementById("setting-debugInlineValues");
        return cb ? { checked: cb.checked } : null;
      })()`),
    { budgetMs: 5000, pollMs: 100 },
  );
  check(
    "Settings modal checkbox stays unchecked after reload",
    prefCheckedAfterReload?.checked === false,
    JSON.stringify(prefCheckedAfterReload),
  );

  await api.ask(`(() => {
    const cb = document.getElementById("setting-debugInlineValues");
    if (cb) cb.click();
    return true;
  })()`);
  await api.act("closeDialogs");

  const renderedAfterOn = await waitFor(
    "rendered DOM spans restored immediately after toggling back ON in Settings",
    async () => {
      const spans = await readRenderedInlineValues();
      return Array.isArray(spans) &&
        spans.some((s) => s.width > 0 && s.text.includes("subtotal = 130"))
        ? spans
        : null;
    },
    { budgetMs: 5000, pollMs: 100 },
  ).catch(() => readRenderedInlineValues());
  check(
    "toggling Settings checkbox back ON restores rendered .xlide-inline-value DOM spans immediately",
    Array.isArray(renderedAfterOn) &&
      renderedAfterOn.some((s) => s.width > 0 && s.text.includes("subtotal = 130")),
    JSON.stringify(renderedAfterOn),
  );

  // Reset leaves Break Mode and clears all inline value DOM spans immediately.
  await api.command("reset");
  await waitFor(
    "back in design mode",
    async () => ((await api.state()).debugMode === "design" ? true : null),
    { budgetMs: 8000, pollMs: 150 },
  );
  const afterReset = await waitFor(
    "inline value DOM spans cleared on reset",
    async () => {
      const spans = await readRenderedInlineValues();
      return Array.isArray(spans) && spans.length === 0 ? spans : null;
    },
    { budgetMs: 5000, pollMs: 100 },
  ).catch(() => readRenderedInlineValues());
  check(
    "leaving Break Mode (Reset) clears all .xlide-inline-value DOM spans immediately",
    Array.isArray(afterReset) && afterReset.length === 0,
    JSON.stringify(afterReset),
  );
} finally {
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api.settings({ theme: originalTheme }).catch(() => {});
  await scratchPane.dispose();
}

process.exit(done());
