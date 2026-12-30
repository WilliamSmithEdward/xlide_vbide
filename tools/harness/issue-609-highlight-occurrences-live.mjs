/*
 * Issue #609: "Highlight matching occurrences" (`editor.highlightOccurrences`) live verification.
 *
 * Verifies end-to-end inside a real Excel host:
 *   1. Default ON (`highlightOccurrences: true`): clicking a word paints Monaco word highlights
 *      and selecting a word paints selection-match highlights.
 *   2. Toggling the Settings modal checkbox OFF persists `"editor.highlightOccurrences": false`
 *      to `settings.json`, clears any already-painted highlights immediately (no stale selection
 *      decorations left behind), suppresses both click-word and selection highlights across all
 *      editor groups (including groups split afterwards), and survives a WebView2 reload.
 *   3. Explicit Find (`Ctrl+F`) match highlighting continues working while `highlightOccurrences`
 *      is OFF.
 *   4. Toggling back ON (via page settings path and via the `settings` API route) restores
 *      automatic occurrence and selection highlighting immediately without restarting Excel.
 *
 * Run against the debug fixture:
 *   node tools\harness\issue-609-highlight-occurrences-live.mjs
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
  "Public Sub HighlightProbeDemo()",
  "    Dim subtotal As Long",
  "    subtotal = 10",
  "    subtotal = subtotal + 5",
  "    Debug.Print subtotal",
  "End Sub",
].join("\r\n");

// Line 4: "    Dim subtotal As Long" -> "subtotal" starts at col 9, ends at col 17 (exclusive)
const SUBTOTAL_LINE = 4;
const SUBTOTAL_START_COL = 9;
const SUBTOTAL_END_COL = 17;
// Line 5: "    subtotal = 10" -> "subtotal" starts at col 5, ends at col 13 (exclusive)
const SUBTOTAL_LINE_2 = 5;
const SUBTOTAL_START_COL_2 = 5;
const SUBTOTAL_END_COL_2 = 13;

const readHighlights = async () =>
  api.ask(`(() => {
    const editors = [...document.querySelectorAll(".monaco-editor")];
    const count = (sel) => document.querySelectorAll(sel).length;
    const wordEls = [...document.querySelectorAll(".monaco-editor .wordHighlight, .monaco-editor .wordHighlightStrong, .monaco-editor .wordHighlightText")];
    const wordDetails = wordEls.slice(0, 6).map((el) => {
      const ed = el.closest(".monaco-editor");
      const group = el.closest(".editor-group");
      const tab = group?.querySelector(".tab.active")?.textContent?.trim() ?? (el.closest("#immediate-entry") ? "immediate" : "other");
      return { cls: el.className, tab, edIdx: editors.indexOf(ed), style: el.getAttribute("style") };
    });
    return {
      editors: editors.length,
      word: wordEls.length,
      selection: count(".monaco-editor .selectionHighlight"),
      find: count(".monaco-editor .findMatch, .monaco-editor .currentFindMatch"),
      wordDetails,
    };
  })()`);

const clearEmptyGroups = async () => {
  for (let attempt = 0; attempt < 8; attempt++) {
    const closed = await api.act("closeEmptyGroup").catch(() => ({ did: false }));
    if (!closed.did) {
      break;
    }
  }
};

const waitSetting = (wanted) =>
  waitFor(
    `highlightOccurrences=${wanted}`,
    async () => {
      const hostVal = (await api.settings()).highlightOccurrences;
      const pageVal = (await api.ui()).settings?.highlightOccurrences;
      return hostVal === wanted && pageVal === wanted ? { hostVal, pageVal } : null;
    },
    { budgetMs: 8000, pollMs: 150 },
  );

const originalSetting = (await api.settings()).highlightOccurrences;
const scratchName = `HighlightProbe${process.pid % 100000}`;
const scratchPane = scratchModule(api, id, scratchName);

try {
  console.log("issue #609: highlight matching occurrences\n");

  // Clean starting state: single group, default ON, disposable module open.
  await api.settings({ highlightOccurrences: true });
  await waitSetting(true);
  await clearEmptyGroups();

  await api.component("add", { kind: "module", name: scratchName, project: id });
  await api.writeModule(scratchName, PROBE_CODE, id);
  await api.pane("open", { module: scratchName, project: id });
  await waitFor(
    "scratch module rendered",
    async () => {
      const ui = await api.ui();
      return ui.statusModule === scratchName ? true : null;
    },
    { budgetMs: 8000, pollMs: 150 },
  );
  await wait(300);

  // 1. Default ON: click on word (empty selection) paints word highlights.
  check(
    "default setting is true on host and page",
    (await api.settings()).highlightOccurrences === true &&
      (await api.ui()).settings?.highlightOccurrences === true,
  );

  await api.act("select", { clear: 1, line: SUBTOTAL_LINE, column: SUBTOTAL_START_COL + 2 });
  const wordOn = await waitFor(
    "word highlights drawn on caret placement",
    async () => {
      const h = await readHighlights();
      return h.word >= 4 ? h : null;
    },
    { budgetMs: 5000, pollMs: 150 },
  ).catch(() => readHighlights());
  check(
    "when ON, placing caret on 'subtotal' highlights all occurrences",
    wordOn.word >= 4,
    JSON.stringify(wordOn),
  );

  // 2. Default ON: selecting word paints selection highlights.
  await api.act("select", {
    startLine: SUBTOTAL_LINE,
    startColumn: SUBTOTAL_START_COL,
    endLine: SUBTOTAL_LINE,
    endColumn: SUBTOTAL_END_COL,
  });
  const selOn = await waitFor(
    "selection highlights drawn on selected word",
    async () => {
      const h = await readHighlights();
      return h.selection >= 3 ? h : null;
    },
    { budgetMs: 5000, pollMs: 150 },
  ).catch(() => readHighlights());
  check(
    "when ON, selecting 'subtotal' paints selection-match highlights",
    selOn.selection >= 3,
    JSON.stringify(selOn),
  );

  // 3. Toggle OFF via real Settings modal UI while selection highlights are painted!
  await api.act("settings");
  const modalRow = await waitFor(
    "settings modal checkbox rendered",
    async () =>
      api.ask(`(() => {
        const cb = document.getElementById("setting-highlightOccurrences");
        if (!cb) return null;
        cb.scrollIntoView({ block: "center" });
        const row = cb.closest(".settings-row");
        const label = row?.querySelector(".settings-label")?.textContent ?? "";
        const desc = row?.querySelector(".settings-description")?.textContent ?? "";
        return {
          exists: true,
          checked: cb.checked,
          label,
          desc,
        };
      })()`),
    { budgetMs: 5000, pollMs: 100 },
  );
  check(
    "Settings modal shows 'Highlight matching occurrences' checked by default",
    modalRow.exists === true &&
      modalRow.checked === true &&
      modalRow.label === "Highlight matching occurrences",
    JSON.stringify(modalRow),
  );

  // Optional screenshot of the Settings modal for visual inspection.
  const shotPath = process.env.XLIDE_609_SCREENSHOT;
  if (shotPath) {
    await wait(300);
    try {
      const bytes = await api.capture("frame");
      fs.writeFileSync(shotPath, bytes);
    } catch (err) {
      console.log(`  (screenshot skipped: ${err.message})`);
    }
  }

  // Click the checkbox in the Settings modal.
  await api.ask(`(() => {
    const cb = document.getElementById("setting-highlightOccurrences");
    if (cb) cb.click();
    return true;
  })()`);
  await waitSetting(false);
  await api.act("closeDialogs");
  await wait(250);

  // Verify settings.json persistence when running under isolated preferences root.
  const prefsRoot = process.env.XLIDE_TEST_PREFERENCES_ROOT;
  if (prefsRoot) {
    const settingsFile = path.join(prefsRoot, "xlide_vbide", "settings.json");
    const raw = fs.existsSync(settingsFile) ? fs.readFileSync(settingsFile, "utf8") : "";
    const parsed = raw ? JSON.parse(raw) : {};
    check(
      'settings.json persists "editor.highlightOccurrences": false',
      parsed["editor.highlightOccurrences"] === false,
      `file=${settingsFile}, val=${JSON.stringify(parsed["editor.highlightOccurrences"])}`,
    );
  }

  // Immediate clearing: previously painted selection/word highlights must be GONE right away.
  const afterToggleOff = await readHighlights();
  check(
    "toggling OFF immediately clears previously painted word and selection highlights",
    afterToggleOff.word === 0 && afterToggleOff.selection === 0,
    JSON.stringify(afterToggleOff),
  );

  // 4. While OFF, clicking on a word paints zero highlights.
  await api.act("select", { clear: 1, line: SUBTOTAL_LINE_2, column: SUBTOTAL_START_COL_2 + 2 });
  await wait(500);
  const wordOff = await readHighlights();
  check(
    "when OFF, placing caret on 'subtotal' paints zero word/selection highlights",
    wordOff.word === 0 && wordOff.selection === 0,
    JSON.stringify(wordOff),
  );

  // 5. While OFF, selecting a word paints zero highlights.
  await api.act("select", {
    startLine: SUBTOTAL_LINE_2,
    startColumn: SUBTOTAL_START_COL_2,
    endLine: SUBTOTAL_LINE_2,
    endColumn: SUBTOTAL_END_COL_2,
  });
  await wait(500);
  const selOff = await readHighlights();
  check(
    "when OFF, selecting 'subtotal' paints zero word/selection highlights",
    selOff.word === 0 && selOff.selection === 0,
    JSON.stringify(selOff),
  );

  // 6. Tab switch and split a second editor group while OFF: neither may resurrect highlights.
  await api.pane("open", { module: "Helper", project: id });
  await wait(250);
  await api.pane("open", { module: scratchName, project: id });
  await wait(400);
  const afterTabSwitchOff = await readHighlights();
  check(
    "switching tabs while OFF does not resurrect stale word highlights",
    afterTabSwitchOff.word === 0 && afterTabSwitchOff.selection === 0,
    JSON.stringify(afterTabSwitchOff),
  );

  await api.act("split", { direction: "right" });
  await waitFor(
    "two editor groups open",
    async () => ((await api.ui()).workspace?.groups?.length ?? 0) === 2 || null,
    { budgetMs: 8000, pollMs: 150 },
  );
  await api.act("select", {
    startLine: SUBTOTAL_LINE,
    startColumn: SUBTOTAL_START_COL,
    endLine: SUBTOTAL_LINE,
    endColumn: SUBTOTAL_END_COL,
  });
  await wait(500);
  const splitOff = await readHighlights();
  check(
    "editor group split off while OFF also paints zero occurrence highlights",
    splitOff.word === 0 && splitOff.selection === 0,
    JSON.stringify(splitOff),
  );

  // 7. Explicit Find (Ctrl+F) still highlights matches while highlightOccurrences is OFF.
  await api.act("search", { query: "subtotal" });
  const findWhileOff = await waitFor(
    "Find highlights painted while highlightOccurrences is OFF",
    async () => {
      const ui = await api.ui();
      const h = await readHighlights();
      return (ui.search?.matches ?? 0) >= 5 && h.find >= 4 ? { matches: ui.search.matches, ...h } : null;
    },
    { budgetMs: 5000, pollMs: 150 },
  ).catch(async () => ({ matches: (await api.ui()).search?.matches ?? 0, ...(await readHighlights()) }));
  check(
    "explicit Find (Ctrl+F) still highlights matches while highlightOccurrences is OFF",
    findWhileOff.matches >= 5 && findWhileOff.find >= 4,
    JSON.stringify(findWhileOff),
  );
  await api.act("search", { close: 1 });
  await wait(250);

  // 8. Reload persistence: stays OFF across WebView2 page reload.
  await api.reload();
  await wait(2500);
  await clearEmptyGroups();
  await api.pane("open", { module: scratchName, project: id });
  await wait(300);
  const afterReloadSettings = await waitSetting(false);
  await api.act("select", { clear: 1, line: SUBTOTAL_LINE, column: SUBTOTAL_START_COL + 2 });
  await wait(500);
  const reloadWordOff = await readHighlights();
  check(
    "OFF setting survives WebView2 reload and keeps highlights disabled",
    afterReloadSettings.hostVal === false &&
      afterReloadSettings.pageVal === false &&
      reloadWordOff.word === 0 &&
      reloadWordOff.selection === 0,
    JSON.stringify({ afterReloadSettings, reloadWordOff }),
  );

  // 9. Toggle back ON via page path: highlights return immediately without restarting Excel.
  await api.act("select", { clear: 1, line: SUBTOTAL_LINE, column: SUBTOTAL_START_COL + 2 });
  await api.act("settings", { key: "highlightOccurrences", value: "true" });
  await waitSetting(true);
  const wordRestored = await waitFor(
    "word highlights restored immediately after toggling ON",
    async () => {
      const h = await readHighlights();
      return h.word >= 4 ? h : null;
    },
    { budgetMs: 5000, pollMs: 150 },
  ).catch(() => readHighlights());
  check(
    "toggling back ON via page restores word highlights immediately",
    wordRestored.word >= 4,
    JSON.stringify(wordRestored),
  );

  // 10. Route path (`POST settings?highlightOccurrences=false` -> `true`) works symmetrically.
  await api.act("select", {
    startLine: SUBTOTAL_LINE,
    startColumn: SUBTOTAL_START_COL,
    endLine: SUBTOTAL_LINE,
    endColumn: SUBTOTAL_END_COL,
  });
  await waitFor(
    "selection highlights active before route toggle",
    async () => ((await readHighlights()).selection >= 3 ? true : null),
    { budgetMs: 4000, pollMs: 150 },
  );
  await api.settings({ highlightOccurrences: false });
  await waitSetting(false);
  await wait(250);
  const routeOff = await readHighlights();
  check(
    "POST settings?highlightOccurrences=false clears selection highlights immediately",
    routeOff.word === 0 && routeOff.selection === 0,
    JSON.stringify(routeOff),
  );

  await api.settings({ highlightOccurrences: true });
  await waitSetting(true);
  const routeOn = await waitFor(
    "selection highlights restored via route toggle",
    async () => {
      const h = await readHighlights();
      return h.selection >= 3 ? h : null;
    },
    { budgetMs: 5000, pollMs: 150 },
  ).catch(() => readHighlights());
  check(
    "POST settings?highlightOccurrences=true restores selection highlights immediately",
    routeOn.selection >= 3,
    JSON.stringify(routeOn),
  );
} finally {
  await api.act("closeDialogs").catch(() => {});
  await api.act("search", { close: 1 }).catch(() => {});
  await api.settings({ highlightOccurrences: originalSetting }).catch(() => {});
  await scratchPane.dispose();
  await clearEmptyGroups();
}

process.exit(done());
