/*
 * Live 64-bit Excel regression suite for issue #634:
 *   "Ctrl+Right/Left arrow navigation behavior differs from Excel VBE"
 *
 * Verifies against the built native AOT add-in in a real Excel host (with isolated
 * `XLIDE_TEST_PREFERENCES_ROOT`, zero foreground-focus / SendKeys dependencies):
 *   1. Default `settings.wordNavigation` is `"wordStart"`.
 *   2. Contributor's exact indented comment line (`    'Dim dbTimetest As New dbLA5ThermalTimetest`)
 *      steps `Ctrl+Right` across `[5, 6, 10, 21, 24, 28, 48]` and `Ctrl+Left` back across
 *      `[28, 24, 21, 10, 6, 5, 1]`.
 *   3. `Ctrl+Shift+Right` selects to word starts (`col 5`, `col 6`, `col 10`).
 *   4. Deeply nested `For Each` and `If ... Then` lines land right before `For` (`col 9`) and `If` (`col 13`).
 *   5. Switching `wordNavigation` to `"wordEnd"` via the UI (`act("settings", ...)`) persists to the
 *      host settings store (`settings.json`) and switches `Ctrl+Right` stops to VS Code end-of-word
 *      `[9, 20, 23, 27, 48]`.
 *   6. Switching back to `"wordStart"` restores Windows / VBE start-of-word stops and leaves module
 *      parity intact (`api.parity(...)`).
 *
 * Run against an already-open harness Excel (`node tools\harness\issue-634-word-navigation-live.mjs`)
 * or self-contained with an isolated preferences root and disposable workbook copy:
 *   `node tools\harness\issue-634-word-navigation-live.mjs --standalone`
 */

import { execFileSync } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, readFileSync, rmSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { open, reporter, waitFor } from "./xlide-api.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, "..", "..");
const standalone = process.argv.includes("--standalone");

let spawnedPid = null;
let tempPrefsRoot = null;
let tempWorkbook = null;

if (standalone) {
  tempPrefsRoot = join(repoRoot, "artifacts", `test-prefs-634-${process.pid}`);
  tempWorkbook = join(repoRoot, "artifacts", `test-634-scratch-${process.pid}.xlsm`);
  mkdirSync(tempPrefsRoot, { recursive: true });
  copyFileSync(join(here, "fixtures", "scratch.xlsm"), tempWorkbook);

  const out = execFileSync(
    "powershell.exe",
    [
      "-NoProfile",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      join(here, "Start-Excel.ps1"),
      "-Workbook",
      tempWorkbook,
      "-Separate",
      "-Fresh",
    ],
    {
      cwd: repoRoot,
      env: { ...process.env, XLIDE_TEST_PREFERENCES_ROOT: tempPrefsRoot },
      encoding: "utf8",
      stdio: ["ignore", "pipe", "pipe"],
    },
  );
  const pidMatch = /pid=(\d+)/.exec(out);
  if (!pidMatch) {
    throw new Error(`Start-Excel.ps1 did not report a pid:\n${out}`);
  }
  spawnedPid = Number(pidMatch[1]);
}

const { check, done } = reporter();
const stamp = process.pid % 100000;
const modName = `Issue634Mod${stamp}`;

const SOURCE = [
  "Option Explicit", // 1
  "Public Sub TestNav()", // 2
  "    'Dim dbTimetest As New dbLA5ThermalTimetest", // 3
  "        For Each item In items", // 4
  "            If item > 0 Then", // 5
  "            End If", // 6
  "        Next item", // 7
  "End Sub", // 8
].join("\r\n");

try {
  const api = await open(spawnedPid ? { pid: spawnedPid } : {});
  const projectInfo = await api.project();
  const project = projectInfo.projectId;

  const readPos = async () => {
    const ui = await api.ui();
    const pos = ui.focus.host ?? ui.focus;
    return { line: pos.line, column: pos.column, status: ui.statusPosition };
  };

  const placeCaret = async (line, column) => {
    await api.caret(line, { module: modName, project, column });
    await api.act("focusEditor");
    await waitFor(`caret at ${line}:${column}`, async () => {
      const pos = await readPos();
      return pos && pos.line === line && pos.column === column ? pos : null;
    });
  };

  try {
    // 1. Default baseline on clean preferences root
    const initialSettings = await api.settings();
    check(
      "default host settings.wordNavigation is wordStart",
      initialSettings.wordNavigation === "wordStart",
      initialSettings.wordNavigation,
    );

    await api.component("add", { name: modName, kind: "module", project });
    await api.writeModule(modName, SOURCE, project);
    await api.pane("open", { module: modName, project });
    await waitFor(`${modName} active in UI`, async () => {
      const ui = await api.ui();
      return ui.focus.host?.module === modName || String(ui.focus.model ?? "").endsWith(`/${modName}`)
        ? ui
        : null;
    });

    // 2. Contributor's exact comment line (line 3): Ctrl+Right stops [5, 6, 10, 21, 24, 28, 48]
    await placeCaret(3, 1);
    const rightStops = [];
    for (let i = 0; i < 7; i++) {
      await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true });
      rightStops.push((await readPos()).column);
    }
    check(
      "live Excel Ctrl+Right stops at start of ', Dim, dbTimetest, As, New, dbLA5ThermalTimetest, and EOL",
      JSON.stringify(rightStops) === JSON.stringify([5, 6, 10, 21, 24, 28, 48]),
      rightStops,
    );

    // 3. Reverse Ctrl+Left stops [28, 24, 21, 10, 6, 5, 1]
    const leftStops = [];
    for (let i = 0; i < 7; i++) {
      await api.act("key", { code: "ArrowLeft", key: "ArrowLeft", ctrl: true });
      leftStops.push((await readPos()).column);
    }
    check(
      "live Excel Ctrl+Left reverses symmetrically across comment apostrophe and indentation",
      JSON.stringify(leftStops) === JSON.stringify([28, 24, 21, 10, 6, 5, 1]),
      leftStops,
    );

    // 4. Ctrl+Shift+Right selection stops
    await placeCaret(3, 1);
    await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true, shift: true });
    const sel1 = await readPos();
    await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true, shift: true });
    const sel2 = await readPos();
    await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true, shift: true });
    const sel3 = await readPos();
    check(
      "live Excel Ctrl+Shift+Right selects up to start of ', Dim, and dbTimetest",
      sel1.column === 5 && String(sel1.status).includes("4") &&
        sel2.column === 6 && String(sel2.status).includes("5") &&
        sel3.column === 10 && String(sel3.status).includes("9"),
      { sel1, sel2, sel3 },
    );

    // 5. Nested For Each (line 4) and If ... Then (line 5) land before keyword, not behind it
    await placeCaret(4, 1);
    await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true });
    const forPos = await readPos();
    await placeCaret(5, 1);
    await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true });
    const ifPos = await readPos();
    check(
      "live Excel nested For Each and If...Then land at start of first keyword from col 1",
      forPos.line === 4 && forPos.column === 9 && ifPos.line === 5 && ifPos.column === 13,
      { forPos, ifPos },
    );

    // 6. Switch to VS Code wordEnd through page settings act and verify host persistence + behavior
    const postRes = await api.act("settings", { key: "wordNavigation", value: "wordEnd" });
    check("UI settings act accepts wordNavigation=wordEnd", postRes.did === true, postRes);
    const echoedWordEnd = await waitFor("host settings echo wordNavigation=wordEnd", async () => {
      const s = await api.settings();
      return s.wordNavigation === "wordEnd" ? s : null;
    });
    check(
      "host persisted wordNavigation=wordEnd",
      echoedWordEnd.wordNavigation === "wordEnd",
      echoedWordEnd.wordNavigation,
    );

    const prefsRoot = tempPrefsRoot ?? process.env.XLIDE_TEST_PREFERENCES_ROOT;
    if (prefsRoot) {
      const settingsFile = join(prefsRoot, "xlide_vbide", "settings.json");
      const diskJson = existsSync(settingsFile) ? JSON.parse(readFileSync(settingsFile, "utf8")) : null;
      check(
        "settings.json on disk persisted editor.wordNavigation = wordEnd",
        diskJson?.["editor.wordNavigation"] === "wordEnd",
        diskJson?.["editor.wordNavigation"],
      );
    }

    await placeCaret(3, 1);
    const wordEndStops = [];
    for (let i = 0; i < 5; i++) {
      await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true });
      wordEndStops.push((await readPos()).column);
    }
    check(
      "live Excel wordNavigation=wordEnd restores VS Code end-of-next-word stops [9, 20, 23, 27, 48]",
      JSON.stringify(wordEndStops) === JSON.stringify([9, 20, 23, 27, 48]),
      wordEndStops,
    );

    // 7. Switch back to wordStart and verify immediate restoration + host parity
    await api.act("settings", { key: "wordNavigation", value: "wordStart" });
    await waitFor("host settings echo wordNavigation=wordStart", async () => {
      const s = await api.settings();
      return s.wordNavigation === "wordStart" ? s : null;
    });
    await placeCaret(3, 1);
    await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true });
    const restoredFirst = await readPos();
    await api.act("key", { code: "ArrowRight", key: "ArrowRight", ctrl: true });
    const restoredSecond = await readPos();
    check(
      "live Excel switching back to wordStart restores VBE stops (col 5 then col 6)",
      restoredFirst.column === 5 && restoredSecond.column === 6,
      { restoredFirst, restoredSecond },
    );

    const parity = await api.parityAll();
    check("live Excel host/surface source parity holds", parity.agreed === true, parity);
  } finally {
    try {
      await api.settings({ wordNavigation: "wordStart" });
    } catch {
      // Best-effort cleanup
    }
    try {
      await api.component("remove", { name: modName, project });
    } catch {
      // Best-effort cleanup
    }
  }
} finally {
  if (spawnedPid !== null) {
    try {
      process.kill(spawnedPid);
    } catch {
      // Already exited
    }
    // Wait briefly so Excel releases file locks before temp cleanup
    await new Promise((r) => setTimeout(r, 1500));
  }
  if (tempPrefsRoot) {
    try {
      rmSync(tempPrefsRoot, { recursive: true, force: true });
    } catch {
      // Ignore transient lock
    }
  }
  if (tempWorkbook) {
    try {
      rmSync(tempWorkbook, { force: true });
    } catch {
      // Ignore transient lock
    }
  }
}

done();
