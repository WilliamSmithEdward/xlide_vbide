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
  "Public Function Calculér(ByVal x As Long) As Long", // 2
  "    Calculér = x + 1", // 3
  "End Function", // 4
  "Public Sub TestNav()", // 5
  "    'Dim dbTimetest As New dbLA5ThermalTimetest", // 6
  "        For Each item In items", // 7
  "            If item > 0 Then", // 8
  "                Dim wynik As Long", // 9
  "                wynik = Calculér(1)", // 10
  "            End If", // 11
  "        Next item", // 12
  "End Sub", // 13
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

    // 2. Contributor's exact comment line (line 6): Ctrl+Right stops [5, 6, 10, 21, 24, 28, 48]
    await placeCaret(6, 1);
    const rightStops = [];
    for (let i = 0; i < 7; i++) {
      await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true });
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
      await api.act("key", { target: "editor", code: "ArrowLeft", key: "ArrowLeft", ctrl: true });
      leftStops.push((await readPos()).column);
    }
    check(
      "live Excel Ctrl+Left reverses symmetrically across comment apostrophe and indentation",
      JSON.stringify(leftStops) === JSON.stringify([28, 24, 21, 10, 6, 5, 1]),
      leftStops,
    );

    // 4. Ctrl+Shift+Right and Ctrl+Shift+Left reversible selection stops
    await placeCaret(6, 1);
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true, shift: true });
    const sel1 = await readPos();
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true, shift: true });
    const sel2 = await readPos();
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true, shift: true });
    const sel3 = await readPos();
    await api.act("key", { target: "editor", code: "ArrowLeft", key: "ArrowLeft", ctrl: true, shift: true });
    const selShrink = await readPos();
    check(
      "live Excel Ctrl+Shift+Right and Ctrl+Shift+Left expand and shrink selection symmetrically",
      sel1.column === 5 && String(sel1.status).includes("4") &&
        sel2.column === 6 && String(sel2.status).includes("5") &&
        sel3.column === 10 && String(sel3.status).includes("9") &&
        selShrink.column === 6 && String(selShrink.status).includes("5"),
      { sel1, sel2, sel3, selShrink },
    );

    // 5. Nested For Each (line 7) and If ... Then (line 8) land before keyword, not behind it
    await placeCaret(7, 1);
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true });
    const forPos = await readPos();
    await placeCaret(8, 1);
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true });
    const ifPos = await readPos();
    check(
      "live Excel nested For Each and If...Then land at start of first keyword from col 1",
      forPos.line === 7 && forPos.column === 9 && ifPos.line === 8 && ifPos.column === 13,
      { forPos, ifPos },
    );

    // 6. Accented non-ASCII identifier navigation ("                wynik = Calculér(1)", line 10)
    //    + Go to Definition from the wordStart landing position right before 'C' (col 25)!
    await placeCaret(10, 1);
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true }); // col 17 (wynik)
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true }); // col 23 (=)
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true }); // col 25 (Calculér)
    const beforeCall = await readPos();
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true }); // col 33 (()
    const afterUnicodeIdent = await readPos();
    await api.act("key", { target: "editor", code: "ArrowLeft", key: "ArrowLeft", ctrl: true }); // back to col 25
    const defRes = await waitFor("engine definition on Calculér at wordStart col 25", async () => {
      const res = await api.act("definition", { line: beforeCall.line, column: beforeCall.column });
      const line = res?.data?.[0]?.range?.startLineNumber ?? null;
      return res?.did && line === 2 ? line : null;
    });
    check(
      "live Excel navigates accented identifier Calculér as one word and Go to Definition works at wordStart landing",
      beforeCall.line === 10 && beforeCall.column === 25 &&
        afterUnicodeIdent.line === 10 && afterUnicodeIdent.column === 33 &&
        defRes === 2,
      { beforeCall, afterUnicodeIdent, defLine: defRes },
    );

    // 7. Switch to VS Code wordEnd through page settings act and verify host persistence + behavior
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

    await placeCaret(6, 1);
    const wordEndStops = [];
    for (let i = 0; i < 5; i++) {
      await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true });
      wordEndStops.push((await readPos()).column);
    }
    check(
      "live Excel wordNavigation=wordEnd restores VS Code end-of-next-word stops [9, 20, 23, 27, 48]",
      JSON.stringify(wordEndStops) === JSON.stringify([9, 20, 23, 27, 48]),
      wordEndStops,
    );

    // 8. Switch back to wordStart and verify immediate restoration + host parity
    await api.act("settings", { key: "wordNavigation", value: "wordStart" });
    await waitFor("host settings echo wordNavigation=wordStart", async () => {
      const s = await api.settings();
      return s.wordNavigation === "wordStart" ? s : null;
    });
    await placeCaret(6, 1);
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true });
    const restoredFirst = await readPos();
    await api.act("key", { target: "editor", code: "ArrowRight", key: "ArrowRight", ctrl: true });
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
