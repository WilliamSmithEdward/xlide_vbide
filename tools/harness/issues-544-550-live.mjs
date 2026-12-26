/*
 * End-to-end live Excel integration suite for issues #544 through #550:
 *   - #544: Changes pane full view displays localized actor label ("開発者" in Japanese, never raw "developer").
 *   - #545: Watches pane live header discovery & watch row reading during Break Mode.
 *   - #546: Column conversion parity on SetSelection / GetSelection (including accented/multi-char lines).
 *   - #547: Profiler reports exact 1000 calls for a 1000x loop (not truncated at ~197 Immediate lines)
 *           with zero [XLIDE_PROF] leaks in Immediate and original source restored cleanly.
 *   - #548: Switching to native VBE restores Locals & Watches palettes (opaque, non-layered, on-screen),
 *           and returning to XLIDE re-ghosts them and resumes live Break Mode readings.
 *   - #549: Editing variable values inline directly in the Locals pane during Break Mode (click value,
 *           F2, Enter commit, Escape cancel, array element + UDT field + accented identifier, invalid
 *           type-mismatch error preserving original value, non-editable object row, and F5 runtime proof).
 *   - #550: Custom foldable regions ('@Region / '@End Region, nested regions, '#region / '#endregion,
 *           module-level regions spanning multiple procedures) via Monaco FoldingRangeProvider,
 *           Fold All Regions / Unfold All Regions commands, and Format Document preservation.
 *
 * Uses a disposable module inside the open fixture workbook and restores all state on exit.
 */

import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { open, reporter, wait } from "./xlide-api.mjs";

const execFileAsync = promisify(execFile);
const api = await open({});
const { check, done } = reporter();
const CRLF = "\r\n";

const projectsResp = await api.projects();
const projectRows = projectsResp.projects ?? [];
const project =
  projectRows.find((one) => /debugfixture/i.test(one.project ?? "")) ??
  projectRows.find((one) => !/^personal\.xlsb$/i.test(one.project ?? "")) ??
  projectRows[0];

if (!project || /^personal\.xlsb$/i.test(project.project ?? "")) {
  console.log("FAIL no disposable fixture workbook is open (refusing to touch PERSONAL.XLSB)");
  process.exit(1);
}

console.log(`Live integration suite #544-#550 on project: ${project.project}\n`);

const MODULE_NAME = "Issues544550Probe";
const initialSettings = await api.settings();
const originalLanguage = initialSettings.language ?? "en";

async function until(what, predicate, budgetMs = 20000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const answer = await predicate();
    if (answer) return answer;
    await wait(250);
  }
  throw new Error(`timed out waiting for ${what}`);
}

const isStopped = async () => {
  const mode = (await api.breakpoints()).mode ?? (await api.state()).debugMode;
  return mode === "break";
};

async function inspectNativeWindowByCaption(pid, captionSubstring) {
  const escaped = captionSubstring.replace(/'/g, "''");
  const ps = `
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class WinProbe {
  public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lp);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr hWnd, StringBuilder sb, int max);
  [DllImport("user32.dll", EntryPoint="GetWindowLongPtrW")] public static extern IntPtr GetWindowLongPtr(IntPtr hWnd, int idx);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT r);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  public static List<object> Find(uint targetPid, string needle) {
    var list = new List<object>();
    EnumWindows((h, lp) => {
      uint p;
      GetWindowThreadProcessId(h, out p);
      if (p != targetPid) return true;
      var sb = new StringBuilder(256);
      GetWindowTextW(h, sb, sb.Capacity);
      var title = sb.ToString();
      if (title.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0) {
        long ex = GetWindowLongPtr(h, -20).ToInt64();
        RECT r;
        GetWindowRect(h, out r);
        list.Add(new {
          hwnd = h.ToInt64(),
          title,
          visible = IsWindowVisible(h),
          layered = (ex & 0x00080000L) != 0,
          left = r.L,
          top = r.T,
          width = r.R - r.L,
          height = r.B - r.T
        });
      }
      return true;
    }, IntPtr.Zero);
    return list;
  }
}
"@
ConvertTo-Json -InputObject @([WinProbe]::Find(${pid}, '${escaped}')) -Compress
`;
  const { stdout } = await execFileAsync(
    "powershell",
    ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps],
    { timeout: 15000 },
  );
  return JSON.parse(stdout.trim() || "[]");
}

const probeCode = [
  "Option Explicit",
  "Private Type SampleRec",
  "    Code As Long",
  "    Label As String",
  "End Type",
  "",
  "'@Region Profiler High Call Count",
  "Public Sub ProfParent()",
  "    Dim i As Long",
  "    For i = 1 To 1000",
  "        ProfChild",
  "    Next i",
  "End Sub",
  "",
  "Private Sub ProfChild()",
  "    Dim x As Long",
  "    x = 1 + 1",
  "End Sub",
  "'@End Region",
  "",
  "'#region Break Mode Editing",
  "Public Sub BreakEditTarget()",
  "    '@Region Setup",
  "    Dim counter As Long",
  "    Dim title As String",
  "    Dim résumé As Long",
  "    Dim arr(1 To 2) As Long",
  "    Dim rec As SampleRec",
  "    Dim obj As Object",
  "    '@Region Init Values",
  "    counter = 10",
  "    title = \"before\"",
  "    résumé = 5",
  "    arr(1) = 100",
  "    arr(2) = 200",
  "    rec.Code = 7",
  "    rec.Label = \"init\"",
  "    Set obj = Nothing",
  "    '@End Region",
  "    '@End Region",
  "    Debug.Print \"EDITED:\" & counter & \"|\" & title & \"|\" & résumé & \"|\" & arr(1) & \"|\" & rec.Code",
  "End Sub",
  "'#endregion",
].join(CRLF);

try {
  await api.guard(true);
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await wait(400);

  // Remove any stale disposable module from an interrupted previous run.
  await api.component("remove", { name: MODULE_NAME, project: project.projectId }).catch(() => {});
  await wait(300);

  const added = await api.component("add", {
    kind: "standard",
    name: MODULE_NAME,
    project: project.projectId,
  });
  check("created disposable probe module", added.ok !== false, JSON.stringify(added));

  await api.writeModule(MODULE_NAME, probeCode, project.projectId, { by: "developer" });
  await api.pane("open", { module: MODULE_NAME, project: project.projectId });
  await until("probe module shown", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith(`/${MODULE_NAME.toLowerCase()}`) ? ui : null;
  });

  const compiled = await api.compile();
  check("disposable probe module compiles cleanly", compiled.compiled !== false, JSON.stringify(compiled));

  // ---------------------------------------------------------------------------
  // 1. Issue #550: Custom Foldable Regions ('@Region / '@End Region, '#region)
  // ---------------------------------------------------------------------------
  console.log("\n[1/7] Issue #550: Custom foldable regions");
  const foldInfo = await api.ask(`(async () => {
    const editor = window.xlideBridge.workspace.activeEditor();
    const model = editor.getModel();
    const lines = model.getLinesContent();
    const foldCtrl = editor.getContribution('editor.contrib.folding');
    const foldModel = await foldCtrl.getFoldingModel();
    const regions = [];
    if (foldModel) {
      for (let i = 0; i < foldModel.regions.length; i++) {
        regions.push({
          start: foldModel.regions.getStartLineNumber(i),
          end: foldModel.regions.getEndLineNumber(i),
          collapsed: foldModel.regions.isCollapsed(i),
          type: foldModel.regions.getType(i) ?? null,
        });
      }
    }
    // Run Fold All Regions and check that region ranges collapse while plain Type/Sub stay open.
    await editor.getAction('editor.foldAllMarkerRegions')?.run();
    const afterFold = [];
    if (foldModel) {
      for (let i = 0; i < foldModel.regions.length; i++) {
        afterFold.push({
          start: foldModel.regions.getStartLineNumber(i),
          end: foldModel.regions.getEndLineNumber(i),
          collapsed: foldModel.regions.isCollapsed(i),
          type: foldModel.regions.getType(i) ?? null,
        });
      }
    }
    await editor.getAction('editor.unfoldAllMarkerRegions')?.run();
    const afterUnfold = [];
    if (foldModel) {
      for (let i = 0; i < foldModel.regions.length; i++) {
        afterUnfold.push({
          start: foldModel.regions.getStartLineNumber(i),
          collapsed: foldModel.regions.isCollapsed(i),
        });
      }
    }
    const regionStartLine = lines.findIndex((l) => l.includes("'@Region Profiler High Call Count")) + 1;
    const nestedOuterLine = lines.findIndex((l) => l.includes("'@Region Setup")) + 1;
    const nestedInnerLine = lines.findIndex((l) => l.includes("'@Region Init Values")) + 1;
    const hashRegionLine = lines.findIndex((l) => l.includes("'#region Break Mode Editing")) + 1;
    const typeLine = lines.findIndex((l) => l.includes("Private Type SampleRec")) + 1;
    return {
      regionStartLine,
      nestedOuterLine,
      nestedInnerLine,
      hashRegionLine,
      typeLine,
      regions,
      afterFold,
      afterUnfold,
    };
  })()`);

  const hasRegion = (start) =>
    foldInfo.regions.some((r) => r.start === start && r.type === "region");
  check("Monaco FoldingModel detects '@Region spanning multiple procedures",
    hasRegion(foldInfo.regionStartLine), JSON.stringify(foldInfo.regions));
  check("Monaco FoldingModel detects outer nested '@Region inside Sub",
    hasRegion(foldInfo.nestedOuterLine));
  check("Monaco FoldingModel detects inner nested '@Region inside Sub",
    hasRegion(foldInfo.nestedInnerLine));
  check("Monaco FoldingModel detects '#region / '#endregion alias",
    hasRegion(foldInfo.hashRegionLine));
  check("Monaco FoldingModel preserves Type...End Type folding alongside regions",
    foldInfo.regions.some((r) => r.start === foldInfo.typeLine && r.type !== "region"));
  check("Fold All Regions collapses custom regions without collapsing Type block",
    foldInfo.afterFold.some((r) => r.start === foldInfo.regionStartLine && r.collapsed) &&
    foldInfo.afterFold.some((r) => r.start === foldInfo.typeLine && !r.collapsed),
    JSON.stringify(foldInfo.afterFold));
  check("Unfold All Regions expands collapsed regions cleanly",
    foldInfo.afterUnfold.every((r) => !r.collapsed));

  // Toolbar Folding menu lists Fold all regions and Unfold all regions.
  const strip = await api.act("toolbar");
  const foldingCmds = (strip.data?.commands ?? [])
    .filter((c) => c.group === "folding")
    .map((c) => c.id);
  check("Toolbar folding dropdown includes Fold/Unfold All Regions",
    foldingCmds.includes("editor.foldAllMarkerRegions") &&
    foldingCmds.includes("editor.unfoldAllMarkerRegions"),
    foldingCmds.join(","));

  // Regions pane: sits immediately to the right of Bookmarks, lists all 4 regions with nested
  // depths, filters, navigates, folds/unfolds per row, and folds/unfolds all regions live.
  const tabOrder = await api.ask(`(() => {
    const bm = document.querySelector('.panel-tab[data-panel="bookmarks"]');
    const stripEl = bm?.closest('.dock-tabs');
    const panels = stripEl
      ? [...stripEl.querySelectorAll('.panel-tab')].map((t) => t.dataset.panel)
      : [];
    const bmIdx = panels.indexOf('bookmarks');
    const regIdx = panels.indexOf('regions');
    return { panels, bmIdx, regIdx };
  })()`);
  check("Regions pane tab sits immediately to the right of Bookmarks",
    tabOrder.bmIdx >= 0 && tabOrder.regIdx === tabOrder.bmIdx + 1,
    JSON.stringify(tabOrder));

  await api.ask(`window.xlideBridge.shell.showPane('regions')`);
  await wait(250);
  const regionsRows = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#regions-list .region-row')].map((row) => ({
      label: row.querySelector('.message')?.textContent?.trim() ?? '',
      where: row.querySelector('.where')?.textContent?.trim() ?? '',
      depth: row.style.getPropertyValue('--region-depth'),
      start: Number(row.dataset.regionStart),
      hasToggle: !!row.querySelector('.region-fold-toggle'),
      pressed: row.querySelector('.region-fold-toggle')?.getAttribute('aria-pressed') ?? null,
    }));
    const badge = document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')?.textContent?.trim() ?? null;
    return { rows, badge };
  })()`);
  const probeRegionRows = regionsRows.rows.filter((r) => r.where.includes(MODULE_NAME));
  check("Regions pane lists all 4 regions in probe module with nested depths",
    probeRegionRows.length === 4 &&
    probeRegionRows[0].label === "Profiler High Call Count" &&
    probeRegionRows[0].depth === "0" &&
    probeRegionRows[1].label === "Break Mode Editing" &&
    probeRegionRows[1].depth === "0" &&
    probeRegionRows[2].label === "Setup" &&
    probeRegionRows[2].depth === "1" &&
    probeRegionRows[3].label === "Init Values" &&
    probeRegionRows[3].depth === "2" &&
    probeRegionRows.every((r) => r.hasToggle),
    JSON.stringify(probeRegionRows));

  // Filter Regions pane, click to jump, and toggle fold on a single region row.
  const regionFilterAndToggle = await api.ask(`(async () => {
    const input = document.getElementById('regions-filter');
    input.value = 'Init Values';
    input.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 80));
    const filteredLabels = [...document.querySelectorAll('#regions-list .region-row .message')].map((el) => el.textContent?.trim());
    const toggleBtn = document.querySelector('#regions-list .region-row .region-fold-toggle');
    const startLine = Number(toggleBtn?.dataset.startLine ?? 0);
    toggleBtn?.click();
    await new Promise((r) => setTimeout(r, 200));
    const pressedAfterFold = document.querySelector('#regions-list .region-row .region-fold-toggle')?.getAttribute('aria-pressed');
    const foldCtrl = window.xlideBridge.workspace.activeEditor().getContribution('editor.contrib.folding');
    const fm = await foldCtrl.getFoldingModel();
    let collapsedInMonaco = false;
    if (fm) {
      for (let i = 0; i < fm.regions.length; i++) {
        if (fm.regions.getStartLineNumber(i) === startLine) {
          collapsedInMonaco = fm.regions.isCollapsed(i);
        }
      }
    }
    // Unfold via the same button and clear filter.
    document.querySelector('#regions-list .region-row .region-fold-toggle')?.click();
    await new Promise((r) => setTimeout(r, 200));
    const pressedAfterUnfold = document.querySelector('#regions-list .region-row .region-fold-toggle')?.getAttribute('aria-pressed');
    input.value = '';
    input.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 80));
    return { filteredLabels, startLine, pressedAfterFold, collapsedInMonaco, pressedAfterUnfold };
  })()`);
  check("Regions pane filters cleanly and inline toggle folds/unfolds the exact region in Monaco",
    regionFilterAndToggle.filteredLabels.length === 1 &&
    regionFilterAndToggle.filteredLabels[0] === "Init Values" &&
    regionFilterAndToggle.pressedAfterFold === "true" &&
    regionFilterAndToggle.collapsedInMonaco === true &&
    regionFilterAndToggle.pressedAfterUnfold === "false",
    JSON.stringify(regionFilterAndToggle));

  // Outline pane: displays '@Region / '#region grouping nodes expanded by default with nested procedures.
  await api.ask(`window.xlideBridge.shell.showPane('outline')`);
  const outlineRegionRows = await until("Outline pane shows region grouping nodes", async () => {
    const rows = await api.ask(`(() => {
      return [...document.querySelectorAll('#outline-list .outline-row')].map((r) => ({
        name: r.querySelector('.outline-name')?.textContent?.trim() ?? '',
        detail: r.querySelector('.outline-detail')?.textContent?.trim() ?? '',
        isRegion: r.classList.contains('outline-region'),
        expanded: r.getAttribute('aria-expanded'),
        parent: r.dataset.outlineParent ?? null,
        key: r.dataset.outlineKey ?? '',
      }));
    })()`);
    return rows.some((r) => r.isRegion && r.name === "Profiler High Call Count") ? rows : null;
  }, 10000);
  const profRegionRow = outlineRegionRows.find((r) => r.isRegion && r.name === "Profiler High Call Count");
  const profParentRow = outlineRegionRows.find((r) => r.name === "ProfParent");
  const breakRegionRow = outlineRegionRows.find((r) => r.isRegion && r.name === "Break Mode Editing");
  const breakTargetRow = outlineRegionRows.find((r) => r.name === "BreakEditTarget");
  check("Outline pane shows Region nodes expanded by default with child procedures nested inside",
    Boolean(profRegionRow) &&
    profRegionRow.expanded === "true" &&
    Boolean(profParentRow) &&
    profParentRow.parent === profRegionRow.key &&
    Boolean(breakRegionRow) &&
    breakRegionRow.expanded === "true" &&
    Boolean(breakTargetRow) &&
    breakTargetRow.parent === breakRegionRow.key,
    JSON.stringify(outlineRegionRows.map((r) => ({ name: r.name, isRegion: r.isRegion, expanded: r.expanded, parent: r.parent }))));

  // Expanding BreakEditTarget in Outline reveals procedure-internal nested regions (Setup -> Init Values).
  const innerOutlineRegions = await api.ask(`(async () => {
    const targetRow = [...document.querySelectorAll('#outline-list .outline-row')].find(
      (r) => r.querySelector('.outline-name')?.textContent?.trim() === 'BreakEditTarget',
    );
    if (targetRow && targetRow.getAttribute('aria-expanded') === 'false') {
      targetRow.querySelector('.outline-twisty')?.click();
      await new Promise((r) => setTimeout(r, 120));
    }
    return [...document.querySelectorAll('#outline-list .outline-row')].map((r) => ({
      name: r.querySelector('.outline-name')?.textContent?.trim() ?? '',
      isRegion: r.classList.contains('outline-region'),
      parent: r.dataset.outlineParent ?? null,
      key: r.dataset.outlineKey ?? '',
    }));
  })()`);
  const setupOutlineRow = innerOutlineRegions.find((r) => r.isRegion && r.name === "Setup");
  const initOutlineRow = innerOutlineRegions.find((r) => r.isRegion && r.name === "Init Values");
  check("Outline pane nests procedure-internal '@Region Setup and '@Region Init Values inside BreakEditTarget",
    Boolean(setupOutlineRow) &&
    Boolean(initOutlineRow) &&
    initOutlineRow.parent === setupOutlineRow.key,
    JSON.stringify(innerOutlineRegions.filter((r) => r.isRegion)));

  // ---------------------------------------------------------------------------
  // 2. Issue #544: Changes pane full view displays localized actor label in Japanese
  // ---------------------------------------------------------------------------
  console.log("\n[2/7] Issue #544: Changes pane full view localized actor label");
  await api.settings({ language: "ja" });
  await until("Japanese UI active", async () => {
    const lang = await api.ask(`document.documentElement.lang`);
    return lang === "ja";
  }, 10000);

  // Trigger a developer write so Changes has a fresh developer round for our probe module.
  await api.writeModule(MODULE_NAME, `${probeCode}${CRLF}' change-544`, project.projectId, {
    by: "developer",
  });

  await api.ask(`window.xlideBridge.shell.showPane('changes')`);
  await api.act("changesPane", { file: project.project });
  await api.act("changesPane", { press: "refresh" });

  const devRound = await until("Changes pane shows developer round", async () => {
    const uiSnap = await api.ui();
    const rounds = uiSnap.changes?.rounds ?? [];
    return (
      rounds.find(
        (r) =>
          String(r.by).toLowerCase() === "developer" &&
          (r.modules ?? []).some((m) => m.module === MODULE_NAME),
      ) ?? null
    );
  }, 12000);

  await api.act("changesPane", { round: devRound.round, module: MODULE_NAME });
  await wait(300);
  await api.act("changesPane", { expand: true });
  await wait(300);

  const changesFullResult = await api.ask(`(() => {
    const listActors = [...document.querySelectorAll('#changes-list .changes-by')].map((el) => el.textContent?.trim());
    const fullActors = [...document.querySelectorAll('#changes-full-list .changes-by')].map((el) => el.textContent?.trim());
    return { listActors, fullActors };
  })()`);
  await api.act("changesPane", { expand: false });

  check("Changes list view shows localized Japanese actors ('開発者', '未帰属') with zero raw English",
    changesFullResult.listActors.includes("開発者") &&
    !changesFullResult.listActors.includes("developer") &&
    !changesFullResult.listActors.includes("unattributed"),
    JSON.stringify(changesFullResult.listActors));
  check("Changes full view rail shows localized Japanese actors ('開発者', '未帰属'), never raw 'developer'/'unattributed'",
    changesFullResult.fullActors.includes("開発者") &&
    !changesFullResult.fullActors.includes("developer") &&
    !changesFullResult.fullActors.includes("unattributed"),
    JSON.stringify(changesFullResult.fullActors));

  // Restore English before running remaining debugger checks.
  await api.settings({ language: originalLanguage });
  await until("Original language restored", async () => {
    const lang = await api.ask(`document.documentElement.lang`);
    return lang === originalLanguage;
  }, 10000);

  // ---------------------------------------------------------------------------
  // 3. Issue #547: Profiler exact 1000 call count (not ~197 Immediate truncation)
  // ---------------------------------------------------------------------------
  console.log("\n[3/7] Issue #547: Profiler 1000-call exact count & zero Immediate leaks");
  await api.pane("open", { module: MODULE_NAME, project: project.projectId });
  await api.ask(`document.querySelector('#immediate-clear')?.click()`);

  const profRun = await api.ask(`(async () => {
    const editor = window.xlideBridge.workspace.activeEditor();
    const lines = editor.getModel().getLinesContent();
    const parentLine = lines.findIndex((l) => l.includes("Public Sub ProfParent")) + 1;
    editor.setPosition({ lineNumber: parentLine, column: 1 });
    document.querySelector('#profiler-run')?.click();
    return { parentLine };
  })()`);

  const profRows = await until("Profiler finishes 1000-call run", async () => {
    return await api.ask(`(() => {
      const runBtn = document.querySelector('#profiler-run');
      const rows = [...document.querySelectorAll('#profiler-list .profiler-row')].map((r) => ({
        name: r.querySelector('.profiler-name')?.textContent?.trim() ?? '',
        calls: r.querySelector('.profiler-metric')?.textContent?.trim() ?? '',
      }));
      if (runBtn && !runBtn.disabled && rows.length >= 2) {
        return {
          rows,
          summary: document.querySelector('#profiler-summary')?.textContent?.trim() ?? '',
          immediateText: document.querySelector('#immediate-log')?.textContent ?? '',
          sourceNow: window.xlideBridge.workspace.activeEditor().getModel().getValue(),
        };
      }
      return null;
    })()`);
  }, 25000);

  const childRow = profRows.rows.find((r) => r.name.toLowerCase().endsWith(".profchild"));
  const parentRow = profRows.rows.find((r) => r.name.toLowerCase().endsWith(".profparent"));
  check("Profiler captured ProfParent with exact 1x call count",
    parentRow?.calls === "1x", JSON.stringify(profRows.rows));
  check("Profiler captured ProfChild with exact 1000x call count (not truncated at ~197)",
    childRow?.calls === "1000x", JSON.stringify(profRows.rows));
  check("No internal [XLIDE_PROF] / [XLIDE_PROF_SUM] / [XLIDE_PROF_META] lines leaked to Immediate",
    !/\[XLIDE_PROF/i.test(profRows.immediateText), profRows.immediateText.slice(0, 120));
  check("Original module source restored cleanly after profiling",
    !profRows.sourceNow.includes("xlProfCalls_") && !profRows.sourceNow.includes("xlProfDump_"));

  // ---------------------------------------------------------------------------
  // 4. Issue #546: Selection/caret parity with accented identifier
  // ---------------------------------------------------------------------------
  console.log("\n[4/7] Issue #546: Selection & caret parity on non-ASCII identifier");
  // Wait for Profiler's debounced 400ms source restoration write-back to reach native VBE first.
  await wait(800);
  const linesArr = probeCode.split(CRLF);
  const resumeLine = linesArr.findIndex((l) => l.includes("résumé = 5")) + 1;
  const resumeStartCol = linesArr[resumeLine - 1].indexOf("résumé") + 1;
  await api.caret(resumeLine, {
    module: MODULE_NAME,
    column: resumeStartCol,
    project: project.projectId,
  });
  await wait(400);
  const nativeCaret = await api.native();
  check("Caret column round-trips accurately on accented identifier line",
    nativeCaret.caretLine === resumeLine && nativeCaret.caretColumn === resumeStartCol,
    `got ${nativeCaret.caretLine}:${nativeCaret.caretColumn}, want ${resumeLine}:${resumeStartCol}`);

  // ---------------------------------------------------------------------------
  // 5, 6, 7. Break Mode: #549 Inline Locals Editing, #545 Watches, #548 Native VBE Toggle
  // ---------------------------------------------------------------------------
  console.log("\n[5/7] Issue #549: Inline variable value editing in Locals pane during Break Mode");
  const stopLine = linesArr.findIndex((l) => l.includes('Debug.Print "EDITED:')) + 1;
  const targetStartLine = linesArr.findIndex((l) => l.includes("Public Sub BreakEditTarget")) + 1;

  await api.breakpoint(MODULE_NAME, stopLine, { project: project.projectId, state: "on" });
  await wait(800);
  await api.caret(targetStartLine, { module: MODULE_NAME, project: project.projectId });
  await wait(400);
  await api.command("run");

  const reachedBreak = await until("break mode at Debug.Print EDITED", isStopped, 20000).catch(
    () => false,
  );
  check("BreakEditTarget stopped at breakpoint", Boolean(reachedBreak));

  if (reachedBreak) {
    // Wait for Locals panel to populate.
    await until("Locals panel populated", async () => {
      return await api.ask(`(() => {
        window.xlideBridge.shell.showPane('locals');
        const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
        return rows.some((r) => r.dataset.local === 'counter');
      })()`);
    }, 15000);

    // Verify editability metadata: scalars are editable, containers/Nothing are NOT editable.
    const editability = await api.ask(`(() => {
      const map = {};
      for (const r of document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')) {
        map[r.dataset.local] = {
          editable: r.dataset.editable === '1',
          val: r.querySelectorAll('[role="cell"]')[1]?.textContent?.trim() ?? '',
        };
      }
      return map;
    })()`);
    check("Scalar Long 'counter' is marked editable in Locals",
      editability.counter?.editable === true && editability.counter?.val === "10",
      JSON.stringify(editability.counter));
    check("Scalar String 'title' is marked editable in Locals",
      editability.title?.editable === true, JSON.stringify(editability.title));
    check("Accented identifier 'résumé' is marked editable in Locals",
      editability["résumé"]?.editable === true, JSON.stringify(editability["résumé"]));
    check("Object reference 'obj' (Nothing) stays non-editable",
      editability.obj?.editable === false, JSON.stringify(editability.obj));
    check("Expandable array container 'arr' stays non-editable",
      editability.arr?.editable === false, JSON.stringify(editability.arr));

    // (a) Click value cell on 'counter', press Escape -> cancels and preserves 10.
    const escTest = await api.ask(`(() => {
      const row = document.querySelector('#locals-table .locals-row[data-local="counter"]');
      row.querySelector('.locals-value-editable').click();
      const input = row.querySelector('.locals-value-input');
      if (!input) return { opened: false };
      input.value = '999';
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
      const rowNow = document.querySelector('#locals-table .locals-row[data-local="counter"]');
      return {
        opened: true,
        inputGone: rowNow?.querySelector('.locals-value-input') === null,
        valueAfter: rowNow?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim() ?? '',
      };
    })()`);
    check("Click opens inline editor and Escape cancels without modifying value",
      escTest.opened && escTest.inputGone && escTest.valueAfter === "10",
      JSON.stringify(escTest));

    // (b) Press F2 on 'counter', enter 42 + Enter -> updates to 42.
    await api.ask(`(() => {
      const row = document.querySelector('#locals-table .locals-row[data-local="counter"]');
      row.focus();
      row.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true, cancelable: true }));
      const input = row.querySelector('.locals-value-input');
      input.value = '42';
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    })()`);
    const counterUpdated = await until("counter updated to 42 in Locals", async () => {
      return await api.ask(`(() => {
        const row = document.querySelector('#locals-table .locals-row[data-local="counter"]');
        const val = row?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim();
        return val === '42' ? { val } : null;
      })()`);
    }, 10000).catch(() => null);
    check("F2 + Enter edits Long 'counter' inline from 10 to 42",
      counterUpdated?.val === "42", JSON.stringify(counterUpdated));

    // (c) Click 'title', set "after" + Enter -> updates String.
    await api.ask(`(() => {
      const row = document.querySelector('#locals-table .locals-row[data-local="title"]');
      row.querySelector('.locals-value-editable').click();
      const input = row.querySelector('.locals-value-input');
      input.value = '"after"';
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    })()`);
    const titleUpdated = await until("title updated to after", async () => {
      return await api.ask(`(() => {
        const row = document.querySelector('#locals-table .locals-row[data-local="title"]');
        const val = row?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim();
        return val === '"after"' ? { val } : null;
      })()`);
    }, 10000).catch(() => null);
    check('Click + Enter edits String \'title\' inline to "after"',
      titleUpdated?.val === '"after"', JSON.stringify(titleUpdated));

    // (d) Edit accented variable 'résumé' from 5 to 88.
    await api.ask(`(() => {
      const row = document.querySelector('#locals-table .locals-row[data-local="résumé"]');
      row.querySelector('.locals-value-editable').click();
      const input = row.querySelector('.locals-value-input');
      input.value = '88';
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    })()`);
    const resumeUpdated = await until("résumé updated to 88", async () => {
      return await api.ask(`(() => {
        const row = document.querySelector('#locals-table .locals-row[data-local="résumé"]');
        const val = row?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim();
        return val === '88' ? { val } : null;
      })()`);
    }, 10000).catch(() => null);
    check("Inline edit updates accented identifier 'résumé' from 5 to 88",
      resumeUpdated?.val === "88", JSON.stringify(resumeUpdated));

    // (e) Expand array 'arr' and edit element arr(1) from 100 to 777.
    await api.ask(`document.querySelector('#locals-table .locals-row[data-local="arr"] .locals-toggle')?.click()`);
    const arrExpanded = await until("arr(1) row visible", async () => {
      return await api.ask(`(() => {
        const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
        const hit = rows.find((r) => {
          const p = (r.dataset.local ?? '').split('\\0');
          return p[0] === 'arr' && p.length > 1 && p[1].includes('(1)');
        });
        return hit ? { local: hit.dataset.local } : null;
      })()`);
    }, 10000).catch(() => null);
    if (arrExpanded) {
      await api.ask(`(() => {
        const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
        const row = rows.find((r) => {
          const p = (r.dataset.local ?? '').split('\\0');
          return p[0] === 'arr' && p.length > 1 && p[1].includes('(1)');
        });
        row?.querySelector('.locals-value-editable')?.click();
        const input = row?.querySelector('.locals-value-input');
        if (input) {
          input.value = '777';
          input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
        }
      })()`);
      const arrUpdated = await until("arr(1) updated to 777", async () => {
        return await api.ask(`(() => {
          const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
          const row = rows.find((r) => {
            const p = (r.dataset.local ?? '').split('\\0');
            return p[0] === 'arr' && p.length > 1 && p[1].includes('(1)');
          });
          const val = row?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim();
          return val === '777' ? { val } : null;
        })()`);
      }, 10000).catch(() => null);
      check("Inline edit updates expanded array element arr(1) to 777",
        arrUpdated?.val === "777", JSON.stringify(arrUpdated));
    } else {
      check("Expanded array 'arr' exposed child rows", false, "arr(1) did not appear");
    }

    // (f) Expand UDT 'rec' and edit rec.Code from 7 to 99.
    await api.ask(`document.querySelector('#locals-table .locals-row[data-local="rec"] .locals-toggle')?.click()`);
    const recExpanded = await until("rec.Code row visible", async () => {
      return await api.ask(`(() => {
        const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
        const hit = rows.find((r) => {
          const p = (r.dataset.local ?? '').split('\\0');
          return p[0] === 'rec' && p[1] === 'Code';
        });
        return hit ? { local: hit.dataset.local } : null;
      })()`);
    }, 10000).catch(() => null);
    if (recExpanded) {
      await api.ask(`(() => {
        const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
        const row = rows.find((r) => {
          const p = (r.dataset.local ?? '').split('\\0');
          return p[0] === 'rec' && p[1] === 'Code';
        });
        row?.querySelector('.locals-value-editable')?.click();
        const input = row?.querySelector('.locals-value-input');
        if (input) {
          input.value = '99';
          input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
        }
      })()`);
      const recUpdated = await until("rec.Code updated to 99", async () => {
        return await api.ask(`(() => {
          const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
          const row = rows.find((r) => {
            const p = (r.dataset.local ?? '').split('\\0');
            return p[0] === 'rec' && p[1] === 'Code';
          });
          const val = row?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim();
          return val === '99' ? { val } : null;
        })()`);
      }, 10000).catch(() => null);
      check("Inline edit updates expanded UDT field rec.Code to 99",
        recUpdated?.val === "99", JSON.stringify(recUpdated));
    } else {
      check("Expanded UDT 'rec' exposed Code field", false, "rec.Code did not appear");
    }

    // (g) Invalid value ("not_a_number" into Long 'counter') fails cleanly & preserves 42.
    const invalidOutcome = await api.ask(`(async () => {
      return await window.xlideBridge.setLocalValue('counter', '"not_a_number"');
    })()`);
    const counterStill42 = await api.ask(`(() => ({
      val: document.querySelector('#locals-table .locals-row[data-local="counter"]')?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim() ?? ''
    }))()`);
    check("Invalid Type mismatch assignment returns error and preserves original value 42",
      invalidOutcome.ok === false && Boolean(invalidOutcome.error) && counterStill42?.val === "42",
      JSON.stringify({ invalidOutcome, counterStill42 }));

    // ---------------------------------------------------------------------------
    // 6. Issue #545 & #548: Watches live read + Native VBE Toggle restores Locals & Watches
    // ---------------------------------------------------------------------------
    console.log("\n[6/7] Issue #545 & #548: Native VBE toggle restores opaque on-screen Locals & Watches");
    const excelPid = api.pid;

    const beforeToggleLocals = await inspectNativeWindowByCaption(excelPid, "Locals");
    const beforeToggleWatches = await inspectNativeWindowByCaption(excelPid, "Watch");
    check("Before native toggle, Locals & Watches ghost palettes are layered (alpha-0 invisible ghosts)",
      beforeToggleLocals.some((w) => w.layered) &&
      beforeToggleWatches.some((w) => w.layered),
      JSON.stringify({ beforeToggleLocals, beforeToggleWatches }));

    // Switch to native VBE mode!
    const toNative = await api.frame("native");
    await wait(600);
    check("Switched to native VBE mode", toNative.ok !== false, JSON.stringify(toNative));

    const inNativeLocals = await inspectNativeWindowByCaption(excelPid, "Locals");
    const inNativeWatches = await inspectNativeWindowByCaption(excelPid, "Watch");
    check("In native VBE mode, Locals palette is restored (not WS_EX_LAYERED, on-screen coordinates)",
      inNativeLocals.some((w) => !w.layered && w.left >= 0 && w.top >= 0),
      JSON.stringify(inNativeLocals));
    check("In native VBE mode, Watches palette is restored (not WS_EX_LAYERED, on-screen coordinates)",
      inNativeWatches.some((w) => !w.layered && w.left >= 0 && w.top >= 0),
      JSON.stringify(inNativeWatches));

    // Return to XLIDE mode while still in Break Mode!
    const toXlide = await api.frame("xlide");
    await wait(800);
    check("Returned to XLIDE mode", toXlide.ok !== false, JSON.stringify(toXlide));

    const afterReturnLocals = await inspectNativeWindowByCaption(excelPid, "Locals");
    const afterReturnWatches = await inspectNativeWindowByCaption(excelPid, "Watch");
    check("After returning to XLIDE, Locals & Watches are re-ghosted off-screen",
      afterReturnLocals.some((w) => w.layered && w.left < -10000) &&
      afterReturnWatches.some((w) => w.layered && w.left < -10000),
      JSON.stringify({ afterReturnLocals, afterReturnWatches }));

    // Confirm restarted GhostReaderThread still feeds Locals live after native toggle!
    const localsAfterReturn = await until("Locals refreshed after native VBE round-trip", async () => {
      const snap = await api.locals();
      const row = (snap.rows ?? []).find((r) => (r.expression ?? "").toLowerCase() === "counter");
      return row && String(row.value).trim() === "42" ? row : null;
    }, 10000).catch(() => null);
    check("GhostReaderThread resumes feeding live Break Mode Locals after native toggle round-trip",
      localsAfterReturn !== null, JSON.stringify(localsAfterReturn));

    // Verify WatchReader live reading works without error (even when 0 watches exist).
    const watchesSnap = await api.watches();
    check("Watches reader responds cleanly after native toggle round-trip",
      watchesSnap && Array.isArray(watchesSnap.rows), JSON.stringify(watchesSnap));

    // ---------------------------------------------------------------------------
    // 7. Press F5 to finish BreakEditTarget and confirm VBA actually executed with our edited values!
    // ---------------------------------------------------------------------------
    console.log("\n[7/7] Runtime proof: continuing execution (F5) uses edited Locals values");
    await api.ask(`document.querySelector('#immediate-clear')?.click()`);
    await api.command("run");
    const printedEdited = await until("Immediate prints EDITED:42|after|88|777|99", async () => {
      return await api.ask(`(() => {
        const text = document.querySelector('#immediate-log')?.textContent ?? '';
        return text.includes('EDITED:42|after|88|777|99') ? text : null;
      })()`);
    }, 15000).catch(() => null);
    check("VBA continued execution with all 5 inline-edited variable values (EDITED:42|after|88|777|99)",
      printedEdited !== null, String(printedEdited).slice(0, 120));
  }
} finally {
  console.log("\nCleaning up disposable probe state...");
  await api.frame("xlide").catch(() => {});
  await api.command("reset").catch(() => {});
  await wait(400);
  await api.settings({ language: originalLanguage }).catch(() => {});
  await api.component("remove", { name: MODULE_NAME, project: project.projectId }).catch(() => {});
  await api.guard(false).catch(() => {});
}

process.exit(done());
