/*
 * Live Excel regression and parity harness for issue #573:
 * Yellow current-statement marker must stay on the true executing statement when
 * clicking "Show" in VBE7's native Call Stack dialog (same module or cross-module),
 * navigating via GoTo/tabs during Break Mode, or attempting an invalid Set Next Statement,
 * while moving cleanly on real execution steps (Step Into, Set Next Statement, Reset).
 *
 * Run against DebugFixture.xlsm:
 *   powershell -File tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\DebugFixture.xlsm
 *   node tools\harness\issue-573-callstack-marker-live.mjs
 */

import { execFile } from "node:child_process";
import { open, reporter, wait } from "./xlide-api.mjs";

const CRLF = "\r\n";
const { check, done } = reporter();

async function until(what, pred, budgetMs = 15000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const val = await pred();
    if (val) return val;
    await wait(150);
  }
  throw new Error(`Timed out waiting for ${what}`);
}

const api = await open({ project: "DebugFixture.xlsm" });
const project = await api.project("DebugFixture.xlsm");
const pid = Number(api.pid || process.env.XLIDE_PID || 0);
if (!pid) {
  throw new Error("Could not determine Excel PID for native Call Stack dialog helper.");
}

const isBreak = async () =>
  ((await api.breakpoints()).mode ?? (await api.state()).debugMode) === "break";

/**
 * Waits for VBE7's visible native #32770 Call Stack dialog belonging to `pid`, selects the
 * frame matching `matchSubstring`, and invokes its Show button.
 */
function clickNativeCallStackShow(matchSubstring) {
  const safeMatch = String(matchSubstring).replace(/[^A-Za-z0-9_.]/g, "");
  const ps = `
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class NativeCs573Helper {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassNameW(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")] public static extern IntPtr SendMessageW(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessageW(IntPtr hWnd, uint msg, IntPtr wParam, StringBuilder lParam);
    [DllImport("user32.dll")] public static extern bool PostMessageW(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] public static extern int GetDlgCtrlID(IntPtr hWnd);

    public static string GetClass(IntPtr h) {
        var sb = new StringBuilder(128);
        GetClassNameW(h, sb, sb.Capacity);
        return sb.ToString();
    }

    public static string TryShow(uint targetPid, string match) {
        IntPtr foundDlg = IntPtr.Zero;
        IntPtr foundLb = IntPtr.Zero;
        IntPtr foundShow = IntPtr.Zero;
        EnumWindows((h, l) => {
            if (!IsWindowVisible(h)) return true;
            uint p; GetWindowThreadProcessId(h, out p);
            if (p != targetPid) return true;
            if (GetClass(h) != "#32770") return true;
            IntPtr lb = IntPtr.Zero;
            IntPtr showBtn = IntPtr.Zero;
            EnumChildWindows(h, (c, cl) => {
                var cls = GetClass(c);
                if (cls.Equals("ListBox", StringComparison.OrdinalIgnoreCase)) lb = c;
                else if (cls.Equals("Button", StringComparison.OrdinalIgnoreCase)) {
                    int id = GetDlgCtrlID(c);
                    if (id == 1) showBtn = c;
                    else if (showBtn == IntPtr.Zero && id != 2 && id != 9) showBtn = c;
                }
                return true;
            }, IntPtr.Zero);
            if (lb != IntPtr.Zero && showBtn != IntPtr.Zero) {
                foundDlg = h; foundLb = lb; foundShow = showBtn;
                return false;
            }
            return true;
        }, IntPtr.Zero);

        if (foundDlg == IntPtr.Zero) return null;
        int count = (int)SendMessageW(foundLb, 0x018B, IntPtr.Zero, IntPtr.Zero);
        if (count <= 0) return null;
        var items = new List<string>();
        int targetIdx = -1;
        for (int i = 0; i < count; i++) {
            int len = (int)SendMessageW(foundLb, 0x018A, (IntPtr)i, IntPtr.Zero);
            var sb = new StringBuilder(len + 4);
            SendMessageW(foundLb, 0x0189, (IntPtr)i, sb);
            var txt = sb.ToString();
            items.Add(txt);
            if (targetIdx < 0 && txt.IndexOf(match, StringComparison.OrdinalIgnoreCase) >= 0) targetIdx = i;
        }
        if (targetIdx < 0) return "NO_MATCH:" + string.Join("|", items);
        SendMessageW(foundLb, 0x0186, (IntPtr)targetIdx, IntPtr.Zero);
        int lbId = GetDlgCtrlID(foundLb);
        SendMessageW(foundDlg, 0x0111, (IntPtr)((1 << 16) | (lbId & 0xFFFF)), foundLb);
        int btnId = GetDlgCtrlID(foundShow);
        PostMessageW(foundDlg, 0x0111, (IntPtr)(btnId & 0xFFFF), foundShow);
        return "SHOWED[" + targetIdx + "]=" + items[targetIdx];
    }
}
'@
$deadline = (Get-Date).AddSeconds(12)
while ((Get-Date) -lt $deadline) {
    $res = [NativeCs573Helper]::TryShow(${pid}, '${safeMatch}')
    if ($res) { Write-Output $res; exit 0 }
    Start-Sleep -Milliseconds 30
}
Write-Output 'TIMEOUT'
exit 1
`;
  return new Promise((resolve) => {
    execFile(
      "powershell",
      ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
      { timeout: 20000 },
      (err, stdout, stderr) => {
        resolve({ ok: !err, stdout: stdout.trim(), stderr: stderr.trim() });
      },
    );
  });
}

async function nativeCallStackShow(matchSubstring) {
  const watcher = clickNativeCallStackShow(matchSubstring);
  await wait(120);
  await api.command("callStack");
  const result = await watcher;
  await wait(500);
  return result;
}

async function readCallStackRows() {
  return await api.ask(`(() => {
    const list = document.getElementById('callstack-list');
    if (!list) return [];
    return [...list.querySelectorAll('.bookmark-row')].map((r) => ({
      text: (r.textContent || '').replace(/\\s+/g, ' ').trim(),
      active: r.classList.contains('current') || r.getAttribute('aria-current') === 'location',
      frameIndex: r.dataset.csI ?? null,
    }));
  })()`);
}

function caretLineFrom(ui) {
  const m = /Ln\s+(\d+)/i.exec(String(ui.statusPosition ?? ""));
  return m ? Number(m[1]) : null;
}

const MOD_MAIN = "ModRepro573";
const MOD_CALLER = "ModCaller573";

// Exact line numbers from issue #573 (no Option Explicit) plus line 12 for SetNextStatement.
const MAIN_CODE = [
  "Sub ProcA()",
  "    ProcB",
  "End Sub",
  "",
  "Sub ProcB()",
  "    ProcC",
  "End Sub",
  "",
  "Sub ProcC()",
  "    Stop",
  '    Debug.Print "C"',
  '    Debug.Print "C2"',
  "End Sub",
].join(CRLF);

const CALLER_CODE = [
  "Sub OuterEntry()",
  "    Dim outerVar As Long",
  "    outerVar = 777",
  "    ModRepro573.ProcB",
  "End Sub",
].join(CRLF);

const initSettings = await api.settings();

try {
  await api.act("closeDialogs").catch(() => {});
  await api.guard(true);
  await api.command("reset").catch(() => {});
  await wait(300);

  // Set up disposable modules
  await api.component("remove", { name: MOD_MAIN, project: project.projectId }).catch(() => {});
  await api.component("remove", { name: MOD_CALLER, project: project.projectId }).catch(() => {});
  await api.component("add", { name: MOD_MAIN, kind: "standard", project: project.projectId });
  await api.component("add", { name: MOD_CALLER, kind: "standard", project: project.projectId });
  await api.writeModule(MOD_MAIN, MAIN_CODE, project.projectId, { by: "developer" });
  await api.writeModule(MOD_CALLER, CALLER_CODE, project.projectId, { by: "developer" });
  await wait(400);

  // Ensure Call Stack pane is open so DOM rows are live
  await api.ask(`document.querySelector('[data-panel-tab="callstack"]')?.click()`).catch(() => {});

  // =========================================================================
  // SUITE 1: Exact issue #573 repro in callStackMode = "current"
  // =========================================================================
  console.log("\n--- Suite 1: callStackMode=current, same-module Native Call Stack Show ---");
  await api.settings({ callStackMode: "current" });
  await api.pane("open", { module: MOD_MAIN, project: project.projectId });
  await api.caret(2, { module: MOD_MAIN, project: project.projectId });
  await wait(400);
  await api.command("run");
  await until("Suite 1 break mode", isBreak);
  await until("Suite 1 marker on line 10", async () => (await api.ui()).currentLine === 10, 8000);

  const s1BeforeUi = await api.ui();
  const s1BeforeRows = await readCallStackRows();
  check(
    "S1.1 Initial break stops at line 10 with Call Stack showing ProcC:10",
    s1BeforeUi.currentLine === 10 &&
      caretLineFrom(s1BeforeUi) === 10 &&
      s1BeforeRows.length === 1 &&
      s1BeforeRows[0].text.includes("ProcC") &&
      s1BeforeRows[0].text.includes(":10"),
    JSON.stringify({ line: s1BeforeUi.currentLine, pos: s1BeforeUi.statusPosition, rows: s1BeforeRows }),
  );

  // Click Native Call Stack -> Select ProcB -> Show
  const w1 = await nativeCallStackShow("ProcB");
  check("S1.2 Native Call Stack Show succeeded on ProcB", w1.ok && w1.stdout.includes("ProcB"), JSON.stringify(w1));

  const s1AfterShowUi = await api.ui();
  const s1AfterShowRows = await readCallStackRows();
  check(
    "S1.3 Caret moves to ProcB line 6 while yellow marker STAYS on line 10",
    caretLineFrom(s1AfterShowUi) === 6 && s1AfterShowUi.currentLine === 10,
    JSON.stringify({ currentLine: s1AfterShowUi.currentLine, pos: s1AfterShowUi.statusPosition }),
  );
  check(
    "S1.4 Current-mode Call Stack STAYS ProcC:10 (not corrupted to ProcB:6)",
    s1AfterShowRows.length === 1 &&
      s1AfterShowRows[0].text.includes("ProcC") &&
      s1AfterShowRows[0].text.includes(":10") &&
      !s1AfterShowRows[0].text.includes("ProcB"),
    JSON.stringify(s1AfterShowRows),
  );

  // Issue #573 explicitly noted the marker was still wrong 4 seconds later: verify stability!
  await wait(4100);
  const s1SteadyUi = await api.ui();
  check(
    "S1.5 After 4s of steady polling, yellow marker stays on line 10 and caret stays on line 6",
    s1SteadyUi.currentLine === 10 && caretLineFrom(s1SteadyUi) === 6,
    JSON.stringify({ currentLine: s1SteadyUi.currentLine, pos: s1SteadyUi.statusPosition }),
  );

  // Show ProcA (line 2), then back to ProcC (line 10), then ProcB (line 6) again
  const w1A = await nativeCallStackShow("ProcA");
  const s1AUi = await api.ui();
  check(
    "S1.6 Native Call Stack Show on ProcA moves caret to line 2 and keeps marker on line 10",
    w1A.ok && caretLineFrom(s1AUi) === 2 && s1AUi.currentLine === 10,
    JSON.stringify({ w: w1A.stdout, currentLine: s1AUi.currentLine, pos: s1AUi.statusPosition }),
  );

  const w1C = await nativeCallStackShow("ProcC");
  const s1CUi = await api.ui();
  check(
    "S1.7 Native Call Stack Show back on ProcC returns caret to line 10 with marker on line 10",
    w1C.ok && caretLineFrom(s1CUi) === 10 && s1CUi.currentLine === 10,
    JSON.stringify({ w: w1C.stdout, currentLine: s1CUi.currentLine, pos: s1CUi.statusPosition }),
  );

  // Jump to ProcB (line 6), then press F8 (Step Into)
  await nativeCallStackShow("ProcB");
  await api.command("stepInto");
  await until("Suite 1 F8 lands on line 11", async () => (await api.ui()).currentLine === 11, 8000);
  await wait(300);
  const s1StepUi = await api.ui();
  const s1StepRows = await readCallStackRows();
  check(
    "S1.8 F8 after Native Call Stack Show advances marker, caret, and Call Stack to ProcC:11",
    s1StepUi.currentLine === 11 &&
      caretLineFrom(s1StepUi) === 11 &&
      s1StepRows.length === 1 &&
      s1StepRows[0].text.includes("ProcC") &&
      s1StepRows[0].text.includes(":11"),
    JSON.stringify({ line: s1StepUi.currentLine, pos: s1StepUi.statusPosition, rows: s1StepRows }),
  );

  await api.command("reset");
  await until("Suite 1 reset to design", async () => !(await isBreak()));
  await wait(300);

  // =========================================================================
  // SUITE 2: callStackMode = "fullChain" + same-module & cross-module callers
  // =========================================================================
  console.log("\n--- Suite 2: callStackMode=fullChain, same-module and cross-module callers ---");
  await api.settings({ callStackMode: "fullChain" });
  await api.pane("open", { module: MOD_CALLER, project: project.projectId });
  await api.caret(2, { module: MOD_CALLER, project: project.projectId });
  await wait(400);
  await api.command("run");
  await until("Suite 2 break mode", isBreak);
  await until("Suite 2 marker on line 10", async () => (await api.ui()).currentLine === 10, 8000);
  await wait(400);

  const s2BeforeRows = await readCallStackRows();
  check(
    "S2.1 Full-chain Call Stack shows ProcC:10 at top with ProcB and OuterEntry callers",
    s2BeforeRows.length >= 3 &&
      s2BeforeRows[0].text.includes("ProcC") &&
      s2BeforeRows[0].text.includes(":10") &&
      s2BeforeRows.some((r) => r.text.includes("ProcB")) &&
      s2BeforeRows.some((r) => r.text.includes("OuterEntry")),
    JSON.stringify(s2BeforeRows),
  );

  // Same-module caller ProcB via Native Call Stack -> Show
  const w2B = await nativeCallStackShow("ProcB");
  const s2BUi = await api.ui();
  const s2BRows = await readCallStackRows();
  check(
    "S2.2 Full-chain: Native Show on ProcB moves caret to 6, keeps yellow marker on 10, keeps top row ProcC:10",
    w2B.ok &&
      caretLineFrom(s2BUi) === 6 &&
      s2BUi.currentLine === 10 &&
      s2BRows[0].text.includes("ProcC") &&
      s2BRows[0].text.includes(":10") &&
      s2BRows.some((r) => r.text.includes("ProcB") && r.text.includes(":6")),
    JSON.stringify({ line: s2BUi.currentLine, pos: s2BUi.statusPosition, rows: s2BRows }),
  );

  // Cross-module caller ModCaller573.OuterEntry via Native Call Stack -> Show
  const w2Outer = await nativeCallStackShow("OuterEntry");
  const s2OuterUi = await api.ui();
  const s2OuterSync = await api.inSync();
  const s2OuterRows = await readCallStackRows();
  const s2OuterLocals = await api.locals();
  check(
    "S2.3 Cross-module Native Show switches surface to ModCaller573 line 4 with NO fake yellow marker",
    w2Outer.ok &&
      s2OuterUi.statusModule === MOD_CALLER &&
      s2OuterSync.agreed &&
      caretLineFrom(s2OuterUi) === 4 &&
      s2OuterUi.currentLine === null,
    JSON.stringify({
      mod: s2OuterUi.statusModule,
      pos: s2OuterUi.statusPosition,
      currentLine: s2OuterUi.currentLine,
      sync: s2OuterSync,
    }),
  );
  check(
    "S2.4 Cross-module Native Show preserves top row ProcC:10 and updates OuterEntry:4 + Locals",
    s2OuterRows[0].text.includes("ProcC") &&
      s2OuterRows[0].text.includes(":10") &&
      s2OuterRows.some((r) => r.text.includes("OuterEntry") && r.text.includes(":4")) &&
      (s2OuterLocals.rows ?? []).some((r) => String(r.expression).toLowerCase() === "outervar" && String(r.value).trim() === "777"),
    JSON.stringify({ rows: s2OuterRows, locals: s2OuterLocals.rows }),
  );

  // Switch back to ModRepro573 tab in XLIDE -> yellow marker immediately reappears on line 10!
  await api.pane("open", { module: MOD_MAIN, project: project.projectId });
  await wait(400);
  const s2TabBackUi = await api.ui();
  check(
    "S2.5 Switching tab back to ModRepro573 immediately restores yellow marker on line 10",
    s2TabBackUi.statusModule === MOD_MAIN && s2TabBackUi.currentLine === 10,
    JSON.stringify({ mod: s2TabBackUi.statusModule, currentLine: s2TabBackUi.currentLine }),
  );

  // Switch tab to ModCaller573 -> yellow marker clears cleanly
  await api.pane("open", { module: MOD_CALLER, project: project.projectId });
  await wait(400);
  const s2TabAwayUi = await api.ui();
  check(
    "S2.6 Switching tab to ModCaller573 hides yellow marker cleanly (no fake marker)",
    s2TabAwayUi.statusModule === MOD_CALLER && s2TabAwayUi.currentLine === null,
    JSON.stringify({ mod: s2TabAwayUi.statusModule, currentLine: s2TabAwayUi.currentLine }),
  );

  // Show Next Statement returns to ModRepro573 line 10
  await api.command("showNextStatement");
  await wait(500);
  const s2ShowNextUi = await api.ui();
  check(
    "S2.7 Show Next Statement returns surface and caret to ModRepro573 line 10 with marker on 10",
    s2ShowNextUi.statusModule === MOD_MAIN &&
      caretLineFrom(s2ShowNextUi) === 10 &&
      s2ShowNextUi.currentLine === 10,
    JSON.stringify({ mod: s2ShowNextUi.statusModule, pos: s2ShowNextUi.statusPosition, line: s2ShowNextUi.currentLine }),
  );

  // GoTo during Break Mode (line 2 in ProcA) must NOT move yellow marker or corrupt Call Stack
  await api.caret(2, { module: MOD_MAIN, project: project.projectId });
  await wait(600);
  const s2GoToUi = await api.ui();
  const s2GoToRows = await readCallStackRows();
  check(
    "S2.8 GoTo(line 2) in Break Mode keeps yellow marker on line 10 and Call Stack top row on ProcC:10",
    s2GoToUi.currentLine === 10 &&
      s2GoToRows[0].text.includes("ProcC") &&
      s2GoToRows[0].text.includes(":10"),
    JSON.stringify({ line: s2GoToUi.currentLine, pos: s2GoToUi.statusPosition, rows: s2GoToRows }),
  );

  // =========================================================================
  // SUITE 3: SetNextStatement (valid same-proc vs invalid cross-proc) + cross-module F8
  // =========================================================================
  console.log("\n--- Suite 3: SetNextStatement valid/invalid and cross-module F8 ---");

  // Valid SetNextStatement to line 12 (Debug.Print "C2" inside ProcC)
  await api.caret(12, { module: MOD_MAIN, project: project.projectId });
  await wait(300);
  const snsValid = await api.command("setNextStatement");
  await until("Suite 3 valid SetNextStatement lands on line 12", async () => (await api.ui()).currentLine === 12, 8000);
  await wait(300);
  const s3ValidUi = await api.ui();
  const s3ValidRows = await readCallStackRows();
  check(
    "S3.1 Valid SetNextStatement within ProcC moves yellow marker and Call Stack to line 12",
    snsValid.ran &&
      s3ValidUi.currentLine === 12 &&
      s3ValidRows[0].text.includes("ProcC") &&
      s3ValidRows[0].text.includes(":12"),
    JSON.stringify({ snsValid, line: s3ValidUi.currentLine, rows: s3ValidRows }),
  );

  // Invalid SetNextStatement to line 6 (ProcB - different procedure!): VBE refuses, marker stays on 12!
  await api.caret(6, { module: MOD_MAIN, project: project.projectId });
  await wait(300);
  await api.command("setNextStatement");
  await wait(800);
  const s3InvalidUi = await api.ui();
  check(
    "S3.2 Refused SetNextStatement in another procedure (ProcB:6) leaves yellow marker on line 12",
    s3InvalidUi.currentLine === 12,
    JSON.stringify({ line: s3InvalidUi.currentLine, pos: s3InvalidUi.statusPosition }),
  );

  // Jump cross-module to OuterEntry via Native Call Stack Show, then F8 steps ProcC (12 -> 13 End Sub)
  await nativeCallStackShow("OuterEntry");
  const s3BeforeCrossStep = await api.ui();
  await api.command("stepInto");
  await until(
    "Suite 3 cross-module F8 returns to ModRepro573 line 13",
    async () => {
      const u = await api.ui();
      return u.statusModule === MOD_MAIN && u.currentLine === 13;
    },
    8000,
  );
  const s3AfterCrossStep = await api.ui();
  check(
    "S3.3 F8 while viewing cross-module caller returns to ModRepro573 and advances marker 12 -> 13",
    s3BeforeCrossStep.statusModule === MOD_CALLER &&
      s3BeforeCrossStep.currentLine === null &&
      s3AfterCrossStep.statusModule === MOD_MAIN &&
      s3AfterCrossStep.currentLine === 13 &&
      caretLineFrom(s3AfterCrossStep) === 13,
    JSON.stringify({ before: s3BeforeCrossStep.statusModule, after: s3AfterCrossStep.statusModule, line: s3AfterCrossStep.currentLine }),
  );

  // Wait for full-chain Call Stack to refresh for line 13, then click OuterEntry directly
  // in XLIDE's docked Call Stack pane and alternate with Native Call Stack Show.
  await until(
    "Suite 3 full-chain Call Stack refreshed for line 13",
    async () => {
      const rows = await readCallStackRows();
      return (
        rows.length >= 3 &&
        rows[0].text.includes("ProcC") &&
        rows[0].text.includes(":13") &&
        rows.some((r) => r.text.includes("OuterEntry"))
      );
    },
    8000,
  );
  await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#callstack-list .bookmark-row')];
    const outer = rows.find((r) => (r.textContent || '').includes('OuterEntry'));
    outer?.click();
  })()`);
  await until(
    "Suite 3 docked Call Stack jump lands on ModCaller573",
    async () => (await api.ui()).statusModule === MOD_CALLER,
    6000,
  );
  await wait(250);
  const s3DockedClickUi = await api.ui();
  const s3DockedRows = await readCallStackRows();
  check(
    "S3.4 Clicking OuterEntry in XLIDE Call Stack pane matches Native Show (ModCaller573:4, no fake marker)",
    s3DockedClickUi.statusModule === MOD_CALLER &&
      caretLineFrom(s3DockedClickUi) === 4 &&
      s3DockedClickUi.currentLine === null &&
      s3DockedRows.some((r) => r.text.includes("OuterEntry") && r.active),
    JSON.stringify({
      mod: s3DockedClickUi.statusModule,
      pos: s3DockedClickUi.statusPosition,
      line: s3DockedClickUi.currentLine,
      rows: s3DockedRows,
    }),
  );

  // Immediately jump via Native Call Stack Show to ProcB, then ShowNextStatement back to line 13
  await nativeCallStackShow("ProcB");
  const s3AltNativeUi = await api.ui();
  await api.command("showNextStatement");
  await wait(450);
  const s3AltBackUi = await api.ui();
  check(
    "S3.5 Alternating docked Call Stack -> Native Show(ProcB) -> ShowNextStatement keeps marker pinned to 13",
    s3AltNativeUi.statusModule === MOD_MAIN &&
      caretLineFrom(s3AltNativeUi) === 6 &&
      s3AltNativeUi.currentLine === 13 &&
      s3AltBackUi.statusModule === MOD_MAIN &&
      caretLineFrom(s3AltBackUi) === 13 &&
      s3AltBackUi.currentLine === 13,
    JSON.stringify({
      mid: { mod: s3AltNativeUi.statusModule, pos: s3AltNativeUi.statusPosition, line: s3AltNativeUi.currentLine },
      back: { mod: s3AltBackUi.statusModule, pos: s3AltBackUi.statusPosition, line: s3AltBackUi.currentLine },
    }),
  );

  // Full editor parity & clean Reset
  const parityAll = await api.parityAll();
  check(
    "S3.6 Multi-pane parityAll agrees across all open modules",
    parityAll.agreed === true && (parityAll.stale?.length ?? 0) === 0,
    JSON.stringify(parityAll),
  );

  await api.command("reset");
  await until("Suite 3 reset to design", async () => !(await isBreak()));
  await wait(400);
  const afterResetUi = await api.ui();
  const afterResetRows = await readCallStackRows();
  check(
    "S3.7 Reset clears yellow marker and Call Stack pane cleanly",
    afterResetUi.currentLine === null && afterResetRows.length === 0,
    JSON.stringify({ line: afterResetUi.currentLine, rows: afterResetRows }),
  );
} finally {
  await api.command("reset").catch(() => {});
  await wait(300);
  if (initSettings.callStackMode) {
    await api.settings({ callStackMode: initSettings.callStackMode }).catch(() => {});
  }
  await api.pane("close", { module: MOD_MAIN, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.pane("close", { module: MOD_CALLER, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name: MOD_MAIN, project: project.projectId }).catch(() => {});
  await api.component("remove", { name: MOD_CALLER, project: project.projectId }).catch(() => {});
}

done();
