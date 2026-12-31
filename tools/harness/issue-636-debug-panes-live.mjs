/*
 * Permanent live Excel regression suite for issue #636 (@JimG740):
 *   "Inconsistent data on Immediate, Watch and Locals panes"
 *
 * Verifies:
 *   1. Configured Watches are visible and actionable in Design Mode (before running and after Reset).
 *   2. Break Mode displays the paused procedure context in the Watch toolbar alongside Locals and
 *      highlights any Watch row whose Context targets a different procedure than the paused frame.
 *   3. Clicking `+ Add` on the Watch panel while paused in Break Mode with a collapsed reading
 *      caret outside the paused procedure anchors VBE7's Add Watch dialog to the paused procedure
 *      (so `myarray` scopes to `ReadSQLData.test999` and matches Immediate + Locals).
 *   4. Editor `xlide.addWatch` (`addWatchAtCursor`) pre-fills the identifier at the editor cursor
 *      and restores VBE7's Break Mode stop line afterward.
 *   5. Row-targeted Watch `Edit` and `Delete` select/delete the exact Watch row in both Break Mode
 *      and Design Mode without off-by-one drift across expanded arrays.
 */

import { spawn } from "node:child_process";
import { open, reporter, scratchModule, wait, waitFor } from "./xlide-api.mjs";

const api = await open({});
const projectRows = (await api.projects()).projects;
const project =
  projectRows.find((one) => /debugfixture/i.test(one.project ?? "")) ??
  projectRows.find((one) => !/^personal\.xlsb$/i.test(one.project ?? "")) ??
  projectRows[0];
const { check, done } = reporter();
const CRLF = "\r\n";

const MOD_SQL = "ReadSQLData";
const CLS_BOX = "SqlBox636";
const scratchSql = scratchModule(api, project.projectId, MOD_SQL);
const scratchBox = scratchModule(api, project.projectId, CLS_BOX);

const codeBox = [
  "Option Explicit",
  "Public Count As Long",
].join(CRLF);

const codeSql = [
  "Option Explicit",
  "",
  "Public Function GetTableData(ByVal dbName As String, ByVal tblName As String, ByVal sqlPart As String, ByVal wherePart As String) As Variant",
  "    On Error GoTo ErrHandler",
  "    Err.Raise 424, \"GetTableData\", \"Object required\"",
  "ErrHandler:",
  "    Dim errArr(0 To 0, 0 To 1) As Variant",
  "    errArr(0, 0) = Err.Number",
  "    errArr(0, 1) = Err.Description",
  "    GetTableData = errArr",
  "End Function",
  "",
  "Public Sub test999()",
  "    Dim myarray() As Variant",
  "    myarray = GetTableData(\"Checking\", \"tbl_Register\", \"select * From \", \"where [vvendor]='QVC'\")",
  "    Debug.Print myarray(0, 0), myarray(0, 1)",
  "    Stop",
  "End Sub",
  "",
  "Public Sub CalleeWithClass636()",
  "    Dim box As New SqlBox636",
  "    Dim sharedVal As Long",
  "    box.Count = 7",
  "    sharedVal = 11",
  "    Stop",
  "End Sub",
  "",
  "Public Sub CallerChain636()",
  "    Dim callerStep As Long",
  "    Dim sharedVal As Long",
  "    callerStep = 3",
  "    sharedVal = 77",
  "    CalleeWithClass636",
  "End Sub",
].join(CRLF);

function driveWatchDialog(pid, expectedTitle, { setExpr = null, setProcIndex = null, clickId = 1 } = {}) {
  const exprB64 = setExpr !== null ? Buffer.from(setExpr, "utf8").toString("base64") : "";
  const procIdx = setProcIndex !== null ? setProcIndex : -1;
  const script = `
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
namespace X636Live {
  public static class Dlg {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int m);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, StringBuilder s, int m);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr h, int id);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessageW(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll", EntryPoint = "SendMessageW", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessageStr(IntPtr h, uint m, IntPtr w, StringBuilder l);

    public static string TextOf(IntPtr h) { var sb = new StringBuilder(512); GetWindowTextW(h, sb, 512); return sb.ToString(); }
    public static string ClassOf(IntPtr h) { var sb = new StringBuilder(128); GetClassNameW(h, sb, 128); return sb.ToString(); }
    public static string EditTextOf(IntPtr h) { var sb = new StringBuilder(512); SendMessageStr(h, 0x000D, (IntPtr)512, sb); return sb.ToString(); }
    public static IntPtr FindDialog(int pid, string title) {
      IntPtr found = IntPtr.Zero;
      EnumWindows((h, l) => {
        int o; GetWindowThreadProcessId(h, out o);
        if (o != pid || !IsWindowVisible(h)) return true;
        if (ClassOf(h) == "#32770" && TextOf(h) == title) { found = h; return false; }
        return true;
      }, IntPtr.Zero);
      return found;
    }
    public static string SelectedComboItem(IntPtr cb) {
      if (cb == IntPtr.Zero) return "";
      int sel = (int)SendMessageW(cb, 0x0147, IntPtr.Zero, IntPtr.Zero);
      if (sel < 0) return "";
      var sb = new StringBuilder(256);
      SendMessageStr(cb, 0x0148, (IntPtr)sel, sb);
      return sb.ToString();
    }
  }
}
'@
$deadline = (Get-Date).AddSeconds(12)
$dlg = [IntPtr]::Zero
while ((Get-Date) -lt $deadline -and $dlg -eq [IntPtr]::Zero) {
  $dlg = [X636Live.Dlg]::FindDialog(${pid}, '${expectedTitle}')
  if ($dlg -eq [IntPtr]::Zero) { Start-Sleep -Milliseconds 50 }
}
if ($dlg -eq [IntPtr]::Zero) { Write-Output "NOT_FOUND"; exit 1 }
$edit = [X636Live.Dlg]::GetDlgItem($dlg, 4853)
$procCb = [X636Live.Dlg]::GetDlgItem($dlg, 4856)
$modCb = [X636Live.Dlg]::GetDlgItem($dlg, 4857)
$initialExpr = if ($edit -ne [IntPtr]::Zero) { [X636Live.Dlg]::EditTextOf($edit) } else { "" }
$initialProc = [X636Live.Dlg]::SelectedComboItem($procCb)
$initialMod = [X636Live.Dlg]::SelectedComboItem($modCb)
Write-Output ("EXPR=" + $initialExpr)
Write-Output ("PROC=" + $initialProc)
Write-Output ("MOD=" + $initialMod)
if (${procIdx} -ge 0 -and $procCb -ne [IntPtr]::Zero) {
  [void][X636Live.Dlg]::SendMessageW($procCb, 0x014E, [IntPtr]${procIdx}, [IntPtr]::Zero)
  $wparam = [IntPtr]((1 -shl 16) -bor 4856)
  [void][X636Live.Dlg]::SendMessageW($dlg, 0x0111, $wparam, $procCb)
  Start-Sleep -Milliseconds 40
}
if ('${exprB64}' -ne '' -and $edit -ne [IntPtr]::Zero) {
  $expr = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String('${exprB64}'))
  [void][X636Live.Dlg]::SendMessageStr($edit, 0x000C, [IntPtr]::Zero, (New-Object System.Text.StringBuilder ""))
  foreach ($ch in $expr.ToCharArray()) {
    [void][X636Live.Dlg]::SendMessageW($edit, 0x0102, [IntPtr][int]$ch, [IntPtr]::Zero)
    Start-Sleep -Milliseconds 10
  }
  Start-Sleep -Milliseconds 50
}
$btn = [X636Live.Dlg]::GetDlgItem($dlg, ${clickId})
if ($btn -ne [IntPtr]::Zero) {
  [void][X636Live.Dlg]::SendMessageW($btn, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
}
exit 0
`;
  return new Promise((resolve) => {
    let stdout = "";
    const child = spawn("powershell", ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script]);
    child.stdout.on("data", (d) => { stdout += d.toString(); });
    child.on("exit", (code) => {
      const info = {};
      for (const line of stdout.trim().split(/\r?\n/)) {
        const eq = line.indexOf("=");
        if (eq > 0) info[line.slice(0, eq)] = line.slice(eq + 1);
      }
      resolve({ code, stdout: stdout.trim(), info });
    });
  });
}

async function selectPanel(panel) {
  await api.ask(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel=${JSON.stringify(panel)}]');
    if (tab instanceof HTMLElement) tab.click();
    return true;
  })()`);
  await wait(120);
}

async function waitWatches(what, predicate, budgetMs = 10000) {
  return waitFor(what, async () => {
    const reply = await api.watches();
    return predicate(reply.rows ?? [], reply) ? reply : null;
  }, { budgetMs });
}

async function toggleWatchRow(expression, depth, contextMatch = null) {
  await waitFor("watch-table DOM synced", async () => {
    const domCount = await api.ask('document.querySelectorAll(\'#watch-table [role="row"]:not(.locals-header)\').length');
    const apiCount = ((await api.watches()).rows ?? []).length;
    return domCount === apiCount && apiCount > 0;
  }, { budgetMs: 8000 });

  const clicked = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#watch-table [role="row"]:not(.locals-header)')];
    const row = rows.find((r) => {
      const cells = [...r.querySelectorAll('[role="cell"]')];
      const name = (r.querySelector('.locals-name span:last-child')?.textContent || '').trim();
      const ctx = (cells[3]?.textContent || '').trim();
      return name === ${JSON.stringify(expression)}
        && Number(r.dataset.depth || '0') === ${depth}
        && (${JSON.stringify(contextMatch)} === null || ctx === ${JSON.stringify(contextMatch)});
    });
    const btn = row?.querySelector('.locals-toggle');
    btn?.click();
    return !!btn;
  })()`);
  if (!clicked) {
    throw new Error(`No Watch expander for '${expression}' depth=${depth} context=${contextMatch}`);
  }
}

try {
  await api.command("reset").catch(() => {});
  await api.component("remove", { name: MOD_SQL, project: project.projectId }).catch(() => {});
  await api.component("remove", { name: CLS_BOX, project: project.projectId }).catch(() => {});
  await api.component("add", { name: CLS_BOX, kind: "class", project: project.projectId });
  await api.writeModule(CLS_BOX, codeBox, project.projectId);
  await api.component("add", { name: MOD_SQL, kind: "module", project: project.projectId });
  await api.writeModule(MOD_SQL, codeSql, project.projectId);
  await api.pane("open", { module: MOD_SQL, project: project.projectId });
  await selectPanel("watch");

  // Clean up any pre-existing watches in the session before starting.
  for (let guard = 0; guard < 10; guard++) {
    const existing = (await api.watches()).rows ?? [];
    if (existing.length === 0) break;
    await api.ask("document.getElementById('watch-delete')?.click(); true");
    await wait(250);
  }

  // ---- T01: Design Mode Watch visibility ----
  await api.caret(5, { module: MOD_SQL, column: 5, project: project.projectId });
  await wait(250);
  const dlgT01P = driveWatchDialog(api.pid, "Add Watch", { setExpr: "myarray", clickId: 1 });
  await api.command("addWatch");
  const dlgT01 = await dlgT01P;
  check(
    "T01a Design Mode Add Watch inside GetTableData opened with GetTableData context",
    dlgT01.code === 0 && dlgT01.info.PROC === "GetTableData",
    JSON.stringify(dlgT01.info),
  );

  const designWatch = await waitWatches(
    "Design Mode Watch row published immediately",
    (rows, reply) => !reply.stopped && rows.length === 1 && rows[0].expression === "myarray",
  );
  const designDomCount = await waitFor(
    "Design Mode Watch DOM renders row",
    async () => {
      const n = await api.ask("document.querySelectorAll('#watch-table .watch-row:not(.locals-header)').length");
      return n === 1 ? n : false;
    },
    { budgetMs: 6000 },
  );
  check(
    "T01b Configured Watch appears immediately in Design Mode instead of hiding behind emptyIdle",
    designDomCount === 1 && designWatch.rows[0].context === "ReadSQLData.GetTableData",
    JSON.stringify(designWatch.rows[0]),
  );

  // ---- T02: Break Mode paused context display + scope-mismatch highlight ----
  await api.caret(15, { module: MOD_SQL, column: 5, project: project.projectId });
  await wait(250);
  await api.command("run");
  await waitFor("Break Mode at Stop", async () => (await api.state()).debugMode === "break", { budgetMs: 10000 });

  const imm = await waitFor(
    "Immediate received Debug.Print 424 Object required",
    async () => {
      const text = (await api.immediate()).text ?? "";
      return text.includes("424") && text.includes("Object required") ? text : false;
    },
    { budgetMs: 8000 },
  );
  const loc = await waitFor(
    "Locals received ReadSQLData.test999 and myarray",
    async () => {
      const r = await api.locals();
      return /ReadSQLData\.test999/i.test(r.context ?? "") &&
        (r.rows ?? []).some((x) => x.expression === "myarray" && x.expandable)
        ? r
        : false;
    },
    { budgetMs: 8000 },
  );
  check(
    "T02a Immediate and Locals report 424 / Object required in ReadSQLData.test999",
    typeof imm === "string" && !!loc,
    loc.context,
  );

  const mismatchDom = await waitFor(
    "Watch toolbar context and mismatch cue rendered",
    async () =>
      api.ask(`(() => {
        const ctxBar = document.getElementById('watch-context');
        const row = document.querySelector('#watch-table .watch-row:not(.locals-header)');
        const cells = row ? [...row.querySelectorAll('[role="cell"]')] : [];
        if (!ctxBar || ctxBar.hidden || !cells[3]?.classList.contains('watch-context-mismatch')) return null;
        return {
          barText: ctxBar.textContent,
          title: cells[3].getAttribute('title') || '',
          sentinel: cells[1]?.classList.contains('watch-value-sentinel') ?? false,
        };
      })()`),
    { budgetMs: 8000 },
  );
  check(
    "T02b Watch toolbar shows paused context and highlights out-of-scope ReadSQLData.GetTableData row",
    /ReadSQLData\.test999/i.test(mismatchDom.barText) &&
      mismatchDom.sentinel === true &&
      mismatchDom.title.includes("ReadSQLData.GetTableData"),
    JSON.stringify(mismatchDom),
  );

  // ---- T03: Break Mode `+ Add` Watch while reading caret is scrolled into GetTableData ----
  await api.caret(5, { module: MOD_SQL, column: 5, project: project.projectId });
  await wait(250);
  const dlgT03P = driveWatchDialog(api.pid, "Add Watch", { setExpr: "myarray", clickId: 1 });
  await api.ask("document.getElementById('watch-add')?.click(); true");
  const dlgT03 = await dlgT03P;
  check(
    "T03a Watch `+ Add` while paused in test999 anchors Procedure to test999 even when editor caret is in GetTableData",
    dlgT03.code === 0 && dlgT03.info.PROC === "test999" && dlgT03.info.MOD === "ReadSQLData",
    JSON.stringify(dlgT03.info),
  );

  const twoWatches = await waitWatches(
    "New myarray watch scoped to ReadSQLData.test999 is expandable",
    (rows) =>
      rows.some(
        (r) =>
          r.expression === "myarray" &&
          r.context === "ReadSQLData.test999" &&
          r.expandable === true,
      ),
  );
  check(
    "T03b Watch row scoped to ReadSQLData.test999 evaluates as Variant(0 to 0, 0 to 1) with expander",
    twoWatches.rows.some(
      (r) =>
        r.expression === "myarray" &&
        r.context === "ReadSQLData.test999" &&
        /Variant\(0 to 0, 0 to 1\)/i.test(r.kind),
    ),
    JSON.stringify(twoWatches.rows),
  );

  await toggleWatchRow("myarray", 0, "ReadSQLData.test999");
  await waitWatches("myarray(0) slice visible", (rows) =>
    rows.some((r) => r.depth === 1 && r.expression === "myarray(0)"),
  );
  await toggleWatchRow("myarray(0)", 1);
  const expandedWatch = await waitWatches(
    "myarray(0,0)=424 and myarray(0,1)=\"Object required\" visible in Watch",
    (rows) =>
      rows.some((r) => r.depth === 2 && r.expression === "myarray(0,0)" && r.value === "424") &&
      rows.some(
        (r) => r.depth === 2 && r.expression === "myarray(0,1)" && r.value === '"Object required"',
      ),
  );
  check(
    "T03c Watch, Locals, and Immediate show identical 424 and \"Object required\" values",
    expandedWatch.rows.some((r) => r.expression === "myarray(0,1)" && r.value === '"Object required"'),
  );

  // ---- T03d & T03e: Break-Mode array hover + Watch inline runtime value edit ----
  const hoverArr = await api.act("hover", { line: 15, column: 8 });
  const hoverSlice0 = await api.act("hover", { line: 16, column: 20 });
  const hoverSlice0Digit = await api.act("hover", { line: 16, column: 25 });
  const hoverSlice1 = await api.act("hover", { line: 16, column: 35 });
  const hoverText = (h) => JSON.stringify(h?.data?.contents ?? []);
  check(
    "T03d Break-Mode hover shows [Variant(0 to 0, 0 to 1)] on myarray and 424 / \"Object required\" on myarray(0, 0) & myarray(0, 1) including digit hover",
    hoverText(hoverArr).includes("Variant(0 to 0, 0 to 1)") &&
      hoverText(hoverSlice0).includes("424") &&
      hoverText(hoverSlice0Digit).includes("424") &&
      hoverText(hoverSlice1).includes("Object required"),
    JSON.stringify({
      arr: hoverText(hoverArr),
      s0: hoverText(hoverSlice0),
      s0d: hoverText(hoverSlice0Digit),
      s1: hoverText(hoverSlice1),
    }),
  );

  // Clicking `Add a watch` link from hover tooltip while editor caret sits on `Stop` (line 17)
  // must select the hovered expression `myarray(0, 0)` and pre-fill Add Watch with it!
  await api.caret(17, { module: MOD_SQL, column: 5, project: project.projectId });
  await wait(150);
  const watchCmdMatch = hoverText(hoverSlice0).match(/command:xlide\.watch\.quickFromHover\?([^)"]+)/);
  const watchCmdArgs = watchCmdMatch ? JSON.parse(decodeURIComponent(watchCmdMatch[1])) : null;
  const dlgHoverWatchP = driveWatchDialog(api.pid, "Add Watch", { clickId: 2 });
  const hoverCmdRan = await api.ask(`(async () => {
    const args = ${JSON.stringify(watchCmdArgs)};
    if (!Array.isArray(args) || args.length !== 4) return false;
    const ed = window.xlideBridge.workspace?.activeEditor?.();
    if (!ed) return false;
    if (ed._commandService?.executeCommand) {
      await ed._commandService.executeCommand('xlide.watch.quickFromHover', ...args);
      return true;
    }
    const [sl, sc, el, ec] = args;
    ed.setSelection({ startLineNumber: sl, startColumn: sc, endLineNumber: el, endColumn: ec });
    window.xlideBridge.announceCaret(true);
    window.xlideBridge.runCommand({ id: 'addWatchAtCursor', target: 'host' });
    return true;
  })()`);
  const dlgHoverWatch = await dlgHoverWatchP;
  check(
    "T03f Hover Add a watch link encodes hovered myarray(0, 0) span and pre-fills Add Watch from Stop caret",
    Array.isArray(watchCmdArgs) &&
      watchCmdArgs[0] === 16 &&
      hoverCmdRan === true &&
      dlgHoverWatch.code === 0 &&
      dlgHoverWatch.info.EXPR === "myarray(0, 0)" &&
      dlgHoverWatch.info.PROC === "test999",
    JSON.stringify({ watchCmdArgs, dlg: dlgHoverWatch.info }),
  );

  const startedWatchEdit = await api.ask(`(() => {
    for (const row of document.querySelectorAll('#watch-table .watch-row:not(.locals-header)')) {
      const name = (row.querySelector('.locals-name span:last-child')?.textContent ?? '').trim();
      if (name === 'myarray(0,0)') {
        row.querySelector('.locals-value-editable')?.click();
        const input = row.querySelector('input.locals-value-input');
        if (!input) return false;
        input.value = '425';
        input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
        return true;
      }
    }
    return false;
  })()`);
  await waitWatches(
    "Watch inline value edit updated myarray(0,0) to 425",
    (rows) => rows.some((r) => r.expression === "myarray(0,0)" && r.value === "425"),
  );
  const hoverAfterWatchEdit = await api.act("hover", { line: 16, column: 20 });
  check(
    "T03e Watch inline value edit updates myarray(0,0) to 425 across Watch and Break-Mode hover",
    startedWatchEdit === true && hoverText(hoverAfterWatchEdit).includes("425"),
    hoverText(hoverAfterWatchEdit),
  );

  // Restore myarray(0,0) back to 424 via Watch inline edit
  await api.ask(`(() => {
    for (const row of document.querySelectorAll('#watch-table .watch-row:not(.locals-header)')) {
      const name = (row.querySelector('.locals-name span:last-child')?.textContent ?? '').trim();
      if (name === 'myarray(0,0)') {
        row.querySelector('.locals-value-editable')?.click();
        const input = row.querySelector('input.locals-value-input');
        if (input) {
          input.value = '424';
          input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
        }
        return true;
      }
    }
    return false;
  })()`);
  await waitWatches(
    "myarray(0,0) restored to 424",
    (rows) => rows.some((r) => r.expression === "myarray(0,0)" && r.value === "424"),
  );

  // ---- T04: Editor `xlide.addWatch` (`addWatchAtCursor`) pre-fills token at cursor & restores break stop ----
  await api.caret(7, { module: MOD_SQL, column: 10, project: project.projectId });
  await wait(250);
  const dlgT04P = driveWatchDialog(api.pid, "Add Watch", { clickId: 1 });
  await api.act("editorAction", { id: "xlide.addWatch" });
  const dlgT04 = await dlgT04P;
  check(
    "T04a Editor Add Watch action pre-fills identifier errArr at cursor with its procedure context",
    dlgT04.code === 0 && dlgT04.info.EXPR === "errArr" && dlgT04.info.PROC === "GetTableData",
    JSON.stringify(dlgT04.info),
  );

  await waitWatches("3 top-level watches present", (rows) =>
    rows.filter((r) => (r.depth ?? 0) === 0).length === 3,
  );
  const stAfterT04 = await api.state();
  const uiAfterT04 = await api.ui();
  check(
    "T04b Break Mode currentLine stayed anchored on Stop (line 17) after editor Add Watch",
    stAfterT04.debugMode === "break" && uiAfterT04.currentLine === 17,
    JSON.stringify({ debugMode: stAfterT04.debugMode, currentLine: uiAfterT04.currentLine }),
  );

  // ---- T05: Row-targeted Delete and Edit across duplicate expressions + expanded array ----
  const clickedMismatch = await api.ask(`(() => {
    for (const row of document.querySelectorAll('#watch-table .watch-row:not(.locals-header)[data-depth="0"]')) {
      const cells = row.querySelectorAll('[role="cell"]');
      const expr = (cells[0]?.querySelector('span:last-child')?.textContent ?? cells[0]?.textContent ?? '').trim();
      const ctx = (cells[3]?.textContent ?? '').trim();
      if (expr === 'myarray' && ctx === 'ReadSQLData.GetTableData') {
        row.click();
        document.getElementById('watch-delete')?.click();
        return true;
      }
    }
    return false;
  })()`);
  const afterDel0 = await waitWatches(
    "Mismatched ReadSQLData.GetTableData myarray watch deleted while keeping test999 myarray and errArr",
    (rows) =>
      rows.filter((r) => (r.depth ?? 0) === 0).length === 2 &&
      !rows.some((r) => r.expression === "myarray" && r.context === "ReadSQLData.GetTableData") &&
      rows.some((r) => r.expression === "myarray" && r.context === "ReadSQLData.test999") &&
      rows.some((r) => r.expression === "errArr"),
  );
  check(
    "T05a Watch Delete removed only the selected mismatched myarray Watch row",
    clickedMismatch === true && afterDel0.rows.filter((r) => (r.depth ?? 0) === 0).length === 2,
  );

  // Add zBelow so it sits below expanded `myarray` (nativeIndex > rootIndex), then select & Edit it!
  const dlgAddZ = driveWatchDialog(api.pid, "Add Watch", { setExpr: "zBelow", clickId: 1 });
  await api.ask("document.getElementById('watch-add')?.click(); true");
  await dlgAddZ;
  await waitWatches("zBelow added below expanded myarray", (rows) =>
    rows.some((r) => (r.depth ?? 0) === 0 && r.expression === "zBelow"),
  );

  await api.ask(`(() => {
    for (const row of document.querySelectorAll('#watch-table .watch-row:not(.locals-header)[data-depth="0"]')) {
      const cells = row.querySelectorAll('[role="cell"]');
      const expr = (cells[0]?.querySelector('span:last-child')?.textContent ?? cells[0]?.textContent ?? '').trim();
      if (expr === 'zBelow') {
        row.click();
        return true;
      }
    }
    return false;
  })()`);
  await wait(100);
  const dlgT05P = driveWatchDialog(api.pid, "Edit Watch", { setProcIndex: 0, clickId: 1 });
  await api.ask("document.getElementById('watch-edit')?.click(); true");
  const dlgT05 = await dlgT05P;
  check(
    "T05b Watch Edit opened Edit Watch on zBelow sitting below expanded 2D array and updated Procedure to (All Procedures)",
    dlgT05.code === 0 && dlgT05.info.EXPR === "zBelow" && dlgT05.info.PROC === "test999",
    JSON.stringify(dlgT05.info),
  );
  await waitWatches(
    "zBelow context updated to module-wide ReadSQLData",
    (rows) =>
      rows.some(
        (r) =>
          r.expression === "zBelow" &&
          (r.context === "ReadSQLData" || /ReadSQLData\.\(/i.test(r.context)),
      ),
  );
  const zBelowHasMismatch = await api.ask(`(() => {
    for (const row of document.querySelectorAll('#watch-table .watch-row:not(.locals-header)[data-depth="0"]')) {
      const cells = row.querySelectorAll('[role="cell"]');
      const expr = (cells[0]?.querySelector('span:last-child')?.textContent ?? cells[0]?.textContent ?? '').trim();
      if (expr === 'zBelow') return cells[3]?.classList.contains('watch-context-mismatch') ?? false;
    }
    return true;
  })()`);
  check(
    "T05c Edit Watch updated zBelow context to module-wide ReadSQLData without false mismatch highlight",
    zBelowHasMismatch === false,
  );

  // Remove zBelow via right-click / delete so 2 watches (errArr + myarray) remain for Reset check
  await api.ask(`(() => {
    for (const row of document.querySelectorAll('#watch-table .watch-row:not(.locals-header)[data-depth="0"]')) {
      const cells = row.querySelectorAll('[role="cell"]');
      const expr = (cells[0]?.querySelector('span:last-child')?.textContent ?? cells[0]?.textContent ?? '').trim();
      if (expr === 'zBelow') {
        row.click();
        document.getElementById('watch-delete')?.click();
        return true;
      }
    }
    return false;
  })()`);
  await waitWatches("zBelow deleted leaving 2 top-level watches", (rows) =>
    rows.filter((r) => (r.depth ?? 0) === 0).length === 2 &&
    !rows.some((r) => r.expression === "zBelow"),
  );

  // ---- T06: Reset to Design Mode preserves configured Watches and cleans up cleanly ----
  await api.command("reset");
  await waitFor("Design Mode after Reset", async () => (await api.state()).debugMode === "design", {
    budgetMs: 8000,
  });
  const afterResetWatches = await waitWatches(
    "Configured watches remain visible in Design Mode with <Out of context>",
    (rows, reply) =>
      !reply.stopped &&
      rows.length === 2 &&
      rows.some((r) => r.expression === "myarray" && /out of context/i.test(r.value)),
  );
  check(
    "T06a Reset clears Break Mode cleanly while preserving configured Watch rows in Design Mode",
    afterResetWatches.rows.length === 2,
    JSON.stringify(afterResetWatches.rows),
  );

  // Delete both remaining watches in Design Mode via `#watch-delete`
  await api.ask("document.getElementById('watch-delete')?.click(); true");
  await waitWatches("1 watch remaining in Design Mode", (rows) => rows.length === 1);
  await api.ask("document.getElementById('watch-delete')?.click(); true");
  await waitWatches("0 watches remaining in Design Mode", (rows) => rows.length === 0);
  check("T06b Design Mode Watch Delete cleanly removes remaining watches to 0", true);

  // ---- T07 & T08: Expanded class-member sync across Locals/Watch + Call Stack frame switch ----
  const prevSettings = await api.settings();
  const prevCallStackMode = prevSettings?.callStackMode ?? "current";
  await api.settings({ callStackMode: "fullChain" });
  try {
    await api.caret(31, { module: MOD_SQL, column: 5, project: project.projectId });
    await wait(250);
    await api.command("run");
    await waitFor(
      "Break Mode at CalleeWithClass636 Stop",
      async () => (await api.state()).debugMode === "break",
      { budgetMs: 10000 },
    );
    await waitFor(
      "Locals shows box in CalleeWithClass636",
      async () => {
        const l = await api.locals();
        return /CalleeWithClass636/i.test(l.context ?? "") &&
          (l.rows ?? []).some((r) => r.expression === "box" && r.expandable)
          ? l
          : false;
      },
      { budgetMs: 8000 },
    );

    await selectPanel("watch");
    const dlgBoxP = driveWatchDialog(api.pid, "Add Watch", { setExpr: "box", clickId: 1 });
    await api.ask("document.getElementById('watch-add')?.click(); true");
    await dlgBoxP;
    await waitWatches(
      "box watch added in CalleeWithClass636",
      (rows) => rows.some((r) => r.expression === "box" && r.expandable),
    );

    // Expand `box` in Watch AND in Locals
    await toggleWatchRow("box", 0, "ReadSQLData.CalleeWithClass636");
    await waitWatches(
      "box.Count = 7 expanded in Watch",
      (rows) => rows.some((r) => r.depth === 1 && r.expression === "Count" && r.value.trim() === "7"),
    );

    await selectPanel("locals");
    await waitFor(
      "Locals DOM rendered box",
      async () =>
        api.ask(`(() => {
          for (const row of document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')) {
            const name = (row.querySelector('.locals-name span:last-child')?.textContent ?? '').trim();
            if (name === 'box') {
              row.querySelector('.locals-toggle')?.click();
              return true;
            }
          }
          return false;
        })()`),
      { budgetMs: 6000 },
    );
    await waitFor(
      "box.Count = 7 expanded in Locals",
      async () => {
        const l = await api.locals();
        return (l.rows ?? []).some(
          (r) => r.depth === 1 && r.expression === "Count" && r.value.trim() === "7",
        );
      },
      { budgetMs: 8000 },
    );

    // Edit `box.Count` inline in Locals to 99 and verify BOTH Locals AND Watch update to 99!
    await api.ask(`(() => {
      for (const row of document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')) {
        const name = (row.querySelector('.locals-name span:last-child')?.textContent ?? '').trim();
        if (name === 'Count') {
          row.querySelector('.locals-value-editable')?.click();
          const input = row.querySelector('input.locals-value-input');
          if (input) {
            input.value = '99';
            input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
          }
          return true;
        }
      }
      return false;
    })()`);
    const syncedWatch = await waitWatches(
      "Expanded box.Count in Watch synchronized to 99 after Locals inline edit",
      (rows) => rows.some((r) => r.depth === 1 && r.expression === "Count" && r.value.trim() === "99"),
    );
    const syncedLocals = await api.locals();
    check(
      "T07 Editing expanded class member box.Count updates both Locals and Watch to 99 in lockstep",
      syncedWatch.rows.some((r) => r.expression === "Count" && r.value.trim() === "99") &&
        (syncedLocals.rows ?? []).some((r) => r.expression === "Count" && r.value.trim() === "99"),
    );

    // Mutate box.Count directly in the Immediate pane (`box.Count = 123`) and verify BOTH expanded Locals and Watch refresh automatically!
    const immMut = await api.immediate("box.Count = 123");
    const watchAfterImm = await waitWatches(
      "Immediate mutation box.Count = 123 refreshed expanded Watch row to 123",
      (rows) => rows.some((r) => r.depth === 1 && r.expression === "Count" && r.value.trim() === "123"),
    );
    const localsAfterImm = await waitFor(
      "Immediate mutation box.Count = 123 refreshed expanded Locals row to 123",
      async () => {
        const l = await api.locals();
        return (l.rows ?? []).some(
          (r) => r.depth === 1 && r.expression === "Count" && r.value.trim() === "123",
        )
          ? l
          : false;
      },
      { budgetMs: 8000 },
    );
    check(
      "T07b Immediate-pane assignment box.Count = 123 automatically refreshes expanded class member in both Locals and Watch",
      !immMut.failed &&
        watchAfterImm.rows.some((r) => r.expression === "Count" && r.value.trim() === "123") &&
        (localsAfterImm.rows ?? []).some((r) => r.expression === "Count" && r.value.trim() === "123"),
    );

    // Switch viewed stack frame in Call Stack pane to caller `CallerChain636` (index 1)
    await selectPanel("callstack");
    await waitFor(
      "Call Stack lists 2+ frames",
      async () =>
        (await api.ask("document.querySelectorAll('#callstack-list [data-cs-i]').length")) >= 2,
      { budgetMs: 8000 },
    );
    await api.ask(`(() => {
      const callerRow = [...document.querySelectorAll('#callstack-list [data-cs-i]')].find((el) =>
        /CallerChain636/i.test(el.textContent ?? ''),
      );
      callerRow?.click();
      return !!callerRow;
    })()`);

    await selectPanel("watch");
    const callerWatchDom = await waitFor(
      "Watch toolbar and mismatch state follow Call Stack frame switch to CallerChain636",
      async () =>
        api.ask(`(() => {
          const ctxBar = document.getElementById('watch-context');
          const row = document.querySelector('#watch-table .watch-row:not(.locals-header)[data-depth="0"]');
          const cells = row ? [...row.querySelectorAll('[role="cell"]')] : [];
          if (!ctxBar || !/CallerChain636/i.test(ctxBar.textContent ?? '')) return null;
          if (!cells[3]?.classList.contains('watch-context-mismatch')) return null;
          return { bar: ctxBar.textContent, val: cells[1]?.textContent ?? '' };
        })()`),
      { budgetMs: 8000 },
    );
    check(
      "T08a Switching Call Stack frame to CallerChain636 updates Watch context bar and flags CalleeWithClass636 watch out-of-scope",
      /CallerChain636/i.test(callerWatchDom.bar),
      JSON.stringify(callerWatchDom),
    );

    const callerWatchRows = (await api.watches()).rows ?? [];
    check(
      "T08c Switching Call Stack frame clears stale CalleeWithClass636 expanded class members from Watch",
      !callerWatchRows.some((r) => r.depth === 1 && r.expression === "Count"),
      JSON.stringify(callerWatchRows),
    );

    // Wait for Locals to settle on CallerChain636 so hover and inline values reflect frame 1 cleanly.
    await waitFor(
      "Locals settled on CallerChain636 with sharedVal = 77",
      async () => {
        const l = await api.locals();
        return /CallerChain636/i.test(l.context ?? "") &&
          (l.rows ?? []).some((r) => r.expression === "sharedVal" && r.value.trim() === "77")
          ? l
          : false;
      },
      { budgetMs: 8000 },
    );

    // Line 32 is `    sharedVal = 77` in CallerChain636; line 24 is `    sharedVal = 11` in CalleeWithClass636.
    const hoverCallerShared = await api.act("hover", { line: 32, column: 8 });
    const hoverCalleeShared = await api.act("hover", { line: 24, column: 8 });
    const inlineDecors = await api.ask(`(() => {
      const m = window.xlideBridge.hostActiveModel?.();
      if (!m) return [];
      return m.getAllDecorations()
        .filter((d) => d.options?.after?.inlineClassName === 'xlide-inline-value')
        .map((d) => ({ line: d.range.startLineNumber, text: d.options.after.content }));
    })()`);
    const calleeLeakedInline = inlineDecors.some((d) => d.line >= 20 && d.line <= 26);
    const callerHasInline = inlineDecors.some(
      (d) => d.line >= 28 && d.line <= 34 && d.text.includes("sharedVal = 77"),
    );
    check(
      "T08d Call Stack frame switch keeps hover and inline values scoped to CallerChain636 without leaking 77 into CalleeWithClass636",
      hoverText(hoverCallerShared).includes("77") &&
        !hoverText(hoverCalleeShared).includes("77") &&
        !hoverText(hoverCalleeShared).includes("11") &&
        !calleeLeakedInline &&
        callerHasInline,
      JSON.stringify({
        hoverCaller: hoverText(hoverCallerShared),
        hoverCallee: hoverText(hoverCalleeShared),
        inlineDecors,
      }),
    );

    // Scroll reading caret into GetTableData, click Watch `+ Add`, and verify it anchors to viewed frame CallerChain636!
    await api.caret(5, { module: MOD_SQL, column: 5, project: project.projectId });
    await wait(200);
    const dlgCallerAddP = driveWatchDialog(api.pid, "Add Watch", { clickId: 2 });
    await api.ask("document.getElementById('watch-add')?.click(); true");
    const dlgCallerAdd = await dlgCallerAddP;
    check(
      "T08b Watch `+ Add` anchors to the viewed Call Stack caller frame CallerChain636",
      dlgCallerAdd.code === 0 && dlgCallerAdd.info.PROC === "CallerChain636",
      JSON.stringify(dlgCallerAdd.info),
    );

    await api.command("reset");
    await waitFor("Design Mode after T08 Reset", async () => (await api.state()).debugMode === "design", {
      budgetMs: 8000,
    });
    await waitWatches("box watch visible in Design Mode", (rows) => rows.length === 1);
    await api.ask("document.getElementById('watch-delete')?.click(); true");
    await waitWatches("0 watches remaining after T08 cleanup", (rows) => rows.length === 0);
  } finally {
    await api.settings({ callStackMode: prevCallStackMode }).catch(() => {});
  }

  const parity = await api.parityAll();
  check(
    "T06c Full surface/host/engine parity holds after Watch/Locals/Immediate session",
    parity.agreed === true && Array.isArray(parity.stale) && parity.stale.length === 0,
    JSON.stringify(parity),
  );
} finally {
  await api.command("reset").catch(() => {});
  await scratchSql.dispose();
  await scratchBox.dispose();
}

process.exit(done());
