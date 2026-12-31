/*
 * Permanent live Excel regression and torture suite for issue #639:
 *   "Immediate pane response very slow when exposing contents of 2D array" (reported by @JimG740)
 *
 * Verifies:
 *   1. Expanding all 12 populated/empty slices of a 2D Variant(0 To 12, 0 To 18) array (247+ rows)
 *      with Workbook/Worksheet objects and a UDT in scope stays O(delta) fast per click without
 *      progressive multi-second slowdown, using shallow TreeScope_Element|TreeScope_Children list
 *      reads, O(1) off-screen row toggles, array-expression depth resolution without cross-thread
 *      UIA parent lookups, and self-verifying prefix/suffix incremental tail recovery.
 *   2. Out-of-order top, middle, and bottom collapse and re-expand cycles splice unchanged prefix
 *      and suffix rows accurately while preserving exact tree depth and row order.
 *   3. Zero-delay multi-click expand bursts queue in FIFO order and re-resolve shifted sibling
 *      indices so rapid consecutive clicks never overwrite or drop earlier toggles.
 *   4. UDT fields below a 265-row expanded 2D array still resolve non-array depths via UIA parent
 *      ordinals while following top-level scalars return cleanly to depth 0.
 *   5. Watch panel 2D array expansion stays fast and isolated even while Locals holds 268 rows.
 *   6. Stepping (F8) and Immediate evaluations invalidate cached tail hints and refresh deep
 *      off-screen rows accurately, and firing Continue (Run, command 186) + Reset mid-toggle-burst
 *      completes cleanly with zero hangs, zero native error dialogs, and bounded COM wrappers.
 *
 * Uses pure door/API routes and DOM calls (zero SendKeys / foreground-focus dependencies).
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

const MOD = "ReadSQLData639";
const CLS = "AcctProbe639";
const scratch = scratchModule(api, project.projectId, MOD);
const scratchClass = scratchModule(api, project.projectId, CLS);

const classCode = [
  "Option Explicit",
  "Public Balance As Long",
  "Public Property Get Label() As String",
  '    Label = "Checking"',
  "End Property",
].join(CRLF);

const baseCode = [
  "Option Explicit",
  "Private Type TRecord",
  "    Title As String",
  "    Amount As Long",
  "End Type",
  "Private mBook As Workbook",
  "Private mSheet As Worksheet",
  "",
  "Public Sub test999()",
  "    Set mBook = ThisWorkbook",
  "    Set mSheet = ThisWorkbook.Worksheets(1)",
  "    Dim localSheet As Worksheet",
  "    Set localSheet = mSheet",
  "    Dim myarray() As Variant",
  "    Dim rec As TRecord",
  "    Dim r As Long, c As Long",
  "    ReDim myarray(0 To 12, 0 To 18)",
  "    For r = 1 To 11",
  "        For c = 0 To 18",
  '            myarray(r, c) = "R" & r & "_C" & c & "_QVC_Register_Value"',
  "        Next c",
  "    Next r",
  '    rec.Title = "Ledger"',
  "    rec.Amount = 995",
  "    Stop",
  '    myarray(11, 18) = "UPDATED_AFTER_STEP"',
  "    Stop",
  "End Sub",
  "",
  "Public Sub testEdges639()",
  "    Dim arrSmall(0 To 4) As Long",
  "    Dim acct As AcctProbe639",
  "    Dim big1d(1 To 600) As Long",
  "    Dim zTrailing As Long",
  "    arrSmall(4) = 44",
  "    Set acct = New AcctProbe639",
  "    acct.Balance = 4200",
  "    big1d(1) = 101",
  "    big1d(600) = 9600",
  "    zTrailing = 777",
  "    Stop",
  "End Sub",
  "",
  "Public Sub OuterWatch639()",
  "    Dim leadArr(0 To 4) As Long",
  "    Dim sharedArr(0 To 2) As Long",
  "    leadArr(4) = 55",
  "    sharedArr(2) = 222",
  "    InnerWatch639",
  "    Stop",
  "End Sub",
  "",
  "Private Sub InnerWatch639()",
  "    Dim sharedArr(0 To 2) As Long",
  "    sharedArr(0) = 11",
  "    Stop",
  "End Sub",
  "",
  "Public Sub testOverflow639()",
  "    Dim leadSmall(0 To 2) As Long",
  "    Dim huge1d(1 To 3500) As Long",
  "    Dim huge2d As Variant",
  "    Dim postRec As TRecord",
  "    Dim postAcct As AcctProbe639",
  "    Dim postScalar As Long",
  "    leadSmall(2) = 333",
  "    huge1d(1) = 5001",
  "    huge1d(3500) = 8500",
  "    ReDim huge2d(1 To 300, 1 To 15)",
  '    huge2d(1, 1) = "CELL_1_1"',
  '    huge2d(300, 15) = "CELL_300_15"',
  '    postRec.Title = "AfterHuge"',
  "    postRec.Amount = 7788",
  "    Set postAcct = New AcctProbe639",
  "    postAcct.Balance = 9100",
  "    postScalar = 31337",
  "    Stop",
  "    postScalar = 42424",
  "    postRec.Amount = 8899",
  "    huge1d(1) = 5002",
  "    Stop",
  "End Sub",
].join(CRLF);

const baseLines = baseCode.split(CRLF);
const TEST999_SUB_LINE =
  baseLines.findIndex((l) => l.includes("Public Sub test999")) + 2;
const FIRST_STOP_LINE = baseLines.findIndex((l) => l.trim() === "Stop") + 1;
const ASSIGN_AFTER_STOP_LINE = FIRST_STOP_LINE + 1;
const SECOND_STOP_LINE = FIRST_STOP_LINE + 2;
const EDGES_SUB_LINE =
  baseLines.findIndex((l) => l.includes("Public Sub testEdges639")) + 2;
const OUTER_WATCH_SUB_LINE =
  baseLines.findIndex((l) => l.includes("Public Sub OuterWatch639")) + 2;
const OVERFLOW_SUB_LINE =
  baseLines.findIndex((l) => l.includes("Public Sub testOverflow639")) + 2;
const OVERFLOW_SECOND_STOP_LINE = baseLines.lastIndexOf("    Stop") + 1;

function driveAddWatchDialog(pid, expression) {
  const script = `
Add-Type -Namespace X -Name W639 -MemberDefinition @"
[DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, System.Text.StringBuilder s, int m);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr h, int id);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessageW(IntPtr h, uint m, IntPtr w, IntPtr l);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessageW(IntPtr h, uint m, IntPtr w, string l);
public delegate bool EnumProc(IntPtr h, IntPtr l);
public static IntPtr FindDialog(int pid, string title) {
  IntPtr found = IntPtr.Zero;
  EnumWindows((h, l) => {
    int o; GetWindowThreadProcessId(h, out o);
    if (o != pid || !IsWindowVisible(h)) return true;
    var s = new System.Text.StringBuilder(64); GetWindowTextW(h, s, 64);
    if (s.ToString() == title) { found = h; return false; }
    return true;
  }, IntPtr.Zero);
  return found;
}
"@
$deadline = (Get-Date).AddSeconds(12)
$dlg = [IntPtr]::Zero
while ((Get-Date) -lt $deadline -and $dlg -eq [IntPtr]::Zero) {
  $dlg = [X.W639]::FindDialog(${pid}, "Add Watch")
  Start-Sleep -Milliseconds 80
}
if ($dlg -eq [IntPtr]::Zero) { exit 1 }
$edit = [X.W639]::GetDlgItem($dlg, 4853)
$ok = [X.W639]::GetDlgItem($dlg, 1)
if ($edit -eq [IntPtr]::Zero -or $ok -eq [IntPtr]::Zero) { exit 2 }
[void][X.W639]::SendMessageW($edit, 0x00B1, [IntPtr]::Zero, [IntPtr](-1))
foreach ($ch in '${expression}'.ToCharArray()) {
  [void][X.W639]::SendMessageW($edit, 0x0102, [IntPtr][int]$ch, [IntPtr]::Zero)
  Start-Sleep -Milliseconds 12
}
Start-Sleep -Milliseconds 80
[void][X.W639]::SendMessageW($ok, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
exit 0
`;
  return new Promise((resolve) => {
    const child = spawn(
      "powershell",
      ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
      {
        stdio: "ignore",
      },
    );
    child.on("exit", (code) => resolve(code));
  });
}

function clearGhostWatches(pid, count = 8) {
  const script = `
Add-Type -Namespace X -Name CW639 -MemberDefinition @"
[DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
[DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, System.Text.StringBuilder s, int m);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassNameW(IntPtr h, System.Text.StringBuilder s, int m);
[DllImport("user32.dll")] public static extern bool PostMessageW(IntPtr h, uint m, IntPtr w, IntPtr l);
public delegate bool EnumProc(IntPtr h, IntPtr l);
public static void Clear(int pid, int n) {
  IntPtr palette = IntPtr.Zero;
  EnumWindows((h, l) => {
    int o; GetWindowThreadProcessId(h, out o);
    if (o != pid) return true;
    var c = new System.Text.StringBuilder(64); GetClassNameW(h, c, 64);
    if (c.ToString() != "VBFloatingPalette") return true;
    var t = new System.Text.StringBuilder(64); GetWindowTextW(h, t, 64);
    if (t.ToString() == "Watches") { palette = h; return false; }
    return true;
  }, IntPtr.Zero);
  if (palette == IntPtr.Zero) return;
  var targets = new System.Collections.Generic.List<IntPtr>();
  EnumChildWindows(palette, (ch, l) => {
    var c = new System.Text.StringBuilder(64); GetClassNameW(ch, c, 64);
    var cn = c.ToString();
    if (cn != "SysHeader32" && cn != "ScrollBar") targets.Add(ch);
    return true;
  }, IntPtr.Zero);
  foreach (var t in targets) {
    for (int i = 0; i < n; i++) {
      PostMessageW(t, 0x0100, (IntPtr)0x24, IntPtr.Zero);
      PostMessageW(t, 0x0101, (IntPtr)0x24, IntPtr.Zero);
      PostMessageW(t, 0x0100, (IntPtr)0x2E, IntPtr.Zero);
      PostMessageW(t, 0x0101, (IntPtr)0x2E, IntPtr.Zero);
    }
  }
}
"@
[X.CW639]::Clear(${pid}, ${count})
Start-Sleep -Milliseconds 120
`;
  return new Promise((resolve) => {
    const child = spawn(
      "powershell",
      ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
      {
        stdio: "ignore",
      },
    );
    child.on("exit", (code) => resolve(code));
  });
}

async function addWatch(expression) {
  const helper = driveAddWatchDialog(api.pid, expression);
  await api.command("addWatch").catch(() => {});
  const exitCode = await helper;
  if (exitCode !== 0) {
    throw new Error(
      `Add Watch dialog helper exited ${exitCode} for '${expression}'`,
    );
  }
}

async function selectPanel(panel) {
  await api.ask(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel=${JSON.stringify(panel)}]');
    if (tab instanceof HTMLElement) tab.click();
    return true;
  })()`);
  await wait(80);
}

async function toggleDomRow(tableId, expression, depth, context = null) {
  const clicked = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#${tableId} [role="row"]:not(.locals-header)')];
    const row = rows.find((r) => {
      const cells = [...r.querySelectorAll('[role="cell"]')];
      const name = (r.querySelector('.locals-name span:last-child')?.textContent || '').trim();
      const rowCtx = (cells[3]?.textContent || '').trim();
      const ctxOk = ${JSON.stringify(context)} === null || rowCtx === ${JSON.stringify(context)};
      return name === ${JSON.stringify(expression)} && Number(r.dataset.depth || '0') === ${depth} && ctxOk && !!r.querySelector('.locals-toggle');
    });
    const btn = row?.querySelector('.locals-toggle');
    btn?.click();
    return !!btn;
  })()`);
  if (!clicked) {
    throw new Error(
      `No expander button in #${tableId} for '${expression}' at depth ${depth}`,
    );
  }
}

async function editLocalDomValue(expression, depth, newLiteral) {
  const opened = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#locals-table [role="row"]:not(.locals-header)')];
    const row = rows.find((r) => {
      const name = (r.querySelector('.locals-name span:last-child')?.textContent || '').trim();
      return name === ${JSON.stringify(expression)} && Number(r.dataset.depth || '0') === ${depth};
    });
    const cell = row?.querySelector('.locals-value-editable');
    cell?.click();
    const input = row?.querySelector('.locals-value-input');
    if (!(input instanceof HTMLInputElement)) return false;
    input.value = ${JSON.stringify(newLiteral)};
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    return true;
  })()`);
  if (!opened) {
    throw new Error(
      `Could not open inline editor in #locals-table for '${expression}' at depth ${depth}`,
    );
  }

  // Capture the rendered cell value on the VERY FIRST poll where the inline <input> closes,
  // wrapped in `{ text }` so `api.ask` does not unwrap outer quotes on VBA String literals (#639).
  const result = await waitFor(
    `inline edit on '${expression}' to commit`,
    async () =>
      api.ask(`(() => {
        if (document.querySelector('#locals-table .locals-value-input')) return null;
        const rows = [...document.querySelectorAll('#locals-table [role="row"]:not(.locals-header)')];
        const row = rows.find((r) => {
          const name = (r.querySelector('.locals-name span:last-child')?.textContent || '').trim();
          return name === ${JSON.stringify(expression)} && Number(r.dataset.depth || '0') === ${depth};
        });
        const cells = row ? [...row.querySelectorAll('[role="cell"]')] : [];
        return { text: (cells[1]?.textContent || '').trim() };
      })()`),
    { budgetMs: 12000, pollMs: 25 },
  );
  return result.text;
}

async function waitDomRowCount(tableId, expectedCount, budgetMs = 20000) {
  return waitFor(
    `#${tableId} DOM count === ${expectedCount}`,
    async () => {
      const domCount = await api.ask(
        `document.querySelectorAll('#${tableId} [role="row"]:not(.locals-header)').length`,
      );
      return domCount === expectedCount ? domCount : null;
    },
    { budgetMs, intervalMs: 20 },
  );
}

async function pauseAtSub(subLine, label) {
  await waitFor(
    label,
    async () => {
      await api.caret(subLine, { module: MOD, project: project.projectId });
      await wait(300);
      await api.command("run");
      return waitFor(
        `${label} break`,
        async () => (await api.state()).debugMode === "break",
        { budgetMs: 5000 },
      ).catch(() => false);
    },
    { budgetMs: 25000 },
  );
}

async function pauseInTest999() {
  await pauseAtSub(TEST999_SUB_LINE, "break in test999");
}

const nativeDialogs = async () =>
  ((await api.dialogs()).dialogs ?? []).filter((d) => d.caption);

console.log(
  "Issue #639: 2D array Locals/Watch expansion performance, accuracy, and burst concurrency\n",
);

try {
  await api.command("reset").catch(() => {});
  await waitFor(
    "initial design mode",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );
  await clearGhostWatches(api.pid);
  await api
    .component("remove", { name: MOD, project: project.projectId })
    .catch(() => {});
  await api
    .component("remove", { name: CLS, project: project.projectId })
    .catch(() => {});
  await api.component("add", {
    name: CLS,
    kind: "class",
    project: project.projectId,
  });
  await api.writeModule(CLS, classCode, project.projectId);
  await api.component("add", {
    name: MOD,
    kind: "module",
    project: project.projectId,
  });
  await api.writeModule(MOD, baseCode, project.projectId);
  await api.pane("open", { module: MOD, project: project.projectId });
  await wait(300);

  const comStart = (await api.perf()).comAlive ?? 0;

  await pauseInTest999();
  await selectPanel("locals");
  // Top-level rows: ReadSQLData639, localSheet, myarray, rec, r, c = 6 rows.
  await waitDomRowCount("locals-table", 6, 10000);

  /* ---- T01 & T02: Sequential 12-member expansion of Variant(0 To 12, 0 To 18) ---- */
  await toggleDomRow("locals-table", "myarray", 0);
  await waitDomRowCount("locals-table", 19, 15000);

  let expected = 19;
  const expandTimes = [];
  for (let r = 0; r <= 11; r++) {
    const started = performance.now();
    await toggleDomRow("locals-table", `myarray(${r})`, 1);
    expected += 19;
    await waitDomRowCount("locals-table", expected, 15000);
    expandTimes.push(Math.round(performance.now() - started));
  }

  const maxExpandMs = Math.max(...expandTimes);
  const avgExpandMs = Math.round(
    expandTimes.reduce((a, b) => a + b, 0) / expandTimes.length,
  );
  const rows247 = (await api.locals()).rows ?? [];
  const row00 = rows247.find((r) => r.expression === "myarray(0,0)");
  const row10 = rows247.find((r) => r.expression === "myarray(1,0)");
  const row1118 = rows247.find((r) => r.expression === "myarray(11,18)");
  const row12 = rows247.find((r) => r.expression === "myarray(12)");

  check(
    "T01: all 12 sub-arrays expanded accurately (247 rows, empty row 0 and populated rows 1..11)",
    rows247.length === 247 &&
      row00?.value === "Empty" &&
      row00?.depth === 2 &&
      row10?.value === '"R1_C0_QVC_Register_Value"' &&
      row10?.depth === 2 &&
      row1118?.value === '"R11_C18_QVC_Register_Value"' &&
      row1118?.depth === 2 &&
      row12?.depth === 1 &&
      row12?.expanded === false,
  );
  check(
    "T02: per-member 2D array expansion stays O(delta) fast without progressive multi-second slowdown",
    maxExpandMs < 900 && expandTimes.at(-1) < 800,
    `avg=${avgExpandMs}ms, max=${maxExpandMs}ms, last=${expandTimes.at(-1)}ms`,
  );

  /* ---- T03: Out-of-order top, middle, and bottom collapse + re-expand ---- */
  let opStart = performance.now();
  await toggleDomRow("locals-table", "myarray(0)", 1);
  await waitDomRowCount("locals-table", 228, 10000);
  const collapseTopMs = Math.round(performance.now() - opStart);

  opStart = performance.now();
  await toggleDomRow("locals-table", "myarray(5)", 1);
  await waitDomRowCount("locals-table", 209, 10000);
  const collapseMidMs = Math.round(performance.now() - opStart);

  opStart = performance.now();
  await toggleDomRow("locals-table", "myarray(5)", 1);
  await waitDomRowCount("locals-table", 228, 10000);
  const expandMidMs = Math.round(performance.now() - opStart);

  opStart = performance.now();
  await toggleDomRow("locals-table", "myarray(11)", 1);
  await waitDomRowCount("locals-table", 209, 10000);
  const collapseBotMs = Math.round(performance.now() - opStart);

  check(
    "T03: top, middle, and bottom collapse/re-expand splice prefix/suffix cleanly and stay fast",
    collapseTopMs < 500 &&
      collapseMidMs < 800 &&
      expandMidMs < 800 &&
      collapseBotMs < 800,
    `top=${collapseTopMs}ms, midCollapse=${collapseMidMs}ms, midExpand=${expandMidMs}ms, botCollapse=${collapseBotMs}ms`,
  );

  /* ---- T04: Zero-delay multi-click burst queues and re-resolves shifted row indices ---- */
  opStart = performance.now();
  await toggleDomRow("locals-table", "myarray(0)", 1);
  await toggleDomRow("locals-table", "myarray(11)", 1);
  await toggleDomRow("locals-table", "myarray(12)", 1);
  await waitDomRowCount("locals-table", 266, 15000);
  const burstMs = Math.round(performance.now() - opStart);
  const rows266 = (await api.locals()).rows ?? [];
  check(
    "T04: zero-delay 3-member burst opens all 13 slices (266 rows) without dropping shifted clicks",
    rows266.length === 266 &&
      rows266.some((r) => r.expression === "myarray(0,18)" && r.depth === 2) &&
      rows266.some((r) => r.expression === "myarray(11,18)" && r.depth === 2) &&
      rows266.some((r) => r.expression === "myarray(12,18)" && r.depth === 2),
    `burst=${burstMs}ms`,
  );

  /* ---- T05: Non-array UDT below 266-row expanded 2D array resolves UIA parent ordinals ---- */
  await toggleDomRow("locals-table", "rec", 0);
  await waitDomRowCount("locals-table", 268, 12000);
  const rows268 = (await api.locals()).rows ?? [];
  const recIdx = rows268.findIndex(
    (r) => r.expression === "rec" && r.depth === 0,
  );
  const udtChildren = [rows268[recIdx + 1], rows268[recIdx + 2]];
  check(
    "T05: UDT fields below 266-row expanded 2D array keep depth 1 and following scalars return to depth 0",
    recIdx >= 0 &&
      rows268[recIdx]?.expanded === true &&
      udtChildren.some(
        (r) =>
          r?.expression === "Amount" && r?.value === "995" && r?.depth === 1,
      ) &&
      udtChildren.some(
        (r) =>
          r?.expression === "Title" &&
          r?.value === '"Ledger"' &&
          r?.depth === 1,
      ) &&
      rows268[recIdx + 3]?.expression === "r" &&
      rows268[recIdx + 3]?.depth === 0 &&
      rows268[recIdx + 4]?.expression === "c" &&
      rows268[recIdx + 4]?.depth === 0,
    `recIdx=${recIdx} slice=${JSON.stringify(rows268.slice(Math.max(0, recIdx), Math.max(0, recIdx) + 5))}`,
  );

  /* ---- T06: Watch panel 2D array expansion stays fast while Locals holds 268 rows ---- */
  await selectPanel("watch");
  const baseWatches = ((await api.watches()).rows ?? []).length;
  await addWatch("myarray");
  await waitDomRowCount("watch-table", baseWatches + 1, 10000);
  await toggleDomRow("watch-table", "myarray", 0);
  await waitDomRowCount("watch-table", baseWatches + 14, 12000);

  let watchExpected = baseWatches + 14;
  const watchTimes = [];
  for (let r = 0; r <= 3; r++) {
    const started = performance.now();
    await toggleDomRow("watch-table", `myarray(${r})`, 1);
    watchExpected += 19;
    await waitDomRowCount("watch-table", watchExpected, 12000);
    watchTimes.push(Math.round(performance.now() - started));
  }
  const watchRows = (await api.watches()).rows ?? [];
  check(
    "T06a: Watch 2D array expansion stays fast (<800ms/click) and accurate while Locals holds 268 rows",
    watchRows.length === baseWatches + 90 &&
      Math.max(...watchTimes) < 800 &&
      watchRows.some(
        (r) =>
          r.expression === "myarray(3,18)" &&
          r.value === '"R3_C18_QVC_Register_Value"' &&
          r.depth === 2,
      ),
    `watchTimes=${watchTimes.join(",")}ms`,
  );

  // Skipped-dimension watch `myarray(4, 0)` (with `myarray(4)` collapsed!) and trailing-paren
  // compound watch `myarray(1, 0) & CStr(42)` below expanded `myarray` must stay at depth 0.
  await addWatch("myarray(4, 0)");
  await waitDomRowCount("watch-table", watchExpected + 1, 10000);
  await addWatch("myarray(1, 0) & CStr(42)");
  await waitDomRowCount("watch-table", watchExpected + 2, 10000);
  const watchRowsWithExtras = (await api.watches()).rows ?? [];
  const skippedDimWatch = watchRowsWithExtras.find(
    (r) => r.expression === "myarray(4, 0)",
  );
  const compoundWatch = watchRowsWithExtras.find(
    (r) => r.expression === "myarray(1, 0) & CStr(42)",
  );
  check(
    "T06b: skipped-dimension and compound Watch expressions below expanded 2D array stay at top-level depth 0",
    skippedDimWatch?.depth === 0 &&
      skippedDimWatch?.value === '"R4_C0_QVC_Register_Value"' &&
      compoundWatch?.depth === 0 &&
      compoundWatch?.value === '"R1_C0_QVC_Register_Value42"',
    JSON.stringify({ skippedDimWatch, compoundWatch }),
  );

  /* ---- T07: Immediate evaluation and F8 stepping with 268 Locals + 90 Watch rows ---- */
  await selectPanel("locals");
  opStart = performance.now();
  const immRes = await api.immediate("? myarray(1, 0), myarray(11, 18)");
  const immMs = Math.round(performance.now() - opStart);
  check(
    "T07a: Immediate evaluation responds promptly while 350+ Locals/Watch rows are expanded",
    immRes?.ran === true &&
      !immRes?.failed &&
      String(immRes?.text ?? "").includes("R11_C18_QVC_Register_Value") &&
      immMs < 1500,
    `imm=${immMs}ms`,
  );

  const inlineFirstFrameValue = await editLocalDomValue(
    "myarray(11,18)",
    2,
    '"INLINE_EDITED_268"',
  );
  check(
    "T07b: inline Locals value edit on deep row 245 with 350+ open rows commits without stale-value flicker",
    inlineFirstFrameValue === '"INLINE_EDITED_268"',
    `firstFrameAfterClose=${inlineFirstFrameValue}`,
  );

  await api.command("stepInto");
  await waitFor(
    "stepped onto assignment line",
    async () => (await api.ui()).currentLine === ASSIGN_AFTER_STOP_LINE,
    {
      budgetMs: 8000,
    },
  );
  await api.command("stepInto");
  await waitFor(
    "deep tail row myarray(11,18) updated after F8 step",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return (
        rows.find((r) => r.expression === "myarray(11,18)")?.value ===
        '"UPDATED_AFTER_STEP"'
      );
    },
    { budgetMs: 12000 },
  );
  check(
    "T07c: F8 step invalidates tail hint/cache and refreshes deep off-screen row 245 accurately",
    true,
  );

  // Clear watch added in T06 while still in Break Mode so Watch stays empty for subsequent suites!
  await clearGhostWatches(api.pid);

  /* ---- T08: Mid-toggle-burst Continue (command 186) + Reset concurrency (#639 crash repro) ---- */
  await api.command("reset");
  await waitFor(
    "design mode before T08",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );

  await pauseInTest999();
  await selectPanel("locals");
  await waitDomRowCount("locals-table", 6, 10000);
  await toggleDomRow("locals-table", "myarray", 0);
  await waitDomRowCount("locals-table", 19, 12000);

  // Fire a 4-slice expand burst and immediately execute Run/Continue (command 186, exact last line of #639's log)!
  await toggleDomRow("locals-table", "myarray(1)", 1);
  await toggleDomRow("locals-table", "myarray(2)", 1);
  await toggleDomRow("locals-table", "myarray(3)", 1);
  await toggleDomRow("locals-table", "myarray(4)", 1);
  await wait(15);
  await api.command("run");
  await waitFor(
    "reached second Stop",
    async () => (await api.ui()).currentLine === SECOND_STOP_LINE,
    { budgetMs: 10000 },
  );
  const dlgsAfterContinue = await nativeDialogs();

  await api.command("reset");
  await waitFor(
    "design mode after T08 reset",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );
  check(
    "T08: Continue (command 186) + Reset during active 2D array expand burst completes with zero crashes or dialogs",
    dlgsAfterContinue.length === 0,
  );

  /* ---- T09 & T10: User-class expansion stability under array shift + >512-row MaxTailRows ---- */
  await api.pane("open", { module: MOD, project: project.projectId });
  await waitFor(
    "break in testEdges639",
    async () => {
      await api.caret(EDGES_SUB_LINE, {
        module: MOD,
        project: project.projectId,
      });
      await wait(300);
      await api.command("run");
      return waitFor(
        "break mode in testEdges639",
        async () => (await api.state()).debugMode === "break",
        { budgetMs: 5000 },
      ).catch(() => false);
    },
    { budgetMs: 25000 },
  );

  await selectPanel("locals");
  // Top-level rows: ReadSQLData639, arrSmall, acct, big1d, zTrailing = 5 rows.
  await waitDomRowCount("locals-table", 5, 10000);

  // Expand user-class `acct` below `arrSmall` first!
  await toggleDomRow("locals-table", "acct", 0);
  await waitFor(
    "acct class members loaded",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return (
        rows.some(
          (r) =>
            r.expression === "Balance" &&
            String(r.value ?? "").trim() === "4200" &&
            r.depth === 1,
        ) &&
        rows.some(
          (r) =>
            r.expression === "Label" &&
            String(r.value ?? "").trim() === '"Checking"' &&
            r.depth === 1,
        )
      );
    },
    { budgetMs: 12000 },
  );

  // Expand `arrSmall` ABOVE `acct` (+5 rows, shifting `acct` from native index 2 -> 7), then collapse `arrSmall`!
  await toggleDomRow("locals-table", "arrSmall", 0);
  await waitDomRowCount("locals-table", 12, 10000);
  const rowsWithShiftedClass = (await api.locals()).rows ?? [];
  const acctShiftedIdx = rowsWithShiftedClass.findIndex(
    (r) => r.expression === "acct" && r.depth === 0,
  );

  await toggleDomRow("locals-table", "arrSmall", 0);
  await waitDomRowCount("locals-table", 7, 10000);
  const rowsAfterCollapseAbove = (await api.locals()).rows ?? [];

  // Collapse `acct` cleanly after index shifts!
  await toggleDomRow("locals-table", "acct", 0);
  await waitDomRowCount("locals-table", 5, 10000);
  check(
    "T09: expanded user-class local preserves its members when array above it expands and collapses",
    acctShiftedIdx === 7 &&
      rowsWithShiftedClass[acctShiftedIdx]?.expanded === true &&
      rowsWithShiftedClass.some(
        (r) =>
          r.expression === "Balance" &&
          String(r.value ?? "").trim() === "4200" &&
          r.depth === 1,
      ) &&
      rowsAfterCollapseAbove.some(
        (r) => r.expression === "acct" && r.expanded === true,
      ) &&
      rowsAfterCollapseAbove.some(
        (r) =>
          r.expression === "Label" &&
          String(r.value ?? "").trim() === '"Checking"' &&
          r.depth === 1,
      ),
  );

  // Expand 600-element `big1d(1 To 600)` (>512 old MaxTailRows ceiling) and verify row 600 + trailing local!
  await toggleDomRow("locals-table", "big1d", 0);
  await waitDomRowCount("locals-table", 605, 20000);
  const rows605 = (await api.locals()).rows ?? [];
  const bigLast = rows605.find((r) => r.expression === "big1d(600)");
  const trailingAfterBig = rows605.find((r) => r.expression === "zTrailing");
  check(
    "T10: 600-element array (>512 old tail ceiling) recovers big1d(600) and trailing local zTrailing intact",
    rows605.length === 605 &&
      bigLast?.value === "9600" &&
      bigLast?.depth === 1 &&
      trailingAfterBig?.value === "777" &&
      trailingAfterBig?.depth === 0,
  );

  await api.command("reset");
  await waitFor(
    "design mode after T10 reset",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );

  /* ---- T11: Same-named Watch expressions across two procedure contexts + zero-delay burst ---- */
  await clearGhostWatches(api.pid);
  await api.pane("open", { module: MOD, project: project.projectId });
  // Launching OuterWatch639 pauses first inside InnerWatch639, where we add `sharedArr`.
  await pauseAtSub(OUTER_WATCH_SUB_LINE, "break in InnerWatch639");
  await selectPanel("watch");
  await addWatch("sharedArr");
  await waitDomRowCount("watch-table", 1, 10000);

  // Continue back to OuterWatch639's Stop so InnerWatch639's sharedArr becomes <Out of context> (rootOrdinal 0).
  await api.command("run");
  await waitFor(
    "paused in OuterWatch639 with InnerWatch639 watch out of context",
    async () => {
      const rows = (await api.watches()).rows ?? [];
      return rows.some(
        (r) =>
          r.expression === "sharedArr" && /out of context/i.test(r.value ?? ""),
      );
    },
    { budgetMs: 10000 },
  );

  await addWatch("leadArr");
  await waitDomRowCount("watch-table", 2, 10000);
  await addWatch("sharedArr");
  await waitDomRowCount("watch-table", 3, 10000);

  // Zero-delay burst: expand leadArr (rootOrdinal 1, +5 children) AND OuterWatch639's sharedArr
  // (rootOrdinal 2, shifted from row 2 -> 7 while rootOrdinal 0 ALSO has expression === "sharedArr")!
  await toggleDomRow("watch-table", "leadArr", 0);
  await toggleDomRow("watch-table", "sharedArr", 0, `${MOD}.OuterWatch639`);
  await waitDomRowCount("watch-table", 11, 12000);
  const disambiguatedWatches = (await api.watches()).rows ?? [];
  check(
    "T11: zero-delay Watch burst disambiguates same-named sharedArr across caller/callee contexts",
    disambiguatedWatches.length === 11 &&
      disambiguatedWatches.some(
        (r) =>
          r.expression === "leadArr(4)" && r.value === "55" && r.depth === 1,
      ) &&
      disambiguatedWatches.some(
        (r) =>
          r.expression === "sharedArr(2)" && r.value === "222" && r.depth === 1,
      ) &&
      disambiguatedWatches.some(
        (r) =>
          r.expression === "sharedArr" &&
          /out of context/i.test(r.value ?? "") &&
          r.depth === 0,
      ),
  );

  await clearGhostWatches(api.pid);
  await api.command("reset");
  await waitFor(
    "design mode after T11",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );

  /* ---- T12..T17: Graceful overflow handling on 3,500-row 1D & 300x15 2D arrays + VK_END trailing recovery ---- */
  await api.pane("open", { module: MOD, project: project.projectId });
  await pauseAtSub(OVERFLOW_SUB_LINE, "break in testOverflow639");
  await selectPanel("locals");
  // Top-level rows: ReadSQLData639, leadSmall, huge1d, huge2d, postRec, postAcct, postScalar = 7 rows.
  await waitDomRowCount("locals-table", 7, 10000);

  opStart = performance.now();
  await toggleDomRow("locals-table", "huge1d", 0);
  const cappedRows = await waitFor(
    "huge1d(1 To 3500) capped expansion with More members and trailing locals",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return rows.some((r) => r.expression === "More members") ? rows : null;
    },
    { budgetMs: 12000 },
  );
  const overflowExpandMs = Math.round(performance.now() - opStart);
  const moreRow = cappedRows.find((r) => r.expression === "More members");
  const placeholderDomState = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#locals-table [role="row"]:not(.locals-header)')];
    const row = rows.find((r) => (r.querySelector('.locals-name span:last-child')?.textContent || '').trim() === 'More members');
    if (!row) return null;
    return {
      hasToggle: !!row.querySelector('.locals-toggle'),
      editable: row.dataset.editable === '1',
      depth: Number(row.dataset.depth || '0'),
    };
  })()`);
  check(
    "T12a: first-expanded 3,500-element array caps reachable items, emits More members, and recovers all 4 trailing locals via VK_END",
    overflowExpandMs < 6000 &&
      cappedRows.length >= 646 &&
      cappedRows.length <= 2065 &&
      cappedRows.some(
        (r) =>
          r.expression === "huge1d(1)" && r.value === "5001" && r.depth === 1,
      ) &&
      moreRow?.value === "Not read (time limit)" &&
      moreRow?.kind === "" &&
      moreRow?.depth === 1 &&
      moreRow?.expandable === false &&
      placeholderDomState?.hasToggle === false &&
      placeholderDomState?.editable === false &&
      placeholderDomState?.depth === 1 &&
      cappedRows.some((r) => r.expression === "huge2d" && r.depth === 0) &&
      cappedRows.some(
        (r) =>
          r.expression === "postRec" && r.depth === 0 && r.expandable === true,
      ) &&
      cappedRows.some(
        (r) =>
          r.expression === "postAcct" && r.depth === 0 && r.expandable === true,
      ) &&
      cappedRows.some(
        (r) =>
          r.expression === "postScalar" && r.value === "31337" && r.depth === 0,
      ),
    `elapsed=${overflowExpandMs}ms, rows=${cappedRows.length}`,
  );

  // Expand `leadSmall(0 To 2)` ABOVE `huge1d` so VBE7 truncates Reachable at row 5 (`leadSmall(2)`),
  // forcing RecoverTail's forward UIA walk to hit the row/time cap and recover trailing locals via VK_END!
  opStart = performance.now();
  await toggleDomRow("locals-table", "leadSmall", 0);
  const tailCappedRows = await waitFor(
    "leadSmall + huge1d tail-walk capped expansion",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return rows.some(
        (r) =>
          r.expression === "leadSmall(2)" && r.value === "333" && r.depth === 1,
      ) && rows.some((r) => r.expression === "More members")
        ? rows
        : null;
    },
    { budgetMs: 12000 },
  );
  const tailCapMs = Math.round(performance.now() - opStart);
  check(
    "T12b: expanding array above 3,500-element array exercises RecoverTail forward-walk cap with More members and intact trailing locals",
    tailCapMs < 6500 &&
      tailCappedRows.length >= 648 &&
      tailCappedRows.length <= 2070 &&
      tailCappedRows.some(
        (r) =>
          r.expression === "huge1d(1)" && r.value === "5001" && r.depth === 1,
      ) &&
      tailCappedRows.some(
        (r) =>
          r.expression === "More members" &&
          r.value === "Not read (time limit)" &&
          r.depth === 1,
      ) &&
      tailCappedRows.some(
        (r) =>
          r.expression === "postScalar" && r.value === "31337" && r.depth === 0,
      ),
    `elapsed=${tailCapMs}ms, rows=${tailCappedRows.length}`,
  );

  // Collapse leadSmall back to 1 row before T13..T17 interactive checks.
  await toggleDomRow("locals-table", "leadSmall", 0);
  await waitFor(
    "leadSmall collapsed above huge1d",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return (
        !rows.some((r) => r.expression === "leadSmall(0)") &&
        rows.some((r) => r.expression === "More members")
      );
    },
    { budgetMs: 10000 },
  );

  // Expand trailing UDT `postRec` (at VBE7 display row ~3,503!), expand trailing user-class `postAcct`,
  // and inline-edit trailing scalar `postScalar` while `huge1d` (3,500 rows) stays expanded above them!
  await toggleDomRow("locals-table", "postRec", 0);
  await waitFor(
    "trailing UDT postRec expanded below 3,500-row capped array",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return (
        rows.some(
          (r) =>
            r.expression === "Amount" && r.value === "7788" && r.depth === 1,
        ) &&
        rows.some(
          (r) =>
            r.expression === "Title" &&
            r.value === '"AfterHuge"' &&
            r.depth === 1,
        )
      );
    },
    { budgetMs: 12000 },
  );

  await toggleDomRow("locals-table", "postAcct", 0);
  await waitFor(
    "trailing user-class postAcct expanded below 3,500-row capped array",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return (
        rows.some(
          (r) =>
            r.expression === "Balance" &&
            String(r.value ?? "").trim() === "9100" &&
            r.depth === 1,
        ) &&
        rows.some(
          (r) =>
            r.expression === "Label" &&
            String(r.value ?? "").trim() === '"Checking"' &&
            r.depth === 1,
        )
      );
    },
    { budgetMs: 12000 },
  );

  const editedTrailingVal = await editLocalDomValue("postScalar", 0, "55555");
  check(
    "T13a: trailing UDT (row ~3,503), trailing user-class, and inline scalar edit all work interactively below a 3,500-row capped array",
    editedTrailingVal === "55555",
    `postScalarAfterInlineEdit=${editedTrailingVal}`,
  );

  // Verify synthetic More members row is tagged non-actionable (no contextmenu popup) AND
  // expanded user-class members stay synchronized across Locals + Watch on both inline edits and Immediate statements!
  const placeholderMenuCheck = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#locals-table [role="row"]:not(.locals-header)')];
    const row = rows.find((r) => (r.querySelector('.locals-name span:last-child')?.textContent || '').trim() === 'More members');
    if (!row) return null;
    row.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
    const menuOpen = !!document.querySelector('.context-menu');
    return { placeholderAttr: row.dataset.placeholder, menuOpen };
  })()`);

  await selectPanel("watch");
  await addWatch("postAcct");
  await waitDomRowCount("watch-table", 1, 10000);
  await toggleDomRow("watch-table", "postAcct", 0);
  await waitFor(
    "postAcct expanded in Watch",
    async () => {
      const rows = (await api.watches()).rows ?? [];
      return rows.some(
        (r) =>
          r.expression === "Balance" &&
          String(r.value ?? "").trim() === "9100" &&
          r.depth === 1,
      );
    },
    { budgetMs: 12000 },
  );

  await selectPanel("locals");
  await editLocalDomValue("Balance", 1, "9250");
  const watchSyncedAfterInline = await waitFor(
    "Watch postAcct.Balance synced to 9250 after Locals inline edit",
    async () => {
      const rows = (await api.watches()).rows ?? [];
      return rows.some(
        (r) =>
          r.expression === "Balance" &&
          String(r.value ?? "").trim() === "9250" &&
          r.depth === 1,
      );
    },
    { budgetMs: 8000 },
  );

  const immClassAssign = await api.immediate("postAcct.Balance = 9400");
  const bothSyncedAfterImmediate = await waitFor(
    "Locals and Watch postAcct.Balance synced to 9400 after Immediate assignment",
    async () => {
      const locRows = (await api.locals()).rows ?? [];
      const watRows = (await api.watches()).rows ?? [];
      return (
        locRows.some(
          (r) =>
            r.expression === "Balance" &&
            String(r.value ?? "").trim() === "9400" &&
            r.depth === 1,
        ) &&
        watRows.some(
          (r) =>
            r.expression === "Balance" &&
            String(r.value ?? "").trim() === "9400" &&
            r.depth === 1,
        )
      );
    },
    { budgetMs: 10000 },
  );
  await clearGhostWatches(api.pid);
  check(
    "T13b: More members suppresses invalid context menus and expanded user-class members sync across Locals, Watch, and Immediate",
    placeholderMenuCheck?.placeholderAttr === "1" &&
      placeholderMenuCheck?.menuOpen === false &&
      watchSyncedAfterInline === true &&
      immClassAssign?.ran === true &&
      !immClassAssign?.failed &&
      bothSyncedAfterImmediate === true,
    JSON.stringify(placeholderMenuCheck),
  );

  // Switch UI language live to Japanese (`ja`) to confirm the synthetic truncation row localizes cleanly!
  await api.settings({ language: "ja" });
  const jaPlaceholder = await waitFor(
    "Japanese localization of More members placeholder row",
    async () =>
      api.ask(`(() => {
        const rows = [...document.querySelectorAll('#locals-table [role="row"]:not(.locals-header)')];
        const hit = rows.find((r) => {
          const cells = [...r.querySelectorAll('[role="cell"]')];
          const expr = (r.querySelector('.locals-name span:last-child')?.textContent || '').trim();
          const kind = (cells[2]?.textContent || '').trim();
          return Number(r.dataset.depth || '0') === 1 && kind === '' && expr.length > 0 && !/^huge1d\\(/i.test(expr) && expr !== 'Amount' && expr !== 'Title' && expr !== 'Balance' && expr !== 'Label';
        });
        if (!hit) return null;
        const cells = [...hit.querySelectorAll('[role="cell"]')];
        const expr = (hit.querySelector('.locals-name span:last-child')?.textContent || '').trim();
        const val = (cells[1]?.textContent || '').trim();
        return expr !== 'More members' && !expr.startsWith('ui.') && !val.startsWith('ui.') ? { expr, val } : null;
      })()`),
    { budgetMs: 8000 },
  );
  await api.settings({ language: "en" });
  await waitFor(
    "restored English More members placeholder",
    async () =>
      api.ask(`(() => {
        const rows = [...document.querySelectorAll('#locals-table [role="row"]:not(.locals-header)')];
        return rows.some((r) => (r.querySelector('.locals-name span:last-child')?.textContent || '').trim() === 'More members');
      })()`),
    { budgetMs: 8000 },
  );
  check(
    "T14: More members truncation placeholder localizes cleanly in live DOM (ja -> en) with zero raw keys",
    !!jaPlaceholder,
    JSON.stringify(jaPlaceholder),
  );

  // Step (F8) across Stop -> postScalar = 42424 -> postRec.Amount = 8899 -> huge1d(1) = 5002!
  opStart = performance.now();
  for (let s = 0; s < 4; s++) {
    await api.command("stepInto");
    await wait(120);
  }
  await waitFor(
    "reached second Stop in testOverflow639 and refreshed capped + trailing rows",
    async () => {
      if ((await api.ui()).currentLine !== OVERFLOW_SECOND_STOP_LINE)
        return false;
      const rows = (await api.locals()).rows ?? [];
      return (
        rows.some(
          (r) =>
            r.expression === "huge1d(1)" && r.value === "5002" && r.depth === 1,
        ) &&
        rows.some((r) => r.expression === "More members" && r.depth === 1) &&
        rows.some(
          (r) =>
            r.expression === "Amount" && r.value === "8899" && r.depth === 1,
        ) &&
        rows.some(
          (r) =>
            r.expression === "postScalar" &&
            r.value === "42424" &&
            r.depth === 0,
        )
      );
    },
    { budgetMs: 12000 },
  );
  const overflowStepsMs = Math.round(performance.now() - opStart);
  check(
    "T15: F8 stepping with 3,500-row capped array + expanded trailing UDT refreshes head and tail mutations in bounded time",
    overflowStepsMs < 10000,
    `4-step burst + settle=${overflowStepsMs}ms`,
  );

  // Watch panel 3,500-row overflow + trailing Watch recovery!
  await selectPanel("watch");
  await addWatch("huge1d");
  await waitDomRowCount("watch-table", 1, 10000);
  await addWatch("postScalar");
  await waitDomRowCount("watch-table", 2, 10000);
  await toggleDomRow("watch-table", "huge1d", 0);
  const cappedWatches = await waitFor(
    "Watch huge1d(1 To 3500) capped with More members and trailing postScalar watch",
    async () => {
      const rows = (await api.watches()).rows ?? [];
      return rows.some((r) => r.expression === "More members") ? rows : null;
    },
    { budgetMs: 12000 },
  );
  check(
    "T16: Watch panel caps 3,500-row array gracefully with More members and preserves trailing postScalar watch at depth 0",
    cappedWatches.some(
      (r) =>
        r.expression === "huge1d(1)" && r.value === "5002" && r.depth === 1,
    ) &&
      cappedWatches.some(
        (r) =>
          r.expression === "More members" &&
          r.value === "Not read (time limit)" &&
          r.depth === 1 &&
          r.expandable === false,
      ) &&
      cappedWatches.some(
        (r) =>
          r.expression === "postScalar" && r.value === "42424" && r.depth === 0,
      ),
    `watchRows=${cappedWatches.length}`,
  );
  await clearGhostWatches(api.pid);

  // Switch back to Locals, collapse huge1d (clearing _tailCapped!), then expand 300x15 2D sheet-range
  // array huge2d (300 slices < 640 guaranteed threshold => zero false truncation) + expand huge2d(300) in O(delta)!
  await selectPanel("locals");
  await toggleDomRow("locals-table", "huge1d", 0);
  await waitFor(
    "huge1d collapsed and More members cleared",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return (
        !rows.some((r) => r.expression === "More members") && rows.length === 9
      );
    },
    { budgetMs: 10000 },
  );

  await toggleDomRow("locals-table", "huge2d", 0);
  await waitDomRowCount("locals-table", 309, 15000);
  opStart = performance.now();
  await toggleDomRow("locals-table", "huge2d(300)", 1);
  await waitDomRowCount("locals-table", 324, 12000);
  const huge2dLastSliceMs = Math.round(performance.now() - opStart);
  const rows325 = (await api.locals()).rows ?? [];
  check(
    "T17: collapsing 3,500-row capped array clears truncation state, and 300x15 2D array expands cleanly with O(delta) 300th-slice access",
    !rows325.some((r) => r.expression === "More members") &&
      huge2dLastSliceMs < 900 &&
      rows325.some(
        (r) =>
          r.expression === "huge2d(300,15)" &&
          r.value === '"CELL_300_15"' &&
          r.depth === 2,
      ) &&
      rows325.some(
        (r) => r.expression === "Amount" && r.value === "8899" && r.depth === 1,
      ) &&
      rows325.some(
        (r) =>
          r.expression === "postScalar" && r.value === "42424" && r.depth === 0,
      ),
    `huge2d(300) expand=${huge2dLastSliceMs}ms`,
  );

  await api.command("reset");
  await waitFor(
    "design mode after T17 reset",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );

  const comEnd = (await api.perf()).comAlive ?? 0;
  check(
    "T18: COM wrapper count stays bounded across 3,500-row overflow recoveries, 2D arrays, class expansions, inline edits, Watch reads, and Reset",
    comEnd - comStart < 40,
    `start=${comStart}, end=${comEnd}`,
  );
} finally {
  await api.settings({ language: "en" }).catch(() => {});
  await clearGhostWatches(api.pid).catch(() => {});
  await api.command("reset").catch(() => {});
  await scratch.dispose().catch(() => {});
  await scratchClass.dispose().catch(() => {});
}

process.exit(done());
