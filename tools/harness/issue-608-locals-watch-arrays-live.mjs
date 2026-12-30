/*
 * Live regression suite for issue #608:
 *   1. Locals pane expanding the LAST row in scope (e.g. a 2D Variant(0 to 12, 0 to 18) array,
 *      a typed 2D Long array, or a UDT), plus multi-level array expansion and collapse.
 *   2. Clicking an empty module node (e.g. ReadSQLData/ReadSQLData with zero module-level vars)
 *      never drops locals below it, while a module WITH module-level vars expands cleanly.
 *   3. Watch pane displaying expand carets and expanding/collapsing multi-dimensional arrays and
 *      Collections (including tail recovery of watches below an expanded watch, and clearing
 *      expandability on <Out of context>).
 *   4. Unallocated dynamic arrays (Variant()) render without a bogus expander caret.
 *
 * Run against DebugFixture.xlsm (isolated prefs recommended):
 *   node tools\harness\issue-608-locals-watch-arrays-live.mjs
 */

import { writeFileSync } from "node:fs";
import { spawn } from "node:child_process";
import { open, reporter, scratchModule, wait, waitFor } from "./xlide-api.mjs";

const SHOT_DIR = process.env.XLIDE_608_SHOT_DIR ?? "";
const api = await open({});
const projectRows = (await api.projects()).projects;
const project =
  projectRows.find((one) => /debugfixture/i.test(one.project ?? "")) ??
  projectRows.find((one) => !/^personal\.xlsb$/i.test(one.project ?? "")) ??
  projectRows[0];
const { check, done } = reporter();
const CRLF = "\r\n";

const MOD_EMPTY = "ReadSQLData";
const MOD_WITH_VARS = `ReadSQLModVars${process.pid % 1000}`;
const scratchEmpty = scratchModule(api, project.projectId, MOD_EMPTY);
const scratchWithVars = scratchModule(api, project.projectId, MOD_WITH_VARS);

const codeEmptyMod = [
  "Option Explicit",
  "",
  "Private Type PointRec",
  "    X As Long",
  "    Y As String",
  "End Type",
  "",
  "Public Sub OuterCaller()",
  "    Dim myarray() As Variant",
  "    ReDim myarray(0 To 12, 0 To 18)",
  "    myarray(0, 0) = \"A0\"",
  "    myarray(0, 1) = 42",
  "    myarray(12, 18) = \"Last\"",
  "    Dim arrUnalloc() As Variant",
  "    Dim arrJagged(0 To 1) As Variant",
  "    arrJagged(0) = Array(10, 20)",
  "    arrJagged(1) = Array(30, 40)",
  "    Dim arrLong(0 To 2, 0 To 2) As Long",
  "    arrLong(0, 0) = 99",
  "    Dim c As Collection",
  "    Set c = New Collection",
  "    c.Add \"first\": c.Add \"second\"",
  "    Dim pt As PointRec",
  "    pt.X = 11: pt.Y = \"pt\"",
  "    InnerCallee myarray",
  "    InnerWithColl myarray, c",
  "    Stop",
  "End Sub",
  "",
  "Private Sub InnerCallee(ByRef myarray() As Variant)",
  "    Stop",
  "    Debug.Print myarray(0, 0)",
  "End Sub",
  "",
  "Private Sub InnerWithColl(ByRef grid() As Variant, ByVal c As Collection)",
  "    Stop",
  "    Debug.Print c.Count",
  "End Sub",
].join(CRLF);

const codeWithModVars = [
  "Option Explicit",
  "Private m_moduleTag As String",
  "",
  "Public Sub RunWithModVars()",
  "    m_moduleTag = \"mod-val\"",
  "    Dim x As Long",
  "    x = 7",
  "    Stop",
  "End Sub",
].join(CRLF);

function driveAddWatchDialog(pid, expression) {
  const script = `
Add-Type -Namespace X -Name W608 -MemberDefinition @"
[DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowTextW(IntPtr h, System.Text.StringBuilder s, int m);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr h, int id);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessageW(IntPtr h, uint m, IntPtr w, IntPtr l);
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
  $dlg = [X.W608]::FindDialog(${pid}, "Add Watch")
  Start-Sleep -Milliseconds 100
}
if ($dlg -eq [IntPtr]::Zero) { exit 1 }
$edit = [X.W608]::GetDlgItem($dlg, 4853)
$ok = [X.W608]::GetDlgItem($dlg, 1)
if ($edit -eq [IntPtr]::Zero -or $ok -eq [IntPtr]::Zero) { exit 2 }
foreach ($ch in '${expression}'.ToCharArray()) {
  [void][X.W608]::SendMessageW($edit, 0x0102, [IntPtr][int]$ch, [IntPtr]::Zero)
  Start-Sleep -Milliseconds 15
}
Start-Sleep -Milliseconds 100
[void][X.W608]::SendMessageW($ok, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
exit 0
`;
  return new Promise((resolve) => {
    const child = spawn("powershell", ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script], {
      stdio: "ignore",
    });
    child.on("exit", (code) => resolve(code));
  });
}

async function addWatch(expression) {
  const helper = driveAddWatchDialog(api.pid, expression);
  await api.command("addWatch").catch(() => {});
  const exitCode = await helper;
  if (exitCode !== 0) {
    throw new Error(`Add Watch dialog helper exited ${exitCode} for '${expression}'`);
  }
}

async function selectPanel(panel) {
  await api.ask(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel=${JSON.stringify(panel)}]');
    if (tab instanceof HTMLElement) tab.click();
    return true;
  })()`);
  await wait(120);
}

async function toggleRow(tableId, expression, depth) {
  const isWatch = tableId === "watch-table";
  await waitFor(`${tableId} DOM synced`, async () => {
    const domCount = await api.ask(`document.querySelectorAll('#${tableId} [role="row"]:not(.locals-header)').length`);
    const apiCount = (isWatch ? (await api.watches()).rows : (await api.locals()).rows)?.length ?? 0;
    return domCount === apiCount && apiCount > 0;
  }, { budgetMs: 8000 });

  const clicked = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#${tableId} [role="row"]:not(.locals-header)')];
    const row = rows.find((r) => {
      const name = (r.querySelector('.locals-name span:last-child')?.textContent || '').trim();
      return name === ${JSON.stringify(expression)} && Number(r.dataset.depth || '0') === ${depth};
    });
    const btn = row?.querySelector('.locals-toggle');
    btn?.click();
    return !!btn;
  })()`);
  if (!clicked) {
    throw new Error(`No expander button in #${tableId} for '${expression}' at depth ${depth}`);
  }
}

async function waitLocals(what, predicate, budgetMs = 10000) {
  return waitFor(what, async () => {
    const rows = (await api.locals()).rows ?? [];
    return predicate(rows) ? rows : null;
  }, { budgetMs });
}

async function waitWatches(what, predicate, budgetMs = 10000) {
  return waitFor(what, async () => {
    const rows = (await api.watches()).rows ?? [];
    return predicate(rows) ? rows : null;
  }, { budgetMs });
}

async function captureIfRequested(filename) {
  if (!SHOT_DIR) return;
  const shot = await api.capture("frame");
  writeFileSync(`${SHOT_DIR}\\${filename}`, Buffer.from(shot));
}

try {
  await api.command("reset").catch(() => {});
  await api.component("remove", { name: MOD_EMPTY, project: project.projectId }).catch(() => {});
  await api.component("remove", { name: MOD_WITH_VARS, project: project.projectId }).catch(() => {});

  await api.component("add", { name: MOD_EMPTY, kind: "module", project: project.projectId });
  await api.writeModule(MOD_EMPTY, codeEmptyMod, project.projectId);
  await api.pane("open", { module: MOD_EMPTY, project: project.projectId });

  await waitFor("break at InnerCallee", async () => {
    await api.caret(9, { module: MOD_EMPTY, project: project.projectId });
    await wait(500);
    await api.command("run");
    return waitFor("break mode", async () => (await api.state()).debugMode === "break", { budgetMs: 5000 }).catch(() => false);
  }, { budgetMs: 25000 });

  await selectPanel("locals");

  /* ---- 1. Exact @JimG740 Locals scenario: last-row Variant(0 to 12, 0 to 18) ---- */
  const innerInit = await waitLocals("InnerCallee 2-row locals", (rows) =>
    rows.length === 2 && rows[0].expression === MOD_EMPTY && rows[1].expression === "myarray",
  );
  check("InnerCallee matches @JimG740 layout (module row + last-row Variant(0 to 12, 0 to 18))",
    innerInit[1].kind === "Variant(0 to 12, 0 to 18)" && innerInit[1].expandable === true,
    JSON.stringify(innerInit.map((r) => `${r.expression}:${r.kind}`)));

  await toggleRow("locals-table", "myarray", 0);
  const locLevel1 = await waitLocals("myarray expanded to 13 slices", (rows) =>
    rows.some((r) => r.expression === "myarray" && r.expanded)
    && rows.filter((r) => r.depth === 1 && /^myarray\(\d+\)$/.test(r.expression)).length === 13,
  );
  check("last-row 2D Variant array expands to all 13 first-dimension slices in Locals",
    locLevel1.some((r) => r.depth === 1 && r.expression === "myarray(0)")
    && locLevel1.some((r) => r.depth === 1 && r.expression === "myarray(12)"),
    `total=${locLevel1.length}`);

  await toggleRow("locals-table", "myarray(0)", 1);
  const locLevel2 = await waitLocals("myarray(0) expanded to 19 elements", (rows) =>
    rows.some((r) => r.depth === 2 && r.expression === "myarray(0,0)" && r.value === "\"A0\"")
    && rows.some((r) => r.depth === 2 && r.expression === "myarray(0,1)" && r.value === "42")
    && rows.filter((r) => r.depth === 2 && /^myarray\(0,\d+\)$/.test(r.expression)).length === 19,
  );
  check("expanding myarray(0) reveals all 19 second-dimension elements at depth 2 in Locals",
    locLevel2.some((r) => r.depth === 1 && r.expression === "myarray(1)"),
    `total=${locLevel2.length}`);

  await captureIfRequested("issue-608-live-locals-array.bmp");

  await toggleRow("locals-table", "myarray(12)", 1);
  const locLastSlice = await waitLocals("myarray(12) expanded", (rows) =>
    rows.some((r) => r.depth === 2 && r.expression === "myarray(12,18)" && r.value === "\"Last\""),
  );
  check("expanding last slice myarray(12) reveals myarray(12,18)=\"Last\" at depth 2",
    locLastSlice.some((r) => r.depth === 2 && r.expression === "myarray(12,18)" && r.value === "\"Last\""),
    `total=${locLastSlice.length}`);

  await toggleRow("locals-table", "myarray(12)", 1);
  await waitLocals("myarray(12) collapsed", (rows) => !rows.some((r) => r.expression === "myarray(12,18)"));
  await toggleRow("locals-table", "myarray(0)", 1);
  await waitLocals("myarray(0) collapsed", (rows) => !rows.some((r) => r.expression === "myarray(0,0)"));
  await toggleRow("locals-table", "myarray", 0);
  const locCollapsed = await waitLocals("myarray collapsed back to 2 rows", (rows) => rows.length === 2);
  check("multi-level Locals array collapses cleanly back to 2 top-level rows",
    locCollapsed.length === 2 && !locCollapsed[1].expanded,
    `count=${locCollapsed.length}`);

  // Clicking an empty module node (ReadSQLData with 0 module vars) shows <No Variables> at
  // depth 1 and MUST preserve myarray at depth 0!
  const localsContextText = await api.ask("document.getElementById('locals-context')?.hidden ? '' : (document.getElementById('locals-context')?.textContent || '')");
  check("Locals context strip displays active procedure InnerCallee above the table",
    /ReadSQLData\.InnerCallee/i.test(localsContextText),
    localsContextText);

  await toggleRow("locals-table", MOD_EMPTY, 0);
  const afterEmptyMod = await waitLocals("empty module row expands with <No Variables> while keeping myarray", (rows) =>
    rows.some((r) => r.depth === 1 && /<No Variables>/i.test(r.value))
    && rows.some((r) => r.depth === 0 && r.expression === "myarray"),
  );
  check("expanding empty module row ReadSQLData shows <No Variables> and preserves following locals",
    afterEmptyMod.some((r) => r.depth === 1 && /<No Variables>/i.test(r.value))
    && afterEmptyMod.some((r) => r.depth === 0 && r.expression === "myarray"),
    JSON.stringify(afterEmptyMod.map((r) => `${r.depth}:${r.expression}=${r.value}`)));
  await toggleRow("locals-table", MOD_EMPTY, 0);
  await waitLocals("empty module row collapsed back to 2 rows", (rows) => rows.length === 2);

  // Double-clicking an expandable Locals row toggles it too.
  await waitFor("locals-table DOM synced to 2 rows before dblclick", async () =>
    (await api.ask("document.querySelectorAll('#locals-table .locals-row:not(.locals-header)').length")) === 2,
  { budgetMs: 8000 });
  await api.ask(`(() => {
    const row = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')]
      .find((r) => (r.querySelector('.locals-name span:last-child')?.textContent || '').trim() === 'myarray');
    row?.querySelector('.locals-name')?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    return true;
  })()`);
  const afterDblClick = await waitLocals("myarray expanded via double-click", (rows) =>
    rows.some((r) => r.depth === 1 && r.expression === "myarray(0)"),
  );
  check("double-clicking an expandable Locals row expands it",
    afterDblClick.some((r) => r.depth === 1 && r.expression === "myarray(0)"));
  await toggleRow("locals-table", "myarray", 0);
  await waitLocals("myarray collapsed after double-click", (rows) => rows.length === 2);

  /* ---- 2. Exact @JimG740 Watch pane scenario: array with caret + multi-level expansion ---- */
  await addWatch("myarray");
  await selectPanel("watch");

  const watchInit = await waitWatches("myarray watch with expandable caret", (rows) =>
    rows.some((r) => r.expression === "myarray" && r.expandable === true),
  );
  const domHasWatchCaret = await waitFor("Watch DOM renders caret for myarray", async () =>
    api.ask(`(() => {
      const row = [...document.querySelectorAll('#watch-table .watch-row:not(.locals-header)')]
        .find((r) => (r.querySelector('.locals-name span:last-child')?.textContent || '').trim() === 'myarray');
      return !!row?.querySelector('.locals-toggle');
    })()`),
  { budgetMs: 8000 }).catch(() => false);
  check("Watch pane displays myarray WITH an expand caret",
    watchInit[0].expandable === true && domHasWatchCaret === true,
    JSON.stringify(watchInit[0]));

  await toggleRow("watch-table", "myarray", 0);
  const watchLevel1 = await waitWatches("myarray expanded to 13 slices in Watch", (rows) =>
    rows.some((r) => r.expression === "myarray" && r.expanded)
    && rows.filter((r) => r.depth === 1 && /^myarray\(\d+\)$/.test(r.expression)).length === 13,
  );
  check("Watch pane expands myarray to all 13 first-dimension slices at depth 1",
    watchLevel1.some((r) => r.depth === 1 && r.expression === "myarray(0)")
    && watchLevel1.some((r) => r.depth === 1 && r.expression === "myarray(12)"),
    `total=${watchLevel1.length}`);

  await toggleRow("watch-table", "myarray(0)", 1);
  const watchLevel2 = await waitWatches("myarray(0) expanded to 19 elements in Watch", (rows) =>
    rows.some((r) => r.depth === 2 && r.expression === "myarray(0,0)" && r.value === "\"A0\"")
    && rows.some((r) => r.depth === 2 && r.expression === "myarray(0,1)" && r.value === "42")
    && rows.filter((r) => r.depth === 2 && /^myarray\(0,\d+\)$/.test(r.expression)).length === 19,
  );
  check("Watch pane expands myarray(0) to all 19 second-dimension elements at depth 2",
    watchLevel2.some((r) => r.depth === 1 && r.expression === "myarray(1)"),
    `total=${watchLevel2.length}`);

  await captureIfRequested("issue-608-live-watch-array.bmp");

  // Keyboard ArrowLeft collapses myarray(0) in Watch!
  await api.ask(`(() => {
    const row = [...document.querySelectorAll('#watch-table .watch-row:not(.locals-header)')]
      .find((r) => (r.querySelector('.locals-name span:last-child')?.textContent || '').trim() === 'myarray(0)');
    row?.focus();
    row?.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true }));
    return true;
  })()`);
  await waitWatches("myarray(0) collapsed via ArrowLeft in Watch", (rows) =>
    !rows.some((r) => r.expression === "myarray(0,0)"),
  );
  check("Watch pane supports ArrowLeft keyboard collapse on expanded array slice", true);

  await toggleRow("watch-table", "myarray", 0);
  const watchCollapsed = await waitWatches("myarray collapsed in Watch", (rows) =>
    rows.length === 1 && !rows[0].expanded,
  );
  check("Watch pane collapses myarray cleanly back to 1 row", watchCollapsed.length === 1);

  /* ---- 3. Continue to InnerWithColl: two watches (tail recovery across Watch rows!) ---- */
  await api.command("run");
  await waitFor("break at InnerWithColl", async () => {
    const rows = (await api.locals()).rows ?? [];
    return rows.some((r) => r.expression === "c") && rows.some((r) => r.expression === "grid");
  }, { budgetMs: 10000 });

  await addWatch("grid");
  await addWatch("c");
  await waitWatches("grid and c watches present and expandable", (rows) =>
    rows.some((r) => r.expression === "grid" && r.expandable)
    && rows.some((r) => r.expression === "c" && r.expandable),
  );

  // Expand grid -> verify c (second watch below it) is recovered at depth 0!
  await toggleRow("watch-table", "grid", 0);
  const watchTail = await waitWatches("c preserved below expanded grid in Watch", (rows) =>
    rows.some((r) => r.depth === 1 && r.expression === "grid(0)")
    && rows.some((r) => r.depth === 0 && r.expression === "c" && r.expandable),
  );
  check("Watch tail recovery preserves watches below an expanded array watch",
    watchTail.some((r) => r.depth === 0 && r.expression === "c"),
    `total=${watchTail.length}`);

  // Expand c (last watch, recovered in tail!) -> verify Collection items appear at depth 1!
  await toggleRow("watch-table", "c", 0);
  const watchColl = await waitWatches("Collection watch expanded below expanded array", (rows) =>
    rows.some((r) => r.depth === 1 && r.expression === "Item 1" && r.value === "\"first\"")
    && rows.some((r) => r.depth === 1 && r.expression === "Item 2" && r.value === "\"second\""),
  );
  check("last-row Collection watch below an expanded array expands to Item 1 and Item 2",
    watchColl.some((r) => r.depth === 1 && r.expression === "Item 2" && r.value === "\"second\""));

  /* ---- 4. Continue to OuterCaller: unallocated array, jagged array, last-row UDT, out-of-context watch ---- */
  await api.command("run");
  await waitLocals("OuterCaller locals", (rows) =>
    rows.some((r) => r.expression === "arrUnalloc")
    && rows.some((r) => r.expression === "pt"),
  );

  const outerWatches = await waitWatches("InnerCallee watch goes Out of context", (rows) =>
    rows.some((r) => r.expression === "myarray" && /out of context/i.test(r.value) && r.expandable === false),
  );
  check("Out-of-context Watch row removes expand caret (expandable=false)",
    outerWatches.some((r) => r.expression === "myarray" && !r.expandable),
    JSON.stringify(outerWatches.find((r) => r.expression === "myarray")));

  await selectPanel("locals");
  const outerLocals = (await api.locals()).rows ?? [];
  const unalloc = outerLocals.find((r) => r.expression === "arrUnalloc");
  check("unallocated dynamic array Variant() does not show an expander caret",
    unalloc?.kind === "Variant()" && unalloc?.expandable === false,
    JSON.stringify(unalloc));

  // Expand last-row UDT `pt`!
  await toggleRow("locals-table", "pt", 0);
  const udtExpanded = await waitLocals("last-row UDT pt expanded", (rows) =>
    rows.some((r) => r.depth === 1 && r.expression === "X" && r.value === "11")
    && rows.some((r) => r.depth === 1 && r.expression === "Y" && r.value === "\"pt\""),
  );
  check("last-row UDT expands cleanly to its fields at depth 1",
    udtExpanded.some((r) => r.depth === 1 && r.expression === "X" && r.value === "11")
    && udtExpanded.some((r) => r.depth === 1 && r.expression === "Y" && r.value === "\"pt\""));

  // Expand jagged array `arrJagged` -> `arrJagged(0)` -> `arrJagged(0)(0)=10`!
  await toggleRow("locals-table", "arrJagged", 0);
  await waitLocals("arrJagged level 1", (rows) => rows.some((r) => r.depth === 1 && r.expression === "arrJagged(0)"));
  await toggleRow("locals-table", "arrJagged(0)", 1);
  const jaggedExpanded = await waitLocals("arrJagged level 2", (rows) =>
    rows.some((r) => r.depth === 2 && r.expression === "arrJagged(0)(0)" && r.value === "10")
    && rows.some((r) => r.depth === 2 && r.expression === "arrJagged(0)(1)" && r.value === "20"),
  );
  check("jagged array expands cleanly across 2 levels alongside expanded last-row UDT",
    jaggedExpanded.some((r) => r.depth === 2 && r.expression === "arrJagged(0)(1)" && r.value === "20")
    && jaggedExpanded.some((r) => r.depth === 1 && r.expression === "X" && r.value === "11"));

  /* ---- 5. Module WITH module-level variables expands its module node cleanly ---- */
  await api.command("reset");
  await waitFor("design mode", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  await api.component("add", { name: MOD_WITH_VARS, kind: "module", project: project.projectId });
  await api.writeModule(MOD_WITH_VARS, codeWithModVars, project.projectId);
  await api.pane("open", { module: MOD_WITH_VARS, project: project.projectId });

  await waitFor("break in RunWithModVars", async () => {
    await api.caret(5, { module: MOD_WITH_VARS, project: project.projectId });
    await wait(500);
    await api.command("run");
    return waitFor("break mode", async () => (await api.state()).debugMode === "break", { budgetMs: 5000 }).catch(() => false);
  }, { budgetMs: 25000 });

  await waitLocals("module-with-vars locals", (rows) =>
    rows.some((r) => r.expression === MOD_WITH_VARS) && rows.some((r) => r.expression === "x" && r.value === "7"),
  );
  await toggleRow("locals-table", MOD_WITH_VARS, 0);
  const modVarsExpanded = await waitLocals("module-level variable m_moduleTag visible", (rows) =>
    rows.some((r) => r.depth === 1 && r.expression === "m_moduleTag" && r.value === "\"mod-val\"")
    && rows.some((r) => r.depth === 0 && r.expression === "x" && r.value === "7"),
  );
  check("module row with module-level variables expands to show Private variables while keeping locals",
    modVarsExpanded.some((r) => r.depth === 1 && r.expression === "m_moduleTag")
    && modVarsExpanded.some((r) => r.depth === 0 && r.expression === "x"));
} finally {
  await api.command("reset").catch(() => {});
  await scratchEmpty.dispose();
  await scratchWithVars.dispose();
}

process.exit(done());
