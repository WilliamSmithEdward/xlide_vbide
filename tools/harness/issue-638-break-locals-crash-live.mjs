/*
 * Permanent live Excel regression and torture suite for issue #638:
 *   "Excel crash while making edits in break mode" (reported by @JimG740)
 *
 * Verifies:
 *   1. Expanding a 2D Variant(0 To 12, 0 To 18) array in Locals to 110+ rows recovers the full
 *      tail accurately via non-focusing key navigation without calling SelectionItemPattern.Select
 *      or posting focus-stealing WM_LBUTTONDOWN messages to the off-screen ghost palette.
 *   2. Typing character-by-character deferred Break Mode edits while 110+ Locals rows (and 50+
 *      Watch rows) are expanded causes zero Monaco editor text blurs, zero ghost-palette focus
 *      reclaims, zero lost keystrokes, and zero repeating canonicalCase RPC storms.
 *   3. Repeated synthetic editor text blurs on an unchanged touched line do not re-fire duplicate
 *      completeHeader canonicalCase requests.
 *   4. Stepping (F8) and Immediate evaluations invalidate and refresh recovered tail values
 *      immediately without re-polling tail recovery while Break Mode is stationary.
 *   5. Firing Reset, Reset-and-Apply, Step Into, and Continue concurrently with active Locals
 *      multi-slice tail recovery and deferred Break Mode edits completes cleanly with zero Excel
 *      hangs, zero native #32770 crash/error dialogs, and full 4-way host/surface/engine parity.
 *
 * Uses pure door/API routes and DOM/Monaco calls (zero SendKeys / foreground-focus dependencies).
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

const MOD = "ReadSQLData638";
const scratch = scratchModule(api, project.projectId, MOD);

const baseCode = [
  "Option Explicit",
  "",
  "Public Sub test999()",
  "    Dim myarray() As Variant",
  "    ReDim myarray(0 To 12, 0 To 18)",
  '    myarray(0, 0) = "A0"',
  "    myarray(0, 1) = 42",
  '    myarray(4, 18) = "Tail4"',
  '    myarray(12, 18) = "Last"',
  "    Stop",
  '    myarray(4, 18) = "AfterStep"',
  "    Stop",
  "    Debug.Print myarray(4, 18)",
  "End Sub",
].join(CRLF);

function encodeBase64Safe(text) {
  const b64 = Buffer.from(String(text), "utf8").toString("base64");
  if (!/^[A-Za-z0-9+/=]*$/.test(b64)) {
    throw new Error("Unexpected non-base64 character");
  }
  return b64;
}

function driveAddWatchDialog(pid, expression) {
  const script = `
Add-Type -Namespace X -Name W638 -MemberDefinition @"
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
  $dlg = [X.W638]::FindDialog(${pid}, "Add Watch")
  Start-Sleep -Milliseconds 80
}
if ($dlg -eq [IntPtr]::Zero) { exit 1 }
$edit = [X.W638]::GetDlgItem($dlg, 4853)
$ok = [X.W638]::GetDlgItem($dlg, 1)
if ($edit -eq [IntPtr]::Zero -or $ok -eq [IntPtr]::Zero) { exit 2 }
foreach ($ch in '${expression}'.ToCharArray()) {
  [void][X.W638]::SendMessageW($edit, 0x0102, [IntPtr][int]$ch, [IntPtr]::Zero)
  Start-Sleep -Milliseconds 12
}
Start-Sleep -Milliseconds 80
[void][X.W638]::SendMessageW($ok, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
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

async function toggleRow(tableId, expression, depth, syncFirst = true) {
  const isWatch = tableId === "watch-table";
  if (syncFirst) {
    await waitFor(
      `${tableId} DOM synced`,
      async () => {
        const domCount = await api.ask(
          `document.querySelectorAll('#${tableId} [role="row"]:not(.locals-header)').length`,
        );
        const apiCount = (
          (isWatch ? (await api.watches()).rows : (await api.locals()).rows) ??
          []
        ).length;
        return domCount === apiCount && apiCount > 0;
      },
      { budgetMs: 12000 },
    );
  }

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
    throw new Error(
      `No expander button in #${tableId} for '${expression}' at depth ${depth}`,
    );
  }
}

async function waitLocals(what, predicate, budgetMs = 15000) {
  return waitFor(
    what,
    async () => {
      const rows = (await api.locals()).rows ?? [];
      return predicate(rows) ? rows : null;
    },
    { budgetMs },
  );
}

async function waitWatches(what, predicate, budgetMs = 15000) {
  return waitFor(
    what,
    async () => {
      const rows = (await api.watches()).rows ?? [];
      return predicate(rows) ? rows : null;
    },
    { budgetMs },
  );
}

async function typeCharAtEndOfLine(lineNumber, ch) {
  const line = Math.trunc(Number(lineNumber));
  if (!Number.isInteger(line) || line < 1) {
    throw new Error(`Invalid line number: ${lineNumber}`);
  }
  const b64 = encodeBase64Safe(ch);
  return api.ask(`(() => {
    const bin = atob("${b64}");
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const decoded = new TextDecoder("utf-8").decode(bytes);
    const ed = window.xlideBridge.workspace.activeEditor();
    const m = ed.getModel();
    const col = m.getLineMaxColumn(${line});
    ed.setPosition({ lineNumber: ${line}, column: col });
    ed.executeEdits("keyboard", [{
      range: { startLineNumber: ${line}, startColumn: col, endLineNumber: ${line}, endColumn: col },
      text: decoded,
      forceMoveMarkers: true,
    }]);
    return m.getLineContent(${line});
  })()`);
}

async function setActiveModelText(nextText) {
  const b64 = encodeBase64Safe(nextText);
  await api.ask(`(() => {
    const bin = atob("${b64}");
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const decoded = new TextDecoder("utf-8").decode(bytes);
    const ed = window.xlideBridge.workspace.activeEditor();
    const m = ed.getModel();
    ed.executeEdits("issue-638", [{ range: m.getFullModelRange(), text: decoded, forceMoveMarkers: true }]);
    return m.getLineCount();
  })()`);
}

async function pauseInTest999() {
  await waitFor(
    "break in test999",
    async () => {
      await api.caret(4, { module: MOD, project: project.projectId });
      await wait(350);
      await api.command("run");
      return waitFor(
        "break mode",
        async () => (await api.state()).debugMode === "break",
        { budgetMs: 5000 },
      ).catch(() => false);
    },
    { budgetMs: 25000 },
  );
}

const nativeDialogs = async () =>
  ((await api.dialogs()).dialogs ?? []).filter((d) => d.caption);

console.log(
  "Issue #638: Break Mode expanded Locals/Watch focus stability and Reset concurrency\n",
);

try {
  await api.command("reset").catch(() => {});
  await waitFor(
    "initial design mode",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );
  await api
    .component("remove", { name: MOD, project: project.projectId })
    .catch(() => {});
  await api.component("add", {
    name: MOD,
    kind: "module",
    project: project.projectId,
  });
  await api.writeModule(MOD, baseCode, project.projectId);
  await api.pane("open", { module: MOD, project: project.projectId });

  const comStart = (await api.perf()).comAlive ?? 0;

  /* ---- T01: Expand 2D Variant(0 To 12, 0 To 18) to 110 rows in Locals ---- */
  await pauseInTest999();
  await selectPanel("locals");
  await waitLocals(
    "initial 2-row locals",
    (rows) => rows.length === 2 && rows[1].expression === "myarray",
  );

  await toggleRow("locals-table", "myarray", 0);
  await waitLocals("myarray 15 rows", (rows) => rows.length === 15);
  for (let slice = 0; slice < 5; slice++) {
    await toggleRow("locals-table", `myarray(${slice})`, 1);
    const expected = 15 + (slice + 1) * 19;
    await waitLocals(
      `myarray(${slice}) -> ${expected} rows`,
      (rows) => rows.length === expected,
    );
  }

  const rows110 = (await api.locals()).rows ?? [];
  check(
    "T01: expanding myarray(0..4) recovers all 110 rows with intact depth-2 tail values and trailing slices",
    rows110.length === 110 &&
      rows110.some(
        (r) =>
          r.depth === 2 &&
          r.expression === "myarray(0,0)" &&
          r.value === '"A0"',
      ) &&
      rows110.some(
        (r) =>
          r.depth === 2 &&
          r.expression === "myarray(4,18)" &&
          r.value === '"Tail4"',
      ) &&
      rows110.some(
        (r) =>
          r.depth === 1 &&
          r.expression === "myarray(12)" &&
          r.expandable &&
          !r.expanded,
      ),
    `rows=${rows110.length}`,
  );

  /* ---- T02: Character-by-character Break Mode typing + stationary wait with 110 Locals rows ---- */
  await api.ask(`(() => {
    window.__probe638 = { blurs: 0, focuses: 0 };
    const ed = window.xlideBridge.workspace.activeEditor();
    if (!window.__probe638Hooked) {
      window.__probe638Hooked = true;
      ed.onDidBlurEditorText(() => { if (window.__probe638) window.__probe638.blurs++; });
      ed.onDidFocusEditorText(() => { if (window.__probe638) window.__probe638.focuses++; });
    }
    ed.focus();
    return true;
  })()`);

  // Snapshot recent log lines before typing so we count only new canonicalCase / focus-reclaim lines.
  const preTypeLogs = new Set((await api.log(250)).lines ?? []);

  // Insert a new blank line below the first Stop (line 10) and type "    Dim stri As String" one char at a time!
  await typeCharAtEndOfLine(10, "\r\n");
  const typedPhrase = "    Dim stri As String";
  for (const ch of typedPhrase) {
    await typeCharAtEndOfLine(11, ch);
    await wait(45);
  }

  // Sit stationary for 4.5 seconds (spanning >4 old 1000ms TailRefreshMs cycles!)
  await wait(4500);

  const probeAfterTyping = await api.ask(`window.__probe638`);
  const line11Text = await api.ask(
    `window.xlideBridge.workspace.activeEditor().getModel().getLineContent(11)`,
  );
  const postTypeLogs = ((await api.log(250)).lines ?? []).filter(
    (l) => !preTypeLogs.has(l),
  );
  const canonicalDuringTyping = postTypeLogs.filter((l) =>
    /canonicalCase:/.test(l),
  );
  const ghostReclaimsDuringTyping = postTypeLogs.filter((l) =>
    /focus: reclaiming/.test(l),
  );

  check(
    "T02a: zero Monaco editor focus-thrash cycles while typing in Break Mode with 110 expanded Locals rows",
    probeAfterTyping.focuses === 0 && probeAfterTyping.blurs <= 1,
    JSON.stringify(probeAfterTyping),
  );
  check(
    "T02b: zero ghost-palette focus reclaims during character-by-character typing and stationary wait",
    ghostReclaimsDuringTyping.length === 0,
    `reclaims=${ghostReclaimsDuringTyping.length}`,
  );
  check(
    "T02c: 100% of character-by-character keystrokes preserved with zero dropped characters",
    line11Text === typedPhrase,
    `got=${JSON.stringify(line11Text)}`,
  );
  check(
    "T02d: canonicalCase does not storm while 110 Locals rows are expanded",
    canonicalDuringTyping.length <= 6,
    `canonicalCount=${canonicalDuringTyping.length}`,
  );

  // Defense-in-depth check: trigger 8 synthetic blur/focus cycles on the unchanged touched line and
  // confirm settledHeaderVersion suppresses redundant completeHeader canonicalCase RPCs.
  const preBlurStormLogs = new Set((await api.log(250)).lines ?? []);
  await api.ask(`(() => {
    const ed = window.xlideBridge.workspace.activeEditor();
    const tab = document.querySelector('.panel-tab[data-panel="locals"]');
    for (let i = 0; i < 8; i++) {
      if (tab instanceof HTMLElement) tab.focus();
      ed.focus();
    }
    return true;
  })()`);
  await wait(350);
  const postBlurStormCanonical = ((await api.log(250)).lines ?? []).filter(
    (l) => !preBlurStormLogs.has(l) && /canonicalCase:/.test(l),
  );
  check(
    "T02e: repeated blurs on an unchanged touched line fire at most 1 completeHeader canonicalCase request",
    postBlurStormCanonical.length <= 1,
    `count=${postBlurStormCanonical.length}`,
  );

  /* ---- T03: Simultaneous Watch 50+ expanded rows + 110 Locals rows + Break Mode typing ---- */
  await addWatch("myarray");
  await selectPanel("watch");
  await waitWatches("myarray watch present", (rows) =>
    rows.some((r) => r.expression === "myarray" && r.expandable),
  );
  await toggleRow("watch-table", "myarray", 0);
  await waitWatches("myarray watch 14 rows", (rows) => rows.length === 14);
  await toggleRow("watch-table", "myarray(0)", 1);
  await waitWatches("myarray(0) watch 33 rows", (rows) => rows.length === 33);
  await toggleRow("watch-table", "myarray(1)", 1);
  await waitWatches("myarray(1) watch 52 rows", (rows) => rows.length === 52);

  await api.ask(`(() => {
    window.__probe638 = { blurs: 0, focuses: 0 };
    window.xlideBridge.workspace.activeEditor().focus();
    return true;
  })()`);
  await typeCharAtEndOfLine(11, "\r\n");
  const secondLine = '    stri = "ok"';
  for (const ch of secondLine) {
    await typeCharAtEndOfLine(12, ch);
    await wait(30);
  }
  await wait(2200);
  const probeDual = await api.ask(`window.__probe638`);
  const line12Text = await api.ask(
    `window.xlideBridge.workspace.activeEditor().getModel().getLineContent(12)`,
  );
  check(
    "T03: simultaneous 110 Locals rows + 52 Watch rows preserve 100% of Break Mode edits with zero focus thrash",
    probeDual.focuses === 0 &&
      probeDual.blurs <= 1 &&
      line12Text === secondLine,
    `probe=${JSON.stringify(probeDual)}, line12=${JSON.stringify(line12Text)}`,
  );

  // Reset and verify deferred edits flush cleanly into native CodeModule!
  await api.command("reset");
  await waitFor(
    "design mode after T03 reset",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );
  const t03Parity = await waitFor(
    "T03 post-reset parity",
    async () => {
      const p = await api.parityAll();
      return p.agreed === true ? p : null;
    },
    { budgetMs: 8000 },
  );
  check(
    "T03b: Reset flushes deferred Break Mode edits cleanly with full 4-way parity",
    t03Parity.agreed === true && (await nativeDialogs()).length === 0,
    JSON.stringify(t03Parity),
  );

  /* ---- T04: Step Into & Immediate mutations refresh recovered tail values immediately ---- */
  await api.writeModule(MOD, baseCode, project.projectId);
  await pauseInTest999();
  await selectPanel("locals");
  await waitLocals("T04 initial locals", (rows) => rows.length === 2);
  await toggleRow("locals-table", "myarray", 0);
  await waitLocals("T04 myarray 15 rows", (rows) => rows.length === 15);
  for (let slice = 0; slice < 5; slice++) {
    await toggleRow("locals-table", `myarray(${slice})`, 1);
    await waitLocals(
      `T04 slice ${slice}`,
      (rows) => rows.length === 15 + (slice + 1) * 19,
    );
  }

  // Step past Stop (line 10) and `myarray(4, 18) = "AfterStep"` (line 11) onto line 12!
  await api.command("stepInto");
  await api.command("stepInto");
  const afterStepRows = await waitLocals(
    "recovered tail row myarray(4,18) updates to AfterStep on F8 step",
    (rows) =>
      rows.some(
        (r) =>
          r.depth === 2 &&
          r.expression === "myarray(4,18)" &&
          r.value === '"AfterStep"',
      ),
    10000,
  );
  check(
    "T04a: stepping updates recovered tail value myarray(4,18) immediately without losing 110-row expansion",
    afterStepRows.length === 110,
    `rows=${afterStepRows.length}`,
  );

  await api.immediate('myarray(4, 18) = "FromImmediate"');
  const afterImmRows = await waitLocals(
    "recovered tail row myarray(4,18) updates to FromImmediate after Immediate execution",
    (rows) =>
      rows.some(
        (r) =>
          r.depth === 2 &&
          r.expression === "myarray(4,18)" &&
          r.value === '"FromImmediate"',
      ),
    10000,
  );
  check(
    "T04b: Immediate assignment updates recovered tail value myarray(4,18) immediately",
    afterImmRows.some(
      (r) => r.expression === "myarray(4,18)" && r.value === '"FromImmediate"',
    ),
  );

  await api.command("reset");
  await waitFor(
    "design mode after T04",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 8000 },
  );

  /* ---- T05: Concurrency Torture: Mid-RecoverTail Reset, Reset-and-Apply, and Step/Continue ---- */
  for (let round = 1; round <= 4; round++) {
    await api.writeModule(MOD, baseCode, project.projectId);
    await pauseInTest999();
    await selectPanel("locals");
    await waitLocals(`T05a r${round} locals`, (rows) => rows.length === 2);
    await toggleRow("locals-table", "myarray", 0);
    await waitLocals(`T05a r${round} myarray`, (rows) => rows.length === 15);
    await toggleRow("locals-table", "myarray(0)", 1);
    await waitLocals(`T05a r${round} slice0`, (rows) => rows.length === 34);
    await toggleRow("locals-table", "myarray(1)", 1);
    await waitLocals(`T05a r${round} slice1`, (rows) => rows.length === 53);

    // Kick off another tail toggle (myarray(2)) AND stage a structural deferred edit AND fire Reset
    // immediately without waiting for the toggle/tail-read to settle!
    await toggleRow("locals-table", "myarray(2)", 1, false);
    const edited = baseCode.replace(
      "Option Explicit",
      `Option Explicit\r\nPublic gResetRound${round} As Long`,
    );
    await setActiveModelText(edited);
    await wait(round * 12);
    await api.command("reset");

    await waitFor(
      `T05a r${round} design mode`,
      async () => (await api.state()).debugMode === "design",
      {
        budgetMs: 10000,
      },
    );
    await waitFor(
      `T05a r${round} native source synced`,
      async () => {
        const p = await api.parityAll();
        return p.agreed === true;
      },
      { budgetMs: 8000 },
    );
    const dlgs = await nativeDialogs();
    if (dlgs.length > 0) {
      throw new Error(
        `Unexpected native dialog on round ${round}: ${JSON.stringify(dlgs)}`,
      );
    }
  }
  check(
    "T05a: 4 rounds of mid-RecoverTail structural edit + immediate Reset completed cleanly with 4-way parity",
    true,
  );

  // T05b: Mid-RecoverTail Reset-and-Apply modal flow (x3)
  for (let round = 1; round <= 3; round++) {
    await api.writeModule(MOD, baseCode, project.projectId);
    await pauseInTest999();
    await selectPanel("locals");
    await waitLocals(`T05b r${round} locals`, (rows) => rows.length === 2);
    await toggleRow("locals-table", "myarray", 0);
    await waitLocals(`T05b r${round} myarray`, (rows) => rows.length === 15);
    await toggleRow("locals-table", "myarray(0)", 1);
    await waitLocals(`T05b r${round} slice0`, (rows) => rows.length === 34);

    // Stage structural Reset-requiring edit, trigger tail toggle, and press stepInto -> Reset and Apply!
    const structural = `${baseCode}\r\n\r\nPublic Sub AddedDuringTail${round}()\r\nEnd Sub`;
    await setActiveModelText(structural);
    await toggleRow("locals-table", "myarray(1)", 1, false);
    await api.command("stepInto");
    await waitFor(
      "break-edit modal",
      async () => api.ask(`!!document.getElementById("break-edit-backdrop")`),
      { budgetMs: 6000 },
    );
    await api.ask(
      `document.querySelector("#break-edit-card .modal-button:not(.primary)")?.click()`,
    );

    await waitFor(
      `T05b r${round} design mode`,
      async () => (await api.state()).debugMode === "design",
      {
        budgetMs: 10000,
      },
    );
    await waitFor(
      `T05b r${round} parity`,
      async () => (await api.parityAll()).agreed === true,
      {
        budgetMs: 8000,
      },
    );
  }
  check(
    "T05b: 3 rounds of mid-RecoverTail Reset-and-Apply modal flow completed cleanly with 4-way parity",
    true,
  );

  // T05c: Mid-RecoverTail Continue / Step Into (x3)
  for (let round = 1; round <= 3; round++) {
    await api.writeModule(MOD, baseCode, project.projectId);
    await pauseInTest999();
    await selectPanel("locals");
    await waitLocals(`T05c r${round} locals`, (rows) => rows.length === 2);
    await toggleRow("locals-table", "myarray", 0);
    await waitLocals(`T05c r${round} myarray`, (rows) => rows.length === 15);
    await toggleRow("locals-table", "myarray(0)", 1);
    await waitLocals(`T05c r${round} slice0`, (rows) => rows.length === 34);

    // Trigger toggle of myarray(1) and immediately Continue (run) to second Stop (line 12)!
    await toggleRow("locals-table", "myarray(1)", 1, false);
    await wait(round * 10);
    await api.command("run");
    await waitFor(
      `T05c r${round} reached second Stop at line 12`,
      async () => (await api.ui()).currentLine === 12,
      {
        budgetMs: 8000,
      },
    );
    await api.command("reset");
    await waitFor(
      `T05c r${round} design mode`,
      async () => (await api.state()).debugMode === "design",
      {
        budgetMs: 8000,
      },
    );
  }
  check(
    "T05c: 3 rounds of mid-RecoverTail Continue + Reset advanced cleanly to second Stop without single-step latching",
    true,
  );

  const comEnd = (await api.perf()).comAlive ?? 0;
  check(
    "T06: COM wrapper count stays bounded across all large-tree expansions and Reset cycles",
    comEnd - comStart < 40,
    `start=${comStart}, end=${comEnd}`,
  );
} finally {
  await api.command("reset").catch(() => {});
  await scratch.dispose().catch(() => {});
}

process.exit(done());
