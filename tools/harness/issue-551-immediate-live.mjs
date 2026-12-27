/*
 * Live Excel regression harness for issue #551:
 *   1. Hovering parenthesis-less side-effect method calls in Break Mode (`objconnection.Open`,
 *      `rs.Close`) never evaluates or injects `'xlide:<guid>` lines into the native Immediate
 *      window, while hovering safe variables (`counter`) still resolves live values.
 *   2. Runtime and compile errors in XLIDE's Immediate pane (`?r.eof`, `?rs.eof`, `? ((`)
 *      never leak internal `'xlide:<32-hex>` sentinel lines into `#immediate-log`.
 *   3. While the native Immediate window is popped out:
 *      - Hovering code (including safe dotted chains like `rs.State` and methods like
 *        `objconnection.Open`) never touches, clears, or writes to the native Immediate buffer.
 *      - Submitting a line from XLIDE's Immediate panel or API returns a clear refusal instead
 *        of hijacking the popped-out native Immediate window.
 *      - Native Immediate stays popped out (not re-hidden by poll/attach).
 *   4. Closing the popped-out native Immediate window cleanly reattaches XLIDE's reader, leaves
 *      the pre-popout buffer intact, and allows `set rs = nothing` with expanded Locals without
 *      crashing Excel or leaking sentinels.
 *
 * Run against DebugFixture.xlsm:
 *   tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\DebugFixture.xlsm
 *   node tools\harness\issue-551-immediate-live.mjs
 */

import { open, reporter, wait, waitFor } from "./xlide-api.mjs";

const pidArg = process.argv[2] ?? process.env.XLIDE_PID;
const api = await open(pidArg ? { pid: Number(pidArg) } : {});
const { check, done } = reporter();
const CRLF = "\r\n";
const SENTINEL_RE = /'xlide:[0-9a-f]{32}/i;

const projectsResp = await api.projects();
const project =
  (projectsResp.projects ?? []).find((p) => /debugfixture/i.test(p.project ?? "")) ??
  (projectsResp.projects ?? []).find((p) => !/^personal\.xlsb$/i.test(p.project ?? ""));

if (!project) {
  console.log("No disposable fixture workbook open.");
  process.exit(2);
}

const MOD = "Issue551Probe";
const codeLines = [
  "Option Explicit",
  "Public Sub RunIssue551()",
  "    Dim objconnection As Object",
  "    Dim rs As Object",
  "    Dim counter As Long",
  "    counter = 42",
  '    Set objconnection = CreateObject("ADODB.Connection")',
  '    Set rs = CreateObject("ADODB.Recordset")',
  "    If False Then",
  "        objconnection.Open",
  "        rs.Close",
  "        Debug.Print rs.State",
  "    End If",
  "    Stop",
  "    Set rs = Nothing",
  "    Set objconnection = Nothing",
  "End Sub",
];
const code = codeLines.join(CRLF);

const panelLines = async () => {
  const rows = await api.ask(
    `[...document.querySelectorAll('#immediate-log .immediate-line')].map((el) => ({ cls: el.className, text: el.textContent ?? '' }))`,
  );
  return Array.isArray(rows) ? rows : [];
};

const submitUiImmediate = async (expression) => {
  const before = (await panelLines()).length;
  await api.ask(`(() => {
    const input = window.xlideBridge?.shell?.immediateInput;
    if (!input) return false;
    input.setValue(${JSON.stringify(expression)});
    input.submit();
    return true;
  })()`);
  await waitFor("Immediate UI reply", async () => (await panelLines()).length >= before + 2, {
    budgetMs: 8000,
  });
  await wait(350);
  return (await panelLines()).slice(before);
};

try {
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api
    .pane("close", { module: MOD, project: project.projectId, answer: "discard" })
    .catch(() => {});
  await api.component("remove", { name: MOD, project: project.projectId }).catch(() => {});
  await wait(200);

  await api.component("add", { kind: "standard", name: MOD, project: project.projectId });
  await api.writeModule(MOD, code, project.projectId, { by: "developer" });
  await api.pane("open", { module: MOD, project: project.projectId });
  await wait(400);

  await api.immediate(`${MOD}.RunIssue551`, { waitMs: 3000 }).catch(() => {});
  await waitFor("break mode", async () => (await api.state()).debugMode === "break", {
    budgetMs: 12000,
  });
  await api.act("openPane", { name: "immediate" });
  await wait(300);

  // 1. Safe variable hover still works; side-effect method hover (`objconnection.Open`, `rs.Close`) is blocked.
  const seedBeforeHover = await api.immediate('? "before-hover"');
  check(
    "baseline immediate evaluation works in Break Mode",
    seedBeforeHover.ran && !seedBeforeHover.failed && seedBeforeHover.text.trim() === "before-hover",
    JSON.stringify(seedBeforeHover),
  );

  // Line 10: `        objconnection.Open` -> column 24 is on `Open`
  // Line 11: `        rs.Close` -> column 13 is on `Close`
  // Line 6:  `    counter = 42` -> column 7 is on `counter`
  const hoverOpen = await api.act("hover", { line: 10, column: 24 });
  const hoverClose = await api.act("hover", { line: 11, column: 13 });
  await wait(500);
  const bufferAfterMethodHovers = (await api.immediate()).text ?? "";
  check(
    "hovering objconnection.Open and rs.Close does not evaluate them in native Immediate",
    !bufferAfterMethodHovers.includes("objconnection.Open") &&
      !bufferAfterMethodHovers.includes("rs.Close") &&
      bufferAfterMethodHovers.includes("before-hover"),
    `hoverOpen=${JSON.stringify(hoverOpen)} hoverClose=${JSON.stringify(hoverClose)} buf=${JSON.stringify(bufferAfterMethodHovers)}`,
  );

  const hoverCounter = await api.act("hover", { line: 6, column: 7 });
  check(
    "hovering safe variable counter still resolves its live Break-Mode value (42)",
    hoverCounter.did === true && JSON.stringify(hoverCounter.data ?? "").includes("42"),
    JSON.stringify(hoverCounter),
  );

  // 2. Runtime and compile errors through the UI panel never leak `'xlide:<32-hex>` sentinel lines.
  const err424 = await submitUiImmediate("?r.eof");
  check(
    "?r.eof reports runtime error 424 cleanly without leaking sentinel",
    err424.some((r) => r.cls.includes("failed") && /424|Object required/i.test(r.text)) &&
      err424.every((r) => !SENTINEL_RE.test(r.text)),
    JSON.stringify(err424),
  );

  const err3704 = await submitUiImmediate("?rs.eof");
  check(
    "?rs.eof reports closed-recordset error cleanly without leaking sentinel",
    err3704.some((r) => r.cls.includes("failed")) && err3704.every((r) => !SENTINEL_RE.test(r.text)),
    JSON.stringify(err3704),
  );

  const errSyntax = await submitUiImmediate("? ((");
  check(
    "? (( reports compile error cleanly without leaking sentinel",
    errSyntax.some((r) => r.cls.includes("failed") && /Compile error|Expected/i.test(r.text)) &&
      errSyntax.every((r) => !SENTINEL_RE.test(r.text)),
    JSON.stringify(errSyntax),
  );

  await wait(600);
  const allPanelLinesAfterErrors = await panelLines();
  check(
    "no internal 'xlide:<guid> sentinel lines appear anywhere in #immediate-log after errors and polls",
    allPanelLinesAfterErrors.every((r) => !SENTINEL_RE.test(r.text)),
    JSON.stringify(allPanelLinesAfterErrors.filter((r) => SENTINEL_RE.test(r.text))),
  );

  // 3. Pop out Native Immediate and verify complete isolation.
  const seedBeforePopout = await api.immediate('? "keep-native-buffer"');
  check(
    "pre-popout marker written to native Immediate buffer",
    seedBeforePopout.ran && seedBeforePopout.text.trim() === "keep-native-buffer",
    JSON.stringify(seedBeforePopout),
  );

  await api.ask(`document.getElementById('immediate-popout')?.click()`);
  await waitFor("native Immediate popped out", async () => (await api.state()).nativeImmediateOpen === true, {
    budgetMs: 6000,
  });
  await wait(400);

  // Trigger hovers on `rs.State` (line 12, col 25) and `objconnection.Open` (line 10, col 24).
  await api.act("hover", { line: 12, column: 25 });
  await api.act("hover", { line: 10, column: 24 });
  await wait(500);

  // Submitting through the API or XLIDE panel while popped out must refuse cleanly.
  const doorWhilePopout = await api.immediate("? 1 + 1", { waitMs: 4000 });
  check(
    "API immediate evaluation refuses cleanly while native Immediate is popped out",
    doorWhilePopout.failed === true && /native Immediate window is open/i.test(doorWhilePopout.text),
    JSON.stringify(doorWhilePopout),
  );

  const uiWhilePopout = await submitUiImmediate("? 2 + 2");
  check(
    "XLIDE Immediate panel shows clean refusal while native Immediate is popped out",
    uiWhilePopout.some(
      (r) => r.cls.includes("failed") && /native Immediate window is open/i.test(r.text),
    ),
    JSON.stringify(uiWhilePopout),
  );

  await wait(500);
  check(
    "native Immediate remains popped out (not hidden by attach/poll)",
    (await api.state()).nativeImmediateOpen === true,
  );

  // Close Native Immediate and verify buffer stayed untouched and reader reattaches cleanly.
  await api.ask(`document.getElementById('immediate-popout')?.click()`);
  await waitFor("native Immediate closed", async () => (await api.state()).nativeImmediateOpen === false, {
    budgetMs: 6000,
  });
  await wait(400);

  const bufferAfterReattach = (await api.immediate()).text ?? "";
  check(
    "native Immediate buffer was never overwritten by hovers or refused panel evals while popped out",
    bufferAfterReattach.includes("keep-native-buffer") &&
      !bufferAfterReattach.includes("rs.State") &&
      !bufferAfterReattach.includes("objconnection.Open") &&
      !bufferAfterReattach.includes("1 + 1") &&
      !bufferAfterReattach.includes("2 + 2"),
    JSON.stringify(bufferAfterReattach),
  );

  // 4. Expand `rs` in Locals, run `set rs = nothing`, and confirm clean Break Mode continuation.
  await api.act("openPane", { name: "locals" });
  await wait(400);
  const localsBefore = await api.locals();
  const rsIdx = (localsBefore.rows ?? []).findIndex((r) => r.expression === "rs");
  if (rsIdx >= 0) {
    await api.locals({ toggle: rsIdx });
    await wait(600);
  }

  const setNothing = await api.immediate("set rs = nothing", { waitMs: 5000 });
  check(
    "set rs = nothing succeeds cleanly after reattach with rs expanded in Locals",
    setNothing.ran && !setNothing.failed,
    JSON.stringify(setNothing),
  );

  const afterCounter = await api.immediate("? counter", { waitMs: 4000 });
  check(
    "? counter still returns 42 in Break Mode after set rs = nothing",
    afterCounter.ran && !afterCounter.failed && afterCounter.text.trim() === "42" &&
      (await api.state()).debugMode === "break",
    JSON.stringify(afterCounter),
  );

  await waitFor(
    "Locals reflects rs = Nothing",
    async () =>
      ((await api.locals()).rows ?? []).some(
        (r) => r.expression === "rs" && /nothing/i.test(r.value ?? ""),
      ),
    { budgetMs: 6000 },
  );
  check("Locals updated rs to Nothing cleanly", true);

  const finalPanelLines = await panelLines();
  check(
    "zero internal 'xlide:<guid> sentinel lines leaked across the entire session",
    finalPanelLines.every((r) => !SENTINEL_RE.test(r.text)),
    JSON.stringify(finalPanelLines.filter((r) => SENTINEL_RE.test(r.text))),
  );
} finally {
  await api
    .ask(
      `if (document.getElementById('immediate-popout')?.classList.contains('active')) document.getElementById('immediate-popout')?.click()`,
    )
    .catch(() => {});
  await wait(300);
  await api.command("reset").catch(() => {});
  await wait(300);
  await api
    .pane("close", { module: MOD, project: project.projectId, answer: "discard" })
    .catch(() => {});
  await api.component("remove", { name: MOD, project: project.projectId }).catch(() => {});
}

process.exitCode = done();
