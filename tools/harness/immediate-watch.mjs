/*
 * The Immediate window and the Watch panel, which had routes and no suite.
 *
 * WHY THEY HAD NONE. `immediate` posted a line to the host thread and answered `{ran: true}`
 * without waiting, so a caller learned that an evaluation had been ASKED FOR and nothing else.
 * What the expression came to, and whether it failed, went only to the page. A route that reports
 * its own invocation cannot be asserted on, so nobody tried. It answers the outcome now, and this
 * is the suite that became possible.
 *
 * The Watch panel is read-only from here by design, and it is a DESIGNATED EXCEPTION, not an
 * oversight: a watch enters only through the editor's Add Watch dialog, the VBE object model has
 * no Watches collection to add one from inside, and typing into the native modal is synthetic
 * input this product does not do from a route (it tests the synthesizer, not the feature). So the
 * value-tracking half - putting a row in and watching it change - is proven by Test-WatchPanel.ps1
 * out of gate, which needs the VBA project trust setting. Here the panel's rows are only READ, and
 * addWatch is driven the way a developer reaches the dialog, through the command it hangs off, then
 * cancelled. What is asserted is what the panel HOLDS, because that is the half a developer reads.
 *
 * Run against DebugFixture.xlsm, the only fixture that compiles. Evaluating in a project that
 * does not compile raises a modal instead of answering, which tests the dialog guard rather than
 * the Immediate window.
 *
 *   tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\DebugFixture.xlsm
 *   node tools\harness\immediate-watch.mjs
 */

import { open, scratchModule, wait, waitFor, reporter } from "./xlide-api.mjs";

const api = await open({});
/*
 * THE WORKBOOK THAT COMPILES, located rather than assumed.
 *
 * This read `project()`, which answers about the ACTIVE workbook, and evaluating in a project
 * that does not compile raises a modal instead of answering: the rename fixture deliberately does
 * not compile, so running this while it was in front would test the dialog guard rather than the
 * Immediate window. The fourth suite in one afternoon to assume the workbook, which is why the
 * client grew `projectHolding`.
 *
 * `Runner` is the debug fixture's own module, so finding it finds the fixture.
 */
const home = await api.projectHolding("Runner");
const runnable = home !== null;

if (!runnable) {
  // Skipped, never killed: forcing the process down while the client still has connections open
  // aborts node itself and replaces this suite's exit code with 127.
  console.log("no open workbook holds a module named Runner.");
  console.log("open the debug fixture and run this again:");
  console.log("  tools\\harness\\Start-Excel.ps1 -Workbook artifacts\\fixtures\\DebugFixture.xlsm");
  process.exitCode = 2;
}

const project = runnable
  ? await api.project(home.project)
  : { project: "(none open)", components: [] };

const { check, done } = reporter();

console.log(`against ${project.project}\n`);

if (runnable) {
// ---------------------------------------------------------------------------------------------
console.log("1. the Immediate window answers what an expression came to\n");

const two = await api.immediate("?1+1");
check("a simple expression answers its value",
  two.ran && !two.failed && (two.text ?? "").includes("2"),
  JSON.stringify(two));

const text = await api.immediate("?\"xl\" & \"ide\"");
check("a string expression answers its value",
  text.ran && !text.failed && (text.text ?? "").includes("xlide"),
  JSON.stringify(text));

// THE FAILURE PATH, which is the half that matters most: an evaluation that goes wrong must come
// back as DATA rather than as a modal standing in front of the editor.
//
// A RUN-TIME error, which the composed procedure's own handler catches. Not an undeclared name:
// without Option Explicit that is a legitimate empty Variant and the editor's own Immediate
// window prints exactly the same, so asserting failure there tests this suite's grasp of VBA
// rather than the product (2026-08-07).
const wrong = await api.immediate("?1/0");
check("a run-time error reports failure",
  wrong.ran && wrong.failed,
  JSON.stringify(wrong));

check("and it carries the language's own message",
  /division by zero/i.test(wrong.text ?? ""),
  JSON.stringify(wrong.text));

/*
 * A LINE THAT WILL NOT COMPILE, which is a different path and the one that used to brick the
 * window. `On Error GoTo` catches run-time errors; a syntax error never compiles, so the handler
 * is never installed and the editor raises its own Compile error box. Behind it the project was
 * left OUT of design mode, and every evaluation after that answered "Not available while
 * execution is stopped": one mistyped line, and the Immediate window was useless until somebody
 * thought to press Reset.
 */
const malformed = await api.immediate("?((");
check("a line that will not compile reports failure",
  malformed.failed,
  JSON.stringify(malformed));

await wait(1500);
const recovered = await api.immediate("?40+2");
check("and the window still works afterwards",
  recovered.ran && !recovered.failed && (recovered.text ?? "").includes("42"),
  `${JSON.stringify(recovered)} -- a mistyped line must not end the session`);

// AWAITED, not sampled. `state.debugMode` is a POLLED value: the session's own loop refreshes
// it, so reading it the instant an evaluation returns reads the poll before last. Measured
// 2026-08-07: "break" at +0ms and "design" from +500ms on, with the evaluation that provoked the
// question having already succeeded. A check that samples it is asserting on the clock.
let settled = null;
for (const attempt of [0, 300, 600, 1200, 2500]) {
  if (attempt > 0) { await wait(attempt); }
  settled = (await api.state()).debugMode;
  if (settled === "design") { break; }
}

check("the project comes back to design mode", settled === "design", JSON.stringify(settled));

// No modal may be left standing. A failed evaluation that raises one blocks everything after it,
// and the next suite to run pays for it rather than this one.
const standing = await api.dialogs();
check("a failed evaluation leaves no dialog standing",
  (standing.dialogs ?? []).length === 0,
  (standing.dialogs ?? []).map((d) => d.caption).join(", "));

// ---------------------------------------------------------------------------------------------
console.log("\n2. a statement runs, and its Debug.Print reaches the window\n");

const printed = `xlide-probe-${Math.floor(Date.now() / 1000) % 100000}`;
const ran = await api.immediate(`Debug.Print "${printed}"`);

check("a statement runs without reporting failure", ran.ran && !ran.failed, JSON.stringify(ran));

// The evaluator stays silent for a statement, the way the native window does; what the code
// PRINTED arrives through the reader, which is a different path and the one worth proving.
await wait(1200);
const window = await api.immediate();

check("what the statement printed is in the window",
  (window.text ?? "").includes(printed),
  `looked for ${printed} in ${JSON.stringify((window.text ?? "").slice(-160))}`);

check("reading the window does not report a failure", !window.failed, JSON.stringify(window.failed));

// ---------------------------------------------------------------------------------------------
console.log("\n2b. at a breakpoint, expressions use the native paused scope (#21)\n");

// Walk is stopped with counter = 1, label = "start" and ratio = 0.5. Evaluation must use
// that live scope, without the scratch procedure used in design mode.
const runnerText = (await api.readModule("Runner", project.projectId)).text ?? "";
const runnerLines = runnerText.split(/\r?\n/);
const stopLine = runnerLines.findIndex((l) => l.includes("counter = counter + 1")) + 1;
const inBreak = async () => ((await api.breakpoints()).mode ?? (await api.state()).debugMode) === "break";

await api.breakpoint("Runner", stopLine, { project: project.projectId, state: "on" });
await wait(800);
await api.caret(runnerLines.findIndex((l) => l.includes("Public Sub Walk")) + 1, { module: "Runner", project: project.projectId });
await wait(600);
await api.command("run");
const reached = await waitFor("break mode", inBreak, { budgetMs: 25000 }).then(() => true, () => false);
check("Walk stops at its breakpoint", reached, `stop line ${stopLine}`);

if (reached) {
  await waitFor("locals", async () => ((await api.locals()).rows ?? []).length > 0, { budgetMs: 10000 }).catch(() => null);

  const counter = await api.immediate("? counter");
  check("? counter prints the local's value while stopped",
    counter.ran && !counter.failed && (counter.text ?? "").trim() === "1", JSON.stringify(counter));

  const label = await api.immediate("?label");
  check("a String local prints without the quotes the Locals window draws",
    !label.failed && (label.text ?? "").trim() === "start", JSON.stringify(label));

  const ratio = await api.immediate("Print ratio");
  check("Print asks the same way", !ratio.failed && (ratio.text ?? "").trim() === "0.5", JSON.stringify(ratio));

  const missing = await api.immediate("? nowhere");
  check("an unknown name has native Immediate semantics (an Empty Variant)",
    !missing.failed && missing.text === "", JSON.stringify(missing));

  const expression = await api.immediate("? counter + 1");
  check("an expression evaluates in the paused procedure",
    !expression.failed && expression.text.trim() === "2", JSON.stringify(expression));

  check("and the debugger is still stopped after all of it", await inBreak());
}

await api.command("reset").catch(() => {});
await waitFor("design mode", async () => !(await inBreak()), { budgetMs: 10000 });
await api.breakpoint("Runner", stopLine, { project: project.projectId, state: "off" }).catch(() => {});
check("the session is back in design mode with the breakpoint cleared",
  !(await inBreak()) && !((await api.breakpoints()).breakpoints ?? []).some((r) => r.module.toLowerCase() === "runner"));

// ---------------------------------------------------------------------------------------------
console.log("\n2c. large Debug.Print bursts across UIA chunk and line-break boundaries (#458)\n");

// Runs the exact reporter repro (For i = 1 To 200: Debug.Print i: Next) plus a zero-rollover
// multi-chunk EOL boundary case (3 x 499-char lines, landing directly on 500-unit EOL boundaries).
// Verifies both the host reader (api.immediate()) and the live Immediate panel DOM (#immediate-log).
const burstMod = `ImmediateBurst${process.pid}`;
const burstScratch = scratchModule(api, project.projectId, burstMod);
try {
  await api.component("add", { kind: "module", name: burstMod, project: project.projectId });
  await api.writeModule(burstMod, [
    "Option Explicit",
    "Public Sub Print200()",
    "    Dim i As Long",
    "    For i = 1 To 200",
    "        Debug.Print i",
    "    Next",
    "End Sub",
    "Public Sub PrintEolBoundaries()",
    "    Debug.Print String$(499, \"A\")",
    "    Debug.Print String$(499, \"B\")",
    "    Debug.Print String$(499, \"C\")",
    "    Debug.Print \"END_458\"",
    "End Sub",
  ].join("\r\n"), project.projectId);
  await api.pane("open", { module: burstMod, project: project.projectId });
  await waitFor(`${burstMod} shown`, async () => (await api.state()).shownModule === burstMod);

  // Print a distinct separator first so _seen does not end with " 2 " from section 2b's
  // `? counter + 1` evaluation (which would legitimately overlap the first surviving line of 2..200).
  await api.immediate('Debug.Print "burst-start-458"');
  await waitFor("separator reaches Immediate", async () =>
    ((await api.immediate()).text ?? "").includes("burst-start-458"), { budgetMs: 8000 });
  await api.ask(`document.getElementById('immediate-clear')?.click()`);
  await api.caret(3, { module: burstMod, column: 5, project: project.projectId });
  await wait(300);
  await api.command("run");

  const expected200 = Array.from({ length: 199 }, (_, k) => ` ${k + 2} `);
  const read200 = await waitFor("200-line Debug.Print to reach the reader", async () => {
    const raw = (await api.immediate()).text ?? "";
    const lines = raw.split(/\r?\n/).filter((l) => l.length > 0);
    return lines[lines.length - 1] === " 200 " ? lines : false;
  }, { budgetMs: 10000 }).catch(async () => ((await api.immediate()).text ?? "").split(/\r?\n/).filter((l) => l.length > 0));

  const exact200 = read200.length >= 199
    && expected200.every((line, idx) => read200[read200.length - 199 + idx] === line);
  check("For i = 1 To 200 Debug.Print preserves every surviving line (2..200) without mid-buffer gap (#458)",
    exact200,
    exact200
      ? `${read200.length} lines`
      : `got ${read200.length} lines; around 104: ${JSON.stringify(read200.slice(100, 110))}`);

  const dom200 = await waitFor("200-line Debug.Print to appear in the Immediate panel", async () => {
    const lines = await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`);
    return lines.includes(" 200 ") ? lines : false;
  }, { budgetMs: 10000 }).catch(async () =>
    await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`));

  const domHasAll200 = expected200.every((line) => dom200.includes(line))
    && !dom200.some((line) => /104\s*90/.test(line));
  check("the Immediate panel displays all 199 lines (2..200) with no joined 104 90 line",
    domHasAll200,
    domHasAll200
      ? `${dom200.length} panel row(s)`
      : `panel has ${dom200.length} row(s), has105=${dom200.includes(" 105 ")}, has150=${dom200.includes(" 150 ")}`);

  await api.ask(`document.getElementById('immediate-clear')?.click()`);
  await api.caret(9, { module: burstMod, column: 5, project: project.projectId });
  await wait(300);
  await api.command("run");

  const lineA = "A".repeat(499);
  const lineB = "B".repeat(499);
  const lineC = "C".repeat(499);
  const readEol = await waitFor("EOL-aligned 499-char lines to reach the reader", async () => {
    const raw = (await api.immediate()).text ?? "";
    return raw.includes("END_458") ? raw : false;
  }, { budgetMs: 10000 }).catch(async () => (await api.immediate()).text ?? "");

  check("three consecutive 500-unit EOL boundaries read without dropping any chunk",
    readEol.includes(lineA) && readEol.includes(lineB) && readEol.includes(lineC) && readEol.includes("END_458"),
    `len=${readEol.length}, hasA=${readEol.includes(lineA)}, hasB=${readEol.includes(lineB)}, hasC=${readEol.includes(lineC)}`);

  const domEol = await waitFor("EOL-aligned lines to appear in the Immediate panel", async () => {
    const lines = await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`);
    return lines.includes("END_458") ? lines : false;
  }, { budgetMs: 10000 }).catch(async () =>
    await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`));

  check("the Immediate panel displays all three 499-char lines and trailing marker",
    domEol.includes(lineA) && domEol.includes(lineB) && domEol.includes(lineC) && domEol.includes("END_458"),
    `panel rows=${domEol.length}`);

  // -------------------------------------------------------------------------------------------
  console.log("\n2d. repeating identical Debug.Print lines after Clear and Break Mode F5/F8\n");

  // Reproduces VBE7's 200-line ring-buffer fixed point: filling all 199 lines with identical
  // `" 15 "` lines previously made subsequent `Debug.Print 15` runs byte-for-byte identical
  // (`current == _seen`) so clearing XLIDE's panel left every later `Debug.Print 15` invisible.
  await api.writeModule(burstMod, [
    "Option Explicit",
    "Public Sub Saturate15()",
    "    Dim i As Long",
    "    For i = 1 To 210",
    "        Debug.Print 15",
    "    Next",
    "End Sub",
    "Public Sub Loops15()",
    "    Dim n As Long",
    "    Dim total As Long",
    "    For n = 1 To 5",
    "        total = total + n",
    "    Next n",
    "    Debug.Print total",
    "End Sub",
  ].join("\r\n"), project.projectId);
  await api.pane("open", { module: burstMod, project: project.projectId });
  await waitFor(`${burstMod} shown for saturation`, async () => (await api.state()).shownModule === burstMod);

  // Saturate VBE7's 200-line ring buffer with 210 identical `" 15 "` lines.
  await api.ask(`document.getElementById('immediate-clear')?.click()`);
  await wait(300);
  await api.caret(3, { module: burstMod, column: 5, project: project.projectId });
  await wait(250);
  await api.command("run");
  await waitFor("210-line identical 15 saturation reached native Immediate", async () => {
    const raw = (await api.immediate()).text ?? "";
    const count = raw.split(/\r?\n/).filter((l) => l === " 15 ").length;
    return count >= 190 ? count : false;
  }, { budgetMs: 10000 });

  // Clicking Clear must empty the hidden native Immediate window as well as #immediate-log.
  await api.ask(`document.getElementById('immediate-clear')?.click()`);
  const nativeAfterClear = await waitFor("native Immediate cleared by #immediate-clear", async () => {
    const raw = (await api.immediate()).text ?? "";
    return raw.trim() === "" ? true : false;
  }, { budgetMs: 6000 }).then(() => "", async () => (await api.immediate()).text ?? "");
  check("clicking Clear empties the hidden native Immediate window",
    nativeAfterClear.trim() === "",
    `remaining=${nativeAfterClear.length} char(s)`);

  // After clearing a saturated buffer, Debug.Print 15 in Design Mode must appear immediately.
  await api.caret(11, { module: burstMod, column: 5, project: project.projectId });
  await wait(250);
  await api.command("run");
  const afterClearDesign = await waitFor("Debug.Print 15 after Clear in Design Mode", async () => {
    const lines = await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`);
    return lines.filter((l) => l.trim() === "15").length >= 1 ? lines : false;
  }, { budgetMs: 8000 }).catch(async () =>
    await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`));
  check("Debug.Print 15 appears after clearing a saturated buffer in Design Mode",
    afterClearDesign.some((l) => l.trim() === "15"),
    JSON.stringify(afterClearDesign));

  // Re-saturate, then enter Break Mode on `total = total + n`, step/continue, Clear while paused,
  // and finish the loop: Break Mode must stay healthy and Debug.Print 15 must appear cleanly.
  await api.caret(3, { module: burstMod, column: 5, project: project.projectId });
  await wait(250);
  await api.command("run");
  await waitFor("re-saturated native Immediate with 15s", async () => {
    const raw = (await api.immediate()).text ?? "";
    return raw.split(/\r?\n/).filter((l) => l === " 15 ").length >= 190;
  }, { budgetMs: 10000 });

  await api.breakpoint(burstMod, 12, { project: project.projectId, state: "on" });
  await wait(400);
  await api.caret(10, { module: burstMod, column: 5, project: project.projectId });
  await wait(250);
  await api.command("run");
  const hitLoopBp = await waitFor("Loops15 break mode", inBreak, { budgetMs: 12000 }).then(() => true, () => false);
  check("Loops15 stopped at breakpoint after saturation", hitLoopBp);

  if (hitLoopBp) {
    await api.command("stepOver");
    await wait(300);
    await api.ask(`document.getElementById('immediate-clear')?.click()`);
    await wait(400);
    check("clearing Immediate while paused keeps Break Mode active", await inBreak());
    await api.breakpoint(burstMod, 12, { project: project.projectId, state: "off" });
    await wait(300);
    await api.command("run");
    await waitFor("Loops15 finished back to Design Mode", async () => !(await inBreak()), { budgetMs: 10000 });

    const afterClearBreak = await waitFor("Debug.Print 15 after Break Mode Clear", async () => {
      const lines = await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`);
      return lines.some((l) => l.trim() === "15") ? lines : false;
    }, { budgetMs: 8000 }).catch(async () =>
      await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`));
    check("Debug.Print 15 appears after F5/F8 + Clear in Break Mode",
      afterClearBreak.some((l) => l.trim() === "15"),
      JSON.stringify(afterClearBreak));
  }

  // Even WITHOUT clicking Clear after a 210-line identical saturation, pressing F5 must compact
  // before execution and capture the new `15` line instead of hitting the 200-line fixed point.
  await api.caret(3, { module: burstMod, column: 5, project: project.projectId });
  await wait(250);
  await api.command("run");
  await waitFor("210-line burst reached panel before no-clear F5", async () => {
    const lines = await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map(el => el.textContent ?? '')`);
    return lines.filter((l) => l.trim() === "15").length >= 190 ? lines.length : false;
  }, { budgetMs: 10000 });
  const domCountBeforeNoClearRun = await api.ask(`document.querySelectorAll('#immediate-log .immediate-line').length`);
  await api.caret(10, { module: burstMod, column: 5, project: project.projectId });
  await wait(250);
  await api.command("run");
  const domCountAfterNoClearRun = await waitFor("new 15 appended without clicking Clear", async () => {
    const n = await api.ask(`document.querySelectorAll('#immediate-log .immediate-line').length`);
    return n > domCountBeforeNoClearRun ? n : false;
  }, { budgetMs: 8000 }).catch(async () =>
    await api.ask(`document.querySelectorAll('#immediate-log .immediate-line').length`));
  check("Debug.Print 15 still appends after 200-line identical saturation even without clicking Clear",
    domCountAfterNoClearRun > domCountBeforeNoClearRun,
    `before=${domCountBeforeNoClearRun}, after=${domCountAfterNoClearRun}`);
} finally {
  await api.command("reset").catch(() => {});
  await api.breakpoint(burstMod, 12, { project: project.projectId, state: "off" }).catch(() => {});
  await burstScratch.dispose();
  await api.pane("open", { module: "Runner", project: project.projectId }).catch(() => {});
  await waitFor("Runner restored", async () => (await api.state()).shownModule === "Runner", { budgetMs: 8000 }).catch(() => {});
}

// ---------------------------------------------------------------------------------------------
console.log("\n3. the Watch panel\n");

const before = await api.watches();
check("the Watch panel answers a list", Array.isArray(before.watches ?? before.rows), JSON.stringify(Object.keys(before)));

// Adding a watch goes through the editor's own dialog, which is what a developer does. The
// command is asserted to REACH the editor; whether the dialog is then filled in is a modal
// interaction that working-with-modals.md covers, and is not what this suite is about.
const added = await api.command("addWatch").catch((error) => ({ error: String(error) }));
check("the add-watch command reaches the editor",
  added.error === undefined,
  added.error ?? `ran=${added.ran}`);

// Whatever that opened must not be left in front of the next suite.
await wait(600);
const afterCommand = await api.dialogs();
if ((afterCommand.dialogs ?? []).length > 0) {
  console.log(`  (dismissing ${afterCommand.dialogs.map((d) => d.caption).join(", ")})`);
  await api.dismiss("Cancel").catch(() => null);
  await wait(400);
}

const clear = await api.dialogs();
check("no dialog is left standing for the next suite",
  (clear.dialogs ?? []).length === 0,
  (clear.dialogs ?? []).map((d) => d.caption).join(", "));

// ---------------------------------------------------------------------------------------------
console.log("\n4. the panels agree with the host afterwards\n");

const sync = await api.inSync();
check("the native editor and the page still agree",
  sync.agreed,
  `native ${sync.nativeModule}, surface ${sync.surfaceModule}, content agreeing ${sync.contentAgrees}`);

const stats = await api.stats();
check("no COM wrapper was leaked by any of it",
  stats.comWrappersLive < 100,
  `${stats.comWrappersLive} live, ${stats.comWrappersTaken} taken`);

process.exitCode = done();
}
