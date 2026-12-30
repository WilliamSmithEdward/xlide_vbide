/*
 * Issue #607 exhaustive live Excel torture suite: Deferred break-mode writeback & Edit-and-Continue.
 *
 * Covers 63 adversarial & developer-workflow scenarios (T01-T63) against a real Excel host + built
 * XLIDE Debug shim, spanning deferred break-mode typing, multi-module Edit-and-Continue, active
 * caller call-site refusal & atomic rollback, shifted yellow execution markers, SetNextStatement &
 * RunToCursor, breakpoints on edited lines, saved-workbook tab dirty dots & Undo-back-to-clean,
 * closing the sole open tab into empty workspace, applyAttributesOnSave, named arguments (:=) &
 * mid-line Rem comments, event handler dropdown staging, single-file export, background Code Tags /
 * Tests discovery / Changes diffs, Extract Variable & Extract Method, >2,300-line rewrites, 10
 * guarded structural mutation subsystems, UserForm code-behind + 24-step chaos fuzz, one-click
 * Reset follow-up actions (Save, Compile, Native VBE switch, Close Tab -> Save), Immediate Window
 * live Edit-and-Continue & unapplied-edit notes, ambient #status-debug badge transitions &
 * click-to-review with specific Reset reasons, multi-frame Call Stack & Show Next Statement across
 * shifted deferred edits, live Locals + Inline Values + formula bug fixes, mid-loop patching,
 * Break Mode hover stack-frame safety, Design Mode NativeBaseline updates, multi-line paste batch
 * recasing + AdoptLines line-leave sync + Code Style onLineCommit confinement, multi-cursor paste +
 * deferred local F2 Rename, Locals deferred-identifier guard, recursive 4-frame call stacks, a
 * 60-step seeded PRNG stateful monkey fuzzer, and COM wrapper balance.
 *
 * Run against a disposable copy of DebugFixture.xlsm launched by Start-Excel.ps1:
 *   node tools\harness\issue-607-break-edits-torture-live.mjs
 */

import { execFileSync } from "node:child_process";
import { rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { open, reporter, wait, waitFor } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter();

const held = await api.projectHolding("Helper", { prefer: /DebugFixture/i });
if (!held) {
  throw new Error("Expected a disposable DebugFixture workbook containing Helper");
}
const projectName = held.project;
const project = held.projectId ?? held.project;

const MOD_A = "BreakTortureA";
const MOD_B = "BreakTortureB";

const BASE_A = [
  "Option Explicit",
  "",
  "Public gResult As String",
  "",
  "Public Sub AboveSub()",
  "    Dim a As Long",
  "    a = 10",
  "    Debug.Print a",
  "End Sub",
  "",
  "Public Sub CallerSub()",
  "    Dim c As Long",
  "    c = 1",
  "    TargetSub c",
  '    gResult = gResult & "|caller=" & c',
  "End Sub",
  "",
  "Public Sub TargetSub(ByVal x As Long)",
  "    Dim y As Long",
  "    y = x + 1",
  "    If y > 0 Then",
  "        y = y + 10",
  "    End If",
  "    Stop",
  "    y = y + 100",
  "    If y > 50 Then",
  "        y = y + 1000",
  "    End If",
  '    gResult = "y=" & y',
  "End Sub",
  "",
  "Public Sub BelowSub()",
  "    Dim b As Long",
  "    b = 20",
  "End Sub",
].join("\r\n");

const BASE_B = [
  "Option Explicit",
  "",
  "Public gOther As Long",
  "",
  "Public Sub UnrelatedSub()",
  "    Dim u As Long",
  "    u = 5",
  "    gOther = u",
  "End Sub",
  "",
  "Public Sub DeepCaller()",
  "    Dim d As Long",
  "    d = 2",
  "    BreakTortureA.CallerSub",
  "    gOther = d",
  "End Sub",
].join("\r\n");

const norm = (s) => (s ?? "").replace(/\r\n/g, "\n").trimEnd();
const hasBreakModal = () => api.ask(`!!document.getElementById("break-edit-backdrop")`);
const breakModalCount = () => api.ask(`document.querySelectorAll("#break-edit-backdrop").length`);
const breakModalInfo = () =>
  api.ask(`(() => {
    const card = document.getElementById("break-edit-card");
    if (!card) return null;
    const title = card.querySelector(".modal-title")?.textContent?.trim() ?? card.textContent?.trim() ?? "";
    const detail = card.querySelector(".modal-detail")?.textContent?.trim() ?? card.textContent?.trim() ?? "";
    const resetBtn = card.querySelector(".modal-button:not(.primary)");
    const btns = card.querySelector(".modal-buttons");
    return {
      title,
      detail,
      resetLabel: resetBtn?.textContent?.trim() ?? "",
      padding: parseFloat(getComputedStyle(card).paddingLeft),
      buttonGap: btns ? parseFloat(getComputedStyle(btns).marginTop) : 0,
    };
  })()`);
const statusDebugInfo = () =>
  api.ask(`(() => {
    const el = document.getElementById("status-debug");
    if (!el) return null;
    return {
      hidden: el.hidden,
      text: el.textContent?.trim() ?? "",
      title: el.title ?? "",
      mode: el.dataset.mode ?? null,
      pending: el.dataset.pending ?? null,
      role: el.getAttribute("role"),
      tabIndex: el.tabIndex,
    };
  })()`);
const clickStatusDebug = () => api.ask(`document.getElementById("status-debug")?.click()`);
const clickKeepDebugging = () => api.ask(`document.querySelector("#break-edit-card .modal-button.primary")?.click()`);
const clickResetAndApply = () =>
  api.ask(`document.querySelector("#break-edit-card .modal-button:not(.primary)")?.click()`);

const nativeDialogs = async () => ((await api.dialogs()).dialogs ?? []).filter((d) => d.caption);
const activeModelText = () =>
  api.ask(`window.xlideBridge.workspace.activeEditor()?.getModel()?.getValue() ?? ""`);
const currentYellowLine = async () => (await api.ui()).currentLine;

function encodeBase64Safe(text) {
  const b64 = Buffer.from(String(text), "utf8").toString("base64");
  if (!/^[A-Za-z0-9+/=]*$/.test(b64)) {
    throw new Error("Unexpected non-base64 character");
  }
  return b64;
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
    const full = m.getFullModelRange();
    ed.executeEdits("torture-607", [{ range: full, text: decoded, forceMoveMarkers: true }]);
    return m.getLineCount();
  })()`);
}

async function typeCharAtEndOfLine(lineNumber, ch) {
  const line = Math.trunc(Number(lineNumber));
  if (!Number.isInteger(line) || line < 1) {
    throw new Error(`Invalid line number: ${lineNumber}`);
  }
  const b64 = encodeBase64Safe(ch);
  await api.ask(`(() => {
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

async function postHostMessage(payload) {
  const b64 = encodeBase64Safe(JSON.stringify(payload));
  await api.ask(`(() => {
    const bin = atob("${b64}");
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const decoded = new TextDecoder("utf-8").decode(bytes);
    window.chrome.webview.postMessage(JSON.parse(decoded));
    return true;
  })()`);
}

async function tabDirtyState(moduleName) {
  const snap = await api.ui();
  const groups = snap?.workspace?.groups ?? [];
  for (const g of groups) {
    for (const t of g.tabs ?? []) {
      if ((t.module ?? "").toLowerCase() === moduleName.toLowerCase()) {
        return Boolean(t.dirty);
      }
    }
  }
  return null;
}

async function resetFixturesAndEnsureDesign() {
  if (await hasBreakModal()) {
    await clickKeepDebugging();
    await wait(200);
  }
  const st = await api.state();
  if (st.nativeVbeMode) {
    await api.frame("xlide");
    await wait(300);
  }
  if (st.debugMode !== "design") {
    await api.command("reset");
    await waitFor("design mode after reset", async () => (await api.state()).debugMode === "design", {
      budgetMs: 10000,
    });
  }
  await api.writeModule(MOD_A, BASE_A, project);
  await api.writeModule(MOD_B, BASE_B, project);
  await wait(300);
}

async function enterBreakInTargetSub() {
  await resetFixturesAndEnsureDesign();
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB active", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 8000 });
  // Line 14 is `BreakTortureA.CallerSub` inside DeepCaller
  await api.caret(14, { module: MOD_B, project });
  await waitFor(
    "caret settled at ModB:14",
    async () => {
      const s = await api.state();
      return s.shownModule === MOD_B && s.caretLine === 14;
    },
    { budgetMs: 5000 },
  );
  let runLaunch = await api.command("run");
  if (!runLaunch.ran) {
    await api.caret(14, { module: MOD_B, project });
    await wait(250);
    runLaunch = await api.command("run");
  }
  await waitFor(
    "Break Mode inside BreakTortureA.TargetSub",
    async () => {
      const s = await api.state();
      return s.debugMode === "break" && s.shownModule === MOD_A;
    },
    { budgetMs: 15000 },
  );
  const line = await waitFor(
    "yellow marker on Stop line (24)",
    async () => {
      const cur = await currentYellowLine();
      return cur === 24 ? cur : null;
    },
    { budgetMs: 8000 },
  );
  await wait(150);
  return line;
}

async function assertFullParity(label, moduleName) {
  const nativeText = (await api.readModule(moduleName, project)).text ?? "";
  const eng = await api.engineSource(moduleName, { text: true });
  const engineText = eng?.engineText ?? "";
  await api.pane("open", { module: moduleName, project });
  await waitFor(`${moduleName} active for parity`, async () => (await api.state()).shownModule === moduleName, {
    budgetMs: 8000,
  });
  const surfaceText = await activeModelText();
  const shadowText = (await api.readModule(moduleName, project, { live: true })).text ?? "";
  const ok =
    norm(nativeText) === norm(surfaceText) &&
    norm(nativeText) === norm(shadowText) &&
    (!eng?.engineHolds || norm(nativeText) === norm(engineText));
  check(
    label,
    ok,
    ok
      ? `4-way parity (${norm(nativeText).split("\n").length} lines)`
      : `native=${nativeText.length} shadow=${shadowText.length} surface=${surfaceText.length} engine=${engineText.length}`,
  );
}

async function evalImmediate(expr) {
  const res = await api.immediate(expr);
  return String(res?.text ?? "").trim();
}

const comBefore = (await api.stats()).comWrappersLive;

try {
  // Ensure clean scratch modules exist
  const projInfo = await api.project(projectName);
  const existingNames = new Set((projInfo.components ?? []).map((c) => c.name));
  if (!existingNames.has(MOD_A)) {
    await api.component("add", { kind: "module", name: MOD_A, project });
  }
  if (!existingNames.has(MOD_B)) {
    await api.component("add", { kind: "module", name: MOD_B, project });
  }
  await api.act("closeDialogs").catch(() => {});

  // =========================================================================
  // T01: Exact @JimG740 repro: slow char-by-char structural typing (>400ms pauses)
  // =========================================================================
  console.log("\n=== T01: Slow char-by-char structural typing in Break Mode (@JimG740 repro) ===");
  const stopLine = await enterBreakInTargetSub();
  check("T01a entered Break Mode on Stop line", stopLine === 24, `line=${stopLine}`);

  let sawAnyPopupDuringTyping = false;
  let sawAnyNativeDlgDuringTyping = false;
  // Mutate existing `Dim y As Long` (line 19) char-by-char with 550ms pauses (> 400ms write delay)
  for (const ch of [" ", "'", " ", "e", "d", "i", "t"]) {
    await typeCharAtEndOfLine(19, ch);
    await wait(550);
    if (await hasBreakModal()) sawAnyPopupDuringTyping = true;
    if ((await nativeDialogs()).length > 0) sawAnyNativeDlgDuringTyping = true;
  }
  // Append a structural new Sub at the bottom in chunks with 550ms pauses
  for (const chunk of ["\r\nPublic Sub ", "PausedSub()", "\r\n    Debug.Print 1", "\r\nEnd Sub"]) {
    const cur = await activeModelText();
    await setActiveModelText(cur + chunk);
    await wait(550);
    if (await hasBreakModal()) sawAnyPopupDuringTyping = true;
    if ((await nativeDialogs()).length > 0) sawAnyNativeDlgDuringTyping = true;
  }
  check("T01b ZERO Reset popups appeared during slow char-by-char structural typing", !sawAnyPopupDuringTyping);
  check("T01c ZERO native VBE dialogs appeared during slow typing", !sawAnyNativeDlgDuringTyping);
  check("T01d VBA remained paused in Break Mode", (await api.state()).debugMode === "break");
  const nativeUntouchedT01 = (await api.readModule(MOD_A, project)).text ?? "";
  check("T01e native CodeModule stayed untouched while writeback deferred", !nativeUntouchedT01.includes("PausedSub"));
  const engineLiveT01 = (await api.engineSource(MOD_A, { text: true }))?.engineText ?? "";
  check("T01f analyzer engine still receives live deferred text", engineLiveT01.includes("PausedSub"));

  // =========================================================================
  // T02: F5 triggers modal once; double-tap doesn't stack; Keep Debugging + more typing + tab switches
  // =========================================================================
  console.log("\n=== T02: F5 prompts cleanly, Keep Debugging allows uninterrupted typing & tab switches ===");
  const runBlocked = await api.command("run");
  check("T02a F5 refuses to run stale code while structural edits are deferred", !runBlocked.ran, runBlocked.detail);
  await waitFor("break-edit modal to open on F5", hasBreakModal, { budgetMs: 5000 });
  const modalInfo = await breakModalInfo();
  check(
    "T02b modal names BreakTortureA with proper >=16px padding and button gap",
    modalInfo !== null && modalInfo.title.includes(MOD_A) && modalInfo.padding >= 16 && modalInfo.buttonGap >= 12,
    JSON.stringify(modalInfo),
  );
  // Double-tap F5 while modal is open -> must NOT stack a second backdrop
  await api.command("run");
  await wait(200);
  check("T02c double-tapping F5 does not stack duplicate modals", (await breakModalCount()) === 1);

  await clickKeepDebugging();
  await waitFor("modal closed after Keep Debugging", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // Type 5 more single characters with 550ms pauses after Keep Debugging
  let popupAfterKeep = false;
  for (const ch of ["1", "2", "3", "4", "5"]) {
    await typeCharAtEndOfLine(19, ch);
    await wait(550);
    if (await hasBreakModal()) popupAfterKeep = true;
  }
  check("T02d ZERO popups after clicking Keep Debugging and typing 1 char at a time", !popupAfterKeep);

  // Switch tabs to ModB, edit ModB, switch to Helper, switch back to ModA -> ZERO popups and text preserved
  await api.pane("open", { module: MOD_B, project });
  await waitFor("switched to ModB", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
  await wait(500);
  const modBOrig = await activeModelText();
  await setActiveModelText(modBOrig.replace("gOther = d", "gOther = d + 40"));
  await wait(600);
  await api.pane("open", { module: "Helper", project });
  await waitFor("switched to Helper", async () => (await api.state()).shownModule === "Helper", { budgetMs: 5000 });
  await wait(500);
  await api.pane("open", { module: MOD_A, project });
  await waitFor("switched back to ModA", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
  await wait(500);
  check("T02e ZERO popups across multi-module edits and tab switches", !(await hasBreakModal()));
  check(
    "T02f ModA retained its deferred structural edits across tab switches",
    (await activeModelText()).includes("PausedSub"),
  );

  // =========================================================================
  // T03: Remove structural edits leaving ONLY safe edits in ModA + ModB -> F5 Edit-and-Continue
  // =========================================================================
  console.log("\n=== T03: Remove structural edit -> F5 commits ModA + ModB via Edit-and-Continue ===");
  await setActiveModelText(BASE_A.replace("y = y + 100", "y = y + 250"));
  await wait(600);
  check("T03a still ZERO popups before F5", !(await hasBreakModal()));
  const contT03 = await api.command("run");
  check("T03b F5 succeeds without reset modal", contT03.ran === true && !(await hasBreakModal()), contT03.detail);
  await waitFor("run finished in Design Mode", async () => (await api.state()).debugMode === "design", {
    budgetMs: 10000,
  });
  const resA03 = await evalImmediate("? BreakTortureA.gResult");
  const resB03 = await evalImmediate("? BreakTortureB.gOther");
  // y started 1+1+10=12, +250=262, >50 -> +1000 = 1262; d=2 -> gOther = 42
  check(
    "T03c both ModA and ModB Edit-and-Continue edits executed with preserved locals",
    resA03.includes("y=1262|caller=1") && resB03.includes("42"),
    `gResult=${resA03}, gOther=${resB03}`,
  );
  await assertFullParity("T03d 4-way parity on ModA after Edit-and-Continue", MOD_A);
  await assertFullParity("T03e 4-way parity on ModB after Edit-and-Continue", MOD_B);

  // =========================================================================
  // T04: Complex control-flow Edit-and-Continue (AboveSub, CallerSub, If, For, Const, new local Dim, insert above Stop)
  // =========================================================================
  console.log("\n=== T04: Multi-procedure + control-flow + new local Dim + insert-above-Stop Edit-and-Continue ===");
  const stopT04 = await enterBreakInTargetSub();
  const complexA = BASE_A
    .replace("a = 10", "a = 99")
    .replace('gResult = gResult & "|caller=" & c', 'gResult = gResult & "|caller_ed=" & (c + 5)')
    .replace("y = x + 1", "' added 1\r\n    ' added 2\r\n    ' added 3\r\n    y = x + 1")
    .replace("If y > 0 Then", "If y > 1 Then")
    .replace("    Stop", "    'Stop")
    .replace(
      "    y = y + 100",
      "    Dim k As Long\r\n    Const ADD_K As Long = 7\r\n    For k = 1 To 3\r\n        y = y + k\r\n    Next k\r\n    y = y + ADD_K + 100",
    )
    .replace("If y > 50 Then", "If y > 100 Then");
  await setActiveModelText(complexA);
  await wait(700);
  check("T04a ZERO popups while staging complex Edit-and-Continue edits", !(await hasBreakModal()));
  // Yellow marker should have shifted down by +3 inserted lines above Stop AND advanced +3 past
  // `'Stop`, `Dim k As Long`, and `Const ADD_K As Long = 7` onto `For k = 1 To 3` (line 30) while deferred
  const shiftedDuringDefer = await waitFor(
    "yellow marker to track +3 inserted lines and skip leading comment/declarations to For k = 1 To 3",
    async () => {
      const cur = await currentYellowLine();
      return cur === stopT04 + 6 ? cur : null;
    },
    { budgetMs: 4000 },
  ).catch(() => currentYellowLine());
  check(
    "T04b yellow current-statement marker tracked +3 inserted lines and anchored on For k = 1 To 3 (line 30)",
    shiftedDuringDefer === stopT04 + 6,
    `expected ${stopT04 + 6}, got ${shiftedDuringDefer}`,
  );
  const contT04 = await api.command("run");
  check(
    "T04c F5 accepted complex multi-proc Edit-and-Continue without Reset",
    contT04.ran === true && !(await hasBreakModal()),
    contT04.detail,
  );
  await waitFor("T04 run finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const resA04 = await evalImmediate("? BreakTortureA.gResult");
  // y: 12 + (1+2+3=6) + 7 + 100 = 125; >100 -> +1000 = 1125; caller_ed=6
  check("T04d complex Edit-and-Continue computed exact expected result", resA04.includes("y=1125|caller_ed=6"), resA04);
  await assertFullParity("T04e 4-way parity on ModA after complex Edit-and-Continue", MOD_A);

  // =========================================================================
  // T05: Yellow marker insert/delete tracking while deferred + Step Over (Shift+F8)
  // =========================================================================
  console.log("\n=== T05: Yellow marker shift tracking + Step Over (Shift+F8) Edit-and-Continue ===");
  const stopT05 = await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace("    y = x + 1", "    ' s1\r\n    ' s2\r\n    ' s3\r\n    ' s4\r\n    y = x + 1"),
  );
  const linePlus4 = await waitFor(
    "yellow marker +4",
    async () => ((await currentYellowLine()) === stopT05 + 4 ? stopT05 + 4 : null),
    { budgetMs: 4000 },
  ).catch(() => currentYellowLine());
  check("T05a yellow marker shifted +4 while deferred", linePlus4 === stopT05 + 4, `line=${linePlus4}`);

  await setActiveModelText(BASE_A.replace("    y = x + 1", "    ' s1\r\n    ' s2\r\n    y = x + 1"));
  const linePlus2 = await waitFor(
    "yellow marker +2",
    async () => ((await currentYellowLine()) === stopT05 + 2 ? stopT05 + 2 : null),
    { budgetMs: 4000 },
  ).catch(() => currentYellowLine());
  check("T05b yellow marker shifted back to +2 after deleting 2 lines", linePlus2 === stopT05 + 2, `line=${linePlus2}`);

  const step1 = await api.command("stepOver");
  check("T05c Step Over flushed deferred edits and stepped without Reset", step1.ran === true && !(await hasBreakModal()), step1.detail);
  await waitFor(
    "step landed on y = y + 100 (line stopT05 + 3)",
    async () => {
      const s = await api.state();
      return s.debugMode === "break" && (await currentYellowLine()) === stopT05 + 3;
    },
    { budgetMs: 8000 },
  );
  check("T05d Step Over landed on exact shifted next line", (await currentYellowLine()) === stopT05 + 3);
  // Edit that exact stopped line `y = y + 100` -> `y = y + 300`, then Step Over again
  const curT05 = await activeModelText();
  await setActiveModelText(curT05.replace("y = y + 100", "y = y + 300"));
  await wait(500);
  check("T05e ZERO popup editing the stopped statement before Step Over", !(await hasBreakModal()));
  await api.command("stepOver");
  await wait(450);
  await api.command("run");
  await waitFor("T05 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const resA05 = await evalImmediate("? BreakTortureA.gResult");
  check("T05f edited statement executed after Step Over", resA05.includes("y=1312|caller=1"), resA05);

  // T05g: Edit BOTH the line immediately before the stopped line AND the stopped line together (offset > 0 split)
  await enterBreakInTargetSub();
  await api.command("stepOver");
  await waitFor(
    "T05g stepped onto y = y + 100 (line 25)",
    async () => (await api.state()).debugMode === "break" && (await currentYellowLine()) === 25,
    { budgetMs: 8000 },
  );
  await setActiveModelText(
    BASE_A.replace("    Stop\r\n    y = y + 100", "    'Stop replaced above\r\n    y = y + 400"),
  );
  await wait(450);
  await api.command("run");
  await waitFor("T05g finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const resA05g = await evalImmediate("? BreakTortureA.gResult");
  check("T05g contiguous edit spanning pre-stop + stopped line executed edited statement", resA05g.includes("y=1412|caller=1"), resA05g);

  // =========================================================================
  // T06: Direct Reset (Shift+F5) with structural multi-module edits -> ZERO modals + full flush
  // =========================================================================
  console.log("\n=== T06: Direct Reset (Shift+F5) flushes multi-module structural edits with ZERO modals ===");
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace("Dim y As Long", "Dim y As Double") +
      "\r\n\r\nPublic Function PostResetFn() As Long\r\n    PostResetFn = 77\r\nEnd Function",
  );
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB open for T06", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
  await setActiveModelText(BASE_B.replace("Public gOther As Long", "Public gOther As Long\r\nPublic gAddedB As Long"));
  await wait(700);
  check("T06a ZERO modals before pressing Reset", !(await hasBreakModal()));

  const rst = await api.command("reset");
  check("T06b Reset executed cleanly without popping break-edit modal", rst.ran === true && !(await hasBreakModal()), rst.detail);
  await waitFor(
    "design mode + both structural modules flushed",
    async () => {
      const s = await api.state();
      if (s.debugMode !== "design") return false;
      const a = (await api.readModule(MOD_A, project)).text ?? "";
      const b = (await api.readModule(MOD_B, project)).text ?? "";
      return a.includes("PostResetFn") && a.includes("Dim y As Double") && b.includes("gAddedB");
    },
    { budgetMs: 10000 },
  );
  check("T06c ZERO modals during Reset flush", !(await hasBreakModal()));
  await assertFullParity("T06d 4-way parity on ModA after direct Reset", MOD_A);
  await assertFullParity("T06e 4-way parity on ModB after direct Reset", MOD_B);
  const fnVal = await evalImmediate("? BreakTortureA.PostResetFn()");
  check("T06f newly added PostResetFn compiles and executes in Excel", fnVal.includes("77"), fnVal);

  // =========================================================================
  // T07: Structural edit (Select Case) gated by Step Over / Compile / Save / Run + Reset and Apply
  // =========================================================================
  console.log("\n=== T07: Select Case gated by Step/Compile/Save/Run + Reset and Apply ===");
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace(
      "    y = y + 100",
      "    Select Case y\r\n    Case 12\r\n        y = 99\r\n    End Select\r\n    y = y + 100",
    ),
  );
  await wait(600);
  check("T07a ZERO modal while staging Select Case", !(await hasBreakModal()));

  for (const cmd of ["stepOver", "compile", "save"]) {
    const r = await api.command(cmd);
    await waitFor(`modal on ${cmd}`, hasBreakModal, { budgetMs: 5000 });
    check(`T07b ${cmd} refused stale execution and showed Reset modal`, !r.ran && (await api.state()).debugMode === "break");
    await clickKeepDebugging();
    await waitFor(`modal closed after ${cmd}`, async () => !(await hasBreakModal()), { budgetMs: 4000 });
  }

  await api.command("run");
  await waitFor("modal on Run for Reset and Apply", hasBreakModal, { budgetMs: 5000 });
  await clickResetAndApply();
  await waitFor(
    "Reset and Apply transitioned to Design Mode and flushed Select Case",
    async () => {
      const s = await api.state();
      return s.debugMode === "design" && ((await api.readModule(MOD_A, project)).text ?? "").includes("Select Case y");
    },
    { budgetMs: 10000 },
  );
  await assertFullParity("T07c 4-way parity after Reset and Apply", MOD_A);

  // =========================================================================
  // T08: Atomic multi-module rollback check (safe ModA + structural ModB -> touches ZERO native modules)
  // =========================================================================
  console.log("\n=== T08: Atomic multi-module check (safe ModA + structural ModB) ===");
  await enterBreakInTargetSub();
  await setActiveModelText(BASE_A.replace("y = y + 100", "y = y + 333"));
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB active for T08", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
  await setActiveModelText(BASE_B + "\r\n\r\nPublic Sub AtomicNewB()\r\nEnd Sub");
  await wait(600);
  const runT08 = await api.command("run");
  await waitFor("T08 modal open", hasBreakModal, { budgetMs: 5000 });
  const infoT08 = await breakModalInfo();
  const natA08 = (await api.readModule(MOD_A, project)).text ?? "";
  const natB08 = (await api.readModule(MOD_B, project)).text ?? "";
  check(
    "T08a atomic pre-check rejected ModB without writing ModA or ModB",
    !runT08.ran && infoT08?.title.includes(MOD_B) && !natA08.includes("333") && !natB08.includes("AtomicNewB"),
    `title=${infoT08?.title}`,
  );
  await clickResetAndApply();
  await waitFor(
    "T08 both modules flushed after Reset and Apply",
    async () =>
      (await api.state()).debugMode === "design" &&
      ((await api.readModule(MOD_A, project)).text ?? "").includes("333") &&
      ((await api.readModule(MOD_B, project)).text ?? "").includes("AtomicNewB"),
    { budgetMs: 10000 },
  );
  check("T08b both ModA and ModB flushed cleanly after Reset and Apply", true);

  // =========================================================================
  // T09: With..End With deferred while typing, gated on Run
  // =========================================================================
  console.log("\n=== T09: With..End With reset-only block ===");
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace(
      "    y = y + 100",
      "    With ActiveSheet\r\n        Debug.Print .Name\r\n    End With\r\n    y = y + 100",
    ),
  );
  await wait(600);
  check("T09a ZERO popup typing With..End With", !(await hasBreakModal()));
  await api.command("run");
  await waitFor("T09 modal open", hasBreakModal, { budgetMs: 5000 });
  check("T09b Run opened Reset modal cleanly with zero native dialogs", (await nativeDialogs()).length === 0);
  await clickResetAndApply();
  await waitFor(
    "T09 flushed With block",
    async () =>
      (await api.state()).debugMode === "design" &&
      ((await api.readModule(MOD_A, project)).text ?? "").includes("With ActiveSheet"),
    { budgetMs: 10000 },
  );
  check("T09c With..End With flushed cleanly on Reset and Apply", true);

  // =========================================================================
  // T10: Save (Ctrl+S) in Break Mode with safe Edit-and-Continue edits
  // =========================================================================
  console.log("\n=== T10: Save in Break Mode with Edit-and-Continue safe edit ===");
  await enterBreakInTargetSub();
  await setActiveModelText(BASE_A.replace("y = y + 100", "y = y + 111"));
  await wait(600);
  const saveT10 = await api.command("save");
  await wait(450);
  check(
    "T10a Save committed Edit-and-Continue edit while STAYING in Break Mode",
    saveT10.ran === true &&
      !(await hasBreakModal()) &&
      (await api.state()).debugMode === "break" &&
      ((await api.readModule(MOD_A, project)).text ?? "").includes("y = y + 111"),
    `ran=${saveT10.ran}, mode=${(await api.state()).debugMode}`,
  );
  await api.command("run");
  await waitFor("T10 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res10 = await evalImmediate("? BreakTortureA.gResult");
  check("T10b saved Edit-and-Continue edit executed cleanly", res10.includes("y=1123|caller=1"), res10);

  // =========================================================================
  // T11: Breakpoint toggle (F9) in Break Mode with safe vs structural vs clean module
  // =========================================================================
  console.log("\n=== T11: Breakpoint toggling in Break Mode with deferred edits ===");
  const stopT11 = await enterBreakInTargetSub();
  // Insert 3 lines above Stop; `y = y + 100` shifts from line 25 -> line 28
  await setActiveModelText(BASE_A.replace("    y = x + 1", "    ' bp1\r\n    ' bp2\r\n    ' bp3\r\n    y = x + 1"));
  await wait(500);
  const bpLine = stopT11 + 4; // shifted `y = y + 100`
  await api.caret(bpLine, { module: MOD_A, project });
  await wait(150);
  await api.command("toggleBreakpoint");
  await wait(500);
  check("T11a toggling breakpoint on safe deferred module committed silently with ZERO modal", !(await hasBreakModal()));
  // Press F5 -> must hit the breakpoint at bpLine
  await api.command("run");
  await waitFor(
    "F5 hit newly toggled breakpoint on shifted line",
    async () => {
      const s = await api.state();
      return s.debugMode === "break" && (await currentYellowLine()) === bpLine;
    },
    { budgetMs: 8000 },
  );
  check("T11b F5 stopped on exact shifted breakpoint line", (await currentYellowLine()) === bpLine, `line=${await currentYellowLine()}`);
  // Clear breakpoint
  await api.caret(bpLine, { module: MOD_A, project });
  await api.command("toggleBreakpoint");
  await wait(300);

  // Stage a structural edit in ModA and try toggling breakpoint -> non-blocking notice, NO modal
  const cur11 = await activeModelText();
  await setActiveModelText(cur11 + "\r\n\r\nPublic Sub BpStruct()\r\nEnd Sub");
  await wait(500);
  await api.caret(bpLine, { module: MOD_A, project });
  await api.command("toggleBreakpoint");
  await wait(400);
  check(
    "T11c breakpoint toggle on structural deferred module stayed non-blocking (no modal)",
    !(await hasBreakModal()) && (await api.state()).debugMode === "break",
  );

  // Meanwhile toggling a breakpoint in UNEDITED Helper still works
  await api.pane("open", { module: "Helper", project });
  await waitFor(
    "Helper active on both host and page for T11d",
    async () => {
      const sync = await api.inSync();
      return sync?.surfaceModule === "Helper" && sync?.pageModule === "Helper" ? true : null;
    },
    { budgetMs: 5000 },
  );
  const helperLines = ((await api.readModule("Helper", project)).text ?? "").split(/\r?\n/);
  const helperBpLine = Math.max(
    1,
    helperLines.findIndex((l) => /=\s*|\bDebug\.Print\b|\bCall\b|\bHelper\b/i.test(l) && !/^\s*(Option|Public|Private|Sub|Function|Dim|'|End)/i.test(l)) + 1,
  );
  await api.caret(helperBpLine, { module: "Helper", project });
  await waitFor(
    "Helper caret synced before F9",
    async () => (await api.state()).caretLine === helperBpLine,
    { budgetMs: 5000 },
  );
  await api.command("toggleBreakpoint");
  const helperBps = await waitFor(
    "Helper breakpoint recorded on helperBpLine",
    async () => {
      const bps = (await api.breakpointsIn(projectName))
        .filter((b) => b.module === "Helper")
        .flatMap((b) => b.lines ?? []);
      return bps.includes(helperBpLine) ? bps : null;
    },
    { budgetMs: 4000 },
  ).catch(async () =>
    (await api.breakpointsIn(projectName))
      .filter((b) => b.module === "Helper")
      .flatMap((b) => b.lines ?? []),
  );
  check(
    "T11d breakpoint toggle on unrelated clean module still works",
    helperBps.includes(helperBpLine),
    `line=${helperBpLine}, bps=${JSON.stringify(helperBps)}`,
  );
  await api.command("toggleBreakpoint"); // clean up Helper bp
  await wait(200);
  await api.command("reset");
  await waitFor("T11 reset to design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T12: Partial/invalid VBA syntax mid-typing -> ZERO popups/compile errors -> fix -> F5 succeeds
  // =========================================================================
  console.log("\n=== T12: Partial/invalid VBA syntax mid-typing while paused ===");
  await enterBreakInTargetSub();
  await setActiveModelText(BASE_A.replace("    y = y + 100", "    If y >"));
  await wait(900);
  check(
    "T12a partial syntax 'If y >' stayed quiet (ZERO popups, ZERO native compile dialogs)",
    !(await hasBreakModal()) && (await nativeDialogs()).length === 0 && (await api.state()).debugMode === "break",
  );
  // Finish typing valid code and continue
  await setActiveModelText(
    BASE_A.replace("    y = y + 100", "    If y > 0 Then\r\n        y = y + 444\r\n    End If"),
  );
  await wait(400);
  const cont12 = await api.command("run");
  check("T12b after completing syntax, F5 ran cleanly without Reset", cont12.ran === true && !(await hasBreakModal()));
  await waitFor("T12 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res12 = await evalImmediate("? BreakTortureA.gResult");
  check("T12c completed statement executed accurately", res12.includes("y=1456|caller=1"), res12);

  // =========================================================================
  // T13: Immediate evaluation (? y) while holding deferred structural edits
  // =========================================================================
  console.log("\n=== T13: Immediate evaluation while holding deferred structural edits ===");
  await enterBreakInTargetSub();
  await setActiveModelText(BASE_A + "\r\n\r\nPublic Sub InspectSub()\r\nEnd Sub");
  await wait(600);
  const immY = await evalImmediate("? y");
  check("T13a Immediate ? y evaluated live local value (12) without popup", immY.includes("12") && !(await hasBreakModal()), immY);
  check("T13b deferred structural edit survived Immediate evaluation", (await activeModelText()).includes("InspectSub"));
  await api.command("reset");
  await waitFor("T13 reset", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T14: Switch to Native VBE guard (blocks with modal on structural; commits & round-trips on safe)
  // =========================================================================
  console.log("\n=== T14: Switch to Native VBE guard with structural vs safe deferred edits ===");
  await enterBreakInTargetSub();
  await setActiveModelText(BASE_A + "\r\n\r\nPublic Sub NativeGuardSub()\r\nEnd Sub");
  await wait(500);
  const blockedNative = await api.frame("native");
  await waitFor("T14 modal on native toggle with structural edit", hasBreakModal, { budgetMs: 5000 });
  check(
    "T14a Switch to Native VBE kept XLIDE visible and showed Reset modal for structural edit",
    blockedNative.visible === false && (await api.state()).nativeVbeMode === false,
    JSON.stringify(blockedNative),
  );
  await clickKeepDebugging();
  await waitFor("T14 modal closed", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // Replace with safe edit, switch to native VBE, verify it reached native VBE, and return cleanly
  await setActiveModelText(BASE_A.replace("y = y + 100", "y = y + 222"));
  await wait(500);
  const enteredNative = await api.frame("native");
  await wait(500);
  const natAfterToggle = (await api.readModule(MOD_A, project)).text ?? "";
  check(
    "T14b Switch to Native VBE flushed safe Edit-and-Continue edit to native VBE without Reset",
    enteredNative.visible === true && natAfterToggle.includes("y = y + 222") && (await api.state()).debugMode === "break",
    `visible=${enteredNative.visible}, mode=${(await api.state()).debugMode}`,
  );
  await api.frame("xlide");
  await waitFor("returned to XLIDE", async () => (await api.state()).nativeVbeMode === false, { budgetMs: 5000 });
  await api.command("run");
  await waitFor("T14 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res14 = await evalImmediate("? BreakTortureA.gResult");
  check("T14c safe edit persisted across Native VBE round-trip", res14.includes("y=1234|caller=1"), res14);

  // =========================================================================
  // T15: Code Style Format Document + rapid Undo/Redo + 0ms burst typing in Break Mode
  // =========================================================================
  console.log("\n=== T15: Format Document + rapid Undo/Redo + 0ms burst typing in Break Mode ===");
  await enterBreakInTargetSub();
  // Rapid 0ms burst edits
  for (let i = 1; i <= 12; i++) {
    await setActiveModelText(BASE_A.replace("y = y + 100", `    y=y+${100 + i}`));
  }
  // Format Document while paused
  await api.act("format");
  await wait(600);
  // Rapid Undo / Redo cycles (act("undo") and act("undo", { redo: 1 }))
  for (let i = 0; i < 4; i++) {
    await api.act("undo");
    await api.act("undo", { redo: 1 });
  }
  await wait(600);
  check("T15a ZERO popups across 0ms bursts, Format Document, and Undo/Redo in Break Mode", !(await hasBreakModal()));
  const cont15 = await api.command("run");
  check("T15b F5 continued cleanly after Format + Undo/Redo burst", cont15.ran === true && !(await hasBreakModal()));
  await waitFor("T15 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res15 = await evalImmediate("? BreakTortureA.gResult");
  check("T15c final burst edit executed accurately (100+12=112 -> 1124)", res15.includes("y=1124|caller=1"), res15);
  await assertFullParity("T15d 4-way parity after burst + Format + Undo/Redo", MOD_A);

  // =========================================================================
  // T16: Format-on-Save (codeStyleFormatOnSave=true) + Ctrl+S in Break Mode
  // =========================================================================
  console.log("\n=== T16: Format-on-Save + Ctrl+S in Break Mode (safe vs structural) ===");
  const prevSettings = await api.settings();
  try {
    await api.settings({ codeStyleEnabled: true, codeStyleFormatOnSave: true });
    await enterBreakInTargetSub();
    // Safe unformatted edit + Save -> formats, commits via Edit-and-Continue, stays in Break Mode
    await setActiveModelText(BASE_A.replace("    y = y + 100", "y=y+150"));
    await wait(400);
    await api.command("save");
    await waitFor(
      "Format-on-Save wrote formatted Edit-and-Continue line to native VBE",
      async () => ((await api.readModule(MOD_A, project)).text ?? "").includes("    y = y + 150"),
      { budgetMs: 8000 },
    );
    check(
      "T16a Format-on-Save + Ctrl+S formatted and saved safe edit while staying in Break Mode",
      !(await hasBreakModal()) && (await api.state()).debugMode === "break",
    );

    // Now stage a structural edit + Save with Format-on-Save ON -> must block cleanly with modal
    const cur16 = await activeModelText();
    await setActiveModelText(cur16 + "\r\n\r\nPublic Sub FosStruct()\r\nEnd Sub");
    await wait(400);
    const saveStruct = await api.command("save");
    await waitFor("T16b modal on Save with structural edit + Format-on-Save", hasBreakModal, { budgetMs: 5000 });
    check(
      "T16b Format-on-Save + structural edit refused cleanly with modal",
      !saveStruct.ran && (await api.state()).debugMode === "break",
    );
    await clickKeepDebugging();
    await waitFor("T16b modal closed", async () => !(await hasBreakModal()), { budgetMs: 4000 });
    await api.command("reset");
    await waitFor("T16 design mode", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
  } finally {
    await api.settings({
      codeStyleFormatOnSave: prevSettings?.codeStyle?.autoStyle?.formatOnSave ?? false,
    }).catch(() => {});
  }

  // =========================================================================
  // T17: Split-pane parity + background parityAll() + inSync() + quietWrites === 0
  // =========================================================================
  console.log("\n=== T17: Split-pane mirror + parityAll() + inSync() + quiet-settle ===");
  await enterBreakInTargetSub();
  await api.act("split");
  await wait(400);
  await setActiveModelText(BASE_A.replace("y = y + 100", "y = y + 555"));
  await wait(600);
  const splitSynced = await api.ask(`(() => {
    const eds = window.xlideBridge.workspace.editors?.() ?? [];
    const texts = eds.map((e) => e.getModel()?.getValue() ?? "");
    return {
      count: eds.length,
      hasModAEdit: texts.some((t) => t.includes("y = y + 555")),
      hasModB: texts.some((t) => t.includes("DeepCaller")),
    };
  })()`);
  check(
    "T17a split view holds live deferred Break Mode edit beside sibling module with ZERO popups",
    !(await hasBreakModal()) && splitSynced?.count >= 2 && splitSynced?.hasModAEdit === true && splitSynced?.hasModB === true,
    JSON.stringify(splitSynced),
  );
  await api.command("run");
  await waitFor("T17 run finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  await wait(800);
  const sync17 = await api.inSync();
  const parity17 = await api.parityAll();
  check("T17b inSync() agrees after Edit-and-Continue run", sync17.agreed === true, JSON.stringify(sync17));
  check("T17c parityAll() agrees across all open background panes", parity17.agreed === true, JSON.stringify(parity17.stale));

  // Quiet-settle check: ensure ZERO commit-rewrite ping-pong writes after settling
  const quietMark = (await api.log({ max: 1 })).next;
  await wait(2000);
  const quietWrites = ((await api.log({ since: quietMark, match: `write: ${MOD_A} took`, max: 20 })).lines ?? []).length;
  check("T17d quietWrites === 0 after settling (no commit-rewrite loop)", quietWrites === 0, `quietWrites=${quietWrites}`);
  await api.resetLayout().catch(() => {});

  // =========================================================================
  // T18: Closing dirty tab in Break Mode (Save blocked on structural; Save commits safe; Discard clears)
  // =========================================================================
  console.log("\n=== T18: Closing dirty tab in Break Mode ===");
  await enterBreakInTargetSub();
  // Establish saved baseline for MOD_A in Design Mode first, then enter break
  await api.command("reset");
  await waitFor("T18 pre-save design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
  await api.command("save");
  await wait(400);
  await enterBreakInTargetSub();

  // Stage a structural edit and attempt pane close with answer="save" -> must keep tab open and show modal
  await setActiveModelText(BASE_A + "\r\n\r\nPublic Sub CloseSaveStruct()\r\nEnd Sub");
  await wait(400);
  const closeBlocked = await api.pane("close", { module: MOD_A, project, answer: "save" });
  await waitFor("T18a modal on close+save structural edit", hasBreakModal, { budgetMs: 5000 });
  check(
    "T18a closing dirty tab with Save refused structural edit without losing work",
    !closeBlocked.closed && (await api.state()).debugMode === "break",
    JSON.stringify(closeBlocked),
  );
  await clickKeepDebugging();
  await waitFor("T18a modal closed", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // Replace with a safe edit and close with answer="save" -> commits Edit-and-Continue, saves, stays in Break Mode
  await setActiveModelText(BASE_A.replace("y = y + 100", "y = y + 188"));
  await wait(400);
  const closeSaved = await api.pane("close", { module: MOD_A, project, answer: "save" });
  await wait(400);
  const nat18 = (await api.readModule(MOD_A, project)).text ?? "";
  check(
    "T18b closing dirty tab with Save committed safe Edit-and-Continue edit while staying in Break Mode",
    closeSaved.closed === true && nat18.includes("y = y + 188") && (await api.state()).debugMode === "break",
    JSON.stringify(closeSaved),
  );

  // Reopen ModA, stage structural edit, close with answer="discard" -> clears deferred edit cleanly
  await api.pane("open", { module: MOD_A, project });
  await waitFor("ModA reopened for T18c", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
  await setActiveModelText(nat18 + "\r\n\r\nPublic Sub DiscardedStruct()\r\nEnd Sub");
  await wait(400);
  await api.pane("close", { module: MOD_A, project, answer: "discard" });
  await wait(400);
  // Now F5 must NOT be blocked by the discarded structural edit
  const cont18 = await api.command("run");
  check(
    "T18c discarding dirty tab cleared deferred structural edit so F5 continued cleanly",
    cont18.ran === true && !(await hasBreakModal()),
    cont18.detail,
  );
  await waitFor("T18 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });

  // =========================================================================
  // T19: Active caller call-site Layer-2 VBE7 rejection + multi-module IP-preserving rollback
  // =========================================================================
  console.log("\n=== T19: Active caller call-site Layer-2 VBE7 rejection + multi-module IP rollback ===");
  await enterBreakInTargetSub();
  // Stage an active-stop-line edit in ModA AND edit the active caller call-site line in ModB (`BreakTortureA.CallerSub`).
  // Statically both look like safe procedure-body statements; only VBE7's runtime stack frame refuses ModB line 14!
  await setActiveModelText(
    BASE_A.replace("    Stop\r\n    y = y + 100", "    'Stop\r\n    y = y + 700"),
  );
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB active for T19", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
  await setActiveModelText(
    BASE_B.replace("    BreakTortureA.CallerSub", "    If d > 0 Then BreakTortureA.CallerSub").replace(
      "    gOther = d",
      "    gOther = d + 90",
    ),
  );
  await wait(450);

  const runT19 = await api.command("run");
  await waitFor("T19 modal open after Layer-2 decline", hasBreakModal, { budgetMs: 6000 });
  const natA19 = (await api.readModule(MOD_A, project)).text ?? "";
  const natB19 = (await api.readModule(MOD_B, project)).text ?? "";
  check(
    "T19a Layer-2 decliner caught runtime call-site reset prompt with ZERO standing native dialogs",
    !runT19.ran && (await nativeDialogs()).length === 0 && (await api.state()).debugMode === "break",
  );
  check(
    "T19b ModA active-line edit was atomically rolled back to exact BASE_A when ModB failed",
    norm(natA19) === norm(BASE_A) && norm(natB19) === norm(BASE_B),
  );
  await clickKeepDebugging();
  await waitFor("T19 modal closed", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // Revert ONLY the active call-site edit in ModB (keeping `gOther = d + 90` in ModB AND `y = y + 700` in ModA!)
  await setActiveModelText(BASE_B.replace("    gOther = d", "    gOther = d + 90"));
  await wait(350);
  const contT19 = await api.command("run");
  check("T19c after reverting only active call-site edit, F5 committed ModA + ModB cleanly", contT19.ran === true && !(await hasBreakModal()));
  await waitFor("T19 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const resA19 = await evalImmediate("? BreakTortureA.gResult");
  const resB19 = await evalImmediate("? BreakTortureB.gOther");
  // If ModA's rollback had shifted VBE7's execution pointer past line 24, y+700 would have been skipped!
  check(
    "T19d rollback preserved VBE7 execution pointer on exact line 24 so y+700 executed",
    resA19.includes("y=1712|caller=1") && resB19.includes("92"),
    `gResult=${resA19}, gOther=${resB19}`,
  );

  // =========================================================================
  // T20: Newly added unsaved module (no _savedBaselines) tab closed & reopened while deferred in Break Mode
  // =========================================================================
  console.log("\n=== T20: Newly added unsaved module tab closed & reopened while deferred in Break Mode ===");
  const MOD_NEW = "BreakUnsavedNew";
  try {
    // Add MOD_NEW in Design Mode WITHOUT saving so it has NO _savedBaselines entry!
    await resetFixturesAndEnsureDesign();
    await api.component("add", { kind: "module", name: MOD_NEW, project });
    await api.pane("open", { module: MOD_B, project });
    await waitFor("ModB active for T20 launch", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 6000 });
    await api.caret(14, { module: MOD_B, project });
    await wait(200);
    await api.command("run");
    await waitFor("T20 in Break Mode", async () => (await api.state()).debugMode === "break", { budgetMs: 12000 });

    // Bonus check: attempting component("add") while paused in Break Mode must refuse cleanly without resetting!
    let addRefusedCleanly = false;
    try {
      await api.component("add", { kind: "module", name: "ShouldRefuseInBreak", project });
    } catch {
      addRefusedCleanly = true;
    }
    check(
      "T20a component add while paused refuses cleanly without resetting Break Mode",
      addRefusedCleanly && (await api.state()).debugMode === "break",
    );

    await api.pane("open", { module: MOD_NEW, project });
    await waitFor("MOD_NEW active", async () => (await api.state()).shownModule === MOD_NEW, { budgetMs: 6000 });
    const newModCode = [
      "Option Explicit",
      "",
      "Public Function UnsavedTabFn() As Long",
      "    Dim r As Long",
      "    r = 404",
      "    UnsavedTabFn = r",
      "End Function",
    ].join("\r\n");
    await setActiveModelText(newModCode);
    await wait(450);

    // Closing MOD_NEW without answer asks Save/Don't Save/Cancel (protecting deferred edits on newly added module!)
    const closeAttempt20 = await api.pane("close", { module: MOD_NEW, project });
    check(
      "T20b closing newly added dirty deferred module tab in Break Mode guards against silent loss with ZERO break-reset modals",
      !(await hasBreakModal()) && (closeAttempt20?.awaiting === "confirm" || closeAttempt20?.closed === true),
      JSON.stringify(closeAttempt20),
    );
    if (closeAttempt20?.awaiting === "confirm") {
      await api.act("answerCloseConfirm", { answer: "cancel" });
      await wait(200);
    }

    // Switch away to MOD_A and back to MOD_NEW while still in Break Mode -> must preserve full deferred text!
    await api.pane("open", { module: MOD_A, project });
    await waitFor("MOD_A shown in T20", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 6000 });
    await api.pane("open", { module: MOD_NEW, project });
    await waitFor("MOD_NEW reopened", async () => (await api.state()).shownModule === MOD_NEW, { budgetMs: 6000 });
    await wait(300);
    const restoredText = await activeModelText();
    check(
      "T20c switching back to unsaved module tab in Break Mode preserved all deferred lines without data loss",
      restoredText.includes("UnsavedTabFn") && restoredText.includes("404"),
      `len=${restoredText.length}`,
    );

    // Switch away to MOD_A again so MOD_NEW is a background deferred tab, then press Reset -> must flush to VBE!
    await api.pane("open", { module: MOD_A, project });
    await waitFor("MOD_A shown before T20 Reset", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 6000 });
    await wait(250);
    await api.command("reset");
    await waitFor("T20 reset to design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    await waitFor(
      "background deferred unsaved module flushed on Reset",
      async () => ((await api.readModule(MOD_NEW, project)).text ?? "").includes("UnsavedTabFn"),
      { budgetMs: 6000 },
    );
    const fn404 = await evalImmediate("? BreakUnsavedNew.UnsavedTabFn()");
    check("T20d background deferred unsaved module flushed on Reset and executes in VBA (404)", fn404.includes("404"), fn404);
  } finally {
    if ((await api.state()).debugMode !== "design") await api.command("reset").catch(() => {});
    await api.pane("close", { module: MOD_NEW, project, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: MOD_NEW, project }).catch(() => {});
  }

  // =========================================================================
  // T21: Cross-module live analyzer DeferredSourceOverlay survival across full Reanalyse() passes
  // =========================================================================
  console.log("\n=== T21: Cross-module DeferredSourceOverlay across full Reanalyse() ===");
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A + "\r\n\r\nPublic Function DeferredCrossFn(ByVal z As Long) As Long\r\n    DeferredCrossFn = z * 3\r\nEnd Function",
  );
  await wait(400);
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB active for T21", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
  await setActiveModelText(BASE_B.replace("    gOther = d", "    gOther = BreakTortureA.DeferredCrossFn(d)"));
  await wait(400);

  // Provoke a full Reanalyse() pass by toggling an analysis rule override and restoring it!
  await api.analysis({ rule: "unused-variable", severity: "hint" });
  await wait(900);
  await api.analysis({ rule: "unused-variable", severity: "default" });
  await wait(900);

  const engA21 = (await api.engineSource(MOD_A, { text: true }))?.engineText ?? "";
  check("T21a full Reanalyse() preserved background deferred module in analyzer engine", engA21.includes("DeferredCrossFn"));
  const def21 = await api.act("definition", { word: "DeferredCrossFn" });
  check(
    "T21b cross-module Go To Definition resolves brand-new deferred function across tabs while paused",
    def21?.did === true && JSON.stringify(def21?.data ?? []).includes(MOD_A),
    JSON.stringify(def21),
  );
  await api.command("reset");
  await waitFor("T21 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T22: Project Search & Replace on shifted deferred Break Mode buffer (no clobber / no line drift)
  // =========================================================================
  console.log("\n=== T22: Project Search & Replace on shifted deferred Break Mode buffer ===");
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace("    y = x + 1", "    ' pre1\r\n    ' pre2\r\n    ' pre3\r\n    ' pre4\r\n    ' pre5\r\n    y = x + 1") +
      "\r\n\r\nPublic Sub KeepMeDuringReplace()\r\nEnd Sub",
  );
  await wait(600);
  await api.act("search", {
    query: "y + 100",
    replacement: "y + 650",
    scope: "module",
    run: "replaceAll",
  });
  await waitFor(
    "Replace updated shifted deferred buffer",
    async () => (await activeModelText()).includes("y = y + 650"),
    { budgetMs: 6000 },
  );
  await api.act("search", { close: 1 }).catch(() => {});
  const textAfterReplace = await activeModelText();
  check(
    "T22a Replace updated shifted line AND preserved +5 header edits and structural Sub with ZERO popups",
    !(await hasBreakModal()) &&
      textAfterReplace.includes("y = y + 650") &&
      textAfterReplace.includes("' pre5") &&
      textAfterReplace.includes("KeepMeDuringReplace"),
  );
  await api.command("reset");
  await waitFor("T22 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T23: Inline rule suppression on shifted deferred Break Mode module (no clobber)
  // =========================================================================
  console.log("\n=== T23: Inline rule suppression on shifted deferred Break Mode module ===");
  await enterBreakInTargetSub();
  const shiftedWithStruct =
    BASE_A.replace("    y = x + 1", "    ' sup1\r\n    ' sup2\r\n    ' sup3\r\n    y = x + 1") +
    "\r\n\r\nPublic Sub KeepMeDuringSuppress()\r\nEnd Sub";
  await setActiveModelText(shiftedWithStruct);
  await wait(500);
  // Suppress a rule on shifted line 28 (`y = y + 100`)
  await api.analysis({ module: MOD_A, line: 28, code: "magic-number", project: projectName });
  await waitFor(
    "inline suppression staged into deferred buffer",
    async () => (await activeModelText()).includes("@xlide-analysis-disable-next-line magic-number"),
    { budgetMs: 6000 },
  );
  const text23 = await activeModelText();
  check(
    "T23a inline rule suppression staged cleanly into shifted deferred buffer without losing structural edits",
    !(await hasBreakModal()) &&
      text23.includes("@xlide-analysis-disable-next-line magic-number") &&
      text23.includes("' sup3") &&
      text23.includes("KeepMeDuringSuppress"),
  );
  await api.command("reset");
  await waitFor("T23 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T24: Rename Symbol (F2) local safe vs multi-module structural atomic guard + Component Rename guard
  // =========================================================================
  console.log("\n=== T24: Rename Symbol (F2) & Component Rename guards in Break Mode ===");
  await enterBreakInTargetSub();
  await wait(400);
  // 1) Multi-module signature rename (`TargetSub` -> `TargetSubRenamed`) must refuse atomically without half-renaming ModB/CallerSub!
  await api.act("rename", { word: "TargetSub", newName: "TargetSubRenamed" });
  await wait(700);
  const natA24 = (await api.readModule(MOD_A, project)).text ?? "";
  const natB24 = (await api.readModule(MOD_B, project)).text ?? "";
  check(
    "T24a cross-module procedure Rename in Break Mode refused atomically with ZERO half-renamed call-sites",
    !natA24.includes("TargetSubRenamed") && !natB24.includes("TargetSubRenamed") && (await api.state()).debugMode === "break",
  );

  // 2) Component rename in Break Mode must refuse cleanly without resetting!
  const modRen = await api.act("renameModule", { module: MOD_A, newName: "BreakTortureARenamed", project: projectName });
  check(
    "T24b component rename in Break Mode refused cleanly without resetting debugger",
    modRen?.did === false && (await api.state()).debugMode === "break",
    JSON.stringify(modRen),
  );
  await api.command("reset");
  await waitFor("T24 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T25: Line continuations (` _`), colon/labeled declarations & blocks, and creative safe VBA constructs
  // =========================================================================
  console.log("\n=== T25: Line continuations, colon blocks, and For Each / Arrays / New Collection / GoSub / Resume ===");
  await enterBreakInTargetSub();
  // 1) Line-continued expression (`y = y + _ \r\n 100`) -> deferred quietly, gated cleanly on F5 with ZERO native dialog!
  await setActiveModelText(BASE_A.replace("    y = y + 100", "    y = y + _\r\n        100"));
  await wait(500);
  check("T25a ZERO popup typing line-continued expression in Break Mode", !(await hasBreakModal()));
  const runCont = await api.command("run");
  await waitFor("T25a modal on line-continued expression", hasBreakModal, { budgetMs: 5000 });
  check(
    "T25b line-continued expression gated statically by BreakModeEditPlan with ZERO native dialogs",
    !runCont.ran && (await nativeDialogs()).length === 0,
  );
  await clickKeepDebugging();
  await waitFor("T25b modal closed", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // 2) Colon-prefixed With (`y = y: With ActiveSheet`) -> gated statically too!
  await setActiveModelText(
    BASE_A.replace("    y = y + 100", "    y = y: With ActiveSheet\r\n        Debug.Print .Name\r\n    End With"),
  );
  await wait(400);
  const runColonWith = await api.command("run");
  await waitFor("T25c modal on colon With", hasBreakModal, { budgetMs: 5000 });
  check("T25c colon-prefixed With gated statically with ZERO native dialogs", !runColonWith.ran && (await nativeDialogs()).length === 0);
  await clickKeepDebugging();
  await waitFor("T25c modal closed", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // 3) Creative SAFE VBA constructs (For Each, fixed array, dynamic ReDim, New Collection, String*4, Static, GoSub/Return, On Error/Resume, colon new Dim)
  const creativeSafe = BASE_A.replace("    Stop", "    'Stop").replace(
    "    y = y + 100",
    [
      "    Dim v As Variant",
      "    Dim fixArr(1 To 2) As Long",
      "    Dim dynArr() As Long",
      "    Dim bag As New Collection",
      "    Dim pad As String * 4",
      "    Static st As Long",
      "    fixArr(1) = 3: fixArr(2) = 4",
      "    ReDim dynArr(1 To 1): dynArr(1) = 5",
      "    bag.Add 6",
      '    pad = "abcd"',
      "    st = 7",
      "    For Each v In Array(fixArr(1), fixArr(2), dynArr(1))",
      "        y = y + CLng(v)",
      "    Next v",
      "    y = y + bag(1) + Len(pad) + st",
      "    y = y: Dim inlineZ As Long: inlineZ = 8: y = y + inlineZ",
      "    GoSub AddNine",
      "    GoTo AfterGosub",
      "AddNine:",
      "    y = y + 9",
      "    Return",
      "AfterGosub:",
      "    On Error GoTo RecoverHere",
      "    Err.Raise 5",
      "RecoverHere:",
      "    y = y + 10",
      "    Resume DoneRecover",
      "DoneRecover:",
      "    On Error GoTo 0",
    ].join("\r\n"),
  );
  await setActiveModelText(creativeSafe);
  await wait(500);
  const runCreative = await api.command("run");
  check(
    "T25d For Each + fixed/dynamic arrays + New Collection + Static + GoSub + On Error Resume committed via Edit-and-Continue",
    runCreative.ran === true && !(await hasBreakModal()),
    runCreative.detail,
  );
  await waitFor("T25d finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res25 = await evalImmediate("? BreakTortureA.gResult");
  // y started 12; + (3+4+5=12) + 6 + 4 + 7 + 8 + 9 + 10 = 68; > 50 -> + 1000 = 1068!
  check("T25e creative Edit-and-Continue constructs computed exact expected value (1068)", res25.includes("y=1068|caller=1"), res25);

  // =========================================================================
  // T26: Recursive 4-frame call stack + active Class instance Property Let Edit-and-Continue
  // =========================================================================
  console.log("\n=== T26: Recursive 4-frame stack + active Class Property Let Edit-and-Continue ===");
  const MOD_CLS = "BreakTortureCls";
  try {
    await resetFixturesAndEnsureDesign();
    await api.component("add", { kind: "class", name: MOD_CLS, project });
    await api.writeModule(
      MOD_CLS,
      [
        "Option Explicit",
        "Private mScore As Long",
        "Public Property Let Score(ByVal v As Long)",
        "    Stop",
        "    mScore = v + 1",
        "End Property",
        "Public Property Get Score() As Long",
        "    Score = mScore",
        "End Property",
      ].join("\r\n"),
      project,
    );
    const recModA = [
      "Option Explicit",
      "Public gResult As String",
      "Public Function RecSum(ByVal n As Long) As Long",
      "    If n <= 1 Then",
      "        Dim c As New BreakTortureCls",
      "        c.Score = 50",
      "        RecSum = c.Score",
      "    Else",
      "        RecSum = n + RecSum(n - 1)",
      "    End If",
      "End Function",
      "Public Sub LaunchRec()",
      '    gResult = "rec=" & RecSum(4)',
      "End Sub",
    ].join("\r\n");
    await api.writeModule(MOD_A, recModA, project);
    await api.pane("open", { module: MOD_A, project });
    await waitFor("ModA open for T26", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 6000 });
    await api.caret(13, { module: MOD_A, project });
    await wait(200);
    await api.command("run");
    await waitFor(
      "paused inside BreakTortureCls.Score with 4 recursive RecSum frames live on stack",
      async () => {
        const s = await api.state();
        return s.debugMode === "break" && s.shownModule === MOD_CLS;
      },
      { budgetMs: 12000 },
    );
    // Edit active Class Property Let body (`mScore = v + 200`) AND RecSum base return (`RecSum = c.Score + 10`)
    await setActiveModelText(
      [
        "Option Explicit",
        "Private mScore As Long",
        "Public Property Let Score(ByVal v As Long)",
        "    'Stop",
        "    mScore = v + 200",
        "End Property",
        "Public Property Get Score() As Long",
        "    Score = mScore",
        "End Property",
      ].join("\r\n"),
    );
    await api.pane("open", { module: MOD_A, project });
    await waitFor("ModA active in T26", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
    await setActiveModelText(recModA.replace("        RecSum = c.Score", "        RecSum = c.Score + 10"));
    await wait(450);
    const cont26 = await api.command("run");
    check("T26a F5 committed active Class + 4-frame recursive function edits without Reset", cont26.ran === true && !(await hasBreakModal()));
    await waitFor("T26 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
    const res26 = await evalImmediate("? BreakTortureA.gResult");
    // c.Score = 250, RecSum(1) = 260, +2 +3 +4 = 269
    check("T26b active Class + recursive stack frames computed exact result (rec=269)", res26.includes("rec=269"), res26);
  } finally {
    await api.pane("close", { module: MOD_CLS, project, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: MOD_CLS, project }).catch(() => {});
  }

  // =========================================================================
  // T27: SetNextStatement (Ctrl+F9) & RunToCursor (Ctrl+F8) on shifted deferred Break Mode lines
  // =========================================================================
  console.log("\n=== T27: SetNextStatement & RunToCursor on shifted deferred Break Mode lines ===");
  const stopT27 = await enterBreakInTargetSub();
  // Insert 3 lines above Stop AND insert `y = y + 77` below `y = y + 100`
  await setActiveModelText(
    BASE_A
      .replace("    y = x + 1", "    ' sns1\r\n    ' sns2\r\n    ' sns3\r\n    y = x + 1")
      .replace("    y = y + 100", "    y = y + 100\r\n    y = y + 77"),
  );
  await wait(450);
  // Shifted Stop is line 27 (`stopT27 + 3`); `y = y + 100` is line 28; `y = y + 77` is line 29!
  // Put caret on line 29 (`y = y + 77`) and SetNextStatement -> must commit edits AND skip `y = y + 100`!
  const targetSnsLine = stopT27 + 5; // line 29
  await api.caret(targetSnsLine, { module: MOD_A, project });
  await waitFor("caret on targetSnsLine", async () => (await api.state()).caretLine === targetSnsLine, { budgetMs: 5000 });
  const sns27 = await api.command("setNextStatement");
  await waitFor("yellow arrow moved to targetSnsLine", async () => (await currentYellowLine()) === targetSnsLine, {
    budgetMs: 6000,
  });
  check("T27a SetNextStatement committed deferred edits and jumped to exact shifted line", sns27.ran === true && (await currentYellowLine()) === targetSnsLine);

  // Now put caret on `gResult = "y=" & y` (shifted line 33) and RunToCursor -> runs `y = y + 77` + `If y > 50` and stops at 33!
  const rtcLine = stopT27 + 9; // line 33: `gResult = "y=" & y`
  await api.caret(rtcLine, { module: MOD_A, project });
  await waitFor("caret on rtcLine", async () => (await api.state()).caretLine === rtcLine, { budgetMs: 5000 });
  const rtc27 = await api.command("runToCursor");
  await waitFor("RunToCursor stopped at shifted line 33", async () => (await currentYellowLine()) === rtcLine, {
    budgetMs: 8000,
  });
  check("T27b RunToCursor stopped on exact shifted target line", rtc27.ran === true && (await currentYellowLine()) === rtcLine);
  await api.command("run");
  await waitFor("T27 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res27 = await evalImmediate("? BreakTortureA.gResult");
  // y=12, skipped +100, ran +77 -> 89 (>50 -> +1000 = 1089)
  check("T27c SetNextStatement + RunToCursor executed exact skipped/shifted path (y=1089)", res27.includes("y=1089|caller=1"), res27);

  // =========================================================================
  // T28: Editing ON an already-breakpointed line while paused in Break Mode preserves shifted breakpoint
  // =========================================================================
  console.log("\n=== T28: Editing ON a breakpointed line while paused preserves shifted breakpoint ===");
  await resetFixturesAndEnsureDesign();
  // Set breakpoint on line 25 (`y = y + 100`) in Design Mode BEFORE running, and wait for its
  // background native toggle + selection restore to finish before positioning ModB's caret!
  await api.pane("open", { module: MOD_A, project });
  await waitFor("ModA open for T28 bp", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
  await api.breakpoint(MOD_A, 25, { project: projectName, state: "on" });
  await waitFor(
    "T28 breakpoint recorded at ModA:25",
    async () =>
      (await api.breakpointsIn(projectName)).some((b) => b.module === MOD_A && (b.lines ?? []).includes(25)),
    { budgetMs: 5000 },
  );
  await wait(350);
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB open for T28", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
  await api.caret(14, { module: MOD_B, project });
  await waitFor(
    "T28 caret settled at ModB:14",
    async () => {
      const s = await api.state();
      return s.shownModule === MOD_B && s.caretLine === 14;
    },
    { budgetMs: 5000 },
  );
  let run28 = await api.command("run");
  if (!run28.ran) {
    await api.caret(14, { module: MOD_B, project });
    await wait(250);
    run28 = await api.command("run");
  }
  await waitFor(
    "T28 stopped on Stop line 24",
    async () => (await api.state()).debugMode === "break" && (await currentYellowLine()) === 24,
    { budgetMs: 12000 },
  );
  // Insert 2 lines above Stop AND edit the breakpointed line 25 (`y = y + 100` -> `y = y + 321`, now at line 27!)
  await setActiveModelText(
    BASE_A
      .replace("    y = x + 1", "    ' bp_s1\r\n    ' bp_s2\r\n    y = x + 1")
      .replace("    y = y + 100", "    y = y + 321"),
  );
  await wait(450);
  // Press F5 -> must re-arm the breakpoint on shifted line 27 BEFORE continuing, so execution STOPS at line 27!
  await api.command("run");
  await waitFor(
    "F5 stopped on re-armed shifted breakpoint at line 27",
    async () => (await api.state()).debugMode === "break" && (await currentYellowLine()) === 27,
    { budgetMs: 10000 },
  );
  check("T28a editing breakpointed line in Break Mode re-armed breakpoint at shifted line 27 and stopped on it", (await currentYellowLine()) === 27);
  await api.command("run");
  await waitFor("T28 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res28 = await evalImmediate("? BreakTortureA.gResult");
  const bps28 = (await api.breakpointsIn(projectName))
    .filter((b) => b.module === MOD_A)
    .flatMap((b) => b.lines ?? []);
  check(
    "T28b edited breakpointed line executed (y=1333) and breakpoint remained recorded at line 27",
    res28.includes("y=1333|caller=1") && bps28.includes(27),
    `res=${res28}, bps=${JSON.stringify(bps28)}`,
  );
  await api.breakpoint(MOD_A, 27, { project: projectName, state: "off" }).catch(() => {});

  // =========================================================================
  // T29: WebView2 page reload (api.reload()) & external Native VBE edit round-trip while paused
  // =========================================================================
  console.log("\n=== T29: WebView2 reload & external Native VBE edit round-trip while paused ===");
  const stopT29 = await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace("    y = x + 1", "    ' reload1\r\n    ' reload2\r\n    y = x + 1") +
      "\r\n\r\nPublic Sub SurviveReloadSub()\r\nEnd Sub",
  );
  await wait(450);
  await api.reload({ waitMs: 20000 });
  await waitFor("ModA shown after reload", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 10000 });
  await wait(500);
  const textAfterReload = await activeModelText();
  check(
    "T29a full WebView2 reload mid-break preserved deferred structural edits and Break Mode",
    (await api.state()).debugMode === "break" &&
      !(await hasBreakModal()) &&
      textAfterReload.includes("SurviveReloadSub") &&
      (await currentYellowLine()) === stopT29 + 2,
    `line=${await currentYellowLine()}`,
  );

  // Revert back to BASE_A -> verify NoChange F5 works after structural edit was reverted!
  await setActiveModelText(BASE_A);
  await wait(350);
  // Switch to Native VBE, simulate external native edit (+2 lines above Stop via writeModule), return to XLIDE, then add +3 deferred lines!
  await api.frame("native");
  await wait(300);
  await api.writeModule(
    MOD_A,
    BASE_A.replace("    y = x + 1", "    ' ext_nat1\r\n    ' ext_nat2\r\n    y = x + 1"),
    project,
  );
  await api.frame("xlide");
  await waitFor("returned from Native VBE in T29", async () => !(await api.state()).nativeVbeMode, { budgetMs: 6000 });
  await wait(500);
  const syncedFromNative = await activeModelText();
  await setActiveModelText(
    syncedFromNative.replace("    y = x + 1", "    ' xl_def1\r\n    ' xl_def2\r\n    ' xl_def3\r\n    y = x + 1"),
  );
  const lineAfterBoth = await waitFor(
    "yellow arrow at stopT29 + 5 (2 native + 3 deferred)",
    async () => ((await currentYellowLine()) === stopT29 + 5 ? stopT29 + 5 : null),
    { budgetMs: 5000 },
  ).catch(() => currentYellowLine());
  check(
    "T29b _breakNativeBaselines refreshed across Native VBE round-trip (2 native + 3 deferred = +5)",
    syncedFromNative.includes("' ext_nat2") && lineAfterBoth === stopT29 + 5,
    `line=${lineAfterBoth}`,
  );
  await api.command("run");
  await waitFor("T29 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });

  // =========================================================================
  // T30: Smart Enter (`press` Enter) + type structural edit then Undo back to baseline -> NoChange F5
  // =========================================================================
  console.log("\n=== T30: Smart Enter in Break Mode + Undo structural edit back to baseline ===");
  await enterBreakInTargetSub();
  // Move caret to end of `y = y + 100` (line 25), press Enter, type `If y > 0 Then`, press Enter (Smart Enter inserts End If!)
  await api.caret(25, { module: MOD_A, project, column: 18 });
  await waitFor("caret at line 25", async () => (await api.state()).caretLine === 25, { budgetMs: 5000 });
  await api.act("press", { key: "Enter" });
  await api.act("insert", { text: "If y > 0 Then" });
  await api.act("press", { key: "Enter" });
  await api.act("insert", { text: "y = y + 33" });
  await wait(500);
  const smartText = await activeModelText();
  check(
    "T30a Smart Enter auto-completed End If while paused with ZERO popups",
    !(await hasBreakModal()) && (smartText.match(/End If/g) ?? []).length >= 3,
  );
  await api.command("run");
  await waitFor("T30a finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res30 = await evalImmediate("? BreakTortureA.gResult");
  check("T30b Smart Enter block executed via Edit-and-Continue (y=1145)", res30.includes("y=1145|caller=1"), res30);

  // Now enter Break Mode, type a structural Sub, Undo it completely back to baseline, and press F5 -> ZERO modal!
  await enterBreakInTargetSub();
  const baseSnap30 = await activeModelText();
  await api.caret(35, { module: MOD_A, project, column: 8 });
  await waitFor("caret at line 35", async () => (await api.state()).caretLine === 35, { budgetMs: 5000 });
  await api.act("insert", { text: "\r\nPublic Sub UndoMeSub()\r\nEnd Sub" });
  await wait(450);
  for (let u = 0; u < 12 && norm(await activeModelText()) !== norm(baseSnap30); u++) {
    await api.act("undo");
    await wait(60);
  }
  if (norm(await activeModelText()) !== norm(baseSnap30)) {
    await setActiveModelText(baseSnap30);
  }
  await wait(300);
  const cont30c = await api.command("run");
  check(
    "T30c Undoing structural edit back to baseline classifies as NoChange and runs with ZERO modal",
    cont30c.ran === true && !(await hasBreakModal()),
  );
  await waitFor("T30c finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });

  // =========================================================================
  // T31: Non-ANSI Unicode comment + interleaved Locals / Watches / Problems / Step / Save chaos storm
  // =========================================================================
  console.log("\n=== T31: Non-ANSI Unicode comment + interleaved Locals/Watches/Problems/Step chaos storm ===");
  await enterBreakInTargetSub();
  // Include Unicode characters that system ANSI codepage converts (`α β 🚀`) alongside real statement edits
  await setActiveModelText(
    BASE_A.replace("    y = y + 100", "    ' unicode chaos: α β 🚀\r\n    y = y + 175"),
  );
  // Fire concurrent-style interleaved inspection & stepping requests while holding deferred edits
  const [loc31, wat31, prob31] = await Promise.all([api.locals(), api.watches(), api.problems(MOD_A)]);
  check(
    "T31a interleaved Locals/Watches/Problems queries succeeded during deferred Unicode edit with ZERO popups",
    !(await hasBreakModal()) && Array.isArray(loc31?.locals ?? loc31?.rows ?? []) && prob31 !== null,
  );
  await api.command("stepOver");
  await wait(350);
  await api.command("save");
  await wait(350);
  const cont31 = await api.command("run");
  await waitFor("T31 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res31 = await evalImmediate("? BreakTortureA.gResult");
  check(
    "T31b Unicode comment + Step + Save + Continue storm finished cleanly in Design Mode (y=1187)",
    cont31.ran === true && !(await hasBreakModal()) && res31.includes("y=1187|caller=1"),
    res31,
  );

  // =========================================================================
  // T32: Folder Sync export plan & SCM diff reflect live deferred Break Mode edits
  // =========================================================================
  console.log("\n=== T32: Folder Sync export plan reflects live deferred Break Mode edits ===");
  const { mkdtemp, rm } = await import("node:fs/promises");
  const { tmpdir } = await import("node:os");
  const { join: pathJoin } = await import("node:path");
  const syncTmp = await mkdtemp(pathJoin(tmpdir(), "xlide-607-sync-"));
  try {
    await resetFixturesAndEnsureDesign();
    // Export baseline in Design Mode first
    await api.syncApply("export", { project: projectName, folder: syncTmp, mode: "trueUp", select: "all" });
    const cleanPlan = await api.syncPlan("export", { project: projectName, folder: syncTmp, mode: "trueUp" });
    const cleanChanged = (cleanPlan.items ?? []).filter((i) => i.status !== "unchanged");
    check("T32a Folder Sync baseline export is clean in Design Mode", cleanChanged.length === 0, `changed=${cleanChanged.length}`);

    // Enter Break Mode and type deferred structural + statement edits in ModA (NOT written to native VBE!)
    await enterBreakInTargetSub();
    await setActiveModelText(BASE_A + "\r\n\r\nPublic Sub DeferredExportSub()\r\n    Debug.Print 909\r\nEnd Sub");
    await wait(450);

    const breakPlan = await api.syncPlan("export", { project: projectName, folder: syncTmp, mode: "trueUp" });
    const modAItem = (breakPlan.items ?? []).find((i) => i.module === MOD_A || (i.file ?? "").includes(MOD_A));
    check(
      "T32b Folder Sync export plan sees deferred Break Mode edit instead of stale native CodeModule",
      modAItem !== undefined && modAItem.status !== "unchanged" && JSON.stringify(modAItem).includes("DeferredExportSub"),
      `status=${modAItem?.status}`,
    );
    await api.command("reset");
    await waitFor("T32 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
  } finally {
    await api.scm({ action: "forget", project: projectName }).catch(() => {});
    await rm(syncTmp, { recursive: true, force: true }).catch(() => {});
  }

  // =========================================================================
  // T33: Single-module F2 Rename of local variable (`Dim y` -> `Dim accumY`) stages into deferred buffer
  // =========================================================================
  console.log("\n=== T33: Single-module F2 local variable Rename stages into deferred Break Mode buffer ===");
  await enterBreakInTargetSub();
  await wait(350);
  // Renaming `y` modifies `Dim y As Long` -> `Dim accumY As Long` (single-module RequiresReset -> stages into deferred buffer!)
  const localRen = await api.act("rename", { word: "y", newName: "accumY" });
  await waitFor(
    "local rename staged into deferred editor buffer",
    async () => (await activeModelText()).includes("Dim accumY As Long"),
    { budgetMs: 6000 },
  );
  const text33 = await activeModelText();
  const nat33BeforeReset = (await api.readModule(MOD_A, project)).text ?? "";
  check(
    "T33a F2 local variable Rename staged into deferred buffer with ZERO popup while native VBE stayed paused",
    localRen?.did === true &&
      !(await hasBreakModal()) &&
      (await api.state()).debugMode === "break" &&
      text33.includes("Dim accumY As Long") &&
      text33.includes("accumY = accumY + 100") &&
      !nat33BeforeReset.includes("accumY"),
    JSON.stringify(localRen),
  );
  await api.command("reset");
  await waitFor(
    "T33 Reset flushed deferred local variable Rename to native VBE",
    async () =>
      (await api.state()).debugMode === "design" &&
      ((await api.readModule(MOD_A, project)).text ?? "").includes("Dim accumY As Long"),
    { budgetMs: 8000 },
  );
  await assertFullParity("T33b 4-way parity after Reset flushed deferred F2 Rename", MOD_A);

  // =========================================================================
  // T34: UserForm code-behind deferred editing in Break Mode + 24-step deterministic chaos fuzz loop
  // =========================================================================
  console.log("\n=== T34: UserForm code-behind deferred editing + 24-step Break Mode chaos fuzz loop ===");
  const MOD_FRM = "BreakTortureFrm";
  try {
    await resetFixturesAndEnsureDesign();
    await api.component("add", { kind: "userform", name: MOD_FRM, project });
    await api.writeModule(
      MOD_FRM,
      [
        "Option Explicit",
        "Public Function ComputeFormVal(ByVal n As Long) As Long",
        "    Stop",
        "    ComputeFormVal = n + 10",
        "End Function",
      ].join("\r\n"),
      project,
    );
    await api.writeModule(
      MOD_A,
      BASE_A.replace("    Stop", `    Dim f As New ${MOD_FRM}\r\n    y = y + f.ComputeFormVal(5)`),
      project,
    );
    await api.pane("open", { module: MOD_B, project });
    await waitFor("ModB open for T34", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
    await api.caret(14, { module: MOD_B, project });
    await wait(200);
    await api.command("run");
    await waitFor(
      "paused inside UserForm code-behind BreakTortureFrm.ComputeFormVal",
      async () => {
        const s = await api.state();
        return s.debugMode === "break" && s.shownModule === MOD_FRM;
      },
      { budgetMs: 12000 },
    );

    // Edit UserForm code-behind while paused inside live UserForm instance!
    await setActiveModelText(
      [
        "Option Explicit",
        "Public Function ComputeFormVal(ByVal n As Long) As Long",
        "    'Stop",
        "    ComputeFormVal = n + 80",
        "End Function",
      ].join("\r\n"),
    );

    // Deterministic 24-step chaos fuzz across tabs, typing, undo/redo, locals, watches, and problems while paused!
    let sawUnexpectedModalInFuzz = false;
    const fuzzTabs = [MOD_A, MOD_B, MOD_FRM, "Helper"];
    for (let step = 0; step < 24; step++) {
      const targetMod = fuzzTabs[step % fuzzTabs.length];
      await api.pane("open", { module: targetMod, project });
      await waitFor(`fuzz tab ${targetMod}`, async () => (await api.state()).shownModule === targetMod, { budgetMs: 5000 });
      if (targetMod === MOD_A) {
        await typeCharAtEndOfLine(1, `'`);
        await api.act("undo");
      } else if (targetMod === MOD_B && step % 8 === 1) {
        const curB = await activeModelText();
        await setActiveModelText(curB.replace(/gOther = d(?:\s*\+\s*\d+)?/, `gOther = d + ${step}`));
      } else if (step % 4 === 2) {
        await Promise.all([api.locals(), api.watches()]);
      } else if (step % 4 === 3) {
        await api.problems(targetMod);
      }
      if (await hasBreakModal()) sawUnexpectedModalInFuzz = true;
      if ((await nativeDialogs()).length > 0) sawUnexpectedModalInFuzz = true;
    }
    check(
      "T34a ZERO popups or native dialogs across UserForm code-behind edit + 24-step multi-tab chaos fuzz",
      !sawUnexpectedModalInFuzz && (await api.state()).debugMode === "break",
    );

    const cont34 = await api.command("run");
    check("T34b F5 committed UserForm code-behind + fuzzed standard module edits cleanly", cont34.ran === true && !(await hasBreakModal()));
    await waitFor("T34 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
    const res34 = await evalImmediate("? BreakTortureA.gResult");
    // y = 12 + (5 + 80 = 85) + 100 = 197 (>50 -> +1000 = 1197)
    check("T34c UserForm code-behind Edit-and-Continue computed exact result (y=1197)", res34.includes("y=1197|caller=1"), res34);
  } finally {
    if ((await api.state()).debugMode !== "design") await api.command("reset").catch(() => {});
    await api.pane("close", { module: MOD_FRM, project, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: MOD_FRM, project }).catch(() => {});
  }

  // =========================================================================
  // T35: Clean saved workbook (Workbook.Saved == true) tab dirty dot + Ctrl+Z Undo-back-to-clean while paused
  // =========================================================================
  console.log("\n=== T35: Saved workbook tab dirty dot & Undo-back-to-clean while deferred in Break Mode ===");
  await resetFixturesAndEnsureDesign();
  await api.command("save");
  await waitFor("ModA tab clean after save", async () => (await tabDirtyState(MOD_A)) === false, { budgetMs: 6000 });
  const stopT35 = await enterBreakInTargetSub();
  check("T35a saved workbook enters Break Mode with clean tab (dirty=false)", (await tabDirtyState(MOD_A)) === false);

  // Type a deferred edit above Stop while Workbook.Saved in Excel is still true!
  await typeCharAtEndOfLine(1, "\r\n' dirty dot while Workbook.Saved == true");
  const dirtyWhileSaved = await waitFor(
    "ModA tab dirty dot lights up immediately during Break Mode even while Workbook.Saved == true",
    async () => ((await tabDirtyState(MOD_A)) === true ? true : null),
    { budgetMs: 5000 },
  ).catch(() => false);
  check(
    "T35b deferred Break Mode edit lights up tab dirty dot even while Excel Workbook.Saved is still true",
    dirtyWhileSaved === true && (await currentYellowLine()) === stopT35 + 1,
    `dirty=${await tabDirtyState(MOD_A)}, yellow=${await currentYellowLine()}`,
  );

  // Undo all the way back to exact native baseline while STILL in Break Mode!
  for (let u = 0; u < 6 && norm(await activeModelText()) !== norm(BASE_A); u++) {
    await api.act("undo");
    await wait(60);
  }
  const cleanAfterUndo = await waitFor(
    "ModA tab dirty dot clears and yellow line unshifts immediately on Undo back to baseline",
    async () => ((await tabDirtyState(MOD_A)) === false && (await currentYellowLine()) === stopT35 ? true : null),
    { budgetMs: 5000 },
  ).catch(() => false);
  check(
    "T35c Undo back to native baseline clears tab dirty dot and unshifts yellow stop marker immediately",
    cleanAfterUndo === true,
    `dirty=${await tabDirtyState(MOD_A)}, yellow=${await currentYellowLine()}`,
  );
  await api.command("reset");
  await waitFor("T35 back in design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T36: Closing the ONLY (last) open tab with deferred Break Mode edits -> empty workspace -> reopen + Reset
  // =========================================================================
  console.log("\n=== T36: Closing the LAST open tab while holding deferred Break Mode edits ===");
  const MOD_ONLY = "BreakLastTabMod";
  try {
    await resetFixturesAndEnsureDesign();
    // Save existing fixtures first, then add an unsaved module (no _savedBaselines) so closing needs no prompt
    await api.command("save");
    await wait(250);
    await api.component("add", { kind: 1, name: MOD_ONLY, project });
    await api.writeModule(
      MOD_ONLY,
      ["Option Explicit", "Public Sub OnlyPause()", "    Dim q As Long", "    q = 1", "    Stop", "    q = q + 1", "End Sub"].join(
        "\r\n",
      ),
      project,
    );
    await api.pane("open", { module: MOD_ONLY, project });
    await waitFor("MOD_ONLY shown", async () => (await api.state()).shownModule === MOD_ONLY, { budgetMs: 5000 });
    // Close every OTHER open native pane across ALL open projects (including PERSONAL.XLSB if open)
    // so MOD_ONLY is genuinely the SOLE open tab in the workspace!
    for (const projRow of (await api.projects()).projects ?? []) {
      const pid = projRow.projectId ?? projRow.project;
      const comps = ((await api.project(pid).catch(() => null))?.components ?? []).filter(
        (c) => c.hasPane && !(c.name.toLowerCase() === MOD_ONLY.toLowerCase() && pid === project),
      );
      for (const comp of comps) {
        await api.pane("close", { module: comp.name, project: pid, answer: "discard" }).catch(() => {});
      }
    }
    const snapAlone36 = await api.ui();
    for (const t of (snapAlone36?.workspace?.groups ?? []).flatMap((g) => g.tabs ?? [])) {
      if (t.module && t.module.toLowerCase() !== MOD_ONLY.toLowerCase()) {
        await api.pane("close", { module: t.module, project: t.project ?? project, answer: "discard" }).catch(() => {});
      }
    }
    await api.caret(4, { module: MOD_ONLY, project });
    await wait(200);
    await api.command("run");
    await waitFor("paused in MOD_ONLY", async () => (await api.state()).debugMode === "break", { budgetMs: 10000 });

    // 1) Stage a structural deferred edit on the sole open tab: bare close asks Save/Don't Save/Cancel,
    //    and Save gates cleanly via Reset modal instead of losing the edit!
    const structuralOnly = [
      "Option Explicit",
      "Public Sub OnlyPause()",
      "    Dim q As Long",
      "    q = 999",
      "    Stop",
      "    q = q + 500",
      "End Sub",
      "",
      "Public Sub SurvivedEmptyWorkspace()",
      "End Sub",
    ].join("\r\n");
    await setActiveModelText(structuralOnly);
    await wait(350);
    const askOnly = await api.pane("close", { module: MOD_ONLY, project });
    check(
      "T36a clicking X on sole dirty deferred tab prompts Save/Don't Save/Cancel",
      askOnly.awaiting === "confirm",
      JSON.stringify(askOnly),
    );
    await api.act("answerCloseConfirm", { answer: "cancel" });
    await wait(200);

    // 2) Change to a SAFE deferred edit (`q = 999` / `q = q + 500`) on the sole open tab and close with `save`
    //    -> commits via Edit-and-Continue, saves workbook, and closes the SOLE pane into 0-tab empty workspace while STILL PAUSED!
    const safeOnly = [
      "Option Explicit",
      "Public Sub OnlyPause()",
      "    Dim q As Long",
      "    q = 999",
      "    Stop",
      "    q = q + 500",
      "End Sub",
    ].join("\r\n");
    await setActiveModelText(safeOnly);
    await wait(350);
    const savedCloseOnly = await api.pane("close", { module: MOD_ONLY, project, answer: "save" });
    const closedSoleTab = await waitFor(
      "sole open tab MOD_ONLY closed in Break Mode",
      async () => {
        const tabs = ((await api.ui())?.workspace?.groups ?? []).flatMap((g) => g.tabs ?? []);
        return !tabs.some((t) => (t.module ?? "").toLowerCase() === MOD_ONLY.toLowerCase()) ? tabs : null;
      },
      { budgetMs: 6000 },
    ).catch(async () => ((await api.ui())?.workspace?.groups ?? []).flatMap((g) => g.tabs ?? []));
    await wait(500); // Let several 150ms debug polls run over the empty workspace
    check(
      "T36b saving & closing the sole open tab removed it into empty workspace while staying paused in Break Mode with ZERO popups",
      savedCloseOnly.closed === true &&
        !closedSoleTab.some((t) => (t.module ?? "").toLowerCase() === MOD_ONLY.toLowerCase()) &&
        (await api.state()).debugMode === "break" &&
        !(await hasBreakModal()) &&
        (await nativeDialogs()).length === 0,
      `closed=${JSON.stringify(savedCloseOnly)}, remainingTabs=${closedSoleTab.length}`,
    );

    // Reopen MOD_ONLY from the 0-tab empty workspace while still paused -> committed edit is intact!
    await api.pane("open", { module: MOD_ONLY, project });
    await waitFor("MOD_ONLY reopened", async () => (await api.state()).shownModule === MOD_ONLY, { budgetMs: 6000 });
    await wait(350);
    const reopenedOnlyText = await activeModelText();
    check(
      "T36c reopening sole tab from empty workspace in Break Mode preserved committed code (q = q + 500)",
      reopenedOnlyText.includes("q = q + 500") && (await api.state()).debugMode === "break",
      `len=${reopenedOnlyText.length}`,
    );

    await api.command("reset");
    await waitFor("T36 back in design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    await assertFullParity("T36d 4-way parity after Reset from empty-workspace reopen", MOD_ONLY);
  } finally {
    if ((await api.state()).debugMode !== "design") await api.command("reset").catch(() => {});
    await api.pane("close", { module: MOD_ONLY, project, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: MOD_ONLY, project }).catch(() => {});
  }

  // =========================================================================
  // T37: Ctrl+S Save in Break Mode with applyAttributesOnSave=true & unapplied '@Description
  // =========================================================================
  console.log("\n=== T37: Ctrl+S in Break Mode with applyAttributesOnSave=true and unapplied annotation ===");
  const prevSettings37 = await api.settings();
  try {
    await api.settings({ applyAttributesOnSave: true });
    await enterBreakInTargetSub();
    await setActiveModelText(
      BASE_A.replace(
        "Public Sub TargetSub(ByVal x As Long)",
        '\'@Description("Deferred break description")\r\nPublic Sub TargetSub(ByVal x As Long)',
      ).replace("    y = y + 100", "    y = y + 215"),
    );
    await wait(350);
    const attrView = await api.attributes(MOD_A, { project });
    check(
      "T37a api.attributes sees deferred '@Description annotation while paused",
      JSON.stringify(attrView).includes("Deferred break description"),
    );
    const mark37 = await api.mark("T37 save with applyAttributesOnSave in break mode");
    const save37 = await api.command("save");
    await wait(500);
    const log37 = (await api.log({ since: mark37.at })).lines.join("\n");
    check(
      "T37b Ctrl+S with applyAttributesOnSave=true committed safe edit & saved without spurious attribute refusal",
      save37.ran === true &&
        (await api.state()).debugMode === "break" &&
        !(await hasBreakModal()) &&
        (await nativeDialogs()).length === 0 &&
        !log37.includes("Annotations not written") &&
        ((await api.readModule(MOD_A, project)).text ?? "").includes("y = y + 215"),
      log37.slice(0, 200),
    );
    await api.command("run");
    await waitFor("T37 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  } finally {
    await api.settings({ applyAttributesOnSave: Boolean(prevSettings37?.applyAttributesOnSave) });
  }

  // =========================================================================
  // T38: Named arguments (`x:=1`), mid-line Rem comments, comment continuation ` _`, and inline Else With behind :=
  // =========================================================================
  console.log("\n=== T38: Named arguments (:=), mid-line Rem comments, comment continuation, and inline Else With ===");
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace(
      "    y = y + 100",
      "    AboveSub : Rem With ActiveSheet: Select Case y: Public Sub NotReal()\r\n    y = y + 105",
    ),
  );
  await wait(350);
  const cont38a = await api.command("run");
  await waitFor("T38a finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res38a = await evalImmediate("? BreakTortureA.gResult");
  check(
    "T38a mid-line `: Rem With ...` executed cleanly via Edit-and-Continue with ZERO modal (y=1117)",
    cont38a.ran === true && !(await hasBreakModal()) && res38a.includes("y=1117|caller=1"),
    res38a,
  );

  // Verify a trailing ` _` on a comment line (`' comment _`) IS caught as a VBE7 physical continuation!
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A.replace("    y = y + 100", "    ' physical VBA comment continuation _\r\n    y = y + 100"),
  );
  await wait(350);
  const cont38Cont = await api.command("run");
  await waitFor("T38 comment continuation modal shown", hasBreakModal, { budgetMs: 5000 });
  check(
    "T38b trailing ` _` on a comment line caught by planner before hitting VBE7",
    cont38Cont.ran === false && (await hasBreakModal()) && (await nativeDialogs()).length === 0,
  );
  await clickKeepDebugging();
  await waitFor("T38b modal dismissed", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // Now verify `If False Then TargetSub x:=1 Else With Application` behind a named-arg call gates cleanly!
  await setActiveModelText(
    BASE_A.replace(
      "    y = y + 100",
      "    If False Then TargetSub x:=1 Else With Application\r\n        y = y + .Hwnd * 0 + 100\r\n    End With",
    ),
  );
  await wait(350);
  const cont38c = await api.command("run");
  await waitFor("T38c break modal shown for inline Else With behind x:=1", hasBreakModal, { budgetMs: 5000 });
  check(
    "T38c `If ... Then TargetSub x:=1 Else With` caught by planner and gated cleanly with ZERO VBE7 dialogs",
    cont38c.ran === false && (await hasBreakModal()) && (await nativeDialogs()).length === 0,
  );
  await clickKeepDebugging();
  await wait(200);
  await api.command("reset");
  await waitFor("T38c design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T39: Code window Object/Procedure Event Handler insertion (`Worksheet_SelectionChange`) while paused
  // =========================================================================
  console.log("\n=== T39: Code window Object/Procedure Event Handler insertion while paused in Break Mode ===");
  const sheetBaseline = (await api.readModule("Sheet1", project)).text ?? "";
  try {
    await enterBreakInTargetSub();
    await api.pane("open", { module: "Sheet1", project });
    await waitFor("Sheet1 shown in Break Mode", async () => (await api.state()).shownModule === "Sheet1", { budgetMs: 6000 });
    const baseSheetModel = await activeModelText();
    await setActiveModelText((baseSheetModel ? baseSheetModel + "\r\n" : "") + "' pre-existing deferred sheet note");
    await wait(350);
    await postHostMessage({
      type: "eventHandler",
      module: "Sheet1",
      project: projectName,
      object: "Worksheet",
      event: "SelectionChange",
    });
    const stagedSheet = await waitFor(
      "Worksheet_SelectionChange staged into Sheet1 deferred Break Mode buffer",
      async () => {
        const t = await activeModelText();
        return /Private Sub Worksheet_SelectionChange\s*\(/i.test(t) ? t : null;
      },
      { budgetMs: 8000 },
    );
    const nativeSheetDuringBreak = (await api.readModule("Sheet1", project)).text ?? "";
    check(
      "T39a Event Handler dropdown staged Worksheet_SelectionChange into deferred buffer preserving prior edits with ZERO popups",
      stagedSheet.includes("pre-existing deferred sheet note") &&
        /Private Sub Worksheet_SelectionChange\s*\(/i.test(stagedSheet) &&
        !/Worksheet_SelectionChange/i.test(nativeSheetDuringBreak) &&
        (await api.state()).debugMode === "break" &&
        !(await hasBreakModal()) &&
        (await nativeDialogs()).length === 0,
    );
    await api.command("reset");
    await waitFor(
      "T39 Reset flushed deferred Sheet1 event handler to native VBE",
      async () =>
        (await api.state()).debugMode === "design" &&
        /Worksheet_SelectionChange/i.test((await api.readModule("Sheet1", project)).text ?? ""),
      { budgetMs: 8000 },
    );
    check("T39b Reset flushed deferred Worksheet_SelectionChange to native Sheet1 CodeModule", true);
  } finally {
    if ((await api.state()).debugMode !== "design") await api.command("reset").catch(() => {});
    await api.writeModule("Sheet1", sheetBaseline, project).catch(() => {});
    await api.pane("close", { module: "Sheet1", project, answer: "discard" }).catch(() => {});
  }

  // =========================================================================
  // T40: Component Export (.bas & .txt) + Reference Map while paused include live deferred edits
  // =========================================================================
  console.log("\n=== T40: Component Export (.bas & .txt) while paused includes live deferred edits ===");
  const { readFile: fsReadFile } = await import("node:fs/promises");
  const exportTmp = await mkdtemp(pathJoin(tmpdir(), "xlide-607-export-"));
  try {
    await enterBreakInTargetSub();
    await setActiveModelText(BASE_A + "\r\n\r\nPublic Sub DeferredSingleExportProc()\r\n    CallerSub\r\nEnd Sub");
    await wait(350);
    const basPath = pathJoin(exportTmp, `${MOD_A}.bas`);
    const txtPath = pathJoin(exportTmp, `${MOD_A}.txt`);
    const expBas = await api.component("export", { name: MOD_A, project, path: basPath });
    const expTxt = await api.component("export", { name: MOD_A, project, path: txtPath });
    const stagedDrag = await api.component("stageDrag", { name: MOD_A, project, format: "txt" });
    const dragFiles = stagedDrag?.files ?? [];
    const basBytes = await fsReadFile(basPath, "utf8");
    const txtBytes = await fsReadFile(txtPath, "utf8");
    check(
      "T40a component export (.bas and .txt) and drag-staging wrote deferred Break Mode edits while native CodeModule remained untouched",
      expBas?.ok !== false &&
        expTxt?.ok !== false &&
        stagedDrag?.ok !== false &&
        dragFiles.includes(`${MOD_A}.txt`) &&
        basBytes.includes("DeferredSingleExportProc") &&
        txtBytes.includes("DeferredSingleExportProc") &&
        !((await api.readModule(MOD_A, project)).text ?? "").includes("DeferredSingleExportProc"),
      `dragFiles=${JSON.stringify(dragFiles)}`,
    );
    await api.command("reset");
    await waitFor("T40 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
  } finally {
    await rm(exportTmp, { recursive: true, force: true }).catch(() => {});
  }

  // =========================================================================
  // T41: Background deferred Code Tags, Tests discovery (' @xlide-test), & Changes since=accept diff
  // =========================================================================
  console.log("\n=== T41: Background Code Tags, Tests discovery, and Changes since=accept diff overlay ===");
  await resetFixturesAndEnsureDesign();
  // Create a baseline round and move the accept mark right before entering Break Mode
  await api.changes({ action: "accept", project });
  await api.writeModule(MOD_A, BASE_A + "\r\n' round after accept", project);
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A +
      "\r\n' TODO: break-mode-bg-tag-607\r\n\r\n' @xlide-test\r\nPublic Sub BreakDiscoveredTest607()\r\nEnd Sub",
  );
  await wait(350);
  // Switch active tab to MOD_B so MOD_A is a BACKGROUND deferred tab!
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB active for T41", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });

  const discoveredTests = await api.tests({ file: projectName });
  const testsJson = JSON.stringify(discoveredTests);
  const diffSinceAccept = await api.changes({ action: "diff", since: "accept", module: MOD_A, project });
  const diffJson = JSON.stringify(diffSinceAccept);
  await postHostMessage({ type: "requestTags", refresh: true });
  const sawBgTag = await waitFor(
    "background deferred TODO tag published to surface",
    async () => {
      const msgs = JSON.stringify(await api.messages(15));
      return msgs.includes("break-mode-bg-tag-607") ? true : null;
    },
    { budgetMs: 6000 },
  ).catch(() => false);
  check(
    "T41a Tests discovery, Changes since=accept diff, and background Code Tags all see deferred Break Mode edits",
    testsJson.includes("BreakDiscoveredTest607") &&
      diffJson.includes("BreakDiscoveredTest607") &&
      sawBgTag === true &&
      (await api.state()).debugMode === "break",
    `tests=${testsJson.includes("BreakDiscoveredTest607")}, diff=${diffJson.includes("BreakDiscoveredTest607")}, tag=${sawBgTag}`,
  );
  await api.command("reset");
  await waitFor("T41 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T42: Adversarial Break-Mode safety guards (Tests install/run, Attributes apply, Changes restore,
  //      Sync import, Component insert/remove/rename, Properties rename, Reference add) -> ZERO VBE7 dialogs
  // =========================================================================
  console.log("\n=== T42: Adversarial Break-Mode safety guards across 8 mutation subsystems ===");
  const guardSyncTmp = await mkdtemp(pathJoin(tmpdir(), "xlide-607-guardsync-"));
  try {
    await resetFixturesAndEnsureDesign();
    await api.syncApply("export", { project: projectName, folder: guardSyncTmp, mode: "trueUp", select: "all" });
    await enterBreakInTargetSub();
    await setActiveModelText(BASE_A.replace("    y = y + 100", "    y = y + 404"));
    await wait(300);

    const guardCalls = await Promise.all([
      api.tests({ action: "install", file: projectName }).catch((e) => ({ err: String(e?.message ?? e) })),
      api.tests({ action: "run", file: projectName }).catch((e) => ({ err: String(e?.message ?? e) })),
      api.attributesApply(MOD_A, { project }).catch((e) => ({ err: String(e?.message ?? e) })),
      api.changes({ action: "restore", round: 0, project }).catch((e) => ({ err: String(e?.message ?? e) })),
      api
        .syncApply("import", { project: projectName, folder: guardSyncTmp, mode: "trueUp", select: "all" })
        .catch((e) => ({ err: String(e?.message ?? e) })),
      api.component("remove", { name: MOD_B, project }).catch((e) => ({ err: String(e?.message ?? e) })),
    ]);

    // Also fire UI WebView messages for insertComponent, editProperty Name/(Name), and hostAction addLibraryReference!
    await postHostMessage({ type: "insertComponent", kind: 1, project: projectName });
    await postHostMessage({ type: "editProperty", component: MOD_A, name: "Name", value: "IllegalBreakRename" });
    await postHostMessage({ type: "editProperty", component: "Sheet1", name: "(Name)", value: "IllegalSheetBreak" });
    await postHostMessage({
      type: "hostAction",
      command: "addLibraryReference",
      arguments: ["scripting", "Microsoft Scripting Runtime", "{420B2830-E718-11CF-893D-00A0C9054228}", projectName],
    });
    await wait(600);

    const compsAfterGuards = ((await api.project(project)).components ?? []).map((c) => c.name);
    check(
      "T42a all 10 adversarial mutation paths refused cleanly in Break Mode with ZERO VBE7 dialogs, ZERO resets, and deferred edit intact",
      guardCalls.length === 6 &&
        (await api.state()).debugMode === "break" &&
        !(await hasBreakModal()) &&
        (await nativeDialogs()).length === 0 &&
        compsAfterGuards.includes(MOD_A) &&
        compsAfterGuards.includes(MOD_B) &&
        !compsAfterGuards.includes("IllegalBreakRename") &&
        (await activeModelText()).includes("y = y + 404"),
      JSON.stringify(guardCalls).slice(0, 220),
    );

    const cont42 = await api.command("run");
    await waitFor("T42 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
    const res42 = await evalImmediate("? BreakTortureA.gResult");
    check("T42b paused run survived all 10 guarded mutations and finished with exact result (y=1416)", cont42.ran === true && res42.includes("y=1416|caller=1"), res42);
  } finally {
    await rm(guardSyncTmp, { recursive: true, force: true }).catch(() => {});
  }

  // =========================================================================
  // T43: Extract Variable (Safe Edit-and-Continue!) & Extract Method (staged into deferred buffer!) in Break Mode
  // =========================================================================
  console.log("\n=== T43: Extract Variable (Edit-and-Continue) & Extract Method (deferred staging) in Break Mode ===");
  await enterBreakInTargetSub();
  await wait(350);
  const srcBefore43 = await activeModelText();
  const exprTarget = "y + 100";
  const exprStart = srcBefore43.indexOf(exprTarget);
  check("T43a located expression offset for Extract Variable", exprStart > 0);
  await postHostMessage({
    type: "extractVariable",
    id: 9431,
    startOffset: exprStart,
    endOffset: exprStart + exprTarget.length,
    newName: "boostedY",
  });
  await waitFor(
    "Extract Variable applied in Break Mode",
    async () => ((await activeModelText()).includes("boostedY") ? true : null),
    { budgetMs: 8000 },
  );
  check(
    "T43b Extract Variable inserted new local Dim & assignment in Break Mode with ZERO popups",
    (await api.state()).debugMode === "break" && !(await hasBreakModal()) && (await nativeDialogs()).length === 0,
  );
  const cont43a = await api.command("run");
  await waitFor("T43a finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res43a = await evalImmediate("? BreakTortureA.gResult");
  check("T43c Extract Variable executed live via Edit-and-Continue (y=1112)", cont43a.ran === true && res43a.includes("y=1112|caller=1"), res43a);

  // Now test Extract Method while paused in Break Mode -> creates new Private Sub (RequiresReset -> stages into deferred buffer!)
  await enterBreakInTargetSub();
  await wait(350);
  const lines43b = (await activeModelText()).replace(/\r\n/g, "\n").split("\n");
  const lineY100 = lines43b.findIndex((l) => l.includes("y = y + 100")) + 1;
  await postHostMessage({
    type: "extractMethod",
    id: 9432,
    startLine: lineY100,
    endLine: lineY100,
    newName: "ApplyHundredBoost",
  });
  const extractedModel = await waitFor(
    "Extract Method staged into deferred Break Mode buffer",
    async () => {
      const t = await activeModelText();
      return /Sub ApplyHundredBoost|Function ApplyHundredBoost/i.test(t) ? t : null;
    },
    { budgetMs: 8000 },
  );
  const nat43bDuringBreak = (await api.readModule(MOD_A, project)).text ?? "";
  check(
    "T43d Extract Method staged new extracted procedure into deferred buffer while keeping VBE paused",
    /ApplyHundredBoost/i.test(extractedModel) &&
      !/ApplyHundredBoost/i.test(nat43bDuringBreak) &&
      (await api.state()).debugMode === "break" &&
      !(await hasBreakModal()),
  );
  await api.command("reset");
  await waitFor(
    "T43d Reset flushed deferred Extract Method to native VBE",
    async () =>
      (await api.state()).debugMode === "design" &&
      /ApplyHundredBoost/i.test((await api.readModule(MOD_A, project)).text ?? ""),
    { budgetMs: 8000 },
  );
  await assertFullParity("T43e 4-way parity after Reset flushed deferred Extract Method", MOD_A);

  // =========================================================================
  // T44: Large >2,300-line rewrite in Break Mode (exceeds 2,048-line Myers diff cap) -> gates & flushes on Reset
  // =========================================================================
  console.log("\n=== T44: Large >2,300-line module rewrite in Break Mode (>2,048 diff cap) ===");
  await enterBreakInTargetSub();
  const bigChunk = Array.from({ length: 2250 }, (_, idx) => `    y = y + ${(idx % 3) * 0}`).join("\r\n");
  const hugeEditedA = BASE_A.replace("    y = y + 100", `${bigChunk}\r\n    y = y + 250`);
  const t0Huge = Date.now();
  await setActiveModelText(hugeEditedA);
  const hugeEditElapsed = Date.now() - t0Huge;
  await wait(450);
  check(
    "T44a >2,300-line rewrite deferred cleanly in Break Mode with ZERO popups",
    !(await hasBreakModal()) && (await nativeDialogs()).length === 0 && (await api.state()).debugMode === "break",
    `editMs=${hugeEditElapsed}`,
  );
  const f5Huge = await api.command("run");
  await waitFor("T44 break modal shown for >2,048-line rewrite", hasBreakModal, { budgetMs: 5000 });
  check("T44b F5 cleanly gated >2,048-line rewrite via Reset modal", f5Huge.ran === false && (await hasBreakModal()));
  await clickResetAndApply();
  await waitFor(
    "T44 Reset and Apply flushed >2,300-line module to native VBE",
    async () =>
      (await api.state()).debugMode === "design" &&
      ((await api.readModule(MOD_A, project)).text ?? "").split(/\r?\n/).length > 2250,
    { budgetMs: 15000 },
  );
  await assertFullParity("T44c 4-way parity on >2,300-line module after Reset and Apply", MOD_A);

  // =========================================================================
  // T45: Design Mode 400ms auto-writeback resumes immediately
  // =========================================================================
  console.log("\n=== T45: Design Mode auto-writeback resumes ===");
  await resetFixturesAndEnsureDesign();
  await api.pane("open", { module: MOD_A, project });
  await waitFor("ModA open in Design Mode", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
  const cur45 = await activeModelText();
  await setActiveModelText(cur45 + "\r\n' design mode auto-writeback verify");
  await waitFor(
    "Design Mode 400ms timer wrote edit automatically to native VBE",
    async () => ((await api.readModule(MOD_A, project)).text ?? "").includes("design mode auto-writeback verify"),
    { budgetMs: 5000 },
  );
  check("T45a Design Mode 400ms auto-writeback resumed immediately after Break Mode", true);

  // =========================================================================
  // T46: One-click "Reset and Save" follow-up on Ctrl+S Save + specific Reset reason
  // =========================================================================
  console.log("\n=== T46: One-click 'Reset and Save' follow-up + specific Reset reason ===");
  await resetFixturesAndEnsureDesign();
  await api.command("save");
  await waitFor("T46 clean baseline save", async () => (await tabDirtyState(MOD_A)) === false, { budgetMs: 6000 });
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A + "\r\n\r\nPublic Function SavedOnResetFn() As Long\r\n    SavedOnResetFn = 777\r\nEnd Function",
  );
  await wait(400);
  const save46 = await api.command("save");
  await waitFor("T46 break modal on Save", hasBreakModal, { budgetMs: 5000 });
  const modal46 = await breakModalInfo();
  check(
    "T46a Save with new procedure shows 'Reset and Save' button and procedureSignatureOrStructure reason",
    save46.ran === false &&
      modal46?.resetLabel === "Reset and Save" &&
      (modal46?.detail ?? "").includes("procedure added, removed, or signature changed"),
    JSON.stringify(modal46),
  );
  await clickResetAndApply();
  await waitFor(
    "T46 Reset and Save completed reset, code writeback, and workbook save in one click",
    async () =>
      (await api.state()).debugMode === "design" &&
      ((await api.readModule(MOD_A, project)).text ?? "").includes("SavedOnResetFn") &&
      (await tabDirtyState(MOD_A)) === false,
    { budgetMs: 12000 },
  );
  const val46 = await evalImmediate("? BreakTortureA.SavedOnResetFn()");
  check("T46b SavedOnResetFn compiled, persisted, and executes in Design Mode (777)", val46 === "777", val46);
  await assertFullParity("T46c 4-way parity after one-click Reset and Save", MOD_A);

  // =========================================================================
  // T47: One-click "Reset and Compile", "Reset and Switch" (Native VBE), and Close-Tab "Reset and Save"
  // =========================================================================
  console.log("\n=== T47: One-click 'Reset and Compile', 'Reset and Switch', and Close-Tab 'Reset and Save' ===");
  // 47a: Reset and Compile
  await enterBreakInTargetSub();
  await setActiveModelText(
    BASE_A + "\r\n\r\nPublic Function CompiledOnResetFn() As Long\r\n    CompiledOnResetFn = 888\r\nEnd Function",
  );
  await wait(400);
  const comp47 = await api.command("compile");
  await waitFor("T47a break modal on Compile", hasBreakModal, { budgetMs: 5000 });
  const modal47a = await breakModalInfo();
  check(
    "T47a Compile with structural edit offers 'Reset and Compile'",
    comp47.ran === false && modal47a?.resetLabel === "Reset and Compile",
    JSON.stringify(modal47a),
  );
  await clickResetAndApply();
  await waitFor(
    "T47a Reset and Compile finished into Design Mode with code flushed",
    async () =>
      (await api.state()).debugMode === "design" &&
      ((await api.readModule(MOD_A, project)).text ?? "").includes("CompiledOnResetFn"),
    { budgetMs: 10000 },
  );
  await wait(350);
  // In VBE7, Compile is immediately greyed ("currently disabled") once the project has just been compiled.
  const secondCompile = await api.command("compile");
  check(
    "T47b One-click Reset and Compile flushed code AND compiled the VBA project",
    secondCompile.ran === false && String(secondCompile.detail ?? "").includes("currently disabled"),
    JSON.stringify(secondCompile),
  );

  // 47c: Reset and Switch to Native VBE
  await enterBreakInTargetSub();
  await setActiveModelText(BASE_A.replace("Public gResult As String", "Public gResult As String\r\nPublic gNativeFlag As Long"));
  await wait(400);
  await postHostMessage({ type: "command", name: "switchToNativeVbe" });
  await waitFor("T47c break modal on Switch to Native VBE", hasBreakModal, { budgetMs: 5000 });
  const modal47c = await breakModalInfo();
  check(
    "T47c Switch to Native VBE offers 'Reset and Switch' with declarationsChanged reason",
    modal47c?.resetLabel === "Reset and Switch" && (modal47c?.detail ?? "").includes("module declarations changed"),
    JSON.stringify(modal47c),
  );
  await clickResetAndApply();
  await waitFor(
    "T47c Reset and Switch entered Native VBE mode after resetting and flushing",
    async () => {
      const s = await api.state();
      return s.debugMode === "design" && s.nativeVbeMode === true;
    },
    { budgetMs: 10000 },
  );
  const nat47c = (await api.readModule(MOD_A, project)).text ?? "";
  check("T47d Native VBE holds flushed declaration edit immediately after Reset and Switch", nat47c.includes("Public gNativeFlag As Long"));
  await api.frame("xlide");
  await waitFor("returned to XLIDE frame after T47c", async () => !(await api.state()).nativeVbeMode, { budgetMs: 8000 });

  // 47e: Close Tab -> Save (and Vim :wq / :x) one-click Reset and Save + closes tab
  await resetFixturesAndEnsureDesign();
  await api.command("save");
  await wait(250);
  await enterBreakInTargetSub();
  await setActiveModelText(BASE_A + "\r\n\r\nPublic Sub ClosedTabSavedSub()\r\nEnd Sub");
  await wait(400);
  const closeSave47 = await api.pane("close", { module: MOD_A, project, answer: "save" });
  await waitFor("T47e break modal on Close Tab -> Save", hasBreakModal, { budgetMs: 5000 });
  const modal47e = await breakModalInfo();
  check(
    "T47e Close Tab -> Save offers 'Reset and Save'",
    closeSave47?.closed === false && modal47e?.resetLabel === "Reset and Save",
    JSON.stringify(modal47e),
  );
  await clickResetAndApply();
  await waitFor(
    "T47e Reset and Save closed ModA tab after resetting, flushing, and saving",
    async () => {
      const s = await api.state();
      if (s.debugMode !== "design") return false;
      const snap = await api.ui();
      const openNames = (snap?.workspace?.groups ?? [])
        .flatMap((g) => g.tabs ?? [])
        .map((t) => (t.module ?? "").toLowerCase());
      return !openNames.includes(MOD_A.toLowerCase());
    },
    { budgetMs: 12000 },
  );
  check(
    "T47f ClosedTabSavedSub persisted in native CodeModule after one-click Close-Tab Reset and Save",
    ((await api.readModule(MOD_A, project)).text ?? "").includes("ClosedTabSavedSub"),
  );

  // =========================================================================
  // T48: Immediate Window live Edit-and-Continue sync + staged-Reset explanatory note
  // =========================================================================
  console.log("\n=== T48: Immediate Window live Edit-and-Continue sync + staged-Reset note ===");
  await resetFixturesAndEnsureDesign();
  const baseWithTax =
    BASE_A +
    "\r\n\r\nPublic Function CalcTax(ByVal amt As Long) As Long\r\n    CalcTax = amt * 2\r\nEnd Function";
  await api.writeModule(MOD_A, baseWithTax, project);
  await api.pane("open", { module: MOD_B, project });
  await waitFor("ModB active for T48", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
  await api.caret(14, { module: MOD_B, project });
  await waitFor("caret at ModB:14 for T48", async () => (await api.state()).caretLine === 14, { budgetMs: 5000 });
  await api.command("run");
  await waitFor(
    "Break Mode in TargetSub for T48",
    async () => (await api.state()).debugMode === "break" && (await api.state()).shownModule === MOD_A,
    { budgetMs: 12000 },
  );
  const beforeTax = await evalImmediate("? BreakTortureA.CalcTax(10)");
  check("T48a baseline Immediate evaluation while paused returns 20", beforeTax === "20", beforeTax);

  // Edit CalcTax body in Monaco WITHOUT stepping or saving, then immediately test in Immediate!
  await setActiveModelText(baseWithTax.replace("CalcTax = amt * 2", "CalcTax = amt * 5"));
  const liveTaxDoor = await evalImmediate("? BreakTortureA.CalcTax(10)");
  check(
    "T48b Immediate Door auto-committed safe Break Mode edit so ? CalcTax(10) immediately returns 50 while still paused",
    liveTaxDoor === "50" && (await api.state()).debugMode === "break",
    liveTaxDoor,
  );

  // Also test interactive Immediate Panel evaluation (`evaluate` host message) after another live edit!
  await setActiveModelText(baseWithTax.replace("CalcTax = amt * 2", "CalcTax = amt * 7"));
  await postHostMessage({ type: "evaluate", text: "? BreakTortureA.CalcTax(10)" });
  const panelOut70 = await waitFor(
    "Immediate panel rendered updated live result 70",
    async () => {
      const txt = await api.ask(`document.getElementById("immediate-log")?.textContent ?? ""`);
      return String(txt).includes("70") ? String(txt) : null;
    },
    { budgetMs: 8000 },
  );
  check("T48c Immediate Panel auto-committed safe Break Mode edit and rendered 70 live", panelOut70.includes("70"));

  // Now stage a RequiresReset function and evaluate it in Immediate -> surfaces explanatory note!
  await setActiveModelText(
    baseWithTax.replace("CalcTax = amt * 2", "CalcTax = amt * 7") +
      "\r\n\r\nPublic Function UnappliedYetFn() As Long\r\n    UnappliedYetFn = 42\r\nEnd Function",
  );
  await wait(200);
  const unappliedOut = await evalImmediate("? BreakTortureA.UnappliedYetFn()");
  const panelTextAfterFail = String(
    await waitFor(
      "Immediate panel shows unapplied edits note",
      async () => {
        const txt = String(await api.ask(`document.getElementById("immediate-log")?.textContent ?? ""`));
        return txt.includes("Note: unapplied edits in BreakTortureA require Reset before VBA can run them.") ? txt : null;
      },
      { budgetMs: 6000 },
    ),
  );
  check(
    "T48d Immediate evaluation failure with unapplied Reset-only edit appends clear explanatory note in Door and Panel",
    unappliedOut.includes("Note: unapplied edits in BreakTortureA require Reset before VBA can run them.") &&
      panelTextAfterFail.includes("Note: unapplied edits in BreakTortureA require Reset before VBA can run them.") &&
      (await api.state()).debugMode === "break",
    unappliedOut,
  );
  await api.command("reset");
  await waitFor("T48 back in design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T49: Ambient #status-debug cue transitions, click-to-review, and all Reset reason categories
  // =========================================================================
  console.log("\n=== T49: Ambient #status-debug badge transitions, click-to-review, and Reset reasons ===");
  await enterBreakInTargetSub();
  const badgeClean = await waitFor(
    "status-debug clean Paused",
    async () => {
      const b = await statusDebugInfo();
      return b && !b.hidden && b.text === "Paused" && !b.pending ? b : null;
    },
    { budgetMs: 5000 },
  );
  check("T49a #status-debug starts as 'Paused' with no pending state", badgeClean.text === "Paused" && badgeClean.role === null);

  // Stage a safe statement edit -> badge transitions to 'Paused (Edits staged)'
  await setActiveModelText(BASE_A.replace("    y = y + 100", "    y = y + 222"));
  const badgeSafe = await waitFor(
    "status-debug transitions to Paused (Edits staged)",
    async () => {
      const b = await statusDebugInfo();
      return b && b.text === "Paused (Edits staged)" && b.pending === "safe" ? b : null;
    },
    { budgetMs: 5000 },
  );
  check(
    "T49b Safe Break Mode edit updates #status-debug to 'Paused (Edits staged)'",
    badgeSafe.pending === "safe" && badgeSafe.role === null && badgeSafe.title.includes("apply automatically"),
    JSON.stringify(badgeSafe),
  );

  // Verify each static Reset reason category updates #status-debug to 'Paused (Reset needed)' and click-to-review opens modal
  const reasonCases = [
    {
      label: "lineContinuation",
      code: BASE_A.replace("    y = y + 100", "    y = y + _\r\n        100"),
      expectedPhrase: "line-continued statement changed",
    },
    {
      label: "blockStructure",
      code: BASE_A.replace("    y = y + 100", "    With Application\r\n    End With\r\n    y = y + 100"),
      expectedPhrase: "With or Select Case block structure changed",
    },
    {
      label: "existingLocalDeclaration",
      code: BASE_A.replace("    Dim y As Long", "    Dim y As Double"),
      expectedPhrase: "existing local declaration changed or removed",
    },
  ];
  for (const rc of reasonCases) {
    await setActiveModelText(rc.code);
    const badgeReset = await waitFor(
      `status-debug Reset needed for ${rc.label}`,
      async () => {
        const b = await statusDebugInfo();
        return b && b.pending === "reset" && b.title.includes(rc.expectedPhrase) ? b : null;
      },
      { budgetMs: 5000 },
    );
    await clickStatusDebug();
    await waitFor(`modal opened from status-debug click (${rc.label})`, hasBreakModal, { budgetMs: 5000 });
    const info = await breakModalInfo();
    check(
      `T49c #status-debug click-to-review surfaces ${rc.label} reason`,
      badgeReset.text === "Paused (Reset needed)" &&
        badgeReset.role === "button" &&
        badgeReset.tabIndex === 0 &&
        info?.resetLabel === "Reset and Apply" &&
        (info?.detail ?? "").includes(rc.expectedPhrase),
      JSON.stringify({ badgeReset, info }),
    );
    await clickKeepDebugging();
    await waitFor(`modal dismissed (${rc.label})`, async () => !(await hasBreakModal()), { budgetMs: 4000 });
  }

  // Undo back to clean baseline and verify #status-debug returns to 'Paused'
  await setActiveModelText(BASE_A);
  const badgeBackToClean = await waitFor(
    "status-debug returns to clean Paused when edits match baseline",
    async () => {
      const b = await statusDebugInfo();
      return b && b.text === "Paused" && !b.pending ? b : null;
    },
    { budgetMs: 5000 },
  );
  check("T49d Reverting deferred edits returns #status-debug to 'Paused'", badgeBackToClean.text === "Paused");

  // Also test runtime activeCallSite reason persistence in #status-debug after Keep Debugging!
  await setActiveModelText(BASE_A.replace("    TargetSub c", "    TargetSub c + 0"));
  const stepCallSite = await api.command("stepOver");
  await waitFor("T49e activeCallSite modal", hasBreakModal, { budgetMs: 5000 });
  const callSiteModal = await breakModalInfo();
  await clickKeepDebugging();
  await wait(400);
  const badgeCallSite = await statusDebugInfo();
  check(
    "T49e Runtime activeCallSite refusal shows 'active call-stack line changed' and persists 'Paused (Reset needed)' across polls",
    stepCallSite.ran === false &&
      (callSiteModal?.detail ?? "").includes("active call-stack line changed") &&
      badgeCallSite?.pending === "reset" &&
      (badgeCallSite?.title ?? "").includes("active call-stack line changed"),
    JSON.stringify({ callSiteModal, badgeCallSite }),
  );
  await api.command("reset");
  await waitFor("T49 back in design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });

  // =========================================================================
  // T50: Multi-frame Call Stack (fullChain), Show Next Statement, & GoTo across shifted deferred edits
  // =========================================================================
  console.log("\n=== T50: Multi-frame Call Stack, Show Next Statement, & GoTo across shifted deferred edits ===");
  try {
    await api.settings({ callStackMode: "fullChain" });
    await enterBreakInTargetSub();
    await waitFor(
      "fullChain Call Stack populated (>=3 frames)",
      async () => {
        const rows = await api.ask(`document.querySelectorAll("#callstack-list [data-cs-i]").length`);
        return Number(rows) >= 3 ? Number(rows) : null;
      },
      { budgetMs: 8000 },
    );

    // Insert +4 comment lines at top of ModB (shifts DeepCaller call line 14 -> 18)
    await api.pane("open", { module: MOD_B, project });
    await waitFor("ModB active in T50", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 5000 });
    await setActiveModelText(["' shiftB 1", "' shiftB 2", "' shiftB 3", "' shiftB 4", BASE_B].join("\r\n"));

    // Switch back to ModA, insert +3 lines at top (shifts CallerSub 14 -> 17), +2 lines above Stop (shifts Stop 24 -> 29),
    // and +15 lines at bottom so ModA has 51 lines on surface vs 31 native lines!
    await api.pane("open", { module: MOD_A, project });
    await waitFor("ModA active in T50", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
    const tail15 = Array.from({ length: 15 }, (_, idx) => `' tail comment ${idx + 1}`).join("\r\n");
    const shiftedModA =
      ["' shiftA 1", "' shiftA 2", "' shiftA 3", BASE_A.replace("    Stop", "    ' preStop 1\r\n    ' preStop 2\r\n    Stop")].join(
        "\r\n",
      ) +
      "\r\n" +
      tail15;
    await setActiveModelText(shiftedModA);
    await waitFor("yellow marker shifted to line 29 in T50", async () => ((await currentYellowLine()) === 29 ? true : null), {
      budgetMs: 5000,
    });

    // Click the Call Stack row for ModB.DeepCaller -> should land on shifted line 18 (native 14 + 4)!
    await api.ask(`(() => {
      const rows = Array.from(document.querySelectorAll("#callstack-list [data-cs-i]"));
      rows.find((el) => (el.textContent ?? "").includes("DeepCaller"))?.click();
    })()`);
    const landedModB = await waitFor(
      "Call Stack DeepCaller row jumped to ModB shifted line 18",
      async () => {
        const s = await api.state();
        return s.shownModule === MOD_B && s.caretLine === 18 ? s : null;
      },
      { budgetMs: 8000 },
    );
    check("T50a Call Stack DeepCaller jump into edited ModB landed on shifted line 18 (native 14 + 4)", landedModB.caretLine === 18);

    // Click the Call Stack row for ModA.CallerSub -> should land on shifted line 17 (native 14 + 3) while yellow marker stays on 29!
    await api.ask(`(() => {
      const rows = Array.from(document.querySelectorAll("#callstack-list [data-cs-i]"));
      rows.find((el) => (el.textContent ?? "").includes("CallerSub"))?.click();
    })()`);
    const landedCallerA = await waitFor(
      "Call Stack CallerSub row jumped to ModA shifted line 17",
      async () => {
        const s = await api.state();
        return s.shownModule === MOD_A && s.caretLine === 17 ? s : null;
      },
      { budgetMs: 8000 },
    );
    const csRowsText = await api.ask(
      `Array.from(document.querySelectorAll("#callstack-list [data-cs-i]")).map((el) => el.textContent ?? "")`,
    );
    check(
      "T50b Call Stack CallerSub jump landed on shifted line 17, yellow stop arrow stayed on 29, and all Call Stack rows show shifted lines (:29, :17, :18)",
      landedCallerA.caretLine === 17 &&
        (await currentYellowLine()) === 29 &&
        csRowsText.some((r) => r.includes("TargetSub") && r.includes(":29")) &&
        csRowsText.some((r) => r.includes("CallerSub") && r.includes(":17")) &&
        csRowsText.some((r) => r.includes("DeepCaller") && r.includes(":18")),
      `caret=${landedCallerA.caretLine}, yellow=${await currentYellowLine()}, rows=${JSON.stringify(csRowsText)}`,
    );

    // Show Next Statement -> should jump caret to shifted stop line 29 (not native 24)!
    await api.command("showNextStatement");
    const revealed29 = await waitFor(
      "Show Next Statement jumped caret to shifted line 29",
      async () => ((await api.state()).caretLine === 29 ? true : null),
      { budgetMs: 5000 },
    );
    check("T50c Show Next Statement landed on shifted line 29 (native 24 + 5)", revealed29 === true);

    // Navigate (GoTo) to surface line 45 (past native CountOfLines=31) and wait across multiple 150ms polls!
    await api.caret(45, { module: MOD_A, project });
    await wait(500);
    const afterGoToPastEnd = await api.state();
    check(
      "T50d Navigating past native CountOfLines (line 45 > 31) keeps caret at 45 and yellow stop arrow at 29 across polls",
      afterGoToPastEnd.caretLine === 45 && (await currentYellowLine()) === 29,
      `caret=${afterGoToPastEnd.caretLine}, yellow=${await currentYellowLine()}`,
    );
  } finally {
    await api.settings({ callStackMode: "current" }).catch(() => {});
    if ((await api.state()).debugMode !== "design") await api.command("reset").catch(() => {});
  }

  // =========================================================================
  // T51: Live Bug-Fix Developer Workflow (Locals inline edit + Inline Values + formula patch + F5 Continue)
  // =========================================================================
  console.log("\n=== T51: Live Bug-Fix Workflow (Locals value edit + Inline Values + formula fix + Continue) ===");
  await enterBreakInTargetSub();
  await waitFor(
    "Locals populated with y=12",
    async () => {
      const rows = (await api.locals())?.rows ?? (await api.locals())?.locals ?? [];
      return rows.some((r) => r.expression === "y" && String(r.value) === "12") ? true : null;
    },
    { budgetMs: 6000 },
  );
  const readDomInlineValues = () =>
    api.ask(`(() =>
      [...document.querySelectorAll(".monaco-editor .xlide-inline-value")]
        .filter((el) => el.getBoundingClientRect().width > 0)
        .map((el) => String(el.textContent ?? "").replace(/\u00a0/g, " ").trim())
    )()`);
  const inlineDecorBefore = await waitFor(
    "Monaco Inline Values DOM spans render y = 12 while paused",
    async () => {
      const texts = await readDomInlineValues();
      return Array.isArray(texts) && texts.some((t) => t.includes("y = 12")) ? texts.join(" | ") : null;
    },
    { budgetMs: 5000 },
  );
  check("T51a Monaco Inline Values DOM spans show live y = 12 while paused", inlineDecorBefore.includes("y = 12"), inlineDecorBefore);

  // Fix wrong live variable value `y` from 12 -> 50 via Locals inline edit!
  await postHostMessage({ type: "setLocalValue", id: 9511, expression: "y", value: "50" });
  const inlineDecorAfter = await waitFor(
    "Locals & Monaco Inline Values DOM spans updated to y = 50",
    async () => {
      const texts = await readDomInlineValues();
      return Array.isArray(texts) && texts.some((t) => t.includes("y = 50")) ? texts.join(" | ") : null;
    },
    { budgetMs: 6000 },
  );
  check("T51b Monaco Inline Values DOM spans immediately refreshed to y = 50 after Locals inline edit", inlineDecorAfter.includes("y = 50"), inlineDecorAfter);
  // Fix buggy formula below Stop (`y = y + 100` -> `y = y * 3`, skip +1000 cap) and Continue without restarting!
  await setActiveModelText(
    BASE_A.replace("    Stop", "    'Stop")
      .replace("    y = y + 100", "    y = y * 3")
      .replace("    If y > 50 Then\r\n        y = y + 1000\r\n    End If", "    ' fixed cap"),
  );
  const cont51 = await api.command("run");
  await waitFor("T51 finished", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res51 = await evalImmediate("? BreakTortureA.gResult");
  check(
    "T51c Live local edit (y=50) + live formula fix (y*3) resumed cleanly to exact result y=150|caller=1",
    cont51.ran === true && !(await hasBreakModal()) && res51 === "y=150|caller=1",
    res51,
  );

  // =========================================================================
  // T52: Mid-Loop Off-by-One Bug-Fix Workflow (paused at For i = 3 of 1..5 -> patch body -> Step + Continue)
  // =========================================================================
  console.log("\n=== T52: Mid-Loop Bug-Fix Workflow (For i = 1 To 5 paused at i = 3) ===");
  await resetFixturesAndEnsureDesign();
  const loopCode = [
    "Option Explicit",
    "",
    "Public gResult As String",
    "",
    "Public Sub RunLoopBug()",
    "    Dim i As Long",
    "    Dim total As Long",
    "    total = 0",
    "    For i = 1 To 5",
    "        If i = 3 Then Stop",
    "        total = total + i",
    "    Next i",
    '    gResult = "loop=" & total',
    "End Sub",
  ].join("\r\n");
  await api.writeModule(MOD_A, loopCode, project);
  await api.pane("open", { module: MOD_A, project });
  await waitFor("ModA open for T52", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
  await api.caret(8, { module: MOD_A, project });
  await waitFor("caret at ModA:8 for T52", async () => (await api.state()).caretLine === 8, { budgetMs: 5000 });
  await api.command("run");
  await waitFor("T52 paused at i=3", async () => (await api.state()).debugMode === "break", { budgetMs: 10000 });

  // Part 1: Deleting/commenting out a single-line `If i = 3 Then Stop` while suspended INSIDE its Then arm
  // triggers VBE7's runtime frame-reset guard; verify XLIDE catches & rolls back cleanly with activeCallSite reason!
  await setActiveModelText(
    loopCode.replace("        If i = 3 Then Stop", "        'If i = 3 Then Stop").replace("        total = total + i", "        total = total + (i * 10)"),
  );
  const inlineIfStep = await api.command("stepOver");
  await waitFor("T52a inline-If active frame modal", hasBreakModal, { budgetMs: 5000 });
  const modal52a = await breakModalInfo();
  check(
    "T52a Commenting out active single-line 'If i = 3 Then Stop' mid-branch is caught cleanly with activeCallSite reason",
    inlineIfStep.ran === false && (modal52a?.detail ?? "").includes("active call-stack line changed"),
    JSON.stringify(modal52a),
  );
  await clickKeepDebugging();
  await waitFor("T52a modal dismissed", async () => !(await hasBreakModal()), { budgetMs: 4000 });

  // Part 2: Keep `If i = 3 Then Stop` intact (i is already 3!) while patching `total = total + (i * 10)` -> Step + Continue!
  await setActiveModelText(loopCode.replace("        total = total + i", "        total = total + (i * 10)"));
  await api.command("stepOver");
  await wait(250);
  await api.command("stepOver");
  const loopTotal33 = await waitFor(
    "mid-loop total updated to 33 at i=3",
    async () => {
      const val = await evalImmediate("? total");
      return val === "33" ? val : null;
    },
    { budgetMs: 6000 },
  );
  check("T52b Mid-loop Edit-and-Continue step computed total=33 on iteration i=3", loopTotal33 === "33", loopTotal33);
  const cont52 = await api.command("run");
  await waitFor("T52 loop completed", async () => (await api.state()).debugMode === "design", { budgetMs: 10000 });
  const res52 = await evalImmediate("? BreakTortureA.gResult");
  // total = 3 (iters 1..2) + 30 (iter 3) + 40 (iter 4) + 50 (iter 5) = 123
  check(
    "T52c Loop completed remaining iterations 3..5 with patched body (loop=123)",
    cont52.ran === true && !(await hasBreakModal()) && res52 === "loop=123",
    res52,
  );

  // =========================================================================
  // T53: Hover & Immediate frame-poisoning guard on uncommitted deferred locals + stop arrow over Dim
  // =========================================================================
  console.log("\n=== T53: Hover & Immediate frame-poisoning guard on deferred Dim + stop arrow over Dim ===");
  const computeBase = [
    "Option Explicit",
    "",
    "Public gResult As String",
    "",
    "Public Sub RunDemo()",
    "    Dim result As Long",
    "    result = ComputeSubtotal(100)",
    "    gResult = FormatLabel(result)",
    "End Sub",
    "",
    "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long",
    "    Dim subtotal As Long",
    "    subtotal = baseVal + 20",
    "    Stop",
    "    subtotal = subtotal + 10",
    "    ComputeSubtotal = subtotal",
    "End Function",
    "",
    "Public Function FormatLabel(ByVal amount As Long) As String",
    '    FormatLabel = "Total: " & amount',
    "End Function",
  ].join("\r\n");

  await api.writeModule(MOD_A, computeBase, project);
  await api.pane("open", { module: MOD_A, project });
  await waitFor("T53 ModA active", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
  await api.caret(7, { module: MOD_A, project });
  await wait(200);
  await api.command("run");
  await waitFor("T53 paused at Stop", async () => (await api.state()).debugMode === "break", { budgetMs: 8000 });
  await wait(350);

  // 1. Insert `Dim bonus As Long` / `bonus = 5` above `Stop` AND a temporary Reset-only Sub
  const withDimAndTempSub =
    computeBase.replace("    Stop", "    Dim bonus As Long\r\n    bonus = 5\r\n    Stop") +
    "\r\n\r\nPublic Sub TempExtraSub()\r\nEnd Sub";
  await setActiveModelText(withDimAndTempSub);
  await wait(350);

  // Hover over `bonus` (uncommitted deferred local), `result` (cross-procedure local in RunDemo), and an undeclared symbol
  const logBeforeHover53 = (await api.log({ max: 1 })).next;
  const bonusHoverOffset = withDimAndTempSub.indexOf("bonus = 5") + 2;
  const resultHoverOffset = withDimAndTempSub.indexOf("result = ComputeSubtotal") + 2;
  await api.ask(
    `(() => {
      window.chrome.webview.postMessage(JSON.stringify({ type: "hover", id: 5301, offset: ${bonusHoverOffset} }));
      return "ok";
    })()`,
  );
  await wait(400);
  await api.ask(
    `(() => {
      window.chrome.webview.postMessage(JSON.stringify({ type: "hover", id: 5302, offset: ${resultHoverOffset} }));
      return "ok";
    })()`,
  );
  await wait(400);
  const hoverLogs53 = (await api.log({ since: logBeforeHover53, max: 5000 })).lines.filter((l) =>
    l.includes("immediate: evaluate"),
  );
  check(
    "T53a Break Mode hover over uncommitted deferred local 'bonus' and caller local 'result' never evaluated in VBE7 Immediate",
    hoverLogs53.length === 0,
    JSON.stringify(hoverLogs53),
  );

  // 2. Typing `? bonus` in Immediate while TempExtraSub (Reset-only) blocks auto-commit is refused cleanly without poisoning VBE7's stack frame
  await postHostMessage({ type: "evaluate", text: "? bonus" });
  const immBlocked53 = await waitFor(
    "T53b Immediate blocked note for deferred-only bonus",
    async () => {
      const txt = String(await api.ask(`document.getElementById("immediate-log")?.textContent ?? ""`));
      return txt.includes("Cannot evaluate 'bonus'") && txt.includes("require Reset") ? txt : null;
    },
    { budgetMs: 5000 },
  ).catch(() => api.ask(`document.getElementById("immediate-log")?.textContent ?? ""`));
  check(
    "T53b Immediate panel refuses '? bonus' with clear explanation while Reset-only edit blocks auto-commit",
    String(immBlocked53).includes("Cannot evaluate 'bonus'"),
    String(immBlocked53),
  );

  // 3. Remove TempExtraSub, set subtotal = 500 in Locals, comment out `'Stop`, and patch `subtotal = subtotal * 2 + bonus`
  await api.ask(
    `window.chrome.webview.postMessage(JSON.stringify({ type: "setLocalValue", id: 5303, expression: "subtotal", value: "500" })) || "ok"`,
  );
  await wait(800);
  const finalSafeEdit53 = computeBase.replace(
    "    Stop\r\n    subtotal = subtotal + 10",
    "    Dim bonus As Long\r\n    bonus = 5\r\n    'Stop\r\n    subtotal = subtotal * 2 + bonus",
  );
  await setActiveModelText(finalSafeEdit53);
  const mappedStop53 = await waitFor(
    "T53c yellow arrow anchored on executable 'bonus = 5' (line 15) rather than 'Dim bonus As Long' (line 14)",
    async () => ((await currentYellowLine()) === 15 ? 15 : null),
    { budgetMs: 4000 },
  ).catch(() => currentYellowLine());
  check(
    "T53c Yellow stop arrow skips leading 'Dim bonus As Long' and points to 'bonus = 5' (line 15)",
    mappedStop53 === 15,
    `yellow=${mappedStop53}`,
  );

  // 4. Step Into once (`bonus = 5` runs and lands on line 17 `subtotal = subtotal * 2 + bonus`) -> hover `bonus` shows `bonus = 5`, then F5 completes (`Total: 1005`)!
  const step53 = await api.command("stepInto");
  await waitFor(
    "T53d stepped past bonus = 5 onto line 17",
    async () => ((await currentYellowLine()) === 17 ? true : null),
    { budgetMs: 6000 },
  );
  check(
    "T53d Step Into committed deferred Dim + edit with ZERO Reset modal after earlier hover & Immediate checks",
    step53.ran === true && !(await hasBreakModal()) && (await currentYellowLine()) === 17,
    `step=${JSON.stringify(step53)}, line=${await currentYellowLine()}`,
  );
  // Wait for ghost Locals reader to capture `bonus = 5`, then verify hovering `bonus` now reports `bonus = 5`!
  await wait(450);
  const postStepHoverCursor53 = (await api.log({ max: 1 })).next;
  const committedBonusOffset = finalSafeEdit53.indexOf("bonus = 5");
  await api.ask(
    `(() => {
      window.chrome.webview.postMessage(JSON.stringify({ type: "hover", id: 5304, offset: ${committedBonusOffset} }));
      return "ok";
    })()`,
  );
  const postStepHover53 = await waitFor(
    "T53d2 hover over committed bonus shows bonus = 5",
    async () => {
      const lines = (await api.log({ since: postStepHoverCursor53, max: 5000 })).lines;
      return lines.find((l) => l.includes("hover:") && l.includes("bonus = 5")) ?? null;
    },
    { budgetMs: 5000 },
  ).catch(() => null);
  check("T53d2 Hovering 'bonus' after Step Into commits and executes 'bonus = 5' reports 'bonus = 5'", Boolean(postStepHover53), String(postStepHover53));
  const cont53 = await api.command("run");
  await waitFor("T53 completed to design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
  const res53 = await evalImmediate("? BreakTortureA.gResult");
  check(
    "T53e Continue completed with subtotal=500 * 2 + bonus=5 -> Total: 1005",
    cont53.ran === true && !(await hasBreakModal()) && res53 === "Total: 1005",
    res53,
  );

  // =========================================================================
  // T54: Normal Design Mode editor typing/pasting (`hostRewrite: false`) updates doc.NativeBaseline
  //      before entering Break Mode and pressing Enter
  // =========================================================================
  console.log("\n=== T54: Design Mode user typing/pasting updates NativeBaseline before Break Mode ===");
  // Open ModA with computeBase (4 procedures / FormatLabel included), then in Design Mode edit via
  // Monaco (`setActiveModelText`, NOT `api.writeModule`) to remove FormatLabel and add header lines,
  // wait for the 400ms Design Mode writeback timer (`hostRewrite: false`), press F5, and press Enter!
  const designTyped54 = [
    "Option Explicit",
    "' header comment added by user typing in Design Mode",
    "",
    "Public gResult As String",
    "",
    "Public Sub RunDemo()",
    "    Dim result As Long",
    "    result = ComputeSubtotal(100)",
    '    gResult = "Total: " & result',
    "End Sub",
    "",
    "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long",
    "    Dim subtotal As Long",
    "    subtotal = baseVal + 20",
    "    Stop",
    "    subtotal = subtotal + 10",
    "    ComputeSubtotal = subtotal",
    "End Function",
  ].join("\r\n");

  await setActiveModelText(designTyped54);
  await waitFor(
    "T54 Design Mode writeback flushed user paste (`hasUnwrittenEdits === false`)",
    async () => (!(await api.state()).hasUnwrittenEdits ? true : null),
    { budgetMs: 6000 },
  );
  await api.caret(8, { module: MOD_A, project });
  await wait(200);
  await api.command("run");
  await waitFor("T54 paused at Stop (line 15)", async () => (await api.state()).debugMode === "break", { budgetMs: 8000 });
  await waitFor("T54 yellow arrow on line 15", async () => ((await currentYellowLine()) === 15 ? true : null), {
    budgetMs: 4000,
  });

  // Hit Enter at the end of `subtotal = baseVal + 20` (line 14), inserting a blank line above Stop!
  await api.caret(14, { module: MOD_A, project, column: 28 });
  await waitFor("T54 caret at line 14", async () => (await api.state()).caretLine === 14, { budgetMs: 4000 });
  await api.act("press", { key: "Enter" });
  const badgeAfterEnter54 = await waitFor(
    "T54 status-debug shows Paused (Edits staged) (never Paused (Reset needed))",
    async () => {
      const b = await statusDebugInfo();
      return b && b.pending ? b : null;
    },
    { budgetMs: 5000 },
  );
  check(
    "T54a Hitting Enter in Break Mode after Design Mode paste shows 'Paused (Edits staged)', NOT 'Paused (Reset needed)'",
    badgeAfterEnter54.text === "Paused (Edits staged)" &&
      badgeAfterEnter54.pending === "safe" &&
      (await currentYellowLine()) === 16,
    JSON.stringify({ badgeAfterEnter54, yellow: await currentYellowLine() }),
  );

  // Undo the Enter keystroke while still in Break Mode -> returns to clean 'Paused'
  await api.ask(`window.xlideBridge.workspace.activeEditor()?.trigger("t54", "undo", null)`);
  const badgeAfterUndo54 = await waitFor(
    "T54 Undo returns status-debug to clean Paused",
    async () => {
      const b = await statusDebugInfo();
      return b && b.text === "Paused" && !b.pending ? b : null;
    },
    { budgetMs: 5000 },
  );
  check(
    "T54b Undoing Break Mode Enter back to Design Mode paste baseline clears staged state and shifts yellow arrow back to 15",
    badgeAfterUndo54.text === "Paused" && (await currentYellowLine()) === 15,
    JSON.stringify({ badgeAfterUndo54, yellow: await currentYellowLine() }),
  );
  await api.command("reset");
  await waitFor("T54 back to design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });

  // =========================================================================
  // T55: Multi-line paste batch recasing, AdoptLines line-leave sync, Code Style onLineCommit
  //      confinement in Break Mode, 2-space paste + Format Document, and VBE7 symbol-table casing
  // =========================================================================
  console.log("\n=== T55: Multi-line paste ergonomics, AdoptLines line-leave, onLineCommit, & VBE7 casing ===");
  const pasteBase55 = [
    "Option Explicit",
    "",
    "Public gResult As String",
    "",
    "Public Sub HelperLowerValue(ByVal value As Long)",
    "    Debug.Print value",
    "End Sub",
    "",
    "Public Sub RunDemo()",
    "    Dim result As Long",
    "    result = ComputeSubtotal(100)",
    '    gResult = "Total: " & result',
    "End Sub",
    "",
    "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long",
    "    Dim subtotal As Long",
    "    subtotal = baseVal + 20",
    "    Stop",
    "    subtotal = subtotal + 10",
    "    ComputeSubtotal = subtotal",
    "End Function",
  ].join("\r\n");

  async function pasteAtRange55(startLine, startCol, endLine, endCol, text) {
    await api.ask(`(() => {
      const ed = window.xlideBridge.workspace.activeEditor();
      ed.focus();
      ed.setSelection({
        startLineNumber: ${startLine},
        startColumn: ${startCol},
        endLineNumber: ${endLine},
        endColumn: ${endCol},
      });
      ed.trigger("keyboard", "paste", { text: ${JSON.stringify(text)} });
      return true;
    })()`);
  }

  async function resetToPasteBreak55() {
    if (await hasBreakModal()) {
      await clickKeepDebugging();
      await wait(150);
    }
    if ((await api.state()).debugMode !== "design") {
      await api.command("reset");
      await waitFor("T55 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    }
    await api.writeModule(MOD_A, pasteBase55, project);
    await api.writeModule(MOD_B, BASE_B, project);
    await api.pane("open", { module: MOD_A, project });
    await waitFor("T55 MOD_A open", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
    await api.caret(10, { module: MOD_A, project });
    await wait(150);
    await api.command("run");
    await waitFor("T55 break", async () => (await api.state()).debugMode === "break", { budgetMs: 8000 });
  }

  // T55a: Multi-line LF paste with lowercase 'dim bonus as long' on line 2 and unspaced 'bonus = 5*2' on line 3
  await resetToPasteBreak55();
  const maxCol19_55 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(19)`);
  await pasteAtRange55(
    18,
    1,
    19,
    maxCol19_55,
    [
      "    ' pasted calculation block",
      "    dim bonus as long",
      "    bonus = 5*2",
      "    'Stop",
      "    subtotal = subtotal * 2 + bonus",
    ].join("\n"),
  );
  const recasedLine19_55 = await waitFor(
    "T55a multi-line paste batch recased line 2 ('Dim bonus As Long')",
    async () => {
      const l = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineContent(19)`);
      return l === "    Dim bonus As Long" ? l : null;
    },
    { budgetMs: 3000 },
  );
  check("T55a Multi-line paste canonical-cased line 2 ('Dim bonus As Long') while deferred in Break Mode", recasedLine19_55 === "    Dim bonus As Long");

  // Park caret right on line 20 ('    bonus = 5*2') across F8 + subsequent line-leave!
  await api.caret(20, { module: MOD_A, project });
  await wait(150);
  const step55a = await api.command("stepInto");
  const cleanAfterStep55 = await waitFor(
    "T55a #status-debug immediately returns to clean 'Paused' after F8",
    async () => {
      const b = await statusDebugInfo();
      return b && b.text === "Paused" && !b.pending ? b : null;
    },
    { budgetMs: 3000 },
  );
  await api.caret(23, { module: MOD_A, project });
  const adoptedLine20_55 = await waitFor(
    "T55a line 20 adopted VBE spacing '    bonus = 5 * 2' on line leave",
    async () => {
      const l = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineContent(20)`);
      return l === "    bonus = 5 * 2" ? l : null;
    },
    { budgetMs: 3000 },
  );
  await wait(300);
  const stillCleanAfterLeave55 = await statusDebugInfo();
  check(
    "T55b Caret on unspaced pasted line cleared to 'Paused' on F8 and adopted VBE spacing on line-leave without dirtying status",
    step55a.ran === true &&
      cleanAfterStep55.text === "Paused" &&
      adoptedLine20_55 === "    bonus = 5 * 2" &&
      stillCleanAfterLeave55?.text === "Paused" &&
      !stillCleanAfterLeave55?.pending,
    JSON.stringify({ adoptedLine20_55, stillCleanAfterLeave55 }),
  );

  // T55c: Code Style `align-declarations` onLineCommit enabled while pressing Enter in Break Mode
  await resetToPasteBreak55();
  await api.settings({
    codeStyle: {
      enabled: true,
      autoStyle: {
        onLineCommit: true,
        lineCommitRules: ["align-declarations", "operator-spacing", "keyword-case"],
      },
    },
  });
  try {
    const col16_55 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(16)`);
    await api.ask(`(() => {
      const ed = window.xlideBridge.workspace.activeEditor();
      ed.focus();
      ed.setPosition({ lineNumber: 16, column: ${col16_55} });
    })()`);
    await api.type("\ndim extraBonus as long\nextraBonus=3*5");
    await wait(400);
    const line16After55 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineContent(16)`);
    const line17After55 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineContent(17)`);
    const badge55c = await statusDebugInfo();
    const step55c = await api.command("stepInto");
    check(
      "T55c Code Style onLineCommit in Break Mode left existing 'Dim subtotal As Long' untouched and committed cleanly",
      line16After55 === "    Dim subtotal As Long" &&
        line17After55.trim() === "Dim extraBonus As Long" &&
        badge55c?.pending === "safe" &&
        step55c.ran === true &&
        !(await hasBreakModal()),
      JSON.stringify({ line16After55, line17After55, badge55c }),
    );
  } finally {
    await api.settings({
      codeStyle: {
        enabled: true,
        autoStyle: { onLineCommit: false, lineCommitRules: [] },
      },
    });
  }

  // T55d: Whole-function 2-space paste -> Format Document -> Safe Edit-and-Continue
  await resetToPasteBreak55();
  const endCol21_55 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(21)`);
  await pasteAtRange55(
    15,
    1,
    21,
    endCol21_55,
    [
      "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long",
      "  Dim subtotal As Long",
      "  subtotal = baseVal + 20",
      "  Dim bonus As Long",
      "  bonus = 7",
      "  'Stop",
      "  subtotal = subtotal * 2 + bonus",
      "  ComputeSubtotal = subtotal",
      "End Function",
    ].join("\n"),
  );
  const badgeBeforeFmt55 = await waitFor(
    "T55d 2-space whole-function paste warns Reset needed before formatting",
    async () => {
      const b = await statusDebugInfo();
      return b && b.pending === "reset" ? b : null;
    },
    { budgetMs: 3000 },
  );
  await api.ask(`window.xlideBridge.workspace.activeEditor().getAction("editor.action.formatDocument")?.run()`);
  const badgeAfterFmt55 = await waitFor(
    "T55d Format Document downgrades 2-space paste from Reset needed to Safe Edits staged",
    async () => {
      const b = await statusDebugInfo();
      return b && b.pending === "safe" ? b : null;
    },
    { budgetMs: 4000 },
  );
  const cont55d = await api.command("run");
  await waitFor("T55d design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
  const out55d = await evalImmediate(`? ${MOD_A}.gResult`);
  check(
    "T55d 2-space whole-function paste + Format Document + F5 executed cleanly (Total: 247)",
    badgeBeforeFmt55.pending === "reset" && badgeAfterFmt55.pending === "safe" && cont55d.ran === true && out55d === "Total: 247",
    out55d,
  );

  // T55e: VBE7 global symbol-table casing ('Dim Value As Long' vs 'ByVal value As Long') follow-up edit stays Safe
  await resetToPasteBreak55();
  const max19e_55 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(19)`);
  await pasteAtRange55(
    18,
    1,
    19,
    max19e_55,
    ["    Dim Value As Long", "    Value = 9", "    'Stop", "    subtotal = subtotal + Value"].join("\n"),
  );
  await wait(300);
  const step55e = await api.command("stepInto");
  await waitFor("T55e step landed on line 21", async () => ((await currentYellowLine()) === 21 ? true : null), {
    budgetMs: 4000,
  });
  await typeCharAtEndOfLine(21, " * 2");
  const badge55e = await waitFor(
    "T55e follow-up edit stays Safe despite VBE7 'value' vs 'Value' symbol casing",
    async () => {
      const b = await statusDebugInfo();
      return b && b.pending === "safe" ? b : null;
    },
    { budgetMs: 3000 },
  );
  const cont55e = await api.command("run");
  await waitFor("T55e design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
  const out55e = await evalImmediate(`? ${MOD_A}.gResult`);
  check(
    "T55e Follow-up edit after VBE7 'value'/'Value' symbol-table recase stayed Safe and produced Total: 138",
    step55e.ran === true && badge55e.pending === "safe" && cont55e.ran === true && out55e === "Total: 138",
    out55e,
  );

  // =========================================================================
  // T56: Multi-cursor multi-line paste + Undo/Redo & deferred local F2 Rename
  // =========================================================================
  console.log("\n=== T56: Multi-cursor multi-line paste + Undo/Redo & deferred local F2 Rename ===");
  await resetToPasteBreak55();
  await api.ask(`(() => {
    const ed = window.xlideBridge.workspace.activeEditor();
    const m = ed.getModel();
    const c17 = m.getLineMaxColumn(17);
    const c19 = m.getLineMaxColumn(19);
    ed.focus();
    ed.setSelections([
      { selectionStartLineNumber: 17, selectionStartColumn: c17, positionLineNumber: 17, positionColumn: c17 },
      { selectionStartLineNumber: 19, selectionStartColumn: c19, positionLineNumber: 19, positionColumn: c19 },
    ]);
    ed.trigger("keyboard", "paste", { text: " + 1\\n    ' multi-cursor note\\n    subtotal = subtotal + 2" });
  })()`);
  const yellowAfterMc56 = await waitFor(
    "T56a yellow arrow shifted from 18 -> 20 after multi-cursor paste inserted 2 lines above Stop",
    async () => ((await currentYellowLine()) === 20 ? 20 : null),
    { budgetMs: 3000 },
  );
  await api.ask(`window.xlideBridge.workspace.activeEditor().trigger("t56", "undo", null)`);
  const cleanAfterMcUndo56 = await waitFor(
    "T56a single Undo of multi-cursor paste restored clean 'Paused' and yellow line 18",
    async () => {
      const b = await statusDebugInfo();
      return b && b.text === "Paused" && !b.pending && (await currentYellowLine()) === 18 ? true : null;
    },
    { budgetMs: 3000 },
  );
  await api.ask(`window.xlideBridge.workspace.activeEditor().trigger("t56", "redo", null)`);
  await wait(250);
  await api.command("stepInto");
  await wait(250);
  await api.command("run");
  await waitFor("T56a design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
  const out56a = await evalImmediate(`? ${MOD_A}.gResult`);
  check(
    "T56a Multi-cursor 3-line paste shifted yellow line to 20, undid atomically, and executed Redo cleanly (Total: 133)",
    yellowAfterMc56 === 20 && cleanAfterMcUndo56 === true && out56a === "Total: 133",
    out56a,
  );

  // T56b: Ctrl+/ Comment Line + Copy Line Down + deferred local F2 Rename while paused
  await resetToPasteBreak55();
  await api.caret(18, { module: MOD_A, project });
  await api.ask(`window.xlideBridge.workspace.activeEditor().getAction("editor.action.commentLine")?.run()`);
  await api.caret(19, { module: MOD_A, project });
  await api.ask(`window.xlideBridge.workspace.activeEditor().getAction("editor.action.copyLinesDownAction")?.run()`);
  await pasteAtRange55(18, 1, 18, 1, "    Dim tempBonus As Long\n    tempBonus = 4\n");
  await pasteAtRange55(21, 1, 21, 1, "    subtotal = subtotal + tempBonus\n");
  await wait(350);
  const renameRes56 = await api.ask(`(async () => {
    const m = window.xlideBridge.workspace.activeEditor().getModel();
    const txt = m.getValue();
    const idx = txt.indexOf("tempBonus");
    return await new Promise((resolve) => {
      const id = 95601;
      const handler = (ev) => {
        const msg = typeof ev.data === "string" ? JSON.parse(ev.data) : ev.data;
        if (msg && msg.type === "renameResult" && msg.id === id) {
          window.chrome.webview.removeEventListener("message", handler);
          resolve(msg);
        }
      };
      window.chrome.webview.addEventListener("message", handler);
      window.chrome.webview.postMessage({
        type: "rename",
        id,
        offset: idx + 2,
        newName: "finalBonus",
      });
      setTimeout(() => {
        window.chrome.webview.removeEventListener("message", handler);
        resolve({ timeout: true });
      }, 5000);
    });
  })()`);
  await wait(300);
  const textAfterRename56 = await activeModelText();
  const natBeforeCont56 = (await api.readModule(MOD_A, project)).text ?? "";
  const cont56b = await api.command("run");
  await waitFor("T56b design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
  const out56b = await evalImmediate(`? ${MOD_A}.gResult`);
  check(
    "T56b Ctrl+/ Comment Line + Copy Line Down + deferred local F2 Rename stayed deferred until F5 and executed (Total: 144)",
    cont56b.ran === true &&
      !(await hasBreakModal()) &&
      !renameRes56.refused &&
      textAfterRename56.includes("Dim finalBonus As Long") &&
      !natBeforeCont56.includes("finalBonus") &&
      out56b === "Total: 144",
    `out=${out56b}, rename=${JSON.stringify(renameRes56)}`,
  );

  // =========================================================================
  // T57: Locals inline assignment guard against uncommitted deferred declarations
  // =========================================================================
  console.log("\n=== T57: Locals inline assignment guard against uncommitted deferred declarations ===");
  await resetToPasteBreak55();
  const max19_57 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(19)`);
  await pasteAtRange55(
    18,
    1,
    19,
    max19_57,
    ["    Dim bonus As Long", "    bonus = 25", "    'Stop", "    subtotal = subtotal + bonus"].join("\n"),
  );
  await wait(350);

  async function setLocalWait57(id, expression, value) {
    return await api.ask(`(async () => {
      return await new Promise((resolve) => {
        const handler = (ev) => {
          const msg = typeof ev.data === "string" ? JSON.parse(ev.data) : ev.data;
          if (msg && msg.type === "setLocalValueResult" && msg.id === ${id}) {
            window.chrome.webview.removeEventListener("message", handler);
            resolve(msg);
          }
        };
        window.chrome.webview.addEventListener("message", handler);
        window.chrome.webview.postMessage({
          type: "setLocalValue",
          id: ${id},
          expression: ${JSON.stringify(expression)},
          value: ${JSON.stringify(value)},
        });
        setTimeout(() => {
          window.chrome.webview.removeEventListener("message", handler);
          resolve({ ok: false, error: "timeout" });
        }, 5000);
      });
    })()`);
  }

  const blockedLocal57 = await setLocalWait57(95701, "subtotal", "bonus + 500");
  const localsAfterBlocked57 = (await api.locals())?.rows ?? [];
  check(
    "T57a Locals inline edit referencing uncommitted 'bonus' refused cleanly without allocating phantom Variant local",
    blockedLocal57.ok === false &&
      String(blockedLocal57.error ?? "").includes("bonus") &&
      !localsAfterBlocked57.some((r) => String(r.expression).toLowerCase() === "bonus"),
    JSON.stringify(blockedLocal57),
  );
  const okLocal57 = await setLocalWait57(95702, "subtotal", "500");
  const cont57 = await api.command("run");
  await waitFor("T57 design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
  const out57 = await evalImmediate(`? ${MOD_A}.gResult`);
  check(
    "T57b Literal Locals assignment 'subtotal = 500' + F5 committed 'Dim bonus As Long' without Reset (Total: 525)",
    okLocal57.ok === true && cont57.ran === true && !(await hasBreakModal()) && out57 === "Total: 525",
    out57,
  );

  // =========================================================================
  // T58: Recursive 4-frame call stack multi-line paste adding Dim at base case
  // =========================================================================
  console.log("\n=== T58: Recursive 4-frame call stack multi-line paste adding Dim at base case ===");
  const recCode58 = [
    "Option Explicit",
    "",
    "Public gRec As Long",
    "",
    "Public Sub RunRec()",
    "    gRec = AccumRec(4)",
    "End Sub",
    "",
    "Public Function AccumRec(ByVal n As Long) As Long",
    "    If n <= 1 Then",
    "        Stop",
    "        AccumRec = 10",
    "        Exit Function",
    "    End If",
    "    AccumRec = n + AccumRec(n - 1)",
    "End Function",
  ].join("\r\n");
  await api.writeModule(MOD_A, recCode58, project);
  await api.pane("open", { module: MOD_A, project });
  await api.caret(6, { module: MOD_A, project });
  await wait(150);
  await api.command("run");
  await waitFor("T58 break at n=1", async () => (await api.state()).debugMode === "break", { budgetMs: 6000 });
  const max12_58 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(12)`);
  await pasteAtRange55(
    11,
    1,
    12,
    max12_58,
    ["        Dim recBonus As Long", "        recBonus = 50", "        AccumRec = 10 + recBonus"].join("\n"),
  );
  await wait(300);
  const cont58 = await api.command("run");
  await waitFor("T58 design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
  const recVal58 = await evalImmediate(`? ${MOD_A}.gRec`);
  check(
    "T58 Multi-line paste adding Dim inside 4-deep recursive function unwound all 4 active frames without Reset (gRec = 69)",
    cont58.ran === true && !(await hasBreakModal()) && recVal58 === "69",
    recVal58,
  );

  // =========================================================================
  // T59: 60-step seeded PRNG stateful monkey fuzzer in one continuous Break Mode session
  // =========================================================================
  console.log("\n=== T59: 60-step seeded PRNG stateful monkey fuzzer in one continuous Break Mode session ===");
  const fuzzBase59 = [
    "Option Explicit",
    "",
    "Public gFuzzOut As Long",
    "",
    "Public Sub RunFuzz()",
    "    Dim acc As Long",
    "    Dim stepIdx As Long",
    "    acc = 10",
    "    Stop",
    "    For stepIdx = 1 To 40",
    "        acc = acc + 1",
    "        acc = acc + 2",
    "    Next stepIdx",
    "    gFuzzOut = acc",
    "End Sub",
  ].join("\r\n");
  await api.writeModule(MOD_A, fuzzBase59, project);
  await api.writeModule(MOD_B, BASE_B, project);
  await api.pane("open", { module: MOD_A, project });
  await api.caret(6, { module: MOD_A, project });
  await wait(150);
  await api.command("run");
  await waitFor("T59 break", async () => (await api.state()).debugMode === "break", { budgetMs: 6000 });
  await api.command("stepInto");
  await wait(150);
  await api.command("stepInto");
  await wait(200);

  function mulberry32(seed) {
    let a = seed >>> 0;
    return function () {
      a |= 0;
      a = (a + 0x6d2b79f5) | 0;
      let t = Math.imul(a ^ (a >>> 15), 1 | a);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  const rng59 = mulberry32(0x607beef);
  const uncommittedVars59 = new Set();
  const committedVars59 = new Set();
  let varSeq59 = 0;
  let hoverId59 = 95900;
  const fuzzFailures59 = [];

  for (let step = 1; step <= 60; step++) {
    const roll = Math.floor(rng59() * 7);

    if (roll === 0 && committedVars59.size + uncommittedVars59.size < 14) {
      const vName = `fz${++varSeq59}`;
      const yLine = (await currentYellowLine()) ?? 11;
      const insertAt = yLine + 1;
      await pasteAtRange55(
        insertAt,
        1,
        insertAt,
        1,
        `        ' fuzz paste ${step}\n        dim ${vName} as long\n        ${vName} = ${step}*2\n        acc = acc + ${vName} - ${vName}\n`,
      );
      uncommittedVars59.add(vName);
      await wait(240);
    } else if (roll === 1) {
      const target = uncommittedVars59.size > 0 ? [...uncommittedVars59][0] : "acc";
      const hid = ++hoverId59;
      await api.ask(`(async () => {
        const m = window.xlideBridge.workspace.activeEditor().getModel();
        const txt = m.getValue();
        const idx = txt.indexOf(${JSON.stringify(target)});
        if (idx < 0) return null;
        return await new Promise((resolve) => {
          const handler = (ev) => {
            const msg = typeof ev.data === "string" ? JSON.parse(ev.data) : ev.data;
            if (msg && msg.type === "hoverResult" && msg.id === ${hid}) {
              window.chrome.webview.removeEventListener("message", handler);
              resolve(msg.hover ?? null);
            }
          };
          window.chrome.webview.addEventListener("message", handler);
          window.chrome.webview.postMessage({ type: "requestHover", id: ${hid}, offset: idx + 1, length: txt.length });
          setTimeout(() => { window.chrome.webview.removeEventListener("message", handler); resolve(null); }, 3000);
        });
      })()`);
      await wait(60);
    } else if (roll === 2) {
      const beforeTxt = await activeModelText();
      await pasteAtRange55(2, 1, 2, 1, `Public gTempReset${step} As Long\n`);
      const bReset = await waitFor(
        `T59 step ${step} reset badge`,
        async () => {
          const b = await statusDebugInfo();
          return b && b.pending === "reset" ? b : null;
        },
        { budgetMs: 3000 },
      );
      if (bReset?.pending !== "reset") {
        fuzzFailures59.push(`step ${step}: expected reset badge, got ${JSON.stringify(bReset)}`);
      }
      await api.ask(`window.xlideBridge.workspace.activeEditor().trigger("t59", "undo", null)`);
      await wait(200);
      if (norm(await activeModelText()) !== norm(beforeTxt)) {
        await api.ask(`window.xlideBridge.workspace.activeEditor().trigger("t59", "undo", null)`);
        await wait(160);
      }
    } else if (roll === 3) {
      if (uncommittedVars59.size > 0) {
        const uv = [...uncommittedVars59][0];
        const res = await setLocalWait57(++hoverId59, "acc", `${uv} + 10`);
        if (res.ok !== false) {
          fuzzFailures59.push(`step ${step}: expected Locals refusal for uncommitted ${uv}, got ${JSON.stringify(res)}`);
        }
      } else {
        const curRows = (await api.locals())?.rows ?? [];
        const accRow = curRows.find((r) => r.expression === "acc");
        const nextVal = (Number(accRow?.value) || 10) + 1;
        const res = await setLocalWait57(++hoverId59, "acc", String(nextVal));
        if (res.ok !== true) {
          fuzzFailures59.push(`step ${step}: expected Locals literal edit ok, got ${JSON.stringify(res)}`);
        }
      }
    } else if (roll === 4) {
      await api.pane("open", { module: MOD_B, project });
      await waitFor("T59 MOD_B active", async () => (await api.state()).shownModule === MOD_B, { budgetMs: 4000 });
      await pasteAtRange55(6, 1, 6, 1, `    ' sib touch ${step}\n`);
      await wait(140);
      await api.pane("open", { module: MOD_A, project });
      await waitFor("T59 MOD_A active", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 4000 });
    } else if (roll === 5) {
      const lc = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineCount()`);
      await api.caret(Math.max(1, Math.min(lc, 5 + (step % 10))), { module: MOD_A, project });
      await wait(90);
      await api.caret(Math.max(1, Math.min(lc, 8 + (step % 8))), { module: MOD_A, project });
      await wait(90);
    } else {
      const st = await api.command("stepInto");
      if (!st.ran || (await hasBreakModal())) {
        fuzzFailures59.push(`step ${step}: stepInto failed or raised modal (${JSON.stringify(st)})`);
        break;
      }
      for (const uv of uncommittedVars59) committedVars59.add(uv);
      uncommittedVars59.clear();
      await wait(220);
      const bAfter = await statusDebugInfo();
      if (bAfter?.pending) {
        fuzzFailures59.push(`step ${step}: expected clean Paused after F8 commit, got ${JSON.stringify(bAfter)}`);
      }
    }

    const modeNow = (await api.state()).debugMode;
    if (modeNow !== "break") {
      fuzzFailures59.push(`step ${step} (roll=${roll}): unexpectedly left Break Mode -> ${modeNow}`);
      break;
    }
    const dlgs = await nativeDialogs();
    if (dlgs.length > 0) {
      fuzzFailures59.push(`step ${step}: native dialog leaked: ${JSON.stringify(dlgs)}`);
      break;
    }
    const yNow = await currentYellowLine();
    if (yNow) {
      const yText = String(
        await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineContent(${yNow})`),
      ).trim();
      if (yText.length === 0 || yText.startsWith("'") || /^dim\s/i.test(yText)) {
        fuzzFailures59.push(`step ${step}: yellow line ${yNow} landed on non-executable line '${yText}'`);
      }
    }
    const locRows = (await api.locals())?.rows ?? [];
    for (const uv of uncommittedVars59) {
      if (locRows.some((r) => String(r.expression).toLowerCase() === uv.toLowerCase())) {
        fuzzFailures59.push(`step ${step}: uncommitted var ${uv} leaked into native VBE Locals`);
      }
    }
    for (const cv of committedVars59) {
      const found = locRows.find((r) => String(r.expression).toLowerCase() === cv.toLowerCase());
      if (found && /variant/i.test(String(found.type ?? found.kind ?? ""))) {
        fuzzFailures59.push(`step ${step}: committed Long var ${cv} corrupted into Variant (${JSON.stringify(found)})`);
      }
    }
  }

  check(
    `T59a 60-step seeded PRNG monkey fuzzer preserved all 6 invariants across ${committedVars59.size + uncommittedVars59.size} pasted locals`,
    fuzzFailures59.length === 0,
    fuzzFailures59.slice(0, 5).join(" | "),
  );
  const finish59 = await api.command("run");
  await waitFor("T59 design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
  await assertFullParity("T59b 4-way parity on MOD_A after 60-step monkey fuzz", MOD_A);
  await assertFullParity("T59c 4-way parity on MOD_B after 60-step monkey fuzz", MOD_B);
  const parityAll59 = await api.parityAll();
  check("T59d Final F5 after 60-step monkey fuzz kept parityAll agreed across all open panes", finish59.ran === true && parityAll59?.agreed === true);

  // =========================================================================
  // T60: Code Style Format-on-Save & Quick Fix Declare-Variable with align-declarations in Break Mode
  // =========================================================================
  console.log("\n=== T60: Code Style Format-on-Save & Quick Fix align-declarations in Break Mode ===");
  const unformattedBase60 = [
    "Option Explicit",
    "",
    "Public gResult As String",
    "",
    "Public Sub RunDemo()",
    "    Dim result As Long",
    "    result = ComputeSubtotal(100)",
    '    gResult = "Total: " & result',
    "End Sub",
    "",
    "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long",
    "  Dim subtotal As Long",
    "  subtotal = baseVal + 20",
    "  Stop",
    "  subtotal = subtotal + 10",
    "  ComputeSubtotal = subtotal",
    "End Function",
  ].join("\r\n");

  await api.settings({
    codeStyle: {
      enabled: true,
      rules: {
        "align-declarations": { enabled: true, options: { style: "column" } },
      },
      autoStyle: {
        formatOnSave: true,
        onQuickFix: true,
      },
    },
  });
  try {
    // T60a: Ctrl+S with Format-on-Save enabled while paused in Break Mode commits safe edit and saves without Reset!
    await api.writeModule(MOD_A, unformattedBase60, project);
    await api.pane("open", { module: MOD_A, project });
    await waitFor("T60a MOD_A open", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
    await api.caret(7, { module: MOD_A, project });
    await wait(150);
    await api.command("run");
    await waitFor("T60a break", async () => (await api.state()).debugMode === "break", { budgetMs: 8000 });

    const max15_60 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(15)`);
    await pasteAtRange55(15, 1, 15, max15_60, "  subtotal = subtotal + 25");
    await wait(300);
    const save60a = await api.command("save");
    await wait(450);
    const modeAfterSave60a = (await api.state()).debugMode;
    const natAfterSave60a = (await api.readModule(MOD_A, project)).text ?? "";
    const cont60a = await api.command("run");
    await waitFor("T60a design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    const out60a = await evalImmediate(`? ${MOD_A}.gResult`);
    check(
      "T60a Ctrl+S with Format-on-Save enabled while paused skipped whole-file reformat, saved without Reset, and executed Total: 145",
      save60a.ran === true &&
        !(await hasBreakModal()) &&
        modeAfterSave60a === "break" &&
        natAfterSave60a.includes("subtotal = subtotal + 25") &&
        cont60a.ran === true &&
        out60a === "Total: 145",
      JSON.stringify({ save60a, modeAfterSave60a, out60a }),
    );

    // T60b: Quick Fix "Declare variable" with align-declarations + onQuickFix enabled while paused in Break Mode!
    await resetToPasteBreak55();
    const max19_60b = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(19)`);
    await pasteAtRange55(
      18,
      1,
      19,
      max19_60b,
      ["    quickBonus = 17", "    'Stop", "    subtotal = subtotal + quickBonus"].join("\n"),
    );
    const quickFixList60 = await waitFor(
      "T60b Declare variable Quick Fix offered for undeclared quickBonus",
      async () => {
        const res = await api.act("problemFixes", { module: MOD_A, project: projectName, line: 18, column: 6 });
        const titles = Array.isArray(res?.data) ? res.data : [];
        const match = titles.find((t) => /declare.*quickBonus/i.test(String(t)));
        return match ?? null;
      },
      { budgetMs: 8000 },
    );
    const ranFix60 = await api.act("problemFixes", {
      module: MOD_A,
      project: projectName,
      line: 18,
      column: 6,
      title: quickFixList60,
    });
    await wait(350);
    const textAfterFix60 = await activeModelText();
    const dimSubtotalLine60 = textAfterFix60
      .replace(/\r\n/g, "\n")
      .split("\n")
      .find((l) => /Dim subtotal/i.test(l));
    const badge60b = await statusDebugInfo();
    const cont60b = await api.command("run");
    await waitFor("T60b design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    const out60b = await evalImmediate(`? ${MOD_A}.gResult`);
    check(
      "T60b Quick Fix 'Declare variable' with align-declarations onQuickFix left existing 'Dim subtotal As Long' untouched, stayed Safe, and ran Total: 137",
      ranFix60?.did === true &&
        /Dim quickBonus\b/i.test(textAfterFix60) &&
        dimSubtotalLine60 === "    Dim subtotal As Long" &&
        badge60b?.pending === "safe" &&
        cont60b.ran === true &&
        !(await hasBreakModal()) &&
        out60b === "Total: 137",
      JSON.stringify({ quickFixList60, dimSubtotalLine60, badge60b, out60b }),
    );
  } finally {
    await api.settings({
      codeStyle: {
        enabled: true,
        rules: { "align-declarations": { enabled: false } },
        autoStyle: { formatOnSave: false, onQuickFix: false },
      },
    });
  }

  // =========================================================================
  // T61: Commenting out Stop advances yellow arrow down + Runtime Error Break Mode recovery
  // =========================================================================
  console.log("\n=== T61: Commented-out Stop yellow-arrow advancement & Runtime Error Break Mode recovery ===");
  await resetToPasteBreak55();
  // Stop is on line 18, `subtotal = subtotal + 10` is on line 19.
  await waitFor("T61a paused on Stop (line 18)", async () => ((await currentYellowLine()) === 18 ? true : null), {
    budgetMs: 4000,
  });
  await api.caret(18, { module: MOD_A, project });
  await api.ask(`window.xlideBridge.workspace.activeEditor().getAction("editor.action.commentLine")?.run()`);
  const yellowOnNextStmt61 = await waitFor(
    "T61a commenting out Stop advances yellow arrow down to line 19 (subtotal = subtotal + 10)",
    async () => ((await currentYellowLine()) === 19 ? 19 : null),
    { budgetMs: 4000 },
  );
  await api.ask(`window.xlideBridge.workspace.activeEditor().trigger("t61", "undo", null)`);
  const yellowRestored61 = await waitFor(
    "T61a Undo restores yellow arrow back to Stop (line 18)",
    async () => ((await currentYellowLine()) === 18 ? 18 : null),
    { budgetMs: 4000 },
  );
  await api.ask(`window.xlideBridge.workspace.activeEditor().trigger("t61", "redo", null)`);
  const yellowRedo61 = await waitFor(
    "T61a Redo moves yellow arrow back down to line 19",
    async () => ((await currentYellowLine()) === 19 ? 19 : null),
    { budgetMs: 4000 },
  );
  const step61a = await api.command("stepInto");
  const yellowAfterStep61 = await waitFor(
    "T61a F8 executed line 19 and stepped onto line 20 (ComputeSubtotal = subtotal)",
    async () => ((await currentYellowLine()) === 20 ? 20 : null),
    { budgetMs: 5000 },
  );
  const cont61a = await api.command("run");
  await waitFor("T61a design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
  const out61a = await evalImmediate(`? ${MOD_A}.gResult`);
  check(
    "T61a Commenting out Stop moved yellow arrow down to line 19, Undo/Redo tracked cleanly, and F8+F5 produced Total: 130",
    yellowOnNextStmt61 === 19 &&
      yellowRestored61 === 18 &&
      yellowRedo61 === 19 &&
      step61a.ran === true &&
      yellowAfterStep61 === 20 &&
      cont61a.ran === true &&
      out61a === "Total: 130",
    JSON.stringify({ yellowOnNextStmt61, yellowRestored61, yellowRedo61, yellowAfterStep61, out61a }),
  );

  // T61b: Runtime Error Break Mode (Err 11 Division by zero -> click Debug -> fix crashing line -> F5!)
  const divZeroCode61 = [
    "Option Explicit",
    "",
    "Public gResult As String",
    "",
    "Public Sub RunDivZero()",
    "    Dim baseVal As Long",
    "    Dim divisor As Long",
    "    Dim ans As Long",
    "    baseVal = 100",
    "    divisor = 0",
    "    ans = baseVal / divisor",
    '    gResult = "Div: " & ans',
    "End Sub",
  ].join("\r\n");
  await api.writeModule(MOD_A, divZeroCode61, project);
  await api.pane("open", { module: MOD_A, project });
  await waitFor("T61b MOD_A open", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
  await api.caret(6, { module: MOD_A, project });
  await wait(150);
  await api.command("run");
  const errDlg61 = await waitFor(
    "T61b VBA runtime error dialog appeared",
    async () => {
      const dlgs = (await api.dialogs()).dialogs ?? [];
      return dlgs.find((d) => (d.buttons ?? []).some((b) => /^debug$/i.test(String(b)))) ?? null;
    },
    { budgetMs: 8000 },
  );
  await api.dismiss("Debug");
  await waitFor("T61b entered Break Mode via Debug button", async () => (await api.state()).debugMode === "break", {
    budgetMs: 8000,
  });
  const errYellow61 = await waitFor(
    "T61b yellow arrow on crashing line 11 (ans = baseVal / divisor)",
    async () => ((await currentYellowLine()) === 11 ? 11 : null),
    { budgetMs: 5000 },
  );
  // Patch the crashing line itself while stopped on it!
  const max11_61 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(11)`);
  await pasteAtRange55(11, 1, 11, max11_61, "    ans = baseVal / 2");
  const badge61b = await waitFor(
    "T61b status-debug shows Safe edits staged on crashing line",
    async () => {
      const b = await statusDebugInfo();
      return b && b.pending === "safe" ? b : null;
    },
    { budgetMs: 4000 },
  );
  const cont61b = await api.command("run");
  await waitFor("T61b finished in Design Mode", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
  const out61b = await evalImmediate(`? ${MOD_A}.gResult`);
  check(
    "T61b Runtime error (Err 11) -> Debug -> live patch of crashing line -> F5 executed fixed line (Div: 50)",
    Boolean(errDlg61) &&
      errYellow61 === 11 &&
      badge61b?.pending === "safe" &&
      cont61b.ran === true &&
      !(await hasBreakModal()) &&
      out61b === "Div: 50",
    JSON.stringify({ errYellow61, badge61b, out61b }),
  );
  await assertFullParity("T61c 4-way parity after Runtime Error Break Mode recovery", MOD_A);

  // =========================================================================
  // T62: Class Module (Property Get/Let + Me), Worksheet Document Module (Sheet1), & UserForm Face-Switch
  // =========================================================================
  console.log("\n=== T62: Class Module, Worksheet Document Module (Sheet1), & UserForm Code/Designer Face-Switch ===");
  const CLS_62 = "BreakClassProbe";
  const FRM_62 = "BreakFaceForm";
  const origSheet1_62 = (await api.readModule("Sheet1", project)).text ?? "";
  try {
    // T62a: Class Module with Property Let/Get + Me + deferred Dim + hover + Edit-and-Continue
    await api.component("add", { kind: "class", name: CLS_62, project });
    await api.writeModule(
      CLS_62,
      [
        "Option Explicit",
        "",
        "Private mVal As Long",
        "",
        "Public Property Let Value(ByVal rhs As Long)",
        "    mVal = rhs",
        "End Property",
        "",
        "Public Property Get Value() As Long",
        "    Stop",
        "    Value = mVal",
        "End Property",
      ].join("\r\n"),
      project,
    );
    await api.writeModule(
      MOD_A,
      [
        "Option Explicit",
        "",
        "Public gClassOut As Long",
        "",
        "Public Sub RunClassProbe()",
        "    Dim obj As BreakClassProbe",
        "    Set obj = New BreakClassProbe",
        "    obj.Value = 100",
        "    gClassOut = obj.Value",
        "End Sub",
      ].join("\r\n"),
      project,
    );
    await api.pane("open", { module: MOD_A, project });
    await waitFor("T62a MOD_A open", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
    await api.caret(6, { module: MOD_A, project });
    await wait(150);
    await api.command("run");
    await waitFor(
      "T62a paused inside Class Module BreakClassProbe",
      async () => {
        const s = await api.state();
        return s.debugMode === "break" && s.shownModule === CLS_62;
      },
      { budgetMs: 8000 },
    );
    const max11_62 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(11)`);
    await pasteAtRange55(
      10,
      1,
      11,
      max11_62,
      ["    Dim clsBonus As Long", "    clsBonus = 7", "    'Stop", "    Value = mVal + clsBonus"].join("\n"),
    );
    const clsYellow62 = await waitFor(
      "T62a Class Module yellow arrow advanced past Dim onto clsBonus = 7 (line 11)",
      async () => ((await currentYellowLine()) === 11 ? 11 : null),
      { budgetMs: 4000 },
    );
    // Hover over uncommitted clsBonus in Property Get to confirm zero stack-frame poisoning in Class Module!
    await api.ask(`(async () => {
      const m = window.xlideBridge.workspace.activeEditor().getModel();
      const txt = m.getValue();
      const idx = txt.indexOf("clsBonus");
      window.chrome.webview.postMessage({ type: "requestHover", id: 96201, offset: idx + 1, length: txt.length });
    })()`);
    await wait(300);
    const cont62a = await api.command("run");
    await waitFor("T62a design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    const out62a = await evalImmediate(`? ${MOD_A}.gClassOut`);
    check(
      "T62a Class Module Property Get multi-line paste + hover + F5 executed cleanly without Reset (gClassOut = 107)",
      clsYellow62 === 11 && cont62a.ran === true && !(await hasBreakModal()) && out62a === "107",
      JSON.stringify({ clsYellow62, out62a }),
    );
    await assertFullParity("T62a2 4-way parity on Class Module BreakClassProbe", CLS_62);

    // T62b: Worksheet Document Module (Sheet1) Break Mode multi-line paste + Edit-and-Continue
    await api.writeModule(
      "Sheet1",
      [
        "Option Explicit",
        "",
        "Public gSheetOut As Long",
        "",
        "Public Sub SheetBreakProbe()",
        "    Dim n As Long",
        "    n = 40",
        "    Stop",
        "    n = n + 5",
        "    gSheetOut = n",
        "End Sub",
      ].join("\r\n"),
      project,
    );
    await api.pane("open", { module: "Sheet1", project });
    await waitFor("T62b Sheet1 open", async () => (await api.state()).shownModule === "Sheet1", { budgetMs: 5000 });
    await api.caret(6, { module: "Sheet1", project });
    await wait(150);
    await api.command("run");
    await waitFor(
      "T62b paused inside Sheet1",
      async () => {
        const s = await api.state();
        return s.debugMode === "break" && s.shownModule === "Sheet1";
      },
      { budgetMs: 8000 },
    );
    const max9_62b = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getLineMaxColumn(9)`);
    await pasteAtRange55(
      8,
      1,
      9,
      max9_62b,
      ["    Dim shBonus As Long", "    shBonus = 11", "    'Stop", "    n = n + shBonus"].join("\n"),
    );
    await wait(300);
    const cont62b = await api.command("run");
    await waitFor("T62b design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    const out62b = await evalImmediate("? Sheet1.gSheetOut");
    check(
      "T62b Worksheet Document Module (Sheet1) multi-line paste + F5 Edit-and-Continue succeeded (gSheetOut = 51)",
      cont62b.ran === true && !(await hasBreakModal()) && out62b === "51",
      out62b,
    );
    await assertFullParity("T62b2 4-way parity on Worksheet Document Module Sheet1", "Sheet1");

    // T62c: UserForm Code <-> Designer face-switch while holding deferred code-behind edits in Break Mode
    await api.component("add", { kind: "form", name: FRM_62, project });
    await api.writeModule(FRM_62, "Option Explicit\r\nPublic Sub FormHelper()\r\n    Debug.Print 1\r\nEnd Sub", project);
    await enterBreakInTargetSub();
    await api.pane("open", { module: FRM_62, project });
    await waitFor("T62c Form code pane open", async () => (await api.state()).shownModule === FRM_62, { budgetMs: 6000 });
    const origFrm62 = await activeModelText();
    await setActiveModelText(origFrm62 + "\r\n\r\nPublic Sub DeferredFormProc()\r\nEnd Sub");
    await wait(350);
    // Switch to Designer face and back to Code face while paused!
    await api.pane("open", { module: FRM_62, project, face: "design" });
    await wait(500);
    await api.pane("open", { module: FRM_62, project });
    await waitFor("T62c returned to Form code pane", async () => (await api.state()).shownModule === FRM_62, {
      budgetMs: 6000,
    });
    const textAfterFaceRoundTrip62 = await activeModelText();
    check(
      "T62c UserForm Code <-> Designer face-switch preserved deferred code-behind edits with ZERO modals",
      !(await hasBreakModal()) &&
        (await api.state()).debugMode === "break" &&
        textAfterFaceRoundTrip62.includes("DeferredFormProc"),
    );
    await api.command("reset");
    await waitFor("T62c design + flush", async () => {
      if ((await api.state()).debugMode !== "design") return false;
      return ((await api.readModule(FRM_62, project)).text ?? "").includes("DeferredFormProc");
    }, { budgetMs: 8000 });
    await assertFullParity("T62c2 4-way parity on UserForm code-behind after Reset", FRM_62);
  } finally {
    if ((await api.state()).debugMode !== "design") {
      await api.command("reset").catch(() => {});
      await wait(300);
    }
    await api.pane("close", { module: CLS_62, project, answer: "discard" }).catch(() => {});
    await api.pane("close", { module: FRM_62, project, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: CLS_62, project }).catch(() => {});
    await api.component("remove", { name: FRM_62, project }).catch(() => {});
    await api.writeModule("Sheet1", origSheet1_62, project).catch(() => {});
  }

  // =========================================================================
  // T63-T67: Raw Win32 keystroke/focus reclamation probes are opt-in
  //          (--win32-keys or XLIDE_LIVE_WIN32_KEYS=1) so the default live
  //          gate never sends raw OS keystrokes or requires desktop focus.
  //          Pure API regressions (T63h step-latch, T66b rapid StepInto+Run
  //          bursts, T67 cross-workbook stepping) always run.
  // =========================================================================
  const ENABLE_WIN32_KEYS =
    process.argv.includes("--win32-keys") || process.env.XLIDE_LIVE_WIN32_KEYS === "1";

  if (ENABLE_WIN32_KEYS) {
    console.log("\n=== T63: Real Win32 F5 -> F5 -> F8 focus reclamation and yellow-line advancement ===");
  const bringFrameForeground63 = (frameHex) => {
    const hex = frameHex.replace(/^0x/i, "");
    const cs = [
      "using System;",
      "using System.Runtime.InteropServices;",
      "public static class FG63 {",
      '  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();',
      '  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);',
      '  [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();',
      '  [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint a, uint b, bool f);',
      '  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);',
      '  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);',
      '  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);',
      '  [DllImport("user32.dll")] public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);',
      "}",
    ].join(" ");
    const script = [
      `Add-Type -TypeDefinition '${cs}'`,
      `$h = [IntPtr]::new([Convert]::ToInt64('${hex}', 16))`,
      `$fg = [FG63]::GetForegroundWindow()`,
      `$dummy = [uint32]0`,
      `$fgTid = [FG63]::GetWindowThreadProcessId($fg, [ref]$dummy)`,
      `$targetTid = [FG63]::GetWindowThreadProcessId($h, [ref]$dummy)`,
      `$curTid = [FG63]::GetCurrentThreadId()`,
      `[FG63]::keybd_event(0x12, 0, 0, [UIntPtr]::Zero)`,
      `[FG63]::keybd_event(0x12, 0, 2, [UIntPtr]::Zero)`,
      `if ($fgTid -ne 0 -and $fgTid -ne $curTid) { [FG63]::AttachThreadInput($curTid, $fgTid, $true) | Out-Null }`,
      `if ($targetTid -ne 0 -and $targetTid -ne $curTid) { [FG63]::AttachThreadInput($curTid, $targetTid, $true) | Out-Null }`,
      `[FG63]::ShowWindow($h, 5) | Out-Null`,
      `[FG63]::BringWindowToTop($h) | Out-Null`,
      `[FG63]::SetForegroundWindow($h) | Out-Null`,
      `if ($targetTid -ne 0 -and $targetTid -ne $curTid) { [FG63]::AttachThreadInput($curTid, $targetTid, $false) | Out-Null }`,
      `if ($fgTid -ne 0 -and $fgTid -ne $curTid) { [FG63]::AttachThreadInput($curTid, $fgTid, $false) | Out-Null }`,
      `Start-Sleep -Milliseconds 120`,
      `$after = [FG63]::GetForegroundWindow()`,
      `Write-Output ("fg=0x" + $after.ToInt64().ToString("X"))`,
    ].join("; ");
    return execFileSync("powershell.exe", ["-NoProfile", "-Command", script], { encoding: "utf8", timeout: 15000 }).trim();
  };

  const sendWin32Keys = (vks) => {
    const vkList = vks.map((v) => String(v)).join(",");
    const script =
      `Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class K63 { [DllImport("user32.dll")] public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo); }'; ` +
      `foreach ($vk in @(${vkList})) { [K63]::keybd_event([byte]$vk, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 25; [K63]::keybd_event([byte]$vk, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 40; }`;
    execFileSync("powershell.exe", ["-NoProfile", "-Command", script], { stdio: "pipe", timeout: 15000 });
  };

  const doubleStopCode63 = [
    "Option Explicit",
    "Public gResult As String",
    "",
    "Public Sub RunDemo()",
    "    Dim result As Long",
    "    result = ComputeSubtotal(100)",
    '    gResult = "Total: " & result',
    "End Sub",
    "",
    "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long",
    "    Dim subtotal As Long",
    "    subtotal = baseVal + 20",
    "    Stop",
    "    Stop",
    "    subtotal = subtotal + 10",
    "    ComputeSubtotal = subtotal",
    "End Function",
  ].join("\r\n");

  await api.writeModule(MOD_A, doubleStopCode63, project);
  await api.pane("open", { module: MOD_A, project });
  await waitFor("T63 MOD_A open", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 6000 });
  await api.caret(5, { module: MOD_A, project });
  await wait(150);
  const frameHex63 = (await api.state()).frame;
  // Bring VBE frame to foreground once; XLIDE's activation focus reclamation automatically focuses WebView2
  const fgOut63 = bringFrameForeground63(frameHex63);
  const preFocus63 = await waitFor(
    "T63 preFocus inside XLIDE after bringing frame foreground",
    async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
    { budgetMs: 3000 },
  ).catch(() => false);

  // 1st real F5 (VK_F5 = 0x74) -> pauses at first Stop (line 13)
  const logCur63a = (await api.log({ max: 1 })).next;
  sendWin32Keys([0x74]);
  await waitFor("T63a paused on line 13", async () => (await currentYellowLine()) === 13, { budgetMs: 8000 });
  const focusAfterStop1 = await waitFor(
    "T63a surface reclaimed Win32 focus after first Stop",
    async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
    { budgetMs: 3000 },
  ).catch(() => false);
  const log63a = (await api.log({ since: logCur63a, max: 2000 })).lines;
  check(
    "T63a Real Win32 F5 entered Break Mode on line 13 and automatically reclaimed Win32 focus into XLIDE",
    preFocus63 === true &&
      focusAfterStop1 === true &&
      (await currentYellowLine()) === 13 &&
      log63a.some((l) => l.includes("key: 0x74 -> 186")),
    JSON.stringify({ fgOut63, preFocus63, focusAfterStop1, yellow: await currentYellowLine() }),
  );

  // 2nd real F5 WITHOUT clicking Monaco -> must go through OnSurfaceKey and advance yellow arrow to line 14!
  const logCur63b = (await api.log({ max: 1 })).next;
  sendWin32Keys([0x74]);
  const yellowAfterF5_2 = await waitFor(
    "T63b yellow arrow advanced to line 14 on second real F5",
    async () => ((await currentYellowLine()) === 14 ? 14 : null),
    { budgetMs: 6000 },
  ).catch(() => currentYellowLine());
  const focusAfterStop2 = await waitFor(
    "T63b surface reclaimed Win32 focus after second Stop",
    async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
    { budgetMs: 3000 },
  ).catch(() => false);
  const log63b = (await api.log({ since: logCur63b, max: 2000 })).lines;
  check(
    "T63b Second real Win32 F5 (without clicking) routed through XLIDE and advanced yellow arrow 13 -> 14",
    yellowAfterF5_2 === 14 &&
      focusAfterStop2 === true &&
      log63b.some((l) => l.includes("key: 0x74 -> 186")),
    JSON.stringify({ yellowAfterF5_2, focusAfterStop2, sawKey: log63b.some((l) => l.includes("key: 0x74 -> 186")) }),
  );

  // Real Win32 F8 (VK_F8 = 0x77) WITHOUT clicking Monaco -> must advance yellow arrow 14 -> 15!
  const logCur63c = (await api.log({ max: 1 })).next;
  sendWin32Keys([0x77]);
  const yellowAfterF8 = await waitFor(
    "T63c yellow arrow advanced to line 15 on real F8",
    async () => ((await currentYellowLine()) === 15 ? 15 : null),
    { budgetMs: 6000 },
  ).catch(() => currentYellowLine());
  const focusAfterF8 = await waitFor(
    "T63c surface reclaimed Win32 focus after F8",
    async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
    { budgetMs: 3000 },
  ).catch(() => false);
  const log63c = (await api.log({ since: logCur63c, max: 2000 })).lines;
  check(
    "T63c Real Win32 F8 (without clicking) routed through XLIDE and advanced yellow arrow 14 -> 15",
    yellowAfterF8 === 15 &&
      focusAfterF8 === true &&
      log63c.some((l) => l.includes("key: 0x77 -> 188")),
    JSON.stringify({ yellowAfterF8, focusAfterF8, sawKey: log63c.some((l) => l.includes("key: 0x77 -> 188")) }),
  );

  // Typing via real Win32 keys right after F8 WITHOUT clicking -> must land in Monaco (deferred) and NOT native VBE7!
  // Line 15 is `    subtotal = subtotal + 10`; press End (0x23), Space (0x20), Apostrophe (0xDE), 'x' (0x58)
  sendWin32Keys([0x23, 0x20, 0xde, 0x58]);
  const typedInMonaco63 = await waitFor(
    "T63d real Win32 typing after F8 landed in Monaco as deferred break edit",
    async () => {
      const t = await activeModelText();
      return t.includes("subtotal = subtotal + 10 'x") ? t : null;
    },
    { budgetMs: 4000 },
  ).catch(() => activeModelText());
  const nativeWhileDeferred63 = (await api.readModule(MOD_A, project)).text ?? "";
  check(
    "T63d Real Win32 typing after F8 landed in Monaco (deferred) and NEVER leaked into hidden native VbaWindow",
    typedInMonaco63.includes("subtotal = subtotal + 10 'x") &&
      !nativeWhileDeferred63.includes("'x") &&
      !(await hasBreakModal()),
    `monacoHasX=${typedInMonaco63.includes("'x")}, nativeHasX=${nativeWhileDeferred63.includes("'x")}`,
  );

  // Final real Win32 F5 -> commits deferred comment cleanly, completes RunDemo (Total: 130), and keeps focus in XLIDE!
  sendWin32Keys([0x74]);
  await waitFor("T63e finished to Design Mode", async () => (await api.state()).debugMode === "design", {
    budgetMs: 8000,
  });
  const focusInDesign63 = await waitFor(
    "T63e surface holds Win32 focus after returning to Design Mode",
    async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
    { budgetMs: 3000 },
  ).catch(() => false);
  const res63 = await evalImmediate("? BreakTortureA.gResult");
  check(
    "T63e Final real Win32 F5 committed deferred edit, returned Total: 130, and retained Win32 focus in Design Mode",
    res63 === "Total: 130" && focusInDesign63 === true && !(await hasBreakModal()),
    `res=${res63}, focusInDesign=${focusInDesign63}`,
  );

  // Rapid real Win32 F5 -> F8 -> Native toggle round-trip -> F8 -> F8 -> F5
  await api.caret(5, { module: MOD_A, project });
  await wait(150);
  bringFrameForeground63(frameHex63);
  await waitFor("T63f preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), {
    budgetMs: 3000,
  });
  sendWin32Keys([0x74]);
  await waitFor("T63f stop 1 on 13", async () => (await currentYellowLine()) === 13, { budgetMs: 6000 });
  await wait(120);
  sendWin32Keys([0x77]);
  const ry2_63 = await waitFor("T63f F8 -> 14", async () => ((await currentYellowLine()) === 14 ? 14 : null), {
    budgetMs: 6000,
  }).catch(() => currentYellowLine());
  // Toggle to Native VBE and back to XLIDE, then press real Win32 F8 without clicking!
  await api.frame("native");
  await wait(250);
  await api.frame("xlide");
  await waitFor("T63f focus reclaimed after Return to XLIDE", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), {
    budgetMs: 3000,
  });
  sendWin32Keys([0x77]);
  const ry3_63 = await waitFor("T63f F8 -> 15 after Native round-trip", async () => ((await currentYellowLine()) === 15 ? 15 : null), {
    budgetMs: 6000,
  }).catch(() => currentYellowLine());
  await wait(120);
  sendWin32Keys([0x77]);
  const ry4_63 = await waitFor("T63f F8 -> 16", async () => ((await currentYellowLine()) === 16 ? 16 : null), {
    budgetMs: 6000,
  }).catch(() => currentYellowLine());
  await wait(120);
  sendWin32Keys([0x74]);
  await waitFor("T63f finished to Design Mode", async () => (await api.state()).debugMode === "design", {
    budgetMs: 6000,
  });
  check(
    "T63f Rapid real Win32 F5 -> F8 -> Native VBE round-trip -> F8 -> F8 -> F5 advanced yellow arrow 13 -> 14 -> 15 -> 16 -> design",
    ry2_63 === 14 && ry3_63 === 15 && ry4_63 === 16,
    JSON.stringify({ ry2_63, ry3_63, ry4_63 }),
  );
    await assertFullParity("T63g 4-way parity after real Win32 F5/F8/typing session", MOD_A);
  } else {
    console.log(
      "\n=== Skipping opt-in Win32 keystroke/focus edge-case probes T63a-g/T64/T65/T66a (pass --win32-keys to enable) ===",
    );
  }

  // T63h: 10 consecutive Stop -> comment Stop -> StepInto (188) -> Continue (186) cycles
  // with zero sleeps between steps to guard against GhostReaderThread UIA reads overlapping
  // StepInto and leaving VBE7's single-step flag latched on the next Continue.
  let stepContinueFails = 0;
  for (let cycle = 1; cycle <= 10; cycle++) {
    if ((await api.state()).debugMode !== "design") {
      await api.command("reset");
      await waitFor("T63h reset to design", async () => (await api.state()).debugMode === "design", { budgetMs: 5000 });
    }
    await api.writeModule(MOD_A, pasteBase55, project);
    await api.pane("open", { module: MOD_A, project });
    await waitFor("T63h MOD_A open", async () => (await api.state()).shownModule === MOD_A, { budgetMs: 5000 });
    await api.caret(10, { module: MOD_A, project });
    await wait(100);
    await api.command("run");
    await waitFor("T63h break 18", async () => (await currentYellowLine()) === 18, { budgetMs: 6000 });
    await api.caret(18, { module: MOD_A, project });
    await api.ask(`window.xlideBridge.workspace.activeEditor().getAction("editor.action.commentLine")?.run()`);
    await waitFor("T63h mapped 19", async () => (await currentYellowLine()) === 19, { budgetMs: 4000 });
    await api.command("stepInto");
    await waitFor("T63h stepped 20", async () => (await currentYellowLine()) === 20, { budgetMs: 5000 });
    await api.command("run");
    const finished = await waitFor("T63h design after Continue", async () => (await api.state()).debugMode === "design", {
      budgetMs: 2500,
    }).then(() => true, () => false);
    if (!finished) stepContinueFails++;
  }
  check(
    "T63h 10 consecutive Stop -> comment Stop -> StepInto -> Continue cycles all completed cleanly without ghost-UIA single-step latch",
    stepContinueFails === 0,
    `stuck=${stepContinueFails}/10`,
  );

  // =========================================================================
  // T64-T67: Exhaustive Win32 modal focus reclamation, XLMAIN <-> VBE Alt+F11,
  //          non-Monaco DOM focus preservation (Immediate & Find), held-key F8
  //          auto-repeat + mixed F8/F5 chords under heavy Locals+Watches UIA,
  //          and cross-workbook live stepping across identically named modules.
  // =========================================================================
  const excelPid64 = Number(process.env.XLIDE_PID || (await api.state()).pid || 0);
  const frameHex64 = (await api.state()).frame;
  const MOD_GAP = "BreakTortureGap";
  const CROSS_MOD = "CrossBookMod";
  const peerFilePath67 = join(tmpdir(), `PeerBreakBook-${Date.now()}.xlsm`);
  let peerProjectId67 = null;
  let peerBookName67 = null;

  const WIN32_CS_64 = `
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class W32T64 {
  public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);

  [StructLayout(LayoutKind.Sequential)]
  public struct GUITHREADINFO {
    public uint cbSize;
    public uint flags;
    public IntPtr hwndActive;
    public IntPtr hwndFocus;
    public IntPtr hwndCapture;
    public IntPtr hwndMenuOwner;
    public IntPtr hwndMoveSize;
    public IntPtr hwndCaret;
    public int rcLeft, rcTop, rcRight, rcBottom;
  }

  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);
  [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
  [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint a, uint b, bool f);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindowEnabled(IntPtr h);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc lpEnumFunc, IntPtr lParam);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int max);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder sb, int max);
  [DllImport("user32.dll")] public static extern bool GetGUIThreadInfo(uint idThread, ref GUITHREADINFO lpgui);
  [DllImport("user32.dll")] public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

  public static string ClassOf(IntPtr h) {
    if (h == IntPtr.Zero) return "";
    var sb = new StringBuilder(256);
    GetClassName(h, sb, sb.Capacity);
    return sb.ToString();
  }

  public static string TitleOf(IntPtr h) {
    if (h == IntPtr.Zero) return "";
    var sb = new StringBuilder(512);
    GetWindowText(h, sb, sb.Capacity);
    return sb.ToString();
  }

  public static string InspectPid(uint targetPid, IntPtr frameHwnd) {
    IntPtr fg = GetForegroundWindow();
    uint fgPid = 0;
    uint fgTid = GetWindowThreadProcessId(fg, out fgPid);
    var gti = new GUITHREADINFO();
    gti.cbSize = (uint)Marshal.SizeOf(typeof(GUITHREADINFO));
    bool hasGti = fgTid != 0 && GetGUIThreadInfo(fgTid, ref gti);
    var dialogs = new List<string>();
    IntPtr xlMain = IntPtr.Zero;
    EnumWindows((h, lp) => {
      if (!IsWindowVisible(h)) return true;
      uint p = 0;
      GetWindowThreadProcessId(h, out p);
      if (p != targetPid) return true;
      string cls = ClassOf(h);
      if (cls == "XLMAIN" && xlMain == IntPtr.Zero) xlMain = h;
      if (cls == "#32770") dialogs.Add(string.Format("0x{0:X}|{1}", h.ToInt64(), TitleOf(h).Replace("|", " ")));
      return true;
    }, IntPtr.Zero);

    bool frameEnabled = frameHwnd != IntPtr.Zero && IsWindowEnabled(frameHwnd);
    IntPtr focusHwnd = hasGti ? gti.hwndFocus : IntPtr.Zero;
    return string.Join("\\n", new[] {
      "fg=0x" + fg.ToInt64().ToString("X"),
      "fgPid=" + fgPid,
      "fgClass=" + ClassOf(fg),
      "fgTitle=" + TitleOf(fg),
      "focus=0x" + focusHwnd.ToInt64().ToString("X"),
      "focusClass=" + ClassOf(focusHwnd),
      "frameEnabled=" + (frameEnabled ? "1" : "0"),
      "xlMain=0x" + xlMain.ToInt64().ToString("X"),
      "dialogs=" + string.Join(";;", dialogs)
    });
  }

  public static IntPtr ForceForeground(IntPtr h) {
    IntPtr fg = GetForegroundWindow();
    uint d = 0;
    uint fgTid = GetWindowThreadProcessId(fg, out d);
    uint targetTid = GetWindowThreadProcessId(h, out d);
    uint curTid = GetCurrentThreadId();
    keybd_event(0x12, 0, 0, UIntPtr.Zero);
    keybd_event(0x12, 0, 2, UIntPtr.Zero);
    if (fgTid != 0 && fgTid != curTid) AttachThreadInput(curTid, fgTid, true);
    if (targetTid != 0 && targetTid != curTid) AttachThreadInput(curTid, targetTid, true);
    ShowWindow(h, 5);
    BringWindowToTop(h);
    SetForegroundWindow(h);
    if (targetTid != 0 && targetTid != curTid) AttachThreadInput(curTid, targetTid, false);
    if (fgTid != 0 && fgTid != curTid) AttachThreadInput(curTid, fgTid, false);
    return GetForegroundWindow();
  }
}
`;
  const runPsW32 = (body) =>
    execFileSync("powershell.exe", ["-NoProfile", "-Command", `Add-Type -TypeDefinition @'\n${WIN32_CS_64}\n'@\n${body}`], {
      encoding: "utf8",
      timeout: 20000,
    }).trim();
  const inspectW32 = () => {
    const hex = (frameHex64 || "0").replace(/^0x/i, "");
    const out = runPsW32(
      `$h = [IntPtr]::new([Convert]::ToInt64('${hex}', 16)); Write-Output ([W32T64]::InspectPid([uint32]${excelPid64}, $h))`,
    );
    const res = {};
    for (const line of out.split(/\r?\n/)) {
      const idx = line.indexOf("=");
      if (idx > 0) res[line.slice(0, idx)] = line.slice(idx + 1);
    }
    res.frameEnabled = res.frameEnabled === "1";
    res.fgPid = Number(res.fgPid || 0);
    res.dialogs = res.dialogs
      ? res.dialogs
          .split(";;")
          .filter(Boolean)
          .map((s) => {
            const [hwnd, ...rest] = s.split("|");
            return { hwnd, title: rest.join("|") };
          })
      : [];
    return res;
  };
  const bringFg64 = (hwndHex) => {
    const hex = hwndHex.replace(/^0x/i, "");
    return runPsW32(
      `$h = [IntPtr]::new([Convert]::ToInt64('${hex}', 16)); $after = [W32T64]::ForceForeground($h); Start-Sleep -Milliseconds 120; Write-Output ("fg=0x" + $after.ToInt64().ToString("X"))`,
    );
  };
  const sendKeys64 = (vks, { downMs = 25, gapMs = 40 } = {}) => {
    const list = vks.map((v) => String(v)).join(",");
    runPsW32(
      `foreach ($vk in @(${list})) { [W32T64]::keybd_event([byte]$vk, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds ${downMs}; [W32T64]::keybd_event([byte]$vk, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds ${gapMs}; }`,
    );
  };
  const sendChord64 = (modVk, keyVk) => {
    runPsW32(
      `[W32T64]::keybd_event([byte]${modVk}, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 20; ` +
        `[W32T64]::keybd_event([byte]${keyVk}, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 25; ` +
        `[W32T64]::keybd_event([byte]${keyVk}, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 20; ` +
        `[W32T64]::keybd_event([byte]${modVk}, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 40;`,
    );
  };
  const sendHeld64 = (vk, count, intervalMs = 35) => {
    runPsW32(
      `for ($i = 0; $i -lt ${count}; $i++) { [W32T64]::keybd_event([byte]${vk}, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds ${intervalMs}; } ` +
        `[W32T64]::keybd_event([byte]${vk}, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 40;`,
    );
  };
  const sendAscii64 = (str) => {
    const steps = [];
    for (const ch of str) {
      if (ch === "?") {
        steps.push(
          `[W32T64]::keybd_event(0x10, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 12; ` +
            `[W32T64]::keybd_event(0xBF, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 15; ` +
            `[W32T64]::keybd_event(0xBF, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 12; ` +
            `[W32T64]::keybd_event(0x10, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 15`,
        );
      } else {
        let vk = 0;
        if (ch === " ") vk = 0x20;
        else if (ch === "+") vk = 0x6b;
        else {
          const code = ch.toUpperCase().charCodeAt(0);
          if ((code >= 65 && code <= 90) || (code >= 48 && code <= 57)) vk = code;
        }
        if (vk) {
          steps.push(
            `[W32T64]::keybd_event(${vk}, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 12; ` +
              `[W32T64]::keybd_event(${vk}, 0, 2, [UIntPtr]::Zero); Start-Sleep -Milliseconds 15`,
          );
        }
      }
    }
    if (steps.length > 0) runPsW32(steps.join("; "));
  };
  const dismissStandingDialogs64 = () => {
    for (let i = 0; i < 4; i++) {
      const info = inspectW32();
      if (info.dialogs.length === 0) break;
      bringFg64(info.dialogs[0].hwnd);
      sendKeys64([0x1b]);
      execFileSync("powershell.exe", ["-NoProfile", "-Command", "Start-Sleep -Milliseconds 150"], { stdio: "pipe" });
    }
  };

  const GAP_CODE_64 = [
    "Option Explicit",
    "Public gGapOut As String",
    "",
    "Public Sub RunGapDemo()",
    "    Dim subtotal As Long",
    "    Dim bonus As Long",
    "    subtotal = 120",
    "    bonus = 5",
    "    Stop",
    "    subtotal = subtotal + bonus",
    "    subtotal = subtotal + 10",
    "    subtotal = subtotal + 20",
    '    gGapOut = "gap=" & subtotal',
    "End Sub",
    "",
    "Public Sub RunMsgBoxDemo()",
    "    Dim v As Long",
    "    v = 77",
    '    MsgBox "Hello from macro", vbOKOnly, "XLIDE_TEST_MSGBOX"',
    "    Stop",
    "    v = v + 3",
    '    gGapOut = "msg=" & v',
    "End Sub",
    "",
    "Public Sub RunSheetDemo()",
    '    ThisWorkbook.Worksheets(1).Range("Z99").Value = 42',
    "    Stop",
    '    ThisWorkbook.Worksheets(1).Range("Z99").Value = 99',
    '    gGapOut = "sheet=99"',
    "End Sub",
    "",
    "Public Sub RunHeavyLocals()",
    "    Dim x As Long, v1 As Long, v2 As Long, v3 As Long, v4 As Long, v5 As Long",
    "    Dim v6 As Long, v7 As Long, v8 As Long, v9 As Long, v10 As Long",
    "    Dim s1 As String, s2 As String",
    "    v1 = 1: v2 = 2: v3 = 3: v4 = 4: v5 = 5",
    "    v6 = 6: v7 = 7: v8 = 8: v9 = 9: v10 = 10",
    '    s1 = "alpha": s2 = "beta"',
    "    x = 0",
    "    Stop",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    "    x = x + 1",
    '    gGapOut = "heavy=" & x',
    "End Sub",
  ].join("\r\n");

  try {
    await api.component("remove", { name: MOD_GAP, project }).catch(() => {});
    await api.component("add", { kind: "standard", name: MOD_GAP, project });
    await api.writeModule(MOD_GAP, GAP_CODE_64, project);
    await api.pane("open", { module: MOD_GAP, project });
    await waitFor("T64 MOD_GAP open", async () => (await api.state()).shownModule === MOD_GAP, { budgetMs: 6000 });

    if (ENABLE_WIN32_KEYS) {
    // ---- T64: Native VBE Modal Dialogs + Ghost Watches Palette Focus Reclamation ----
    console.log("\n=== T64: Native VBE Modal Dialogs (Add Watch, Quick Watch, References, MsgBox) ===");
    await api.caret(7, { module: MOD_GAP, project });
    await wait(150);
    bringFg64(frameHex64);
    await waitFor("T64a preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
    sendKeys64([0x74]);
    await waitFor("T64a paused on 9", async () => (await currentYellowLine()) === 9, { budgetMs: 8000 });
    await waitFor("T64a focus after Stop", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });

    const addWatchP64 = api.command("addWatch");
    const addWatchDlg64 = await waitFor(
      "T64a Add Watch dialog",
      async () => {
        const info = inspectW32();
        return info.fgClass === "#32770" && info.fgPid === excelPid64 ? info : null;
      },
      { budgetMs: 6000, pollMs: 80 },
    );
    await wait(400);
    const addWatchStill64 = inspectW32();
    sendAscii64("subtotal");
    sendKeys64([0x0d]);
    await addWatchP64;
    const focusAfterAdd64 = await waitFor(
      "T64a focus reclaimed from ghost Watches palette after Add Watch",
      async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
      { budgetMs: 4000 },
    ).catch(() => false);
    sendKeys64([0x77]);
    const lineAfterAddF8_64 = await waitFor(
      "T64a F8 stepped 9 -> 10 after Add Watch",
      async () => ((await currentYellowLine()) === 10 ? 10 : null),
      { budgetMs: 6000 },
    ).catch(() => currentYellowLine());
    const watches64 = await waitFor(
      "T64a Watches received subtotal",
      async () => {
        const w = await api.watches();
        const rows = w?.watches ?? w?.rows ?? [];
        return rows.some((r) => String(r.expression ?? "").toLowerCase().includes("subtotal")) ? rows : null;
      },
      { budgetMs: 5000 },
    ).catch(() => []);
    check(
      "T64a Add Watch modal: stayed foreground w/o focus fight, accepted Win32 typing, reclaimed focus off ghost Watches palette on Enter, and immediate F8 stepped 9 -> 10",
      addWatchDlg64.frameEnabled === false &&
        addWatchStill64.fg === addWatchDlg64.fg &&
        focusAfterAdd64 === true &&
        lineAfterAddF8_64 === 10 &&
        watches64.length > 0,
      JSON.stringify({ focusAfterAdd64, lineAfterAddF8_64, watchCount: watches64.length }),
    );

    // T64b: Quick Watch via real Shift+F9 -> Esc -> immediate F8
    await api.caret(10, { module: MOD_GAP, project, column: 7 });
    await wait(150);
    sendChord64(0x10, 0x78);
    const qwDlg64 = await waitFor(
      "T64b Quick Watch dialog",
      async () => {
        const info = inspectW32();
        return info.fgClass === "#32770" && info.fgPid === excelPid64 ? info : null;
      },
      { budgetMs: 6000, pollMs: 80 },
    );
    await wait(350);
    const qwStill64 = inspectW32();
    sendKeys64([0x1b]);
    const focusAfterQw64 = await waitFor(
      "T64b focus reclaimed after Quick Watch Esc",
      async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
      { budgetMs: 4000 },
    ).catch(() => false);
    sendKeys64([0x77]);
    const lineAfterQw64 = await waitFor(
      "T64b F8 stepped 10 -> 11 after Quick Watch",
      async () => ((await currentYellowLine()) === 11 ? 11 : null),
      { budgetMs: 6000 },
    ).catch(() => currentYellowLine());
    check(
      "T64b Quick Watch (Shift+F9): stayed foreground w/o focus fight, reclaimed focus on Esc, and immediate F8 stepped 10 -> 11",
      qwDlg64.frameEnabled === false && qwStill64.fg === qwDlg64.fg && focusAfterQw64 === true && lineAfterQw64 === 11,
      JSON.stringify({ focusAfterQw64, lineAfterQw64 }),
    );
    await api.command("reset");
    await waitFor("T64 design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });

    // T64c: Tools -> References modal -> Esc -> immediate F5
    bringFg64(frameHex64);
    await waitFor("T64c preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
    const refP64 = api.command("references");
    const refDlg64 = await waitFor(
      "T64c References dialog",
      async () => {
        const info = inspectW32();
        return info.fgClass === "#32770" && info.fgPid === excelPid64 ? info : null;
      },
      { budgetMs: 6000, pollMs: 80 },
    );
    await wait(350);
    const refStill64 = inspectW32();
    sendKeys64([0x1b]);
    await refP64;
    const focusAfterRef64 = await waitFor(
      "T64c focus reclaimed after References Esc",
      async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
      { budgetMs: 4000 },
    ).catch(() => false);
    await api.caret(7, { module: MOD_GAP, project });
    await wait(150);
    sendKeys64([0x74]);
    const pausedAfterRef64 = await waitFor(
      "T64c F5 paused on 9 after References",
      async () => ((await currentYellowLine()) === 9 ? 9 : null),
      { budgetMs: 6000 },
    ).catch(() => currentYellowLine());
    check(
      "T64c Tools -> References modal: stayed foreground w/o focus fight, reclaimed focus on Esc, and immediate F5 entered Break Mode",
      refDlg64.frameEnabled === false && refStill64.fg === refDlg64.fg && focusAfterRef64 === true && pausedAfterRef64 === 9,
      JSON.stringify({ focusAfterRef64, pausedAfterRef64 }),
    );
    await api.command("reset");
    await waitFor("T64c design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });

    // T64d: Running macro MsgBox -> Enter -> Stop -> automatic focus reclaim -> F8 -> F5
    await api.caret(18, { module: MOD_GAP, project });
    await wait(150);
    bringFg64(frameHex64);
    await waitFor("T64d preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
    sendKeys64([0x74]);
    const msgDlg64 = await waitFor(
      "T64d MsgBox dialog",
      async () => {
        const info = inspectW32();
        return info.fgClass === "#32770" && info.fgTitle.includes("XLIDE_TEST_MSGBOX") ? info : null;
      },
      { budgetMs: 8000, pollMs: 80 },
    );
    await wait(350);
    const msgStill64 = inspectW32();
    sendKeys64([0x0d]);
    await waitFor("T64d paused on 20", async () => (await currentYellowLine()) === 20, { budgetMs: 8000 });
    const focusAfterMsg64 = await waitFor(
      "T64d focus reclaimed after MsgBox -> Stop",
      async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
      { budgetMs: 4000 },
    ).catch(() => false);
    sendKeys64([0x77]);
    const lineAfterMsg64 = await waitFor(
      "T64d F8 stepped 20 -> 21",
      async () => ((await currentYellowLine()) === 21 ? 21 : null),
      { budgetMs: 6000 },
    ).catch(() => currentYellowLine());
    sendKeys64([0x74]);
    await waitFor("T64d design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
    const outMsg64 = await evalImmediate("? BreakTortureGap.gGapOut");
    check(
      "T64d Macro MsgBox -> Stop: kept foreground, Enter -> Stop reclaimed focus, F8 stepped 20 -> 21, F5 completed (msg=80)",
      msgStill64.fg === msgDlg64.fg && focusAfterMsg64 === true && lineAfterMsg64 === 21 && outMsg64 === "msg=80",
      JSON.stringify({ focusAfterMsg64, lineAfterMsg64, outMsg64 }),
    );

    // ---- T65: Excel XLMAIN <-> VBE Alt+F11 Round-Trip & Non-Monaco DOM Focus ----
    console.log("\n=== T65: Excel XLMAIN <-> VBE Alt+F11 & Non-Monaco DOM Focus (Immediate, Toolbar, Find) ===");
    await api.caret(26, { module: MOD_GAP, project });
    await wait(150);
    bringFg64(frameHex64);
    await waitFor("T65a preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
    sendKeys64([0x74]);
    await waitFor("T65a paused on 27", async () => (await currentYellowLine()) === 27, { budgetMs: 8000 });
    const wInfo65 = inspectW32();
    bringFg64(wInfo65.xlMain);
    await wait(450);
    const excelStill65 = inspectW32();
    sendChord64(0x12, 0x7a); // Alt + F11
    const backVbe65 = await waitFor(
      "T65a Alt+F11 returned to VBE",
      async () => {
        const info = inspectW32();
        return info.fg.toLowerCase() === frameHex64.toLowerCase() ? info : null;
      },
      { budgetMs: 4000, pollMs: 80 },
    ).catch(() => inspectW32());
    const focusAltF11_65 = await waitFor(
      "T65a focus reclaimed after Alt+F11",
      async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
      { budgetMs: 4000 },
    ).catch(() => false);
    sendKeys64([0x77]);
    const lineAltF11_65 = await waitFor(
      "T65a F8 stepped 27 -> 28 after Alt+F11",
      async () => ((await currentYellowLine()) === 28 ? 28 : null),
      { budgetMs: 6000 },
    ).catch(() => currentYellowLine());
    sendKeys64([0x74]);
    await waitFor("T65a design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
    check(
      "T65a Excel XLMAIN <-> VBE Alt+F11 round-trip in Break Mode kept Excel foreground, returned via Alt+F11, reclaimed focus, and stepped 27 -> 28",
      excelStill65.fgClass === "XLMAIN" &&
        backVbe65.fg.toLowerCase() === frameHex64.toLowerCase() &&
        focusAltF11_65 === true &&
        lineAltF11_65 === 28,
      JSON.stringify({ excelClass: excelStill65.fgClass, focusAltF11_65, lineAltF11_65 }),
    );

    // T65b: Immediate input focus preserved across F8 AND real Win32 typing evaluates in Immediate without touching code!
    await api.caret(7, { module: MOD_GAP, project });
    await wait(150);
    bringFg64(frameHex64);
    await waitFor("T65b preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
    sendKeys64([0x74]);
    await waitFor("T65b paused on 9", async () => (await currentYellowLine()) === 9, { budgetMs: 8000 });
    // Press real Win32 Ctrl+G (just like a VBA developer) to reveal & focus Immediate's real Monaco EditContext!
    sendChord64(0x11, 0x47);
    await waitFor("T65b Immediate focused", async () => ((await api.ask(`!!document.activeElement?.closest("#immediate-input")`)) ? true : null), {
      budgetMs: 4000,
    });
    const codeBeforeImmF8 = await activeModelText();
    sendKeys64([0x77]); // F8 while focused in Immediate!
    const lineImmF8 = await waitFor("T65b F8 stepped 9 -> 10", async () => ((await currentYellowLine()) === 10 ? 10 : null), {
      budgetMs: 6000,
    }).catch(() => currentYellowLine());
    await wait(200);
    const inImmAfterF8 = await api.ask(`document.hasFocus() && !!document.activeElement?.closest("#immediate-input")`);
    // Type "? subtotal" via real Win32 keys right into Immediate -> if IntelliSense suggest widget
    // opened for `subtotal`, dismiss it with Esc so Enter submits the line (not the suggestion).
    const immLenBefore = Number(await api.ask(`(document.getElementById("immediate-log")?.textContent ?? "").length`));
    sendAscii64("? subtotal");
    await wait(250);
    if (await api.ask(`!!document.querySelector(".suggest-widget.visible")`)) {
      sendKeys64([0x1b]);
      await wait(100);
    }
    sendKeys64([0x0d]);
    const immGot120 = await waitFor(
      "T65b Immediate evaluated real Win32 '? subtotal' -> 120",
      async () => {
        const txt = String(await api.ask(`document.getElementById("immediate-log")?.textContent ?? ""`));
        return txt.slice(immLenBefore).includes("120") ? true : null;
      },
      { budgetMs: 5000 },
    ).catch(() => false);
    const codeAfterImmType = await activeModelText();
    check(
      "T65b Stepping F8 while focused in Immediate panel advanced 9 -> 10, preserved Immediate focus, and real Win32 '? subtotal' evaluated 120 without touching code",
      lineImmF8 === 10 && inImmAfterF8 === true && immGot120 === true && norm(codeAfterImmType) === norm(codeBeforeImmF8),
      JSON.stringify({ lineImmF8, inImmAfterF8, immGot120, codeUntouched: norm(codeAfterImmType) === norm(codeBeforeImmF8) }),
    );

    // T65c: Debug toolbar Step Into click -> immediate real Win32 F8
    await api.ask(`(() => { const b = document.querySelector('button[data-command="stepInto"]'); b?.focus(); b?.click(); return !!b; })()`);
    const lineToolbar11 = await waitFor("T65c toolbar -> 11", async () => ((await currentYellowLine()) === 11 ? 11 : null), {
      budgetMs: 6000,
    }).catch(() => currentYellowLine());
    await wait(150);
    sendKeys64([0x77]);
    const lineToolbarF8_12 = await waitFor("T65c F8 -> 12", async () => ((await currentYellowLine()) === 12 ? 12 : null), {
      budgetMs: 6000,
    }).catch(() => currentYellowLine());
    check(
      "T65c Toolbar Step Into click followed immediately by real Win32 F8 advanced 10 -> 11 -> 12",
      lineToolbar11 === 11 && lineToolbarF8_12 === 12,
      JSON.stringify({ lineToolbar11, lineToolbarF8_12 }),
    );

    // T65d: Monaco Find widget focus preserved across F8
    await api.ask(`(() => { const ed = window.xlideBridge.workspace.activeEditor(); ed.focus(); ed.getAction("actions.find")?.run(); return true; })()`);
    await waitFor("T65d Find focused", async () => ((await api.ask(`!!document.activeElement?.closest(".find-widget")`)) ? true : null), {
      budgetMs: 4000,
    });
    sendKeys64([0x77]);
    const lineFind13 = await waitFor("T65d F8 -> 13", async () => ((await currentYellowLine()) === 13 ? 13 : null), {
      budgetMs: 6000,
    }).catch(() => currentYellowLine());
    await wait(200);
    const findIntact65 = await api.ask(`document.hasFocus() && !!document.activeElement?.closest(".find-widget") && !!document.querySelector(".find-widget.visible")`);
    sendKeys64([0x1b]);
    await api.command("reset");
    await waitFor("T65d design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
    check(
      "T65d Stepping F8 while Monaco Find widget focused advanced 12 -> 13 and kept Find widget focused and visible",
      lineFind13 === 13 && findIntact65 === true,
      JSON.stringify({ lineFind13, findIntact65 }),
    );

    // ---- T66: Held-Key Auto-Repeat F8 & Rapid Mixed F8+F5 Bursts Under Heavy Locals + Watches UIA ----
    console.log("\n=== T66: Held-Key Auto-Repeat F8 & Rapid Mixed F8+F5 Bursts ===");
    for (const expr of ["x", "v1 + v2"]) {
      const p = api.command("addWatch");
      await waitFor(
        `T66 Add Watch (${expr})`,
        async () => {
          const info = inspectW32();
          return info.fgClass === "#32770" && info.fgPid === excelPid64 ? info : null;
        },
        { budgetMs: 5000, pollMs: 80 },
      );
      sendAscii64(expr);
      sendKeys64([0x0d]);
      await p;
      await wait(120);
    }

    await api.caret(36, { module: MOD_GAP, project });
    await wait(150);
    bringFg64(frameHex64);
    await waitFor("T66a preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
    sendKeys64([0x74]);
    await waitFor("T66a paused on 40", async () => (await currentYellowLine()) === 40, { budgetMs: 8000 });
    await wait(200);
    sendHeld64(0x77, 8, 35);
    await wait(850);
    const yellowHeld66 = await currentYellowLine();
    const modeHeld66 = (await api.state()).debugMode;
    const focusHeld66 = await api.ask(`document.hasFocus()`);
    const xHeld66 = modeHeld66 === "break" ? await evalImmediate("? x") : "N/A";
    const expectedX66 = yellowHeld66 >= 41 && yellowHeld66 <= 53 ? String(yellowHeld66 - 41) : null;
    if (modeHeld66 === "break") sendKeys64([0x74]);
    const doneHeld66 = await waitFor("T66a F5 finishes", async () => (await api.state()).debugMode === "design", {
      budgetMs: 6000,
    }).then(() => true, () => false);
    const outHeavy66 = await evalImmediate("? BreakTortureGap.gGapOut");
    check(
      "T66a Held-key auto-repeat F8 (8x WM_KEYDOWN @ 35ms under 13 Locals + 3 Watches): synced yellow arrow with exact live x and F5 finished cleanly (heavy=12)",
      modeHeld66 === "break" &&
        yellowHeld66 >= 42 &&
        yellowHeld66 <= 53 &&
        xHeld66 === expectedX66 &&
        focusHeld66 === true &&
        doneHeld66 === true &&
        outHeavy66 === "heavy=12",
      JSON.stringify({ modeHeld66, yellowHeld66, xHeld66, expectedX66, focusHeld66, doneHeld66, outHeavy66 }),
    );
    }

    let stuck66b = 0;
    let wrongOut66b = 0;
    for (let i = 1; i <= 10; i++) {
      if ((await api.state()).debugMode !== "design") {
        await api.command("reset");
        await waitFor("T66b reset", async () => (await api.state()).debugMode === "design", { budgetMs: 5000 });
      }
      await api.caret(36, { module: MOD_GAP, project });
      await wait(80);
      await api.command("run");
      await waitFor(`T66b cycle ${i} paused`, async () => (await currentYellowLine()) === 40, { budgetMs: 6000 });
      if (ENABLE_WIN32_KEYS && i <= 5) {
        sendKeys64([0x77, 0x74], { downMs: 10, gapMs: 8 });
      } else {
        await Promise.all([api.command("stepInto"), wait(5).then(() => api.command("run"))]);
      }
      const okDesign = await waitFor(
        `T66b cycle ${i} design`,
        async () => ((await api.state()).debugMode === "design" ? true : null),
        { budgetMs: 3500 },
      ).then(() => true, () => false);
      if (!okDesign) {
        stuck66b++;
      } else if ((await evalImmediate("? BreakTortureGap.gGapOut")) !== "heavy=12") {
        wrongOut66b++;
      }
    }
    check(
      "T66b 10 rapid StepInto+Run bursts (5-8ms apart) under heavy Locals UIA load all completed cleanly (0 stuck, 0 wrong output)",
      stuck66b === 0 && wrongOut66b === 0,
      `stuck=${stuck66b}/10, wrongOut=${wrongOut66b}/10`,
    );

    // ---- T67: Cross-Workbook Live Stepping Across Two Open Workbooks With Identical Module Name ----
    console.log("\n=== T67: Cross-Workbook Break Mode Stepping (Same Module Name in 2 Workbooks) ===");
    if ((await api.state()).debugMode !== "design") {
      await api.command("reset").catch(() => {});
      await waitFor("T67 pre-design", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
    }
    const escapedPeer67 = peerFilePath67.replace(/"/g, '""');
    await api.immediate(
      `Application.DisplayAlerts = False: Workbooks.Add.SaveAs "${escapedPeer67}", 52: Application.DisplayAlerts = True`,
    );
    peerBookName67 = peerFilePath67.split(/[\\/]/).pop();
    const peerProj67 = await waitFor(
      "T67 peer workbook in api.projects()",
      async () => {
        const res = await api.projects();
        const list = res?.projects ?? res ?? [];
        return list.find((p) => String(p.project ?? p.projectId ?? "").toLowerCase().includes(peerBookName67.toLowerCase())) ?? null;
      },
      { budgetMs: 8000 },
    );
    peerProjectId67 = peerProj67.projectId ?? peerProj67.project;
    // Wait for VBE project mode to return to design after Workbooks.Add.SaveAs via Immediate
    // (or reset if any lingering break state remained from T66b's rapid F8+F5 bursts).
    if ((await api.state()).debugMode !== "design") {
      await api.command("reset").catch(() => {});
    }
    await waitFor("T67 design mode settled", async () => (await api.state()).debugMode === "design", { budgetMs: 6000 });
    await wait(250);

    const BOOK_A_67 = [
      "Option Explicit",
      "Public gCrossOut As String",
      "",
      "Public Sub StartCrossBook()",
      "    Dim res As Long",
      `    res = Application.Run("'${peerBookName67}'!${CROSS_MOD}.PeerHelper", 100)`,
      '    gCrossOut = "cross=" & res',
      "End Sub",
    ].join("\r\n");
    const BOOK_B_67 = [
      "Option Explicit",
      "",
      "Public Function PeerHelper(ByVal seed As Long) As Long",
      "    Dim acc As Long",
      "    acc = seed + 5",
      "    Stop",
      "    acc = acc + 10",
      "    PeerHelper = acc",
      "End Function",
    ].join("\r\n");

    await api.component("remove", { name: CROSS_MOD, project }).catch(() => {});
    await api.component("add", { kind: "standard", name: CROSS_MOD, project });
    await api.writeModule(CROSS_MOD, BOOK_A_67, project);
    await api.component("remove", { name: CROSS_MOD, project: peerProjectId67 }).catch(() => {});
    await api.component("add", { kind: "standard", name: CROSS_MOD, project: peerProjectId67 });
    await api.writeModule(CROSS_MOD, BOOK_B_67, peerProjectId67);

    const isProj67 = (shownProj, wantName) =>
      String(shownProj ?? "").toLowerCase().includes(String(wantName ?? "").toLowerCase());

    await api.pane("open", { module: CROSS_MOD, project });
    await waitFor("T67 BookA active", async () => {
      const s = await api.state();
      return s.shownModule === CROSS_MOD && isProj67(s.shownProject, projectName);
    }, { budgetMs: 6000 });
    await api.caret(6, { module: CROSS_MOD, project });
    await wait(150);
    if (ENABLE_WIN32_KEYS) {
      bringFg64(frameHex64);
      await waitFor("T67 preFocus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
      sendKeys64([0x74]);
    } else {
      await api.command("run");
    }
    const pausedPeer67 = await waitFor(
      "T67 paused inside PeerBreakBook!CrossBookMod line 6",
      async () => {
        const s = await api.state();
        return s.debugMode === "break" &&
          s.shownModule === CROSS_MOD &&
          isProj67(s.shownProject, peerBookName67) &&
          (await currentYellowLine()) === 6
          ? s
          : null;
      },
      { budgetMs: 10000 },
    );
    const focusPeer67 = ENABLE_WIN32_KEYS
      ? await waitFor(
          "T67 focus reclaimed after cross-workbook Stop",
          async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null),
          { budgetMs: 3000 },
        ).catch(() => false)
      : true;
    check(
      "T67a Cross-workbook Run switched tab to PeerBreakBook!CrossBookMod line 6",
      Boolean(pausedPeer67) && focusPeer67 === true,
      JSON.stringify({ shownProj: pausedPeer67?.shownProject, focusPeer67 }),
    );

    await setActiveModelText(
      BOOK_B_67.replace("    Stop", "    ' peer shift 1\r\n    ' peer shift 2\r\n    Stop").replace(
        "    acc = acc + 10",
        "    acc = acc + 50",
      ),
    );
    const peerYellow8 = await waitFor("T67b PeerBreakBook yellow shifted 6 -> 8", async () => ((await currentYellowLine()) === 8 ? 8 : null), {
      budgetMs: 4000,
    }).catch(() => currentYellowLine());
    await api.pane("open", { module: CROSS_MOD, project });
    await waitFor("T67b BookA open", async () => isProj67((await api.state()).shownProject, projectName), { budgetMs: 6000 });
    const bookAYellow67 = await currentYellowLine();
    await setActiveModelText(BOOK_A_67 + "\r\n' safe deferred comment in BookA");
    await wait(250);
    await api.pane("open", { module: CROSS_MOD, project: peerProjectId67 });
    await waitFor("T67b back to PeerBreakBook", async () => isProj67((await api.state()).shownProject, peerBookName67), {
      budgetMs: 6000,
    });
    const peerYellowStill8 = await waitFor("T67b PeerBreakBook yellow still 8", async () => ((await currentYellowLine()) === 8 ? 8 : null), {
      budgetMs: 4000,
    }).catch(() => currentYellowLine());
    check(
      "T67b Identically named CrossBookMod in 2 workbooks: yellow arrow shifted 6 -> 8 ONLY on PeerBreakBook (null on DebugFixture) with deferred edits in both",
      peerYellow8 === 8 && !bookAYellow67 && peerYellowStill8 === 8 && !(await hasBreakModal()),
      JSON.stringify({ peerYellow8, bookAYellow67, peerYellowStill8 }),
    );

    if (ENABLE_WIN32_KEYS) {
      bringFg64(frameHex64);
      await waitFor("T67c focus", async () => ((await api.ask(`document.hasFocus()`)) === true ? true : null), { budgetMs: 3000 });
      sendKeys64([0x77]);
    } else {
      await api.command("stepInto");
    }
    const peerStepped9 = await waitFor("T67c StepInto stepped 8 -> 9", async () => ((await currentYellowLine()) === 9 ? 9 : null), {
      budgetMs: 6000,
    }).catch(() => currentYellowLine());
    if (ENABLE_WIN32_KEYS) {
      sendKeys64([0x74]);
    } else {
      await api.command("run");
    }
    await waitFor("T67c design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    // Switch active tab back to DebugFixture!CrossBookMod before reading DebugFixture's CrossBookMod.gCrossOut!
    await api.pane("open", { module: CROSS_MOD, project });
    await waitFor("T67c BookA open for result read", async () => isProj67((await api.state()).shownProject, projectName), {
      budgetMs: 5000,
    });
    const crossOut67 = await evalImmediate("? CrossBookMod.gCrossOut");
    const bookANative67 = (await api.readModule(CROSS_MOD, project)).text ?? "";
    const bookBNative67 = (await api.readModule(CROSS_MOD, peerProjectId67)).text ?? "";
    check(
      "T67c StepInto -> Continue committed safe deferred edits in BOTH workbooks and computed patched cross-workbook result (cross=155)",
      peerStepped9 === 9 &&
        !(await hasBreakModal()) &&
        crossOut67 === "cross=155" &&
        bookANative67.includes("' safe deferred comment in BookA") &&
        bookBNative67.includes("acc = acc + 50"),
      JSON.stringify({
        peerStepped9,
        crossOut67,
        bookAHasEdit: bookANative67.includes("' safe deferred comment in BookA"),
        bookBHasEdit: bookBNative67.includes("acc = acc + 50"),
      }),
    );

    await assertFullParity("T67d 4-way parity on DebugFixture!CrossBookMod", CROSS_MOD);
    await api.pane("open", { module: CROSS_MOD, project: peerProjectId67 });
    await waitFor("T67d2 PeerBreakBook open", async () => isProj67((await api.state()).shownProject, peerBookName67), {
      budgetMs: 5000,
    });
    const pAll67 = await api.parityAll();
    const peerSurface67 = await activeModelText();
    check(
      "T67d2 4-way parity on PeerBreakBook!CrossBookMod",
      norm(bookBNative67) === norm(peerSurface67) && pAll67.agreed === true,
      `surfaceMatch=${norm(bookBNative67) === norm(peerSurface67)}, parityAll=${pAll67.agreed}`,
    );

    // T67e: Reset-required edit in caller BookA while paused in BookB -> Reset and Apply flushes BOTH workbooks!
    await api.pane("open", { module: CROSS_MOD, project });
    await waitFor("T67e BookA open", async () => isProj67((await api.state()).shownProject, projectName), { budgetMs: 5000 });
    await api.caret(6, { module: CROSS_MOD, project });
    await wait(150);
    await api.command("run");
    await waitFor(
      "T67e paused in PeerBreakBook",
      async () => (await api.state()).debugMode === "break" && isProj67((await api.state()).shownProject, peerBookName67),
      { budgetMs: 8000 },
    );
    const bCurr67 = await activeModelText();
    await setActiveModelText(bCurr67 + "\r\n' peer post-reset comment");
    await api.pane("open", { module: CROSS_MOD, project });
    await waitFor("T67e BookA active", async () => isProj67((await api.state()).shownProject, projectName), { budgetMs: 5000 });
    const aCurr67 = await activeModelText();
    await setActiveModelText(aCurr67 + "\r\n\r\nPublic Sub AddedWhilePeerPaused()\r\nEnd Sub");
    await wait(250);
    const step67e = await api.command("stepOver");
    await waitFor("T67e Reset modal", hasBreakModal, { budgetMs: 5000 });
    await clickResetAndApply();
    await waitFor("T67e design", async () => (await api.state()).debugMode === "design", { budgetMs: 8000 });
    const flushedBoth67 = await waitFor(
      "T67e both workbooks flushed",
      async () => {
        const a = (await api.readModule(CROSS_MOD, project)).text ?? "";
        const b = (await api.readModule(CROSS_MOD, peerProjectId67)).text ?? "";
        return a.includes("AddedWhilePeerPaused") && b.includes("' peer post-reset comment") ? true : null;
      },
      { budgetMs: 6000 },
    ).catch(() => false);
    check(
      "T67e Reset-required edit in caller BookA while paused in BookB prompted Reset modal and 'Reset and Apply' flushed BOTH workbooks",
      step67e.ran === false && flushedBoth67 === true,
      JSON.stringify({ step67eRan: step67e.ran, flushedBoth67 }),
    );
  } finally {
    if (ENABLE_WIN32_KEYS) dismissStandingDialogs64();
    if (await hasBreakModal()) await clickKeepDebugging().catch(() => {});
    if ((await api.state()).debugMode !== "design") {
      await api.command("reset").catch(() => {});
      await wait(300);
    }
    if (peerBookName67) {
      await api.pane("close", { module: CROSS_MOD, project: peerProjectId67, answer: "discard" }).catch(() => {});
      await api.file("close", { project: peerProjectId67 || peerBookName67, saveChanges: 0 }).catch(async () => {
        await api.file("close", { project: peerBookName67, saveChanges: 0 }).catch(() => {});
      });
    }
    try {
      rmSync(peerFilePath67, { force: true });
    } catch {}
    await api.pane("close", { module: CROSS_MOD, project, answer: "discard" }).catch(() => {});
    await api.pane("close", { module: MOD_GAP, project, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: CROSS_MOD, project }).catch(() => {});
    await api.component("remove", { name: MOD_GAP, project }).catch(() => {});
  }

  // Clean up scratch modules before deterministic COM wrapper count check
  await api.pane("close", { module: MOD_A, project, answer: "discard" }).catch(() => {});
  await api.pane("close", { module: MOD_B, project, answer: "discard" }).catch(() => {});
  await api.component("remove", { name: MOD_A, project });
  await api.component("remove", { name: MOD_B, project });
  await wait(500);
  const comAfter = (await api.stats()).comWrappersLive;
  check(
    "T68 COM wrappers remain balanced after all 67 break-mode torture suites",
    Math.abs(comAfter - comBefore) <= 10,
    `before=${comBefore}, after=${comAfter}`,
  );
} finally {
  // Always clean up scratch modules and restore design mode
  try {
    if (await hasBreakModal()) await clickKeepDebugging();
  } catch {}
  try {
    const s = await api.state();
    if (s.nativeVbeMode) await api.frame("xlide");
    if (s.debugMode !== "design") await api.command("reset");
  } catch {}
  try {
    await api.pane("close", { module: MOD_A, project, answer: "discard" });
  } catch {}
  try {
    await api.pane("close", { module: MOD_B, project, answer: "discard" });
  } catch {}
  try {
    await api.component("remove", { name: MOD_A, project });
  } catch {}
  try {
    await api.component("remove", { name: MOD_B, project });
  } catch {}
  try {
    await api.command("save");
  } catch {}
}

process.exit(done());
