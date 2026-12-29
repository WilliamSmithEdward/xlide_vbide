/*
 * Live Excel regression and parity harness for issue #574:
 * One-way For -> Next loop iterator sync.
 *
 * Deleting or editing the variable name on `Next <var>` (character-by-character with
 * Backspace from the end, Delete from the start, or typing onto bare `Next`) must NEVER
 * modify the `For` / `For Each` header, while editing the iterator on `For` / `For Each`
 * still syncs a matching explicit `Next <var>` and leaves bare `Next` untouched.
 *
 * Run against DebugFixture.xlsm:
 *   powershell -NoProfile -ExecutionPolicy Bypass -File tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\DebugFixture.xlsm
 *   node tools\harness\issue-574-loop-iterator-sync-live.mjs
 */

import { open, reporter, wait } from "./xlide-api.mjs";
import { connectToEditorPage, devtoolsPort, pageKeyboard, plainTyping } from "./page-keys.mjs";

const CRLF = "\r\n";
const MOD_NAME = "ModLoopSync574";
const { check, done } = reporter();

const api = await open({ project: "DebugFixture.xlsm" });
const project = await api.project("DebugFixture.xlsm");
const page = await connectToEditorPage(devtoolsPort(api));
const evaluate = async (expression) =>
  (await page.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true }))
    .result?.value;
const kb = pageKeyboard(page, { settleMs: 120 });
const restoreTyping = await plainTyping(api);

async function until(what, pred, budgetMs = 10000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const val = await pred();
    if (val) return val;
    await wait(120);
  }
  throw new Error(`Timed out waiting for ${what}`);
}

async function getLines() {
  return await evaluate(
    `window.xlideBridge.workspace.activeEditor().getModel().getLinesContent()`,
  );
}

async function focusAt(lineNumber, column) {
  const { result } = await page.send("Runtime.evaluate", {
    expression: "window.xlideBridge.workspace.activeEditor()",
  });
  await page.send("Runtime.callFunctionOn", {
    objectId: result.objectId,
    functionDeclaration:
      "function(ln, col) { this.focus(); this.setPosition({ lineNumber: ln, column: col }); }",
    arguments: [{ value: lineNumber }, { value: column }],
  });
  await wait(120);
}

async function setModuleSource(lines) {
  await api.writeModule(MOD_NAME, lines.join(CRLF), project.projectId, { by: "developer" });
  await until(
    "surface text synced",
    async () => {
      const cur = await getLines();
      return Array.isArray(cur) && cur.length === lines.length && cur[0] === lines[0];
    },
    6000,
  );
  await wait(200);
}

try {
  await api.act("closeDialogs").catch(() => {});
  await api.guard(true);

  await api.component("remove", { name: MOD_NAME, project: project.projectId }).catch(() => {});
  await api.component("add", { name: MOD_NAME, kind: "standard", project: project.projectId });
  await api.pane("open", { module: MOD_NAME, project: project.projectId });
  await until(
    "ModLoopSync574 active",
    async () => (await api.ui()).statusModule === MOD_NAME,
    6000,
  );

  // =========================================================================
  // 1. Exact #574 repro: Backspace from end of `Next ctrl`
  // =========================================================================
  await setModuleSource([
    "Option Explicit",
    "Sub DemoRepro()",
    "    Dim fields As Collection, ctrl As Variant",
    "    For Each ctrl In fields",
    "    Next ctrl",
    "End Sub",
  ]);
  await focusAt(5, 14); // End of `    Next ctrl`
  const afterBs1 = [];
  for (let k = 0; k < 5; k++) {
    await kb.press("Backspace");
    const lines = await getLines();
    afterBs1.push({ forLine: lines[3], nextLine: lines[4] });
  }
  const bsForUntouchedEveryStep = afterBs1.every((s) => s.forLine === "    For Each ctrl In fields");
  const bsFinalLines = await getLines();
  check(
    "1. Backspace from end of 'Next ctrl' never mutates 'For Each ctrl In fields'",
    bsForUntouchedEveryStep && bsFinalLines[4] === "    Next",
    JSON.stringify({ steps: afterBs1 }),
  );

  await wait(700);
  const syncAfterBs = await api.inSync();
  const nativeAfterBs = (await api.readModule(MOD_NAME, project.projectId)).text ?? "";
  check(
    "2. Native VBE module and Monaco surface agree after deleting ctrl with Backspace",
    syncAfterBs.agreed &&
      nativeAfterBs.includes("For Each ctrl In fields") &&
      nativeAfterBs.includes("    Next\r\nEnd Sub"),
    JSON.stringify({ sync: syncAfterBs, native: nativeAfterBs }),
  );

  // =========================================================================
  // 2. Exact #574 repro: Delete from start of `ctrl` on `Next |ctrl`
  // =========================================================================
  await setModuleSource([
    "Option Explicit",
    "Sub DemoRepro()",
    "    Dim fields As Collection, ctrl As Variant",
    "    For Each ctrl In fields",
    "    Next ctrl",
    "End Sub",
  ]);
  await focusAt(5, 10); // Right before `ctrl` in `    Next ctrl`
  const afterDel = [];
  for (let k = 0; k < 4; k++) {
    await kb.press("Delete");
    const lines = await getLines();
    afterDel.push({ forLine: lines[3], nextLine: lines[4] });
  }
  const delForUntouchedEveryStep = afterDel.every((s) => s.forLine === "    For Each ctrl In fields");
  check(
    "3. Delete from start of 'Next |ctrl' never mutates 'For Each ctrl In fields'",
    delForUntouchedEveryStep && afterDel[3].nextLine.trim() === "Next",
    JSON.stringify({ steps: afterDel }),
  );

  // =========================================================================
  // 3. Typing an iterator after bare `Next` never overwrites `For Each`
  // =========================================================================
  await setModuleSource([
    "Option Explicit",
    "Sub DemoRepro()",
    "    Dim fields As Collection, ctrl As Variant",
    "    For Each ctrl In fields",
    "    Next",
    "End Sub",
  ]);
  await focusAt(5, 9); // End of `    Next`
  const afterTypeNext = [];
  for (const ch of " ctrl") {
    await kb.press(ch);
    const lines = await getLines();
    afterTypeNext.push({ forLine: lines[3], nextLine: lines[4] });
  }
  check(
    "4. Typing ' ctrl' after bare 'Next' never overwrites 'For Each ctrl In fields' mid-word",
    afterTypeNext.every((s) => s.forLine === "    For Each ctrl In fields") &&
      afterTypeNext[afterTypeNext.length - 1].nextLine === "    Next ctrl",
    JSON.stringify({ steps: afterTypeNext }),
  );

  // =========================================================================
  // 4. One-way For -> Next sync still works on For Each and numeric For
  // =========================================================================
  await setModuleSource([
    "Option Explicit",
    "Sub DemoForward()",
    "    Dim fields As Collection, ctrl As Variant, i As Long",
    "    For Each ctrl In fields",
    "    Next ctrl",
    "    For i = 1 To 5",
    "    Next i",
    "End Sub",
  ]);
  await focusAt(4, 18); // End of `ctrl` in `    For Each ctrl In fields`
  await kb.press("2");
  const linesAfterForEachEdit = await getLines();
  check(
    "5. Editing iterator on 'For Each ctrl In fields' still syncs explicit 'Next ctrl' -> 'Next ctrl2'",
    linesAfterForEachEdit[3] === "    For Each ctrl2 In fields" &&
      linesAfterForEachEdit[4] === "    Next ctrl2",
    JSON.stringify({ forLine: linesAfterForEachEdit[3], nextLine: linesAfterForEachEdit[4] }),
  );

  await focusAt(6, 10); // End of `i` in `    For i = 1 To 5`
  await kb.type("dx");
  const linesAfterForNumEdit = await getLines();
  check(
    "6. Editing iterator on 'For i = 1 To 5' still syncs explicit 'Next i' -> 'Next idx'",
    linesAfterForNumEdit[5] === "    For idx = 1 To 5" &&
      linesAfterForNumEdit[6] === "    Next idx",
    JSON.stringify({ forLine: linesAfterForNumEdit[5], nextLine: linesAfterForNumEdit[6] }),
  );

  // =========================================================================
  // 5. Bare `Next` stays bare when editing the `For Each` header
  // =========================================================================
  await setModuleSource([
    "Option Explicit",
    "Sub DemoBareNext()",
    "    Dim fields As Collection, ctrl As Variant",
    "    For Each ctrl In fields",
    "    Next",
    "End Sub",
  ]);
  await focusAt(4, 18);
  await kb.press("X");
  const linesAfterBareFor = await getLines();
  check(
    "7. Editing iterator on 'For Each' leaves bare 'Next' untouched",
    linesAfterBareFor[3] === "    For Each ctrlX In fields" && linesAfterBareFor[4] === "    Next",
    JSON.stringify({ forLine: linesAfterBareFor[3], nextLine: linesAfterBareFor[4] }),
  );

  // =========================================================================
  // 6. Nested loops + Undo/Redo + multi-pane parity
  // =========================================================================
  await setModuleSource([
    "Option Explicit",
    "Sub DemoNested()",
    "    Dim groups As Collection, grp As Variant, ctrl As Variant",
    "    For Each grp In groups",
    "        For Each ctrl In grp",
    "        Next ctrl",
    "    Next grp",
    "End Sub",
  ]);
  // Delete `ctrl` from inner `Next ctrl`
  await focusAt(6, 18);
  for (let k = 0; k < 5; k++) {
    await kb.press("Backspace");
  }
  const afterInnerDel = await getLines();
  // Rename outer `grp` -> `grp2`
  await focusAt(4, 17);
  await kb.press("2");
  const afterOuterRename = await getLines();
  check(
    "8. Nested loops: deleting inner 'Next ctrl' keeps both For headers; renaming outer syncs only outer Next",
    afterInnerDel[3] === "    For Each grp In groups" &&
      afterInnerDel[4] === "        For Each ctrl In grp" &&
      afterInnerDel[5] === "        Next" &&
      afterOuterRename[3] === "    For Each grp2 In groups" &&
      afterOuterRename[5] === "        Next" &&
      afterOuterRename[6] === "    Next grp2",
    JSON.stringify({ afterInnerDel, afterOuterRename }),
  );

  // Undo outer rename and verify parity across native VBE, Monaco, and engine
  await kb.press("z", { ctrl: true });
  await wait(700);
  const afterUndo = await getLines();
  const parityAll = await api.parityAll();
  const nativeFinal = (await api.readModule(MOD_NAME, project.projectId)).text ?? "";
  check(
    "9. Undo restores outer For/Next cleanly and parityAll agrees across host, surface, and engine",
    afterUndo[3] === "    For Each grp In groups" &&
      afterUndo[6] === "    Next grp" &&
      parityAll.agreed === true &&
      (parityAll.stale?.length ?? 0) === 0 &&
      nativeFinal.includes("For Each grp In groups") &&
      nativeFinal.includes("        For Each ctrl In grp") &&
      nativeFinal.includes("        Next\r\n    Next grp"),
    JSON.stringify({ afterUndo, parityAll }),
  );
} finally {
  page.socket.close();
  await restoreTyping();
  await api.pane("close", { module: MOD_NAME, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name: MOD_NAME, project: project.projectId }).catch(() => {});
  await api.guard(false, { forget: true }).catch(() => {});
}

process.exit(done());
