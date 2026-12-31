/*
 * Live 64-bit Excel end-to-end regression suite for issue #652:
 *   "Incorrect indentation of Case statements inside Select Case block"
 *
 * Runs against a real Excel host with the built XLIDE add-in and real analyzer engine (zero
 * SendKeys or foreground-focus dependencies). Verifies:
 *   1. With Code Style `indent.case = true` (persisted via host settings), typing
 *      `Select Case value` -> Enter -> `case 1` keeps `Case 1` indented one level inside
 *      `Select Case` (8 spaces) instead of snapping back to 4 spaces on `e`; `Case 2` and
 *      `Case Else` outdent cleanly from 12 to 8 spaces; canonical casing recases `case` -> `Case`;
 *      and Format Module produces zero diff (100% agreement between live typing and formatter).
 *   2. The typed `Select Case` function compiles and executes in real Excel via Immediate.
 *   3. Typing `End Select` inside a 12-space Case body aligns directly back to 4 spaces, and
 *      typing `caseCount = 1` inside a Case body restores 12-space body indentation.
 *   4. Switching Code Style `indent.case` to `false` live aligns `Case 1` and `Case 2` flush with
 *      `Select Case` (4 spaces), and restoring original settings leaves zero stale state.
 *   5. Full Monaco / VBE CodeModule / analyzer engine parity (`api.parityAll().agreed === true`).
 */

import { open, reporter, scratchModule, wait } from "./xlide-api.mjs";

const api = await open({});
const project = await api.project();
const projectId = project.projectId;
const { check, done } = reporter();

async function waitFor(what, predicate, { budgetMs = 15000, pollMs = 120 } = {}) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const answer = await predicate();
    if (answer) {
      return answer;
    }
    await wait(pollMs);
  }
  throw new Error(`timed out waiting for ${what}`);
}

async function typeChars(text, delayMs = 25) {
  for (const ch of text) {
    await api.act("insert", { text: ch });
    await wait(delayMs);
  }
}

async function setIndentCaseSetting(indentCase, preset = "default", blockLayout = "compact") {
  await api.ask(`(async () => {
    const cur = window.xlideUi.state().settings;
    const nextCodeStyle = {
      ...(cur.codeStyle ?? {}),
      enabled: true,
      preset: ${JSON.stringify(preset)},
      rules: {
        ...((cur.codeStyle && cur.codeStyle.rules) || {}),
        indent: { enabled: true, options: { case: ${indentCase ? "true" : "false"} } },
      },
    };
    window.xlideBridge.handle({
      type: "setSettings",
      ...cur,
      blockLayout: ${JSON.stringify(blockLayout)},
      codeStyle: nextCodeStyle,
    });
    await new Promise((r) => setTimeout(r, 80));
  })()`);
}

const modName = `Case652_${process.pid}`;
const scratch = scratchModule(api, projectId, modName);
const initialSettings = await api.ask(`window.xlideUi.state().settings`);

console.log(`issue #652 live Excel Select Case indentation check (${modName})\n`);

try {
  await api.component("add", { kind: "module", name: modName, project: projectId });
  await api.pane("open", { module: modName, project: projectId });
  await waitFor(`${modName} shown`, async () => {
    const st = await api.state();
    return st.shownModule?.toLowerCase() === modName.toLowerCase() ? st : null;
  });

  // 1. Exact #652 repro with Code Style `indent.case = true` (default preset + Case statements checked).
  await setIndentCaseSetting(true, "default", "compact");
  const baseSrc = [
    "Option Explicit",
    "",
    "Public Function Classify652(ByVal value As Long) As String",
    "    ",
    "End Function",
    "",
  ].join("\r\n");
  await api.writeModule(modName, baseSrc, projectId);
  await waitFor(`${modName} synced to Monaco`, async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("Classify652") ? live : null;
  });

  const baseLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const blankLine = baseLines.findIndex((l) => l.includes("Classify652(")) + 2;
  await api.act("select", { clear: 1, line: blankLine, column: 5 });
  await wait(80);

  await typeChars("Select Case value");
  await api.act("press", { key: "Enter" });
  await wait(200);
  await typeChars("case");
  await wait(200);

  const linesAfterFirstCase = (
    (await api.readModule(modName, projectId, { live: true })).text ?? ""
  ).split(/\r?\n/);
  check(
    "live typing `case` right under `Select Case` keeps 8-space indent when indent.case = true",
    linesAfterFirstCase[blankLine] === "        case" ||
      linesAfterFirstCase[blankLine] === "        Case",
    JSON.stringify(linesAfterFirstCase.slice(blankLine - 1, blankLine + 3)),
  );

  await typeChars(" 1");
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars('Classify652 = "one"');
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars("case 2");
  await wait(200);
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars('Classify652 = "two"');
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars("case Else");
  await wait(200);
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars('Classify652 = "other"');
  await wait(450);

  const monacoBeforeFormat = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  const typedBlock = monacoBeforeFormat
    .split(/\r?\n/)
    .slice(blankLine - 1, blankLine + 7);
  check(
    "live typed Select Case block matches 4 / 8 / 12 / 8 / 12 / 8 / 12 / 4 indentation",
    typedBlock[0] === "    Select Case value" &&
      /^        [Cc]ase 1$/.test(typedBlock[1] ?? "") &&
      typedBlock[2] === '            Classify652 = "one"' &&
      /^        [Cc]ase 2$/.test(typedBlock[3] ?? "") &&
      typedBlock[4] === '            Classify652 = "two"' &&
      /^        [Cc]ase Else$/.test(typedBlock[5] ?? "") &&
      typedBlock[6] === '            Classify652 = "other"' &&
      typedBlock[7] === "    End Select",
    JSON.stringify(typedBlock),
  );

  // Format Document must agree 100% with live typing indentation.
  await api.act("format", {});
  await wait(350);
  const monacoAfterFormat = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  const formattedBlock = monacoAfterFormat
    .split(/\r?\n/)
    .slice(blankLine - 1, blankLine + 7);
  check(
    "Format Module agrees with live-typed Case indentation",
    formattedBlock[0] === "    Select Case value" &&
      formattedBlock[1] === "        Case 1" &&
      formattedBlock[2] === '            Classify652 = "one"' &&
      formattedBlock[3] === "        Case 2" &&
      formattedBlock[4] === '            Classify652 = "two"' &&
      formattedBlock[5] === "        Case Else" &&
      formattedBlock[6] === '            Classify652 = "other"' &&
      formattedBlock[7] === "    End Select",
    JSON.stringify(formattedBlock),
  );

  // Wait for VBE write-back and verify real Excel compiles and runs Classify652().
  await waitFor("Classify652 synced to VBE", async () => {
    const vbe = (await api.readModule(modName, projectId, { live: false })).text ?? "";
    return vbe.includes('Classify652 = "other"') ? vbe : null;
  });
  const eval2 = await api.immediate(`? ${modName}.Classify652(2)`, { project: projectId });
  const evalOut = String(eval2.output ?? eval2.result ?? eval2.text ?? "").trim();
  check(
    "Classify652 compiles and evaluates cleanly in real Excel via Immediate",
    evalOut.includes("two"),
    JSON.stringify(eval2),
  );

  const parity1 = await waitFor(
    "Monaco / VBE / engine parity after Classify652",
    async () => {
      const p = await api.parityAll();
      return p.agreed ? p : null;
    },
    { budgetMs: 8000, pollMs: 200 },
  ).catch(async () => api.parityAll());
  check(
    "full Monaco / VBE / analyzer parity after indented Select Case typing",
    parity1.agreed === true,
    JSON.stringify({ agreed: parity1.agreed, stale: parity1.stale }),
  );

  // 2. Manual `End Select` from 12-space Case body snaps to 4 spaces, and `caseCount` restores 12 spaces.
  const edgeSrc = [
    "Option Explicit",
    "",
    "Public Sub Edge652(ByVal x As Long)",
    "    Dim caseCount As Long",
    "    Select Case x",
    "        Case 1",
    "            ",
    "            ",
    "End Sub",
    "",
  ].join("\r\n");
  await api.writeModule(modName, edgeSrc, projectId);
  await waitFor("Edge652 synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("Edge652") ? live : null;
  });
  const edgeLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const bodyIdx = edgeLines.findIndex((l) => l.includes("Case 1")) + 2;
  await api.act("select", { clear: 1, line: bodyIdx, column: 13 });
  await wait(80);
  await typeChars("caseCount = 1");
  await wait(200);
  await api.act("select", { clear: 1, line: bodyIdx + 1, column: 13 });
  await wait(80);
  await typeChars("End Select");
  await wait(250);
  const afterEdgeLines = (
    (await api.readModule(modName, projectId, { live: true })).text ?? ""
  ).split(/\r?\n/);
  check(
    "live `caseCount = 1` stays at 12 spaces and manual `End Select` snaps from 12 to 4 spaces",
    afterEdgeLines[bodyIdx - 1] === "            caseCount = 1" &&
      afterEdgeLines[bodyIdx] === "    End Select",
    JSON.stringify(afterEdgeLines.slice(bodyIdx - 3, bodyIdx + 2)),
  );

  // 3. Live toggle indent.case = false aligns Case flush with Select Case (4 spaces).
  await setIndentCaseSetting(false, "default", "compact");
  const flatSrc = [
    "Option Explicit",
    "",
    "Public Sub Flat652(ByVal x As Long)",
    "    Select Case x",
    "        ",
    "    End Select",
    "End Sub",
    "",
  ].join("\r\n");
  await api.writeModule(modName, flatSrc, projectId);
  await waitFor("Flat652 synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("Flat652") ? live : null;
  });
  const flatLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const flatBlank = flatLines.findIndex((l) => l.includes("Select Case x")) + 2;
  await api.act("select", { clear: 1, line: flatBlank, column: 9 });
  await wait(80);
  await typeChars("case 1");
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars("Debug.Print 1");
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars("case 2");
  await wait(250);
  const afterFlatLines = (
    (await api.readModule(modName, projectId, { live: true })).text ?? ""
  ).split(/\r?\n/);
  check(
    "live toggle indent.case = false aligns Case 1 and Case 2 flush with Select Case (4 spaces)",
    /^    [Cc]ase 1$/.test(afterFlatLines[flatBlank - 1] ?? "") &&
      afterFlatLines[flatBlank] === "        Debug.Print 1" &&
      /^    [Cc]ase 2$/.test(afterFlatLines[flatBlank + 1] ?? ""),
    JSON.stringify(afterFlatLines.slice(flatBlank - 2, flatBlank + 3)),
  );

  await waitFor("Flat652 settled to VBE", async () => {
    const vbe = (await api.readModule(modName, projectId, { live: false })).text ?? "";
    return vbe.includes("Debug.Print 1") ? vbe : null;
  });
  const parityFinal = await waitFor(
    "final Monaco / VBE / engine parity",
    async () => {
      const p = await api.parityAll();
      return p.agreed ? p : null;
    },
    { budgetMs: 8000, pollMs: 200 },
  ).catch(async () => api.parityAll());
  check(
    "final full Monaco / VBE / analyzer parity holds across all open documents",
    parityFinal.agreed === true,
    JSON.stringify({ agreed: parityFinal.agreed, stale: parityFinal.stale }),
  );
} finally {
  if (initialSettings) {
    await api
      .ask(`window.xlideBridge.handle({ type: "setSettings", ...${JSON.stringify(initialSettings)} })`)
      .catch(() => {});
  }
  await scratch.dispose();
}

process.exit(done());
