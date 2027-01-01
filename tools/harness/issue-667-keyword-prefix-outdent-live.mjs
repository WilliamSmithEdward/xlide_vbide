/*
 * Live 64-bit Excel end-to-end regression suite for issue #667:
 *   "Typing a variable name that starts with 'case' outside a Select Case block moves the line
 *    one indent level to the left"
 *
 * Drives real character-by-character Monaco typing (`api.act("insert")` / `api.act("press")`,
 * zero SendKeys or foreground focus dependency) against the built XLIDE add-in in live Excel and
 * verifies Monaco state + VBE CodeModule parity across:
 *   1. Exact @oe-jp repro (`caseCount = 1` + Enter) outside Select Case across all 3 Code Style
 *      configs (`indent.case = true`, `indent.case = false`, `codeStyle.enabled = false`).
 *   2. Deeper nesting (8sp inside `If`), `_` / digit / uppercase / `caseElse`, tab-indented
 *      `\tcaseCount = 1`, selection-replace (`x` -> `caseCount`), and Function/Property bodies.
 *   3. All sibling single-word `decreaseIndentPattern` keywords (`nextItem`, `loopCount`, `wendy`,
 *      `elseValue`, `elseIfCount`, `endIfCount`) BOTH outside AND inside their own blocks, plus
 *      real `ElseIf x = 1 Then` (single outdent) and stray `End Select` outside Select Case.
 *   4. Unicode / Japanese identifier prefixes (`case数`, `caseあ`, `caseア`, `caseé`) + Enter
 *      outside and inside Select Case (zero false outdent, zero false +4sp Enter indent).
 *   5. Backspace and Backspace + retype recovery inside Select Case (`case`->BS->`eCount`,
 *      `case `->BS->`Count`) and inside For (`next`->BS->`tItem`).
 *   6. Multi-cursor typing (`caseCount = 1` inside Select Case; `nextItem = 1` inside/outside For).
 *   7. Tab-indented `Select Case` (`\tSelect Case x` -> `\t\tCase 2`) keeping tabs instead of 8sp.
 *   8. Closed single-line blocks + Enter (`Select Case x: Case 1: End Select`,
 *      `For i = 1 To 5: Next i`, `With obj: End With`) keeping current indent (no false +4sp).
 */

import { open, reporter, scratchModule, wait } from "./xlide-api.mjs";

const api = await open({});
const project = await api.project();
const projectId = project.projectId;
const { check, done } = reporter();

async function waitFor(what, predicate, { budgetMs = 15000, pollMs = 100 } = {}) {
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

async function typeChars(text, delayMs = 20) {
  for (const ch of text) {
    await api.act("insert", { text: ch });
    await wait(delayMs);
  }
}

async function liveLines(modName) {
  const text = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  return text.split(/\r?\n/);
}

async function loadSource(modName, src, marker) {
  await api.writeModule(modName, src, projectId);
  await waitFor(`module synced (${marker})`, async () => {
    const text = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return text.includes(marker) ? text : null;
  });
  await wait(80);
}

async function setCodeStyle({ enabled = true, indentCase = true } = {}) {
  await api.ask(`(async () => {
    const cur = window.xlideUi.state().settings;
    const nextCodeStyle = {
      ...(cur.codeStyle ?? {}),
      enabled: ${enabled ? "true" : "false"},
      preset: "default",
      rules: {
        ...((cur.codeStyle && cur.codeStyle.rules) || {}),
        indent: { enabled: true, options: { case: ${indentCase ? "true" : "false"} } },
      },
    };
    window.xlideBridge.handle({
      type: "setSettings",
      ...cur,
      blockLayout: "compact",
      codeStyle: nextCodeStyle,
    });
    await new Promise((r) => setTimeout(r, 80));
  })()`);
}

const modName = `Case667_${process.pid}`;
const scratch = scratchModule(api, projectId, modName);
const initialSettings = await api.ask(`window.xlideUi.state().settings`);

console.log(`issue #667 live Excel keyword-prefix auto-outdent check (${modName})\n`);

try {
  await api.component("add", { kind: "module", name: modName, project: projectId });
  await api.pane("open", { module: modName, project: projectId });
  await waitFor(`${modName} shown`, async () => {
    const st = await api.state();
    return st.shownModule?.toLowerCase() === modName.toLowerCase() ? st : null;
  });

  // 1. Exact @oe-jp repro across all 3 Code Style configurations.
  for (const cfg of [
    { label: "indent.case = true", enabled: true, indentCase: true },
    { label: "indent.case = false", enabled: true, indentCase: false },
    { label: "codeStyle disabled", enabled: false, indentCase: false },
  ]) {
    await setCodeStyle(cfg);
    await loadSource(
      modName,
      [
        "Option Explicit",
        "",
        `Sub Test_${cfg.indentCase ? "T" : cfg.enabled ? "F" : "Off"}()`,
        "    Dim caseCount As Long",
        "    ",
        "End Sub",
        "",
      ].join("\r\n"),
      `Sub Test_${cfg.indentCase ? "T" : cfg.enabled ? "F" : "Off"}()`,
    );
    await api.act("select", { clear: 1, line: 5, column: 5 });
    await wait(60);

    await typeChars("case");
    await wait(60);
    const atCase = (await liveLines(modName))[4];
    await typeChars("Count = 1");
    await api.act("press", { key: "Enter" });
    await wait(120);
    const afterEnter = await liveLines(modName);
    check(
      `exact @oe-jp repro (${cfg.label}): case -> caseCount = 1 + Enter keeps 4 spaces`,
      atCase === "    case" && afterEnter[4] === "    caseCount = 1" && afterEnter[5] === "    ",
      JSON.stringify({ atCase, l5: afterEnter[4], l6: afterEnter[5] }),
    );
  }

  // Verify VBE write-back parity on the exact repro.
  await waitFor("VBE synced caseCount = 1", async () => {
    const vbe = (await api.readModule(modName, projectId, { live: false })).text ?? "";
    return vbe.includes("    caseCount = 1") ? vbe : null;
  });

  await setCodeStyle({ enabled: true, indentCase: true });

  // 2. Deeper nesting (8sp inside If), variants (_ / digit / uppercase / caseElse), selection replace, and tab-indented caseCount.
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Function Variants667() As Long",
      "    If True Then",
      "        ",
      "    End If",
      "    ",
      "    ",
      "    ",
      "    ",
      "    x",
      "End Function",
      "",
    ].join("\r\n"),
    "Function Variants667()",
  );

  await api.act("select", { clear: 1, line: 4, column: 9 });
  await typeChars("caseCount = 1");
  await api.act("select", { clear: 1, line: 6, column: 5 });
  await typeChars("case_id = 1");
  await api.act("select", { clear: 1, line: 7, column: 5 });
  await typeChars("case1 = 1");
  await api.act("select", { clear: 1, line: 8, column: 5 });
  await typeChars("CASE_TOTAL = 1");
  await api.act("select", { clear: 1, line: 9, column: 5 });
  await typeChars("caseElse = 1");
  // Selection-replace `x` -> `caseCount` on line 10.
  await api.act("select", { startLine: 10, startColumn: 5, endLine: 10, endColumn: 6 });
  await typeChars("caseCount = 2");
  await wait(120);

  const varLines = await liveLines(modName);
  check(
    "deep nesting, case_id, case1, CASE_TOTAL, caseElse, and selection-replace preserve indent",
    varLines[3] === "        caseCount = 1" &&
      varLines[5] === "    case_id = 1" &&
      varLines[6] === "    case1 = 1" &&
      varLines[7] === "    CASE_TOTAL = 1" &&
      varLines[8] === "    caseElse = 1" &&
      varLines[9] === "    caseCount = 2",
    JSON.stringify(varLines.slice(3, 10)),
  );

  // 2b. Autocomplete (`Ctrl+Space` + accept) outside Select Case (`caseCount`) and inside For (`nextItem`).
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Sub Complete667()",
      "    Dim caseCount As Long",
      "    Dim nextItem As Long",
      "    Dim i As Long",
      "    ",
      "    For i = 1 To 10",
      "        ",
      "    Next i",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub Complete667()",
  );
  async function acceptSuggestItem(expectedLabel) {
    await waitFor(`suggest widget visible with ${expectedLabel}`, async () => {
      const labels = await api.ask(`(() => {
        const els = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")];
        const names = els.map(el => el.querySelector(".label-name")?.textContent?.trim() ?? "");
        return names.includes(${JSON.stringify(expectedLabel)}) ? names : null;
      })()`);
      return labels;
    });
    await api.ask(`(() => {
      const els = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")];
      const match = els.find(el => (el.querySelector(".label-name")?.textContent?.trim() ?? "") === ${JSON.stringify(expectedLabel)});
      if (!match) return false;
      const r = match.getBoundingClientRect();
      const opts = { bubbles: true, cancelable: true, view: window, button: 0, buttons: 1, clientX: r.left + r.width / 2, clientY: r.top + r.height / 2 };
      match.dispatchEvent(new MouseEvent("mousedown", opts));
      match.dispatchEvent(new MouseEvent("mouseup", { ...opts, buttons: 0 }));
      match.dispatchEvent(new MouseEvent("click", { ...opts, buttons: 0 }));
      return true;
    })()`);
    await wait(160);
  }

  await api.act("select", { clear: 1, line: 6, column: 5 });
  await wait(60);
  await typeChars("case");
  await api.act("editorAction", { id: "editor.action.triggerSuggest" });
  await acceptSuggestItem("caseCount");
  const compCaseLine = (await liveLines(modName))[5];

  await api.act("select", { clear: 1, line: 8, column: 9 });
  await wait(60);
  await typeChars("next");
  await api.act("editorAction", { id: "editor.action.triggerSuggest" });
  await acceptSuggestItem("nextItem");
  const compNextLine = (await liveLines(modName))[7];

  check(
    "accepting `caseCount` outside Select Case and `nextItem` inside For from Ctrl+Space autocomplete preserves indent",
    compCaseLine === "    caseCount" && compNextLine === "        nextItem",
    JSON.stringify({ compCaseLine, compNextLine }),
  );

  // 3. All sibling single-word keywords OUTSIDE and INSIDE their own blocks + real ElseIf + stray End Select.
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Sub KeywordsOutsideAndInside667()",
      "    ",
      "    ",
      "    ",
      "    ",
      "    ",
      "    ",
      "    For i = 1 To 10",
      "        ",
      "    Next i",
      "    Do While True",
      "        ",
      "    Loop",
      "    While True",
      "        ",
      "    Wend",
      "    If True Then",
      "        ",
      "        ",
      "        ",
      "        ",
      "        ",
      "    End If",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub KeywordsOutsideAndInside667()",
  );

  const kwCases = [
    [3, 5, "nextItem = 1"],
    [4, 5, "loopCount = 1"],
    [5, 5, "wendy = 1"],
    [6, 5, "elseValue = 1"],
    [7, 5, "elseIfCount = 1"],
    [8, 5, "endIfCount = 1"],
    [10, 9, "nextItem = 2"],
    [13, 9, "loopCount = 2"],
    [16, 9, "wendy = 2"],
    [19, 9, "elseValue = 2"],
    [20, 9, "elseIfCount = 2"],
    [21, 9, "endIfCount = 2"],
    [22, 9, "End Select"],
    [23, 9, "ElseIf x = 1 Then"],
  ];
  for (const [ln, col, text] of kwCases) {
    await api.act("select", { clear: 1, line: ln, column: col });
    await wait(40);
    await typeChars(text);
    await wait(80);
  }

  const kwLines = await liveLines(modName);
  check(
    "all 6 sibling keywords outside blocks preserve 4 spaces (nextItem, loopCount, wendy, elseValue, elseIfCount, endIfCount)",
    kwLines[2] === "    nextItem = 1" &&
      kwLines[3] === "    loopCount = 1" &&
      kwLines[4] === "    wendy = 1" &&
      kwLines[5] === "    elseValue = 1" &&
      kwLines[6] === "    elseIfCount = 1" &&
      kwLines[7] === "    endIfCount = 1",
    JSON.stringify(kwLines.slice(2, 8)),
  );
  check(
    "all 6 sibling keywords inside their own blocks restore 8 spaces; stray End Select keeps 8 spaces; real ElseIf aligns to 4 spaces",
    kwLines[9] === "        nextItem = 2" &&
      kwLines[12] === "        loopCount = 2" &&
      kwLines[15] === "        wendy = 2" &&
      kwLines[18] === "        elseValue = 2" &&
      kwLines[19] === "        elseIfCount = 2" &&
      kwLines[20] === "        endIfCount = 2" &&
      kwLines[21] === "        End Select" &&
      kwLines[22] === "    ElseIf x = 1 Then",
    JSON.stringify({
      forLine: kwLines[9],
      doLine: kwLines[12],
      whileLine: kwLines[15],
      ifSlice: kwLines.slice(18, 23),
    }),
  );

  // 4. Unicode / Japanese identifier prefixes + Enter outside AND inside Select Case.
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Sub Unicode667(ByVal x As Long)",
      "    ",
      "    Select Case x",
      "        Case 1",
      "            ",
      "    End Select",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub Unicode667(",
  );

  for (const ident of ["case数 = 1", "caseあ = 1", "caseア = 1", "caseé = 1"]) {
    await loadSource(
      modName,
      [
        "Option Explicit",
        "Sub Unicode667(ByVal x As Long)",
        "    ",
        "    Select Case x",
        "        Case 1",
        "            ",
        "    End Select",
        "End Sub",
        "",
      ].join("\r\n"),
      "Sub Unicode667(",
    );
    await api.act("select", { clear: 1, line: 3, column: 5 });
    await typeChars(ident);
    await api.act("press", { key: "Enter" });
    await wait(80);
    // Select Case body shifted down by 1 line to line 7.
    await api.act("select", { clear: 1, line: 7, column: 13 });
    await typeChars(ident);
    await api.act("press", { key: "Enter" });
    await wait(80);
    const uLines = await liveLines(modName);
    check(
      `Unicode \`${ident}\` + Enter keeps 4sp outside and 12sp inside Select Case without false +4sp`,
      uLines[2] === `    ${ident}` &&
        uLines[3] === "    " &&
        uLines[6] === `            ${ident}` &&
        uLines[7] === "            ",
      JSON.stringify({ out: [uLines[2], uLines[3]], inside: [uLines[6], uLines[7]] }),
    );
  }

  // 5. Backspace and Backspace + retype inside Select Case and For.
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Sub Backspace667(ByVal x As Long)",
      "    Select Case x",
      "        Case 1",
      "            ",
      "            ",
      "    End Select",
      "    For i = 1 To 10",
      "        ",
      "    Next i",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub Backspace667(",
  );

  // 5a: `case` -> Backspace -> `eCount = 1` inside Select Case (12sp).
  await api.act("select", { clear: 1, line: 5, column: 13 });
  await typeChars("case");
  await api.act("press", { key: "Backspace" });
  await wait(80);
  const afterCaseBs = (await liveLines(modName))[4];
  await typeChars("eCount = 1");
  await wait(80);

  // 5b: `case ` (aligns 12 -> 8sp) -> Backspace (restores 12sp) -> `Count = 2`.
  await api.act("select", { clear: 1, line: 6, column: 13 });
  await typeChars("case ");
  await wait(80);
  const atCaseSpace = (await liveLines(modName))[5];
  await api.act("press", { key: "Backspace" });
  await wait(80);
  const afterSpaceBs = (await liveLines(modName))[5];
  await typeChars("Count = 2");
  await wait(80);

  // 5c: `next` (outdents 8 -> 4sp) -> Backspace (restores 8sp) -> `tItem = 3` inside For.
  await api.act("select", { clear: 1, line: 9, column: 9 });
  await typeChars("next");
  await wait(80);
  await api.act("press", { key: "Backspace" });
  await wait(80);
  const afterNextBs = (await liveLines(modName))[8];
  await typeChars("tItem = 3");
  await wait(100);

  const bsLines = await liveLines(modName);
  check(
    "Backspace + retype restores body indent in Select Case (`case`/BS, `case `/BS) and For (`next`/BS)",
    afterCaseBs === "            cas" &&
      bsLines[4] === "            caseCount = 1" &&
      atCaseSpace === "        case " &&
      afterSpaceBs === "            case" &&
      bsLines[5] === "            caseCount = 2" &&
      afterNextBs === "        nex" &&
      bsLines[8] === "        nextItem = 3",
    JSON.stringify({
      afterCaseBs,
      l5: bsLines[4],
      atCaseSpace,
      afterSpaceBs,
      l6: bsLines[5],
      afterNextBs,
      l9: bsLines[8],
    }),
  );

  // 6. Multi-cursor typing (`caseCount = 1` inside Select Case; `nextItem = 1` inside & outside For).
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Sub MultiCursor667(ByVal x As Long)",
      "    Select Case x",
      "        Case 1",
      "            ",
      "            ",
      "    End Select",
      "    For i = 1 To 10",
      "        ",
      "        ",
      "    Next i",
      "    ",
      "    ",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub MultiCursor667(",
  );

  // Set two cursors on lines 5 & 6 (12sp inside Select Case) via real Ctrl+Alt+Down and type `caseCount = 1`.
  await api.act("select", { clear: 1, line: 5, column: 13 });
  await api.act("editorAction", { id: "editor.action.insertCursorBelow" });
  await wait(60);
  await typeChars("caseCount = 1");
  await wait(100);

  // Set two cursors on lines 9 & 10 (8sp inside For) and type `nextItem = 1`.
  await api.act("select", { clear: 1, line: 9, column: 9 });
  await api.act("editorAction", { id: "editor.action.insertCursorBelow" });
  await wait(60);
  await typeChars("nextItem = 1");
  await wait(100);

  // Set two cursors on lines 12 & 13 (4sp outside For) and type `nextItem = 2`.
  await api.act("select", { clear: 1, line: 12, column: 5 });
  await api.act("editorAction", { id: "editor.action.insertCursorBelow" });
  await wait(60);
  await typeChars("nextItem = 2");
  await wait(120);

  const mcLines = await liveLines(modName);
  check(
    "multi-cursor typing preserves indentation on all cursors (caseCount inside Select Case, nextItem inside/outside For)",
    mcLines[4] === "            caseCount = 1" &&
      mcLines[5] === "            caseCount = 1" &&
      mcLines[8] === "        nextItem = 1" &&
      mcLines[9] === "        nextItem = 1" &&
      mcLines[11] === "    nextItem = 2" &&
      mcLines[12] === "    nextItem = 2",
    JSON.stringify({
      caseLines: [mcLines[4], mcLines[5]],
      forInside: [mcLines[8], mcLines[9]],
      forOutside: [mcLines[11], mcLines[12]],
    }),
  );

  // 7. Literal tab-indented lines in Monaco (`\tcaseCount = 1` outside Select Case and
  //    `\tSelect Case x` -> `\t\tcase 2`) keep tabs without collapsing or mixing spaces.
  //    (Seeded directly into Monaco's model because VBE7 expands tabs on writeModule.)
  const tabbedSrc = [
    "Option Explicit",
    "Sub TabbedSelect667(ByVal x As Long)",
    "\t",
    "\tSelect Case x",
    "\t\tCase 1",
    "\t\t\tDebug.Print 1",
    "\t\t\t",
    "\tEnd Select",
    "End Sub",
    "",
  ].join("\n");
  await api.ask(`(() => {
    const model = window.xlideBridge.hostActiveModel();
    model.setValue(${JSON.stringify(tabbedSrc)});
    return true;
  })()`);
  await wait(80);
  await api.act("select", { clear: 1, line: 3, column: 2 });
  await wait(50);
  await typeChars("caseCount = 1");
  await api.act("select", { clear: 1, line: 7, column: 4 });
  await wait(50);
  await typeChars("case 2");
  await wait(120);
  const tabLines = await liveLines(modName);
  check(
    "tab-indented Monaco lines keep `\\tcaseCount = 1` and align typed `case 2` to `\\t\\t` instead of expanding to spaces",
    tabLines[2] === "\tcaseCount = 1" && /^\t\t[Cc]ase 2$/.test(tabLines[6] ?? ""),
    JSON.stringify([tabLines[2], tabLines[6]]),
  );

  // 8. Closed single-line blocks + Enter do not falsely add +4 spaces.
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Sub ClosedBlocks667(ByVal x As Long, ByVal obj As Object)",
      "    Select Case x: Case 1: End Select",
      "    For i = 1 To 5: Next i",
      "    With obj: End With",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub ClosedBlocks667(",
  );
  await api.act("select", { clear: 1, line: 3, column: 38 });
  await api.act("press", { key: "Enter" });
  await wait(80);
  await api.act("select", { clear: 1, line: 5, column: 27 });
  await api.act("press", { key: "Enter" });
  await wait(80);
  await api.act("select", { clear: 1, line: 7, column: 23 });
  await api.act("press", { key: "Enter" });
  await wait(100);
  const closedLines = await liveLines(modName);
  check(
    "Enter after closed single-line Select Case, For, and With keeps 4-space indent instead of adding +4sp",
    closedLines[3] === "    " && closedLines[5] === "    " && closedLines[7] === "    ",
    JSON.stringify([closedLines[3], closedLines[5], closedLines[7]]),
  );

  // 9. Final parity check across Monaco, VBE CodeModule, and analyzer engine.
  await waitFor("final parity settled", async () => {
    const p = await api.parityAll();
    return p.agreed ? p : null;
  });
  const parity = await api.parityAll();
  check(
    "full Monaco / VBE CodeModule / analyzer engine parity agrees after all #667 typing tests",
    parity.agreed === true,
    JSON.stringify({ agreed: parity.agreed, stale: parity.stale }),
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
