/*
 * Issue #651: IntelliSense hints during typing "Exit Sub", "Exit Function", and
 * enclosing procedure/loop Exit statements across standalone, single-line
 * If/ElseIf/Else, colon-separated, and line-numbered VBA statements.
 *
 * Verifies end-to-end inside a real Excel VBE host with the built WebView2 editor and
 * packaged xlide-engine.exe:
 *   1. Reporter's exact GIF flow (`Public Sub TestSub()` -> `If True Then ...`):
 *      - `If True Then ex` and `If True Then exit` offer `Exit Sub` (and exclude
 *        illegal `Exit Function`, `Exit Property`, `Exit For`, `Exit Do`).
 *      - Typing Space after `If True Then Exit` auto-opens the Monaco suggest popup
 *        with `Sub`, and continuing to type `su` (`If True Then Exit su`) keeps `Sub`
 *        in the suggest popup and accepts cleanly to `If True Then Exit Sub` (never
 *        `Exit Exit Sub`).
 *   2. Enclosing `Public Function` and `Public Property Get` context sensitivity:
 *      - `Public Function TestFn() As Long` offers only `Exit Function` / `Function`
 *        (never `Exit Sub` first), and accepting `Exit Function` / `Function` compiles
 *        and executes cleanly via Immediate (`?TestFn()`).
 *      - `Public Property Get PropVal() As Long` offers only `Exit Property` / `Property`.
 *   3. Nested `For` and `Do` loops + closed-loop cleanup:
 *      - Inside `For` + `Do` in a `Function`, `Exit ` offers `['Do', 'For', 'Function']`
 *        ordered innermost-first; after `Next`, `For` is no longer offered.
 *   4. Single-line `ElseIf True Then Exit `, `Else Exit `, colon `Do: If n > 1 Then Exit `,
 *      and line-numbered `10 Exit ` / `20 If True Then Exit ` completions.
 *   5. Full editor/VBE/engine parity (`parityAll()`) and real VBA execution via Immediate.
 *
 * Run via:
 *   node tools\harness\run-live.mjs
 */

import { open, reporter, scratchModule, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const projects = (await api.ui()).explorer?.projects ?? [];
const debugProject = projects.find((one) =>
  one.modules?.some((m) => m.name === "Helper"),
);
const project = debugProject ?? (await api.project());
const { check, done } = reporter();
const projectId = project.projectId ?? project.name;

const suffix = String(process.pid % 100000);
const stdName = `Probe651Std${suffix}`;
const clsName = `Probe651Cls${suffix}`;

const stdScratch = scratchModule(api, projectId, stdName);
const clsScratch = scratchModule(api, projectId, clsName);

const CRLF = "\r\n";

const labelText = (item) =>
  typeof item?.label === "string" ? item.label : (item?.label?.label ?? "");

async function openAndFocusModule(moduleName) {
  await api.pane("open", { module: moduleName, project: projectId });
  await waitFor(
    `${moduleName} active in surface`,
    async () => {
      const ui = await api.ui();
      return ui.focus.model
        ?.toLowerCase()
        .endsWith(`/${moduleName.toLowerCase()}`)
        ? ui
        : null;
    },
    { budgetMs: 12000, pollMs: 150 },
  );
  await wait(250);
}

async function loadModuleIntoSurface(moduleName, lines, sentinel) {
  const text = lines.join(CRLF) + CRLF;
  await api.writeModule(moduleName, text, projectId);
  await openAndFocusModule(moduleName);
  const synced = await waitFor(
    `${moduleName} sentinel (${sentinel}) synced to surface`,
    async () => {
      const live = await api.readModule(moduleName, projectId, { live: true });
      const liveText = live.text ?? "";
      return liveText.includes(sentinel) ? liveText : null;
    },
    { budgetMs: 10000, pollMs: 150 },
  );
  await wait(250);
  return synced.replace(/\r\n/g, "\n").split("\n");
}

function findLineAndEndCol(lines, exactSubstr) {
  const lowerNeedle = exactSubstr.toLowerCase();
  const idx = lines.findIndex((line) =>
    line.toLowerCase().includes(lowerNeedle),
  );
  if (idx < 0) {
    throw new Error(`Could not find line containing: ${exactSubstr}`);
  }
  const col =
    lines[idx].toLowerCase().indexOf(lowerNeedle) + exactSubstr.length + 1;
  return { line: idx + 1, column: col };
}

async function ensureTrailingSpace(lines, exactPrefix) {
  const lowerPrefix = exactPrefix.trimEnd().toLowerCase();
  const idx = lines.findIndex((line) =>
    line.trimEnd().toLowerCase().endsWith(lowerPrefix),
  );
  if (idx < 0) {
    throw new Error(`Could not find line ending with: ${exactPrefix}`);
  }
  const lineNumber = idx + 1;
  const current = lines[idx];
  if (current.endsWith(" ")) {
    return { line: lineNumber, column: current.length + 1 };
  }
  await api.act("select", {
    clear: 1,
    line: lineNumber,
    column: current.length + 1,
  });
  await api.type(" ");
  await wait(120);
  lines[idx] = current + " ";
  return { line: lineNumber, column: lines[idx].length + 1 };
}

async function visibleSuggestLabels() {
  return (
    (await api.ask(`(() => {
      const els = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")];
      return els.map(el => el.querySelector(".label-name")?.textContent?.trim() ?? "").filter(Boolean);
    })()`)) ?? []
  );
}

async function clickVisibleSuggestion(expectedLabel) {
  const clicked = await api.ask(`(() => {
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
  await wait(250);
  return clicked;
}

try {
  console.log(
    "issue #651: Exit Sub / Exit Function and enclosing Exit statement IntelliSense\n",
  );
  await api.guard(true, { forget: true });

  await api.component("add", {
    kind: "module",
    name: stdName,
    project: projectId,
  });
  await api.component("add", {
    kind: "class",
    name: clsName,
    project: projectId,
  });

  // 1. Engine completion matrix across Sub, Function, loops, ElseIf, Else, colon, and line numbers
  const matrixTemplate = [
    "Option Explicit",
    "",
    "Public Sub MatrixSub()",
    "    Dim x As Long",
    "    If True Then ex",
    "    If True Then exit",
    "    If True Then Exit",
    "    If True Then Exit su",
    "    If False Then",
    "    ElseIf True Then Exit",
    "    End If",
    "    If False Then x = 1 Else Exit",
    "    10 Exit",
    "    20 If True Then Exit",
    "    Do: x = x + 1: If x > 2 Then Exit",
    "    Loop",
    "#If VBA7 Then",
    "    For x = 1 To 3",
    "#Else",
    "    For x = 1 To 2",
    "#End If",
    "        If x = 2 Then: Exit",
    "    Next x",
    "    Exit",
    "End Sub",
    "",
    "Public Function MatrixFn() As Long",
    "    Dim i As Long",
    "    ex",
    "    If True Then Exit",
    "    For i = 1 To 3",
    "        Do",
    "            Exit",
    "        Loop",
    "    Next i",
    "    Exit",
    "End Function",
  ];

  const matrixLines = await loadModuleIntoSurface(
    stdName,
    matrixTemplate,
    "Public Function MatrixFn()",
  );

  const subExComp = await api.act(
    "completions",
    findLineAndEndCol(matrixLines, "If True Then ex"),
  );
  const subExLabels = (subExComp.data ?? []).map(labelText);
  const subExitWordComp = await api.act(
    "completions",
    findLineAndEndCol(matrixLines, "If True Then exit"),
  );
  const subExitWordLabels = (subExitWordComp.data ?? []).map(labelText);
  const subExitSuComp = await api.act(
    "completions",
    findLineAndEndCol(matrixLines, "If True Then Exit su"),
  );
  const subExitSuLabels = (subExitSuComp.data ?? []).map(labelText);

  // Locate exact standalone `If True Then Exit` line (not `Exit su` or `20 If True Then Exit`).
  const exactSubIfExitIdx = matrixLines.findIndex(
    (l) => l.trim() === "If True Then Exit",
  );
  await api.act("select", {
    clear: 1,
    line: exactSubIfExitIdx + 1,
    column: matrixLines[exactSubIfExitIdx].length + 1,
  });
  await api.type(" ");
  await wait(120);
  matrixLines[exactSubIfExitIdx] += " ";
  const subExitSpaceComp = await api.act("completions", {
    line: exactSubIfExitIdx + 1,
    column: matrixLines[exactSubIfExitIdx].length + 1,
    trigger: " ",
  });
  const subExitSpaceLabels = (subExitSpaceComp.data ?? []).map(labelText);

  check(
    "Sub single-line If True Then offers only Exit Sub and Sub (#651)",
    subExLabels.includes("Exit Sub") &&
      !subExLabels.some((l) =>
        ["Exit Function", "Exit Property", "Exit For", "Exit Do"].includes(l),
      ) &&
      JSON.stringify(subExitWordLabels) === JSON.stringify(["Exit Sub"]) &&
      JSON.stringify(subExitSpaceLabels) === JSON.stringify(["Sub"]) &&
      JSON.stringify(subExitSuLabels) === JSON.stringify(["Sub"]),
    JSON.stringify({
      ex: subExLabels.filter((l) => l.startsWith("Exit")),
      exit: subExitWordLabels,
      space: subExitSpaceLabels,
      su: subExitSuLabels,
    }),
  );

  const elseIfPos = await ensureTrailingSpace(
    matrixLines,
    "ElseIf True Then Exit",
  );
  const elseIfLabels = (
    (await api.act("completions", { ...elseIfPos, trigger: " " })).data ?? []
  ).map(labelText);
  const elsePos = await ensureTrailingSpace(
    matrixLines,
    "If False Then x = 1 Else Exit",
  );
  const elseLabels = (
    (await api.act("completions", { ...elsePos, trigger: " " })).data ?? []
  ).map(labelText);
  const line10Pos = await ensureTrailingSpace(matrixLines, "10 Exit");
  const line10Labels = (
    (await api.act("completions", { ...line10Pos, trigger: " " })).data ?? []
  ).map(labelText);
  const line20Pos = await ensureTrailingSpace(
    matrixLines,
    "20 If True Then Exit",
  );
  const line20Labels = (
    (await api.act("completions", { ...line20Pos, trigger: " " })).data ?? []
  ).map(labelText);
  const colonDoPos = await ensureTrailingSpace(
    matrixLines,
    "Do: x = x + 1: If x > 2 Then Exit",
  );
  const colonDoLabels = (
    (await api.act("completions", { ...colonDoPos, trigger: " " })).data ?? []
  ).map(labelText);
  const condInLoopPos = await ensureTrailingSpace(
    matrixLines,
    "If x = 2 Then: Exit",
  );
  const condInLoopLabels = (
    (await api.act("completions", { ...condInLoopPos, trigger: " " })).data ??
    []
  ).map(labelText);
  const subEndIdx = matrixLines.findIndex((l) => l.trim() === "End Sub");
  const condAfterLoopIdx = subEndIdx - 1;
  await api.act("select", {
    clear: 1,
    line: condAfterLoopIdx + 1,
    column: matrixLines[condAfterLoopIdx].length + 1,
  });
  await api.type(" ");
  await wait(120);
  matrixLines[condAfterLoopIdx] += " ";
  const condAfterLoopLabels = (
    (
      await api.act("completions", {
        line: condAfterLoopIdx + 1,
        column: matrixLines[condAfterLoopIdx].length + 1,
        trigger: " ",
      })
    ).data ?? []
  ).map(labelText);

  check(
    "ElseIf Then, Else, line-numbered 10/20 Exit, colon Do: Exit, and #If/#Else loop Exit offer exact legal targets (#651)",
    JSON.stringify(elseIfLabels) === JSON.stringify(["Sub"]) &&
      JSON.stringify(elseLabels) === JSON.stringify(["Sub"]) &&
      JSON.stringify(line10Labels) === JSON.stringify(["Sub"]) &&
      JSON.stringify(line20Labels) === JSON.stringify(["Sub"]) &&
      JSON.stringify(colonDoLabels) === JSON.stringify(["Do", "Sub"]) &&
      JSON.stringify(condInLoopLabels) === JSON.stringify(["For", "Sub"]) &&
      JSON.stringify(condAfterLoopLabels) === JSON.stringify(["Sub"]),
    JSON.stringify({
      elseIfLabels,
      elseLabels,
      line10Labels,
      line20Labels,
      colonDoLabels,
      condInLoopLabels,
      condAfterLoopLabels,
    }),
  );

  const fnStartIdx = matrixLines.findIndex((l) =>
    l.includes("Public Function MatrixFn"),
  );
  const fnExIdx = matrixLines.findIndex(
    (l, idx) => idx > fnStartIdx && l.trim() === "ex",
  );
  const fnExLabels = (
    (
      await api.act("completions", {
        line: fnExIdx + 1,
        column: matrixLines[fnExIdx].length + 1,
      })
    ).data ?? []
  ).map(labelText);

  const fnIfExitIdx = matrixLines.findIndex(
    (l, idx) => idx > fnStartIdx && l.trim() === "If True Then Exit",
  );
  await api.act("select", {
    clear: 1,
    line: fnIfExitIdx + 1,
    column: matrixLines[fnIfExitIdx].length + 1,
  });
  await api.type(" ");
  await wait(120);
  matrixLines[fnIfExitIdx] += " ";
  const fnIfExitLabels = (
    (
      await api.act("completions", {
        line: fnIfExitIdx + 1,
        column: matrixLines[fnIfExitIdx].length + 1,
        trigger: " ",
      })
    ).data ?? []
  ).map(labelText);

  const nestedExitIdx = matrixLines.findIndex(
    (l, idx) => idx > fnStartIdx && l.startsWith("            Exit"),
  );
  await api.act("select", {
    clear: 1,
    line: nestedExitIdx + 1,
    column: matrixLines[nestedExitIdx].length + 1,
  });
  await api.type(" ");
  await wait(120);
  matrixLines[nestedExitIdx] += " ";
  const nestedExitLabels = (
    (
      await api.act("completions", {
        line: nestedExitIdx + 1,
        column: matrixLines[nestedExitIdx].length + 1,
        trigger: " ",
      })
    ).data ?? []
  ).map(labelText);

  const postLoopExitIdx = matrixLines.findIndex(
    (l, idx) => idx > nestedExitIdx && l.startsWith("    Exit"),
  );
  await api.act("select", {
    clear: 1,
    line: postLoopExitIdx + 1,
    column: matrixLines[postLoopExitIdx].length + 1,
  });
  await api.type(" ");
  await wait(120);
  matrixLines[postLoopExitIdx] += " ";
  const postLoopExitLabels = (
    (
      await api.act("completions", {
        line: postLoopExitIdx + 1,
        column: matrixLines[postLoopExitIdx].length + 1,
        trigger: " ",
      })
    ).data ?? []
  ).map(labelText);

  check(
    "Function offers only Exit Function / Function, orders nested Do+For+Function innermost-first, and drops closed loops (#651)",
    fnExLabels.includes("Exit Function") &&
      !fnExLabels.includes("Exit Sub") &&
      JSON.stringify(fnIfExitLabels) === JSON.stringify(["Function"]) &&
      JSON.stringify(nestedExitLabels) ===
        JSON.stringify(["Do", "For", "Function"]) &&
      JSON.stringify(postLoopExitLabels) === JSON.stringify(["Function"]),
    JSON.stringify({
      fnEx: fnExLabels.filter((l) => l.startsWith("Exit")),
      fnIfExitLabels,
      nestedExitLabels,
      postLoopExitLabels,
    }),
  );

  // 2. Class Property Get verification
  const propTemplate = [
    "Option Explicit",
    "Public Property Get Score() As Long",
    "    Score = 7",
    "    If True Then Exit",
    "End Property",
  ];
  const propLines = await loadModuleIntoSurface(
    clsName,
    propTemplate,
    "Public Property Get Score()",
  );
  const propPos = await ensureTrailingSpace(propLines, "If True Then Exit");
  const propLabels = (
    (await api.act("completions", { ...propPos, trigger: " " })).data ?? []
  ).map(labelText);
  await api.act("press", { key: "Backspace" });
  await wait(150);
  check(
    "Property Get offers only Property after Exit (#651)",
    JSON.stringify(propLabels) === JSON.stringify(["Property"]),
    JSON.stringify(propLabels),
  );

  // 3. Live interactive Monaco typing & suggest popup acceptance (reporter's exact GIF + Function execution)
  const liveTypingTemplate = [
    "Option Explicit",
    "",
    "Public gSubTrace As Long",
    "",
    "Public Sub TestSub()",
    "    gSubTrace = 11",
    "    If True Then",
    "    gSubTrace = 99",
    "End Sub",
    "",
    "Public Function TestFn() As Long",
    "    TestFn = 42",
    "    If True Then Exit",
    "    TestFn = -1",
    "End Function",
  ];
  const liveLines = await loadModuleIntoSurface(
    stdName,
    liveTypingTemplate,
    "Public Function TestFn()",
  );

  // 3a. Type " Exit", then single-character " ", "s", "u" rapidly after "    If True Then" in
  //     TestSub (without calling triggerSuggest!) to verify real Space auto-trigger + in-flight
  //     fast typing in WebView2 Monaco without foreground OS focus dependencies.
  const subThenIdx = liveLines.findIndex((l) => l.trim() === "If True Then");
  await api.act("select", {
    clear: 1,
    line: subThenIdx + 1,
    column: liveLines[subThenIdx].length + 1,
  });
  await api.type(" Exit");
  await wait(80);
  // Fire single-char Space trigger immediately followed by "s" and "u" with zero wait!
  await api.type(" ");
  await api.type("s");
  await api.type("u");
  const popupSubLabels = await waitFor(
    "Monaco suggest popup visible with Sub during fast typing 'If True Then Exit su'",
    async () => {
      const labels = await visibleSuggestLabels();
      return labels.includes("Sub") ? labels : null;
    },
    { budgetMs: 8000, pollMs: 80 },
  );
  const clickedSub = await clickVisibleSuggestion("Sub");

  // 3b. Type Space after "    If True Then Exit" in TestFn, verify suggest widget auto-opens with "Function" (and NOT "Sub"), and accept it!
  const refreshedLines = (
    (await api.readModule(stdName, projectId, { live: true })).text ?? ""
  )
    .replace(/\r\n/g, "\n")
    .split("\n");
  const fnExitIdx = refreshedLines.findIndex(
    (l) => l.trim() === "If True Then Exit",
  );
  await api.act("select", {
    clear: 1,
    line: fnExitIdx + 1,
    column: refreshedLines[fnExitIdx].length + 1,
  });
  await api.type(" ");
  const popupFnLabels = await waitFor(
    "Monaco suggest popup auto-opens with Function on Space after 'If True Then Exit'",
    async () => {
      const labels = await visibleSuggestLabels();
      return labels.includes("Function") ? labels : null;
    },
    { budgetMs: 8000, pollMs: 80 },
  );
  const clickedFn = await clickVisibleSuggestion("Function");

  // Wait for host write-back to VBE CodeModule
  const settledVbe = await waitFor(
    "accepted Exit Sub and Exit Function written back to VBE CodeModule",
    async () => {
      const vbe = await api.readModule(stdName, projectId, { live: false });
      const txt = vbe.text ?? "";
      return txt.includes("If True Then Exit Sub") &&
        txt.includes("If True Then Exit Function")
        ? txt
        : null;
    },
    { budgetMs: 12000, pollMs: 200 },
  );
  await wait(400);

  const monacoLive =
    (await api.readModule(stdName, projectId, { live: true })).text ?? "";
  const engineInfo = await api.engineSource(stdName, { text: true });
  const engineSrc = engineInfo?.engineText ?? "";
  const parity = await api.parityAll();

  check(
    "live Monaco typing auto-hints and accepts 'If True Then Exit Sub' and 'If True Then Exit Function' with VBE/engine parity (#651)",
    clickedSub &&
      clickedFn &&
      JSON.stringify(popupSubLabels) === JSON.stringify(["Sub"]) &&
      JSON.stringify(popupFnLabels) === JSON.stringify(["Function"]) &&
      monacoLive.includes("    If True Then Exit Sub") &&
      !monacoLive.includes("Exit Exit Sub") &&
      monacoLive.includes("    If True Then Exit Function") &&
      !monacoLive.includes("Exit Exit Function") &&
      settledVbe.includes("    If True Then Exit Sub") &&
      settledVbe.includes("    If True Then Exit Function") &&
      (!engineInfo?.engineHolds ||
        (engineSrc.includes("If True Then Exit Sub") &&
          engineSrc.includes("If True Then Exit Function"))) &&
      Boolean(parity?.agreed),
    JSON.stringify({
      popupSubLabels,
      popupFnLabels,
      clickedSub,
      clickedFn,
      hasDuplicateExit:
        monacoLive.includes("Exit Exit Sub") ||
        monacoLive.includes("Exit Exit Function"),
      parityAgreed: parity?.agreed,
      parityStale: parity?.stale?.map((s) => s.module),
    }),
  );

  // 4. Compile & execute both accepted procedures in real Excel VBA runtime via Immediate
  await api.immediate(`${stdName}.TestSub`);
  const subTraceEval = await api.immediate(`?${stdName}.gSubTrace`);
  const fnEval = await api.immediate(`?${stdName}.TestFn()`);
  check(
    "accepted Exit Sub and Exit Function compile and short-circuit cleanly in Excel VBA runtime (#651)",
    String(subTraceEval?.text ?? "").trim() === "11" &&
      String(fnEval?.text ?? "").trim() === "42",
    JSON.stringify({ subTrace: subTraceEval?.text, fnResult: fnEval?.text }),
  );
} finally {
  await stdScratch.dispose();
  await clsScratch.dispose();
}

process.exit(done() ? 1 : 0);
