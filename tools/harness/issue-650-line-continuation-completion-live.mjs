/*
 * Live 64-bit Excel end-to-end regression suite for issue #650:
 *   "Autocomplete suggests 'ThisWorkbook' after typing & _"
 *
 * Runs against a real Excel host with the built XLIDE add-in and real analyzer engine (zero
 * SendKeys or foreground-focus dependencies). Verifies:
 *   1. Character-by-character typing of `Const str As String = "text 1 " & _` does not open the
 *      suggest widget even when `_`-bearing symbols (`Ten_skoroszyt`, `my_var`, `Status_Open`)
 *      are in scope, and Enter inserts an indented continuation line leaving `& _` intact.
 *   2. Chained multi-line continuations compile and execute via Immediate to `"text 1 text 2 text 3"`.
 *   3. Every continuation position (`& _`, `& _ `, `&_`, `+ _`, `, _`, `= _`, `( _`, `As _`,
 *      `GoTo _`, `ActiveSheet. _`, `ActiveSheet._`, bare `_`) returns 0 completions.
 *   4. Typing `_` dismisses an already-open real enum suggest widget (`SetStatus650 ` -> `Status_Open`)
 *      so pressing Enter inserts a newline instead of accepting `Status_Open`.
 *   5. Positive controls: `my_`, `Ten_`, `ThisW`, and `Ten_` on the next physical line after `& _`
 *      still complete normally against the live engine.
 *   6. Immediate completions on `? "text 1 " & _` return 0 items.
 *   7. Full Monaco / VBE CodeModule / analyzer engine parity (`api.parityAll().agreed === true`).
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

const labelText = (item) => {
  if (!item) return "";
  if (typeof item.label === "string") return item.label;
  if (item.label && typeof item.label.label === "string") return item.label.label;
  return "";
};

const readSuggest = () =>
  api.ask(`(() => {
    const widgets = [...document.querySelectorAll(".suggest-widget.visible")];
    const labels = widgets.flatMap((w) =>
      [...w.querySelectorAll(".monaco-list-row .label-name")].map((el) => (el.textContent || "").trim()),
    );
    return { visible: widgets.length > 0, count: labels.length, labels: labels.slice(0, 10) };
  })()`);

async function typeChars(text, delayMs = 25) {
  for (const ch of text) {
    await api.act("insert", { text: ch });
    await wait(delayMs);
  }
}

const modName = `Cont650_${process.pid}`;
const scratch = scratchModule(api, projectId, modName);

console.log(`issue #650 live Excel line-continuation completion check (${modName})\n`);

try {
  await api.component("add", { kind: "module", name: modName, project: projectId });
  await api.pane("open", { module: modName, project: projectId });
  await waitFor(`${modName} shown`, async () => {
    const st = await api.state();
    return st.shownModule?.toLowerCase() === modName.toLowerCase() ? st : null;
  });

  const baseSource = [
    "Option Explicit",
    "",
    "Public Enum Status650Kind",
    "    Status_Open = 1",
    "    Status_Closed = 2",
    "End Enum",
    "",
    "Private Ten_skoroszyt As String",
    "Private my_var As String",
    "",
    "Public Sub SetStatus650(ByVal s As Status650Kind)",
    "    my_var = CStr(s)",
    "End Sub",
    "",
    "Public Function BuildContinued650() As String",
    "    ",
    "    BuildContinued650 = str",
    "End Function",
    "",
  ].join("\r\n");

  await api.writeModule(modName, baseSource, projectId);
  await waitFor(`${modName} synced to Monaco`, async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("BuildContinued650") ? live : null;
  });

  // 1. Exact #650 repro: type `Const str As String = "text 1 " & _` character-by-character,
  //    confirm no suggest widget opens, press Enter, chain `"text 2 " & _` + Enter + `"text 3"`.
  const liveLines0 = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const blankLine = liveLines0.findIndex((l) => l.includes("BuildContinued650() As String")) + 2;
  await api.act("select", { clear: 1, line: blankLine, column: 5 });
  await wait(80);

  await typeChars('Const str As String = "text 1 " & _');
  await wait(350);
  const suggestAfterFirst = await readSuggest();
  const directAfterFirst = await api.act("completions", {
    line: blankLine,
    column: 5 + 'Const str As String = "text 1 " & _'.length,
  });
  check(
    'live typing Const str As String = "text 1 " & _ keeps suggest widget closed and yields 0 completions',
    !suggestAfterFirst?.visible && (directAfterFirst.data ?? []).length === 0,
    JSON.stringify({ suggest: suggestAfterFirst, directCount: (directAfterFirst.data ?? []).length }),
  );

  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars('"text 2 " & _');
  await wait(350);
  const suggestAfterSecond = await readSuggest();
  check(
    'chained continuation "text 2 " & _ keeps suggest widget closed',
    !suggestAfterSecond?.visible,
    JSON.stringify(suggestAfterSecond),
  );

  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars('"text 3"');
  await wait(500);

  const monacoAfterConst = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  check(
    "pressing Enter after & _ preserves line continuations without inserting Ten_skoroszyt or my_var",
    monacoAfterConst.includes('Const str As String = "text 1 " & _') &&
      monacoAfterConst.includes('"text 2 " & _') &&
      monacoAfterConst.includes('"text 3"') &&
      !monacoAfterConst.includes("& Ten_skoroszyt") &&
      !monacoAfterConst.includes("& ThisWorkbook"),
    monacoAfterConst
      .split(/\r?\n/)
      .slice(blankLine - 2, blankLine + 4)
      .join(" | "),
  );

  // Wait for VBE write-back and verify Excel actually compiles and runs BuildContinued650().
  await waitFor("BuildContinued650 synced to VBE", async () => {
    const vbe = (await api.readModule(modName, projectId, { live: false })).text ?? "";
    return vbe.includes('"text 3"') ? vbe : null;
  });
  const evalResult = await api.immediate(`? ${modName}.BuildContinued650()`, { project: projectId });
  const evalOut = String(evalResult.output ?? evalResult.result ?? evalResult.text ?? "").trim();
  check(
    "continued Const compiles and evaluates in real Excel via Immediate",
    evalOut.includes("text 1 text 2 text 3"),
    JSON.stringify(evalResult),
  );

  // 2. Parity check across Monaco, VBE CodeModule, and analyzer engine after typing & Enter.
  const parity1 = await waitFor(
    "Monaco / VBE / engine parity after BuildContinued650",
    async () => {
      const p = await api.parityAll();
      return p.agreed ? p : null;
    },
    { budgetMs: 8000, pollMs: 200 },
  ).catch(async () => api.parityAll());
  check(
    "full Monaco / VBE / analyzer engine parity after line-continuation typing",
    parity1.agreed === true,
    JSON.stringify({ agreed: parity1.agreed, stale: parity1.stale }),
  );

  // 3. Matrix of every VBA continuation context against the live engine + provider.
  //    Each probe line is placed onto the live Monaco buffer inside ProbeMatrix650() (just like
  //    typing mid-line before VBE trims trailing spaces or normalizes partial syntax).
  const matrixLines = [
    "Option Explicit",
    "",
    "Public Enum Status650Kind",
    "    Status_Open = 1",
    "    Status_Closed = 2",
    "End Enum",
    "",
    "Private Ten_skoroszyt As String",
    "Private my_var As String",
    "",
    "Public Sub SetStatus650(ByVal s As Status650Kind)",
    "    my_var = CStr(s)",
    "End Sub",
    "",
    "Public Sub ProbeMatrix650()",
    "    ",
    "Done:",
    "End Sub",
    "",
  ];
  await api.writeModule(modName, matrixLines.join("\r\n"), projectId);
  await waitFor("ProbeMatrix650 synced to Monaco and engine", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    if (!live.includes("ProbeMatrix650")) return null;
    const eng = (await api.engineSource(modName, { text: true }))?.engineText ?? "";
    return eng.includes("ProbeMatrix650") ? live : null;
  });

  const liveMatrixBase = (
    (await api.readModule(modName, projectId, { live: true })).text ?? ""
  ).split(/\r?\n/);
  const probeLine = liveMatrixBase.findIndex((l) => l.includes("ProbeMatrix650()")) + 2;

  const queryLiveSnippet = async (bodyLines, trigger) => {
    const nextSource = [
      ...liveMatrixBase.slice(0, probeLine - 1),
      ...bodyLines,
      ...liveMatrixBase.slice(probeLine),
    ].join("\r\n");
    await api.ask(`(() => {
      const m = window.xlideBridge.hostActiveModel();
      m.setValue(${JSON.stringify(nextSource)});
    })()`);
    await wait(120);
    const targetLine = probeLine + bodyLines.length - 1;
    const targetCol = bodyLines[bodyLines.length - 1].length + 1;
    const res = await api.act("completions", {
      line: targetLine,
      column: targetCol,
      ...(trigger ? { trigger } : {}),
    });
    return (res.data ?? []).map(labelText);
  };

  const zeroCases = [
    ["Const & _", ['    Const s1 As String = "a" & _']],
    ["Const & _ trailing space", ['    Const s2 As String = "a" & _ '], " "],
    ["Const &_", ['    Const s3 As String = "a" &_']],
    ["plus _", ['    my_var = "a" + _']],
    ["MsgBox comma _", ['    MsgBox "a", _']],
    ["assignment _", ["    my_var = _"]],
    ["open paren _", ["    Call SetStatus650( _"]],
    ["Dim As _", ["    Dim x As _"]],
    ["GoTo _", ["    GoTo _"]],
    ["dot space _", ["    ActiveSheet. _"]],
    ["dot bare _", ["    ActiveSheet._"]],
    ["bare indented _", ["    _"]],
  ];
  const badZero = [];
  for (const [label, body, trigger] of zeroCases) {
    const items = await queryLiveSnippet(body, trigger);
    if (items.length !== 0) {
      badZero.push(`${label}=${items.length}(${items.slice(0, 3).join(",")})`);
    }
  }
  check(
    "all 12 line-continuation contexts return 0 completions in live Excel",
    badZero.length === 0,
    badZero.length === 0 ? "12/12 returned 0 items" : badZero.join("; "),
  );

  // Positive controls on the same module.
  const myItems = await queryLiveSnippet(["    my_var = my_"]);
  const tenItems = await queryLiveSnippet(["    my_var = Ten_"]);
  const wbItems = await queryLiveSnippet(["    Dim wb As Object: Set wb = ThisW"]);
  const nextLineTenItems = await queryLiveSnippet([
    '    Const s4 As String = "a" & _',
    "        Ten_",
  ]);
  check(
    "positive controls (`my_`, `Ten_`, `ThisW`, and next-line `Ten_` after `& _`) still complete",
    myItems.includes("my_var") &&
      tenItems.includes("Ten_skoroszyt") &&
      wbItems.includes("ThisWorkbook") &&
      nextLineTenItems.includes("Ten_skoroszyt"),
    JSON.stringify({
      my: myItems.includes("my_var"),
      ten: tenItems.includes("Ten_skoroszyt"),
      thisWb: wbItems.includes("ThisWorkbook"),
      nextLineTen: nextLineTenItems.includes("Ten_skoroszyt"),
    }),
  );

  // 4. Dismissing an ALREADY-OPEN real enum suggest widget by typing `_`!
  const enumDismissSrc = [
    "Option Explicit",
    "",
    "Public Enum Status650Kind",
    "    Status_Open = 1",
    "    Status_Closed = 2",
    "End Enum",
    "",
    "Public Sub SetStatus650(ByVal s As Status650Kind)",
    "End Sub",
    "",
    "Public Sub DismissProbe650()",
    "    ",
    "End Sub",
    "",
  ].join("\r\n");
  await api.writeModule(modName, enumDismissSrc, projectId);
  await waitFor("DismissProbe650 synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    const eng = (await api.engineSource(modName, { text: true }))?.engineText ?? "";
    return live.includes("DismissProbe650") && eng.includes("DismissProbe650") ? live : null;
  });
  const dismissLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const dismissBlank = dismissLines.findIndex((l) => l.includes("DismissProbe650()")) + 2;
  await api.act("select", { clear: 1, line: dismissBlank, column: 5 });
  await wait(80);
  await typeChars("SetStatus650 ", 25);
  const openedEnum = await waitFor(
    "SetStatus650 space trigger opens enum suggest widget with Status_Open",
    async () => {
      const s = await readSuggest();
      return s?.visible && s.labels.includes("Status_Open") ? s : null;
    },
    { budgetMs: 6000, pollMs: 80 },
  ).catch(() => null);

  await typeChars("_", 25);
  await wait(350);
  const afterUnderscoreDismiss = await readSuggest();
  await api.act("press", { key: "Enter" });
  await wait(150);
  await typeChars("Status_Open", 20);
  await wait(300);
  const monacoAfterDismiss = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  check(
    "typing `_` dismisses an open real enum suggest widget (`Status_Open`) so Enter continues the line",
    Boolean(openedEnum) &&
      !afterUnderscoreDismiss?.visible &&
      monacoAfterDismiss.includes("SetStatus650 _\r\n") &&
      monacoAfterDismiss.includes("Status_Open"),
    JSON.stringify({
      opened: openedEnum?.labels,
      afterUnderscore: afterUnderscoreDismiss,
      lines: monacoAfterDismiss
        .split(/\r?\n/)
        .slice(dismissBlank - 2, dismissBlank + 3),
    }),
  );

  // 5. Manual triggerSuggest right after `Const str As String = "text 1 " & _` stays closed (no
  //    `wordBasedSuggestions` plain-text fallback), while typing `_` inside `my_` keeps the real
  //    suggest widget open showing `my_var`.
  const manualSrc = [
    "Option Explicit",
    "",
    "Private my_var As String",
    "",
    "Public Sub Manual650()",
    '    Const str As String = "text 1 " & _',
    '        "text 2"',
    "    ",
    "End Sub",
    "",
  ].join("\r\n");
  await api.writeModule(modName, manualSrc, projectId);
  await waitFor("Manual650 synced to Monaco and engine", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    const eng = (await api.engineSource(modName, { text: true }))?.engineText ?? "";
    return live.includes("Manual650") && eng.includes("Manual650") ? live : null;
  });
  const manualLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const contLineIdx = manualLines.findIndex((l) => l.includes('Const str As String = "text 1 " & _'));
  await api.act("select", {
    clear: 1,
    line: contLineIdx + 1,
    column: manualLines[contLineIdx].length + 1,
  });
  await api.act("editorAction", { id: "editor.action.triggerSuggest" });
  await wait(350);
  const manualAfterCont = await readSuggest();
  await api.act("press", { key: "Escape" });
  check(
    'manual triggerSuggest right after Const str As String = "text 1 " & _ offers 0 items',
    (manualAfterCont?.count ?? 0) === 0,
    JSON.stringify(manualAfterCont),
  );

  const manualBlankLine = contLineIdx + 3;
  await api.act("select", { clear: 1, line: manualBlankLine, column: 5 });
  await wait(80);
  await typeChars("my", 25);
  const myBeforeUnderscore = await waitFor(
    "typing my opens suggest widget with my_var",
    async () => {
      const s = await readSuggest();
      return s?.visible && s.labels.includes("my_var") ? s : null;
    },
    { budgetMs: 6000, pollMs: 80 },
  ).catch(() => null);
  await typeChars("_", 25);
  await wait(300);
  const myAfterUnderscore = await readSuggest();
  await api.act("press", { key: "Escape" });
  await typeChars('var = "ok"', 15);
  check(
    "typing `_` inside `my_` keeps the live suggest widget open with `my_var`",
    Boolean(myBeforeUnderscore) &&
      Boolean(myAfterUnderscore?.visible) &&
      myAfterUnderscore.labels.includes("my_var"),
    JSON.stringify({ before: myBeforeUnderscore?.labels, after: myAfterUnderscore?.labels }),
  );

  // 6. Immediate completions on `? "text 1 " & _` return 0 items.
  const immItems =
    (await api.ask(`window.xlideBridge
      .requestImmediateCompletions('? "text 1 " & _', 15)
      .then((items) => items.map((i) => i.label))`)) ?? [];
  check(
    'Immediate completions on ? "text 1 " & _ return 0 items',
    Array.isArray(immItems) && immItems.length === 0,
    JSON.stringify(immItems.slice(0, 5)),
  );

  // Final parity check before teardown.
  await waitFor("final Manual650 edit settled to VBE", async () => {
    const vbe = (await api.readModule(modName, projectId, { live: false })).text ?? "";
    return vbe.includes('my_var = "ok"') ? vbe : null;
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
  await scratch.dispose();
}

process.exit(done());
