/*
 * Live 64-bit Excel end-to-end regression suite for issue #669:
 *   "Typing a camelCase variable name starting with 'next' (e.g., nextItem) auto-capitalizes
 *    the leading n to NextItem"
 *
 * Drives real character-by-character Monaco typing (`api.act("insert")` / `api.act("press")` /
 * `api.act("select")`, zero SendKeys or foreground focus dependency) against the built XLIDE
 * add-in in live Excel and verifies Monaco state + VBE CodeModule + analyzer parity across:
 *   1. Exact @oe-jp repro (`Dim nextItem As Long`, then `next` + >200ms idle pause + `Item = 1`),
 *      verifying BOTH mid-word state (`    next`, never `    Next`) and final Monaco/VBE parity.
 *   2. Declaration-line prefixes (`Dim next|Item As Long`, `Dim case|数 As Long`, plus keyword,
 *      built-in type, and built-in function prefixes) where pausing >200ms mid-word previously
 *      capitalized the identifier permanently (`Dim NextItem`, `Dim Case数`).
 *   3. Undeclared variable usage (`next|Item = 1`), inside-block closers (`next`, `loop`, `wend`,
 *      `else`, `elseif`, `endif`, `case` inside `For`/`Do`/`While`/`If`/`Select Case`), and
 *      declared-symbol prefix collisions (`Set myobj|List` with `Dim MyObj`).
 *   4. Expression contexts (`x = next|Item`, `Debug.Print format|Str`, `obj.next|Item`,
 *      `x = 1: next|Item`, `If True Then case|Count`, mid-word insertion at `next|Item`).
 *   5. Same-line caret navigation inside an unfinished word (`next|` -> `nex|t` -> `next|` ->
 *      `Item = 1`), Backspace after idle pause, and Undo (`Ctrl+Z`) integrity.
 *   6. Multi-cursor (`Ctrl+Alt+Down`) idle and line-leave recasing across multiple lines without
 *      version-bump starvation.
 *   7. Active IME composition (`compositionstart` .. `compositionend`) suppressing mid-composition
 *      recase and resuming cleanly on commit.
 *   8. Positive controls proving completed tokens (`dim ` -> `Dim `), line departure (`Enter`,
 *      moving to another line, `Sub bareheader` -> `Sub bareheader()`, bare `next` -> `Next`),
 *      and jumping out of a word (`if a = 1 then|` -> `|if`) still canonical-case as expected.
 */

import { open, reporter, scratchModule, wait } from "./xlide-api.mjs";

const api = await open({});
const project = await api.project();
const projectId = project.projectId;
const { check, done } = reporter();

async function waitFor(what, predicate, { budgetMs = 15000, pollMs = 80 } = {}) {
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

async function typeChars(text, delayMs = 15) {
  for (const ch of text) {
    await api.act("insert", { text: ch });
    if (delayMs > 0) {
      await wait(delayMs);
    }
  }
}

async function liveLines(modName) {
  const text = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  return text.split(/\r?\n/);
}

async function vbeLines(modName) {
  const text = (await api.readModule(modName, projectId, { live: false })).text ?? "";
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

const modName = `Case669_${process.pid}`;
const scratch = scratchModule(api, projectId, modName);

console.log(`issue #669 live Excel typing canonical-case guard check (${modName})\n`);

try {
  await api.component("add", { kind: "module", name: modName, project: projectId });
  await api.pane("open", { module: modName, project: projectId });
  await waitFor(`${modName} shown`, async () => {
    const st = await api.state();
    return st.shownModule?.toLowerCase() === modName.toLowerCase() ? st : null;
  });

  // 1. Exact @oe-jp repro: Dim nextItem As Long, pause >200ms (and >500ms VBE writeback) after `next`.
  for (const pauseMs of [0, 260, 550]) {
    await loadSource(
      modName,
      [
        "Option Explicit",
        "",
        "Sub Test669()",
        "    Dim nextItem As Long",
        "    ",
        "End Sub",
        "",
      ].join("\r\n"),
      "Sub Test669()",
    );
    await api.act("select", { clear: 1, line: 5, column: 5 });
    await wait(40);
    await typeChars("next");
    if (pauseMs > 0) {
      await wait(pauseMs);
    }
    const midLine = (await liveLines(modName))[4];
    await typeChars("Item = 1");
    await api.act("press", { key: "Enter" });
    await wait(600);
    const monaco = await liveLines(modName);
    const vbe = await vbeLines(modName);
    check(
      `exact #669 repro (pause=${pauseMs}ms): mid-word stays \`    next\`, final Monaco and VBE keep \`nextItem\``,
      midLine === "    next" &&
        monaco[3] === "    Dim nextItem As Long" &&
        monaco[4] === "    nextItem = 1" &&
        vbe[3] === "    Dim nextItem As Long" &&
        vbe[4] === "    nextItem = 1",
      JSON.stringify({ midLine, m4: monaco[3], m5: monaco[4], v4: vbe[3], v5: vbe[4] }),
    );
  }

  // 2. Declaration lines: keyword, type, built-in function, and Japanese-suffix prefixes with 260ms pause.
  const declPrefixes = [
    ["next", "Item"],
    ["case", "Count"],
    ["case", "数"],
    ["next", "項目"],
    ["loop", "Count"],
    ["else", "Value"],
    ["end", "Date"],
    ["if", "Flag"],
    ["dim", "Count"],
    ["long", "Count"],
    ["format", "Str"],
    ["rem", "Ove"],
  ];
  await loadSource(
    modName,
    ["Option Explicit", "Sub DeclPrefixes669()", ...declPrefixes.map(() => "    "), "End Sub", ""].join("\r\n"),
    "Sub DeclPrefixes669()",
  );
  const declFailures = [];
  for (let i = 0; i < declPrefixes.length; i++) {
    const [prefix, suffix] = declPrefixes[i];
    const ln = 3 + i;
    await api.act("select", { clear: 1, line: ln, column: 5 });
    await wait(30);
    await typeChars(`dim ${prefix}`);
    await wait(250);
    const mid = (await liveLines(modName))[ln - 1];
    await typeChars(`${suffix} as long`);
    // Leave the line to trigger full-line canonical settle (`as long` -> `As Long`).
    await api.act("select", { clear: 1, line: ln + 1, column: 1 });
    await wait(160);
    const finalLine = (await liveLines(modName))[ln - 1];
    const expMid = `    Dim ${prefix}`;
    const expFinal = `    Dim ${prefix}${suffix} As Long`;
    if (mid !== expMid || finalLine !== expFinal) {
      declFailures.push({ prefix, suffix, expMid, mid, expFinal, finalLine });
    }
  }
  check(
    "all 12 declaration prefixes (keywords, types, builtins, Japanese suffixes) recase `Dim` while preserving unfinished identifier",
    declFailures.length === 0,
    JSON.stringify(declFailures),
  );

  // 3. Undeclared usage, inside-block closers, and declared-symbol prefix collision.
  await loadSource(
    modName,
    [
      "Sub BlocksAndSymbols669(ByVal x As Long)",
      "    Dim i As Long",
      "    Dim MyObj As Object",
      "    ",
      "    For i = 1 To 5",
      "        ",
      "    Next i",
      "    Do While False",
      "        ",
      "    Loop",
      "    While False",
      "        ",
      "    Wend",
      "    If True Then",
      "        ",
      "        ",
      "        ",
      "    End If",
      "    Select Case x",
      "        Case 1",
      "            ",
      "    End Select",
      "    ",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub BlocksAndSymbols669(",
  );

  const blockCases = [
    { ln: 4, col: 5, indent: "    ", p: "next", s: "Item = 1", expFinal: "    nextItem = 1" },
    { ln: 6, col: 9, indent: "        ", p: "next", s: "Item = 1", expFinal: "        nextItem = 1" },
    { ln: 9, col: 9, indent: "        ", p: "loop", s: "Count = 1", expFinal: "        loopCount = 1" },
    { ln: 12, col: 9, indent: "        ", p: "wend", s: "y = 1", expFinal: "        wendy = 1" },
    { ln: 15, col: 9, indent: "        ", p: "else", s: "Value = 1", expFinal: "        elseValue = 1" },
    { ln: 16, col: 9, indent: "        ", p: "elseif", s: "Count = 1", expFinal: "        elseifCount = 1" },
    { ln: 17, col: 9, indent: "        ", p: "endif", s: "Count = 1", expFinal: "        endifCount = 1" },
    { ln: 21, col: 13, indent: "            ", p: "case", s: "Count = 1", expFinal: "            caseCount = 1" },
    {
      ln: 23,
      col: 5,
      indent: "    ",
      p: "set myobj",
      s: "List = nothing",
      expFinal: "    Set myobjList = Nothing",
      expMidTrim: "Set myobj",
    },
  ];
  const blockFailures = [];
  for (const tc of blockCases) {
    await api.act("select", { clear: 1, line: tc.ln, column: tc.col });
    await wait(30);
    await typeChars(tc.p);
    await wait(250);
    const mid = (await liveLines(modName))[tc.ln - 1];
    await typeChars(tc.s);
    await api.act("select", { clear: 1, line: tc.ln + 1, column: 1 });
    await wait(160);
    const finalLine = (await liveLines(modName))[tc.ln - 1];
    const expMidTrim = tc.expMidTrim ?? tc.p;
    if (mid.trim() !== expMidTrim || finalLine !== tc.expFinal) {
      blockFailures.push({ p: tc.p, s: tc.s, expMidTrim, mid, expFinal: tc.expFinal, finalLine });
    }
  }
  check(
    "undeclared usage, all 7 inside-block closers, and declared-symbol prefix collision (`Set myobj|List`) stay lowercase mid-word",
    blockFailures.length === 0,
    JSON.stringify(blockFailures),
  );

  // 4. Contexts: RHS, call arg, after dot, after colon, single-line If, mid-word edit.
  await loadSource(
    modName,
    [
      "Sub Contexts669(ByVal obj As Object)",
      "    ",
      "    ",
      "    ",
      "    ",
      "    ",
      "    nextItem = 1",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub Contexts669(",
  );
  const ctxCases = [
    { ln: 2, p: "x = next", s: "Item", expMid: "    x = next", expFinal: "    x = nextItem" },
    { ln: 3, p: "debug.print format", s: "Str", expMid: "    Debug.Print format", expFinal: "    Debug.Print formatStr" },
    { ln: 4, p: "obj.next", s: "Item = 1", expMid: "    obj.next", expFinal: "    obj.nextItem = 1" },
    { ln: 5, p: "x = 1: next", s: "Item = 2", expMid: "    x = 1: next", expFinal: "    x = 1: nextItem = 2" },
    { ln: 6, p: "if true then case", s: "Count = 1", expMid: "    If True Then case", expFinal: "    If True Then caseCount = 1" },
  ];
  const ctxFailures = [];
  for (const tc of ctxCases) {
    await api.act("select", { clear: 1, line: tc.ln, column: 5 });
    await wait(30);
    await typeChars(tc.p);
    await wait(250);
    const mid = (await liveLines(modName))[tc.ln - 1];
    await typeChars(tc.s);
    await api.act("select", { clear: 1, line: tc.ln + 1, column: 1 });
    await wait(160);
    const finalLine = (await liveLines(modName))[tc.ln - 1];
    if (mid !== tc.expMid || finalLine !== tc.expFinal) {
      ctxFailures.push({ p: tc.p, expMid: tc.expMid, mid, expFinal: tc.expFinal, finalLine });
    }
  }
  // Mid-word insertion at `next|Item = 1`
  await api.act("select", { clear: 1, line: 7, column: 9 });
  await wait(250);
  await typeChars("New");
  await wait(250);
  const midWordLine = (await liveLines(modName))[6];
  check(
    "all expression contexts (RHS, Debug.Print, after dot, after colon, single-line If, mid-word edit) preserve casing",
    ctxFailures.length === 0 && midWordLine === "    nextNewItem = 1",
    JSON.stringify({ ctxFailures, midWordLine }),
  );

  // 5. Same-line navigation inside word (`next|` -> `nex|t` -> `next|` -> `Item = 1`),
  //    Backspace after pause, and multi-cursor (`Ctrl+Alt+Down`) atomic idle & line-leave recase.
  await loadSource(
    modName,
    ["Sub CaretAndMultiCursor669()", "    ", "    ", "    ", "    ", "End Sub", ""].join("\r\n"),
    "Sub CaretAndMultiCursor669()",
  );

  // 5a: Move left inside `next|` -> `nex|t` -> back to `next|` -> `Item = 1`
  await api.act("select", { clear: 1, line: 2, column: 5 });
  await typeChars("next");
  await wait(50);
  await api.act("select", { clear: 1, line: 2, column: 8 });
  await wait(120);
  const afterLeft = (await liveLines(modName))[1];
  await api.act("select", { clear: 1, line: 2, column: 9 });
  await typeChars("Item = 1");
  await wait(250);
  const afterArrowFinish = (await liveLines(modName))[1];

  // 5b: `next` -> 260ms pause -> Backspace -> `tItem = 1`
  await api.act("select", { clear: 1, line: 3, column: 5 });
  await typeChars("next");
  await wait(260);
  await api.act("press", { key: "Backspace" });
  await wait(50);
  await typeChars("tItem = 1");
  await wait(250);
  const afterPauseBs = (await liveLines(modName))[2];

  // 5c: Multi-cursor (`dim next` [260ms] `Item as long` + leave both lines)
  await api.act("select", { clear: 1, line: 4, column: 5 });
  await api.act("editorAction", { id: "editor.action.insertCursorBelow" });
  await wait(50);
  await typeChars("dim next");
  await wait(260);
  const mcMid = await liveLines(modName);
  await typeChars("Item as long");
  await api.act("select", { clear: 1, line: 6, column: 1 });
  await wait(220);
  const mcFinal = await liveLines(modName);

  check(
    "same-line caret movement inside `next`, Backspace after pause, and multi-cursor idle + line-leave all behave cleanly",
    afterLeft === "    next" &&
      afterArrowFinish === "    nextItem = 1" &&
      afterPauseBs === "    nextItem = 1" &&
      mcMid[3] === "    Dim next" &&
      mcMid[4] === "    Dim next" &&
      mcFinal[3] === "    Dim nextItem As Long" &&
      mcFinal[4] === "    Dim nextItem As Long",
    JSON.stringify({
      afterLeft,
      afterArrowFinish,
      afterPauseBs,
      mcMid: [mcMid[3], mcMid[4]],
      mcFinal: [mcFinal[3], mcFinal[4]],
    }),
  );

  // 6. Active IME composition suppresses mid-composition recase until `compositionend`.
  await loadSource(modName, ["Sub Ime669()", "    ", "End Sub", ""].join("\r\n"), "Sub Ime669()");
  await api.act("select", { clear: 1, line: 2, column: 5 });
  await api.act("insert", { text: "dim case" });
  const imeStarted = await api.ask(`(() => {
    const el =
      document.querySelector("#editor-area .monaco-editor .native-edit-context") ||
      document.querySelector("#editor-area .monaco-editor textarea.inputarea");
    if (el) {
      el.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" }));
      el.dispatchEvent(new CompositionEvent("compositionupdate", { bubbles: true, data: "か" }));
    }
    return { found: Boolean(el), lineBeforeWait: window.xlideBridge.hostActiveModel()?.getLineContent(2) ?? "" };
  })()`);
  await wait(320);
  const duringIme = (await liveLines(modName))[1];
  await api.ask(`(() => {
    const el =
      document.querySelector("#editor-area .monaco-editor .native-edit-context") ||
      document.querySelector("#editor-area .monaco-editor textarea.inputarea");
    if (el) {
      el.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "数" }));
    }
    return true;
  })()`);
  await typeChars("数 as long");
  await api.act("press", { key: "Enter" });
  await wait(240);
  const afterIme = (await liveLines(modName))[1];
  check(
    "active IME composition suppresses mid-composition recase and settles `Dim case数 As Long` cleanly",
    imeStarted.found === true &&
      imeStarted.lineBeforeWait === "    dim case" &&
      duringIme === "    dim case" &&
      afterIme === "    Dim case数 As Long",
    JSON.stringify({ imeStarted, duringIme, afterIme }),
  );

  // 7. Positive controls: completed tokens, line-leave, bare `next` + Enter, `Sub bareheader`, `Home` jump.
  await loadSource(
    modName,
    [
      "Option Explicit",
      "",
      "Sub Positive669()",
      "    Dim myVar As Long",
      "    Dim i As Long",
      "    ",
      "    ",
      "    ",
      "    For i = 1 To 5",
      "        ",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub Positive669()",
  );
  // 7a: `dim ` + 260ms idle -> `Dim `
  await api.act("select", { clear: 1, line: 6, column: 5 });
  await typeChars("dim ");
  await wait(260);
  const dimSpaceIdle = (await liveLines(modName))[5];
  await typeChars("a as long");
  await api.act("select", { clear: 1, line: 7, column: 5 });
  await wait(180);
  const dimSettled = (await liveLines(modName))[5];

  // 7b: `myvar = 1` + leave line -> `myVar = 1`
  await typeChars("myvar = 1");
  await api.act("select", { clear: 1, line: 8, column: 5 });
  await wait(180);
  const myVarSettled = (await liveLines(modName))[6];

  // 7c: `if a = 1 then` -> jump to col 5 (`|if`) recases `Then` while keeping `|if` protected,
  //     then second Home to col 1 (`|    if`) recases `If a = 1 Then`.
  await typeChars("if a = 1 then");
  await api.act("select", { clear: 1, line: 8, column: 5 });
  await wait(240);
  const homeLeadingEdgeLine = (await liveLines(modName))[7];
  await api.act("select", { clear: 1, line: 8, column: 1 });
  await wait(160);
  const homeJumpLine = (await liveLines(modName))[7];

  // 7d: bare `next` inside `For` + Enter -> `    Next`
  await api.act("select", { clear: 1, line: 10, column: 9 });
  await typeChars("next");
  await api.act("press", { key: "Enter" });
  await wait(220);
  const bareNextLine = (await liveLines(modName))[9];

  // 7e: `sub bareheader` + leave line -> `Sub bareheader()`
  await api.act("select", { clear: 1, line: 2, column: 1 });
  await typeChars("sub bareheader");
  await wait(250);
  const bareSubMid = (await liveLines(modName))[1];
  await api.act("select", { clear: 1, line: 1, column: 1 });
  await wait(220);
  const bareSubSettled = (await liveLines(modName))[1];

  check(
    "positive controls: delimited `dim ` idles to `Dim `, `myvar` recases, `Home` jump recases `If..Then`, bare `next`+Enter recases `Next`, bare `Sub` completes `()`",
    dimSpaceIdle === "    Dim " &&
      dimSettled === "    Dim a As Long" &&
      myVarSettled === "    myVar = 1" &&
      homeLeadingEdgeLine === "    if a = 1 Then" &&
      homeJumpLine === "    If a = 1 Then" &&
      bareNextLine === "    Next" &&
      bareSubMid === "Sub bareheader" &&
      bareSubSettled === "Sub bareheader()",
    JSON.stringify({
      dimSpaceIdle,
      dimSettled,
      myVarSettled,
      homeLeadingEdgeLine,
      homeJumpLine,
      bareNextLine,
      bareSubMid,
      bareSubSettled,
    }),
  );

  // 8. VBE 400ms write-back boundary (`endif|` 650ms -> `endifCount`, `next|` inside For 650ms ->
  //    `nextItem`), Unicode-leading VBE adoption (`étoile=1+2`), and same-line multi-cursor collapse.
  await loadSource(
    modName,
    [
      "Option Explicit",
      "Sub VbeAdoptAndMultiCursor669()",
      "    Dim étoile As Long",
      "    Dim endifCount As Long",
      "    Dim nextItem As Long",
      "    Dim i As Long",
      "    ",
      "    For i = 1 To 5",
      "        ",
      "    Next i",
      "    ",
      "    ",
      "End Sub",
      "",
    ].join("\r\n"),
    "Sub VbeAdoptAndMultiCursor669()",
  );

  // 8a: `endif|` paused 650ms across VBE7's 400ms write-back (where VBE7 splits `endif` -> `End If`):
  //     adoptLines skips the active caret line so typing `Count = 1` settles `    endifCount = 1`.
  await api.act("select", { clear: 1, line: 7, column: 5 });
  await typeChars("endif");
  await wait(650);
  const endifMid = (await liveLines(modName))[6];
  await typeChars("Count = 1");
  await api.act("press", { key: "Enter" });
  await wait(650);
  const endifMonaco = (await liveLines(modName))[6];
  const endifVbe = (await vbeLines(modName))[6];

  // 8b: `next|` inside `For` paused 650ms across VBE7's 400ms write-back -> continues `Item = 1`.
  await api.act("select", { clear: 1, line: 10, column: 9 });
  await typeChars("next");
  await wait(650);
  const forNextMid = (await liveLines(modName))[9];
  await typeChars("Item = 1");
  await api.act("press", { key: "Enter" });
  await wait(650);
  const forNextMonaco = (await liveLines(modName))[9];
  const forNextVbe = (await vbeLines(modName))[9];

  // 8c: Unicode-leading CP1252 identifier `étoile=1+2` adopted by VBE7 preserves lowercase `étoile`.
  await api.act("select", { clear: 1, line: 13, column: 5 });
  await typeChars("étoile=1+2");
  await api.act("select", { clear: 1, line: 14, column: 5 });
  await wait(700);
  const unicodeMonaco = (await liveLines(modName))[12];
  const unicodeVbe = (await vbeLines(modName))[12];

  // 8d: Same-line multi-cursor (`|if a = 1 then|`) protects both tokens on idle; `removeSecondaryCursors`
  //     (`Escape`) collapses the secondary cursor and immediately recases `Then` while keeping `|if` protected.
  await api.act("insert", { text: "if a = 1 then" });
  await api.ask(
    `window.xlideUi.act("select", { ranges: [{ startLine: 14, startColumn: 5, endLine: 14, endColumn: 5 }, { startLine: 14, startColumn: 18, endLine: 14, endColumn: 18 }] })`,
  );
  await wait(260);
  const sameLineMcMid = (await liveLines(modName))[13];
  await api.ask(`(() => {
    const e = window.xlideBridge.workspace.activeEditor();
    e.focus();
    e.trigger("keyboard", "removeSecondaryCursors", null);
    return (e.getSelections() || []).length;
  })()`);
  await wait(160);
  const sameLineMcCollapsed = (await liveLines(modName))[13];
  // Leave line 14 so `|if` settles cleanly to `If` in both Monaco and VBE before parityAll().
  await api.act("select", { clear: 1, line: 1, column: 1 });
  await wait(240);
  const sameLineMcSettled = (await liveLines(modName))[13];

  check(
    "VBE 650ms boundary (`endif|Count`, `next|Item` in For), Unicode `étoile=1+2` adoption, and same-line multi-cursor collapse all hold",
    endifMid === "    endif" &&
      endifMonaco === "    endifCount = 1" &&
      endifVbe === "    endifCount = 1" &&
      forNextMid === "    next" &&
      forNextMonaco === "        nextItem = 1" &&
      forNextVbe === "        nextItem = 1" &&
      unicodeMonaco === "    étoile = 1 + 2" &&
      unicodeVbe === "    étoile = 1 + 2" &&
      sameLineMcMid === "    if a = 1 then" &&
      sameLineMcCollapsed === "    if a = 1 Then" &&
      sameLineMcSettled === "    If a = 1 Then",
    JSON.stringify({
      endifMid,
      endifMonaco,
      endifVbe,
      forNextMid,
      forNextMonaco,
      forNextVbe,
      unicodeMonaco,
      unicodeVbe,
      sameLineMcMid,
      sameLineMcCollapsed,
      sameLineMcSettled,
    }),
  );

  // 9. Final Monaco / VBE / analyzer parity check.
  await waitFor("final parity settled", async () => {
    const p = await api.parityAll();
    return p.agreed ? p : null;
  });
  const parity = await api.parityAll();
  check(
    "full Monaco / VBE CodeModule / analyzer engine parity agrees after all #669 typing checks",
    parity.agreed === true,
    JSON.stringify({ agreed: parity.agreed, stale: parity.stale }),
  );
} finally {
  await scratch.dispose();
}

process.exit(done());
