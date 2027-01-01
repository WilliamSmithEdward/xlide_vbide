/*
 * Headless Edge browser probe for issue #671:
 *   "Format issue when function parameters wrap"
 *
 * Drives real Chromium CDP keyboard input and Monaco commands across:
 *   1. Typing a 3-line wrapped `Private Function BatchUpdateData(...)` from scratch with ` _` +
 *      Enter -> keeps 0 / 4 / 4 indentation (no staircasing to 0 / 4 / 8), places the body line
 *      at 4 spaces, and auto-inserts `End Function` at column 0.
 *   2. Splitting an existing single-line function signature into 3 lines with ` _` + Enter after
 *      each comma -> produces exact 0 / 4 / 4 indentation (no staircasing or stray +1 space).
 *   3. Typing a 3-line continued `If ... And _ ... Then` -> 4 / 8 / 8, body at 8, `End If` at 4.
 *   4. Typing a 3-line continued assignment `x = "a" & _` -> 4 / 8 / 8 and Enter after the final
 *      line returns to 4 spaces (with clean single-step Ctrl+Z).
 *   5. Typing a multi-line `With` member statement -> seeds `.` at base indent on Enter.
 *   6. Running `Reindent Lines` (`editor.action.reindentlines`) on a 3-line wrapped function
 *      keeps 0 / 4 / 4 / 4 / 0 with zero staircasing.
 *   7. Running `Format Document` (`editor.action.formatDocument`) on already-staircased 0 / 4 / 8
 *      repro code under `default`, `full`, and `full` + `align-declarations: { style: "column" }`
 *      fixes the staircase to 0 / 4 / 4 and never hits UnstableFormattingError.
 */

import { runPageProbe } from "./page-probe.mjs";

const drive = [
  "(async () => {",
  "  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));",
  "  const checks = [];",
  "  const check = (name, ok, detail) => checks.push({ name, ok: Boolean(ok), detail });",
  "  for (let waited = 0; waited < 15000 && !window.xlideUi; waited += 100) await sleep(100);",
  "  for (let waited = 0; waited < 10000 && document.querySelectorAll('.tab').length < 1; waited += 100) await sleep(100);",
  "  await sleep(250);",
  "",
  "  window.xlideBridge.shell.setProjects([",
  "    { name: 'Book1.xlsm', components: [{ name: 'Module1', kind: 1 }] },",
  "  ], 'excel');",
  "  window.xlideBridge.handle({",
  "    type: 'openDocument',",
  "    moduleName: 'Module1',",
  "    project: 'Book1.xlsm',",
  "    face: 'code',",
  "    text: 'Option Explicit\\n\\n',",
  "  });",
  "  await sleep(400);",
  "  window.xlideUi.act('closeDialogs');",
  "  window.xlideUi.act('focusEditor');",
  "  check('booted Module1', (window.xlideUi.state().focus.model ?? '').endsWith('/Module1'), window.xlideUi.state().focus.model);",
  "  return { pass: checks.every((c) => c.ok), checks };",
  "})()",
].join("\n");

await runPageProbe({
  label: "xlide-wrapped-params-671",
  drive,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) => verdict.checks.push({ name, ok: Boolean(ok), detail });
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

    const typeText = async (text, delayMs = 15) => {
      for (const ch of text) {
        await send("Input.insertText", { text: ch }, sessionId);
        await sleep(delayMs);
      }
    };

    const pressKey = async (key, code, vk, modifiers = 0, text) => {
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyDown",
          key,
          code,
          windowsVirtualKeyCode: vk,
          nativeVirtualKeyCode: vk,
          modifiers,
          ...(text ? { text } : {}),
        },
        sessionId,
      );
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyUp",
          key,
          code,
          windowsVirtualKeyCode: vk,
          nativeVirtualKeyCode: vk,
          modifiers,
        },
        sessionId,
      );
    };

    const pressEnter = () => pressKey("Enter", "Enter", 13, 0, "\r");
    const pressEscape = () => pressKey("Escape", "Escape", 27);
    const pressRight = () => pressKey("ArrowRight", "ArrowRight", 39);
    const pressUndo = () => pressKey("z", "KeyZ", 90, 2);

    const readLines = () =>
      inPage(`(() => window.xlideBridge.hostActiveModel()?.getLinesContent() ?? [])()`);

    const loadDocAndCaret = async (lines, line, column) => {
      await inPage(`(async () => {
        const m = window.xlideBridge.hostActiveModel();
        m.setValue(${JSON.stringify(lines.join("\n"))});
        window.xlideBridge.handle({ type: 'setCaret', line: ${line}, column: ${column} });
        window.xlideUi.act('focusEditor');
        await new Promise((r) => setTimeout(r, 60));
      })()`);
    };

    const applySettings = async ({ preset = "default", blockLayout = "compact", rules = {} }) => {
      await inPage(`(async () => {
        const cur = window.xlideUi.state().settings;
        window.xlideBridge.handle({
          type: 'setSettings',
          ...cur,
          blockLayout: ${JSON.stringify(blockLayout)},
          codeStyle: {
            ...(cur.codeStyle ?? {}),
            enabled: true,
            preset: ${JSON.stringify(preset)},
            rules: ${JSON.stringify(rules)},
          },
        });
        await new Promise((r) => setTimeout(r, 80));
      })()`);
    };

    // 1. Typing 3-line wrapped Function signature from scratch with Enter (auto-closing `(` inserts `)`).
    await applySettings({ preset: "default", blockLayout: "compact" });
    await loadDocAndCaret(["Option Explicit", ""], 2, 1);
    await typeText("Private Function BatchUpdateData(ByVal tableName As String, _");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("ByVal tDataSourceArr As Variant, _");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("ByVal skipItem As Variant");
    await pressRight(); // step past Monaco's auto-closed `)`
    await typeText(" As String");
    await pressEscape();
    await pressEnter();
    await sleep(150);
    await typeText("Dim InsItemSql As String");
    await sleep(120);
    const typedFunc = await readLines();
    check(
      "typing 3-line wrapped Function keeps 0 / 4 / 4 / 4 / 0 with auto-inserted End Function",
      typedFunc[1] === "Private Function BatchUpdateData(ByVal tableName As String, _" &&
        typedFunc[2] === "    ByVal tDataSourceArr As Variant, _" &&
        typedFunc[3] === "    ByVal skipItem As Variant) As String" &&
        typedFunc[4] === "    Dim InsItemSql As String" &&
        typedFunc[5] === "End Function",
      JSON.stringify(typedFunc),
    );

    // 1b. Paren-aligned parameter list keeps col-33 on Enter between params and resets body to 4 spaces.
    const alignedParam2 = "                                 ByVal tDataSourceArr As Variant, _";
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Private Function BatchUpdateData(ByVal tableName As String, _",
        alignedParam2,
      ],
      3,
      alignedParam2.length + 1,
    );
    await pressEnter();
    await sleep(120);
    await typeText("ByVal skipItem As Variant) As String");
    await pressEscape();
    await pressEnter();
    await sleep(150);
    await typeText("Dim InsItemSql As String");
    await sleep(120);
    const typedAligned = await readLines();
    check(
      "paren-aligned Function preserves col-33 on param 3 and resets body to 4 spaces + End Function at 0",
      typedAligned[3] === "                                 ByVal skipItem As Variant) As String" &&
        typedAligned[4] === "    Dim InsItemSql As String" &&
        typedAligned[5] === "End Function",
      JSON.stringify(typedAligned),
    );

    // 2. Splitting an existing single-line Function signature with ` _` + Enter after each comma.
    const singleLine =
      "Private Function BatchUpdateData(ByVal tableName As String, ByVal tDataSourceArr As Variant, ByVal skipItem As Variant) As String";
    await loadDocAndCaret(["Option Explicit", singleLine, "    Dim x As Long", "End Function"], 2, singleLine.indexOf("String,") + 8);
    await typeText(" _");
    await pressEscape();
    await pressEnter();
    await sleep(150);
    const afterSplit1 = await readLines();
    const colComma2 = afterSplit1[2].indexOf("Variant,") + 9;
    await inPage(`window.xlideBridge.handle({ type: 'setCaret', line: 3, column: ${colComma2} })`);
    await sleep(60);
    await typeText(" _");
    await pressEscape();
    await pressEnter();
    await sleep(150);
    const afterSplit2 = await readLines();
    check(
      "splitting single-line Function with ` _` + Enter keeps exact 0 / 4 / 4 (no staircase or stray space)",
      afterSplit2[1] === "Private Function BatchUpdateData(ByVal tableName As String, _" &&
        afterSplit2[2] === "    ByVal tDataSourceArr As Variant, _" &&
        afterSplit2[3] === "    ByVal skipItem As Variant) As String",
      JSON.stringify(afterSplit2.slice(1, 5)),
    );

    // 3. Multi-line continued `If ... And _ ... Then` keeps 4 / 8 / 8, body at 8, `End If` at 4.
    await loadDocAndCaret(["Option Explicit", "Public Sub CheckIf()", "    ", "End Sub"], 3, 5);
    await typeText("If a = 1 And _");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("b = 2 And _");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("c = 3 Then");
    await pressEscape();
    await pressEnter();
    await sleep(150);
    await typeText("Debug.Print 1");
    await sleep(120);
    const typedIf = await readLines();
    check(
      "multi-line continued If keeps 4 / 8 / 8, indents body to 8, and closes End If at 4",
      typedIf[2] === "    If a = 1 And _" &&
        typedIf[3] === "        b = 2 And _" &&
        typedIf[4] === "        c = 3 Then" &&
        typedIf[5] === "        Debug.Print 1" &&
        typedIf[6] === "    End If",
      JSON.stringify(typedIf.slice(1, 8)),
    );

    // 4. Plain 3-line continued assignment steps back from 8 -> 4 after final line + single-step Ctrl+Z.
    await loadDocAndCaret(["Option Explicit", "Public Sub Assign()", "    ", "End Sub"], 3, 5);
    await typeText('x = "a" & _');
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText('"b" & _');
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText('"c"');
    await pressEscape();
    await pressEnter();
    await sleep(150);
    const beforeUndoAssign = await readLines();
    await pressUndo();
    await sleep(120);
    const afterUndoAssign = await readLines();
    await pressEnter();
    await sleep(150);
    await typeText("y = 2");
    await sleep(120);
    const typedAssign = await readLines();
    check(
      "plain 3-line continuation keeps 4 / 8 / 8, steps back to 4 on Enter, and undoes Enter in one Ctrl+Z",
      beforeUndoAssign[5] === "    " &&
        afterUndoAssign.length === 6 &&
        typedAssign[2] === '    x = "a" & _' &&
        typedAssign[3] === '        "b" & _' &&
        typedAssign[4] === '        "c"' &&
        typedAssign[5] === "    y = 2",
      JSON.stringify({ beforeUndoAssign, afterUndoAssign, typedAssign }),
    );

    // 5. Multi-line With member statement seeds `.` at base indent on Enter.
    await loadDocAndCaret(
      ["Option Explicit", "Public Sub WithCont()", "    With ws", "        ", "    End With", "End Sub"],
      4,
      9,
    );
    await typeText('.Name = "A" & _');
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText('"B"');
    await pressEscape();
    await pressEnter();
    await sleep(150);
    await typeText("Visible = True");
    await sleep(120);
    const typedWith = await readLines();
    check(
      "multi-line With member statement seeds leading dot at base indent on Enter",
      typedWith[3] === '        .Name = "A" & _' &&
        typedWith[4] === '            "B"' &&
        typedWith[5] === "        .Visible = True",
      JSON.stringify(typedWith.slice(2, 7)),
    );

    // 6. Reindent Lines keeps 3-line wrapped Function at 0 / 4 / 4 / 4 / 0 (no staircase).
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Private Function BatchUpdateData(ByVal tableName As String, _",
        "ByVal tDataSourceArr As Variant, _",
        "ByVal skipItem As Variant) As String",
        "Dim InsItemSql As String",
        "End Function",
      ],
      2,
      1,
    );
    await inPage(`window.xlideUi.act("editorAction", { id: "editor.action.reindentlines" })`);
    await sleep(150);
    const afterReindent = await readLines();
    check(
      "Reindent Lines keeps wrapped Function at 0 / 4 / 4 / 4 / 0 without staircasing",
      afterReindent[1] === "Private Function BatchUpdateData(ByVal tableName As String, _" &&
        afterReindent[2] === "    ByVal tDataSourceArr As Variant, _" &&
        afterReindent[3] === "    ByVal skipItem As Variant) As String" &&
        afterReindent[4] === "    Dim InsItemSql As String" &&
        afterReindent[5] === "End Function",
      JSON.stringify(afterReindent),
    );

    // 7. Format Document repairs staircased 0 / 4 / 8 across default, full, and full + align-declarations(column).
    const staircasedLines = [
      "Option Explicit",
      "",
      "Private Function BatchUpdateData(ByVal tableName As String, _",
      "    ByVal tDataSourceArr As Variant, _",
      "        ByVal skipItem As Variant) As String",
      "",
      "    Dim InsItemSql          As String",
      "    Dim InsValuesSql        As String",
      "    Dim InsNewValSql        As String",
      "    Dim skitItemIdxArr      As Variant",
      "End Function",
    ];

    await applySettings({ preset: "default", blockLayout: "compact" });
    await loadDocAndCaret(staircasedLines, 3, 1);
    await inPage(`window.xlideUi.act("editorAction", { id: "editor.action.formatDocument" })`);
    await sleep(250);
    const fmtDefault = await readLines();
    check(
      "Format Document (default preset) repairs 0 / 4 / 8 wrapped parameters to 0 / 4 / 4",
      fmtDefault[2] === "Private Function BatchUpdateData(ByVal tableName As String, _" &&
        fmtDefault[3] === "    ByVal tDataSourceArr As Variant, _" &&
        fmtDefault[4] === "    ByVal skipItem As Variant) As String",
      JSON.stringify(fmtDefault.slice(2, 6)),
    );

    await applySettings({ preset: "full", blockLayout: "compact" });
    await loadDocAndCaret(staircasedLines, 3, 1);
    await inPage(`window.xlideUi.act("editorAction", { id: "editor.action.formatDocument" })`);
    await sleep(250);
    const fmtFull = await readLines();
    check(
      "Format Document (full preset) repairs 0 / 4 / 8 wrapped parameters to 0 / 4 / 4",
      fmtFull[2] === "Private Function BatchUpdateData(ByVal tableName As String, _" &&
        fmtFull[3] === "    ByVal tDataSourceArr As Variant, _" &&
        fmtFull[4] === "    ByVal skipItem As Variant) As String",
      JSON.stringify(fmtFull.slice(2, 6)),
    );

    await applySettings({
      preset: "full",
      blockLayout: "compact",
      rules: { "align-declarations": { enabled: true, options: { style: "column" } } },
    });
    await loadDocAndCaret(staircasedLines, 3, 1);
    await inPage(`window.xlideUi.act("editorAction", { id: "editor.action.formatDocument" })`);
    await sleep(250);
    const fmtFullCol = await readLines();
    check(
      "Format Document (full + align-declarations column) settles cleanly with 0 / 4 / 4, VBE7-canonical params, and col-29 Dim alignment",
      fmtFullCol[2] === "Private Function BatchUpdateData(ByVal tableName As String, _" &&
        fmtFullCol[3] === "    ByVal tDataSourceArr As Variant, _" &&
        fmtFullCol[4] === "    ByVal skipItem As Variant) As String" &&
        fmtFullCol[6].indexOf("As") === 28 &&
        fmtFullCol[9].indexOf("As") === 28,
      JSON.stringify(fmtFullCol.slice(2, 10)),
    );
  },
});
