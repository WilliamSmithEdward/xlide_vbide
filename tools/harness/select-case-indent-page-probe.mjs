/*
 * Headless Edge browser probe for issue #652:
 *   "Incorrect indentation of Case statements inside Select Case block"
 *
 * Drives real Chromium CDP keyboard input into Monaco across:
 *   1. Exact #652 repro with Code Style `indent.case = true` (`full` preset and `default` with
 *      `indent.case: true` override): typing `Select Case arr(dvIndex, 1)` + Enter + `case` keeps
 *      `case` indented one level inside `Select Case` (8 spaces) instead of snapping backwards to
 *      4 spaces when `e` is typed; subsequent `Case 2` and `Case Else` outdent cleanly from 12 to
 *      8 spaces; typing `End Select` aligns directly to 4 spaces (flush with `Select Case`).
 *   2. Typing an identifier starting with `case` (`caseCount = 1`) inside a `Case 1` body restores
 *      body indentation (12 spaces) when `C` turns `case` into an identifier.
 *   3. Nested `Select Case` inside a `Case` arm aligns inner `Case` arms to 16 spaces, inner
 *      `End Select` to 12 spaces, and subsequent outer `Case 2` back to 8 spaces.
 *   4. Manual `Shift+Tab` / `Backspace` whitespace edits on an existing `Case` line are respected.
 *   5. Live toggling Code Style `indent.case` to `false` aligns `Case 1`, `Case 2`, and `End Select`
 *      flush with `Select Case` (4 spaces) without reload.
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
  "    text: 'Option Explicit\\n\\nPublic Sub Demo()\\n    For dvIndex = 1 To dvCount\\n        \\n    Next\\nEnd Sub\\n',",
  "  });",
  "  await sleep(400);",
  "  window.xlideUi.act('closeDialogs');",
  "  window.xlideUi.act('focusEditor');",
  "  check('booted Module1', (window.xlideUi.state().focus.model ?? '').endsWith('/Module1'), window.xlideUi.state().focus.model);",
  "  return { pass: checks.every((c) => c.ok), checks };",
  "})()",
].join("\n");

await runPageProbe({
  label: "xlide-select-case-652",
  drive,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) => verdict.checks.push({ name, ok: Boolean(ok), detail });
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

    const typeText = async (text, delayMs = 20) => {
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
    const pressUndo = () => pressKey("z", "KeyZ", 90, 2);

    const applyIndentCase = async (caseIndented, preset = "default") => {
      await inPage(`(async () => {
        const cur = window.xlideUi.state().settings;
        const nextCodeStyle = {
          ...(cur.codeStyle ?? {}),
          enabled: true,
          preset: ${JSON.stringify(preset)},
          rules: {
            ...((cur.codeStyle && cur.codeStyle.rules) || {}),
            indent: { enabled: true, options: { case: ${caseIndented ? "true" : "false"} } },
          },
        };
        window.xlideBridge.handle({
          type: 'setSettings',
          ...cur,
          blockLayout: 'compact',
          codeStyle: nextCodeStyle,
        });
        await new Promise((r) => setTimeout(r, 80));
      })()`);
    };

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

    // 1. Exact #652 repro with indent.case = true:
    //    Type `Select Case arr(dvIndex, 1)` -> Enter -> `case 1` -> Enter -> `DoOne` -> Enter
    //    -> `case 2` -> Enter -> `DoTwo` -> Enter -> `case Else` -> Enter -> `DoDefault`.
    await applyIndentCase(true, "full");
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub Demo()",
        "    For dvIndex = 1 To dvCount",
        "        ",
        "    Next",
        "End Sub",
      ],
      4,
      9,
    );

    await typeText("Select Case arr(dvIndex, 1)");
    await pressEnter();
    await sleep(180);
    await typeText("case");
    await sleep(180);
    const afterFirstCase = await readLines();
    check(
      "typing `case` immediately under `Select Case` keeps 12-space indent (indent.case = true)",
      afterFirstCase[4] === "            case",
      JSON.stringify(afterFirstCase.slice(2, 7)),
    );

    // Typing bare `case` without trailing whitespace does not fire decreaseIndentPattern (#667), so
    // Ctrl+Z cleanly undoes the word `case` back to the 12-space indent. Typing `case ` (which DOES
    // match `Case(?=[ \t])` and is preserved at 12 spaces by TypingAutomation) followed by Ctrl+Z
    // cleanly reverts only the trailing space back to `            case` in ONE undo stop (no stray
    // outdented `        case ` undo state).
    await pressUndo();
    await sleep(120);
    const afterUndoBareCase = await readLines();
    check(
      "Ctrl+Z after bare `case` cleanly reverts to 12-space indent with no stray outdent undo state",
      afterUndoBareCase[4] === "            ",
      JSON.stringify(afterUndoBareCase[4]),
    );
    await typeText("case ");
    await sleep(180);
    await pressUndo();
    await sleep(120);
    const afterUndoCaseSpace = await readLines();
    check(
      "Ctrl+Z after `case ` cleanly reverts trailing space back to `case` while keeping 12-space indent",
      afterUndoCaseSpace[4] === "            case",
      JSON.stringify(afterUndoCaseSpace[4]),
    );
    await typeText(" 1");
    await pressEnter();
    await sleep(120);
    await typeText("DoOne");
    await pressEnter();
    await sleep(120);
    await typeText("case ");
    await sleep(180);
    const afterSecondCase = await readLines();
    check(
      "typing subsequent `case ` from 16-space body outdents cleanly to 12 spaces (aligned with Case 1)",
      afterSecondCase[6] === "            case ",
      JSON.stringify(afterSecondCase.slice(3, 9)),
    );

    await typeText("2");
    await pressEnter();
    await sleep(120);
    await typeText("DoTwo");
    await pressEnter();
    await sleep(120);
    await typeText("case Else");
    await sleep(150);
    await pressEnter();
    await sleep(120);
    await typeText("DoDefault");
    await sleep(120);
    const fullBlock = await readLines();
    check(
      "complete indented Select Case block has 8 / 12 / 16 / 12 / 16 / 12 / 16 / 8 indentation",
      fullBlock[3] === "        Select Case arr(dvIndex, 1)" &&
        fullBlock[4] === "            Case 1" &&
        fullBlock[5] === "                DoOne" &&
        fullBlock[6] === "            Case 2" &&
        fullBlock[7] === "                DoTwo" &&
        fullBlock[8] === "            Case Else" &&
        fullBlock[9] === "                DoDefault" &&
        fullBlock[10] === "        End Select",
      JSON.stringify(fullBlock.slice(3, 11)),
    );

    // 2. Typing `End Select` manually from a 16-space Case body aligns two levels back to 8 spaces.
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub ManualEnd()",
        "    For dvIndex = 1 To dvCount",
        "        Select Case arr(dvIndex, 1)",
        "            Case 1",
        "                DoOne",
        "                ",
        "    Next",
        "End Sub",
      ],
      7,
      17,
    );
    await typeText("End Select");
    await sleep(200);
    const afterManualEndSelect = await readLines();
    check(
      "typing `End Select` inside a 16-space Case body aligns directly to 8 spaces (Select Case)",
      afterManualEndSelect[6] === "        End Select",
      JSON.stringify(afterManualEndSelect.slice(3, 8)),
    );

    // 3. Typing an identifier starting with `case` (`caseCount = 1`) inside a Case body restores body indent.
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub IdentGuard()",
        "    Select Case x",
        "        Case 1",
        "            ",
        "    End Select",
        "End Sub",
      ],
      5,
      13,
    );
    await typeText("caseCount = 1");
    await pressEscape();
    await sleep(180);
    const afterCaseCount = await readLines();
    check(
      "typing identifier `caseCount = 1` inside a Case body restores 12-space body indent",
      afterCaseCount[4] === "            caseCount = 1",
      JSON.stringify(afterCaseCount.slice(2, 6)),
    );

    // 4. Nested Select Case aligns inner Case arms to 16 spaces, inner End Select to 12, outer Case 2 to 8.
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub Nested()",
        "    Select Case a",
        "        Case 1",
        "            Select Case b",
        "                ",
        "    End Select",
        "End Sub",
      ],
      6,
      17,
    );
    await typeText("case 10");
    await pressEnter();
    await sleep(120);
    await typeText("DoInner");
    await pressEnter();
    await sleep(120);
    await typeText("End Select");
    await pressEnter();
    await sleep(120);
    await typeText("case 2");
    await sleep(180);
    const afterNested = await readLines();
    check(
      "nested Select Case aligns inner Case (16), inner End Select (12), and outer Case 2 (8)",
      afterNested[5] === "                Case 10" &&
        afterNested[6] === "                    DoInner" &&
        afterNested[7] === "            End Select" &&
        afterNested[8] === "        case 2",
      JSON.stringify(afterNested.slice(2, 10)),
    );

    // 5. Manual Shift+Tab on an existing `Case 1` line is not fought when editing its expression.
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub ManualOutdent()",
        "    Select Case x",
        "        Case ",
        "    End Select",
        "End Sub",
      ],
      4,
      9,
    );
    await pressKey("Tab", "Tab", 9, 8);
    await sleep(120);
    await inPage(`window.xlideBridge.handle({ type: 'setCaret', line: 4, column: 10 })`);
    await sleep(60);
    await typeText("1");
    await sleep(150);
    const afterManualShiftTab = await readLines();
    check(
      "manual Shift+Tab on `Case ` followed by typing `1` is preserved without snapping back",
      afterManualShiftTab[3] === "    Case 1",
      JSON.stringify(afterManualShiftTab[3]),
    );

    // 6. Live toggling Code Style `indent.case` to `false` aligns Case flush with Select Case (4 spaces)
    //    AND typing `caseCount = 1` inside a Case body still restores 8-space body indentation.
    await applyIndentCase(false, "default");
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub FlatMode()",
        "    Select Case x",
        "        ",
        "    End Select",
        "End Sub",
      ],
      4,
      9,
    );
    await typeText("case 1");
    await pressEnter();
    await sleep(120);
    await typeText("caseCount = 1");
    await pressEnter();
    await sleep(120);
    await typeText("case 2");
    await sleep(180);
    const afterFlat = await readLines();
    check(
      "switching indent.case to false live aligns Case 1 and Case 2 flush (4) while restoring caseCount (8)",
      afterFlat[3] === "    Case 1" &&
        afterFlat[4] === "        caseCount = 1" &&
        afterFlat[5] === "    case 2",
      JSON.stringify(afterFlat.slice(2, 7)),
    );

    // 7. Reindent Lines (`editor.action.reindentlines`) keeps End Sub at column 0 (no staircase drift)
    //    even when Code Style `indent.case` is enabled.
    await applyIndentCase(true, "full");
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub ReindentGuard()",
        "Select Case x",
        "Case 1",
        "DoOne",
        "Case 2",
        "DoTwo",
        "Case Else",
        "DoDefault",
        "End Select",
        "End Sub",
      ],
      2,
      1,
    );
    await inPage(`window.xlideUi.act("editorAction", { id: "editor.action.reindentlines" })`);
    await sleep(150);
    const afterReindent = await readLines();
    check(
      "Reindent Lines keeps End Select at 4 spaces and End Sub at column 0 (no staircase drift)",
      afterReindent[9] === "    End Select" && afterReindent[10] === "End Sub",
      JSON.stringify(afterReindent),
    );

    // 8. Also verify comfy block layout (blank padding lines above/below body, matching @yarecky1's GIF).
    await inPage(`(async () => {
      const cur = window.xlideUi.state().settings;
      window.xlideBridge.handle({
        type: 'setSettings',
        ...cur,
        blockLayout: 'comfy',
        codeStyle: {
          ...(cur.codeStyle ?? {}),
          enabled: true,
          preset: 'default',
          rules: {
            ...((cur.codeStyle && cur.codeStyle.rules) || {}),
            indent: { enabled: true, options: { case: true } },
          },
        },
      });
      await new Promise((r) => setTimeout(r, 80));
    })()`);
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub ComfyMode()",
        "    For dvIndex = 1 To dvCount",
        "        ",
        "    Next",
        "End Sub",
      ],
      4,
      9,
    );
    await typeText("Select Case arr(dvIndex, 1)");
    await pressEnter();
    await sleep(180);
    await typeText("case 1");
    await sleep(180);
    const afterComfy = await readLines();
    check(
      "comfy block layout with default preset + indent.case=true keeps first `case 1` at 12 spaces",
      afterComfy[3] === "        Select Case arr(dvIndex, 1)" &&
        afterComfy[5] === "            case 1" &&
        afterComfy[7] === "        End Select",
      JSON.stringify(afterComfy.slice(3, 8)),
    );

    // 9. Issue #667: keyword-prefixed ASCII/Unicode identifiers outside blocks never outdent
    //    or trigger false +4 Enter indents, and closed single-line blocks do not indent on Enter.
    await applyIndentCase(false, "default");
    await loadDocAndCaret(
      [
        "Option Explicit",
        "Public Sub Issue667Guard()",
        "    ",
        "End Sub",
      ],
      3,
      5,
    );
    await typeText("caseCount = 1");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("case数 = 2");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("nextItem = 3");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("For i = 1 To 3: Next i");
    await pressEscape();
    await pressEnter();
    await sleep(120);
    await typeText("done = True");
    await sleep(150);
    const after667 = await readLines();
    check(
      "#667: keyword-prefixed ASCII/Unicode identifiers and closed single-line blocks preserve 4-space indent",
      after667[2] === "    caseCount = 1" &&
        after667[3] === "    case数 = 2" &&
        after667[4] === "    nextItem = 3" &&
        after667[5] === "    For i = 1 To 3: Next i" &&
        after667[6] === "    done = True",
      JSON.stringify(after667.slice(2, 7)),
    );
  },
});
