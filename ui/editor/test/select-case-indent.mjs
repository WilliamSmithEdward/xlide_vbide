// Pure unit tests for Select Case / Case / End Select indentation resolution (#652).

import assert from "node:assert/strict";
import { importTsModule, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const {
  alignSelectCaseSnippetToCodeStyle,
  detectAutoOutdentKeyword,
  editTouchesAutoOutdentKeyword,
  editTouchesSelectCaseKeyword,
  hasEnclosingBlockForKeyword,
  isCaseIdentifierContinuation,
  isKeywordIdentifierContinuation,
  resolveSelectCaseLineIndent,
  shouldIndentCaseArms,
} = await importTsModule("src/selectcaseindent.ts", { alias: xlideSpecAlias });

const { DEFAULT_CODE_STYLE_CONFIG } = await importTsModule("src/codestyle/config.ts");

const vbaMod = await importTsModule("src/vba.ts", {
  alias: xlideSpecAlias,
  plugins: [
    stubMonacoPlugin({
      contents: "export const languages = { IndentAction: { Indent: 1 } };",
    }),
  ],
});

let failed = 0;
const check = (name, run) => {
  try {
    run();
    console.log(`ok   ${name}`);
  } catch (error) {
    failed += 1;
    console.log(`FAIL ${name}\n     ${error.message}`);
  }
};

check("shouldIndentCaseArms resolves default, full, minimal, disabled, and rule overrides", () => {
  assert.equal(shouldIndentCaseArms(DEFAULT_CODE_STYLE_CONFIG), false);
  assert.equal(shouldIndentCaseArms({ ...DEFAULT_CODE_STYLE_CONFIG, preset: "full" }), true);
  assert.equal(shouldIndentCaseArms({ ...DEFAULT_CODE_STYLE_CONFIG, preset: "minimal" }), false);
  assert.equal(
    shouldIndentCaseArms({ ...DEFAULT_CODE_STYLE_CONFIG, preset: "full", enabled: false }),
    false,
  );
  assert.equal(
    shouldIndentCaseArms({
      ...DEFAULT_CODE_STYLE_CONFIG,
      preset: "default",
      rules: { indent: { enabled: true, options: { case: true } } },
    }),
    true,
  );
  assert.equal(
    shouldIndentCaseArms({
      ...DEFAULT_CODE_STYLE_CONFIG,
      preset: "full",
      rules: { indent: { enabled: true, options: { case: false } } },
    }),
    false,
  );
});

check(
  "vbaLanguageConfiguration keeps Case balanced in increaseIndentPattern and decreaseIndentPattern",
  () => {
    const { increaseIndentPattern, decreaseIndentPattern } =
      vbaMod.vbaLanguageConfiguration.indentationRules;
    assert.equal(increaseIndentPattern.test("    Case 1"), true);
    assert.equal(decreaseIndentPattern.test("    Case 1"), true);
    assert.equal(decreaseIndentPattern.test("    Case Else"), true);
    assert.equal(decreaseIndentPattern.test("    End Select"), true);
  },
);

check(
  "first Case, subsequent Case, Case Else, and End Select resolve accurately for both styles",
  () => {
    const lines = [
      "Sub Demo()",
      "    For dvIndex = 1 To dvCount",
      "        Select Case arr(dvIndex, 1)",
      "            case",
      "                DoOne",
      "                Case 2",
      "                DoTwo",
      "                Case Else",
      "                DoDefault",
      "                End Select",
      "    Next",
      "End Sub",
    ];
    // With indent.case = true: Select Case is at 8 spaces -> Case at 12, End Select at 8.
    assert.equal(
      resolveSelectCaseLineIndent(lines, 3, "    ", true)?.expectedIndent,
      "            ",
    );
    assert.equal(
      resolveSelectCaseLineIndent(lines, 5, "    ", true)?.expectedIndent,
      "            ",
    );
    assert.equal(
      resolveSelectCaseLineIndent(lines, 7, "    ", true)?.expectedIndent,
      "            ",
    );
    assert.equal(resolveSelectCaseLineIndent(lines, 9, "    ", true)?.expectedIndent, "        ");

    // With indent.case = false: Select Case is at 8 spaces -> Case and End Select both at 8.
    assert.equal(resolveSelectCaseLineIndent(lines, 3, "    ", false)?.expectedIndent, "        ");
    assert.equal(resolveSelectCaseLineIndent(lines, 5, "    ", false)?.expectedIndent, "        ");
    assert.equal(resolveSelectCaseLineIndent(lines, 7, "    ", false)?.expectedIndent, "        ");
    assert.equal(resolveSelectCaseLineIndent(lines, 9, "    ", false)?.expectedIndent, "        ");
  },
);

check(
  "nested Select Case, comments, continuations, and single-line balanced blocks resolve to true owner",
  () => {
    const lines = [
      "Sub Nested()",
      "    Select Case outerVal",
      "        ' Select Case fake in comment",
      "        Case 1",
      "            Select Case _",
      "                innerVal",
      '                Case "x"',
      "                    DoX",
      "                End Select",
      "            Select Case tiny: Case 0: End Select",
      "            Case 2",
      "                Do2",
      "    End Select",
      "End Sub",
    ];
    assert.equal(resolveSelectCaseLineIndent(lines, 3, "    ", true)?.expectedIndent, "        ");
    assert.equal(
      resolveSelectCaseLineIndent(lines, 6, "    ", true)?.expectedIndent,
      "                ",
    );
    assert.equal(
      resolveSelectCaseLineIndent(lines, 8, "    ", true)?.expectedIndent,
      "            ",
    );
    // Line 10 (`Case 2`) skips both inner Select Case blocks and aligns with outer `Select Case` (4 + 4 = 8).
    assert.equal(resolveSelectCaseLineIndent(lines, 10, "    ", true)?.expectedIndent, "        ");
    assert.equal(resolveSelectCaseLineIndent(lines, 12, "    ", true)?.expectedIndent, "    ");
  },
);

check("procedure boundaries isolate stray Case clauses and honor custom indent width", () => {
  const lines = [
    "Sub First()",
    "    Select Case x",
    "End Sub",
    "Sub Second()",
    "    Case 1",
    "End Sub",
  ];
  assert.equal(resolveSelectCaseLineIndent(lines, 4, "    ", true), null);

  const twoSpace = ["Sub Narrow()", "  Select Case x", "    Case 1", "  End Select", "End Sub"];
  assert.equal(resolveSelectCaseLineIndent(twoSpace, 2, "  ", true)?.expectedIndent, "    ");
  assert.equal(resolveSelectCaseLineIndent(twoSpace, 2, "  ", false)?.expectedIndent, "  ");
});

check(
  "editTouchesSelectCaseKeyword distinguishes typing keywords from manual whitespace and expression edits",
  () => {
    const lines = ["Sub S()", "    Select Case x", "        Case 1", "End Sub"];
    const res = resolveSelectCaseLineIndent(lines, 2, "    ", true);
    assert.ok(res);
    // Typing `e` in `cas` -> `case` (startCol 12) or accepting `Case` (startCol 9) touches keyword.
    assert.equal(editTouchesSelectCaseKeyword(12, "e", res), true);
    assert.equal(editTouchesSelectCaseKeyword(9, "Case", res), true);
    // Whitespace-only (`Tab`, `Shift+Tab`, `Backspace`) or editing `1` later on line must not trigger.
    assert.equal(editTouchesSelectCaseKeyword(1, "    ", res), false);
    assert.equal(editTouchesSelectCaseKeyword(1, "", res), false);
    assert.equal(editTouchesSelectCaseKeyword(14, "1", res), false);
    assert.equal(isCaseIdentifierContinuation("        caseCount"), true);
    assert.equal(isCaseIdentifierContinuation("        case 1"), false);
  },
);

check(
  "single-line If/Else Select Case, line numbers, _ continuations, #If/#Else openers, and block snippet style align (#652)",
  () => {
    const singleLineIf = [
      "Sub Demo()",
      "    If True Then Select Case x",
      "        Case 1",
      "    End Select",
      "End Sub",
    ];
    assert.equal(
      resolveSelectCaseLineIndent(singleLineIf, 2, "    ", false)?.expectedIndent,
      "    ",
    );
    assert.equal(
      resolveSelectCaseLineIndent(singleLineIf, 2, "    ", true)?.expectedIndent,
      "        ",
    );
    assert.equal(
      resolveSelectCaseLineIndent(singleLineIf, 3, "    ", true)?.expectedIndent,
      "    ",
    );

    const continuedAndNumbered = [
      "Sub Cont()",
      "    100 Select Case _",
      "            x + 1",
      "        Case 1",
      "    200 End Select",
      "End Sub",
    ];
    assert.equal(
      resolveSelectCaseLineIndent(continuedAndNumbered, 3, "    ", false)?.expectedIndent,
      "    ",
    );
    assert.equal(
      resolveSelectCaseLineIndent(continuedAndNumbered, 4, "    ", true)?.expectedIndent,
      "    ",
    );

    const condCompiled = [
      "Sub Cond()",
      "#If Win64 Then",
      "    Select Case x",
      "#Else",
      "    Select Case y",
      "#End If",
      "        Case 1",
      "    End Select",
      "    Select Case z",
      "        Case 2",
      "End Sub",
    ];
    assert.equal(
      resolveSelectCaseLineIndent(condCompiled, 6, "    ", false)?.expectedIndent,
      "    ",
    );
    assert.equal(
      resolveSelectCaseLineIndent(condCompiled, 9, "    ", true)?.expectedIndent,
      "        ",
    );

    const rawSnippet = "Select Case ${1:expression}\n\tCase ${2:value}\n\t\t$0\nEnd Select";
    assert.equal(alignSelectCaseSnippetToCodeStyle(rawSnippet, true), rawSnippet);
    assert.equal(
      alignSelectCaseSnippetToCodeStyle(rawSnippet, false),
      "Select Case ${1:expression}\nCase ${2:value}\n\t$0\nEnd Select",
    );
  },
);

check(
  "Unicode boundaries prevent non-ASCII identifier prefixes from matching Case/ElseIf/EndIf/Next/Loop/Wend/Else (#667)",
  () => {
    const { increaseIndentPattern, decreaseIndentPattern } =
      vbaMod.vbaLanguageConfiguration.indentationRules;
    const onEnterMatches = (line) =>
      vbaMod.vbaLanguageConfiguration.onEnterRules.some((r) => r.beforeText.test(line));

    // Bare `case` / `elseIf` and identifier prefixes (ASCII & non-ASCII) never trigger decreaseIndentPattern.
    for (const line of [
      "    case",
      "    caseCount = 1",
      "    case_id = 1",
      "    case1 = 1",
      "    case数 = 1",
      "    caseあ = 1",
      "    caseア = 1",
      "    caseé = 1",
      "    elseIf",
      "    elseIfCount = 1",
      "    elseIf数 = 1",
      "    EndIf数 = 1",
      "    next数 = 1",
      "    loop数 = 1",
      "    wend数 = 1",
      "    else値 = 1",
    ]) {
      assert.equal(
        decreaseIndentPattern.test(line),
        false,
        `expected decreaseIndentPattern NOT to match: ${line}`,
      );
    }

    // Non-ASCII `case` identifiers must never trigger increaseIndentPattern or onEnterRules (+4sp).
    for (const line of [
      "    case数 = 1",
      "    caseあ = 1",
      "    caseア = 1",
      "    caseé = 1",
      "    case_数 = 1",
      "    caseCount = 1",
    ]) {
      assert.equal(
        increaseIndentPattern.test(line),
        false,
        `expected increaseIndentPattern NOT to match: ${line}`,
      );
      assert.equal(onEnterMatches(line), false, `expected onEnterRules NOT to match: ${line}`);
    }

    // Real Case clauses (including Unicode expressions) still match.
    for (const line of ["    Case 1", "    Case Else", "    Case 値", '    Case "あ"']) {
      assert.equal(increaseIndentPattern.test(line), true, `increase: ${line}`);
      assert.equal(decreaseIndentPattern.test(line), true, `decrease: ${line}`);
      assert.equal(onEnterMatches(line), true, `onEnter: ${line}`);
    }
  },
);

check(
  "closed single-line blocks do not false-indent on Enter, while string/comment closers still indent (#667)",
  () => {
    const { increaseIndentPattern } = vbaMod.vbaLanguageConfiguration.indentationRules;
    const onEnterMatches = (line) =>
      vbaMod.vbaLanguageConfiguration.onEnterRules.some((r) => r.beforeText.test(line));

    for (const closed of [
      "    Select Case x: Case 1: End Select",
      '    Select Case "a": Case "a": End Select',
      "    For i = 1 To 5: Next i",
      "    For Each x In arr: Next",
      "    With obj: End With",
      "    Do While flag: Loop",
      "    While flag: Wend",
      "    Case 1: End Select",
      "    Sub Foo(): End Sub",
      "    Function Bar() As Long: End Function",
      "    Type T: End Type",
      "    Enum E: End Enum",
    ]) {
      assert.equal(
        increaseIndentPattern.test(closed),
        false,
        `expected increaseIndentPattern NOT to match closed block: ${closed}`,
      );
      assert.equal(
        onEnterMatches(closed),
        false,
        `expected onEnterRules NOT to match closed block: ${closed}`,
      );
    }

    for (const open of [
      '    With obj: Debug.Print ": End With"',
      "    With obj ' : End With",
      "    With obj: x = 1",
      '    For i = 1 To 5: Debug.Print ": Next"',
      "    Select Case x ' : End Select",
    ]) {
      assert.equal(
        increaseIndentPattern.test(open),
        true,
        `expected increaseIndentPattern to match open block: ${open}`,
      );
      assert.equal(
        onEnterMatches(open),
        true,
        `expected onEnterRules to match open block: ${open}`,
      );
    }
  },
);

check("tab-indented Select Case preserves tabs instead of mixing tabs and spaces (#667)", () => {
  const tabbed = [
    "Sub Tabbed()",
    "\tSelect Case x",
    "\t\tCase 1",
    "\t\t\tDoOne",
    "\t\tCase 2",
    "\tEnd Select",
    "End Sub",
  ];
  assert.equal(resolveSelectCaseLineIndent(tabbed, 4, "    ", true)?.expectedIndent, "\t\t");
  assert.equal(resolveSelectCaseLineIndent(tabbed, 4, "    ", false)?.expectedIndent, "\t");
  assert.equal(resolveSelectCaseLineIndent(tabbed, 5, "    ", true)?.expectedIndent, "\t");
});

check(
  "structural block guard distinguishes inside vs outside blocks and identifier continuations (#667)",
  () => {
    assert.equal(detectAutoOutdentKeyword("    case"), null);
    assert.equal(detectAutoOutdentKeyword("    case ")?.keyword, "case");
    assert.equal(detectAutoOutdentKeyword("    elseIf"), null);
    assert.equal(detectAutoOutdentKeyword("    elseIf ")?.keyword, "elseIf");
    assert.equal(detectAutoOutdentKeyword("    next")?.keyword, "next");
    assert.equal(detectAutoOutdentKeyword("    loop")?.keyword, "loop");
    assert.equal(detectAutoOutdentKeyword("    wend")?.keyword, "wend");
    assert.equal(detectAutoOutdentKeyword("    else")?.keyword, "else");
    assert.equal(detectAutoOutdentKeyword("    endIf")?.keyword, "endIf");
    assert.equal(detectAutoOutdentKeyword("    End Select")?.keyword, "endSelect");

    const caseDet = detectAutoOutdentKeyword("    case ");
    assert.ok(caseDet);
    assert.equal(editTouchesAutoOutdentKeyword(9, " ", caseDet), true);
    assert.equal(editTouchesAutoOutdentKeyword(1, "    ", caseDet), false);
    assert.equal(editTouchesAutoOutdentKeyword(10, "1", caseDet), false);

    assert.equal(isKeywordIdentifierContinuation("    nextItem", "next"), true);
    assert.equal(isKeywordIdentifierContinuation("    next数", "next"), true);
    assert.equal(isKeywordIdentifierContinuation("    next i", "next"), false);
    assert.equal(isKeywordIdentifierContinuation("    loopCount", "loop"), true);
    assert.equal(isKeywordIdentifierContinuation("    wendy", "wend"), true);
    assert.equal(isKeywordIdentifierContinuation("    elseValue", "else"), true);
    assert.equal(isKeywordIdentifierContinuation("    elseIfCount", "elseIf"), true);
    assert.equal(isKeywordIdentifierContinuation("    endIfCount", "endIf"), true);
    assert.equal(isKeywordIdentifierContinuation("    case数", "case"), true);

    const outside = [
      "Sub Test()",
      "    For i = 1 To 5: Next i",
      "    If True Then x = 1",
      "    next",
      "    loop",
      "    wend",
      "    else",
      "    endIf",
      "    End Select",
      "End Sub",
    ];
    assert.equal(hasEnclosingBlockForKeyword(outside, 3, "next"), false);
    assert.equal(hasEnclosingBlockForKeyword(outside, 4, "loop"), false);
    assert.equal(hasEnclosingBlockForKeyword(outside, 5, "wend"), false);
    assert.equal(hasEnclosingBlockForKeyword(outside, 6, "else"), false);
    assert.equal(hasEnclosingBlockForKeyword(outside, 7, "endIf"), false);
    assert.equal(hasEnclosingBlockForKeyword(outside, 8, "endSelect"), false);

    const inside = [
      "Sub Blocks()",
      "    For i = 1 To 10",
      "        For j = 1 To 5",
      "            Next j, i",
      "        next",
      "    For k = 1 To 3",
      "        next",
      "    Next k",
      "    Do While True",
      "        loop",
      "    Loop",
      "    While True",
      "        wend",
      "    Wend",
      "    If True Then",
      "        else",
      "        elseIf ",
      "        endIf",
      "    End If",
      "End Sub",
    ];
    // Line 4 follows `Next j, i` which closed both nested For loops -> no open For.
    assert.equal(hasEnclosingBlockForKeyword(inside, 4, "next"), false);
    assert.equal(hasEnclosingBlockForKeyword(inside, 6, "next"), true);
    assert.equal(hasEnclosingBlockForKeyword(inside, 9, "loop"), true);
    assert.equal(hasEnclosingBlockForKeyword(inside, 12, "wend"), true);
    assert.equal(hasEnclosingBlockForKeyword(inside, 15, "else"), true);
    assert.equal(hasEnclosingBlockForKeyword(inside, 16, "elseIf"), true);
    assert.equal(hasEnclosingBlockForKeyword(inside, 17, "endIf"), true);
  },
);

console.log(
  failed === 0 ? "\nselect-case-indent: all passed" : `\nselect-case-indent: ${failed} FAILED`,
);
process.exit(failed === 0 ? 0 : 1);
