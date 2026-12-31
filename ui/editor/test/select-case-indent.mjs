// Pure unit tests for Select Case / Case / End Select indentation resolution (#652).

import assert from "node:assert/strict";
import { importTsModule, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const {
  alignSelectCaseSnippetToCodeStyle,
  editTouchesSelectCaseKeyword,
  isCaseIdentifierContinuation,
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

console.log(
  failed === 0 ? "\nselect-case-indent: all passed" : `\nselect-case-indent: ${failed} FAILED`,
);
process.exit(failed === 0 ? 0 : 1);
