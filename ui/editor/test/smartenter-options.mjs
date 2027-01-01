import assert from "node:assert/strict";
import { importTsModule, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const mod = await importTsModule("src/smartenteroptions.ts", {
  alias: xlideSpecAlias,
});

// 1. Omit loop variable name on Next
assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "Next i" }, false), {
  endKeyword: "Next i",
});
assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "Next i" }, true), {
  endKeyword: "Next",
});
assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "Next cell" }, true), {
  endKeyword: "Next",
});
assert.deepEqual(mod.applyNextVariableOption({ endKeyword: "End If" }, true), {
  endKeyword: "End If",
});
console.log(
  "ok   applyNextVariableOption strips loop variable only when enabled and on Next <var>",
);

// 2. Detect standalone On Error Resume Next
assert.equal(mod.isOnErrorResumeNextLine("    On Error Resume Next"), true);
assert.equal(mod.isOnErrorResumeNextLine("on   error   resume   next"), true);
assert.equal(mod.isOnErrorResumeNextLine("On Error Resume Next : Foo"), false);
assert.equal(mod.isOnErrorResumeNextLine("On Error GoTo Handler"), false);
assert.equal(mod.isOnErrorResumeNextLine("On Error GoTo 0"), false);
console.log("ok   isOnErrorResumeNextLine matches standalone On Error Resume Next lines");

// 3. Detect existing On Error GoTo 0 ahead in the same procedure
const withExisting = [
  "Sub Demo()",
  "    On Error Resume Next",
  "    ",
  "    x = 1 / 0",
  "    On Error GoTo 0",
  "End Sub",
];
assert.equal(mod.isOnErrorGoto0Ahead(withExisting, 1), true);

const withoutExisting = [
  "Sub Demo()",
  "    On Error Resume Next",
  "    ",
  "    x = 1 / 0",
  "End Sub",
  "Sub Other()",
  "    On Error GoTo 0",
  "End Sub",
];
assert.equal(mod.isOnErrorGoto0Ahead(withoutExisting, 1), false);

const followedByAnotherResumeNext = [
  "Sub Demo()",
  "    On Error Resume Next",
  "    ",
  "    On Error Resume Next",
  "    On Error GoTo 0",
  "End Sub",
];
assert.equal(mod.isOnErrorGoto0Ahead(followedByAnotherResumeNext, 1), false);
console.log(
  "ok   isOnErrorGoto0Ahead scopes search to current procedure and stops at next On Error Resume Next",
);

// 4. Insertion preserves indentation and places caret on the blank line above On Error GoTo 0
const ins = mod.buildOnErrorGoto0Insertion("    On Error Resume Next", "\r\n");
assert.deepEqual(ins, {
  replacementText: "    \r\n    On Error GoTo 0",
  bodyText: "    ",
  bodyLineOffset: 0,
});
console.log(
  "ok   buildOnErrorGoto0Insertion preserves indentation and inserts blank line + On Error GoTo 0",
);

// 5. Comfy Smart Enter padding lines keep body indentation (#524)
const comfyRaw = {
  replacementText: "\r\n        \r\n\r\n    End If",
  bodyText: "        ",
  bodyLineOffset: 1,
};
const comfyIndented = mod.indentComfyPaddingLines(comfyRaw, "\r\n");
assert.equal(comfyIndented.replacementText, "        \r\n        \r\n        \r\n    End If");
assert.equal(comfyIndented.bodyLineOffset, 1);

const compactRaw = {
  replacementText: "        \r\n    End If",
  bodyText: "        ",
  bodyLineOffset: 0,
};
assert.equal(mod.indentComfyPaddingLines(compactRaw, "\r\n"), compactRaw);
console.log("ok   indentComfyPaddingLines indents empty padding lines in comfy blocks (#524)");

// 6. VBA indentationRules keep consecutive Select Case / If / #If clauses aligned (#524)
const vbaMod = await importTsModule("src/vba.ts", {
  alias: xlideSpecAlias,
  plugins: [
    stubMonacoPlugin({
      contents: "export const languages = { IndentAction: { None: 0, Indent: 1 } };",
    }),
  ],
});
const { increaseIndentPattern, decreaseIndentPattern } =
  vbaMod.vbaLanguageConfiguration.indentationRules;

for (const line of [
  "    Select Case x",
  "    Case 1",
  "    Case 1, 2 ' comment",
  "    Case Else",
  "    If x > 0 Then",
  "    ElseIf x < 0 Then",
  "    Else",
  "    Else ' fallback",
  "    #If VBA7 Then",
  "    #ElseIf Win64 Then",
  "    #Else",
]) {
  assert.equal(
    increaseIndentPattern.test(line),
    true,
    `expected increaseIndentPattern to match: ${line}`,
  );
}
for (const line of [
  "    Case 1",
  "    Case Else",
  "    End Select",
  "    ElseIf x < 0 Then",
  "    Else",
  "    End If",
  "    EndIf",
  "    #ElseIf Win64 Then",
  "    #Else",
  "    #End If",
  "    #EndIf",
]) {
  assert.equal(
    decreaseIndentPattern.test(line),
    true,
    `expected decreaseIndentPattern to match: ${line}`,
  );
}
// Ensure single-line If and identifier-prefixed names do not falsely trigger.
assert.equal(increaseIndentPattern.test("    If x > 0 Then y = 1"), false);
assert.equal(decreaseIndentPattern.test("    EndIfCount = 1"), false);
console.log(
  "ok   vbaLanguageConfiguration indentationRules keep consecutive Case/Else/ElseIf/#Else clauses aligned (#524)",
);

// 7. Snippet blank padding lines keep enclosing block indentation (#537)
assert.equal(
  mod.indentSnippetBlankLines("If ${1:condition} Then\n\n    $0\n\nEnd If"),
  "If ${1:condition} Then\n    \n    $0\n    \nEnd If",
);
assert.equal(
  mod.indentSnippetBlankLines("If ${1:condition} Then\n\n    $2\n\nElse\n\n    $0\n\nEnd If"),
  "If ${1:condition} Then\n    \n    $2\n    \nElse\n    \n    $0\n    \nEnd If",
);
assert.equal(
  mod.indentSnippetBlankLines("Sub ${1:Name}($2)\n\n    $0\n\nEnd Sub"),
  "Sub ${1:Name}($2)\n    \n    $0\n    \nEnd Sub",
);
assert.equal(
  mod.indentSnippetBlankLines(
    "Select Case ${1:expr}\n\n    Case ${2:v}\n\n        $0\n\nEnd Select",
  ),
  "Select Case ${1:expr}\n    \n    Case ${2:v}\n        \n        $0\n        \nEnd Select",
);
assert.equal(
  mod.indentSnippetBlankLines(
    "With ${1:ws}\n    .Cells(1, 1) = 1\n\n    .Cells(2, 1) = 2\nEnd With",
  ),
  "With ${1:ws}\n    .Cells(1, 1) = 1\n    \n    .Cells(2, 1) = 2\nEnd With",
);
assert.equal(
  mod.indentSnippetBlankLines("CleanExit:\n    Exit Sub\n\nErrHandler:\n    Resume CleanExit"),
  "CleanExit:\n    Exit Sub\n\nErrHandler:\n    Resume CleanExit",
);
console.log("ok   indentSnippetBlankLines indents interior blank padding lines in snippets (#537)");

// 8. One-way For -> Next loop iterator sync (#574)
assert.equal(mod.isForLoopOpenerLine("    For Each ctrl In fields"), true);
assert.equal(mod.isForLoopOpenerLine("    For i = 1 To 10"), true);
assert.equal(mod.isForLoopOpenerLine("\u3000For Each item In items"), true);
assert.equal(mod.isForLoopOpenerLine("    Next ctrl"), false);
assert.equal(mod.isForLoopOpenerLine("    Next"), false);
assert.equal(mod.isForLoopOpenerLine("    FormatValue = 1"), false);
assert.equal(mod.isForLoopOpenerLine("    ForEachItem = 2"), false);

// Deleting `ctrl` from `Next ctrl` (from end or start) or typing onto bare `Next` never rewrites `For Each`.
for (const nextText of [
  "Next ctr",
  "Next ct",
  "Next c",
  "Next trl",
  "Next rl",
  "Next l",
  "Next x",
]) {
  const src = `For Each ctrl In fields\r\n${nextText}`;
  const endOffset = src.length;
  const startOfIdentOffset = src.indexOf(nextText) + "Next ".length;
  assert.equal(
    mod.resolveForLoopIteratorSyncEdit(src, endOffset),
    undefined,
    `editing '${nextText}' at end must not rewrite For Each`,
  );
  assert.equal(
    mod.resolveForLoopIteratorSyncEdit(src, startOfIdentOffset),
    undefined,
    `editing '${nextText}' at start must not rewrite For Each`,
  );
}

// Editing the iterator on `For Each` or numeric `For` still syncs an explicit matching `Next <var>`.
const forEachSrc = "Sub Demo()\r\n    For Each item In fields\r\n    Next ctrl\r\nEnd Sub";
const forEachOffset = forEachSrc.indexOf("item") + "item".length;
const forEachEdit = mod.resolveForLoopIteratorSyncEdit(forEachSrc, forEachOffset);
assert.ok(forEachEdit, "For Each edit should sync explicit Next ctrl");
assert.equal(
  forEachSrc.slice(0, forEachEdit.span.start) +
    forEachEdit.newText +
    forEachSrc.slice(forEachEdit.span.end),
  "Sub Demo()\r\n    For Each item In fields\r\n    Next item\r\nEnd Sub",
);

const numForSrc = "Sub Demo()\n    For idx = 1 To 5\n    Next i ' tail\nEnd Sub";
const numForOffset = numForSrc.indexOf("idx") + "idx".length;
const numForEdit = mod.resolveForLoopIteratorSyncEdit(numForSrc, numForOffset);
assert.ok(numForEdit, "Numeric For edit should sync explicit Next i and preserve comment");
assert.equal(
  numForSrc.slice(0, numForEdit.span.start) +
    numForEdit.newText +
    numForSrc.slice(numForEdit.span.end),
  "Sub Demo()\n    For idx = 1 To 5\n    Next idx ' tail\nEnd Sub",
);

// Editing `For Each` leaves bare `Next` and multi-variable `Next j, i` untouched.
const bareNextSrc = "For Each item In fields\r\nNext";
assert.equal(
  mod.resolveForLoopIteratorSyncEdit(bareNextSrc, bareNextSrc.indexOf("item") + 4),
  undefined,
);
const multiNextSrc = "For outer = 1 To 2\n    For inner = 1 To 3\n    Next inner, outer";
assert.equal(
  mod.resolveForLoopIteratorSyncEdit(multiNextSrc, multiNextSrc.indexOf("inner") + 5),
  undefined,
);

// Nested loops and non-ASCII identifiers stay one-way and accurately paired.
const unicodeSrc = "For Each 項目2 In 一覧\n    Next 項目";
const uniEdit = mod.resolveForLoopIteratorSyncEdit(
  unicodeSrc,
  unicodeSrc.indexOf("項目2") + "項目2".length,
);
assert.ok(uniEdit, "Non-ASCII For Each edit should sync explicit Next");
assert.equal(
  unicodeSrc.slice(0, uniEdit.span.start) + uniEdit.newText + unicodeSrc.slice(uniEdit.span.end),
  "For Each 項目2 In 一覧\n    Next 項目2",
);
const unicodeNextEdited = "For Each 項目 In 一覧\n    Next 項";
assert.equal(
  mod.resolveForLoopIteratorSyncEdit(unicodeNextEdited, unicodeNextEdited.length),
  undefined,
);
console.log(
  "ok   resolveForLoopIteratorSyncEdit syncs For -> Next only and never rewrites For when editing Next (#574)",
);

// 9. Multi-line VBA continuations (` _`) never staircase on Enter, Paste, or Reindent Lines (#671)
{
  const rules = vbaMod.vbaLanguageConfiguration.onEnterRules;
  // No unconditional `beforeText: _ -> Indent` rule may exist (it breaks Paste & Reindent Lines).
  assert.equal(
    rules.some(
      (r) =>
        !r.previousLineText &&
        r.action.indentAction === 1 &&
        r.beforeText.test("    ByVal tDataSourceArr As Variant, _"),
    ),
    false,
    "onEnterRules must not unconditionally indent continuation lines lacking previousLineText",
  );
  // First rule keeps line 2+ continuations at IndentAction.None when previous line ended with ` _`.
  assert.equal(rules[0].previousLineText.test("Private Function Foo(a As Long, _"), true);
  assert.equal(rules[0].beforeText.test("    ByVal b As Variant, _"), true);
  assert.equal(rules[0].action.indentAction, 0);

  // resolveContinuationEnterPlan: 3-line wrapped Function signature (exact #671 repro)
  const wrappedFunc = [
    "Private Function BatchUpdateData(ByVal tableName As String, _",
    "    ByVal tDataSourceArr As Variant, _",
    "    ByVal skipItem As Variant) As String",
  ];
  assert.deepEqual(mod.resolveContinuationEnterPlan(wrappedFunc, 0, "    "), {
    kind: "continue",
    targetIndent: "    ",
    alreadyContinuing: false,
  });
  assert.deepEqual(mod.resolveContinuationEnterPlan(wrappedFunc, 1, "    "), {
    kind: "continue",
    targetIndent: "    ",
    alreadyContinuing: true,
  });
  const finishFunc = mod.resolveContinuationEnterPlan(wrappedFunc, 2, "    ");
  assert.equal(finishFunc?.kind, "finish");
  assert.equal(finishFunc?.logicalStartIndex, 0);
  assert.equal(finishFunc?.baseIndent, "");
  assert.ok(
    finishFunc?.logicalStripped.includes("Private Function BatchUpdateData") &&
      finishFunc?.logicalStripped.includes("ByVal skipItem As Variant) As String"),
  );

  // Visually paren-aligned parameter list preserves col-33 on line 2+ and resets baseIndent to "" on finish
  const alignedFunc = [
    "Private Function BatchUpdateData(ByVal tableName As String, _",
    "                                 ByVal tDataSourceArr As Variant, _",
    "                                 ByVal skipItem As Variant) As String",
  ];
  assert.deepEqual(mod.resolveContinuationEnterPlan(alignedFunc, 1, "    "), {
    kind: "continue",
    targetIndent: "                                 ",
    alreadyContinuing: true,
  });
  assert.equal(mod.resolveContinuationEnterPlan(alignedFunc, 2, "    ")?.baseIndent, "");

  // Plain continued assignment indents once (4 -> 8), keeps 8 on line 2, and finishes back at baseIndent 4
  const assignLines = [
    "Sub Demo()",
    '    x = "a" & _',
    '        "b" & _',
    '        "c"',
    "End Sub",
  ];
  assert.deepEqual(mod.resolveContinuationEnterPlan(assignLines, 1, "    "), {
    kind: "continue",
    targetIndent: "        ",
    alreadyContinuing: false,
  });
  assert.deepEqual(mod.resolveContinuationEnterPlan(assignLines, 2, "    "), {
    kind: "continue",
    targetIndent: "        ",
    alreadyContinuing: true,
  });
  assert.equal(mod.resolveContinuationEnterPlan(assignLines, 3, "    ")?.baseIndent, "    ");

  // Carried comments (`' note _`) and strings containing `_` are never treated as code continuations
  const commentLines = ["Sub Demo()", "    ' note _", "    second _", "    third", "End Sub"];
  assert.equal(mod.resolveContinuationEnterPlan(commentLines, 1, "    "), null);
  assert.equal(mod.resolveContinuationEnterPlan(commentLines, 2, "    "), null);
  assert.equal(mod.resolveContinuationEnterPlan(commentLines, 3, "    "), null);
  assert.equal(mod.resolveContinuationEnterPlan(['    s = "hello _"'], 0, "    "), null);
}
console.log(
  "ok   resolveContinuationEnterPlan and onEnterRules keep multi-line continuations flat without staircasing (#671)",
);
