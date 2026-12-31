// Unit tests for pure VBA completion line-prefix gates (#650).
//
// Exercises `isLineContinuationCursor`, `shouldSkipAutoTrigger`, `linePrefixIsInComment`, and
// `linePrefixIsInStringOrComment` directly in Node without Monaco.

import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  isLineContinuationCursor,
  linePrefixIsInComment,
  linePrefixIsInStringOrComment,
  shouldSkipAutoTrigger,
} = await importTsModule("src/completiongate.ts");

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

check(
  "detects standalone VBA line-continuation underscore in expression and declaration slots",
  () => {
    const positives = [
      'Const str As String = "text 1 " & _',
      'Const str As String = "text 1 " & _ ',
      'Const str As String = "text 1 " & _\t  ',
      'Const str As String = "text 1 " & _\u3000',
      'Const str As String = "text 1 " & _\u0019',
      'Const str As String = "text 1 " &_',
      "    x = 1 + _",
      '    MsgBox "Hello", _',
      '    MsgBox "Hello",_',
      "    s = _",
      "    Call Foo( _",
      "    Call Foo(_",
      "    Dim x As _",
      "    GoTo _",
      "    ActiveSheet. _",
      "    ActiveSheet._",
      "    _",
      "_",
      "    x = 1_",
      "    x = __",
      '    s = "open [" & _',
      '    s = "escaped ""quote"" [" & _',
      "    Me.[My Field] _",
      '    ? "text 1 " & _',
    ];
    for (const prefix of positives) {
      assert.equal(
        isLineContinuationCursor(prefix),
        true,
        `expected true for ${JSON.stringify(prefix)}`,
      );
    }
  },
);

check("preserves identifiers containing underscore, bracketed names, strings, and comments", () => {
  const negatives = [
    "",
    "    ",
    'Const str As String = "text 1 " & ',
    "    my_",
    "    Ten_",
    "    my_var",
    "    my__",
    "    x1_",
    "    my_ ",
    "    żółć_",
    "    集計_",
    "    ก้_",
    "    Me.my_",
    "    Me.[_",
    "    Me.[_Hidden",
    "    [_",
    '    s = "text 1 _',
    '    s = "text 1 _"',
    "    ' comment & _",
    "    x = 1 ' trailing & _",
    "    _t",
  ];
  for (const prefix of negatives) {
    assert.equal(
      isLineContinuationCursor(prefix),
      false,
      `expected false for ${JSON.stringify(prefix)}`,
    );
  }
});

check(
  "shouldSkipAutoTrigger suppresses triggers on line continuations, strings, and comments",
  () => {
    assert.equal(shouldSkipAutoTrigger('Const str As String = "text 1 " & _ ', " "), true);
    assert.equal(shouldSkipAutoTrigger("    x = 1 + _ ", " "), true);
    assert.equal(shouldSkipAutoTrigger('    s = "hello ', " "), true);
    assert.equal(shouldSkipAutoTrigger("    ' comment ", " "), true);
    assert.equal(shouldSkipAutoTrigger('    MsgBox "hi", ', " "), false);
    assert.equal(shouldSkipAutoTrigger("    #", "#"), false);
    assert.equal(shouldSkipAutoTrigger("    d = #", "#"), true);
    assert.equal(shouldSkipAutoTrigger("    Me.[", "["), false);
    assert.equal(shouldSkipAutoTrigger("    [", "["), true);
    assert.equal(shouldSkipAutoTrigger('    s = "Me.[', "["), true);
    assert.equal(shouldSkipAutoTrigger("    ' Me.[", "["), true);
  },
);

check("string and comment prefix helpers handle doubled quotes and brackets accurately", () => {
  assert.equal(linePrefixIsInStringOrComment("s = \"it's still open"), true);
  assert.equal(linePrefixIsInComment("s = \"it's still open"), false);
  assert.equal(linePrefixIsInStringOrComment('s = "escaped ""quote"""'), false);
  assert.equal(linePrefixIsInComment('s = "ok" \' now comment'), true);
  assert.equal(linePrefixIsInStringOrComment('s = "ok" \' now comment'), true);
});

check(
  "Rem comment prefix detection handles statement starts, line numbers, colons, and identifiers",
  () => {
    assert.equal(linePrefixIsInComment("    Rem "), true);
    assert.equal(linePrefixIsInComment("    rem\thello "), true);
    assert.equal(linePrefixIsInComment("100 Rem line numbered comment _"), true);
    assert.equal(linePrefixIsInComment("    x = 1 : Rem trailing comment "), true);
    assert.equal(isLineContinuationCursor("    Rem comment ending with _"), false);
    assert.equal(shouldSkipAutoTrigger("    Rem comment ", " "), true);
    assert.equal(shouldSkipAutoTrigger("    Rem Me.[", "["), true);
    // Typing `Rem` on the way to `Remark` or `Remove` (no trailing space yet) is NOT in a comment body.
    assert.equal(linePrefixIsInComment("    Rem"), false);
    assert.equal(linePrefixIsInComment("    Remark "), false);
    assert.equal(linePrefixIsInComment("    obj.Rem "), false);
    assert.equal(linePrefixIsInComment("    Call Rem "), false);
    assert.equal(linePrefixIsInComment('    s = "Rem inside string '), false);
    assert.equal(linePrefixIsInStringOrComment('    s = "Rem inside string '), true);
    assert.equal(linePrefixIsInComment("    [Rem "), false);
  },
);

console.log(failed === 0 ? "\ncompletion-gate: all passed" : `\ncompletion-gate: ${failed} FAILED`);
process.exit(failed === 0 ? 0 : 1);
