import assert from "node:assert/strict";
import { diffInlineSegments, formatUnifiedDiff } from "../src/diffview.ts";

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log(`ok   ${name}`);
}

test("identical lines produce a single unchanged segment", () => {
  const { left, right } = diffInlineSegments("Dim x As Long", "Dim x As Long");
  assert.deepEqual(left, [{ text: "Dim x As Long", changed: false }]);
  assert.deepEqual(right, [{ text: "Dim x As Long", changed: false }]);
});

test("single identifier replacement highlights only the changed token", () => {
  const { left, right } = diffInlineSegments('If name = "" Then', "If name = vbNullString Then");
  assert.deepEqual(left, [
    { text: "If name = ", changed: false },
    { text: '""', changed: true },
    { text: " Then", changed: false },
  ]);
  assert.deepEqual(right, [
    { text: "If name = ", changed: false },
    { text: "vbNullString", changed: true },
    { text: " Then", changed: false },
  ]);
});

test("multiple edits in one line keep unchanged middle context", () => {
  const { left, right } = diffInlineSegments(
    "Public Sub Foo(ByVal a As Integer)",
    "Private Sub Foo(ByRef a As Long)",
  );
  assert.equal(left.map((s) => s.text).join(""), "Public Sub Foo(ByVal a As Integer)");
  assert.equal(right.map((s) => s.text).join(""), "Private Sub Foo(ByRef a As Long)");
  assert.deepEqual(
    left.filter((s) => s.changed).map((s) => s.text),
    ["Public", "ByVal", "Integer"],
  );
  assert.deepEqual(
    right.filter((s) => s.changed).map((s) => s.text),
    ["Private", "ByRef", "Long"],
  );
});

test("pure insertion and pure deletion highlight only the added or removed span", () => {
  const ins = diffInlineSegments("Sub Run()", "Public Sub Run()");
  assert.deepEqual(ins.left, [{ text: "Sub Run()", changed: false }]);
  assert.deepEqual(ins.right, [
    { text: "Public ", changed: true },
    { text: "Sub Run()", changed: false },
  ]);

  const del = diffInlineSegments("Dim x As Long ' old", "Dim x As Long");
  assert.deepEqual(del.left, [
    { text: "Dim x As Long", changed: false },
    { text: " ' old", changed: true },
  ]);
  assert.deepEqual(del.right, [{ text: "Dim x As Long", changed: false }]);
});

test("very long differing lines stay bounded and preserve exact text", () => {
  const leftLine = "x = " + Array.from({ length: 120 }, (_, i) => `a${i}`).join(" + ");
  const rightLine = "x = " + Array.from({ length: 120 }, (_, i) => `b${i}`).join(" + ");
  const { left, right } = diffInlineSegments(leftLine, rightLine);
  assert.equal(left.map((s) => s.text).join(""), leftLine);
  assert.equal(right.map((s) => s.text).join(""), rightLine);
  assert.equal(left[0].changed, false);
  assert.equal(left[0].text, "x = ");
  assert.equal(left[1].changed, true);
});

test("formatUnifiedDiff produces standard unified lines", () => {
  const text = formatUnifiedDiff("Module1", [
    {
      leftNumber: 1,
      rightNumber: 1,
      left: "Option Explicit",
      right: "Option Explicit",
      kind: "equal",
    },
    { leftNumber: 2, rightNumber: 2, left: 'x = ""', right: "x = vbNullString", kind: "changed" },
  ]);
  assert.equal(
    text,
    [
      "--- Module1 (before)",
      "+++ Module1 (after)",
      " Option Explicit",
      '-x = ""',
      "+x = vbNullString",
    ].join("\n"),
  );
});

test("non-BMP surrogate pairs are not split across inline diff spans", () => {
  const { left, right } = diffInlineSegments("'TODO 😀", "'TODO 😃");
  assert.deepEqual(left, [
    { text: "'TODO ", changed: false },
    { text: "😀", changed: true },
  ]);
  assert.deepEqual(right, [
    { text: "'TODO ", changed: false },
    { text: "😃", changed: true },
  ]);
});

test("Unicode identifiers and non-English comments diff as whole word tokens", () => {
  const { left, right } = diffInlineSegments(
    "' 売上合計 Prüfung ошибка",
    "' 売上累計 Prüfung запись",
  );
  assert.deepEqual(left, [
    { text: "' ", changed: false },
    { text: "売上合計", changed: true },
    { text: " Prüfung ", changed: false },
    { text: "ошибка", changed: true },
  ]);
  assert.deepEqual(right, [
    { text: "' ", changed: false },
    { text: "売上累計", changed: true },
    { text: " Prüfung ", changed: false },
    { text: "запись", changed: true },
  ]);
});

console.log(`\n${passed}/${passed} passed`);
