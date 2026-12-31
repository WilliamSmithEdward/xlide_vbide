import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const mod = await importTsModule("src/inlinevalues.ts");

// 1. Strip strings and comments without touching real identifiers
assert.equal(mod.stripVbaStringsAndComments('    x = "x in string" \' x in comment').trim(), "x =");
assert.equal(mod.stripVbaStringsAndComments("    y = 1 : Rem z = 2").trim(), "y = 1 :");
console.log("ok   stripVbaStringsAndComments ignores strings and comments");

// 2. Compute inline values scoped to enclosing procedure up to currentLine
const lines = [
  "Option Explicit",
  "Sub Other()",
  "    Dim x As Long: x = 999",
  "End Sub",
  "Sub Target(ByVal total As Long)",
  "    Dim label As String",
  '    label = "total"',
  "    Dim result As Long",
  "    result = total + 10",
  "    Debug.Print result",
  "End Sub",
];
const locals = [
  { expression: "total", value: "32", kind: "Long", depth: 0 },
  { expression: "label", value: '"total"', kind: "String", depth: 0 },
  { expression: "result", value: "42", kind: "Long", depth: 0 },
  { expression: "Me", value: "", kind: "Sheet1", depth: 0 },
  { expression: "Nested", value: "7", kind: "Long", depth: 1 },
];
const specs = mod.computeInlineValues(lines, 9, locals);
const byLine = new Map(specs.map((s) => [s.lineNumber, s.text]));

// Line 3 is in Other(), must NOT be annotated
assert.equal(byLine.has(3), false);
// Line 5 header mentions total
assert.equal(byLine.get(5), "  total = 32");
// Line 7 assigns label = "total" — "total" is inside string, so only label is annotated
assert.equal(byLine.get(7), '  label = "total"');
// Line 9 has both result and total
assert.equal(byLine.get(9), "  result = 42, total = 32");
// Line 10 is below currentLine (9), must NOT be annotated
assert.equal(byLine.has(10), false);
console.log(
  "ok   computeInlineValues scopes to active procedure up to currentLine and skips strings/comments/nested",
);

// 3. Member property with same name as local (e.g. wb.total) is not falsely matched
const dotSpecs = mod.computeInlineValues(["Sub P()", "    x = wb.total", "End Sub"], 2, locals);
assert.equal(dotSpecs.length, 0);
console.log("ok   computeInlineValues skips member access after dot");

// 4. Truncation & hover live value formatting
const longLocals = [
  { expression: "s", value: '"' + "a".repeat(60) + '"', kind: "String", depth: 0 },
];
const trunc = mod.computeInlineValues(["Sub P()", "    s = x", "End Sub"], 2, longLocals, 4, 12);
assert.equal(trunc[0].text.length <= 2 + 4 + 12, true);
assert.equal(trunc[0].text.endsWith("…"), true);
assert.equal(mod.formatHoverLiveValue("arr", "", "Variant(0 to 4)"), "arr = [Variant(0 to 4)]");
assert.equal(
  mod.formatHoverLiveValue("arr", "{...}", "Variant(0 to 4)"),
  "arr = {...}  ' Variant(0 to 4)",
);
assert.equal(mod.formatHoverLiveValue("n", "42", "Long"), "n = 42");
console.log("ok   inline value truncation and formatHoverLiveValue work cleanly");

// 5. Allocated array inline summaries and sentinel value filtering (#636)
assert.equal(mod.isAllocatedArrayType("Variant(0 to 0, 0 to 1)"), true);
assert.equal(mod.isAllocatedArrayType("Variant/Variant(0 to 0, 0 to 1)"), true);
assert.equal(mod.isAllocatedArrayType("Variant()"), false);
assert.equal(mod.isAllocatedArrayType("Collection/Collection"), false);

const arrayAndSentinelLines = [
  "Sub test999()",
  "    Dim myarray() As Variant",
  "    Dim bad As Variant",
  "    myarray = GetData()",
  "    bad = myarray(0, 0)",
  "End Sub",
];
const arraySpecs = mod.computeInlineValues(arrayAndSentinelLines, 5, [
  { expression: "myarray", value: "", kind: "Variant/Variant(0 to 0, 0 to 1)", depth: 0 },
  { expression: "bad", value: "<unavailable>", kind: "Variant", depth: 0 },
]);
const arrayByLine = new Map(arraySpecs.map((s) => [s.lineNumber, s.text]));
assert.equal(arrayByLine.get(4), "  myarray = [Variant(0 to 0, 0 to 1)]");
assert.equal(arrayByLine.get(5), "  myarray = [Variant(0 to 0, 0 to 1)]");
console.log(
  "ok   computeInlineValues surfaces allocated array bounds and skips debugger sentinels",
);

// 6. Break-mode localValue scope gating across procedures, modules, and Call Stack frames (#636)
const multiProcLines = [
  "Option Explicit",
  "Function GetTableData() As Variant",
  "    Dim myarray As Long",
  "    myarray = 1",
  "End Function",
  "Sub test999()",
  "    Dim myarray As Long",
  "    myarray = 424",
  "End Sub",
];
assert.equal(
  mod.isLineInActiveBreakScope(
    multiProcLines,
    8,
    8,
    "Bank_7_1.xlsm.ReadSQLData.test999",
    "ReadSQLData",
  ),
  true,
);
assert.equal(
  mod.isLineInActiveBreakScope(
    multiProcLines,
    4,
    8,
    "Bank_7_1.xlsm.ReadSQLData.test999",
    "ReadSQLData",
  ),
  false,
);
assert.equal(
  mod.isLineInActiveBreakScope(
    multiProcLines,
    8,
    null,
    "Bank_7_1.xlsm.ReadSQLData.test999",
    "Helper",
  ),
  false,
);
// Viewed Call Stack caller frame (`GetTableData` active in context even while currentLine is in `test999`)
assert.equal(
  mod.isLineInActiveBreakScope(
    multiProcLines,
    4,
    8,
    "Bank_7_1.xlsm.ReadSQLData.GetTableData",
    "ReadSQLData",
  ),
  true,
);
assert.equal(
  mod.isLineInActiveBreakScope(
    multiProcLines,
    8,
    8,
    "Bank_7_1.xlsm.ReadSQLData.GetTableData",
    "ReadSQLData",
  ),
  false,
);
console.log(
  "ok   isLineInActiveBreakScope blocks cross-procedure and cross-module localValue leaks",
);

// 7. resolveInlineValuesLine follows Call Stack frame switches without polluting frame 0 (#636)
assert.equal(
  mod.resolveInlineValuesLine(
    multiProcLines,
    8,
    "Bank_7_1.xlsm.ReadSQLData.test999",
    "ReadSQLData",
    { module: "ReadSQLData", procedure: "test999", line: 8 },
  ),
  8,
);
// Same-module Call Stack switch to GetTableData while yellow currentLine stays on test999 (line 8)
assert.equal(
  mod.resolveInlineValuesLine(
    multiProcLines,
    8,
    "Bank_7_1.xlsm.ReadSQLData.GetTableData",
    "ReadSQLData",
    { module: "ReadSQLData", procedure: "GetTableData", line: 4 },
  ),
  4,
);
// Same-module Call Stack switch when caller line is unknown clears inline values instead of annotating test999
assert.equal(
  mod.resolveInlineValuesLine(
    multiProcLines,
    8,
    "Bank_7_1.xlsm.ReadSQLData.GetTableData",
    "ReadSQLData",
    { module: "ReadSQLData", procedure: "GetTableData", line: null },
  ),
  null,
);
// Cross-module Call Stack switch (currentLine is null on caller module)
assert.equal(
  mod.resolveInlineValuesLine(
    multiProcLines,
    null,
    "Bank_7_1.xlsm.ReadSQLData.GetTableData",
    "ReadSQLData",
    { module: "ReadSQLData", procedure: "GetTableData", line: 4 },
  ),
  4,
);
// Unrelated open module tab renders no inline values
assert.equal(
  mod.resolveInlineValuesLine(
    multiProcLines,
    null,
    "Bank_7_1.xlsm.ReadSQLData.test999",
    "OtherModule",
    { module: "ReadSQLData", procedure: "test999", line: 8 },
  ),
  null,
);
console.log(
  "ok   resolveInlineValuesLine tracks active Call Stack frame without cross-frame leakage",
);

// Outer recursive Call Stack frame in the same procedure prefers activeFrame.line over leaf currentLine (#636)
const recursiveLines = [
  "Public Function Fact(ByVal n As Long) As Long",
  "    If n <= 1 Then",
  "        Fact = 1",
  "        Exit Function",
  "    End If",
  "    Fact = n * Fact(n - 1)",
  "End Function",
];
assert.equal(
  mod.resolveInlineValuesLine(recursiveLines, 3, "Book1.xlsm.Module1.Fact", "Module1", {
    module: "Module1",
    procedure: "Fact",
    line: 6,
  }),
  6,
);
console.log(
  "ok   resolveInlineValuesLine prefers outer recursive Call Stack frame line over leaf currentLine",
);
