import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { alignAsKeywords, alignAsBlockAtLine, alignAsInTextEdits } =
  await importTsModule("src/alignas.ts");

// 1. Standard consecutive declarations align to column 29 (1-based)
const basic = [
  "Sub Demo()",
  "    Dim i As Long",
  "    Dim totalAmount As Double",
  "    Const MAX_ITEMS As Long = 100 ' cap",
  "End Sub",
].join("\n");
const basicOut = alignAsKeywords(basic);
const basicLines = basicOut.split("\n");
assert.equal(basicLines[1].indexOf("As"), 28, "Dim i As Long aligns to col 29 (0-based 28)");
assert.equal(basicLines[2].indexOf("As"), 28, "Dim totalAmount As Double aligns to col 29");
assert.equal(basicLines[3].indexOf("As"), 28, "Const MAX_ITEMS aligns to col 29");
assert.ok(basicLines[3].endsWith("= 100 ' cap"), "initializer and comment preserved");
assert.equal(alignAsKeywords(basicOut), basicOut, "idempotent");
console.log("ok   consecutive declarations align to column 29 and stay idempotent");

// 2. Long identifier shifts entire consecutive block right in 4-column increments (29 -> 33 -> 37)
const wide = ["    Dim x As Long", "    Dim veryLongIdentifierNameHere As String"].join("\n");
const wideOut = alignAsKeywords(wide).split("\n");
// "    Dim veryLongIdentifierNameHere" has length 34 -> min col = 36 -> next step above 29 (+4*2) = 37 (0-based 36)
assert.equal(wideOut[0].indexOf("As"), 36);
assert.equal(wideOut[1].indexOf("As"), 36);
console.log("ok   wide declarations shift block right in 4-column increments");

// 3. Multi-line procedure parameter lists and ReDim are left untouched (VBE7 strips extra spaces
//    before `As` in both on write, so padding them would break Monaco/VBE7 parity, #671).
const procAndRedim = [
  "Public Function Calc(ByVal amount As Double, _",
  "                     ByVal rate As Double, _",
  "                     Optional ByVal tax As Currency = 0) As Double",
  "    ReDim items(1 To 10) As String",
  "    ReDim Preserve otherItems(1 To 5) As Long",
  "End Function",
].join("\n");
assert.equal(
  alignAsKeywords(procAndRedim),
  procAndRedim,
  "multi-line procedure parameters and ReDim stay VBE7-canonical",
);
console.log("ok   multi-line procedure parameters and ReDim stay VBE7-canonical (#671)");

// 4. Type ... End Type fields align and multi-declaration comma lines are left untouched
const typeAndComma = [
  "Private Type Record",
  "    Id As Long",
  "    DisplayName As String",
  "End Type",
  "Dim a As Long, b As String",
].join("\n");
const typeOut = alignAsKeywords(typeAndComma).split("\n");
assert.equal(typeOut[1].indexOf("As"), 28);
assert.equal(typeOut[2].indexOf("As"), 28);
assert.equal(
  typeOut[4],
  "Dim a As Long, b As String",
  "comma-separated multi-declaration untouched",
);
console.log("ok   Type fields align and comma-separated multi-declarations are skipped");

// 5. East Asian fullwidth identifiers align visually (2 columns per CJK char)
const jp = ["    Dim a As Long", "    Dim 合計金額 As Double"].join("\n");
const jpOut = alignAsKeywords(jp).split("\n");
// "    Dim 合計金額" has 8 ASCII + 4 fullwidth (= 16 visual cols), so 28 - 16 = 12 spaces
assert.equal(jpOut[1], "    Dim 合計金額            As Double");
assert.equal(jpOut[0].indexOf("As"), 28);
console.log("ok   East Asian fullwidth identifiers align by visual display column");

// 6. Selection range only modifies lines inside [startLine..endLine]
const ranged = alignAsKeywords(basic, { startLine: 2, endLine: 2 }).split("\n");
assert.equal(ranged[1].indexOf("As"), 28);
assert.equal(ranged[2], "    Dim totalAmount As Double", "line outside selection untouched");
console.log("ok   selection range restricts alignment to selected lines");

// 7. alignAsBlockAtLine returns only the minimal changed block for non-intrusive Enter commit
const twoBlocks = [
  "Sub Demo()",
  "    Dim a As Long",
  "    Dim b As String",
  "",
  "    Dim c As Double",
  "End Sub",
].join("\n");
const patch = alignAsBlockAtLine(twoBlocks, 3);
assert.ok(patch);
assert.equal(patch.startLine, 2);
assert.equal(patch.endLine, 3);
assert.ok(!patch.text.includes("Dim c"), "second declaration block untouched");
console.log("ok   alignAsBlockAtLine scopes auto-alignment to the committed block only");

// 8. alignAsInTextEdits aligns Quick Fix variable declarations to column 29 and widens neighbor block (#505)
const applyOffsets = (src, edits) => {
  let out = src;
  for (const e of [...edits].sort((a, b) => b.start - a.start)) {
    out = out.slice(0, e.start) + e.text + out.slice(e.end);
  }
  return out;
};

const qfSource = ["Option Explicit", "Sub Demo()", "    x = 1", "End Sub"].join("\n");
const insertAt = qfSource.indexOf("    x = 1");
const qfEdits = [{ start: insertAt, end: insertAt, text: "    Dim x As Long\n" }];
const alignedQfEdits = alignAsInTextEdits(qfSource, qfEdits);
const qfResult = applyOffsets(qfSource, alignedQfEdits).split("\n");
assert.equal(qfResult[2].indexOf("As"), 28, "Quick Fix Dim x As Long aligns to col 29");
console.log("ok   alignAsInTextEdits aligns Quick Fix variable declaration to column 29 (#505)");

// 9. Quick Fix inserting a wide declaration into an existing block re-aligns the whole block in one edit
const existingBlock = [
  "Sub Demo()",
  "    Dim i                   As Long",
  "    veryLongVariableNameHere = 1",
  "End Sub",
].join("\n");
const blockInsertAt = existingBlock.indexOf("    veryLongVariableNameHere = 1");
const wideQfEdits = [
  {
    start: blockInsertAt,
    end: blockInsertAt,
    text: "    Dim veryLongVariableNameHere As Long\n",
  },
];
const alignedWideEdits = alignAsInTextEdits(existingBlock, wideQfEdits);
assert.equal(alignedWideEdits.length, 1, "combined into one atomic edit for single-step undo");
const wideResult = applyOffsets(existingBlock, alignedWideEdits).split("\n");
assert.equal(wideResult[1].indexOf("As"), 36, "existing Dim i shifts right to match wide neighbor");
assert.equal(wideResult[2].indexOf("As"), 36, "inserted wide Dim aligns to col 37");
console.log("ok   alignAsInTextEdits widens contiguous declaration block atomically (#505)");

// 10. Non-declaration Quick Fixes pass through untouched
const nonDeclSource = ["Sub Demo()", "    x = 1", "End Sub"].join("\n");
const optExplicit = [{ start: 0, end: 0, text: "Option Explicit\n\n" }];
assert.deepEqual(
  alignAsInTextEdits(nonDeclSource, optExplicit),
  optExplicit,
  "non-declaration Quick Fix unchanged",
);
console.log("ok   alignAsInTextEdits leaves non-declaration Quick Fixes untouched (#505)");

const aboveSrc = [
  "Option Explicit",
  "Sub Sample()",
  "    Dim a As Long",
  "    a = 1",
  "    b = 2",
  "End Sub",
].join("\r\n");
const bLineStart = aboveSrc.indexOf("    b = 2");
const alignedAbove = alignAsInTextEdits(aboveSrc, [
  { start: bLineStart, end: bLineStart, text: "    Dim b As Long\r\n" },
]);
assert.equal(alignedAbove.length, 1);
const aboveResult =
  aboveSrc.slice(0, alignedAbove[0].start) +
  alignedAbove[0].text +
  aboveSrc.slice(alignedAbove[0].end);
assert.ok(aboveResult.includes("    Dim b                   As Long\r\n    b = 2"));
console.log(
  "ok   alignAsInTextEdits aligns above-usage Dim without altering the usage line (#540)",
);

// 11. Compact mode aligns tightly to longest prefix in block instead of column 29 (#570)
const compactSrc = ["Sub Demo()", "    Dim i As Long", "    longCounter = 1", "End Sub"].join("\n");
const compactInsertAt = compactSrc.indexOf("    longCounter = 1");
const compactEdits = alignAsInTextEdits(
  compactSrc,
  [{ start: compactInsertAt, end: compactInsertAt, text: "    Dim longCounter As Long\n" }],
  { style: "compact", minGap: 1 },
);
const compactOut = applyOffsets(compactSrc, compactEdits).split("\n");
assert.equal(compactOut[1], "    Dim i           As Long");
assert.equal(compactOut[2], "    Dim longCounter As Long");
console.log("ok   alignAsInTextEdits honors compact block style for Quick Fix (#570)");

// 12. Continued declarations (`Dim x As _\n    String`) stay grouped with adjacent Dims below (#671)
const contWideFirst = [
  "Sub Demo()",
  "    Dim veryLongVariableNameHere As _",
  "        String",
  "    Dim shortName As Long",
  "    Dim otherName As Double",
  "End Sub",
].join("\n");
const contWideOut = alignAsKeywords(contWideFirst).split("\n");
assert.equal(contWideOut[1].indexOf("As"), 36, "wide continued Dim aligns to stepped col 37");
assert.equal(contWideOut[3].indexOf("As"), 36, "Dim below continued Dim shares col 37");
assert.equal(contWideOut[4].indexOf("As"), 36, "subsequent Dim shares col 37");
assert.equal(alignAsKeywords(contWideOut.join("\n")), contWideOut.join("\n"), "idempotent");

const contShortFirst = [
  "Sub Demo()",
  "    Dim a As _",
  "        String",
  "    Dim veryLongVariableNameHere As Long",
  "    Dim b As Double",
  "End Sub",
].join("\n");
const contShortOut = alignAsKeywords(contShortFirst).split("\n");
assert.equal(contShortOut[1].indexOf("As"), 36, "short continued Dim aligns with wide Dim below");
assert.equal(contShortOut[3].indexOf("As"), 36);
assert.equal(contShortOut[4].indexOf("As"), 36);

// Multi-variable continued Dim (`Dim a As _\n    Long, b As String`) is skipped without breaking others.
const contMultiVar = [
  "Sub Demo()",
  "    Dim a As _",
  "        Long, b As String",
  "    Dim c As Long",
  "End Sub",
].join("\n");
const contMultiOut = alignAsKeywords(contMultiVar).split("\n");
assert.equal(contMultiOut[1], "    Dim a As _", "multi-variable continued Dim untouched");
assert.equal(contMultiOut[3].indexOf("As"), 28, "single Dim below aligns normally");
console.log(
  "ok   continued Dim declarations stay grouped with adjacent declarations in column mode (#671)",
);

// 13. alignAsBlockAtLine ignores non-declaration lines (e.g. Sub headers with `ByVal x As Long`)
//     and respects `maxEndLine` so Enter commits never mutate declarations below the caret (#673).
const headerAndDims = [
  "Public Sub Probe(ByVal mode As Long)",
  "    Dim a As Long",
  "    Dim curvar As Double",
  "    Dim untouchedBelow As String",
  "End Sub",
].join("\n");
assert.equal(
  alignAsBlockAtLine(headerAndDims, 1, { style: "column", maxEndLine: 1 }),
  null,
  "Sub header with ByVal ... As Long must not trigger block alignment on Dims below",
);
const boundedPatch = alignAsBlockAtLine(headerAndDims, 3, { style: "column", maxEndLine: 3 });
assert.ok(boundedPatch, "bounded Enter patch aligns declarations at/above line 3");
assert.equal(boundedPatch.startLine, 2);
assert.equal(boundedPatch.endLine, 3, "must not rewrite declarations below maxEndLine");
assert.ok(!boundedPatch.text.includes("untouchedBelow"), "declaration below caret stays untouched");
console.log(
  "ok   alignAsBlockAtLine skips Sub headers and honors maxEndLine on Enter commits (#673)",
);
