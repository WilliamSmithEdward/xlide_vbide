import assert from "node:assert/strict";
import { importTsModule, importTsSource, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const {
  computeVbaFoldingRanges,
  extractVbaRegions,
  isVbaRegionEnd,
  isVbaRegionStart,
  nestOutlineSymbolsInRegions,
} = await importTsModule("src/vbafolding.ts");

// Basic marker recognition: case-insensitive, optional spaces, labels, Unicode labels, #region & Rem aliases (#550).
assert.equal(isVbaRegionStart("'@Region"), true);
assert.equal(isVbaRegionStart("'@Region Helper Functions"), true);
assert.equal(isVbaRegionStart("    ' @region 集計処理"), true);
assert.equal(isVbaRegionStart("'#region My Section"), true);
assert.equal(isVbaRegionStart("Rem @Region Legacy"), true);
assert.equal(isVbaRegionStart("Rem #region Legacy"), true);
assert.equal(isVbaRegionStart("'@RegionFoo"), false);
assert.equal(isVbaRegionStart("''@Region NotDoc"), false);

assert.equal(isVbaRegionEnd("'@End Region"), true);
assert.equal(isVbaRegionEnd("'@EndRegion"), true);
assert.equal(isVbaRegionEnd("  ' @end region Helpers"), true);
assert.equal(isVbaRegionEnd("'#endregion"), true);
assert.equal(isVbaRegionEnd("'#end region"), true);
assert.equal(isVbaRegionEnd("Rem @End Region"), true);
assert.equal(isVbaRegionEnd("'@EndRegionExtra"), false);

// Full scenario: module-level region spanning multiple procedures, nested regions,
// region inside procedure, Type/Enum, #If, comment block, and unclosed region safety.
const lines = [
  "Option Explicit", // 1
  "' Comment line 1", // 2
  "' Comment line 2", // 3
  "'@Region Declarations", // 4
  "Private Type MyRec", // 5
  "    Id As Long", // 6
  "End Type", // 7
  "'@End Region", // 8
  "", // 9
  "'@Region Helper Functions", // 10
  "Public Sub Main()", // 11
  "    '@Region Setup", // 12
  "    Dim x As Long", // 13
  "    '@Region Inner", // 14
  "    x = 1", // 15
  "    '@End Region", // 16
  "    '@End Region", // 17
  "End Sub", // 18
  "", // 19
  "Private Function Calc() As Long", // 20
  "    #If VBA7 Then", // 21
  "        Calc = 1", // 22
  "    #End If", // 23
  "End Function", // 24
  "'@End Region", // 25
  "", // 26
  "'#region Alt Syntax", // 27
  "Public Sub 集計()", // 28
  "    Debug.Print 1", // 29
  "End Sub", // 30
  "'#endregion", // 31
  "", // 32
  "'@Region Unclosed Should Not Break Sub", // 33
  "Sub StillFoldable()", // 34
  "    Dim y As Long", // 35
  "End Sub", // 36
];

const ranges = computeVbaFoldingRanges(lines);
const has = (start, end, kind) =>
  ranges.some((r) => r.start === start && r.end === end && r.kind === kind);

assert.ok(has(2, 3, "comment"), "multi-line comment block folds as comment");
assert.ok(has(4, 8, "region"), "module-level '@Region Declarations folds as region");
assert.ok(has(5, 7, undefined), "Type...End Type folds");
assert.ok(has(10, 25, "region"), "region spanning multiple procedures folds");
assert.ok(has(11, 18, undefined), "Main Sub folds");
assert.ok(has(12, 17, "region"), "outer nested region inside Sub folds");
assert.ok(has(14, 16, "region"), "inner nested region inside Sub folds");
assert.ok(has(20, 24, undefined), "Calc Function folds");
assert.ok(has(21, 23, undefined), "#If...#End If folds");
assert.ok(has(27, 31, "region"), "'#region / '#endregion folds as region");
assert.ok(has(28, 30, undefined), "Japanese Sub 集計 folds");
assert.ok(has(34, 36, undefined), "unclosed '@Region does not break following Sub folding");
assert.ok(!ranges.some((r) => r.start === 33), "unclosed '@Region produces no bogus range");

// Single-line procedures do not swallow subsequent code.
const singleLine = computeVbaFoldingRanges([
  "Sub OneLiner(): Dim a As Long: End Sub",
  "Sub RealSub()",
  "    Dim b As Long",
  "End Sub",
]);
assert.deepEqual(singleLine, [{ start: 2, end: 4 }]);

// Format Document preserves '@Region / '@End Region directives intact.
const { formatVba } = await importTsSource(`export { formatVba } from './src/format.ts';`, {
  alias: xlideSpecAlias,
  plugins: [stubMonacoPlugin()],
});
const formatted = formatVba(
  [
    "'@Region Helpers",
    "Sub Demo()",
    "'@Region Inner",
    "Dim x As Long",
    "'@End Region",
    "End Sub",
    "'@End Region",
  ].join("\n"),
);
assert.ok(formatted.includes("'@Region Helpers"));
assert.ok(formatted.includes("    '@Region Inner"));
assert.ok(formatted.includes("    '@End Region"));
assert.ok(formatted.endsWith("'@End Region"));

// Region extraction: labels, optional colon delimiter, unnamed regions, nested depths,
// and unclosed outer regions must NOT indent closed inner regions.
const extracted = extractVbaRegions(lines);
assert.deepEqual(extracted, [
  { label: "Declarations", startLine: 4, endLine: 8, depth: 0 },
  { label: "Helper Functions", startLine: 10, endLine: 25, depth: 0 },
  { label: "Setup", startLine: 12, endLine: 17, depth: 1 },
  { label: "Inner", startLine: 14, endLine: 16, depth: 2 },
  { label: "Alt Syntax", startLine: 27, endLine: 31, depth: 0 },
]);

const colonAndUnnamed = extractVbaRegions([
  "'@Region Unclosed Outer",
  "'@Region: Colon Label",
  "'@Region",
  "Dim x As Long",
  "'@End Region",
  "'@End Region",
]);
assert.deepEqual(colonAndUnnamed, [
  { label: "Colon Label", startLine: 2, endLine: 6, depth: 0 },
  { label: "", startLine: 3, endLine: 5, depth: 1 },
]);

// Outline symbol grouping: module-level regions wrap procedures/types, nested regions stay nested,
// procedure-internal regions nest inside their enclosing procedure and absorb inner locals,
// and modules with no regions pass through unchanged.
const sampleSymbols = [
  {
    name: "MyRec",
    kind: "Type",
    line: 5,
    endLine: 7,
    visibility: "Private",
    children: [{ name: "Id", kind: "Field", line: 6, endLine: 6 }],
  },
  {
    name: "Main",
    kind: "Sub",
    line: 11,
    endLine: 18,
    visibility: "Public",
    children: [{ name: "x", kind: "Local", line: 13, endLine: 13 }],
  },
  {
    name: "Calc",
    kind: "Function",
    line: 20,
    endLine: 24,
    visibility: "Private",
  },
  {
    name: "集計",
    kind: "Sub",
    line: 28,
    endLine: 30,
    visibility: "Public",
  },
  {
    name: "StillFoldable",
    kind: "Sub",
    line: 34,
    endLine: 36,
    children: [{ name: "y", kind: "Local", line: 35, endLine: 35 }],
  },
];

const nested = nestOutlineSymbolsInRegions(sampleSymbols, lines, "(unnamed region)");
assert.deepEqual(
  nested.map((n) => [n.kind, n.name]),
  [
    ["Region", "Declarations"],
    ["Region", "Helper Functions"],
    ["Region", "Alt Syntax"],
    ["Sub", "StillFoldable"],
  ],
);
assert.deepEqual(
  nested[0].children?.map((c) => [c.kind, c.name]),
  [["Type", "MyRec"]],
);
assert.deepEqual(
  nested[1].children?.map((c) => [c.kind, c.name]),
  [
    ["Sub", "Main"],
    ["Function", "Calc"],
  ],
);
// Main contains procedure-internal region Setup, which wraps Local x and nested region Inner!
const mainNode = nested[1].children[0];
assert.deepEqual(
  mainNode.children?.map((c) => [c.kind, c.name]),
  [["Region", "Setup"]],
);
const setupNode = mainNode.children[0];
assert.deepEqual(
  setupNode.children?.map((c) => [c.kind, c.name]),
  [
    ["Local", "x"],
    ["Region", "Inner"],
  ],
);
assert.deepEqual(
  nested[2].children?.map((c) => [c.kind, c.name]),
  [["Sub", "集計"]],
);

// Unnamed region uses the supplied localized fallback label.
const unnamedOutline = nestOutlineSymbolsInRegions(
  [{ name: "x", kind: "Variable", line: 4, endLine: 4 }],
  ["'@Region", "Dim a As Long", "'@Region", "Dim x As Long", "'@End Region", "'@End Region"],
  "(無名のリージョン)",
);
assert.equal(unnamedOutline[0].kind, "Region");
assert.equal(unnamedOutline[0].name, "(無名のリージョン)");
assert.equal(unnamedOutline[0].children[0].name, "(無名のリージョン)");
assert.equal(unnamedOutline[0].children[0].children[0].name, "x");

// Module with no regions returns symbols unchanged.
const plainSymbols = [{ name: "PlainSub", kind: "Sub", line: 1, endLine: 3 }];
assert.deepEqual(
  nestOutlineSymbolsInRegions(plainSymbols, ["Sub PlainSub()", "End Sub"], "(unnamed region)"),
  plainSymbols,
);

console.log("vbafolding.mjs: all assertions passed");
