// The MDX editor's pure parts, tested by calling them: the lexer, the checks behind the squiggles
// (against a cube shaped like a workbook's Data Model, as MDSCHEMA reports it), completion's and
// signature help's context, the set tab names, and the formatter.

import assert from "node:assert/strict";
import path from "node:path";
import { fileURLToPath } from "node:url";
import esbuild from "esbuild";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

async function loadModule(relPath) {
  const built = await esbuild.build({
    entryPoints: [path.join(root, relPath)],
    bundle: true,
    write: false,
    format: "esm",
    platform: "node",
    target: "node22",
    // The store reads the native preference store; tests have none.
    external: ["monaco-editor/*"],
  });
  return import(`data:text/javascript;base64,${Buffer.from(built.outputFiles[0].text, "utf8").toString("base64")}`);
}

const lexer = await loadModule("src/mdx/mdxLexer.ts");
const analysis = await loadModule("src/mdx/mdxAnalysis.ts");
const format = await loadModule("src/mdx/mdxFormat.ts");

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log(`ok   ${name}`);
}

const level = (name, uniqueName) => ({ name, uniqueName });
const cube = {
  cube: "Model",
  dimensions: [{ name: "Measures", uniqueName: "[Measures]" }, { name: "Sales", uniqueName: "[Sales]" }],
  hierarchies: [
    { dimension: "[Sales]", name: "Region", uniqueName: "[Sales].[Region]", levels: [level("(All)", "[Sales].[Region].[(All)]"), level("Region", "[Sales].[Region].[Region]")] },
    { dimension: "[Sales]", name: "Product", uniqueName: "[Sales].[Product]", levels: [level("(All)", "[Sales].[Product].[(All)]"), level("Product", "[Sales].[Product].[Product]")] },
  ],
  measures: [
    { name: "Total Amount", uniqueName: "[Measures].[Total Amount]", visible: true },
    { name: "__XL_Count Sales", uniqueName: "[Measures].[__XL_Count Sales]", visible: false },
  ],
};
const form = (name, parameters, calledOn = null) => ({ name, parameters, calledOn, group: "Set" });
const functions = new Map([
  ["TOPCOUNT", [form("TOPCOUNT", "«Set», «Count»[, «Numeric Expression»]")]],
  ["CROSSJOIN", [form("CROSSJOIN", "«Set1», «Set2»")]],
  ["CHILDREN", [form("CHILDREN", "(none)", "«Member»")]],
  ["MEMBERS", [form("MEMBERS", "(none)", "«Level»"), form("MEMBERS", "(none)", "«Hierarchy»"), form("MEMBERS", "«String»")]],
  ["DESCENDANTS", [form("DESCENDANTS", "«Member»[, «Level»[, «Desc_flags»]]"), form("DESCENDANTS", "«Set»[, «Distance»[, «Desc_flags»]]")]],
]);
const queryCtx = { cube, functions, kind: "query" };
const setCtx = { cube, functions, kind: "set", sets: ["[Top Two]"] };
const problems = (text, ctx = queryCtx) => analysis.analyzeMdx(text, ctx).problems;
const errors = (text, ctx) => problems(text, ctx).filter((one) => one.severity === "error").map((one) => one.message);
const warnings = (text, ctx) => problems(text, ctx).filter((one) => one.severity === "warning").map((one) => one.message);

// ---- the lexer ----

test("a path's brackets, dots and keys are tokens of their own", () => {
  const kinds = lexer.significantMdx(lexer.lexMdx("[Sales].[Region].&[North].Children")).map((one) => one.kind);
  assert.deepEqual(kinds, ["bracket", "dot", "bracket", "dot", "amp", "bracket", "dot", "ident"]);
});

test("]] in a name is a bracket, and an open name is marked", () => {
  const [one] = lexer.lexMdx("[A]]B]");
  assert.equal(one.value, "A]B");
  const open = lexer.lexMdx("[Sales].[Reg");
  assert.equal(open[open.length - 1].unterminated, true);
});

test("comments of all three kinds, and strings in either quote", () => {
  const kinds = lexer.lexMdx("-- a\n// b\n/* c */ 'x' \"y\"").filter((one) => one.kind !== "space").map((one) => one.kind);
  assert.deepEqual(kinds, ["comment", "comment", "comment", "string", "string"]);
});

test("a range's colon is an operator", () => {
  const ops = lexer.lexMdx("[Sales].[Region].&[A]:[Sales].[Region].&[B]").filter((one) => one.kind === "operator").map((one) => one.text);
  assert.deepEqual(ops, [":"]);
});

// ---- the checks ----

test("a good query has no problems", () => {
  assert.deepEqual(problems("SELECT {[Measures].[Total Amount]} ON COLUMNS, NON EMPTY [Sales].[Region].[Region].Members ON ROWS FROM [Model]"), []);
});

test("a measure the cube does not have is an error", () => {
  assert.deepEqual(errors("SELECT [Measures].[Total Amt] ON 0 FROM [Model]"), ["The cube has no measure [Total Amt]."]);
});

test("a measure the query defines is known", () => {
  assert.deepEqual(errors("WITH MEMBER [Measures].[Twice] AS [Measures].[Total Amount] * 2 SELECT [Measures].[Twice] ON 0 FROM [Model]"), []);
});

test("a hierarchy its dimension does not have is an error that names the ones it has", () => {
  const [message] = errors("SELECT [Sales].[Regio].Members ON 0 FROM [Model]");
  assert.match(message, /no hierarchy \[Regio\]; it has \[Region\], \[Product\]/);
});

test("a cube other than [Model] is an error", () => {
  assert.deepEqual(errors("SELECT {} ON 0 FROM [Adventure Works]"), ["The Data Model's cube is [Model]; there is no cube [Adventure Works]."]);
});

test("an unknown function is only a warning (VBA's run too)", () => {
  assert.deepEqual(errors("SELECT {} ON 0 FROM [Model] WHERE (Lefty(1))"), []);
  assert.equal(warnings("SELECT {} ON 0 FROM [Model] WHERE (Lefty(1))").length, 1);
});

test("an unknown method is a warning, a known one is not", () => {
  assert.deepEqual(warnings("[Sales].[Region].Members"), []);
  assert.equal(warnings("[Sales].[Region].Kids").length, 0, "a bare word after a path is a member name, not a method");
  assert.equal(warnings("[Sales].[Region].Kids()").length, 1);
});

test("unbalanced parentheses and braces are errors", () => {
  assert.ok(errors("{ [Sales].[Region].Members").some((one) => one.includes("never closed")));
  assert.ok(errors("[Sales].[Region].Members )").some((one) => one.includes("closes nothing")));
});

test("a set's formula takes no SELECT", () => {
  assert.ok(errors("SELECT {} ON 0 FROM [Model]", setCtx).some((one) => one.includes("one set expression")));
  assert.deepEqual(errors("TOPCOUNT([Sales].[Region].[Region].Members, 2, [Measures].[Total Amount])", setCtx), []);
});

test("another set of the PivotTable is known by name", () => {
  const refs = analysis.analyzeMdx("{[Top Two]}", setCtx).references;
  assert.equal(refs[0].kind, "set");
});

test("what each part of a path is", () => {
  const refs = analysis.analyzeMdx("[Sales].[Region].[Region].Members", queryCtx).references.map((one) => one.kind);
  assert.deepEqual(refs, ["dimension", "hierarchy", "level", "method"]);
});

test("the calls a text makes, and how many arguments each has", () => {
  const calls = analysis.analyzeMdx("TOPCOUNT([Sales].[Region].Members, 2, [Measures].[Total Amount])", queryCtx).calls;
  assert.equal(calls.length, 1);
  assert.equal(calls[0].argumentCount, 3);
});

// ---- completion's and signature help's context ----

test("completion after a dimension's dot asks for its children", () => {
  const text = "SELECT [Sales].";
  const at = analysis.mdxCompletionContextAt(text, text.length);
  assert.equal(at.kind, "member");
  assert.deepEqual(at.path, ["Sales"]);
});

test("completion inside an open bracket after a path", () => {
  const text = "[Measures].[Tot";
  const at = analysis.mdxCompletionContextAt(text, text.length);
  assert.equal(at.kind, "member");
  assert.deepEqual(at.path, ["Measures"]);
  assert.equal(at.prefix, "Tot");
  assert.equal(at.replaceStart, "[Measures].".length);
});

test("completion of a first bracketed name", () => {
  const at = analysis.mdxCompletionContextAt("SELECT [Sa", 10);
  assert.equal(at.kind, "bracket");
  assert.equal(at.replaceStart, 7);
});

test("no completion in a comment or a string", () => {
  assert.equal(analysis.mdxCompletionContextAt("-- SELECT", 9).kind, "none");
  assert.equal(analysis.mdxCompletionContextAt("'abc", 3).kind, "none");
});

test("the call and argument the caret is in, and whether it is a method", () => {
  const text = "TOPCOUNT([Sales].[Region].Members, ";
  assert.deepEqual(analysis.mdxCallAt(text, text.length), { name: "TOPCOUNT", argument: 1, method: false });
  const method = "[Sales].[Region].Members.Item(";
  assert.equal(analysis.mdxCallAt(method, method.length).method, true);
});

test("a form's parameters and signature as the engine writes them", () => {
  const topcount = functions.get("TOPCOUNT")[0];
  assert.deepEqual(analysis.mdxParametersOf(topcount), ["Set", "Count", "Numeric Expression"]);
  assert.equal(analysis.mdxSignatureText(topcount), "TOPCOUNT(«Set», «Count»[, «Numeric Expression»])");
  assert.equal(analysis.mdxSignatureText(functions.get("CHILDREN")[0]), "«Member».CHILDREN");
});

// ---- the formatter ----

const fmt = (text) => format.formatMdx(text, { indent: 4 });

test("clauses start lines and each axis has its own", () => {
  const out = fmt("select {[Measures].[Total Amount]} on columns, non empty [Sales].[Region].[Region].Members on rows from [Model] where ([Sales].[Product].&[Apples])");
  assert.equal(out, [
    "SELECT",
    "    { [Measures].[Total Amount] } ON COLUMNS,",
    "    NON EMPTY [Sales].[Region].[Region].Members ON ROWS",
    "FROM [Model]",
    "WHERE ( [Sales].[Product].&[Apples] )",
  ].join("\n"));
});

test("WITH puts each definition on a line", () => {
  const out = fmt("with member [Measures].[Twice] as [Measures].[Total Amount]*2 set [Top] as TOPCOUNT([Sales].[Region].Members,2) select [Measures].[Twice] on 0 from [Model]");
  assert.equal(out, [
    "WITH",
    "    MEMBER [Measures].[Twice] AS [Measures].[Total Amount] * 2",
    "    SET [Top] AS TOPCOUNT([Sales].[Region].Members, 2)",
    "SELECT",
    "    [Measures].[Twice] ON 0",
    "FROM [Model]",
  ].join("\n"));
});

test("a call too wide for its line breaks an argument a line", () => {
  const out = format.formatMdx("TOPCOUNT([Sales].[Region].[Region].Members, 10, [Measures].[Total Amount])", { indent: 4, width: 40 });
  assert.equal(out, [
    "TOPCOUNT(",
    "    [Sales].[Region].[Region].Members,",
    "    10,",
    "    [Measures].[Total Amount]",
    ")",
  ].join("\n"));
});

test("paths, ranges and signs stay tight; formatting twice changes nothing", () => {
  const text = "{[Sales].[Region].&[A] : [Sales].[Region].&[B]} -- range\n";
  const once = fmt(text);
  assert.ok(once.includes("[Sales].[Region].&[A]:[Sales].[Region].&[B]"));
  assert.ok(once.includes("-- range"));
  assert.equal(fmt(once), once);
  assert.equal(fmt("-1*-2"), "-1 * -2");
});

test("text it cannot read comes back as it was", () => {
  assert.equal(fmt("SELECT [Sales"), "SELECT [Sales");
  assert.equal(fmt("SELECT (1"), "SELECT (1");
});

console.log(`\n${passed} MDX tests passed.`);
