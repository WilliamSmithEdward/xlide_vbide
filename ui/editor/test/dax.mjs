// The DAX editor's pure parts, tested by calling them: the lexer, the checks behind the squiggles
// (against a small model and a few of the engine's functions, as Excel's Data Model reports them),
// completion's and signature help's context, and the formatter.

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
  });
  return import(`data:text/javascript;base64,${Buffer.from(built.outputFiles[0].text, "utf8").toString("base64")}`);
}

const lexer = await loadModule("src/dax/daxLexer.ts");
const analysis = await loadModule("src/dax/daxAnalysis.ts");
const format = await loadModule("src/dax/daxFormat.ts");

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log(`ok   ${name}`);
}

const model = {
  tables: [
    { name: "Sales", rows: 4, columns: [{ name: "Region", dataType: "Text" }, { name: "Amount", dataType: "Whole Number" }, { name: "Qty", dataType: "Whole Number" }] },
    { name: "Date Table", rows: 365, columns: [{ name: "Date", dataType: "Date" }] },
  ],
  measures: [{ name: "Total Amount", table: "Sales", formula: "SUM(Sales[Amount])" }],
};
const p = (name, optional = false, repeatable = false) => ({ name, optional, repeatable });
const functions = new Map([
  ["SUM", { name: "SUM", group: "Statistical", parameters: [p("ColumnName")] }],
  ["CALCULATE", { name: "CALCULATE", group: "Filter", parameters: [p("Expression"), p("Filter", true, true)] }],
  ["DIVIDE", { name: "DIVIDE", group: "Math and Trig", parameters: [p("Numerator"), p("Denominator"), p("AlternateResult", true)] }],
  ["FILTER", { name: "FILTER", group: "Filter", parameters: [p("Table"), p("FilterExpression")] }],
  ["ALL", { name: "ALL", group: "Filter", parameters: [p("TableNameOrColumnName", true, true)] }],
  ["TOPN", { name: "TOPN", group: "Filter", parameters: [p("N_Value"), p("Table"), p("OrderBy_Expression", true, true)] }],
  ["ROW", { name: "ROW", group: "Other", parameters: [p("Name"), p("Expression"), p("Name", true, true)] }],
  ["BLANK", { name: "BLANK", group: "Information", parameters: [] }],
  ["IF", { name: "IF", group: "Logical", parameters: [p("LogicalTest"), p("ResultIfTrue"), p("ResultIfFalse", true)] }],
]);
const measureCtx = { model, functions, kind: "measure", self: "Doubled" };
const queryCtx = { model, functions, kind: "query", self: null };
const problems = (text, ctx = measureCtx) => analysis.analyzeDax(text, ctx).problems;
const errors = (text, ctx) => problems(text, ctx).filter((one) => one.severity === "error").map((one) => one.message);

// ---- the lexer ----

test("lexes names, strings, numbers and comments", () => {
  const kinds = lexer.significant(lexer.lexDax(`'Date Table'[Date] + 1.5 -- note\n"a ""b"""`)).map((t) => `${t.kind}:${t.value ?? t.text}`);
  assert.deepEqual(kinds, ["quoted:Date Table", "bracket:Date", "operator:+", "number:1.5", "string:a \"b\""]);
});

test("doubled brackets and quotes are undone in a name's value", () => {
  const [quoted, bracket] = lexer.significant(lexer.lexDax(`'It''s'[A]]B]`));
  assert.equal(quoted.value, "It's");
  assert.equal(bracket.value, "A]B");
});

test("an unclosed string, name or comment is marked", () => {
  for (const text of [`"abc`, `[Amount`, `'Sales`, `/* open`]) {
    const tokens = lexer.lexDax(text);
    assert.equal(tokens.at(-1).unterminated, true, text);
  }
});

test("a bracketed name does not cross a line end", () => {
  const tokens = lexer.significant(lexer.lexDax("[Amo\nunt]"));
  assert.equal(tokens[0].unterminated, true);
});

test("tableRef quotes only names that need it", () => {
  assert.equal(lexer.tableRef("Sales"), "Sales");
  assert.equal(lexer.tableRef("Date Table"), "'Date Table'");
  assert.equal(lexer.tableRef("It's"), "'It''s'");
  assert.equal(lexer.bracketRef("A]B"), "[A]]B]");
});

// ---- the checks ----

test("a good measure has no problems", () => {
  assert.deepEqual(problems("CALCULATE([Total Amount], FILTER(ALL(Sales[Region]), Sales[Region] = \"North\"))"), []);
  assert.deepEqual(problems("VAR x = SUM(Sales[Amount])\nRETURN DIVIDE(x, 2)"), []);
  assert.deepEqual(problems("'Date Table'[Date] -- quoted table\n"), []);
});

test("unbalanced parentheses are errors", () => {
  assert.ok(errors("SUM(Sales[Amount]").some((m) => /\(|parenthes/i.test(m)));
  assert.ok(errors("SUM(Sales[Amount]))").length > 0);
});

test("an unknown function is an error", () => {
  assert.ok(errors("SUMM(Sales[Amount])").some((m) => m.includes("SUMM")));
});

test("functions with too few or too many arguments are errors", () => {
  assert.ok(errors("DIVIDE(1)").some((m) => m.includes("DIVIDE")));
  assert.ok(errors("DIVIDE(1, 2, 3, 4)").some((m) => m.includes("DIVIDE")));
  assert.deepEqual(errors("DIVIDE(1, 2, 3)"), []);
  assert.deepEqual(errors("CALCULATE([Total Amount], Sales[Qty] > 1, Sales[Region] = \"N\", ALL(Sales))"), []);
  assert.deepEqual(errors("BLANK()"), []);
});

test("an unknown table or column is an error", () => {
  assert.ok(errors("SUM(Sale[Amount])").some((m) => m.includes("Sale")));
  assert.ok(errors("SUM(Sales[Amout])").some((m) => m.includes("Amout")));
  assert.ok(errors("[No Such Measure] * 2").some((m) => m.includes("No Such Measure")));
});

test("names are matched without regard to case", () => {
  assert.deepEqual(errors("sum(sales[amount]) + [total amount]"), []);
});

test("a measure may not name itself", () => {
  assert.ok(problems("[Doubled] * 2").length > 0);
});

test("EVALUATE belongs in a query, not a measure", () => {
  assert.ok(errors("EVALUATE Sales").length > 0);
  assert.deepEqual(errors("EVALUATE Sales", queryCtx), []);
});

test("a query's own DEFINE MEASURE and its columns are known", () => {
  const query = "DEFINE\n    MEASURE Sales[Doubled] = [Total Amount] * 2\nEVALUATE\nROW(\"Total\", [Doubled])";
  assert.deepEqual(errors(query, queryCtx), []);
});

test("variables are known after VAR", () => {
  assert.deepEqual(errors("VAR Big = 10\nVAR Bigger = Big * 2\nRETURN Bigger"), []);
});

test("without a model or functions, nothing is called missing", () => {
  assert.deepEqual(errors("SUMM(Sale[Amout]) + [X]", { model: null, functions: null, kind: "measure" }), []);
});

test("problems mark where they are", () => {
  const text = "SUM(Sales[Amout])";
  const [one] = problems(text);
  assert.equal(text.slice(one.start, one.end).includes("Amout"), true);
});

// ---- completion and signature help ----

test("completion knows a bracket after a table", () => {
  const text = "SUM(Sales[Am";
  const ctx = analysis.completionContextAt(text, text.length);
  assert.equal(ctx.kind, "bracket");
  assert.equal(ctx.prefix, "Am");
  assert.equal(ctx.table, "Sales");
  // A column replaces the table too: the suggestion is Sales[Amount].
  assert.equal(text.slice(ctx.replaceStart, ctx.replaceEnd), "Sales[Am");
});

test("completion knows a bare name and a quoted table", () => {
  const bare = analysis.completionContextAt("CALC", 4);
  assert.equal(bare.kind, "name");
  assert.equal(bare.prefix, "CALC");
  const quoted = analysis.completionContextAt("'Date T", 7);
  assert.equal(quoted.kind, "quoted");
  assert.equal(quoted.prefix, "Date T");
});

test("completion offers nothing inside a string or comment", () => {
  assert.equal(analysis.completionContextAt("\"abc", 3).kind, "none");
  assert.equal(analysis.completionContextAt("-- SU", 5).kind, "none");
});

test("callAt finds the call and the argument the caret is in", () => {
  const text = "CALCULATE([Total Amount], FILTER(Sales, ";
  const call = analysis.callAt(text, text.length);
  assert.equal(call.name, "FILTER");
  assert.equal(call.argument, 1);
  const outer = analysis.callAt("CALCULATE([Total Amount], ", 26);
  assert.equal(outer.name, "CALCULATE");
  assert.equal(outer.argument, 1);
});

test("a repeatable parameter takes every later argument", () => {
  const calc = functions.get("CALCULATE");
  assert.equal(analysis.parameterIndexFor(calc, 0), 0);
  assert.equal(analysis.parameterIndexFor(calc, 5), 1);
  assert.equal(analysis.signatureText(calc), "CALCULATE(Expression[, Filter, ...])");
});

// ---- the formatter ----

const fmt = (text) => format.formatDax(text, { width: 80, indent: 4 });

test("a short call stays on one line, spaced", () => {
  assert.equal(fmt("sum(Sales[Amount])"), "SUM ( Sales[Amount] )");
  assert.equal(fmt("IF(x>1,\"a\",BLANK())"), "IF ( x > 1, \"a\", BLANK () )");
});

test("a long call breaks an argument a line", () => {
  const out = fmt("CALCULATE([Total Amount],FILTER(ALL(Sales[Region]),Sales[Region]=\"North\"||Sales[Region]=\"South\"),Sales[Qty]>-1)");
  assert.equal(out, [
    "CALCULATE (",
    "    [Total Amount],",
    "    FILTER (",
    "        ALL ( Sales[Region] ),",
    "        Sales[Region] = \"North\" || Sales[Region] = \"South\"",
    "    ),",
    "    Sales[Qty] > -1",
    ")",
  ].join("\n"));
});

test("VAR and RETURN start lines", () => {
  assert.equal(fmt("var x=SUM(Sales[Amount]) var y=x*2 return DIVIDE(x,y,0)"), [
    "VAR x = SUM ( Sales[Amount] )",
    "VAR y = x * 2",
    "RETURN DIVIDE ( x, y, 0 )",
  ].join("\n"));
});

test("a query's DEFINE, EVALUATE and ORDER BY", () => {
  const out = fmt("define measure Sales[Doubled]=[Total Amount]*2 evaluate ROW(\"Total\",[Doubled]) order by [Total] desc");
  assert.equal(out, [
    "DEFINE",
    "    MEASURE Sales[Doubled] =",
    "        [Total Amount] * 2",
    "EVALUATE",
    "ROW ( \"Total\", [Doubled] )",
    "ORDER BY [Total] DESC",
  ].join("\n"));
});

test("comments are kept and formatting twice changes nothing", () => {
  const text = "-- the total\nCALCULATE([Total Amount], Sales[Qty] > 1) // filtered\n";
  const once = fmt(text);
  assert.ok(once.includes("-- the total"));
  assert.ok(once.includes("// filtered"));
  assert.equal(fmt(once), once);
});

test("table constructors and negative numbers", () => {
  assert.equal(fmt("{1,2,3}"), "{ 1, 2, 3 }");
  assert.equal(fmt("-1*-x"), "-1 * -x");
});

console.log(`\n${passed} DAX tests passed.`);
