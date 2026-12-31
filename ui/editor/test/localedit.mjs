import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  buildLocalExpression,
  isAssignableVbaLvalue,
  isLocalRowEditable,
  isSentinelDebuggerValue,
  isWatchOutOfActiveContext,
  isWatchRowEditable,
  normalizeLocalEditInput,
} = await importTsModule("src/localedit.ts");

// Expression qualification across scalars, Unicode/Japanese, arrays, UDTs, nested arrays, Collections, and modules (#549, #636).
assert.equal(buildLocalExpression("counter", "counter"), "counter");
assert.equal(buildLocalExpression("合計", "合計"), "合計");
assert.equal(buildLocalExpression("arr\0arr(1)", "arr(1)"), "arr(1)");
assert.equal(buildLocalExpression("arr\0arr(1)\0arr(1, 2)", "arr(1, 2)"), "arr(1, 2)");
assert.equal(buildLocalExpression("pt\0X", "X"), "pt.X");
assert.equal(buildLocalExpression("pts\0pts(1)\0X", "X"), "pts(1).X");
// Nested 1D and 2D+ arrays inside UDTs or modules preserve parent prefix instead of dropping it (#636)!
assert.equal(buildLocalExpression("rec\0Items\0Items(2)", "Items(2)"), "rec.Items(2)");
assert.equal(
  buildLocalExpression("rec\0Items\0Items(0)\0Items(0, 2)", "Items(0, 2)"),
  "rec.Items(0, 2)",
);
assert.equal(buildLocalExpression("Module1\0mArr\0mArr(1)", "mArr(1)"), "Module1.mArr(1)");
assert.equal(
  buildLocalExpression("ReadSQLData\0mArr\0mArr(0)\0mArr(0, 1)", "mArr(0, 1)"),
  "ReadSQLData.mArr(0, 1)",
);
assert.equal(
  buildLocalExpression("pts\0pts(1)\0Items\0Items(0)\0Items(0, 2)", "Items(0, 2)"),
  "pts(1).Items(0, 2)",
);
// Expanded VBA Collection items qualify to `.Item(N)` for Evaluate in Immediate (#636).
assert.equal(buildLocalExpression("c\0Item 1", "Item 1"), "c.Item(1)");
assert.equal(buildLocalExpression("rec\0coll\0Item 12", "Item 12"), "rec.coll.Item(12)");
assert.equal(buildLocalExpression("Module1\0合計値", "合計値"), "Module1.合計値");
assert.equal(buildLocalExpression("obj\0Count", "Count"), "obj.Count");
assert.equal(buildLocalExpression(undefined, "  x  "), "x");

// Debugger sentinel and Watch scope-mismatch detection (#636).
assert.equal(isSentinelDebuggerValue("<Expression not defined in context>"), true);
assert.equal(isSentinelDebuggerValue("<Out of context>"), true);
assert.equal(isSentinelDebuggerValue("<No Variables>"), true);
assert.equal(isSentinelDebuggerValue("<unavailable>"), true);
assert.equal(isSentinelDebuggerValue("Not read (time limit)"), true);
assert.equal(isSentinelDebuggerValue('"<literal>"'), false);
assert.equal(isSentinelDebuggerValue("424"), false);
assert.equal(isSentinelDebuggerValue('"Object required"'), false);

assert.equal(
  isWatchOutOfActiveContext("ReadSQLData.GetTableData", "Bank_7_1.xlsm.ReadSQLData.test999", true),
  true,
);
assert.equal(
  isWatchOutOfActiveContext("ReadSQLData.test999", "Bank_7_1.xlsm.ReadSQLData.test999", true),
  false,
);
assert.equal(
  isWatchOutOfActiveContext(
    "ReadSQLData.(All Procedures)",
    "Bank_7_1.xlsm.ReadSQLData.test999",
    true,
  ),
  false,
);
// VBE7 formats module-wide watches (`Procedure = (All Procedures)`) as `<Module>` without a dot.
assert.equal(
  isWatchOutOfActiveContext("ReadSQLData", "Bank_7_1.xlsm.ReadSQLData.test999", true),
  false,
);
assert.equal(isWatchOutOfActiveContext("Helper", "Bank_7_1.xlsm.ReadSQLData.test999", true), true);
assert.equal(
  isWatchOutOfActiveContext("(All Modules)", "Bank_7_1.xlsm.ReadSQLData.test999", true),
  false,
);
assert.equal(
  isWatchOutOfActiveContext("(すべてのモジュール)", "Bank_7_1.xlsm.ReadSQLData.test999", true),
  false,
);
assert.equal(
  isWatchOutOfActiveContext("Helper.(All Procedures)", "Bank_7_1.xlsm.ReadSQLData.test999", true),
  true,
);
assert.equal(
  isWatchOutOfActiveContext(
    "(All Modules).(All Procedures)",
    "Bank_7_1.xlsm.ReadSQLData.test999",
    true,
  ),
  false,
);
assert.equal(
  isWatchOutOfActiveContext(
    "(すべてのモジュール).(すべてのプロシージャ)",
    "Bank_7_1.xlsm.ReadSQLData.test999",
    true,
  ),
  false,
);
assert.equal(
  isWatchOutOfActiveContext("ReadSQLData.GetTableData", "Bank_7_1.xlsm.ReadSQLData.test999", false),
  false,
);

// Editability checks: only non-expandable scalar values in Break Mode are editable.
assert.equal(isLocalRowEditable({ expression: "x", value: "10", kind: "Long" }, true), true);
assert.equal(isLocalRowEditable({ expression: "x", value: "10", kind: "Long" }, false), false);
assert.equal(isLocalRowEditable({ expression: "s", value: '""', kind: "String" }, true), true);
assert.equal(
  isLocalRowEditable({ expression: "合計", value: "42", kind: "Variant/Long" }, true),
  true,
);
assert.equal(
  isLocalRowEditable({ expression: "flag", value: "True", kind: "Boolean" }, true),
  true,
);
assert.equal(
  isLocalRowEditable({ expression: "dt", value: "#12/26/2026#", kind: "Date" }, true),
  true,
);
assert.equal(
  isLocalRowEditable({ expression: "arr(1)", value: "5", kind: "Long", depth: 1 }, true),
  true,
);

// Non-editable rows: containers, objects, Nothing, error sentinels, synthetic placeholders.
assert.equal(
  isLocalRowEditable(
    { expression: "arr", value: "", kind: "Long(1 To 3)", expandable: true },
    true,
  ),
  false,
);
assert.equal(
  isLocalRowEditable(
    { expression: "obj", value: "", kind: "Class1/Class1", expandable: true },
    true,
  ),
  false,
);
assert.equal(
  isLocalRowEditable({ expression: "wb", value: "Nothing", kind: "Workbook" }, true),
  false,
);
assert.equal(isLocalRowEditable({ expression: "o", value: "", kind: "Object" }, true), false);
assert.equal(
  isLocalRowEditable({ expression: "vObj", value: "Nothing", kind: "Variant/Object" }, true),
  false,
);
assert.equal(
  isLocalRowEditable({ expression: "c", value: "123", kind: "Class1/Class1" }, true),
  false,
);
assert.equal(
  isLocalRowEditable({ expression: "bad", value: "<Out of context>", kind: "Variant" }, true),
  false,
);
assert.equal(
  isLocalRowEditable({ expression: "bad2", value: "<unavailable>", kind: "Long" }, true),
  false,
);
assert.equal(
  isLocalRowEditable({ expression: "Loading members…", value: "", kind: "", depth: 1 }, true),
  false,
);
// Expanded VBA Collection items (`Item 1`) have no Property Let and must not offer inline edit (#636).
assert.equal(
  isLocalRowEditable(
    { expression: "Item 1", value: '"Object required"', kind: "Variant/String", depth: 1 },
    true,
  ),
  false,
);

// Assignable VBA lvalue and Watch inline-editability checks (#636).
assert.equal(isAssignableVbaLvalue("counter"), true);
assert.equal(isAssignableVbaLvalue("合計"), true);
assert.equal(isAssignableVbaLvalue("ReadSQLData.mArr(0, 1)"), true);
assert.equal(isAssignableVbaLvalue("myarray(0, 0)"), true);
assert.equal(isAssignableVbaLvalue("pts(1).X"), true);
assert.equal(isAssignableVbaLvalue("grid(-1, i).Value"), true);
assert.equal(isAssignableVbaLvalue("counter > 40"), false);
assert.equal(isAssignableVbaLvalue("a + b"), false);
assert.equal(isAssignableVbaLvalue("GetTotal()"), false);
assert.equal(isAssignableVbaLvalue('dict("key")'), false);
assert.equal(isAssignableVbaLvalue("Me"), false);
assert.equal(isAssignableVbaLvalue("Me(0)"), false);
assert.equal(isAssignableVbaLvalue("Me.Caption"), true);
assert.equal(isAssignableVbaLvalue("Me.Count"), true);
assert.equal(isAssignableVbaLvalue("Me.Items(0, 1)"), true);
assert.equal(isAssignableVbaLvalue("Err.Number"), false);
assert.equal(
  isWatchRowEditable(
    { expression: "Count", value: "7", kind: "Long", depth: 1 },
    true,
    "Me.Count",
    false,
  ),
  true,
);

assert.equal(
  isWatchRowEditable(
    { expression: "myarray(0,0)", value: "424", kind: "Variant/Integer", depth: 2 },
    true,
    "myarray(0,0)",
    false,
  ),
  true,
);
assert.equal(
  isWatchRowEditable(
    { expression: "counter > 40", value: "True", kind: "Boolean", depth: 0 },
    true,
    "counter > 40",
    false,
  ),
  false,
);
assert.equal(
  isWatchRowEditable(
    { expression: "counter", value: "42", kind: "Long", depth: 0 },
    true,
    "counter",
    true,
  ),
  false,
);
assert.equal(
  isWatchRowEditable(
    { expression: "Item 2", value: '"hello"', kind: "Variant/String", depth: 1 },
    true,
    "c.Item(2)",
    false,
  ),
  false,
);

// Input normalization rejects empty and multi-line/control-char payloads.
assert.equal(normalizeLocalEditInput("  42  "), "42");
assert.equal(normalizeLocalEditInput('"hello world"'), '"hello world"');
assert.equal(normalizeLocalEditInput('"12:30:00"'), '"12:30:00"');
assert.equal(normalizeLocalEditInput('""', "String"), '""');
assert.equal(normalizeLocalEditInput('"<root>"', "String"), '"<root>"');
assert.equal(normalizeLocalEditInput('"say "hi""', "String"), '"say ""hi"""');
assert.equal(normalizeLocalEditInput('"say ""hi"""', "String"), '"say ""hi"""');
assert.equal(normalizeLocalEditInput('"a" & "b"', "Variant/String"), '"a" & "b"');
assert.equal(normalizeLocalEditInput("3,14", "Double"), "3.14");
assert.equal(normalizeLocalEditInput("-0,25", "Variant/Single"), "-0.25");
assert.equal(normalizeLocalEditInput("   "), null);
assert.equal(normalizeLocalEditInput("1\n2"), null);
assert.equal(normalizeLocalEditInput("1\r2"), null);
assert.equal(normalizeLocalEditInput("a\0b"), null);

// Quoted empty string `""` and quoted sentinel-like `"<root>"` on user-class String rows are editable (#636).
assert.equal(
  isLocalRowEditable({ expression: "EmptyStr", value: '""', kind: "String", depth: 1 }, true),
  true,
);
assert.equal(
  isLocalRowEditable(
    { expression: "SentinelLike", value: '"<root>"', kind: "String", depth: 1 },
    true,
  ),
  true,
);

console.log("localedit.mjs: all assertions passed");
