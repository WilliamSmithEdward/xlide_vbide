import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { buildLocalExpression, isLocalRowEditable, normalizeLocalEditInput } =
  await importTsModule("src/localedit.ts");

// Expression qualification across scalars, Unicode/Japanese, arrays, UDTs, nested arrays, and modules (#549).
assert.equal(buildLocalExpression("counter", "counter"), "counter");
assert.equal(buildLocalExpression("合計", "合計"), "合計");
assert.equal(buildLocalExpression("arr\0arr(1)", "arr(1)"), "arr(1)");
assert.equal(buildLocalExpression("arr\0arr(1)\0arr(1, 2)", "arr(1, 2)"), "arr(1, 2)");
assert.equal(buildLocalExpression("pt\0X", "X"), "pt.X");
assert.equal(buildLocalExpression("pts\0pts(1)\0X", "X"), "pts(1).X");
// Nested array inside UDT or module preserves parent prefix instead of dropping it!
assert.equal(buildLocalExpression("rec\0Items\0Items(2)", "Items(2)"), "rec.Items(2)");
assert.equal(buildLocalExpression("Module1\0mArr\0mArr(1)", "mArr(1)"), "Module1.mArr(1)");
assert.equal(buildLocalExpression("Module1\0合計値", "合計値"), "Module1.合計値");
assert.equal(buildLocalExpression("obj\0Count", "Count"), "obj.Count");
assert.equal(buildLocalExpression(undefined, "  x  "), "x");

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

// Input normalization rejects empty and multi-line/control-char payloads.
assert.equal(normalizeLocalEditInput("  42  "), "42");
assert.equal(normalizeLocalEditInput('"hello world"'), '"hello world"');
assert.equal(normalizeLocalEditInput('"12:30:00"'), '"12:30:00"');
assert.equal(normalizeLocalEditInput("   "), null);
assert.equal(normalizeLocalEditInput("1\n2"), null);
assert.equal(normalizeLocalEditInput("1\r2"), null);
assert.equal(normalizeLocalEditInput("a\0b"), null);

console.log("localedit.mjs: all assertions passed");
