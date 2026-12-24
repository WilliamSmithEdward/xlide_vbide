import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-inlinevalues-"));
const compiled = path.join(scratch, "inlinevalues.mjs");
await build({
  entryPoints: [path.join(root, "src/inlinevalues.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

try {
  const mod = await import(pathToFileURL(compiled).href);

  // 1. Strip strings and comments without touching real identifiers
  assert.equal(
    mod.stripVbaStringsAndComments('    x = "x in string" \' x in comment').trim(),
    "x =",
  );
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
} finally {
  await rm(scratch, { recursive: true, force: true });
}
