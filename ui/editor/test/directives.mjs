// Comment directive completions (`'@Region`, `'@End Region`, test directives, Rubberduck annotations) (#554).

import assert from "node:assert/strict";
import path from "node:path";
import { editorRoot, importTsSource } from "./_bundle.mjs";

const { computeDirectiveCompletions } = await importTsSource(
  `export * from "./directivecompletions.ts";\n`,
  { resolveDir: path.join(editorRoot, "src") },
);

const checks = [];
const check = (name, body) => checks.push([name, body]);

check("typing '@ suggests @Region and @End Region alongside existing comment directives", () => {
  const line = "'@";
  const items = computeDirectiveCompletions(line, line.length + 1);
  const region = items.find((i) => i.label === "@Region");
  const endRegion = items.find((i) => i.label === "@End Region");
  const folder = items.find((i) => i.label === "@Folder");

  assert.ok(region, "expected @Region suggestion");
  assert.equal(region.insertText, "@Region ${1:Name}");
  assert.equal(region.detailKey, "ui.vbide.directives.region");
  assert.equal(region.startColumn, 2);
  assert.equal(region.endColumn, 3);
  assert.equal(region.isSnippet, true);

  assert.ok(endRegion, "expected @End Region suggestion");
  assert.equal(endRegion.insertText, "@End Region");
  assert.equal(endRegion.detailKey, "ui.vbide.directives.endRegion");
  assert.equal(endRegion.startColumn, 2);
  assert.equal(endRegion.endColumn, 3);

  assert.ok(folder, "expected existing @Folder suggestion to remain");
});

check("typing indented ' @R and ' @End completes @Region and @End Region with exact ranges", () => {
  const indented = "    ' @R";
  const items = computeDirectiveCompletions(indented, indented.length + 1);
  const region = items.find((i) => i.label === "@Region");
  assert.ok(region);
  assert.equal(region.startColumn, 7);
  assert.equal(region.endColumn, 9);

  const endSpace = "  '@End ";
  const afterSpace = computeDirectiveCompletions(endSpace, endSpace.length + 1);
  assert.equal(afterSpace.length, 1);
  assert.equal(afterSpace[0].label, "@End Region");
  assert.equal(afterSpace[0].startColumn, 4);
  assert.equal(afterSpace[0].endColumn, 9);

  const endPartial = "'@End Reg";
  const afterPartial = computeDirectiveCompletions(endPartial, endPartial.length + 1);
  assert.equal(afterPartial.length, 1);
  assert.equal(afterPartial[0].label, "@End Region");
  assert.equal(afterPartial[0].startColumn, 2);
  assert.equal(afterPartial[0].endColumn, 10);
});

check("doc comments ('''@) and non-comment code lines do not emit comment directives", () => {
  assert.deepEqual(computeDirectiveCompletions("'''@", 5), []);
  assert.deepEqual(computeDirectiveCompletions("Dim x As Long ' @", 18), []);
  assert.deepEqual(computeDirectiveCompletions("Sub Foo()", 10), []);
});

check("@Ignore inspection names and @xlide-test metadata completions continue working", () => {
  const ignoreLine = "'@Ignore ";
  const ignores = computeDirectiveCompletions(ignoreLine, ignoreLine.length + 1);
  assert.ok(ignores.some((i) => i.label === "ProcedureNotUsed" && i.kind === "enumMember"));

  const testLine = "'@xlide-test ";
  const meta = computeDirectiveCompletions(testLine, testLine.length + 1);
  assert.ok(meta.some((i) => i.label === "tags" && i.kind === "property"));
  assert.ok(!meta.some((i) => i.label === "reason"));

  const skipLine = "'@xlide-test-skip ";
  const skipMeta = computeDirectiveCompletions(skipLine, skipLine.length + 1);
  assert.ok(skipMeta.some((i) => i.label === "reason"));
});

let failed = 0;
for (const [name, body] of checks) {
  try {
    await body();
    console.log(`ok   ${name}`);
  } catch (error) {
    failed++;
    console.log(`FAIL ${name}\n     ${error.message.split("\n").join("\n     ")}`);
  }
}

console.log(`${checks.length - failed}/${checks.length} passed`);
process.exit(failed ? 1 : 0);
