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

check(
  "typing '@ suggests all 5 @xlide-style-ignore* directives and rule names after directive",
  () => {
    const line = "'@";
    const items = computeDirectiveCompletions(line, line.length + 1);
    for (const expected of [
      "@xlide-style-ignore",
      "@xlide-style-ignore-next-line",
      "@xlide-style-ignore-start",
      "@xlide-style-ignore-end",
      "@xlide-style-ignore-file",
    ]) {
      assert.ok(
        items.some((i) => i.label === expected),
        `expected ${expected}`,
      );
    }

    // Rule codes after colon or space, deduplicating used rules and hiding 'all' after a rule
    const afterColon = "'@xlide-style-ignore: ";
    const ruleItems = computeDirectiveCompletions(afterColon, afterColon.length + 1);
    assert.ok(ruleItems.some((i) => i.label === "all" && i.kind === "enumMember"));
    assert.ok(ruleItems.some((i) => i.label === "spacing" && i.kind === "enumMember"));
    assert.ok(ruleItems.some((i) => i.label === "align-declarations"));
    assert.ok(ruleItems.some((i) => i.label === "option-explicit"));
    assert.ok(ruleItems.some((i) => i.label === "declaration-placement"));
    assert.ok(ruleItems.some((i) => i.label === "next-variable"));
    assert.ok(!ruleItems.some((i) => i.label === "suppression-directive"));

    const afterOne = "'@xlide-style-ignore-next-line: spacing, ";
    const nextRuleItems = computeDirectiveCompletions(afterOne, afterOne.length + 1);
    assert.ok(!nextRuleItems.some((i) => i.label === "spacing"), "already-listed rule excluded");
    assert.ok(
      !nextRuleItems.some((i) => i.label === "all"),
      "'all' excluded after a specific rule",
    );
    assert.ok(nextRuleItems.some((i) => i.label === "indent"));

    // Stops offering rules after '--' reason marker
    const afterReason = "'@xlide-style-ignore: spacing -- ";
    assert.deepEqual(computeDirectiveCompletions(afterReason, afterReason.length + 1), []);

    // Trailing inline comment on a code line supports @xlide-style-ignore and rule codes
    const trailingDir = "x = 1 '@x";
    const trailingItems = computeDirectiveCompletions(trailingDir, trailingDir.length + 1);
    assert.equal(trailingItems.length, 1);
    assert.equal(trailingItems[0].label, "@xlide-style-ignore");
    assert.equal(trailingItems[0].startColumn, 8);

    const trailingRule = "x = 1 '@xlide-style-ignore: sp";
    const trailingRuleItems = computeDirectiveCompletions(trailingRule, trailingRule.length + 1);
    assert.ok(trailingRuleItems.some((i) => i.label === "spacing"));

    // Quotes inside a string literal do not trigger trailing comment completion
    const inString = "s = \"'@xlide-style-ignore: ";
    assert.deepEqual(computeDirectiveCompletions(inString, inString.length + 1), []);
  },
);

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
