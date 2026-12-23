// Pure grouping, ordering, badge formatting, and filtering checks for codetags.ts (#352).

import assert from "node:assert/strict";
import { build } from "esbuild";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";
import path from "node:path";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const scratch = await mkdtemp(path.join(tmpdir(), "xlide-codetags-"));
const compiled = path.join(scratch, "codetags.mjs");

await build({
  entryPoints: [path.join(root, "src", "codetags.ts")],
  outfile: compiled,
  bundle: true,
  format: "esm",
  platform: "node",
  logLevel: "silent",
});

const { countByTag, filterCodeTags, formatTagBadge, groupCodeTags, tagTone } = await import(
  pathToFileURL(compiled).href
);

const sample = [
  {
    project: "Book1.xlsm",
    module: "Module2",
    line: 10,
    column: 2,
    tag: "NOTE",
    category: "Blain",
    subcategory: null,
    text: "Check rounding",
  },
  {
    project: "Book1.xlsm",
    module: "Module1",
    line: 4,
    column: 2,
    tag: "TODO",
    category: "Feature",
    subcategory: "UI",
    text: "Add Tags tab",
  },
  {
    project: "Book1.xlsm",
    module: "Module1",
    line: 8,
    column: 2,
    tag: "TODO",
    category: "feature",
    subcategory: "ui",
    text: "Polish icons",
  },
  {
    project: "Book1.xlsm",
    module: "Module1",
    line: 12,
    column: 2,
    tag: "TODO",
    category: "Feature",
    subcategory: null,
    text: "Wire search",
  },
  {
    project: "Book1.xlsm",
    module: "Module1",
    line: 2,
    column: 2,
    tag: "TODO",
    category: null,
    subcategory: null,
    text: "General task",
  },
  {
    project: "Book1.xlsm",
    module: "Module2",
    line: 3,
    column: 2,
    tag: "BUG",
    category: "Important",
    subcategory: null,
    text: "Fix off-by-one",
  },
  {
    project: "Book2.xlsm",
    module: "Module1",
    line: 5,
    column: 2,
    tag: "TAG",
    category: "Release",
    subcategory: "v1.2",
    text: "Verify live",
  },
];

const checks = [];
function check(name, fn) {
  checks.push({ name, fn });
}

check("formatTagBadge renders TAG, TAG|Category, and TAG|Category|Subcategory", () => {
  assert.equal(formatTagBadge({ tag: "TODO", category: null, subcategory: null }), "TODO");
  assert.equal(
    formatTagBadge({ tag: "BUG", category: "Important", subcategory: null }),
    "BUG|Important",
  );
  assert.equal(
    formatTagBadge({ tag: "TAG", category: "Release", subcategory: "v1.2" }),
    "TAG|Release|v1.2",
  );
});

check("tagTone maps each known tag to its visual tone", () => {
  assert.equal(tagTone("TODO"), "todo");
  assert.equal(tagTone("bug"), "bug");
  assert.equal(tagTone("FIXME"), "fixme");
  assert.equal(tagTone("HACK"), "hack");
  assert.equal(tagTone("NOTE"), "note");
  assert.equal(tagTone("tag"), "tag");
});

check("countByTag orders tags in canonical order", () => {
  assert.deepEqual(countByTag(sample), [
    { tag: "TODO", count: 4 },
    { tag: "BUG", count: 1 },
    { tag: "NOTE", count: 1 },
    { tag: "TAG", count: 1 },
  ]);
});

check("groupCodeTags By Tag builds Tag -> Category -> Subcategory hierarchy folding case", () => {
  const tree = groupCodeTags(sample, "tag", false);
  assert.deepEqual(
    tree.map((node) => [node.label, node.count]),
    [
      ["TODO", 4],
      ["BUG", 1],
      ["NOTE", 1],
      ["TAG", 1],
    ],
  );

  const todo = tree[0];
  assert.equal(todo.items.length, 1);
  assert.equal(todo.items[0].text, "General task");
  assert.equal(todo.children.length, 1);

  const feature = todo.children[0];
  assert.equal(feature.label, "Feature");
  assert.equal(feature.depth, 1);
  assert.equal(feature.count, 3);
  assert.equal(feature.items.length, 1);
  assert.equal(feature.items[0].text, "Wire search");
  assert.equal(feature.children.length, 1);

  const ui = feature.children[0];
  assert.equal(ui.label, "UI");
  assert.equal(ui.depth, 2);
  assert.equal(ui.count, 2);
  assert.deepEqual(
    ui.items.map((item) => item.text),
    ["Add Tags tab", "Polish icons"],
  );
});

check(
  "groupCodeTags By Module groups by project/module and labels project when multiple files show",
  () => {
    const groups = groupCodeTags(sample, "module", true);
    assert.deepEqual(
      groups.map((g) => [g.label, g.count]),
      [
        ["Module1 (Book1.xlsm)", 4],
        ["Module2 (Book1.xlsm)", 2],
        ["Module1 (Book2.xlsm)", 1],
      ],
    );
    assert.deepEqual(
      groups[0].items.map((item) => item.line),
      [2, 4, 8, 12],
    );
  },
);

check(
  "filterCodeTags filters by tag keyword and substring across badge, text, module, and project",
  () => {
    assert.equal(filterCodeTags(sample, { tag: "TODO", query: "" }).length, 4);
    assert.equal(filterCodeTags(sample, { tag: null, query: "feature|ui" }).length, 2);
    assert.equal(filterCodeTags(sample, { tag: null, query: "book2" }).length, 1);
    assert.equal(filterCodeTags(sample, { tag: "BUG", query: "off-by-one" }).length, 1);
    assert.equal(filterCodeTags(sample, { tag: "BUG", query: "rounding" }).length, 0);
  },
);

let failures = 0;
for (const { name, fn } of checks) {
  try {
    await fn();
    console.log(`ok   ${name}`);
  } catch (error) {
    failures++;
    console.error(`FAIL ${name}`);
    console.error(`     ${error.message.split("\n").join("\n     ")}`);
  }
}

await rm(scratch, { recursive: true, force: true });

console.log(`${checks.length - failures}/${checks.length} passed`);
if (failures > 0) {
  process.exitCode = 1;
}
