import assert from "node:assert/strict";
import * as fc from "fast-check";
import { importTsModule } from "./_bundle.mjs";

const mod = await importTsModule("src/referencemap.ts");

const sample = {
  project: "Sales.xlsm",
  modules: [
    { name: "ModMain", kind: "Standard" },
    { name: "ModHelper", kind: "Standard" },
  ],
  procedures: [
    {
      module: "ModMain",
      name: "Run",
      kind: "Sub",
      visibility: "Public",
      line: 1,
      isEventHandler: false,
    },
    {
      module: "ModMain",
      name: "LocalStep",
      kind: "Sub",
      visibility: "Private",
      line: 10,
      isEventHandler: false,
    },
    {
      module: "ModHelper",
      name: "FormatRow",
      kind: "Function",
      visibility: "Public",
      line: 1,
      isEventHandler: false,
    },
    {
      module: "ModHelper",
      name: "Orphan",
      kind: "Sub",
      visibility: "Public",
      line: 12,
      isEventHandler: false,
    },
  ],
  edges: [
    {
      fromModule: "ModMain",
      fromProcedure: "Run",
      toModule: "ModHelper",
      toProcedure: "FormatRow",
      line: 3,
      crossModule: true,
    },
    {
      fromModule: "ModMain",
      fromProcedure: "Run",
      toModule: "ModMain",
      toProcedure: "LocalStep",
      line: 4,
      crossModule: false,
    },
  ],
};

const md = mod.formatReferenceMap(sample, {
  format: "markdown",
  crossModuleOnly: true,
  includeUnreferenced: true,
});
assert.ok(md.includes("# Reference Map: Sales.xlsm"));
assert.ok(md.includes("`ModHelper.FormatRow`"));
assert.ok(!md.includes("`ModMain.LocalStep`"));
assert.ok(md.includes("## Unreferenced Procedures"));
assert.ok(md.includes("`ModHelper.Orphan`"));
console.log("ok   Markdown formatter respects crossModuleOnly and includeUnreferenced");

const mmd = mod.formatReferenceMap(sample, {
  format: "mermaid",
  crossModuleOnly: false,
  includeUnreferenced: false,
});
assert.ok(mmd.startsWith("flowchart LR"));
assert.ok(
  mmd.includes('ModMain__Run["ModMain.Run"] --> ModHelper__FormatRow["ModHelper.FormatRow"]'),
);
assert.ok(mmd.includes('ModMain__Run["ModMain.Run"] --> ModMain__LocalStep["ModMain.LocalStep"]'));
console.log("ok   Mermaid formatter emits valid flowchart LR edges");

const json = JSON.parse(
  mod.formatReferenceMap(sample, {
    format: "json",
    crossModuleOnly: true,
    includeUnreferenced: true,
  }),
);
assert.equal(json.edges.length, 1);
assert.equal(json.unreferencedProcedures.length, 2);
console.log("ok   JSON formatter emits structured edges and unreferenced procedures");

const csv = mod.formatReferenceMap(sample, {
  format: "csv",
  crossModuleOnly: true,
  includeUnreferenced: false,
});
assert.ok(csv.includes("FromModule,FromProcedure,ToModule,ToProcedure,Line,CrossModule"));
assert.ok(csv.includes("ModMain,Run,ModHelper,FormatRow,3,true"));
console.log("ok   CSV formatter emits header and call rows");

const EDGE_LINE_RE =
  /^ {2}([A-Za-z][A-Za-z0-9_]*)\["([^"\r\n]*)"\] --> ([A-Za-z][A-Za-z0-9_]*)\["([^"\r\n]*)"\]$/;

function parseMermaidEdges(output) {
  const lines = output.trimEnd().split("\n");
  assert.equal(lines[0], "flowchart LR", `expected flowchart LR header, got ${lines[0]}`);
  const edges = [];
  for (const line of lines.slice(1)) {
    if (line.startsWith("  %%") || line.startsWith('  empty["')) continue;
    const match = EDGE_LINE_RE.exec(line);
    assert.ok(match, `invalid Mermaid edge syntax: ${line}`);
    edges.push({
      fromId: match[1],
      fromLabel: match[2],
      toId: match[3],
      toLabel: match[4],
    });
  }
  return edges;
}

// 1. Exact reproduction: equal-length Japanese procedure names in one module must never collide.
const jpRepro = {
  project: "Book1.xlsm",
  modules: [{ name: "Module1", kind: "Standard" }],
  procedures: [
    {
      module: "Module1",
      name: "Main",
      kind: "Sub",
      visibility: "Public",
      line: 1,
      isEventHandler: false,
    },
    {
      module: "Module1",
      name: "集計",
      kind: "Sub",
      visibility: "Public",
      line: 6,
      isEventHandler: false,
    },
    {
      module: "Module1",
      name: "印刷",
      kind: "Sub",
      visibility: "Public",
      line: 10,
      isEventHandler: false,
    },
    {
      module: "Module1",
      name: "保存",
      kind: "Sub",
      visibility: "Public",
      line: 14,
      isEventHandler: false,
    },
  ],
  edges: [
    {
      fromModule: "Module1",
      fromProcedure: "Main",
      toModule: "Module1",
      toProcedure: "集計",
      line: 2,
      crossModule: false,
    },
    {
      fromModule: "Module1",
      fromProcedure: "Main",
      toModule: "Module1",
      toProcedure: "印刷",
      line: 3,
      crossModule: false,
    },
    {
      fromModule: "Module1",
      fromProcedure: "集計",
      toModule: "Module1",
      toProcedure: "保存",
      line: 7,
      crossModule: false,
    },
  ],
};
const jpMmd = mod.formatReferenceMap(jpRepro, {
  format: "mermaid",
  crossModuleOnly: false,
  includeUnreferenced: false,
});
const jpEdges = parseMermaidEdges(jpMmd);
assert.equal(jpEdges.length, 3, `expected all 3 calls in Mermaid output:\n${jpMmd}`);
const jpIdToLabel = new Map();
for (const e of jpEdges) {
  assert.notEqual(e.fromId, e.toId, `unexpected self-loop in ${JSON.stringify(e)}`);
  if (jpIdToLabel.has(e.fromId)) assert.equal(jpIdToLabel.get(e.fromId), e.fromLabel);
  if (jpIdToLabel.has(e.toId)) assert.equal(jpIdToLabel.get(e.toId), e.toLabel);
  jpIdToLabel.set(e.fromId, e.fromLabel);
  jpIdToLabel.set(e.toId, e.toLabel);
}
assert.equal(jpIdToLabel.size, 4, `expected 4 distinct procedure nodes, got ${jpIdToLabel.size}`);
assert.deepEqual(
  [...jpIdToLabel.values()].sort(),
  ["Module1.Main", "Module1.印刷", "Module1.保存", "Module1.集計"].sort(),
);
console.log(
  "ok   equal-length non-ASCII procedure names receive distinct Mermaid IDs and keep all 3 edges",
);

// 2. Non-ASCII modules, ASCII double-underscore boundary collisions, reserved words, and duplicate/self calls.
const collisionMap = {
  project: 'Sales [2026] "Final" & #1 <Test>.xlsm',
  modules: [
    { name: "集計", kind: "Standard" },
    { name: "保存", kind: "Standard" },
    { name: "ModA__B", kind: "Standard" },
    { name: "ModA", kind: "Standard" },
  ],
  procedures: [
    {
      module: "集計",
      name: "実行",
      kind: "Sub",
      visibility: "Public",
      line: 1,
      isEventHandler: false,
    },
    {
      module: "保存",
      name: "実行",
      kind: "Sub",
      visibility: "Public",
      line: 1,
      isEventHandler: false,
    },
    {
      module: "ModA__B",
      name: "C",
      kind: "Sub",
      visibility: "Public",
      line: 1,
      isEventHandler: false,
    },
    {
      module: "ModA",
      name: "B__C",
      kind: "Sub",
      visibility: "Public",
      line: 1,
      isEventHandler: false,
    },
  ],
  edges: [
    {
      fromModule: "集計",
      fromProcedure: "実行",
      toModule: "保存",
      toProcedure: "実行",
      line: 2,
      crossModule: true,
    },
    // Duplicate call to same target with different casing collapses cleanly to 1 edge:
    {
      fromModule: "集計",
      fromProcedure: "実行",
      toModule: "保存",
      toProcedure: "実行",
      line: 4,
      crossModule: true,
    },
    // Genuine recursive self-call is preserved:
    {
      fromModule: "保存",
      fromProcedure: "実行",
      toModule: "保存",
      toProcedure: "実行",
      line: 5,
      crossModule: false,
    },
    // Double-underscore split ambiguity (`ModA__B` + `C` vs `ModA` + `B__C`) never collides:
    {
      fromModule: "ModA__B",
      fromProcedure: "C",
      toModule: "ModA",
      toProcedure: "B__C",
      line: 2,
      crossModule: true,
    },
  ],
};
const colMmd = mod.formatReferenceMap(collisionMap, {
  format: "mermaid",
  crossModuleOnly: false,
  includeUnreferenced: false,
});
const colEdges = parseMermaidEdges(colMmd);
assert.equal(
  colEdges.length,
  3,
  `expected 3 distinct calls (1 deduped), got ${colEdges.length}:\n${colMmd}`,
);
assert.notEqual(
  colEdges[0].fromId,
  colEdges[0].toId,
  "集計.実行 and 保存.実行 must have distinct IDs",
);
assert.equal(
  colEdges[1].fromId,
  colEdges[1].toId,
  "genuine recursive self-call must preserve self-loop",
);
assert.notEqual(colEdges[2].fromId, colEdges[2].toId, "ModA__B.C and ModA.B__C must not collide");

// 3. Special characters in empty-state project name, labels, and comments are safely escaped.
const specialEmpty = mod.formatReferenceMap(
  {
    project: 'Budget [Q1] "2026" & #9\nInjected --> Node',
    modules: [{ name: 'Mod"A]', kind: "Standard" }],
    procedures: [
      {
        module: 'Mod"A]',
        name: "Sub[1]\nEvil",
        kind: "Sub",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
    ],
    edges: [],
  },
  { format: "mermaid", crossModuleOnly: true, includeUnreferenced: true },
);
assert.ok(
  !specialEmpty.includes("\nInjected"),
  "newlines in project name must not inject Mermaid lines",
);
assert.ok(
  !specialEmpty.includes("\nEvil"),
  "newlines in procedure comments must not inject Mermaid lines",
);
assert.ok(specialEmpty.includes("&quot;2026&quot;") && specialEmpty.includes("&#91;Q1&#93;"));
console.log(
  "ok   special characters, double-underscore boundaries, dedupe, and self-loops handled safely",
);

// 4. Randomized fast-check property fuzzing (200 trials) over Unicode, CJK, punctuation, and reserved names.
const trickyNameArb = fc.oneof(
  fc.constantFrom(
    "集計",
    "印刷",
    "保存",
    "処理",
    "출력",
    "저장",
    "данные",
    "вывод",
    "بيانات",
    "تقرير",
    "end",
    "subgraph",
    "class",
    "style",
    "click",
    "default",
    "ModA__B",
    "ModA",
    "B__C",
    "C",
    "N1",
    "N2",
    'Quote"Name',
    "Bracket[1]",
    "Hash#And&Tag<x>",
    "Line\nBreak",
  ),
  fc.string({ minLength: 1, maxLength: 10 }),
);

fc.assert(
  fc.property(
    fc.array(fc.tuple(trickyNameArb, trickyNameArb), { minLength: 1, maxLength: 12 }),
    fc.array(fc.tuple(fc.nat(11), fc.nat(11)), { minLength: 1, maxLength: 24 }),
    (endpoints, rawPairs) => {
      const procedures = endpoints.map(([m, p], idx) => ({
        module: m,
        name: p,
        kind: "Sub",
        visibility: "Public",
        line: idx + 1,
        isEventHandler: false,
      }));
      const edges = rawPairs.map(([a, b], idx) => {
        const from = endpoints[a % endpoints.length];
        const to = endpoints[b % endpoints.length];
        return {
          fromModule: from[0],
          fromProcedure: from[1],
          toModule: to[0],
          toProcedure: to[1],
          line: idx + 1,
          crossModule: from[0].toLowerCase() !== to[0].toLowerCase(),
        };
      });
      const expectedPairs = new Set(
        edges.map(
          (e) =>
            `${e.fromModule.toLowerCase()}\0${e.fromProcedure.toLowerCase()}\u0001${e.toModule.toLowerCase()}\0${e.toProcedure.toLowerCase()}`,
        ),
      );

      const output = mod.formatReferenceMap(
        { project: "Fuzz.xlsm", modules: [], procedures, edges },
        { format: "mermaid", crossModuleOnly: false, includeUnreferenced: true },
      );
      const parsed = parseMermaidEdges(output);
      assert.equal(
        parsed.length,
        expectedPairs.size,
        "edge count must match unique canonical pairs",
      );

      const idToLabel = new Map();
      const labelToId = new Map();
      for (const e of parsed) {
        assert.ok(!mod.MERMAID_RESERVED_IDS.has(e.fromId.toLowerCase()), `reserved ID ${e.fromId}`);
        assert.ok(!mod.MERMAID_RESERVED_IDS.has(e.toId.toLowerCase()), `reserved ID ${e.toId}`);
        for (const [id, lbl] of [
          [e.fromId, e.fromLabel],
          [e.toId, e.toLabel],
        ]) {
          assert.ok(!/[[\]"<>\r\n]/.test(lbl), `unescaped char in label: ${lbl}`);
          if (idToLabel.has(id)) {
            assert.equal(idToLabel.get(id), lbl, `ID ${id} collided across two labels`);
          } else {
            idToLabel.set(id, lbl);
          }
          const lowLbl = lbl.toLowerCase();
          if (labelToId.has(lowLbl)) {
            assert.equal(labelToId.get(lowLbl), id, `label ${lbl} mapped to multiple IDs`);
          } else {
            labelToId.set(lowLbl, id);
          }
        }
      }
    },
  ),
  { numRuns: 200, seed: 20270689 },
);
console.log("ok   fast-check 200-trial Mermaid collision & escaping fuzz passed");
