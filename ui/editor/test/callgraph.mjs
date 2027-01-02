import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  buildCallHierarchy,
  buildModuleDependencyGraph,
  buildModuleDependencyGraphFromReferenceMap,
  buildProjectCallGraph,
  buildProjectCallGraphFromReferenceMap,
  formatDependencyGraphMermaid,
} = await importTsModule("src/callgraph.ts");

const sampleModules = [
  {
    project: "Sales.xlsm",
    module: "ThisWorkbook",
    source: ["Option Explicit", "Private Sub Workbook_Open()", "    RunStartup", "End Sub"].join(
      "\n",
    ),
  },
  {
    project: "Sales.xlsm",
    module: "Main",
    source: [
      "Option Explicit",
      "Public Sub RunStartup()",
      "    Dim total As Double",
      "    total = TaxCalc.ComputeTax(100)",
      "    ' ComputeTax(999) inside a comment should be ignored",
      '    Dim s As String: s = "ComputeTax(123)"',
      "    LogHelper.WriteLog total",
      "End Sub",
    ].join("\n"),
  },
  {
    project: "Sales.xlsm",
    module: "TaxCalc",
    source: [
      "Option Explicit",
      "Public Function ComputeTax(ByVal amount As Double) As Double",
      "    ComputeTax = amount * 0.08",
      "    LogHelper.WriteLog ComputeTax",
      "End Function",
    ].join("\n"),
  },
  {
    project: "Sales.xlsm",
    module: "LogHelper",
    source: [
      "Option Explicit",
      "Public Sub WriteLog(ByVal msg As Variant)",
      "    Debug.Print msg",
      "End Sub",
    ].join("\n"),
  },
  {
    project: "Sales.xlsm",
    module: "OrphanMod",
    source: ["Option Explicit", "Public Sub NeverCalled()", "End Sub"].join("\n"),
  },
];

const graph = buildProjectCallGraph(sampleModules);
assert.equal(graph.procedures.length, 5);
assert.equal(graph.callSites.length, 4);

// Incoming hierarchy for WriteLog reaches Workbook_Open through both Main and TaxCalc.
const incoming = buildCallHierarchy(graph, "LogHelper", "WriteLog", "incoming");
assert.ok(incoming);
assert.equal(incoming.procedure, "WriteLog");
assert.equal(incoming.children.length, 2);
const mainCaller = incoming.children.find((c) => c.procedure === "RunStartup");
assert.ok(mainCaller);
assert.equal(mainCaller.children.length, 1);
assert.equal(mainCaller.children[0].procedure, "Workbook_Open");
assert.equal(mainCaller.children[0].isEntryPoint, true);

// Outgoing hierarchy for Workbook_Open reaches ComputeTax and WriteLog.
const outgoing = buildCallHierarchy(graph, "ThisWorkbook", "Workbook_Open", "outgoing");
assert.ok(outgoing);
assert.equal(outgoing.children[0].procedure, "RunStartup");
assert.equal(outgoing.children[0].children.length, 2);

// Module Dependency Graph detects isolated OrphanMod and 0 cycles.
const dep = buildModuleDependencyGraph(sampleModules, graph);
assert.equal(dep.nodes.length, 5);
assert.equal(dep.cycles.length, 0);
assert.equal(dep.nodes.find((n) => n.module === "OrphanMod")?.isIsolated, true);
assert.equal(dep.nodes.find((n) => n.module === "Main")?.isHub, true);

// Cycle detection (ModA <-> ModB).
const cyclicModules = [
  {
    module: "ModA",
    source: "Public Sub Alpha()\n    Beta\nEnd Sub",
  },
  {
    module: "ModB",
    source: "Public Sub Beta()\n    Alpha\nEnd Sub",
  },
];
const cyclicGraph = buildProjectCallGraph(cyclicModules);
const cyclicTree = buildCallHierarchy(cyclicGraph, "ModA", "Alpha", "outgoing");
assert.ok(cyclicTree);
assert.equal(cyclicTree.children[0].procedure, "Beta");
assert.equal(cyclicTree.children[0].children[0].isCycle, true);

const cyclicDep = buildModuleDependencyGraph(cyclicModules, cyclicGraph);
assert.equal(cyclicDep.cycles.length, 1);
assert.deepEqual(cyclicDep.cycles[0], ["ModA", "ModB"]);
assert.equal(
  cyclicDep.edges.every((e) => e.inCycle),
  true,
);

const mermaid = formatDependencyGraphMermaid(cyclicDep);
assert.ok(mermaid.includes("flowchart LR"));
assert.ok(mermaid.includes("ModA -.->|1 call| ModB"));

// Full-project ReferenceMapData adapter includes all open & unopened modules and semantic edges.
const refMap = {
  project: "Workbook.xlsm",
  modules: [
    { name: "Runner", kind: "Standard" },
    { name: "Helper", kind: "Standard" },
    { name: "Sheet1", kind: "Document" },
  ],
  procedures: [
    {
      module: "Runner",
      name: "Main",
      kind: "Sub",
      visibility: "Public",
      line: 3,
      isEventHandler: false,
    },
    {
      module: "Helper",
      name: "DoubleIt",
      kind: "Function",
      visibility: "Public",
      line: 2,
      isEventHandler: false,
    },
  ],
  edges: [
    {
      fromModule: "Runner",
      fromProcedure: "Main",
      toModule: "Helper",
      toProcedure: "DoubleIt",
      line: 5,
      crossModule: true,
    },
  ],
};
const refGraph = buildProjectCallGraphFromReferenceMap(refMap);
assert.equal(refGraph.procedures.length, 2);
assert.equal(refGraph.callSites.length, 1);
const refDep = buildModuleDependencyGraphFromReferenceMap(refMap);
assert.equal(refDep.nodes.length, 3);
assert.equal(refDep.edges.length, 1);
assert.equal(refDep.edges[0].from, "Runner");
assert.equal(refDep.edges[0].to, "Helper");

// DepGraph label truncation keeps wide CJK/emoji module names inside the fixed SVG node box.
const { truncateGraphLabel } = await importTsModule("src/depgraphdialog.ts");
assert.equal(truncateGraphLabel("Module1"), "Module1");
assert.equal(truncateGraphLabel("Module12345678901"), "Module12345678901");
assert.equal(truncateGraphLabel("VeryLongModuleNameHere"), "VeryLongModuleN\u2026");
const jpTrimmed = truncateGraphLabel("売上データ集計モジュール");
assert.ok(
  jpTrimmed.endsWith("\u2026"),
  `Expected wide Japanese label to truncate, got ${jpTrimmed}`,
);
assert.ok(
  Array.from(jpTrimmed).length <= 9,
  `Expected <=9 chars for wide CJK label in 136px box, got ${jpTrimmed}`,
);
// Must never split surrogate pairs
const emojiTrimmed = truncateGraphLabel("🔥🚀🎉🌟💡🔧📊📈🎯📌");
assert.ok(!/[\uD800-\uDFFF]/.test(emojiTrimmed.replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, "")));

// Japanese / non-ASCII Call Hierarchy & collision-free Mermaid export (#542).
const jpModules = [
  {
    module: "集計",
    source: [
      "Sub Main()",
      "    Call 印刷",
      "End Sub",
      "",
      "Sub 集計()",
      "    Call 印刷",
      "End Sub",
      "",
      "Sub 印刷()",
      "    出力",
      "End Sub",
    ].join("\n"),
  },
  {
    module: "印刷",
    source: "Public Sub 出力()\nEnd Sub\n",
  },
];
const jpGraph = buildProjectCallGraph(jpModules);
assert.ok(jpGraph.procedures.some((p) => p.module === "集計" && p.name === "集計"));
assert.ok(jpGraph.procedures.some((p) => p.module === "集計" && p.name === "印刷"));

const jpMainOut = buildCallHierarchy(jpGraph, "集計", "Main", "outgoing");
assert.ok(jpMainOut);
assert.equal(jpMainOut.children.length, 1);
assert.equal(jpMainOut.children[0].procedure, "印刷");

const jpAggOut = buildCallHierarchy(jpGraph, "集計", "集計", "outgoing");
assert.ok(jpAggOut);
assert.equal(jpAggOut.children.length, 1);
assert.equal(jpAggOut.children[0].procedure, "印刷");

const jpPrintIn = buildCallHierarchy(jpGraph, "集計", "印刷", "incoming");
assert.ok(jpPrintIn);
assert.deepEqual(jpPrintIn.children.map((c) => c.procedure).sort(), ["Main", "集計"]);

// Two equal-length Japanese module names (`集計` and `印刷`) must not collide in Mermaid IDs.
const jpDep = buildModuleDependencyGraph(jpModules, jpGraph);
const jpMermaid = formatDependencyGraphMermaid(jpDep);
assert.ok(jpMermaid.includes('M1["集計 (3)"]') || jpMermaid.includes('M2["集計 (3)"]'));
assert.ok(jpMermaid.includes('M1["印刷 (1)"]') || jpMermaid.includes('M2["印刷 (1)"]'));
assert.ok(
  !jpMermaid.includes("__["),
  `Non-ASCII Mermaid node IDs must not collapse to __: ${jpMermaid}`,
);

// Mermaid reserved keywords (e.g. `end`, `subgraph`) and special chars must never break output.
const reservedDep = buildModuleDependencyGraph(
  [
    { module: "end", source: "Public Sub A()\nEnd Sub\n" },
    { module: "subgraph", source: "Public Sub B()\n    end.A\nEnd Sub\n" },
  ],
  buildProjectCallGraph([
    { module: "end", source: "Public Sub A()\nEnd Sub\n" },
    { module: "subgraph", source: "Public Sub B()\n    end.A\nEnd Sub\n" },
  ]),
);
const reservedMermaid = formatDependencyGraphMermaid(reservedDep);
assert.ok(
  !/^\s*(?:end|subgraph)\[/m.test(reservedMermaid),
  `Reserved Mermaid ID used: ${reservedMermaid}`,
);
assert.ok(reservedMermaid.includes('["end (1)"]') && reservedMermaid.includes('["subgraph (1)"]'));

console.log("callgraph.mjs: all assertions passed");
