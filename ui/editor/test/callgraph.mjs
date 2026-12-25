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

console.log("callgraph.mjs: all assertions passed");
