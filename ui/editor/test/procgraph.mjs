import assert from "node:assert/strict";
import * as fc from "fast-check";
import { importTsModule } from "./_bundle.mjs";

const {
  buildProcedureDependencyGraphFromReferenceMap,
  buildProcedureEdgePath,
  computeProcedureFlow,
  computeProcedureLayout,
  domProcKey,
  filterProcedureGraph,
  formatProcedureGraphMermaid,
  PROC_NODE_H,
  PROC_NODE_W,
  procNodeId,
  rankProcedureSearchMatches,
} = await importTsModule("src/procgraph.ts");

function runTest(name, fn) {
  try {
    fn();
    console.log(`ok   ${name}`);
  } catch (err) {
    console.error(`FAIL ${name}`);
    console.error(err);
    process.exitCode = 1;
  }
}

function makeSampleWorkbookMap() {
  return {
    project: "MonthlyReport.xlsm",
    modules: [
      { name: "Main", kind: "Standard" },
      { name: "Data", kind: "Standard" },
      { name: "Report", kind: "Standard" },
      { name: "Common", kind: "Standard" },
      { name: "Calc", kind: "Standard" },
      { name: "Queue", kind: "Standard" },
      { name: "Settings", kind: "Standard" },
      { name: "Tools", kind: "Standard" },
    ],
    procedures: [
      {
        module: "Main",
        name: "RunMonthlyReport",
        kind: "Sub",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "Main",
        name: "ProcessMonth",
        kind: "Sub",
        visibility: "Public",
        line: 10,
        isEventHandler: false,
      },
      {
        module: "Data",
        name: "LoadSales",
        kind: "Sub",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "Data",
        name: "ValidateSales",
        kind: "Sub",
        visibility: "Public",
        line: 12,
        isEventHandler: false,
      },
      {
        module: "Report",
        name: "BuildSummary",
        kind: "Sub",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "Report",
        name: "PrintReport",
        kind: "Sub",
        visibility: "Public",
        line: 20,
        isEventHandler: false,
      },
      {
        module: "Report",
        name: "FormatHeader",
        kind: "Sub",
        visibility: "Private",
        line: 35,
        isEventHandler: false,
      },
      {
        module: "Common",
        name: "LastRow",
        kind: "Function",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "Common",
        name: "GetSheet",
        kind: "Function",
        visibility: "Public",
        line: 10,
        isEventHandler: false,
      },
      {
        module: "Common",
        name: "WriteLog",
        kind: "Sub",
        visibility: "Public",
        line: 20,
        isEventHandler: false,
      },
      {
        module: "Calc",
        name: "GetTotal",
        kind: "Function",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "Calc",
        name: "AddTax",
        kind: "Function",
        visibility: "Public",
        line: 12,
        isEventHandler: false,
      },
      {
        module: "Settings",
        name: "GetTaxRate",
        kind: "Function",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "Queue",
        name: "ProcessQueue",
        kind: "Sub",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
      {
        module: "Queue",
        name: "NextItem",
        kind: "Sub",
        visibility: "Private",
        line: 12,
        isEventHandler: false,
      },
      {
        module: "Queue",
        name: "RetryItem",
        kind: "Sub",
        visibility: "Private",
        line: 24,
        isEventHandler: false,
      },
      {
        module: "Tools",
        name: "ClearClipboard",
        kind: "Sub",
        visibility: "Public",
        line: 1,
        isEventHandler: false,
      },
    ],
    edges: [
      {
        fromModule: "Main",
        fromProcedure: "RunMonthlyReport",
        toModule: "Main",
        toProcedure: "ProcessMonth",
        line: 3,
        crossModule: false,
      },
      {
        fromModule: "Main",
        fromProcedure: "ProcessMonth",
        toModule: "Data",
        toProcedure: "LoadSales",
        line: 12,
        crossModule: true,
      },
      {
        fromModule: "Main",
        fromProcedure: "ProcessMonth",
        toModule: "Data",
        toProcedure: "ValidateSales",
        line: 13,
        crossModule: true,
      },
      {
        fromModule: "Main",
        fromProcedure: "ProcessMonth",
        toModule: "Report",
        toProcedure: "BuildSummary",
        line: 14,
        crossModule: true,
      },
      {
        fromModule: "Main",
        fromProcedure: "ProcessMonth",
        toModule: "Report",
        toProcedure: "PrintReport",
        line: 15,
        crossModule: true,
      },
      {
        fromModule: "Main",
        fromProcedure: "ProcessMonth",
        toModule: "Queue",
        toProcedure: "ProcessQueue",
        line: 16,
        crossModule: true,
      },
      {
        fromModule: "Data",
        fromProcedure: "LoadSales",
        toModule: "Common",
        toProcedure: "LastRow",
        line: 4,
        crossModule: true,
      },
      {
        fromModule: "Data",
        fromProcedure: "ValidateSales",
        toModule: "Common",
        toProcedure: "WriteLog",
        line: 15,
        crossModule: true,
      },
      {
        fromModule: "Report",
        fromProcedure: "BuildSummary",
        toModule: "Common",
        toProcedure: "GetSheet",
        line: 5,
        crossModule: true,
      },
      {
        fromModule: "Report",
        fromProcedure: "BuildSummary",
        toModule: "Calc",
        toProcedure: "GetTotal",
        line: 6,
        crossModule: true,
      },
      {
        fromModule: "Report",
        fromProcedure: "PrintReport",
        toModule: "Report",
        toProcedure: "FormatHeader",
        line: 22,
        crossModule: false,
      },
      {
        fromModule: "Calc",
        fromProcedure: "GetTotal",
        toModule: "Calc",
        toProcedure: "AddTax",
        line: 4,
        crossModule: false,
      },
      {
        fromModule: "Calc",
        fromProcedure: "AddTax",
        toModule: "Settings",
        toProcedure: "GetTaxRate",
        line: 15,
        crossModule: true,
      },
      // Cycle: ProcessQueue -> NextItem -> RetryItem -> ProcessQueue
      {
        fromModule: "Queue",
        fromProcedure: "ProcessQueue",
        toModule: "Queue",
        toProcedure: "NextItem",
        line: 5,
        crossModule: false,
      },
      {
        fromModule: "Queue",
        fromProcedure: "NextItem",
        toModule: "Queue",
        toProcedure: "RetryItem",
        line: 15,
        crossModule: false,
      },
      {
        fromModule: "Queue",
        fromProcedure: "RetryItem",
        toModule: "Queue",
        toProcedure: "ProcessQueue",
        line: 27,
        crossModule: false,
      },
    ],
  };
}

runTest(
  "transitive upstream/downstream flow, SCC cycles, and isolated grouping match report workflow",
  () => {
    const g = buildProcedureDependencyGraphFromReferenceMap(makeSampleWorkbookMap());
    assert.equal(g.nodes.length, 17);
    assert.equal(g.edges.length, 16);
    assert.equal(g.cycles.length, 1);
    assert.equal(g.cycles[0].length, 3);

    const clearClip = g.nodeById.get(procNodeId("Tools", "ClearClipboard"));
    assert.equal(clearClip.isIsolated, true);

    // Transitive flow around Report.BuildSummary:
    // Upstream callers: Main.ProcessMonth, Main.RunMonthlyReport
    // Downstream callees: Common.GetSheet, Calc.GetTotal, Calc.AddTax, Settings.GetTaxRate
    const focusId = procNodeId("Report", "BuildSummary");
    const flow = computeProcedureFlow(g, focusId, false);
    assert.deepEqual(
      [...flow.callers].sort(),
      [procNodeId("Main", "ProcessMonth"), procNodeId("Main", "RunMonthlyReport")].sort(),
    );
    assert.deepEqual(
      [...flow.callees].sort(),
      [
        procNodeId("Calc", "AddTax"),
        procNodeId("Calc", "GetTotal"),
        procNodeId("Common", "GetSheet"),
        procNodeId("Settings", "GetTaxRate"),
      ].sort(),
    );
    assert.equal(flow.both.size, 0);

    // Direct-only (1-hop) restricts strictly to ProcessMonth upstream and GetSheet + GetTotal downstream.
    const direct = computeProcedureFlow(g, focusId, true);
    assert.deepEqual([...direct.callers], [procNodeId("Main", "ProcessMonth")]);
    assert.deepEqual(
      [...direct.callees].sort(),
      [procNodeId("Calc", "GetTotal"), procNodeId("Common", "GetSheet")].sort(),
    );

    // Cycle flow around Queue.NextItem puts RetryItem and ProcessQueue into BOTH callers and callees!
    const cycleFlow = computeProcedureFlow(g, procNodeId("Queue", "NextItem"), false);
    assert.ok(cycleFlow.both.has(procNodeId("Queue", "ProcessQueue")));
    assert.ok(cycleFlow.both.has(procNodeId("Queue", "RetryItem")));
    assert.ok(cycleFlow.callers.has(procNodeId("Main", "RunMonthlyReport")));

    // Full layout must seed cycle entry point ProcessQueue downstream of ProcessMonth (never column 0).
    const fullFiltered = filterProcedureGraph(g, {});
    const fullLayout = computeProcedureLayout(
      fullFiltered.connectedNodes,
      fullFiltered.isolatedNodes,
      fullFiltered.edges,
    );
    const pmX = fullLayout.pos.get(procNodeId("Main", "ProcessMonth")).x;
    const pqX = fullLayout.pos.get(procNodeId("Queue", "ProcessQueue")).x;
    const niX = fullLayout.pos.get(procNodeId("Queue", "NextItem")).x;
    const riX = fullLayout.pos.get(procNodeId("Queue", "RetryItem")).x;
    assert.ok(
      pmX < pqX && pqX < niX && niX < riX,
      `cycle cols: pm=${pmX} pq=${pqX} ni=${niX} ri=${riX}`,
    );
  },
);

runTest(
  "interplay filters (edgePair, cycleModules, moduleFilter, hideUnrelated) isolate exact subsets",
  () => {
    const g = buildProcedureDependencyGraphFromReferenceMap(makeSampleWorkbookMap());

    // 1. Edge pair drill-down: Main -> Report shows ProcessMonth -> BuildSummary & PrintReport only.
    const edgeFiltered = filterProcedureGraph(g, {
      edgePairFilter: { fromModule: "Main", toModule: "Report" },
    });
    assert.equal(edgeFiltered.edges.length, 2);
    assert.equal(edgeFiltered.connectedNodes.length, 3);

    // 2. Hide unrelated around Report.BuildSummary compacts to 7 nodes & 6 edges.
    const compact = filterProcedureGraph(g, {
      focusId: procNodeId("Report", "BuildSummary"),
      hideUnrelated: true,
      directOnly: false,
    });
    assert.equal(compact.connectedNodes.length, 7);
    assert.equal(compact.edges.length, 6);
    assert.equal(compact.isolatedNodes.length, 0);

    // 3. Compact layout keeps callers strictly left of BuildSummary and callees strictly right.
    const laidOut = computeProcedureLayout(
      compact.connectedNodes,
      compact.isolatedNodes,
      compact.edges,
      {
        focusId: procNodeId("Report", "BuildSummary"),
        compactFocused: true,
        flow: compact.flow,
      },
    );
    const focusPos = laidOut.pos.get(procNodeId("Report", "BuildSummary"));
    for (const cid of compact.flow.callers) {
      assert.ok(laidOut.pos.get(cid).x < focusPos.x, `caller ${cid} must sit left of focus`);
    }
    for (const cid of compact.flow.callees) {
      assert.ok(laidOut.pos.get(cid).x > focusPos.x, `callee ${cid} must sit right of focus`);
    }

    // 4. Module filter with includeModuleNeighbors includes ONLY direct 1-hop neighbors
    //    and edges touching the target module (never cascading transitively through sorted edges).
    const modScoped = filterProcedureGraph(g, {
      moduleFilter: "Calc",
      includeModuleNeighbors: true,
    });
    const modScopedIds = new Set(modScoped.nodes.map((n) => n.id));
    assert.ok(modScopedIds.has(procNodeId("Calc", "GetTotal")));
    assert.ok(modScopedIds.has(procNodeId("Calc", "AddTax")));
    assert.ok(modScopedIds.has(procNodeId("Report", "BuildSummary")), "direct caller included");
    assert.ok(modScopedIds.has(procNodeId("Settings", "GetTaxRate")), "direct callee included");
    assert.ok(
      !modScopedIds.has(procNodeId("Main", "ProcessMonth")),
      "2-hop caller must NOT cascade into single-module scope",
    );
    assert.ok(
      !modScopedIds.has(procNodeId("Main", "RunMonthlyReport")),
      "3-hop caller must NOT cascade into single-module scope",
    );
    for (const e of modScoped.edges) {
      assert.ok(
        e.fromModule === "Calc" || e.toModule === "Calc",
        `unrelated external edge ${e.id} must not clutter single-module view`,
      );
    }
  },
);

runTest(
  "non-ASCII equal-length Japanese procedures stay distinct in graph, DOM keys, search, and Mermaid",
  () => {
    const jpMap = {
      project: '月次集計 "Q1" [本番].xlsm',
      modules: [
        { name: "Module1", kind: "Standard" },
        { name: "集計", kind: "Standard" },
        { name: "保存", kind: "Standard" },
      ],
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
          line: 8,
          isEventHandler: false,
        },
        {
          module: "Module1",
          name: "印刷",
          kind: "Sub",
          visibility: "Public",
          line: 14,
          isEventHandler: false,
        },
        {
          module: "Module1",
          name: "保存",
          kind: "Sub",
          visibility: "Public",
          line: 20,
          isEventHandler: false,
        },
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
          module: "保存",
          name: "未使用",
          kind: "Sub",
          visibility: "Private",
          line: 10,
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
          line: 9,
          crossModule: false,
        },
        {
          fromModule: "集計",
          fromProcedure: "実行",
          toModule: "保存",
          toProcedure: "実行",
          line: 3,
          crossModule: true,
        },
      ],
    };

    const g = buildProcedureDependencyGraphFromReferenceMap(jpMap);
    assert.equal(g.nodes.length, 7);
    assert.equal(g.edges.length, 4);
    assert.equal(g.cycles.length, 0);

    // DOM keys contain zero NUL bytes and stay unique across equal-length Japanese pairs.
    const domKeys = new Set(g.nodes.map((n) => domProcKey(n.id)));
    assert.equal(domKeys.size, 7);
    for (const k of domKeys) {
      assert.ok(!k.includes("\0"), "DOM proc key must never contain NUL");
    }

    // Search finds exact Japanese procedure.
    const hits = rankProcedureSearchMatches(g.nodes, "集計", 10);
    assert.ok(hits.some((n) => n.module === "Module1" && n.name === "集計"));

    // Collision-free Mermaid export preserves all 4 edges with distinct IDs and 0 self-loops.
    const filtered = filterProcedureGraph(g, {});
    const mmd = formatProcedureGraphMermaid(
      filtered.connectedNodes,
      filtered.edges,
      filtered.isolatedNodes,
      jpMap.project,
    );
    const edgeLines = mmd.split("\n").filter((l) => l.includes(" --> "));
    assert.equal(edgeLines.length, 4, mmd);
    for (const line of edgeLines) {
      const m = /^\s*([A-Za-z0-9_]+)\[".*"\] --> ([A-Za-z0-9_]+)\[".*"\]$/.exec(line);
      assert.ok(m, `invalid Mermaid edge syntax: ${line}`);
      assert.notEqual(m[1], m[2], `spurious self-loop on ${line}`);
    }
    assert.ok(mmd.includes('["Module1.集計"]'));
    assert.ok(mmd.includes('["Module1.印刷"]'));
    assert.ok(mmd.includes('["Module1.保存"]'));
    assert.ok(mmd.includes('["集計.実行"]'));
    assert.ok(mmd.includes('["保存.実行"]'));
  },
);

runTest(
  "large 600-procedure workbook packs into balanced landscape multi-lanes with zero overlaps",
  () => {
    const modules = [];
    const procedures = [];
    const edges = [];
    for (let m = 0; m < 120; m++) {
      const modName = `Mod${String(m).padStart(3, "0")}`;
      modules.push({ name: modName, kind: "Standard" });
      for (let p = 0; p < 5; p++) {
        procedures.push({
          module: modName,
          name: `Proc_${p}`,
          kind: "Sub",
          visibility: "Public",
          line: p * 10 + 1,
          isEventHandler: false,
        });
      }
    }
    // Connect layer 0 -> layer 1 -> layer 2 -> layer 3
    for (let m = 0; m < 90; m++) {
      const fromMod = `Mod${String(m).padStart(3, "0")}`;
      const toMod = `Mod${String(m + 30).padStart(3, "0")}`;
      edges.push({
        fromModule: fromMod,
        fromProcedure: "Proc_0",
        toModule: toMod,
        toProcedure: "Proc_1",
        line: 3,
        crossModule: true,
      });
      edges.push({
        fromModule: fromMod,
        fromProcedure: "Proc_1",
        toModule: toMod,
        toProcedure: "Proc_2",
        line: 13,
        crossModule: true,
      });
    }
    const g = buildProcedureDependencyGraphFromReferenceMap({
      project: "MegaBook.xlsm",
      modules,
      procedures,
      edges,
    });
    const filtered = filterProcedureGraph(g, { hideIsolated: true });
    const laid = computeProcedureLayout(
      filtered.connectedNodes,
      filtered.isolatedNodes,
      filtered.edges,
    );
    assert.equal(laid.pos.size, filtered.connectedNodes.length);
    // Multi-lane packing prevents vertical skyscraper: aspect stays reasonable.
    assert.ok(laid.width > 1000 && laid.height < 4000, `dims=${laid.width}x${laid.height}`);

    // Zero overlaps between any two placed nodes!
    const pts = [...laid.pos.values()];
    for (let i = 0; i < pts.length; i++) {
      for (let j = i + 1; j < pts.length; j++) {
        const overlapX = Math.abs(pts[i].x - pts[j].x) < PROC_NODE_W - 1;
        const overlapY = Math.abs(pts[i].y - pts[j].y) < PROC_NODE_H - 1;
        assert.ok(!(overlapX && overlapY), `overlap between node ${i} and ${j}`);
      }
    }
  },
);

runTest(
  "fast-check 200-trial Unicode/cycle/layout/Mermaid property fuzz upholds all invariants",
  () => {
    const unicodeNameArb = fc.oneof(
      fc.constantFrom(
        "集計",
        "印刷",
        "保存",
        "計算",
        "実行",
        "end",
        "subgraph",
        "class",
        "Main",
        "A__B",
        "B__C",
        "ÉÈ",
        "ÀÂ",
        "ÜÖ",
        "Тест",
        "تقرير",
      ),
      fc
        .string({ minLength: 1, maxLength: 10 })
        .filter(
          (s) => s.trim().length > 0 && !s.includes("\0") && !s.includes("\n") && !s.includes("\r"),
        ),
    );

    fc.assert(
      fc.property(
        fc.uniqueArray(fc.tuple(unicodeNameArb, unicodeNameArb), {
          minLength: 1,
          maxLength: 24,
          selector: ([m, p]) => `${m.toLowerCase()}\0${p.toLowerCase()}`,
        }),
        fc.array(fc.tuple(fc.nat(23), fc.nat(23)), { minLength: 0, maxLength: 40 }),
        fc.boolean(),
        (pairs, rawEdges, directOnly) => {
          const modSet = new Set(pairs.map(([m]) => m));
          const map = {
            project: "Fuzz.xlsm",
            modules: [...modSet].map((name) => ({ name, kind: "Standard" })),
            procedures: pairs.map(([module, name], idx) => ({
              module,
              name,
              kind: "Sub",
              visibility: "Public",
              line: idx + 1,
              isEventHandler: false,
            })),
            edges: rawEdges.map(([a, b], idx) => {
              const from = pairs[a % pairs.length];
              const to = pairs[b % pairs.length];
              return {
                fromModule: from[0],
                fromProcedure: from[1],
                toModule: to[0],
                toProcedure: to[1],
                line: idx + 2,
                crossModule: from[0].toLowerCase() !== to[0].toLowerCase(),
              };
            }),
          };

          const g = buildProcedureDependencyGraphFromReferenceMap(map);
          assert.equal(g.nodes.length, pairs.length);

          // 1. DOM keys never contain NUL and stay bijective.
          const dk = new Set(g.nodes.map((n) => domProcKey(n.id)));
          assert.equal(dk.size, g.nodes.length);
          for (const k of dk) assert.ok(!k.includes("\0"));

          // 2. Layout places every node with finite coords and zero overlaps.
          const filt = filterProcedureGraph(g, {});
          const layout = computeProcedureLayout(
            filt.connectedNodes,
            filt.isolatedNodes,
            filt.edges,
          );
          assert.equal(layout.pos.size, filt.nodes.length);
          const pts = [...layout.pos.values()];
          for (const pt of pts) {
            assert.ok(Number.isFinite(pt.x) && Number.isFinite(pt.y));
          }
          for (let i = 0; i < pts.length; i++) {
            for (let j = i + 1; j < pts.length; j++) {
              const ox = Math.abs(pts[i].x - pts[j].x) < PROC_NODE_W - 1;
              const oy = Math.abs(pts[i].y - pts[j].y) < PROC_NODE_H - 1;
              assert.ok(!(ox && oy), "procedure layout must never overlap");
            }
          }

          // 3. Edge paths are valid SVG path strings.
          for (const e of filt.edges) {
            const d = buildProcedureEdgePath(
              layout.pos.get(e.from),
              layout.pos.get(e.to),
              PROC_NODE_W,
              PROC_NODE_H,
              e.isSelfLoop,
            );
            assert.ok(d.startsWith("M") && !d.includes("NaN"));
          }

          // 4. Transitive/direct flow highlight never contains focusId in callers or callees.
          const focus = g.nodes[0].id;
          const flow = computeProcedureFlow(g, focus, directOnly);
          assert.ok(!flow.callers.has(focus) && !flow.callees.has(focus));

          // 5. Mermaid export preserves exact edge count with distinct node IDs per distinct procedure.
          const mmd = formatProcedureGraphMermaid(
            filt.connectedNodes,
            filt.edges,
            filt.isolatedNodes,
            map.project,
          );
          const mmdEdges = mmd
            .split("\n")
            .filter((l) => l.includes(" --> ") || l.includes(" -.-> "));
          assert.equal(mmdEdges.length, filt.edges.length);
        },
      ),
      { numRuns: 200 },
    );
  },
);

runTest(
  "procedure scope parity: 1-hop, 2-hop, and Chain compute exact hop distances and compact subgraphs",
  () => {
    const g = buildProcedureDependencyGraphFromReferenceMap(makeSampleWorkbookMap());
    const focusId = procNodeId("Report", "BuildSummary");

    // 1-hop: BuildSummary + ProcessMonth (caller dist 1) + GetSheet & GetTotal (callees dist 1) = 4 nodes
    const hop1 = filterProcedureGraph(g, { focusId, scope: "1-hop" });
    assert.equal(hop1.nodes.length, 4);
    assert.equal(hop1.flow.distances.get(focusId), 0);
    assert.equal(hop1.flow.distances.get(procNodeId("Main", "ProcessMonth")), 1);
    assert.equal(hop1.flow.distances.get(procNodeId("Calc", "GetTotal")), 1);
    assert.equal(hop1.flow.distances.get(procNodeId("Main", "RunMonthlyReport")), undefined);

    // 2-hop: adds RunMonthlyReport (caller dist 2) and AddTax (callee dist 2) = 6 nodes (excludes 3-hop GetTaxRate!)
    const hop2 = filterProcedureGraph(g, { focusId, scope: "2-hop" });
    assert.equal(hop2.nodes.length, 6);
    assert.equal(hop2.flow.distances.get(procNodeId("Main", "RunMonthlyReport")), 2);
    assert.equal(hop2.flow.distances.get(procNodeId("Calc", "AddTax")), 2);
    assert.equal(hop2.flow.distances.get(procNodeId("Settings", "GetTaxRate")), undefined);

    // Chain: adds 3-hop GetTaxRate = all 7 nodes in full upstream+downstream chain
    const chain = filterProcedureGraph(g, { focusId, scope: "chain" });
    assert.equal(chain.nodes.length, 7);
    assert.equal(chain.flow.distances.get(procNodeId("Settings", "GetTaxRate")), 3);
  },
);

runTest(
  "long multi-lane forward edges route cleanly into alternating vertical gutters with 0 NaN",
  () => {
    const src = { x: 140, y: 200 };
    const dst = { x: 960, y: 205 };
    const d0 = buildProcedureEdgePath(src, dst, PROC_NODE_W, PROC_NODE_H, false, 0);
    const d1 = buildProcedureEdgePath(src, dst, PROC_NODE_W, PROC_NODE_H, false, 1);
    assert.ok(d0.startsWith("M") && !d0.includes("NaN"));
    assert.ok(d1.startsWith("M") && !d1.includes("NaN"));
    assert.notEqual(d0, d1, "adjacent long horizontal edges should alternate gutter channels");
  },
);

runTest(
  "mega-scale 2,500-procedure / 5,000-call graph builds, flows, and lays out cleanly under budget",
  () => {
    const modules = [];
    const procedures = [];
    const edges = [];
    const modCount = 125;
    const perMod = 20;
    for (let m = 0; m < modCount; m++) {
      const mod = `Mod${String(m).padStart(3, "0")}`;
      modules.push({ name: mod, kind: "Standard" });
      for (let p = 0; p < perMod; p++) {
        procedures.push({
          module: mod,
          name: `Proc_${p}`,
          kind: "Sub",
          visibility: "Public",
          line: p * 8 + 1,
          isEventHandler: false,
        });
      }
    }
    for (let m = 0; m < modCount; m++) {
      const mod = `Mod${String(m).padStart(3, "0")}`;
      const nextMod = `Mod${String((m + 1) % modCount).padStart(3, "0")}`;
      for (let p = 0; p < perMod; p++) {
        if (p + 1 < perMod) {
          edges.push({
            fromModule: mod,
            fromProcedure: `Proc_${p}`,
            toModule: mod,
            toProcedure: `Proc_${p + 1}`,
            line: p * 8 + 3,
            crossModule: false,
          });
        }
        if (p < 18 && m + 1 < modCount) {
          edges.push({
            fromModule: mod,
            fromProcedure: `Proc_${p}`,
            toModule: nextMod,
            toProcedure: `Proc_${(p + 1) % perMod}`,
            line: p * 8 + 4,
            crossModule: true,
          });
        }
      }
    }
    const t0 = performance.now();
    const g = buildProcedureDependencyGraphFromReferenceMap({
      project: "Mega2500.xlsm",
      modules,
      procedures,
      edges,
    });
    const filt = filterProcedureGraph(g, { hideIsolated: true });
    const flow = computeProcedureFlow(g, g.nodes[0].id, false);
    const layout = computeProcedureLayout(filt.connectedNodes, filt.isolatedNodes, filt.edges);
    const elapsedMs = performance.now() - t0;

    assert.equal(g.nodes.length, 2500);
    assert.ok(g.edges.length >= 4500);
    assert.equal(layout.pos.size, filt.nodes.length);
    assert.ok(flow.callees.size > 10);
    assert.ok(
      elapsedMs < 1500,
      `expected <1500ms for 2,500-proc pure pipeline, got ${elapsedMs.toFixed(1)}ms`,
    );
  },
);
