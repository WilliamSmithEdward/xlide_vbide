import assert from "node:assert/strict";
import * as fc from "fast-check";
import { importTsModule } from "./_bundle.mjs";

const {
  clampDepGraphSize,
  computeCircularPositions,
  computeFocalPositions,
  computeLayeredPositions,
  computeNeighborhood,
  DEPGRAPH_MIN_HEIGHT,
  DEPGRAPH_MIN_WIDTH,
  filterGraphNodesAndEdges,
  rankModuleSearchMatches,
  truncateGraphLabel,
} = await importTsModule("src/depgraphdialog.ts");

function makeSyntheticLargeWorkbook() {
  // Mirrors the reported 122-module, 528-edge, 5-cycle project topology:
  // 70 UI/form callers -> 30 mid-tier services (with 5 cycles) -> 22 shared utilities.
  const nodes = [];
  const edges = [];
  const edgeSet = new Set();
  const addEdge = (from, to, inCycle = false) => {
    if (from === to) return;
    const key = `${from}->${to}`;
    if (edgeSet.has(key)) return;
    edgeSet.add(key);
    edges.push({ from, to, callCount: 2, inCycle });
  };

  for (let i = 0; i < 70; i++) nodes.push({ name: `FormEntry_${i}`, tier: 0 });
  for (let i = 0; i < 30; i++) nodes.push({ name: `ServiceCore_${i}`, tier: 1 });
  for (let i = 0; i < 22; i++) nodes.push({ name: `UtilCommon_${i}`, tier: 2 });

  // 5 circular dependency groups inside mid-tier services.
  const cycles = [];
  const cycleSet = new Set();
  for (let c = 0; c < 5; c++) {
    const a = `ServiceCore_${c * 2}`;
    const b = `ServiceCore_${c * 2 + 1}`;
    cycles.push([a, b]);
    cycleSet.add(a);
    cycleSet.add(b);
    addEdge(a, b, true);
    addEdge(b, a, true);
  }

  // Wire ~518 cross-tier edges deterministically.
  for (let i = 0; i < 70; i++) {
    const from = `FormEntry_${i}`;
    for (let k = 0; k < 4; k++) {
      addEdge(from, `ServiceCore_${(i * 3 + k * 7) % 30}`);
    }
    for (let k = 0; k < 2; k++) {
      addEdge(from, `UtilCommon_${(i * 5 + k * 3) % 22}`);
    }
  }
  for (let i = 0; i < 30; i++) {
    const from = `ServiceCore_${i}`;
    for (let k = 0; k < 3; k++) {
      addEdge(from, `UtilCommon_${(i * 2 + k * 5) % 22}`);
    }
  }

  const inDeg = new Map();
  const outDeg = new Map();
  for (const e of edges) {
    outDeg.set(e.from, (outDeg.get(e.from) ?? 0) + 1);
    inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);
  }

  const graphNodes = nodes.map((n) => {
    const inc = inDeg.get(n.name) ?? 0;
    const out = outDeg.get(n.name) ?? 0;
    return {
      module: n.name,
      project: "Workbook.xlsm",
      procedureCount: 8,
      inDegree: inc,
      outDegree: out,
      inCycle: cycleSet.has(n.name),
      isHub: inc + out >= 12,
      isIsolated: inc === 0 && out === 0,
    };
  });

  return { nodes: graphNodes, edges, cycles };
}

function assertNoOverlapAndInBounds(positioned, label) {
  const entries = [...positioned.pos.entries()];
  for (const [mod, p] of entries) {
    assert.ok(Number.isFinite(p.x) && Number.isFinite(p.y), `${label}: non-finite pos for ${mod}`);
    assert.ok(
      p.x - 68 >= -1 && p.x + 68 <= positioned.width + 1,
      `${label}: ${mod} x=${p.x} out of [0, ${positioned.width}]`,
    );
    assert.ok(
      p.y - 15 >= -1 && p.y + 15 <= positioned.height + 1,
      `${label}: ${mod} y=${p.y} out of [0, ${positioned.height}]`,
    );
  }
  for (let i = 0; i < entries.length; i++) {
    const [m1, p1] = entries[i];
    for (let j = i + 1; j < entries.length; j++) {
      const [m2, p2] = entries[j];
      const overlapX = Math.abs(p1.x - p2.x) < 135;
      const overlapY = Math.abs(p1.y - p2.y) < 29;
      assert.ok(
        !(overlapX && overlapY),
        `${label}: nodes ${m1}(${p1.x},${p1.y}) and ${m2}(${p2.x},${p2.y}) overlap`,
      );
    }
  }
}

let passed = 0;
function check(name, fn) {
  fn();
  console.log(`ok   ${name}`);
  passed++;
}

// 1. Large 122-module / 520-edge workbook uses landscape horizontal tiers (TB) and groups cycle pairs adjacently.
check(
  "122-module 3-layer workbook switches to landscape TB tiers with adjacent cycle pairs and zero overlaps",
  () => {
    const graph = makeSyntheticLargeWorkbook();
    const laid = computeLayeredPositions(graph.nodes, graph.edges, { preferredAspect: 1.85 });
    assert.equal(laid.orientation, "tb");
    assert.ok(laid.bands.length >= 2, `expected tier bands, got ${laid.bands.length}`);
    assert.ok(
      laid.width > laid.height,
      `expected landscape width > height, got ${laid.width}x${laid.height}`,
    );
    assertNoOverlapAndInBounds(laid, "122-module-tb");
    // Verify every 2-module cycle pair sits side-by-side on the same visual row!
    for (const [a, b] of graph.cycles) {
      const pa = laid.pos.get(a);
      const pb = laid.pos.get(b);
      assert.ok(pa && pb, `missing pos for cycle ${a}<->${b}`);
      assert.ok(
        Math.abs(pa.y - pb.y) < 1,
        `cycle pair ${a}<->${b} split across rows (${pa.y} vs ${pb.y})`,
      );
      assert.ok(
        Math.abs(pa.x - pb.x) <= 165,
        `cycle pair ${a}<->${b} not adjacent (dx=${Math.abs(pa.x - pb.x)})`,
      );
    }
  },
);

// 2. Compact / deep-pipeline graphs preserve clean Left-to-Right (LR) columns.
check("deep narrow 12-module pipeline stays in Left-to-Right LR columns", () => {
  const nodes = Array.from({ length: 12 }, (_, i) => ({
    module: `Stage${i}`,
    project: "P",
    procedureCount: 3,
    inDegree: i === 0 ? 0 : 1,
    outDegree: i === 11 ? 0 : 1,
    inCycle: false,
    isHub: false,
    isIsolated: false,
  }));
  const edges = Array.from({ length: 11 }, (_, i) => ({
    from: `Stage${i}`,
    to: `Stage${i + 1}`,
    callCount: 1,
    inCycle: false,
  }));
  const laid = computeLayeredPositions(nodes, edges);
  assert.equal(laid.orientation, "lr");
  assert.equal(laid.bands.length, 0);
  assertNoOverlapAndInBounds(laid, "deep-lr");
});

// 3. computeNeighborhood + filterGraphNodesAndEdges 1-hop vs 2-hop accuracy.
check("computeNeighborhood and filterGraphNodesAndEdges isolate exact 1-hop and 2-hop sets", () => {
  const chainNodes = ["A", "B", "C", "D", "E", "Iso"].map((m) => ({
    module: m,
    project: "P",
    procedureCount: 2,
    inDegree: m === "A" || m === "Iso" ? 0 : 1,
    outDegree: m === "E" || m === "Iso" ? 0 : 1,
    inCycle: false,
    isHub: false,
    isIsolated: m === "Iso",
  }));
  const chainEdges = [
    { from: "A", to: "B", callCount: 1, inCycle: false },
    { from: "B", to: "C", callCount: 1, inCycle: false },
    { from: "C", to: "D", callCount: 1, inCycle: false },
    { from: "D", to: "E", callCount: 1, inCycle: false },
  ];
  const graph = { nodes: chainNodes, edges: chainEdges, cycles: [] };

  const hop1 = computeNeighborhood(chainEdges, "C", 1);
  assert.deepEqual([...hop1.keys()].sort(), ["B", "C", "D"]);
  assert.equal(hop1.get("C"), 0);
  assert.equal(hop1.get("B"), 1);
  assert.equal(hop1.get("D"), 1);

  const hop2 = computeNeighborhood(chainEdges, "C", 2);
  assert.deepEqual([...hop2.keys()].sort(), ["A", "B", "C", "D", "E"]);
  assert.equal(hop2.get("A"), 2);
  assert.equal(hop2.get("E"), 2);

  const f1 = filterGraphNodesAndEdges(graph, {
    filter: "",
    cyclesOnly: false,
    hideIsolated: true,
    scope: "1-hop",
    focusedModule: "C",
  });
  assert.equal(f1.effectiveScope, "1-hop");
  assert.deepEqual(f1.visibleNodes.map((n) => n.module).sort(), ["B", "C", "D"]);
  assert.equal(f1.visibleEdges.length, 2);

  // Focusing an isolated node keeps it visible even when hideIsolated=true.
  const fIso = filterGraphNodesAndEdges(graph, {
    filter: "",
    cyclesOnly: false,
    hideIsolated: true,
    scope: "1-hop",
    focusedModule: "Iso",
  });
  assert.deepEqual(
    fIso.visibleNodes.map((n) => n.module),
    ["Iso"],
  );

  // No focus falls back cleanly to "all".
  const fNoFocus = filterGraphNodesAndEdges(graph, {
    filter: "",
    cyclesOnly: false,
    hideIsolated: true,
    scope: "1-hop",
    focusedModule: null,
  });
  assert.equal(fNoFocus.effectiveScope, "all");
  assert.equal(fNoFocus.visibleNodes.length, 5);
});

// 4. computeFocalPositions places callers left, center+mutual middle, callees right, zero overlap even on 50-caller mega-hub!
check(
  "computeFocalPositions handles mega-hub with 50 callers, 2 mutual cycles, and 12 callees",
  () => {
    const nodes = [
      {
        module: "Hub",
        project: "P",
        procedureCount: 20,
        inDegree: 52,
        outDegree: 14,
        inCycle: true,
        isHub: true,
        isIsolated: false,
      },
    ];
    const edges = [];
    for (let i = 0; i < 50; i++) {
      nodes.push({
        module: `Caller_${i}`,
        project: "P",
        procedureCount: 3,
        inDegree: 0,
        outDegree: 1,
        inCycle: false,
        isHub: false,
        isIsolated: false,
      });
      edges.push({ from: `Caller_${i}`, to: "Hub", callCount: 1, inCycle: false });
    }
    for (let i = 0; i < 2; i++) {
      nodes.push({
        module: `Mutual_${i}`,
        project: "P",
        procedureCount: 4,
        inDegree: 1,
        outDegree: 1,
        inCycle: true,
        isHub: false,
        isIsolated: false,
      });
      edges.push({ from: `Mutual_${i}`, to: "Hub", callCount: 1, inCycle: true });
      edges.push({ from: "Hub", to: `Mutual_${i}`, callCount: 1, inCycle: true });
    }
    for (let i = 0; i < 12; i++) {
      nodes.push({
        module: `Callee_${i}`,
        project: "P",
        procedureCount: 3,
        inDegree: 1,
        outDegree: 0,
        inCycle: false,
        isHub: false,
        isIsolated: false,
      });
      edges.push({ from: "Hub", to: `Callee_${i}`, callCount: 1, inCycle: false });
    }

    const focal = computeFocalPositions(nodes, edges, "Hub");
    assertNoOverlapAndInBounds(focal, "mega-hub-focal");
    const hubPos = focal.pos.get("Hub");
    assert.ok(
      focal.groupLabels?.some((l) => l.kind === "callers" && l.count === 50) &&
        focal.groupLabels?.some((l) => l.kind === "callees" && l.count === 12),
      `expected callers(50) and callees(12) group labels, got ${JSON.stringify(focal.groupLabels)}`,
    );
    for (let i = 0; i < 50; i++) {
      assert.ok(focal.pos.get(`Caller_${i}`).x < hubPos.x, `Caller_${i} must be left of Hub`);
    }
    for (let i = 0; i < 2; i++) {
      assert.equal(focal.pos.get(`Mutual_${i}`).x, hubPos.x, `Mutual_${i} aligns in center column`);
    }
    for (let i = 0; i < 12; i++) {
      assert.ok(focal.pos.get(`Callee_${i}`).x > hubPos.x, `Callee_${i} must be right of Hub`);
    }
    // 13 callers (<= 15) stay in a single clean column with zero multi-column box crossings!
    const nodes13 = nodes.slice(0, 14);
    const edges13 = edges.slice(0, 13);
    const focal13 = computeFocalPositions(nodes13, edges13, "Hub");
    const distinctCallerX = new Set(
      nodes13.slice(1).map((n) => Math.round(focal13.pos.get(n.module).x)),
    );
    assert.equal(
      distinctCallerX.size,
      1,
      `expected 13 callers in 1 column, got ${distinctCallerX.size}`,
    );
  },
);

// 5. Pure-cycle multi-component ("Circular only") lays out separate cycle groups side-by-side horizontally!
check(
  "pure-cycle multi-component graph arranges 5 cycle pairs horizontally instead of 1 vertical column",
  () => {
    const graph = makeSyntheticLargeWorkbook();
    const cyclesOnly = filterGraphNodesAndEdges(graph, {
      filter: "",
      cyclesOnly: true,
      hideIsolated: true,
      scope: "all",
      focusedModule: null,
    });
    assert.equal(cyclesOnly.visibleNodes.length, 10);
    const laid = computeLayeredPositions(cyclesOnly.visibleNodes, cyclesOnly.visibleEdges);
    assertNoOverlapAndInBounds(laid, "cycles-only-5-pairs");
    assert.equal(laid.bands.length, 5, `expected 5 component bands, got ${laid.bands.length}`);
    const distinctX = new Set([...laid.pos.values()].map((p) => Math.round(p.x)));
    assert.ok(
      distinctX.size >= 4,
      `expected horizontal spread across cycle groups, got ${distinctX.size} column(s)`,
    );
  },
);

// 6. Randomized fast-check property fuzzing over arbitrary directed graphs (cycles, hubs, isolated, 1-hop/2-hop).
check(
  "fast-check randomized graph fuzzing upholds non-overlap, bounds, and BFS invariants (100 trials)",
  () => {
    const graphArb = fc.integer({ min: 1, max: 65 }).chain((n) =>
      fc.record({
        n: fc.constant(n),
        edgePairs: fc.array(
          fc.tuple(fc.integer({ min: 0, max: n - 1 }), fc.integer({ min: 0, max: n - 1 })),
          { maxLength: Math.min(200, n * 4) },
        ),
        aspect: fc.double({ min: 1.0, max: 2.6, noNaN: true }),
        scope: fc.constantFrom("all", "1-hop", "2-hop"),
        cyclesOnly: fc.boolean(),
        hideIsolated: fc.boolean(),
        focusIdx: fc.integer({ min: 0, max: n - 1 }),
      }),
    );

    fc.assert(
      fc.property(
        graphArb,
        ({ n, edgePairs, aspect, scope, cyclesOnly, hideIsolated, focusIdx }) => {
          const seen = new Set();
          const edges = [];
          const inDeg = new Array(n).fill(0);
          const outDeg = new Array(n).fill(0);
          for (const [u, v] of edgePairs) {
            if (u === v) continue;
            const k = `${u}->${v}`;
            if (seen.has(k)) continue;
            seen.add(k);
            const reverse = seen.has(`${v}->${u}`);
            edges.push({ from: `M${u}`, to: `M${v}`, callCount: 1, inCycle: reverse });
            outDeg[u]++;
            inDeg[v]++;
          }
          const nodes = Array.from({ length: n }, (_, i) => ({
            module: `M${i}`,
            project: "Fuzz",
            procedureCount: 2,
            inDegree: inDeg[i],
            outDegree: outDeg[i],
            inCycle: edges.some((e) => e.inCycle && (e.from === `M${i}` || e.to === `M${i}`)),
            isHub: inDeg[i] + outDeg[i] >= 8,
            isIsolated: inDeg[i] === 0 && outDeg[i] === 0,
          }));
          const graph = { nodes, edges, cycles: [] };
          const focus = `M${focusIdx}`;

          const filtered = filterGraphNodesAndEdges(graph, {
            filter: "",
            cyclesOnly,
            hideIsolated,
            scope,
            focusedModule: focus,
          });
          const visSet = new Set(filtered.visibleNodes.map((x) => x.module));
          for (const e of filtered.visibleEdges) {
            assert.ok(visSet.has(e.from) && visSet.has(e.to));
          }

          const laid =
            filtered.effectiveScope === "1-hop" && visSet.has(focus)
              ? computeFocalPositions(filtered.visibleNodes, filtered.visibleEdges, focus)
              : computeLayeredPositions(filtered.visibleNodes, filtered.visibleEdges, {
                  preferredAspect: aspect,
                });
          assertNoOverlapAndInBounds(laid, "fc-fuzz");
        },
      ),
      { numRuns: 100, seed: 20270102 },
    );
  },
);

// 7. Clamp bounds and CJK/emoji-safe label truncation.
check(
  "clampDepGraphSize and truncateGraphLabel respect viewport bounds and grapheme widths",
  () => {
    assert.deepEqual(clampDepGraphSize(1280, 800, 1600, 960), { width: 1280, height: 800 });
    assert.deepEqual(clampDepGraphSize(2400, 1800, 1200, 760), { width: 1168, height: 728 });
    assert.deepEqual(clampDepGraphSize(200, 150, 1200, 760), {
      width: DEPGRAPH_MIN_WIDTH,
      height: DEPGRAPH_MIN_HEIGHT,
    });
    assert.equal(truncateGraphLabel("ShortMod"), "ShortMod");
    const cjk = truncateGraphLabel("モジュール依存関係グラフ詳細ビュー", 17);
    assert.ok(
      cjk.endsWith("\u2026") && cjk.length < 12,
      `expected truncated CJK label, got ${cjk}`,
    );
  },
);

// 8. Concentric circular layout maintains zero overlaps and balanced aspect across 1..150 nodes.
check(
  "computeCircularPositions keeps zero overlaps and balanced aspect from 1 to 150 nodes",
  () => {
    for (const n of [1, 5, 12, 24, 25, 60, 122, 150]) {
      const nodes = Array.from({ length: n }, (_, i) => ({
        module: `C_${i}`,
        project: "P",
        procedureCount: 2,
        inDegree: i % 5,
        outDegree: (i * 3) % 7,
        inCycle: false,
        isHub: i < 5,
        isIsolated: false,
      }));
      const circ = computeCircularPositions(nodes);
      assertNoOverlapAndInBounds(circ, `circular-${n}`);
      const aspect = circ.width / circ.height;
      assert.ok(aspect >= 1.0 && aspect <= 2.4, `circular-${n} bad aspect ${aspect}`);
    }
  },
);

// 9. Downstream callees of cyclic hubs advance cleanly to subsequent columns instead of stacking.
check("downstream callees of a cyclic pair advance to the next layer", () => {
  const mk = (m, inc, out, cyc) => ({
    module: m,
    project: "P",
    procedureCount: 2,
    inDegree: inc,
    outDegree: out,
    inCycle: cyc,
    isHub: false,
    isIsolated: false,
  });
  const nodes = [
    mk("Form1", 0, 1, false),
    mk("HubA", 2, 2, true),
    mk("HubB", 1, 2, true),
    mk("UtilDB", 1, 0, false),
    mk("UtilLog", 1, 0, false),
  ];
  const edges = [
    { from: "Form1", to: "HubA", callCount: 1, inCycle: false },
    { from: "HubA", to: "HubB", callCount: 1, inCycle: true },
    { from: "HubB", to: "HubA", callCount: 1, inCycle: true },
    { from: "HubA", to: "UtilDB", callCount: 1, inCycle: false },
    { from: "HubB", to: "UtilLog", callCount: 1, inCycle: false },
  ];
  const laid = computeLayeredPositions(nodes, edges);
  assertNoOverlapAndInBounds(laid, "cycle-downstream");
  assert.ok(laid.pos.get("Form1").x < laid.pos.get("HubA").x, "Form1 left of HubA");
  assert.equal(laid.pos.get("HubA").x, laid.pos.get("HubB").x, "HubA and HubB in same column");
  assert.ok(laid.pos.get("HubA").x < laid.pos.get("UtilDB").x, "UtilDB right of HubA");
  assert.ok(laid.pos.get("HubB").x < laid.pos.get("UtilLog").x, "UtilLog right of HubB");
});

// 10. Quick-jump search ranks exact -> prefix -> substring -> degree cleanly.
check("rankModuleSearchMatches prioritizes exact, prefix, substring, and high-degree hubs", () => {
  const mk = (module, deg) => ({
    module,
    project: "P",
    procedureCount: 2,
    inDegree: deg,
    outDegree: 0,
    inCycle: false,
    isHub: deg >= 10,
    isIsolated: deg === 0,
  });
  const nodes = [
    mk("SubOrderExport", 4),
    mk("Order", 2),
    mk("OrderSync", 12),
    mk("OrderAudit", 3),
    mk("MainCustOrder", 20),
    mk("Unrelated", 50),
  ];
  const ranked = rankModuleSearchMatches(nodes, "order", 10).map((n) => n.module);
  assert.deepEqual(ranked, ["Order", "OrderSync", "OrderAudit", "MainCustOrder", "SubOrderExport"]);
  assert.deepEqual(rankModuleSearchMatches(nodes, "   "), []);
});

console.log(`${passed}/${passed} passed`);
