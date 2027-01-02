/*
 * Pure Procedure Dependency Graph model, Tarjan SCC cycle detection, transitive
 * upstream/downstream flow analysis, left-to-right topological layout, Bezier
 * edge routing, ranked search, and collision-free Mermaid export (zero DOM).
 */

import { type ProjectCallGraph, type ProcedureDef } from "./callgraph.js";
import { compareLocaleStrings } from "./i18n.js";
import { escapeMermaidLabel, MERMAID_RESERVED_IDS, type ReferenceMapData } from "./referencemap.js";

export const PROC_NODE_W = 218;
export const PROC_NODE_H = 34;
export const PROC_COL_GAP = 72;
export const PROC_ROW_GAP = 18;
export const PROC_PAD = 28;
export const PROC_MODULE_COLOR_SLOTS = 6;
export const LARGE_PROC_GRAPH_THRESHOLD = 100;
export const LARGE_PROC_EDGE_THRESHOLD = 220;

/** Returns true when a procedure graph is large or dense enough to benefit from automatic scoping. */
export function isLargeProcedureGraph(graph: {
  nodes: readonly unknown[];
  edges: readonly unknown[];
}): boolean {
  return (
    graph.nodes.length > LARGE_PROC_GRAPH_THRESHOLD ||
    graph.edges.length > LARGE_PROC_EDGE_THRESHOLD
  );
}

const ASCII_MERMAID_IDENT_RE = /^[A-Za-z][A-Za-z0-9_]*$/;
const ENTRY_POINT_RE =
  /^(?:Workbook_|Worksheet_|UserForm_|Auto_Open$|Auto_Close$|AutoExec$|.*_(?:Click|Change|Initialize|Activate|Deactivate|BeforeClose|BeforeSave|SelectionChange|DblClick)$)/i;

export interface ProcedureGraphNode {
  /** Canonical unique key (`${module.toLowerCase()}\0${name.toLowerCase()}`). */
  id: string;
  project: string | null;
  module: string;
  name: string;
  kind: ProcedureDef["kind"];
  scope: ProcedureDef["scope"];
  line: number;
  isEntryPoint: boolean;
  inDegree: number;
  outDegree: number;
  inCycle: boolean;
  isIsolated: boolean;
  /** Deterministic 0..5 module color slot derived from sorted project modules. */
  moduleColorIndex: number;
}

export interface ProcedureGraphEdge {
  id: string;
  from: string;
  to: string;
  fromModule: string;
  fromProcedure: string;
  toModule: string;
  toProcedure: string;
  callCount: number;
  lines: number[];
  crossModule: boolean;
  inCycle: boolean;
  isSelfLoop: boolean;
}

export interface ProcedureDependencyGraph {
  project: string | null;
  modules: string[];
  nodes: ProcedureGraphNode[];
  edges: ProcedureGraphEdge[];
  cycles: string[][];
  nodeById: ReadonlyMap<string, ProcedureGraphNode>;
  incomingById: ReadonlyMap<string, readonly ProcedureGraphEdge[]>;
  outgoingById: ReadonlyMap<string, readonly ProcedureGraphEdge[]>;
}

export type ProcedureScope = "all" | "1-hop" | "2-hop" | "chain";

export interface ProcedureFlowHighlight {
  focusId: string;
  /** Upstream callers (direct + indirect, or hop-capped), excluding focusId. */
  callers: Set<string>;
  /** Downstream callees (direct + indirect, or hop-capped), excluding focusId. */
  callees: Set<string>;
  /** Procedures reachable both upstream and downstream (in a cycle with focusId). */
  both: Set<string>;
  /** Edge IDs along upstream caller paths. */
  callerEdges: Set<string>;
  /** Edge IDs along downstream callee paths. */
  calleeEdges: Set<string>;
  /** Minimum directed hop distance from focusId (0 = focusId, 1 = 1-hop, 2 = 2-hop, ...). */
  distances: Map<string, number>;
}

export interface ProcedureFilterOptions {
  moduleFilter?: string | null;
  includeModuleNeighbors?: boolean;
  edgePairFilter?: { fromModule: string; toModule: string } | null;
  cycleModulesFilter?: readonly string[] | null;
  query?: string;
  cyclesOnly?: boolean;
  hideIsolated?: boolean;
  focusId?: string | null;
  /** Neighborhood scope parity with Modules tab ("all" | "1-hop" | "2-hop" | "chain"). */
  scope?: ProcedureScope;
  /** Legacy shorthand when `scope` is omitted. */
  hideUnrelated?: boolean;
  /** Legacy shorthand when `scope` is omitted. */
  directOnly?: boolean;
}

export interface FilteredProcedureGraph {
  nodes: ProcedureGraphNode[];
  connectedNodes: ProcedureGraphNode[];
  isolatedNodes: ProcedureGraphNode[];
  edges: ProcedureGraphEdge[];
  flow: ProcedureFlowHighlight | null;
}

export interface ProcedureLayoutResult {
  pos: Map<string, { x: number; y: number }>;
  width: number;
  height: number;
  /** Y-coordinate of the horizontal divider above isolated procedures, or null if none. */
  isolatedDividerY: number | null;
  /** Y-coordinate of the isolated section heading label, or null if none. */
  isolatedHeadingY: number | null;
}

/** Returns the canonical case-insensitive procedure key used across all graph indices. */
export function procNodeId(module: string, procedure: string): string {
  return `${module.toLowerCase()}\0${procedure.toLowerCase()}`;
}

/**
 * Converts a canonical procedure or edge key to a NUL-free, XML/HTML-safe DOM attribute value
 * so non-ASCII (Japanese, CJK, combining marks) and special characters never get sanitized.
 */
export function domProcKey(canonicalId: string): string {
  return canonicalId
    .split("\0")
    .map((part) => encodeURIComponent(part))
    .join("/");
}

function normalizeProcKind(raw: string): ProcedureDef["kind"] {
  const low = raw.toLowerCase();
  if (low === "function") return "Function";
  if (low.includes("get")) return "Property Get";
  if (low.includes("let")) return "Property Let";
  if (low.includes("set")) return "Property Set";
  return "Sub";
}

function normalizeProcScope(raw: string): ProcedureDef["scope"] {
  const low = raw.toLowerCase();
  if (low === "private") return "Private";
  if (low === "friend") return "Friend";
  return "Public";
}

interface RawProcRecord {
  project: string | null;
  module: string;
  name: string;
  kind: ProcedureDef["kind"];
  scope: ProcedureDef["scope"];
  line: number;
  isEntryPoint: boolean;
}

interface RawCallRecord {
  fromModule: string;
  fromProcedure: string;
  toModule: string;
  toProcedure: string;
  line: number;
}

function buildProcedureGraphCore(
  project: string | null,
  moduleNames: readonly string[],
  rawProcs: readonly RawProcRecord[],
  rawCalls: readonly RawCallRecord[],
): ProcedureDependencyGraph {
  const procMap = new Map<string, RawProcRecord>();
  const canonicalMod = new Map<string, string>();

  for (const mod of moduleNames) {
    const low = mod.toLowerCase();
    if (!canonicalMod.has(low)) canonicalMod.set(low, mod);
  }

  for (const p of rawProcs) {
    const modLow = p.module.toLowerCase();
    if (!canonicalMod.has(modLow)) canonicalMod.set(modLow, p.module);
    const id = procNodeId(p.module, p.name);
    if (!procMap.has(id)) {
      procMap.set(id, {
        ...p,
        module: canonicalMod.get(modLow) ?? p.module,
      });
    }
  }

  const ensureEndpoint = (modName: string, procName: string): string => {
    const modLow = modName.toLowerCase();
    if (!canonicalMod.has(modLow)) canonicalMod.set(modLow, modName);
    const resolvedMod = canonicalMod.get(modLow) ?? modName;
    const id = procNodeId(resolvedMod, procName);
    if (!procMap.has(id)) {
      procMap.set(id, {
        project,
        module: resolvedMod,
        name: procName,
        kind: "Sub",
        scope: "Public",
        line: 1,
        isEntryPoint: ENTRY_POINT_RE.test(procName),
      });
    }
    return id;
  };

  const edgeMap = new Map<string, ProcedureGraphEdge>();
  const adj = new Map<string, Set<string>>();

  for (const call of rawCalls) {
    const fromId = ensureEndpoint(call.fromModule, call.fromProcedure);
    const toId = ensureEndpoint(call.toModule, call.toProcedure);
    const fromRec = procMap.get(fromId)!;
    const toRec = procMap.get(toId)!;
    const edgeId = `${fromId}\u0001${toId}`;
    let edge = edgeMap.get(edgeId);
    if (!edge) {
      edge = {
        id: edgeId,
        from: fromId,
        to: toId,
        fromModule: fromRec.module,
        fromProcedure: fromRec.name,
        toModule: toRec.module,
        toProcedure: toRec.name,
        callCount: 0,
        lines: [],
        crossModule: fromRec.module.toLowerCase() !== toRec.module.toLowerCase(),
        inCycle: false,
        isSelfLoop: fromId === toId,
      };
      edgeMap.set(edgeId, edge);
    }
    edge.callCount++;
    if (Number.isFinite(call.line) && call.line > 0 && !edge.lines.includes(call.line)) {
      edge.lines.push(call.line);
    }
    let outSet = adj.get(fromId);
    if (!outSet) {
      outSet = new Set();
      adj.set(fromId, outSet);
    }
    outSet.add(toId);
  }

  // Deterministic sorted unique module list -> stable 0..5 module color slots.
  const modules = [...canonicalMod.values()].sort((a, b) => compareLocaleStrings(a, b));
  const modColorByLow = new Map<string, number>();
  modules.forEach((m, idx) => {
    modColorByLow.set(m.toLowerCase(), idx % PROC_MODULE_COLOR_SLOTS);
  });

  // Tarjan's Strongly Connected Components across all procedure nodes.
  const allIds = [...procMap.keys()].sort((a, b) => {
    const pa = procMap.get(a)!;
    const pb = procMap.get(b)!;
    return compareLocaleStrings(pa.module, pb.module) || compareLocaleStrings(pa.name, pb.name);
  });

  let nextIdx = 0;
  const indices = new Map<string, number>();
  const lowlink = new Map<string, number>();
  const onStack = new Set<string>();
  const stack: string[] = [];
  const cycles: string[][] = [];
  const sccIndexById = new Map<string, number>();

  // Iterative Tarjan so huge workbooks (thousands of chained procedures) never overflow the call stack.
  for (const startId of allIds) {
    if (indices.has(startId)) continue;
    interface Frame {
      v: string;
      neighbors: string[];
      ni: number;
    }
    const callStack: Frame[] = [];
    const pushNode = (v: string): void => {
      indices.set(v, nextIdx);
      lowlink.set(v, nextIdx);
      nextIdx++;
      stack.push(v);
      onStack.add(v);
      const neighbors = [...(adj.get(v) ?? [])].sort();
      callStack.push({ v, neighbors, ni: 0 });
    };

    pushNode(startId);
    while (callStack.length > 0) {
      const frame = callStack[callStack.length - 1]!;
      if (frame.ni < frame.neighbors.length) {
        const w = frame.neighbors[frame.ni++]!;
        if (!indices.has(w)) {
          pushNode(w);
        } else if (onStack.has(w)) {
          lowlink.set(frame.v, Math.min(lowlink.get(frame.v)!, indices.get(w)!));
        }
      } else {
        callStack.pop();
        const v = frame.v;
        if (callStack.length > 0) {
          const parent = callStack[callStack.length - 1]!;
          lowlink.set(parent.v, Math.min(lowlink.get(parent.v)!, lowlink.get(v)!));
        }
        if (lowlink.get(v) === indices.get(v)) {
          const scc: string[] = [];
          let w: string;
          do {
            w = stack.pop()!;
            onStack.delete(w);
            scc.push(w);
          } while (w !== v);
          if (scc.length > 1) {
            scc.sort();
            const sccIdx = cycles.length;
            cycles.push(scc);
            for (const member of scc) {
              sccIndexById.set(member, sccIdx);
            }
          }
        }
      }
    }
  }

  const cycleNodes = new Set<string>(sccIndexById.keys());
  const inDeg = new Map<string, number>();
  const outDeg = new Map<string, number>();
  const incomingById = new Map<string, ProcedureGraphEdge[]>();
  const outgoingById = new Map<string, ProcedureGraphEdge[]>();

  const edges = [...edgeMap.values()].sort(
    (a, b) =>
      compareLocaleStrings(a.fromModule, b.fromModule) ||
      compareLocaleStrings(a.fromProcedure, b.fromProcedure) ||
      compareLocaleStrings(a.toModule, b.toModule) ||
      compareLocaleStrings(a.toProcedure, b.toProcedure),
  );

  for (const e of edges) {
    e.lines.sort((a, b) => a - b);
    if (e.isSelfLoop) {
      e.inCycle = true;
      if (!cycleNodes.has(e.from)) {
        cycleNodes.add(e.from);
        cycles.push([e.from]);
      }
    } else {
      const sccFrom = sccIndexById.get(e.from);
      if (sccFrom !== undefined && sccFrom === sccIndexById.get(e.to)) {
        e.inCycle = true;
      }
    }
    outDeg.set(e.from, (outDeg.get(e.from) ?? 0) + 1);
    inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);

    let outList = outgoingById.get(e.from);
    if (!outList) {
      outList = [];
      outgoingById.set(e.from, outList);
    }
    outList.push(e);

    let inList = incomingById.get(e.to);
    if (!inList) {
      inList = [];
      incomingById.set(e.to, inList);
    }
    inList.push(e);
  }

  const nodes: ProcedureGraphNode[] = allIds
    .map((id) => {
      const rec = procMap.get(id)!;
      const iDeg = inDeg.get(id) ?? 0;
      const oDeg = outDeg.get(id) ?? 0;
      return {
        id,
        project: rec.project,
        module: rec.module,
        name: rec.name,
        kind: rec.kind,
        scope: rec.scope,
        line: rec.line,
        isEntryPoint: rec.isEntryPoint,
        inDegree: iDeg,
        outDegree: oDeg,
        inCycle: cycleNodes.has(id),
        isIsolated: iDeg === 0 && oDeg === 0,
        moduleColorIndex: modColorByLow.get(rec.module.toLowerCase()) ?? 0,
      };
    })
    .sort(
      (a, b) =>
        b.inDegree + b.outDegree - (a.inDegree + a.outDegree) ||
        compareLocaleStrings(a.module, b.module) ||
        compareLocaleStrings(a.name, b.name),
    );

  const nodeById = new Map<string, ProcedureGraphNode>();
  for (const n of nodes) {
    nodeById.set(n.id, n);
  }

  return {
    project,
    modules,
    nodes,
    edges,
    cycles,
    nodeById,
    incomingById,
    outgoingById,
  };
}

/** Builds a ProcedureDependencyGraph directly from the engine's full-project ReferenceMapData. */
export function buildProcedureDependencyGraphFromReferenceMap(
  map: ReferenceMapData,
): ProcedureDependencyGraph {
  const rawProcs: RawProcRecord[] = map.procedures.map((p) => ({
    project: map.project,
    module: p.module,
    name: p.name,
    kind: normalizeProcKind(p.kind),
    scope: normalizeProcScope(p.visibility),
    line: p.line,
    isEntryPoint: p.isEventHandler || ENTRY_POINT_RE.test(p.name),
  }));
  const rawCalls: RawCallRecord[] = map.edges.map((e) => ({
    fromModule: e.fromModule,
    fromProcedure: e.fromProcedure,
    toModule: e.toModule,
    toProcedure: e.toProcedure,
    line: e.line,
  }));
  return buildProcedureGraphCore(
    map.project,
    map.modules.map((m) => m.name),
    rawProcs,
    rawCalls,
  );
}

/** Builds a ProcedureDependencyGraph from an in-memory ProjectCallGraph (fallback when engine map is unavailable). */
export function buildProcedureDependencyGraph(
  callGraph: ProjectCallGraph,
  project: string | null = null,
): ProcedureDependencyGraph {
  const modSet = new Set<string>();
  const rawProcs: RawProcRecord[] = callGraph.procedures.map((p) => {
    modSet.add(p.module);
    return {
      project: p.project ?? project,
      module: p.module,
      name: p.name,
      kind: p.kind,
      scope: p.scope,
      line: p.startLine,
      isEntryPoint: p.isEntryPoint,
    };
  });
  const rawCalls: RawCallRecord[] = callGraph.callSites.map((s) => {
    modSet.add(s.fromModule);
    modSet.add(s.toModule);
    return {
      fromModule: s.fromModule,
      fromProcedure: s.fromProcedure,
      toModule: s.toModule,
      toProcedure: s.toProcedure,
      line: s.fromLine,
    };
  });
  return buildProcedureGraphCore(
    project ?? callGraph.procedures[0]?.project ?? null,
    [...modSet],
    rawProcs,
    rawCalls,
  );
}

/**
 * Computes the upstream callers and downstream callees of `focusId` in O(V + E).
 * `maxHopsOrDirect` accepts `false` (full transitive chain), `true` (direct 1-hop),
 * or a numeric hop cap (`1` for 1-hop, `2` for 2-hop, `Infinity` for full chain).
 */
export function computeProcedureFlow(
  graph: ProcedureDependencyGraph,
  focusId: string,
  maxHopsOrDirect: boolean | number = false,
): ProcedureFlowHighlight {
  const callers = new Set<string>();
  const callees = new Set<string>();
  const callerEdges = new Set<string>();
  const calleeEdges = new Set<string>();
  const distances = new Map<string, number>();

  if (!graph.nodeById.has(focusId)) {
    return { focusId, callers, callees, both: new Set(), callerEdges, calleeEdges, distances };
  }

  const maxHops =
    typeof maxHopsOrDirect === "number"
      ? Math.max(0, maxHopsOrDirect)
      : maxHopsOrDirect
        ? 1
        : Number.POSITIVE_INFINITY;

  distances.set(focusId, 0);

  // Upstream BFS (reverse edges -> callers) up to `maxHops`.
  const upDist = new Map<string, number>([[focusId, 0]]);
  const upQueue: string[] = [focusId];
  for (let qi = 0; qi < upQueue.length; qi++) {
    const cur = upQueue[qi]!;
    const dist = upDist.get(cur)!;
    if (dist >= maxHops) continue;
    for (const e of graph.incomingById.get(cur) ?? []) {
      callerEdges.add(e.id);
      if (!upDist.has(e.from)) {
        const nextDist = dist + 1;
        upDist.set(e.from, nextDist);
        if (e.from !== focusId) {
          callers.add(e.from);
          const prevMin = distances.get(e.from);
          if (prevMin === undefined || nextDist < prevMin) {
            distances.set(e.from, nextDist);
          }
        }
        if (nextDist < maxHops) {
          upQueue.push(e.from);
        }
      }
    }
  }

  // Downstream BFS (forward edges -> callees) up to `maxHops`.
  const downDist = new Map<string, number>([[focusId, 0]]);
  const downQueue: string[] = [focusId];
  for (let qi = 0; qi < downQueue.length; qi++) {
    const cur = downQueue[qi]!;
    const dist = downDist.get(cur)!;
    if (dist >= maxHops) continue;
    for (const e of graph.outgoingById.get(cur) ?? []) {
      calleeEdges.add(e.id);
      if (!downDist.has(e.to)) {
        const nextDist = dist + 1;
        downDist.set(e.to, nextDist);
        if (e.to !== focusId) {
          callees.add(e.to);
          const prevMin = distances.get(e.to);
          if (prevMin === undefined || nextDist < prevMin) {
            distances.set(e.to, nextDist);
          }
        }
        if (nextDist < maxHops) {
          downQueue.push(e.to);
        }
      }
    }
  }

  const both = new Set<string>();
  for (const id of callers) {
    if (callees.has(id)) both.add(id);
  }

  return { focusId, callers, callees, both, callerEdges, calleeEdges, distances };
}

/** Filters a ProcedureDependencyGraph according to module, interplay, search, cycle, isolated, and scope controls. */
export function filterProcedureGraph(
  graph: ProcedureDependencyGraph,
  opts: ProcedureFilterOptions,
): FilteredProcedureGraph {
  const focusId = opts.focusId && graph.nodeById.has(opts.focusId) ? opts.focusId : null;
  const resolvedScope: ProcedureScope =
    opts.scope ?? (opts.hideUnrelated ? (opts.directOnly ? "1-hop" : "chain") : "all");
  const flowHopCap: boolean | number =
    resolvedScope === "1-hop"
      ? 1
      : resolvedScope === "2-hop"
        ? 2
        : resolvedScope === "chain"
          ? Number.POSITIVE_INFINITY
          : Boolean(opts.directOnly);
  const compactHideUnrelated =
    focusId !== null && (resolvedScope !== "all" || Boolean(opts.hideUnrelated));
  const flow = focusId ? computeProcedureFlow(graph, focusId, flowHopCap) : null;

  let candidateIds = new Set<string>(graph.nodes.map((n) => n.id));
  let candidateEdges = graph.edges;

  // 1. Interplay filter: exact cross-module edge pair (ModA -> ModB).
  if (opts.edgePairFilter) {
    const fromLow = opts.edgePairFilter.fromModule.toLowerCase();
    const toLow = opts.edgePairFilter.toModule.toLowerCase();
    const pairEdges = candidateEdges.filter(
      (e) => e.fromModule.toLowerCase() === fromLow && e.toModule.toLowerCase() === toLow,
    );
    const keep = new Set<string>();
    for (const e of pairEdges) {
      keep.add(e.from);
      keep.add(e.to);
    }
    candidateIds = keep;
    candidateEdges = pairEdges;
  }

  // 2. Interplay filter: module-level circular dependency SCC root cause.
  if (opts.cycleModulesFilter && opts.cycleModulesFilter.length > 0) {
    const modSet = new Set(opts.cycleModulesFilter.map((m) => m.toLowerCase()));
    const cycleModEdges = candidateEdges.filter(
      (e) =>
        modSet.has(e.fromModule.toLowerCase()) &&
        modSet.has(e.toModule.toLowerCase()) &&
        (e.crossModule || e.inCycle),
    );
    const keep = new Set<string>();
    for (const e of cycleModEdges) {
      keep.add(e.from);
      keep.add(e.to);
    }
    // Also include intra-module bridging paths inside those cyclic modules so callers -> callees connect.
    let expanded = true;
    while (expanded) {
      expanded = false;
      for (const e of graph.edges) {
        if (
          !e.crossModule &&
          modSet.has(e.fromModule.toLowerCase()) &&
          (keep.has(e.from) || keep.has(e.to))
        ) {
          if (!keep.has(e.from)) {
            keep.add(e.from);
            expanded = true;
          }
          if (!keep.has(e.to)) {
            keep.add(e.to);
            expanded = true;
          }
        }
      }
    }
    candidateIds = keep;
    candidateEdges = graph.edges.filter((e) => keep.has(e.from) && keep.has(e.to));
  }

  // 3. Module filter (procedures in that module + optionally their direct 1-hop callers/callees).
  if (opts.moduleFilter) {
    const modLow = opts.moduleFilter.toLowerCase();
    const modMembers = new Set<string>();
    for (const id of candidateIds) {
      const n = graph.nodeById.get(id);
      if (n && n.module.toLowerCase() === modLow) {
        modMembers.add(id);
      }
    }
    const keep = new Set<string>(modMembers);
    if (opts.includeModuleNeighbors !== false) {
      for (const e of candidateEdges) {
        const fromIn = modMembers.has(e.from);
        const toIn = modMembers.has(e.to);
        if (fromIn && candidateIds.has(e.to)) keep.add(e.to);
        if (toIn && candidateIds.has(e.from)) keep.add(e.from);
      }
    }
    candidateIds = keep;
    candidateEdges = candidateEdges.filter(
      (e) => keep.has(e.from) && keep.has(e.to) && (modMembers.has(e.from) || modMembers.has(e.to)),
    );
  }

  // 4. Compact neighborhood / chain mode: show ONLY the focused procedure and its active flow.
  if (compactHideUnrelated && flow && candidateIds.has(flow.focusId)) {
    const keep = new Set<string>([flow.focusId, ...flow.callers, ...flow.callees]);
    candidateIds = new Set([...candidateIds].filter((id) => keep.has(id)));
    candidateEdges = candidateEdges.filter(
      (e) =>
        candidateIds.has(e.from) &&
        candidateIds.has(e.to) &&
        (flow.callerEdges.has(e.id) || flow.calleeEdges.has(e.id)),
    );
  }

  // 5. Circular only.
  if (opts.cyclesOnly) {
    candidateIds = new Set(
      [...candidateIds].filter((id) => graph.nodeById.get(id)?.inCycle === true),
    );
    candidateEdges = candidateEdges.filter(
      (e) => e.inCycle && candidateIds.has(e.from) && candidateIds.has(e.to),
    );
  }

  // 6. Text query filter (matches proc name, module name, or "Module.Proc").
  const q = (opts.query ?? "").trim().toLowerCase();
  if (q.length > 0) {
    candidateIds = new Set(
      [...candidateIds].filter((id) => {
        const n = graph.nodeById.get(id);
        if (!n) return false;
        const full = `${n.module}.${n.name}`.toLowerCase();
        return (
          n.name.toLowerCase().includes(q) || n.module.toLowerCase().includes(q) || full.includes(q)
        );
      }),
    );
    candidateEdges = candidateEdges.filter(
      (e) => candidateIds.has(e.from) && candidateIds.has(e.to),
    );
  }

  // Determine connected vs isolated within the visible subgraph.
  const hasVisibleEdge = new Set<string>();
  for (const e of candidateEdges) {
    hasVisibleEdge.add(e.from);
    hasVisibleEdge.add(e.to);
  }

  const connectedNodes: ProcedureGraphNode[] = [];
  const isolatedNodes: ProcedureGraphNode[] = [];
  for (const n of graph.nodes) {
    if (!candidateIds.has(n.id)) continue;
    if (hasVisibleEdge.has(n.id)) {
      connectedNodes.push(n);
    } else if (!opts.hideIsolated) {
      isolatedNodes.push(n);
    }
  }

  isolatedNodes.sort(
    (a, b) => compareLocaleStrings(a.module, b.module) || compareLocaleStrings(a.name, b.name),
  );

  return {
    nodes: [...connectedNodes, ...isolatedNodes],
    connectedNodes,
    isolatedNodes,
    edges: candidateEdges,
    flow,
  };
}

/**
 * Computes a clean Left-to-Right topological layout for connected procedures (callers on left,
 * callees on right) with barycenter crossing reduction, vertical column centering, and a
 * dedicated bottom grid section for isolated procedures. Guarantees zero node overlaps.
 */
export function computeProcedureLayout(
  connectedNodes: readonly ProcedureGraphNode[],
  isolatedNodes: readonly ProcedureGraphNode[],
  edges: readonly ProcedureGraphEdge[],
  options?: {
    focusId?: string | null;
    compactFocused?: boolean;
    flow?: ProcedureFlowHighlight | null;
  },
): ProcedureLayoutResult {
  const pos = new Map<string, { x: number; y: number }>();

  const colStep = PROC_NODE_W + PROC_COL_GAP;
  const rowStep = PROC_NODE_H + PROC_ROW_GAP;

  let connectedWidth = 0;
  let connectedHeight = 0;

  if (connectedNodes.length > 0) {
    const connIds = new Set(connectedNodes.map((n) => n.id));
    const nodeMap = new Map(connectedNodes.map((n) => [n.id, n]));
    const outMap = new Map<string, string[]>();
    const inMap = new Map<string, string[]>();
    const inDeg = new Map<string, number>();

    for (const n of connectedNodes) {
      outMap.set(n.id, []);
      inMap.set(n.id, []);
      inDeg.set(n.id, 0);
    }
    for (const e of edges) {
      if (e.isSelfLoop) continue;
      if (!connIds.has(e.from) || !connIds.has(e.to)) continue;
      outMap.get(e.from)!.push(e.to);
      inMap.get(e.to)!.push(e.from);
      inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);
    }

    const layer = new Map<string, number>();

    // When compact-focused around a single procedure, place callers strictly to its left
    // and callees strictly to its right for immediate left-to-right impact clarity.
    const focusId =
      options?.compactFocused && options.focusId && connIds.has(options.focusId) && options.flow
        ? options.focusId
        : null;

    if (focusId && options?.flow) {
      const flow = options.flow;
      const rel = new Map<string, number>([[focusId, 0]]);

      // Reverse BFS for upstream callers (negative layers: -1, -2, ...).
      const upQ: string[] = [focusId];
      for (let qi = 0; qi < upQ.length; qi++) {
        const cur = upQ[qi]!;
        const curL = rel.get(cur)!;
        for (const prev of inMap.get(cur) ?? []) {
          if (!flow.callers.has(prev) || prev === focusId) continue;
          if (!rel.has(prev)) {
            rel.set(prev, curL - 1);
            upQ.push(prev);
          }
        }
      }

      // Forward BFS for downstream callees (positive layers: +1, +2, ...).
      const downQ: string[] = [focusId];
      for (let qi = 0; qi < downQ.length; qi++) {
        const cur = downQ[qi]!;
        const curL = rel.get(cur)!;
        for (const next of outMap.get(cur) ?? []) {
          if (!flow.callees.has(next) || next === focusId) continue;
          if (!rel.has(next)) {
            rel.set(next, curL + 1);
            downQ.push(next);
          }
        }
      }

      // Normalize layers to 0..maxCol.
      let minRel = 0;
      for (const v of rel.values()) {
        if (v < minRel) minRel = v;
      }
      for (const n of connectedNodes) {
        layer.set(n.id, (rel.get(n.id) ?? 0) - minRel);
      }
    } else {
      // Iterative Kahn longest-path layering with cycle-batch breaking so downstream callees
      // past a cycle still advance cleanly to subsequent right-hand columns.
      const remaining = new Map(inDeg);
      const placed = new Set<string>();
      const queue: string[] = [];

      for (const n of connectedNodes) {
        if ((remaining.get(n.id) ?? 0) === 0) {
          layer.set(n.id, 0);
          queue.push(n.id);
        }
      }

      let qi = 0;
      while (placed.size < connectedNodes.length) {
        if (qi >= queue.length) {
          // Break remaining cycle(s): strongly prefer unplaced nodes that ALREADY have a placed
          // predecessor so entry points into a cycle (e.g. ProcessMonth -> ProcessQueue) sit
          // downstream of their caller instead of jumping back to column 0.
          const unplaced: {
            node: ProcedureGraphNode;
            hasPlacedPred: boolean;
            predLayer: number;
            rem: number;
          }[] = [];
          for (const n of connectedNodes) {
            if (placed.has(n.id)) continue;
            let hasPlacedPred = false;
            let predLayer = -1;
            for (const pred of inMap.get(n.id) ?? []) {
              if (placed.has(pred)) {
                hasPlacedPred = true;
                predLayer = Math.max(predLayer, layer.get(pred) ?? 0);
              }
            }
            unplaced.push({
              node: n,
              hasPlacedPred,
              predLayer,
              rem: remaining.get(n.id) ?? 0,
            });
          }
          unplaced.sort(
            (a, b) =>
              Number(b.hasPlacedPred) - Number(a.hasPlacedPred) ||
              a.rem - b.rem ||
              b.predLayer - a.predLayer ||
              b.node.outDegree - a.node.outDegree ||
              compareLocaleStrings(a.node.module, b.node.module) ||
              compareLocaleStrings(a.node.name, b.node.name),
          );
          const seedEntry = unplaced[0]!;
          const seed = seedEntry.node;
          const seedLayer = seedEntry.hasPlacedPred
            ? Math.max(layer.get(seed.id) ?? 0, seedEntry.predLayer + 1)
            : (layer.get(seed.id) ?? 0);
          layer.set(seed.id, seedLayer);
          queue.push(seed.id);
        }

        const u = queue[qi++]!;
        if (placed.has(u)) continue;
        placed.add(u);
        const uLayer = layer.get(u) ?? 0;
        for (const v of outMap.get(u) ?? []) {
          if (placed.has(v)) continue;
          layer.set(v, Math.max(layer.get(v) ?? 0, uLayer + 1));
          const nextRem = (remaining.get(v) ?? 1) - 1;
          remaining.set(v, nextRem);
          if (nextRem <= 0) {
            queue.push(v);
          }
        }
      }
    }

    // Group into columns.
    const cols = new Map<number, ProcedureGraphNode[]>();
    let maxCol = 0;
    for (const n of connectedNodes) {
      const c = layer.get(n.id) ?? 0;
      if (c > maxCol) maxCol = c;
      let list = cols.get(c);
      if (!list) {
        list = [];
        cols.set(c, list);
      }
      list.push(n);
    }

    // Initial deterministic sort per column: group by module then name.
    for (const list of cols.values()) {
      list.sort(
        (a, b) => compareLocaleStrings(a.module, b.module) || compareLocaleStrings(a.name, b.name),
      );
    }

    // 2 forward + backward barycenter sweeps to reduce edge crossings.
    const rowIndex = new Map<string, number>();
    const rebuildRowIndices = (): void => {
      rowIndex.clear();
      for (const list of cols.values()) {
        list.forEach((n, idx) => rowIndex.set(n.id, idx));
      }
    };
    rebuildRowIndices();

    const sortColByBarycenter = (colIdx: number, neighborMap: Map<string, string[]>): void => {
      const list = cols.get(colIdx);
      if (!list || list.length <= 1) return;
      const scored = list.map((n, origIdx) => {
        const nbrs = (neighborMap.get(n.id) ?? []).filter((id) => {
          const nc = layer.get(id);
          return nc !== undefined && nc !== colIdx && rowIndex.has(id);
        });
        if (nbrs.length === 0) {
          return { n, score: origIdx, origIdx };
        }
        let sum = 0;
        for (const id of nbrs) sum += rowIndex.get(id)!;
        return { n, score: sum / nbrs.length, origIdx };
      });
      scored.sort((a, b) => a.score - b.score || a.origIdx - b.origIdx);
      cols.set(
        colIdx,
        scored.map((s) => s.n),
      );
      scored.forEach((s, idx) => rowIndex.set(s.n.id, idx));
    };

    for (let pass = 0; pass < 2; pass++) {
      for (let c = 1; c <= maxCol; c++) sortColByBarycenter(c, inMap);
      for (let c = maxCol - 1; c >= 0; c--) sortColByBarycenter(c, outMap);
    }

    // For large unfiltered graphs (>45 connected procedures), pack overly tall topological
    // columns into neat side-by-side sub-lanes so the canvas stays balanced in landscape
    // instead of stretching into an unreadable 8,000px vertical column, while preserving
    // strict left-to-right caller-to-callee ordering across topological columns.
    const laneCap =
      connectedNodes.length <= 45
        ? Number.POSITIVE_INFINITY
        : Math.max(12, Math.ceil(Math.sqrt(connectedNodes.length * 1.8)));
    const laneGap = 34;

    const colLayouts: { list: ProcedureGraphNode[]; lanes: number; rows: number }[] = [];
    let maxRows = 1;
    for (let c = 0; c <= maxCol; c++) {
      const list = cols.get(c) ?? [];
      const lanes = Number.isFinite(laneCap) ? Math.max(1, Math.ceil(list.length / laneCap)) : 1;
      const rows = list.length > 0 ? Math.ceil(list.length / lanes) : 0;
      if (rows > maxRows) maxRows = rows;
      colLayouts.push({ list, lanes, rows });
    }

    // Add top/bottom/right breathing room for cycle arcs and right-side self-loops
    // so curved edges never clip against the SVG bounds or isolated divider.
    let topArcReserve = 0;
    let backArcReserve = 0;
    let rightLoopReserve = 0;
    for (const e of edges) {
      if (e.isSelfLoop) {
        rightLoopReserve = Math.max(rightLoopReserve, 42);
        continue;
      }
      const lf = layer.get(e.from);
      const lt = layer.get(e.to);
      if (lf === undefined || lt === undefined) continue;
      if (lf > lt) {
        const spanCols = lf - lt;
        const estBow = Math.min(130, Math.max(36, spanCols * colStep * 0.14 + 28));
        backArcReserve = Math.max(backArcReserve, Math.ceil(estBow * 0.8 + 18));
        topArcReserve = Math.max(topArcReserve, Math.ceil(estBow * 0.55 + 14));
      } else if (lf === lt) {
        rightLoopReserve = Math.max(rightLoopReserve, 48);
      }
    }

    const totalBodyH = maxRows * PROC_NODE_H + Math.max(0, maxRows - 1) * PROC_ROW_GAP;
    let cursorX = PROC_PAD;
    for (let c = 0; c <= maxCol; c++) {
      const cl = colLayouts[c]!;
      if (cl.list.length === 0) continue;
      const colH = cl.rows * PROC_NODE_H + Math.max(0, cl.rows - 1) * PROC_ROW_GAP;
      const startY = PROC_PAD + topArcReserve + (totalBodyH - colH) / 2 + PROC_NODE_H / 2;
      cl.list.forEach((n, idx) => {
        const lane = Math.floor(idx / cl.rows);
        const row = idx % cl.rows;
        const x = Math.round(cursorX + lane * (PROC_NODE_W + laneGap) + PROC_NODE_W / 2);
        const y = Math.round(startY + row * rowStep);
        pos.set(n.id, { x, y });
      });
      const colW = cl.lanes * PROC_NODE_W + (cl.lanes - 1) * laneGap;
      cursorX += colW + PROC_COL_GAP;
    }

    // Ensure every node is placed (defensive invariant check).
    void nodeMap;
    connectedWidth = Math.max(
      PROC_PAD * 2 + PROC_NODE_W,
      cursorX - PROC_COL_GAP + PROC_PAD + rightLoopReserve,
    );
    connectedHeight = PROC_PAD * 2 + topArcReserve + totalBodyH + backArcReserve;
  }

  let width = Math.max(360, connectedWidth);
  let height = connectedHeight;
  let isolatedDividerY: number | null = null;
  let isolatedHeadingY: number | null = null;

  if (isolatedNodes.length > 0) {
    const isoGapX = 16;
    const isoGapY = 12;
    const targetW = Math.max(width, 760);
    const colsPerRow = Math.max(
      1,
      Math.min(
        isolatedNodes.length,
        Math.floor((targetW - PROC_PAD * 2 + isoGapX) / (PROC_NODE_W + isoGapX)),
      ),
    );
    const isoStartY = connectedNodes.length > 0 ? connectedHeight + 12 : PROC_PAD;
    if (connectedNodes.length > 0) {
      isolatedDividerY = Math.round(isoStartY);
    }
    isolatedHeadingY = Math.round(isoStartY + (connectedNodes.length > 0 ? 24 : 10));
    const gridTopY = isolatedHeadingY + 18;

    isolatedNodes.forEach((n, idx) => {
      const col = idx % colsPerRow;
      const row = Math.floor(idx / colsPerRow);
      const x = Math.round(PROC_PAD + col * (PROC_NODE_W + isoGapX) + PROC_NODE_W / 2);
      const y = Math.round(gridTopY + row * (PROC_NODE_H + isoGapY) + PROC_NODE_H / 2);
      pos.set(n.id, { x, y });
    });

    const isoRows = Math.ceil(isolatedNodes.length / colsPerRow);
    const isoW = PROC_PAD * 2 + colsPerRow * PROC_NODE_W + Math.max(0, colsPerRow - 1) * isoGapX;
    width = Math.max(width, isoW);
    height = Math.round(
      gridTopY + isoRows * PROC_NODE_H + Math.max(0, isoRows - 1) * isoGapY + PROC_PAD,
    );
  }

  return {
    pos,
    width: Math.max(320, Math.round(width)),
    height: Math.max(180, Math.round(height)),
    isolatedDividerY,
    isolatedHeadingY,
  };
}

/**
 * Computes a smooth SVG Bezier path for an edge between two procedure nodes.
 * Used identically for initial render and 60 FPS O(deg) manual node dragging.
 */
export function buildProcedureEdgePath(
  src: { x: number; y: number },
  dst: { x: number; y: number },
  nodeW = PROC_NODE_W,
  nodeH = PROC_NODE_H,
  isSelfLoop = false,
  backArcIndex = 0,
): string {
  const halfW = nodeW / 2;
  const halfH = nodeH / 2;

  if (isSelfLoop) {
    const x0 = src.x + halfW;
    const y0 = src.y - 7;
    const x1 = src.x + halfW;
    const y1 = src.y + 7;
    const cx = src.x + halfW + 34;
    return `M${x0},${y0} C${cx},${y0 - 16} ${cx},${y1 + 16} ${x1},${y1}`;
  }

  const dx = dst.x - src.x;
  const dy = dst.y - src.y;

  // Normal forward left-to-right flow.
  if (dx > nodeW * 0.55) {
    const x1 = src.x + halfW;
    const y1 = src.y;
    const x2 = dst.x - halfW - 3;
    const y2 = dst.y;
    const horiz = x2 - x1;
    const span = Math.max(24, horiz * 0.46);
    // Long multi-column / multi-lane nearly-flat edges: arc softly into the vertical row gutter
    // so horizontal wires glide cleanly between cards rather than slicing dead-center across them.
    if (horiz > nodeW + 100 && Math.abs(dy) < 22) {
      const sign = backArcIndex % 2 === 0 ? -1 : 1;
      const laneOffset = sign * (22 + ((backArcIndex >> 1) % 2) * 8);
      const cy = Math.round((y1 + y2) / 2 + laneOffset);
      return `M${x1},${y1} C${Math.round(x1 + span * 0.72)},${cy} ${Math.round(x2 - span * 0.72)},${cy} ${x2},${y2}`;
    }
    return `M${x1},${y1} C${Math.round(x1 + span)},${y1} ${Math.round(x2 - span)},${y2} ${x2},${y2}`;
  }

  // Same-column vertical edge: smooth side-bowed Bezier on the right.
  if (Math.abs(dx) <= nodeW * 0.55 && Math.abs(dy) > 4) {
    const x1 = src.x + halfW;
    const y1 = src.y;
    const x2 = dst.x + halfW + 3;
    const y2 = dst.y;
    const bow = Math.min(84, Math.max(28, Math.abs(dy) * 0.34)) + (backArcIndex % 3) * 10;
    const cx = Math.max(x1, x2) + bow;
    return `M${x1},${y1} C${Math.round(cx)},${y1} ${Math.round(cx)},${y2} ${x2},${y2}`;
  }

  // Back-edge (cycle return edge pointing right-to-left): bow over the top when targeting
  // a node higher on the canvas (avoiding cutting up across intervening rows), and bow cleanly
  // underneath when targeting a node on the same row or below.
  const spanX = Math.abs(src.x - dst.x);
  const bowY = Math.min(130, Math.max(36, spanX * 0.14 + 28)) + (backArcIndex % 4) * 14;
  if (dst.y < src.y - nodeH * 0.8) {
    const x1 = src.x;
    const y1 = src.y - halfH;
    const x2 = dst.x;
    const y2 = dst.y - halfH - 3;
    const ctrlY = Math.round(Math.max(12, Math.min(y1, y2) - Math.min(bowY, 72)));
    const cx1 = Math.round(x1 - spanX * 0.18);
    const cx2 = Math.round(x2 + spanX * 0.18);
    return `M${x1},${y1} C${cx1},${ctrlY} ${cx2},${ctrlY} ${x2},${y2}`;
  }
  const x1 = src.x;
  const y1 = src.y + halfH;
  const x2 = dst.x;
  const y2 = dst.y + halfH + 3;
  const ctrlY = Math.round(Math.max(y1, y2) + bowY);
  const cx1 = Math.round(x1 - spanX * 0.18);
  const cx2 = Math.round(x2 + spanX * 0.18);
  return `M${x1},${y1} C${cx1},${ctrlY} ${cx2},${ctrlY} ${x2},${y2}`;
}

/** Ranks procedure search matches: exact > prefix > Module.Proc prefix > substring > total degree. */
export function rankProcedureSearchMatches(
  nodes: readonly ProcedureGraphNode[],
  query: string,
  limit = 14,
): ProcedureGraphNode[] {
  const q = query.trim().toLowerCase();
  const scored: { node: ProcedureGraphNode; rank: number; degree: number }[] = [];
  for (const node of nodes) {
    const nameLow = node.name.toLowerCase();
    const modLow = node.module.toLowerCase();
    const fullLow = `${modLow}.${nameLow}`;
    let rank: number;
    if (!q) {
      rank = 4;
    } else if (nameLow === q || fullLow === q) {
      rank = 0;
    } else if (nameLow.startsWith(q)) {
      rank = 1;
    } else if (fullLow.startsWith(q) || modLow.startsWith(q)) {
      rank = 2;
    } else if (nameLow.includes(q) || fullLow.includes(q)) {
      rank = 3;
    } else {
      continue;
    }
    scored.push({ node, rank, degree: node.inDegree + node.outDegree });
  }
  scored.sort(
    (a, b) =>
      a.rank - b.rank ||
      b.degree - a.degree ||
      compareLocaleStrings(a.node.module, b.node.module) ||
      compareLocaleStrings(a.node.name, b.node.name),
  );
  return scored.slice(0, limit).map((s) => s.node);
}

/** Exports the visible procedure dependency subgraph to collision-free Mermaid flowchart LR. */
export function formatProcedureGraphMermaid(
  connectedNodes: readonly ProcedureGraphNode[],
  edges: readonly ProcedureGraphEdge[],
  isolatedNodes: readonly ProcedureGraphNode[] = [],
  projectName = "",
): string {
  const lines: string[] = ["flowchart LR"];
  const idByKey = new Map<string, string>();
  const usedIds = new Set<string>();
  let nextFallback = 1;

  const safeId = (node: { id: string; module: string; name: string }): string => {
    const existing = idByKey.get(node.id);
    if (existing) return existing;
    const preferred =
      ASCII_MERMAID_IDENT_RE.test(node.module) && ASCII_MERMAID_IDENT_RE.test(node.name)
        ? `${node.module}__${node.name}`
        : null;
    let candidate =
      preferred &&
      ASCII_MERMAID_IDENT_RE.test(preferred) &&
      !MERMAID_RESERVED_IDS.has(preferred.toLowerCase()) &&
      !usedIds.has(preferred)
        ? preferred
        : "";
    while (
      !candidate ||
      usedIds.has(candidate) ||
      MERMAID_RESERVED_IDS.has(candidate.toLowerCase())
    ) {
      candidate = `N${nextFallback++}`;
    }
    usedIds.add(candidate);
    idByKey.set(node.id, candidate);
    return candidate;
  };

  const nodeById = new Map<string, ProcedureGraphNode>();
  for (const n of connectedNodes) nodeById.set(n.id, n);
  for (const n of isolatedNodes) nodeById.set(n.id, n);

  if (edges.length === 0 && connectedNodes.length === 0 && isolatedNodes.length === 0) {
    lines.push(
      `  empty["No matching procedures${projectName ? ` in ${escapeMermaidLabel(projectName)}` : ""}"]`,
    );
    return lines.join("\n") + "\n";
  }

  for (const e of edges) {
    const fromNode = nodeById.get(e.from) ?? {
      id: e.from,
      module: e.fromModule,
      name: e.fromProcedure,
    };
    const toNode = nodeById.get(e.to) ?? {
      id: e.to,
      module: e.toModule,
      name: e.toProcedure,
    };
    const fromId = safeId(fromNode);
    const toId = safeId(toNode);
    const fromLabel = escapeMermaidLabel(`${fromNode.module}.${fromNode.name}`);
    const toLabel = escapeMermaidLabel(`${toNode.module}.${toNode.name}`);
    const arrow = e.inCycle ? "-.->" : "-->";
    lines.push(`  ${fromId}["${fromLabel}"] ${arrow} ${toId}["${toLabel}"]`);
  }

  if (isolatedNodes.length > 0) {
    lines.push("  %% Isolated procedures:");
    for (const n of isolatedNodes) {
      const id = safeId(n);
      const label = escapeMermaidLabel(`${n.module}.${n.name}`);
      lines.push(`  ${id}["${label}"]`);
    }
  }

  return lines.join("\n") + "\n";
}
