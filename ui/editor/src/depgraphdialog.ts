/*
 * Module Dependency Graph modal: renders an interactive SVG architecture map of all
 * modules in the project, designed to stay readable on both small and wide/complex
 * workbooks (30-150+ modules):
 *   - Maximize/restore via shared modal scaffold + generous horizontal default geometry
 *   - Landscape-aware layered topological layout (automatic horizontal tiers on wide
 *     shallow graphs; left-to-right columns on deep/compact graphs) & Circular toggle
 *   - Optional 1-hop / 2-hop focused neighborhood isolation with focal Callers -> Center -> Callees
 *     layout in 1-hop mode and walk-the-graph re-centering
 *   - Dense-graph edge clarity, Hide-isolated toggle, wheel zoom + drag-to-pan + Zoom/Fit toolbar
 *   - Single-click focus + double-click or button to open module, SCC cycle highlighting, Mermaid export
 */

import {
  formatDependencyGraphMermaid,
  type ModuleDependencyEdge,
  type ModuleDependencyGraph,
  type ModuleDependencyNode,
} from "./callgraph.js";
import { copyWithButtonFeedback, writeClipboardText } from "./clipboard.js";
import { closeContextMenu, showContextMenu, type ContextMenuItem } from "./contextmenu.js";
import "./i18nCatalog.js";
import { compareLocaleStrings, onDidChangeUiLanguage, uiT } from "./i18n.js";
import { clampModalSize, createModalHeader, openModal } from "./modal.js";
import {
  computeProcedureFlow,
  domProcKey,
  filterProcedureGraph,
  formatProcedureGraphMermaid,
  isLargeProcedureGraph,
  procNodeId,
  rankProcedureSearchMatches,
  type FilteredProcedureGraph,
  type ProcedureDependencyGraph,
  type ProcedureGraphNode,
  type ProcedureScope,
} from "./procgraph.js";
import { buildProcedureGraphSvg, type BuiltProcedureSvg } from "./procgraphsvg.js";
import { sf } from "./sf.js";

export type DepGraphTab = "modules" | "procedures";

export interface DepGraphDialogHost {
  navigate(module: string, line: number, project: string | null): void;
  /** Optional refresh callback to re-fetch the project reference map for both tabs. */
  refresh?: () => Promise<{
    moduleGraph: ModuleDependencyGraph;
    procGraph: ProcedureDependencyGraph;
  } | null>;
}

export interface DepGraphDialogOptions {
  /** Optional procedure-level dependency graph for the Procedures tab. */
  procGraph?: ProcedureDependencyGraph | undefined;
  /** Initial tab to display ("modules" by default, or "procedures"). */
  initialTab?: DepGraphTab | undefined;
  /** Optional module to focus immediately on open (e.g. from Explorer / Tab / Editor context menu). */
  initialFocus?: string | undefined;
  /** Optional scope to open into when `initialFocus` is present (defaults to `"all"`). */
  initialScope?: NeighborhoodScope | undefined;
  /** Optional procedure to focus immediately on open (switches to Procedures tab when initialTab omitted). */
  initialProcFocus?: { module: string; procedure: string } | undefined;
  /** Optional module filter to apply initially on the Procedures tab. */
  initialModuleFilter?: string | undefined;
  /** Optional currently open editor module offered as a 1-click Focus shortcut in the footer. */
  activeModule?: string | undefined;
  /** Optional currently focused editor procedure offered as a 1-click Focus shortcut on Procedures tab. */
  activeProcedure?: { module: string; procedure: string } | undefined;
}

export const DEPGRAPH_MIN_WIDTH = 480;
export const DEPGRAPH_MIN_HEIGHT = 360;
const MIN_ZOOM = 0.15;
const MAX_ZOOM = 2.5;
const DENSE_EDGE_THRESHOLD = 80;

/** Clamps a Dependency Graph modal width/height cleanly inside the current viewport. */
export function clampDepGraphSize(
  width: number,
  height: number,
  viewportWidth: number,
  viewportHeight: number,
): { width: number; height: number } {
  return clampModalSize(
    width,
    height,
    viewportWidth,
    viewportHeight,
    DEPGRAPH_MIN_WIDTH,
    DEPGRAPH_MIN_HEIGHT,
    32,
  );
}

let activeDepGraph: { dismiss: () => void } | null = null;

export function closeDepGraphDialog(): void {
  activeDepGraph?.dismiss();
}

const SVG_NS = "http://www.w3.org/2000/svg";
const NODE_W = 136;
const NODE_H = 30;
const WIDE_CHAR_RE =
  /[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE10-\uFE6F\uFF00-\uFF60\uFFE0-\uFFE6\p{Extended_Pictographic}]/u;

function graphemeVisualWidth(grapheme: string): number {
  const cp = grapheme.codePointAt(0) ?? 0;
  if (cp >= 0x20000 || WIDE_CHAR_RE.test(grapheme)) {
    return 1.85;
  }
  return 1;
}

const ASCII_LABEL_RE = /^[\x20-\x7E]*$/;
const MODULE_LABEL_SEGMENTER =
  typeof Intl !== "undefined" && "Segmenter" in Intl
    ? new Intl.Segmenter(undefined, { granularity: "grapheme" })
    : null;

/**
 * Truncates an SVG node label by estimated visual width using grapheme clusters so fullwidth
 * CJK/Hangul module names stay inside the node box and surrogate pairs / combining marks are
 * never split.
 */
export function truncateGraphLabel(label: string, maxUnits = 17): string {
  if (ASCII_LABEL_RE.test(label)) {
    if (label.length <= maxUnits) return label;
    return `${label.slice(0, Math.max(1, Math.floor(maxUnits - 1.5)))}\u2026`;
  }
  const graphemes = MODULE_LABEL_SEGMENTER
    ? [...MODULE_LABEL_SEGMENTER.segment(label)].map((s) => s.segment)
    : Array.from(label);

  let total = 0;
  for (const g of graphemes) {
    total += graphemeVisualWidth(g);
  }
  if (total <= maxUnits) {
    return label;
  }

  const budget = Math.max(1, maxUnits - 1.5);
  let used = 0;
  let out = "";
  for (const g of graphemes) {
    const w = graphemeVisualWidth(g);
    if (used + w > budget) {
      break;
    }
    out += g;
    used += w;
  }
  return `${out}\u2026`;
}

export type LayoutMode = "layered" | "circular";
export type NeighborhoodScope = "all" | "1-hop" | "2-hop";
export type LayoutOrientation = "lr" | "tb";

export interface TierBand {
  x: number;
  y: number;
  width: number;
  height: number;
  index: number;
}

export interface FocalGroupLabel {
  x: number;
  y: number;
  kind: "callers" | "callees";
  count: number;
}

export interface PositionedGraph {
  pos: Map<string, { x: number; y: number }>;
  width: number;
  height: number;
  orientation: LayoutOrientation;
  bands: TierBand[];
  groupLabels?: FocalGroupLabel[];
}

/**
 * Computes undirected BFS hop distances from `rootModule` over `edges` up to `maxHops`.
 * Distance 0 is `rootModule`, 1 is direct callers/callees, 2 is 2-hop neighbors.
 */
export function computeNeighborhood(
  edges: readonly ModuleDependencyEdge[],
  rootModule: string,
  maxHops: number,
): Map<string, number> {
  const distances = new Map<string, number>();
  if (!rootModule || maxHops < 0) {
    return distances;
  }
  const adj = new Map<string, Set<string>>();
  const addLink = (a: string, b: string): void => {
    let set = adj.get(a);
    if (!set) {
      set = new Set<string>();
      adj.set(a, set);
    }
    set.add(b);
  };
  for (const e of edges) {
    addLink(e.from, e.to);
    addLink(e.to, e.from);
  }

  distances.set(rootModule, 0);
  const queue: string[] = [rootModule];
  let head = 0;
  while (head < queue.length) {
    const cur = queue[head++]!;
    const dist = distances.get(cur)!;
    if (dist >= maxHops) continue;
    for (const next of adj.get(cur) ?? []) {
      if (!distances.has(next)) {
        distances.set(next, dist + 1);
        queue.push(next);
      }
    }
  }
  return distances;
}

/**
 * Ranks modules matching `query` for quick-jump search on large workbooks:
 * exact match -> prefix match -> substring match, breaking ties by total degree then name.
 */
export function rankModuleSearchMatches(
  nodes: readonly ModuleDependencyNode[],
  query: string,
  limit = 12,
): ModuleDependencyNode[] {
  const q = query.trim().toLowerCase();
  if (!q || limit <= 0) return [];
  const scored: { node: ModuleDependencyNode; tier: number; deg: number }[] = [];
  for (const node of nodes) {
    const low = node.module.toLowerCase();
    const idx = low.indexOf(q);
    if (idx < 0) continue;
    const tier = low === q ? 0 : idx === 0 ? 1 : 2;
    scored.push({ node, tier, deg: node.inDegree + node.outDegree });
  }
  scored.sort(
    (a, b) =>
      a.tier - b.tier || b.deg - a.deg || compareLocaleStrings(a.node.module, b.node.module),
  );
  return scored.slice(0, limit).map((entry) => entry.node);
}

export interface FilteredDepGraph {
  visibleNodes: ModuleDependencyNode[];
  visibleEdges: ModuleDependencyEdge[];
  hopDistances: Map<string, number> | null;
  effectiveScope: NeighborhoodScope;
}

/**
 * Filters `graph` according to Cycles-only, Hide-isolated, optional 1-hop / 2-hop neighborhood
 * isolation around `focusedModule`, and module name substring filter.
 */
export function filterGraphNodesAndEdges(
  graph: ModuleDependencyGraph,
  opts: {
    filter: string;
    cyclesOnly: boolean;
    hideIsolated: boolean;
    scope: NeighborhoodScope;
    focusedModule: string | null;
  },
): FilteredDepGraph {
  const q = opts.filter.trim().toLowerCase();
  const baseNodes = graph.nodes.filter((n) => {
    if (opts.cyclesOnly && !n.inCycle) return false;
    if (opts.hideIsolated && n.isIsolated && n.module !== opts.focusedModule) return false;
    return true;
  });
  const baseSet = new Set(baseNodes.map((n) => n.module));
  const baseEdges = graph.edges.filter(
    (e) => baseSet.has(e.from) && baseSet.has(e.to) && (!opts.cyclesOnly || e.inCycle),
  );

  const canIsolate =
    opts.scope !== "all" && opts.focusedModule !== null && baseSet.has(opts.focusedModule);
  const effectiveScope: NeighborhoodScope = canIsolate ? opts.scope : "all";

  let visibleNodes: ModuleDependencyNode[];
  let hopDistances: Map<string, number> | null = null;
  if (canIsolate && opts.focusedModule) {
    const maxHops = effectiveScope === "1-hop" ? 1 : 2;
    hopDistances = computeNeighborhood(baseEdges, opts.focusedModule, maxHops);
    visibleNodes = baseNodes.filter((n) => {
      if (!hopDistances!.has(n.module)) return false;
      if (q && n.module !== opts.focusedModule && !n.module.toLowerCase().includes(q)) {
        return false;
      }
      return true;
    });
  } else {
    visibleNodes = baseNodes.filter((n) => !q || n.module.toLowerCase().includes(q));
  }

  const visibleSet = new Set(visibleNodes.map((n) => n.module));
  const visibleEdges = baseEdges.filter((e) => visibleSet.has(e.from) && visibleSet.has(e.to));
  return { visibleNodes, visibleEdges, hopDistances, effectiveScope };
}

function sortByConnectivity(list: ModuleDependencyNode[]): void {
  list.sort(
    (a, b) =>
      b.inDegree + b.outDegree - (a.inDegree + a.outDegree) ||
      compareLocaleStrings(a.module, b.module),
  );
}

/**
 * Walks a cyclic component along its directed edges so multi-node cycles (triangles, 4-rings,
 * pentagons) sit sequentially around their perimeter without crossing star-shaped edges.
 */
function orderCycleRing(
  comp: readonly ModuleDependencyNode[],
  edges: readonly ModuleDependencyEdge[],
): ModuleDependencyNode[] {
  if (comp.length <= 2) return [...comp];
  const byName = new Map(comp.map((n) => [n.module, n]));
  const outAdj = new Map<string, string[]>();
  const inAdj = new Map<string, string[]>();
  for (const n of comp) {
    outAdj.set(n.module, []);
    inAdj.set(n.module, []);
  }
  for (const e of edges) {
    if (e.from === e.to || !byName.has(e.from) || !byName.has(e.to)) continue;
    outAdj.get(e.from)!.push(e.to);
    inAdj.get(e.to)!.push(e.from);
  }

  const ordered: ModuleDependencyNode[] = [];
  const used = new Set<string>();
  const seed = [...comp];
  sortByConnectivity(seed);

  for (const start of seed) {
    if (used.has(start.module)) continue;
    let cur: string | null = start.module;
    while (cur !== null && !used.has(cur)) {
      used.add(cur);
      ordered.push(byName.get(cur)!);
      const nextOut: string | null = (outAdj.get(cur) ?? []).find((m) => !used.has(m)) ?? null;
      const nextIn: string | null =
        nextOut ?? (inAdj.get(cur) ?? []).find((m) => !used.has(m)) ?? null;
      cur = nextIn;
    }
  }
  return ordered;
}

/**
 * Orders nodes within a horizontal tier so intra-layer circular dependency partners sit
 * immediately adjacent to each other (never split across row boundaries when avoidable),
 * preventing cycle arrows from slicing diagonally across unrelated modules.
 */
function orderLayerGroupingCycles(
  list: readonly ModuleDependencyNode[],
  edges: readonly ModuleDependencyEdge[],
  rowWidth: number,
): ModuleDependencyNode[] {
  const byName = new Map(list.map((n) => [n.module, n]));
  const adj = new Map<string, Set<string>>();
  for (const e of edges) {
    if (!e.inCycle || e.from === e.to) continue;
    if (!byName.has(e.from) || !byName.has(e.to)) continue;
    if (!adj.has(e.from)) adj.set(e.from, new Set());
    if (!adj.has(e.to)) adj.set(e.to, new Set());
    adj.get(e.from)!.add(e.to);
    adj.get(e.to)!.add(e.from);
  }
  if (adj.size === 0) {
    return [...list];
  }

  const visited = new Set<string>();
  const cycleGroups: ModuleDependencyNode[][] = [];
  for (const n of list) {
    if (!adj.has(n.module) || visited.has(n.module)) continue;
    const group: ModuleDependencyNode[] = [];
    const q = [n.module];
    visited.add(n.module);
    while (q.length > 0) {
      const cur = q.shift()!;
      group.push(byName.get(cur)!);
      for (const nxt of adj.get(cur) ?? []) {
        if (!visited.has(nxt)) {
          visited.add(nxt);
          q.push(nxt);
        }
      }
    }
    sortByConnectivity(group);
    cycleGroups.push(group);
  }

  const rest = list.filter((n) => !visited.has(n.module));
  const ordered: ModuleDependencyNode[] = [];
  let restIdx = 0;

  for (const group of cycleGroups) {
    // Keep compact cycle clusters (2-3 nodes) intact on the same visual row whenever possible.
    if (rowWidth >= 2 && group.length <= rowWidth) {
      const colInRow = ordered.length % rowWidth;
      const spaceLeft = rowWidth - colInRow;
      if (colInRow > 0 && group.length > spaceLeft) {
        const fill = Math.min(spaceLeft, rest.length - restIdx);
        for (let i = 0; i < fill; i++) {
          ordered.push(rest[restIdx++]!);
        }
      }
    }
    ordered.push(...group);
  }
  while (restIdx < rest.length) {
    ordered.push(rest[restIdx++]!);
  }
  return ordered;
}

/**
 * Computes a landscape-oriented topological layout:
 *  - Compact or deep-pipeline graphs use Left-to-Right (`lr`) columns (wrapping tall columns into
 *    sub-lanes when a single column exceeds 14 nodes).
 *  - Wide, shallow large graphs (such as 100+ module workbooks concentrated into 2-5 layers)
 *    automatically lay out as Top-to-Bottom (`tb`) horizontal tiers sized to fill horizontal
 *    viewport width instead of collapsing into an unreadable vertical skyscraper.
 */
export function computeLayeredPositions(
  nodes: readonly ModuleDependencyNode[],
  edges: readonly ModuleDependencyEdge[],
  opts?: { preferredAspect?: number | undefined },
): PositionedGraph {
  const pos = new Map<string, { x: number; y: number }>();
  const bands: TierBand[] = [];
  if (nodes.length === 0) {
    return { pos, width: 680, height: 300, orientation: "lr", bands };
  }

  const nodeNames = new Set(nodes.map((n) => n.module));
  const outMap = new Map<string, string[]>();
  const inMap = new Map<string, string[]>();
  const inDeg = new Map<string, number>();
  for (const n of nodes) {
    outMap.set(n.module, []);
    inMap.set(n.module, []);
    inDeg.set(n.module, 0);
  }
  for (const e of edges) {
    if (!nodeNames.has(e.from) || !nodeNames.has(e.to)) continue;
    outMap.get(e.from)!.push(e.to);
    inMap.get(e.to)!.push(e.from);
    inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);
  }

  // Assign layers via Kahn longest-path layering, iteratively breaking cycle stalls so
  // non-cycle downstream callees of cyclic hubs advance cleanly to subsequent columns/tiers.
  const layerOf = new Map<string, number>();
  const remainingIn = new Map(inDeg);
  const processed = new Set<string>();
  const pinned = new Set<string>();
  const queue: string[] = [];
  const connectedNodes = nodes.filter((n) => !n.isIsolated);

  const drainQueue = (): void => {
    while (queue.length > 0) {
      const cur = queue.shift()!;
      if (processed.has(cur)) continue;
      processed.add(cur);
      const curLayer = layerOf.get(cur) ?? 0;
      for (const next of outMap.get(cur) ?? []) {
        if (processed.has(next)) continue;
        if (!pinned.has(next)) {
          const nextLayer = Math.max(layerOf.get(next) ?? 0, Math.min(curLayer + 1, 8));
          layerOf.set(next, nextLayer);
        }
        const deg = (remainingIn.get(next) ?? 1) - 1;
        remainingIn.set(next, deg);
        if (deg <= 0) queue.push(next);
      }
    }
  };

  for (const n of connectedNodes) {
    if ((remainingIn.get(n.module) ?? 0) === 0) {
      layerOf.set(n.module, 0);
      queue.push(n.module);
    }
  }
  drainQueue();

  // Break any remaining cycle stalls: seed unlayered cycle members from their deepest
  // already-layered callers, then propagate downstream callees cleanly to layer + 1.
  while (processed.size < connectedNodes.length) {
    const unproc = connectedNodes.filter((n) => !processed.has(n.module));
    if (unproc.length === 0) break;

    const seeds = unproc.filter((n) => n.inCycle);
    const pool = seeds.length > 0 ? seeds : unproc;
    // Prefer nodes that already have a layered incoming caller, or lowest remaining in-degree.
    let bestLayer = Infinity;
    let chosen: ModuleDependencyNode[] = [];
    for (const n of pool) {
      let maxCaller = -1;
      for (const caller of inMap.get(n.module) ?? []) {
        if (processed.has(caller)) {
          maxCaller = Math.max(maxCaller, layerOf.get(caller) ?? 0);
        }
      }
      const candidateLayer =
        maxCaller >= 0
          ? Math.min(maxCaller + 1, 8)
          : (layerOf.get(n.module) ?? (n.inDegree === 0 ? 0 : 1));
      if (candidateLayer < bestLayer) {
        bestLayer = candidateLayer;
        chosen = [n];
      } else if (candidateLayer === bestLayer) {
        chosen.push(n);
      }
    }

    // Group mutual cycle partners onto the same tier before propagating their callees onward.
    const chosenSet = new Set(chosen.map((n) => n.module));
    const batch: ModuleDependencyNode[] = [];
    for (const n of chosen) {
      batch.push(n);
      if (n.inCycle) {
        for (const nxt of outMap.get(n.module) ?? []) {
          if (
            !processed.has(nxt) &&
            !chosenSet.has(nxt) &&
            (inMap.get(n.module) ?? []).includes(nxt)
          ) {
            const partner = unproc.find((u) => u.module === nxt);
            if (partner) {
              chosenSet.add(nxt);
              batch.push(partner);
            }
          }
        }
      }
    }

    for (const n of batch) {
      pinned.add(n.module);
      layerOf.set(n.module, bestLayer);
      queue.push(n.module);
    }
    drainQueue();
  }

  const layers = new Map<number, ModuleDependencyNode[]>();
  const isolated: ModuleDependencyNode[] = [];
  for (const n of nodes) {
    if (n.isIsolated) {
      isolated.push(n);
      continue;
    }
    const c = layerOf.get(n.module) ?? 0;
    const list = layers.get(c) ?? [];
    list.push(n);
    layers.set(c, list);
  }

  const layerKeys = [...layers.keys()].sort((a, b) => a - b);
  let maxLayerSize = 0;
  let connectedCount = 0;
  for (const key of layerKeys) {
    const list = layers.get(key)!;
    sortByConnectivity(list);
    maxLayerSize = Math.max(maxLayerSize, list.length);
    connectedCount += list.length;
  }

  const preferredAspect = Math.max(1.2, Math.min(2.5, opts?.preferredAspect ?? 1.85));

  // Pure-cycle / single-layer views (such as "Circular only"): group separate cycle components
  // side-by-side horizontally instead of dumping every cycle node into one vertical stack.
  if (layerKeys.length === 1 && connectedCount >= 2 && isolated.length === 0) {
    const onlyLayer = layers.get(layerKeys[0]!)!;
    const adj = new Map<string, Set<string>>();
    for (const n of onlyLayer) adj.set(n.module, new Set());
    for (const e of edges) {
      if (adj.has(e.from) && adj.has(e.to)) {
        adj.get(e.from)!.add(e.to);
        adj.get(e.to)!.add(e.from);
      }
    }
    const visited = new Set<string>();
    const components: ModuleDependencyNode[][] = [];
    const byName = new Map(onlyLayer.map((n) => [n.module, n]));
    for (const n of onlyLayer) {
      if (visited.has(n.module)) continue;
      const comp: ModuleDependencyNode[] = [];
      const q = [n.module];
      visited.add(n.module);
      while (q.length > 0) {
        const cur = q.shift()!;
        comp.push(byName.get(cur)!);
        for (const nxt of adj.get(cur) ?? []) {
          if (!visited.has(nxt)) {
            visited.add(nxt);
            q.push(nxt);
          }
        }
      }
      components.push(orderCycleRing(comp, edges));
    }

    if (components.length >= 2) {
      const compGapX = 48;
      const compGapY = 56;
      const padX = 56;
      const padY = 48;
      const maxRowW = Math.max(960, Math.round(connectedCount * 115));

      let curX = padX;
      let curY = padY;
      let rowH = 0;

      for (const comp of components) {
        let compW: number;
        let compH: number;
        const localPos: { node: ModuleDependencyNode; x: number; y: number }[] = [];
        if (comp.length === 1) {
          compW = NODE_W;
          compH = NODE_H;
          localPos.push({ node: comp[0]!, x: NODE_W / 2, y: NODE_H / 2 });
        } else if (comp.length === 2) {
          // Pair stacked vertically with wide 42px channel so bidirectional cycle arrows bow cleanly.
          const pairGap = NODE_H + 42;
          compW = NODE_W + 32;
          compH = NODE_H + pairGap;
          localPos.push({ node: comp[0]!, x: compW / 2, y: NODE_H / 2 });
          localPos.push({ node: comp[1]!, x: compW / 2, y: NODE_H / 2 + pairGap });
        } else {
          const r = Math.max(76, Math.ceil((comp.length * 145) / (2 * Math.PI)));
          const rx = r + 24;
          const ry = Math.round(r * 0.78);
          compW = rx * 2 + NODE_W;
          compH = ry * 2 + NODE_H;
          comp.forEach((node, i) => {
            const a = (2 * Math.PI * i) / comp.length - Math.PI / 2;
            localPos.push({
              node,
              x: compW / 2 + rx * Math.cos(a),
              y: compH / 2 + ry * Math.sin(a),
            });
          });
        }

        if (curX > padX && curX + compW > maxRowW) {
          curX = padX;
          curY += rowH + compGapY;
          rowH = 0;
        }
        for (const lp of localPos) {
          pos.set(lp.node.module, { x: curX + lp.x, y: curY + lp.y });
        }
        bands.push({
          x: curX - 12,
          y: curY - 12,
          width: compW + 24,
          height: compH + 24,
          index: bands.length,
        });
        curX += compW + compGapX;
        rowH = Math.max(rowH, compH);
      }

      const xs = [...pos.values()].map((p) => p.x);
      const ys = [...pos.values()].map((p) => p.y);
      const minX = Math.min(...xs) - NODE_W / 2;
      const maxX = Math.max(...xs) + NODE_W / 2;
      const maxY = Math.max(...ys) + NODE_H / 2;
      const contentW = maxX - minX;
      const width = Math.round(Math.max(760, contentW + 96));
      const shiftX = (width - contentW) / 2 - minX;
      if (Math.abs(shiftX) > 0.5) {
        for (const p of pos.values()) p.x += shiftX;
        for (const b of bands) b.x += shiftX;
      }
      return { pos, width, height: Math.round(Math.max(320, maxY + 48)), orientation: "lr", bands };
    }
  }

  const useHorizontalTiers =
    layerKeys.length > 0 && maxLayerSize > 10 && maxLayerSize > layerKeys.length * 2.2;

  if (useHorizontalTiers) {
    const colPitch = NODE_W + 18;
    const rowPitch = NODE_H + 16;
    const tierGap = 54;
    const bandPadX = 16;
    const bandPadY = 14;
    const padX = 48;
    const padY = 36;

    const targetCols = Math.max(
      5,
      Math.min(
        12,
        Math.ceil(Math.sqrt(connectedCount * preferredAspect * 1.2 * (rowPitch / colPitch))),
      ),
    );
    const maxColsUsed = Math.min(targetCols, Math.max(maxLayerSize, 1));
    const gridW = maxColsUsed * colPitch - (colPitch - NODE_W);
    const isoCols =
      isolated.length > 0
        ? Math.max(targetCols, Math.min(12, Math.ceil(Math.sqrt(isolated.length * 1.8))))
        : 0;
    const isoUsedCols = Math.min(isoCols, isolated.length);
    const isoGridW = isoUsedCols > 0 ? isoUsedCols * colPitch - (colPitch - NODE_W) : 0;
    const layoutW = Math.max(gridW, isoGridW);
    const tierOffsetX = padX + (layoutW - gridW) / 2;

    let cursorY = padY;
    layerKeys.forEach((lKey, tierIdx) => {
      const list = orderLayerGroupingCycles(layers.get(lKey)!, edges, targetCols);
      const rows = Math.ceil(list.length / targetCols);
      const bandTop = cursorY - bandPadY;
      let maxRowY = cursorY;

      for (let r = 0; r < rows; r++) {
        const start = r * targetCols;
        const rowNodes = list.slice(start, start + targetCols);
        const rowW = rowNodes.length * colPitch - (colPitch - NODE_W);
        const rowStartX = tierOffsetX + (gridW - rowW) / 2 + NODE_W / 2;
        const y = cursorY + r * rowPitch + NODE_H / 2;
        rowNodes.forEach((node, idx) => {
          pos.set(node.module, { x: rowStartX + idx * colPitch, y });
        });
        maxRowY = y;
      }

      const bandHeight = maxRowY + NODE_H / 2 + bandPadY - bandTop;
      bands.push({
        x: tierOffsetX - bandPadX,
        y: bandTop,
        width: gridW + bandPadX * 2,
        height: bandHeight,
        index: tierIdx,
      });
      cursorY = bandTop + bandHeight + tierGap;
    });

    let maxY = cursorY - tierGap + 36;
    if (isolated.length > 0) {
      const isoStartX = padX + (layoutW - isoGridW) / 2;
      const isoStartY = cursorY;
      let maxIsoY = isoStartY;
      isolated.forEach((node, idx) => {
        const gx = idx % isoCols;
        const gy = Math.floor(idx / isoCols);
        const x = isoStartX + gx * colPitch + NODE_W / 2;
        const y = isoStartY + gy * rowPitch + NODE_H / 2;
        pos.set(node.module, { x, y });
        if (y > maxIsoY) maxIsoY = y;
      });
      maxY = Math.max(maxY, maxIsoY + NODE_H / 2 + 36);
    }

    const xs = [...pos.values()].map((p) => p.x);
    const minX = Math.min(...xs) - NODE_W / 2;
    const maxX = Math.max(...xs) + NODE_W / 2;
    const contentW = maxX - minX;
    const width = Math.round(Math.max(760, contentW + 96));
    const shiftX = (width - contentW) / 2 - minX;
    if (Math.abs(shiftX) > 0.5) {
      for (const p of pos.values()) {
        p.x += shiftX;
      }
      for (const b of bands) {
        b.x += shiftX;
      }
    }
    return { pos, width, height: Math.round(Math.max(320, maxY)), orientation: "tb", bands };
  }

  // Left-to-Right (`lr`) layered layout, wrapping any column exceeding maxColHeight into sub-lanes.
  const subLanePitch = NODE_W + 20;
  const layerGap = 68;
  const rowSpacing = NODE_H + 16;
  const padX = 96;
  const padY = 44;
  const maxRowsPerLane = Math.max(
    10,
    Math.min(15, Math.ceil(Math.sqrt(Math.max(connectedCount, 1) * 1.3))),
  );

  let cursorX = padX;
  let maxColRows = 0;
  layerKeys.forEach((lKey) => {
    const list = layers.get(lKey)!;
    const subLanes = Math.max(1, Math.ceil(list.length / maxRowsPerLane));
    const rowsPerLane = Math.ceil(list.length / subLanes);
    maxColRows = Math.max(maxColRows, rowsPerLane);
    list.forEach((node, idx) => {
      const lane = Math.floor(idx / rowsPerLane);
      const rowIdx = idx % rowsPerLane;
      pos.set(node.module, {
        x: cursorX + lane * subLanePitch,
        y: padY + rowIdx * rowSpacing,
      });
    });
    cursorX += (subLanes - 1) * subLanePitch + NODE_W + layerGap;
  });

  // Place isolated modules in a wide horizontal grid below connected columns.
  const connectedH = maxColRows > 0 ? padY + maxColRows * rowSpacing + 16 : padY;
  const gridCols = Math.max(
    4,
    layerKeys.length,
    Math.min(10, Math.ceil(Math.sqrt(isolated.length * 1.6))),
  );
  let maxIsoY = connectedH;
  isolated.forEach((node, idx) => {
    const gx = idx % gridCols;
    const gy = Math.floor(idx / gridCols);
    const x = padX + gx * (NODE_W + 24);
    const y = connectedH + gy * rowSpacing;
    pos.set(node.module, { x, y });
    if (y > maxIsoY) maxIsoY = y;
  });

  const contentMinX = Math.min(...[...pos.values()].map((p) => p.x - NODE_W / 2));
  const contentMaxX = Math.max(...[...pos.values()].map((p) => p.x + NODE_W / 2));
  const contentW = contentMaxX - contentMinX;
  const width = Math.round(Math.max(720, contentW + 96));
  const shiftX = (width - contentW) / 2 - contentMinX;
  if (Math.abs(shiftX) > 0.5) {
    for (const p of pos.values()) {
      p.x += shiftX;
    }
  }
  const maxY = Math.max(320, maxIsoY + NODE_H + 36);
  return { pos, width, height: Math.round(maxY), orientation: "lr", bands };
}

/**
 * Dedicated 1-hop focal layout: direct callers on the left, focused module centered in the
 * middle (with bidirectional 2-cycle partners cleanly beside it), and direct callees on the right.
 * Large caller/callee fan-ins wrap into compact side-by-side columns so even mega-hubs stay
 * horizontal and legible.
 */
export function computeFocalPositions(
  nodes: readonly ModuleDependencyNode[],
  edges: readonly ModuleDependencyEdge[],
  focusedModule: string,
): PositionedGraph {
  const pos = new Map<string, { x: number; y: number }>();
  const bands: TierBand[] = [];
  if (nodes.length === 0) {
    return { pos, width: 680, height: 300, orientation: "lr", bands };
  }

  const incoming = new Set<string>();
  const outgoing = new Set<string>();
  for (const e of edges) {
    if (e.to === focusedModule && e.from !== focusedModule) incoming.add(e.from);
    if (e.from === focusedModule && e.to !== focusedModule) outgoing.add(e.to);
  }

  const callers: ModuleDependencyNode[] = [];
  const mutual: ModuleDependencyNode[] = [];
  const callees: ModuleDependencyNode[] = [];
  let centerNode: ModuleDependencyNode | null = null;

  for (const n of nodes) {
    if (n.module === focusedModule) {
      centerNode = n;
    } else if (incoming.has(n.module) && outgoing.has(n.module)) {
      mutual.push(n);
    } else if (incoming.has(n.module)) {
      callers.push(n);
    } else if (outgoing.has(n.module)) {
      callees.push(n);
    } else {
      callees.push(n);
    }
  }

  sortByConnectivity(callers);
  sortByConnectivity(mutual);
  sortByConnectivity(callees);

  const packSide = (list: ModuleDependencyNode[]): { cols: number; rows: number } => {
    if (list.length === 0) return { cols: 0, rows: 0 };
    const maxRows = Math.max(15, Math.min(18, Math.ceil(Math.sqrt(list.length * 1.8))));
    const cols = Math.ceil(list.length / maxRows);
    const rows = Math.ceil(list.length / cols);
    return { cols, rows };
  };

  const callerPack = packSide(callers);
  const calleePack = packSide(callees);
  const multiCol = callerPack.cols > 1 || calleePack.cols > 1;
  // When mega-hubs wrap into multiple columns, widen vertical corridors and stagger outer
  // columns by half a row pitch so outer curves thread between inner cards instead of behind them.
  const rowSpacing = multiCol ? NODE_H + 20 : NODE_H + 16;
  const mutualSpacing = NODE_H + 40;
  const subColSpacing = multiCol ? NODE_W + 30 : NODE_W + 20;
  const groupGap = 94;
  const padX = 72;
  const hasGroupLabels = callers.length > 0 || callees.length > 0;
  const labelBandH = hasGroupLabels ? 24 : 0;
  const padY = 48 + labelBandH;

  // Alternate mutual 2-cycle partners below (+1), above (-1), below (+2), above (-2)...
  // so 2 mutual cycle partners never hide each other's opposing arrows behind the first partner.
  const mutualOffsets = mutual.map((_, idx) => {
    const rank = Math.floor(idx / 2) + 1;
    return idx % 2 === 0 ? rank : -rank;
  });
  const minMutualOff = mutualOffsets.length > 0 ? Math.min(0, ...mutualOffsets) : 0;
  const maxMutualOff = mutualOffsets.length > 0 ? Math.max(0, ...mutualOffsets) : 0;
  const centerH = (maxMutualOff - minMutualOff) * mutualSpacing;

  const callerH =
    callerPack.rows > 0
      ? (callerPack.rows - 1) * rowSpacing + (callerPack.cols > 1 ? rowSpacing * 0.5 : 0)
      : 0;
  const calleeH =
    calleePack.rows > 0
      ? (calleePack.rows - 1) * rowSpacing + (calleePack.cols > 1 ? rowSpacing * 0.5 : 0)
      : 0;
  const totalContentH = Math.max(callerH, calleeH, centerH);
  const centerY = padY + totalContentH / 2;

  const groupLabels: FocalGroupLabel[] = [];
  let cursorX = padX + NODE_W / 2;

  if (callers.length > 0) {
    const startY = centerY - callerH / 2;
    const callerBlockLeft = cursorX - NODE_W / 2;
    const callerBlockW = (callerPack.cols - 1) * subColSpacing + NODE_W;
    callers.forEach((node, idx) => {
      // Fill inner column (closest to center) first so short edges sit right beside focus.
      const colFromInner = Math.floor(idx / callerPack.rows);
      const col = callerPack.cols - 1 - colFromInner;
      const row = idx % callerPack.rows;
      const staggerY = colFromInner % 2 === 1 ? rowSpacing * 0.5 : 0;
      pos.set(node.module, {
        x: cursorX + col * subColSpacing,
        y: startY + row * rowSpacing + staggerY,
      });
    });
    groupLabels.push({
      x: callerBlockLeft + callerBlockW / 2,
      y: startY - NODE_H / 2 - 14,
      kind: "callers",
      count: callers.length,
    });
    cursorX += (callerPack.cols - 1) * subColSpacing + NODE_W + groupGap;
  }

  if (centerNode) {
    const centerNodeY = centerY - ((minMutualOff + maxMutualOff) * mutualSpacing) / 2;
    pos.set(centerNode.module, { x: cursorX, y: centerNodeY });
    mutual.forEach((node, idx) => {
      pos.set(node.module, {
        x: cursorX,
        y: centerNodeY + mutualOffsets[idx]! * mutualSpacing,
      });
    });
    cursorX += NODE_W + groupGap;
  }

  if (callees.length > 0) {
    const startY = centerY - calleeH / 2;
    const calleeBlockLeft = cursorX - NODE_W / 2;
    const calleeBlockW = (calleePack.cols - 1) * subColSpacing + NODE_W;
    callees.forEach((node, idx) => {
      const col = Math.floor(idx / calleePack.rows);
      const row = idx % calleePack.rows;
      const staggerY = col % 2 === 1 ? rowSpacing * 0.5 : 0;
      pos.set(node.module, {
        x: cursorX + col * subColSpacing,
        y: startY + row * rowSpacing + staggerY,
      });
    });
    groupLabels.push({
      x: calleeBlockLeft + calleeBlockW / 2,
      y: startY - NODE_H / 2 - 14,
      kind: "callees",
      count: callees.length,
    });
  }

  const xs = [...pos.values()].map((p) => p.x);
  const ys = [...pos.values()].map((p) => p.y);
  const minX = Math.min(...xs) - NODE_W / 2;
  const maxX = Math.max(...xs) + NODE_W / 2;
  const minY = Math.min(
    Math.min(...ys) - NODE_H / 2,
    ...(groupLabels.length > 0 ? groupLabels.map((l) => l.y - 12) : [Infinity]),
  );
  const maxY = Math.max(...ys) + NODE_H / 2;
  const contentW = maxX - minX;
  const width = Math.round(Math.max(680, contentW + 96));
  const height = Math.round(Math.max(300, maxY - minY + 72));
  const shiftX = (width - contentW) / 2 - minX;
  const shiftY = (height - (maxY - minY)) / 2 - minY;
  for (const p of pos.values()) {
    p.x += shiftX;
    p.y += shiftY;
  }
  for (const l of groupLabels) {
    l.x += shiftX;
    l.y += shiftY;
  }

  return { pos, width, height, orientation: "lr", bands, groupLabels };
}

/**
 * Arranges nodes on a single non-overlapping ellipse for compact graphs (<= 24 nodes) or
 * concentric radial ellipses (highest-degree hubs inward, outer modules outward) for large
 * graphs so 100+ module circular views keep balanced ~1.5:1 aspect ratio and zero overlaps.
 */
export function computeCircularPositions(nodes: readonly ModuleDependencyNode[]): PositionedGraph {
  const pos = new Map<string, { x: number; y: number }>();
  const n = nodes.length;
  if (n === 0) return { pos, width: 680, height: 300, orientation: "lr", bands: [] };
  if (n === 1) {
    pos.set(nodes[0]!.module, { x: 340, y: 150 });
    return { pos, width: 680, height: 300, orientation: "lr", bands: [] };
  }

  if (n <= 24) {
    // Guarantee non-overlap at all angles on the ellipse: rx*dt >= 170 and ry*dt >= 52.
    const rx = Math.max(150, Math.ceil((n * 172) / (2 * Math.PI)));
    const ry = Math.max(105, Math.ceil((n * 54) / (2 * Math.PI)), Math.round(rx * 0.65));
    const width = Math.max(720, rx * 2 + NODE_W + 84);
    const height = Math.max(340, ry * 2 + NODE_H + 84);
    const cx = width / 2;
    const cy = height / 2;
    nodes.forEach((node, idx) => {
      const angle = (2 * Math.PI * idx) / n - Math.PI / 2;
      pos.set(node.module, { x: cx + rx * Math.cos(angle), y: cy + ry * Math.sin(angle) });
    });
    return { pos, width, height, orientation: "lr", bands: [] };
  }

  // Concentric rings for large graphs: hubs on inner rings, outer callers/leaves outward.
  const ordered = [...nodes];
  sortByConnectivity(ordered);
  const rings: { nodes: ModuleDependencyNode[]; rx: number; ry: number }[] = [];
  let idx = 0;
  let rx = 340;
  let ry = 220;
  const stepX = NODE_W + 42;
  const stepY = Math.round(stepX * 0.66);

  while (idx < ordered.length) {
    const cap = Math.max(
      8,
      Math.min(Math.floor((2 * Math.PI * rx) / 172), Math.floor((2 * Math.PI * ry) / 54)),
    );
    const slice = ordered.slice(idx, idx + cap);
    rings.push({ nodes: slice, rx, ry });
    idx += slice.length;
    rx += stepX;
    ry += stepY;
  }

  const maxRx = rings[rings.length - 1]!.rx;
  const maxRy = rings[rings.length - 1]!.ry;
  const width = Math.max(760, Math.round(maxRx * 2 + NODE_W + 96));
  const height = Math.max(480, Math.round(maxRy * 2 + NODE_H + 96));
  const cx = width / 2;
  const cy = height / 2;

  rings.forEach((ring, rIdx) => {
    const count = ring.nodes.length;
    const phase = rIdx % 2 === 1 ? Math.PI / count : 0;
    ring.nodes.forEach((node, i) => {
      const angle = (2 * Math.PI * i) / count - Math.PI / 2 + phase;
      pos.set(node.module, {
        x: cx + ring.rx * Math.cos(angle),
        y: cy + ring.ry * Math.sin(angle),
      });
    });
  });

  return { pos, width, height, orientation: "lr", bands: [] };
}

function computeEdgePath(
  a: { x: number; y: number },
  b: { x: number; y: number },
  layout: LayoutMode,
  orientation: LayoutOrientation,
): string {
  // Same-column stacked nodes (such as bidirectional cycle pairs):
  // - Tightly stacked nodes (< 30px vertical gap, e.g. lr columns) bow cleanly off the right/left
  //   box edges so arrowheads are never squished inside a 16px vertical gap.
  // - Wide-gap stacked cycle pairs (>= 30px gap, e.g. 1-hop focal / Circular-only) bow between
  //   their top and bottom edges.
  if (Math.abs(b.x - a.x) <= 10 && Math.abs(b.y - a.y) > NODE_H * 0.6) {
    const goingDown = b.y > a.y;
    if (Math.abs(b.y - a.y) < NODE_H + 30) {
      const side = goingDown ? 1 : -1;
      const x1 = a.x + side * (NODE_W / 2);
      const y1 = a.y;
      const x2 = b.x + side * (NODE_W / 2 + 4);
      const y2 = b.y;
      const ctrlX = x1 + side * 24;
      const midY = (y1 + y2) / 2;
      return `M ${x1.toFixed(1)} ${y1.toFixed(1)} Q ${ctrlX.toFixed(1)} ${midY.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
    }
    const bowX = goingDown ? 24 : -24;
    const x1 = a.x + (goingDown ? 12 : -12);
    const y1 = goingDown ? a.y + NODE_H / 2 : a.y - NODE_H / 2;
    const x2 = b.x + (goingDown ? 12 : -12);
    const y2 = goingDown ? b.y - NODE_H / 2 - 4 : b.y + NODE_H / 2 + 4;
    const midY = (y1 + y2) / 2;
    return `M ${x1.toFixed(1)} ${y1.toFixed(1)} Q ${(x1 + bowX).toFixed(1)} ${midY.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
  }

  // Same-row adjacent horizontal nodes (such as side-by-side cycle partners inside a tier):
  // arch gently above (left->right) and below (right->left) within the row gutter so both
  // opposing arrows stay crisp without overlapping the narrow horizontal gap.
  if (
    layout === "layered" &&
    orientation === "tb" &&
    Math.abs(b.y - a.y) <= 10 &&
    Math.abs(b.x - a.x) > NODE_W * 0.6 &&
    Math.abs(b.x - a.x) <= NODE_W + 64
  ) {
    const goingRight = b.x > a.x;
    const x1 = goingRight ? a.x + NODE_W / 2 - 16 : a.x - NODE_W / 2 + 16;
    const x2 = goingRight ? b.x - NODE_W / 2 + 16 : b.x + NODE_W / 2 - 16;
    const y1 = goingRight ? a.y - NODE_H / 2 : a.y + NODE_H / 2;
    const y2 = goingRight ? b.y - NODE_H / 2 - 3 : b.y + NODE_H / 2 + 3;
    const midX = (x1 + x2) / 2;
    const ctrlY = goingRight ? a.y - NODE_H / 2 - 12 : a.y + NODE_H / 2 + 12;
    return `M ${x1.toFixed(1)} ${y1.toFixed(1)} Q ${midX.toFixed(1)} ${ctrlY.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
  }

  if (layout === "layered" && orientation === "tb" && Math.abs(b.y - a.y) > NODE_H + 6) {
    const goingDown = b.y > a.y;
    const x1 = a.x;
    const y1 = goingDown ? a.y + NODE_H / 2 : a.y - NODE_H / 2;
    const x2 = b.x;
    const y2 = goingDown ? b.y - NODE_H / 2 - 4 : b.y + NODE_H / 2 + 4;
    const ctrlDy = Math.max(30, Math.abs(y2 - y1) * 0.45);
    const bowX = goingDown ? 0 : Math.sign(x2 - x1 || 1) * 24;
    const c1x = x1 + bowX;
    const c2x = x2 + bowX;
    const c1y = goingDown ? y1 + ctrlDy : y1 - ctrlDy;
    const c2y = goingDown ? y2 - ctrlDy : y2 + ctrlDy;
    return `M ${x1.toFixed(1)} ${y1.toFixed(1)} C ${c1x.toFixed(1)} ${c1y.toFixed(1)}, ${c2x.toFixed(1)} ${c2y.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
  }

  if (layout === "layered" && orientation === "lr" && Math.abs(b.x - a.x) > 10) {
    const x1 = b.x > a.x ? a.x + NODE_W / 2 : a.x - NODE_W / 2;
    const y1 = a.y;
    const x2 = b.x > a.x ? b.x - NODE_W / 2 - 4 : b.x + NODE_W / 2 + 4;
    const y2 = b.y;
    const ctrlDx = Math.max(36, Math.abs(x2 - x1) * 0.56);
    const c1x = b.x > a.x ? x1 + ctrlDx : x1 - ctrlDx;
    const c2x = b.x > a.x ? x2 - ctrlDx : x2 + ctrlDx;
    return `M ${x1.toFixed(1)} ${y1.toFixed(1)} C ${c1x.toFixed(1)} ${y1.toFixed(1)}, ${c2x.toFixed(1)} ${y2.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
  }

  const dx = b.x - a.x;
  const dy = b.y - a.y;
  const dist = Math.hypot(dx, dy) || 1;
  const padStart = Math.min(48, dist / 3);
  const padEnd = Math.min(56, dist / 3);
  const x1 = a.x + (dx / dist) * padStart;
  const y1 = a.y + (dy / dist) * padStart;
  const x2 = b.x - (dx / dist) * padEnd;
  const y2 = b.y - (dy / dist) * padEnd;
  const mx = (x1 + x2) / 2 - (dy / dist) * 14;
  const my = (y1 + y2) / 2 + (dx / dist) * 14;
  return `M ${x1.toFixed(1)} ${y1.toFixed(1)} Q ${mx.toFixed(1)} ${my.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
}

function buildGraphSvg(
  graph: ModuleDependencyGraph,
  opts: {
    filter: string;
    cyclesOnly: boolean;
    hideIsolated: boolean;
    scope: NeighborhoodScope;
    layout: LayoutMode;
    focusedModule: string | null;
    preferredAspect?: number;
  },
  handlers: {
    onFocusModule: (node: ModuleDependencyNode, detail: number) => void;
    onOpenModule: (node: ModuleDependencyNode) => void;
    onKeyboardFocus: (node: ModuleDependencyNode) => void;
    onContextMenu?: (node: ModuleDependencyNode, event: MouseEvent) => void;
    onEdgeAction?: (edge: ModuleDependencyEdge, event: MouseEvent) => void;
  },
): {
  svg: SVGSVGElement;
  width: number;
  height: number;
  visibleNodes: ModuleDependencyNode[];
  visibleEdges: ModuleDependencyEdge[];
  effectiveScope: NeighborhoodScope;
} {
  const { visibleNodes, visibleEdges, hopDistances, effectiveScope } = filterGraphNodesAndEdges(
    graph,
    {
      filter: opts.filter,
      cyclesOnly: opts.cyclesOnly,
      hideIsolated: opts.hideIsolated,
      scope: opts.scope,
      focusedModule: opts.focusedModule,
    },
  );
  const visibleSet = new Set(visibleNodes.map((n) => n.module));

  // Direct 1-hop neighborhood highlight set around the focused module.
  const neighborSet = new Set<string>();
  if (opts.focusedModule && visibleSet.has(opts.focusedModule)) {
    neighborSet.add(opts.focusedModule);
    for (const e of visibleEdges) {
      if (e.from === opts.focusedModule) neighborSet.add(e.to);
      if (e.to === opts.focusedModule) neighborSet.add(e.from);
    }
  }
  const hasFocus = neighborSet.size > 0;

  let laidOut: PositionedGraph;
  if (opts.layout === "circular") {
    laidOut = computeCircularPositions(visibleNodes);
  } else if (
    effectiveScope === "1-hop" &&
    opts.focusedModule &&
    visibleSet.has(opts.focusedModule)
  ) {
    laidOut = computeFocalPositions(visibleNodes, visibleEdges, opts.focusedModule);
  } else {
    laidOut = computeLayeredPositions(visibleNodes, visibleEdges, {
      preferredAspect: opts.preferredAspect,
    });
  }
  const { pos, width, height, orientation, bands, groupLabels } = laidOut;

  const svg = document.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svg.setAttribute("width", String(width));
  svg.setAttribute("height", String(height));
  svg.setAttribute(
    "class",
    visibleEdges.length > DENSE_EDGE_THRESHOLD ? "depgraph-svg depgraph-dense" : "depgraph-svg",
  );
  svg.setAttribute("data-orientation", orientation);
  svg.setAttribute("data-scope", effectiveScope);
  svg.setAttribute("dir", "ltr");
  svg.setAttribute("role", "img");
  svg.setAttribute("aria-label", uiT("ui.vbide.depgraph.title"));

  if (visibleNodes.length === 0) {
    return { svg, width, height, visibleNodes, visibleEdges, effectiveScope };
  }

  const defs = document.createElementNS(SVG_NS, "defs");
  for (const [id, cls] of [
    ["dg-arrow", "depgraph-arrow"],
    ["dg-arrow-cycle", "depgraph-arrow-cycle"],
    ["dg-arrow-focused", "depgraph-arrow-focused"],
  ] as const) {
    const marker = document.createElementNS(SVG_NS, "marker");
    marker.setAttribute("id", id);
    marker.setAttribute("viewBox", "0 0 10 10");
    marker.setAttribute("refX", "9");
    marker.setAttribute("refY", "5");
    marker.setAttribute("markerWidth", "6");
    marker.setAttribute("markerHeight", "6");
    marker.setAttribute("orient", "auto-start-reverse");
    const path = document.createElementNS(SVG_NS, "path");
    path.setAttribute("d", "M 0 1 L 10 5 L 0 9 z");
    path.setAttribute("class", cls);
    marker.appendChild(path);
    defs.appendChild(marker);
  }
  svg.appendChild(defs);

  // Subtle alternating architectural tier bands in horizontal-tier mode.
  if (bands.length > 1) {
    const bandGroup = document.createElementNS(SVG_NS, "g");
    bandGroup.setAttribute("data-layer", "bands");
    for (const b of bands) {
      const rect = document.createElementNS(SVG_NS, "rect");
      rect.setAttribute("x", b.x.toFixed(1));
      rect.setAttribute("y", b.y.toFixed(1));
      rect.setAttribute("width", b.width.toFixed(1));
      rect.setAttribute("height", b.height.toFixed(1));
      rect.setAttribute("rx", "8");
      rect.setAttribute(
        "class",
        b.index % 2 === 0 ? "depgraph-tier-band" : "depgraph-tier-band depgraph-tier-band-alt",
      );
      bandGroup.appendChild(rect);
    }
    svg.appendChild(bandGroup);
  }

  // Draw curved Bezier edges inside a dedicated layer so focused edges can lift above dimmed ones.
  const edgeGroup = document.createElementNS(SVG_NS, "g");
  edgeGroup.setAttribute("data-layer", "edges");
  const edgeHitGroup = handlers.onEdgeAction ? document.createElementNS(SVG_NS, "g") : null;
  edgeHitGroup?.setAttribute("data-layer", "edge-hits");
  const focusedEdgeEls: SVGPathElement[] = [];
  const incidentByModule = new Map<string, SVGPathElement[]>();
  const registerModIncident = (modName: string, el: SVGPathElement): void => {
    let list = incidentByModule.get(modName);
    if (!list) {
      list = [];
      incidentByModule.set(modName, list);
    }
    list.push(el);
  };

  const setEdgeHover = (el: SVGPathElement, hovered: boolean): void => {
    el.classList.toggle("depgraph-edge-hover", hovered);
    if (el.getAttribute("data-cycle") === "1") return;
    const useAccent = hovered || el.classList.contains("depgraph-edge-focused");
    el.setAttribute("marker-end", useAccent ? "url(#dg-arrow-focused)" : "url(#dg-arrow)");
  };

  for (const edge of visibleEdges) {
    const a = pos.get(edge.from);
    const b = pos.get(edge.to);
    if (!a || !b) continue;

    const isDirectToFocus =
      hasFocus && (edge.from === opts.focusedModule || edge.to === opts.focusedModule);
    const isRelevant = !hasFocus || isDirectToFocus || effectiveScope === "2-hop";
    const isFocusedEdge = isDirectToFocus;
    const isDimmedEdge = hasFocus && !isRelevant;

    const d = computeEdgePath(a, b, opts.layout, orientation);
    const path = document.createElementNS(SVG_NS, "path");
    path.setAttribute("d", d);
    path.setAttribute("fill", "none");
    path.setAttribute("data-from", edge.from);
    path.setAttribute("data-to", edge.to);
    if (edge.inCycle) path.setAttribute("data-cycle", "1");
    path.setAttribute(
      "class",
      [
        "depgraph-edge",
        edge.inCycle ? "depgraph-edge-cycle" : "",
        isFocusedEdge ? "depgraph-edge-focused" : "",
        isDimmedEdge ? "depgraph-dimmed" : "",
      ]
        .filter(Boolean)
        .join(" "),
    );
    path.setAttribute(
      "marker-end",
      edge.inCycle
        ? "url(#dg-arrow-cycle)"
        : isFocusedEdge
          ? "url(#dg-arrow-focused)"
          : "url(#dg-arrow)",
    );

    const title = document.createElementNS(SVG_NS, "title");
    title.textContent = `\u2066${edge.from}\u2069 -> \u2066${edge.to}\u2069 (${edge.callCount})`;
    path.appendChild(title);
    if (isFocusedEdge) {
      focusedEdgeEls.push(path);
    } else {
      edgeGroup.appendChild(path);
    }
    registerModIncident(edge.from, path);
    if (edge.to !== edge.from) {
      registerModIncident(edge.to, path);
    }

    if (edgeHitGroup && handlers.onEdgeAction) {
      const hit = document.createElementNS(SVG_NS, "path");
      hit.setAttribute("d", d);
      hit.setAttribute("fill", "none");
      hit.setAttribute("class", "depgraph-edge-hit");
      hit.setAttribute("data-from", edge.from);
      hit.setAttribute("data-to", edge.to);
      const hitTitle = document.createElementNS(SVG_NS, "title");
      hitTitle.textContent = `\u2066${edge.from}\u2069 -> \u2066${edge.to}\u2069 (${edge.callCount})`;
      hit.appendChild(hitTitle);
      const onEdgeEvt = (event: MouseEvent): void => {
        event.preventDefault();
        event.stopPropagation();
        handlers.onEdgeAction?.(edge, event);
      };
      hit.addEventListener("pointerenter", () => setEdgeHover(path, true));
      hit.addEventListener("pointerleave", () => setEdgeHover(path, false));
      hit.addEventListener("click", onEdgeEvt);
      hit.addEventListener("contextmenu", onEdgeEvt);
      edgeHitGroup.appendChild(hit);
    }
  }
  for (const path of focusedEdgeEls) {
    edgeGroup.appendChild(path);
  }
  svg.appendChild(edgeGroup);
  if (edgeHitGroup) {
    svg.appendChild(edgeHitGroup);
  }

  // Subtle column headers in 1-hop focal mode ("Callers (N)" / "Callees (N)").
  if (groupLabels && groupLabels.length > 0) {
    const labelGroup = document.createElementNS(SVG_NS, "g");
    labelGroup.setAttribute("data-layer", "labels");
    for (const gl of groupLabels) {
      const text = document.createElementNS(SVG_NS, "text");
      text.setAttribute("x", gl.x.toFixed(1));
      text.setAttribute("y", gl.y.toFixed(1));
      text.setAttribute("text-anchor", "middle");
      text.setAttribute("dominant-baseline", "central");
      text.setAttribute("class", "depgraph-group-label");
      text.textContent = uiT(
        gl.kind === "callers" ? "ui.vbide.depgraph.callersGroup" : "ui.vbide.depgraph.calleesGroup",
        { count: String(gl.count) },
      );
      labelGroup.appendChild(text);
    }
    svg.appendChild(labelGroup);
  }

  // Draw module nodes on top of edges with delegated O(deg) hover wire highlighting.
  const nodeGroup = document.createElementNS(SVG_NS, "g");
  nodeGroup.setAttribute("data-layer", "nodes");
  let hoveredModName: string | null = null;
  const setHoveredModule = (nextMod: string | null): void => {
    if (hoveredModName === nextMod) return;
    if (hoveredModName) {
      for (const el of incidentByModule.get(hoveredModName) ?? []) {
        setEdgeHover(el, false);
      }
    }
    hoveredModName = nextMod;
    if (hoveredModName) {
      for (const el of incidentByModule.get(hoveredModName) ?? []) {
        setEdgeHover(el, true);
      }
    }
  };
  const modAtTarget = (target: EventTarget | null): string | null =>
    target instanceof Element
      ? (target.closest("g.depgraph-node")?.getAttribute("data-module") ?? null)
      : null;
  nodeGroup.addEventListener("pointerover", (event) => setHoveredModule(modAtTarget(event.target)));
  nodeGroup.addEventListener("pointerout", (event) =>
    setHoveredModule(modAtTarget(event.relatedTarget)),
  );
  nodeGroup.addEventListener("pointerleave", () => setHoveredModule(null));
  for (const node of visibleNodes) {
    const p = pos.get(node.module)!;
    const isFocused = opts.focusedModule === node.module;
    const hop = hopDistances?.get(node.module);
    const isDimmed = hasFocus && effectiveScope === "all" && !neighborSet.has(node.module);
    const g = document.createElementNS(SVG_NS, "g");
    const cls = [
      "depgraph-node",
      node.inCycle ? "depgraph-node-cycle" : "",
      node.isHub ? "depgraph-node-hub" : "",
      node.isIsolated ? "depgraph-node-isolated" : "",
      hop === 2 ? "depgraph-node-hop2" : "",
      isFocused ? "depgraph-node-focused" : "",
      isDimmed ? "depgraph-dimmed" : "",
    ]
      .filter(Boolean)
      .join(" ");
    g.setAttribute("class", cls);
    g.setAttribute("data-module", node.module);
    if (hop !== undefined) g.setAttribute("data-hop", String(hop));
    g.setAttribute("transform", `translate(${p.x.toFixed(1)}, ${p.y.toFixed(1)})`);
    g.setAttribute("tabindex", "0");
    g.setAttribute("role", "button");
    g.setAttribute("aria-label", node.module);
    g.addEventListener("click", (event) => {
      event.stopPropagation();
      handlers.onFocusModule(node, event.detail);
    });
    g.addEventListener("dblclick", (event) => {
      event.stopPropagation();
      handlers.onOpenModule(node);
    });
    g.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      event.stopPropagation();
      handlers.onContextMenu?.(node, event);
    });
    g.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        handlers.onOpenModule(node);
      } else if (event.key === " ") {
        event.preventDefault();
        handlers.onKeyboardFocus(node);
      }
    });

    // Unified semi-opaque backing mask (+2px halo) matching Procedures tab so passing wires
    // stay subtly traceable without obscuring node labels across any theme.
    const bgRect = document.createElementNS(SVG_NS, "rect");
    bgRect.setAttribute("class", "depgraph-node-bg");
    bgRect.setAttribute("x", String(-NODE_W / 2 - 2));
    bgRect.setAttribute("y", String(-NODE_H / 2 - 2));
    bgRect.setAttribute("width", String(NODE_W + 4));
    bgRect.setAttribute("height", String(NODE_H + 4));
    bgRect.setAttribute("rx", "7");

    const rect = document.createElementNS(SVG_NS, "rect");
    rect.setAttribute("class", "depgraph-node-card");
    rect.setAttribute("x", String(-NODE_W / 2));
    rect.setAttribute("y", String(-NODE_H / 2));
    rect.setAttribute("width", String(NODE_W));
    rect.setAttribute("height", String(NODE_H));
    rect.setAttribute("rx", "6");

    const label = document.createElementNS(SVG_NS, "text");
    label.setAttribute("text-anchor", "middle");
    label.setAttribute("dominant-baseline", "central");
    label.textContent = truncateGraphLabel(node.module);

    const tip = document.createElementNS(SVG_NS, "title");
    tip.textContent = uiT("ui.vbide.depgraph.nodeTooltip", {
      module: node.module,
      procs: String(node.procedureCount),
      incoming: String(node.inDegree),
      outgoing: String(node.outDegree),
    });

    g.append(bgRect, rect, label, tip);
    nodeGroup.appendChild(g);
  }
  svg.appendChild(nodeGroup);

  return { svg, width, height, visibleNodes, visibleEdges, effectiveScope };
}

function emptyProcedureGraph(project: string | null = null): ProcedureDependencyGraph {
  return {
    project,
    modules: [],
    nodes: [],
    edges: [],
    cycles: [],
    nodeById: new Map(),
    incomingById: new Map(),
    outgoingById: new Map(),
  };
}

export function openDepGraphDialog(
  initialModuleGraph: ModuleDependencyGraph,
  host: DepGraphDialogHost,
  options?: DepGraphDialogOptions,
): void {
  closeDepGraphDialog();

  let graph: ModuleDependencyGraph = initialModuleGraph;
  let procGraph: ProcedureDependencyGraph =
    options?.procGraph ?? emptyProcedureGraph(initialModuleGraph.nodes[0]?.project ?? null);

  let recenterTimer: number | null = null;
  let resizeTimer: number | null = null;
  let filterTimer: number | null = null;
  let zoomAnimRaf: number | null = null;
  let zoomCommitTimer: number | null = null;
  let panRaf: number | null = null;
  let wheelPanRaf: number | null = null;
  let stageObserver: ResizeObserver | null = null;
  let refreshing = false;
  const clearRecenterTimer = (): void => {
    if (recenterTimer !== null) {
      window.clearTimeout(recenterTimer);
      recenterTimer = null;
    }
  };
  const clearResizeTimer = (): void => {
    if (resizeTimer !== null) {
      window.clearTimeout(resizeTimer);
      resizeTimer = null;
    }
  };
  const clearFilterTimer = (): void => {
    if (filterTimer !== null) {
      window.clearTimeout(filterTimer);
      filterTimer = null;
    }
  };
  let resetZoomPanControllers: (() => void) | null = null;

  let handleMaximizeChange: ((isMax: boolean) => void) | null = null;
  let detachMouseNav: (() => void) | null = null;
  let detachLanguageListener: (() => void) | null = null;

  const modal = openModal({
    backdropId: "depgraph-backdrop",
    cardId: "depgraph-card",
    label: uiT("ui.vbide.depgraph.modalTitle"),
    variant: "tool",
    maximizable: {
      onChange: (isMax) => {
        handleMaximizeChange?.(isMax);
      },
    },
    resizable: {
      preferenceKey: "depGraphDialog",
      minWidth: DEPGRAPH_MIN_WIDTH,
      minHeight: DEPGRAPH_MIN_HEIGHT,
      handleId: "depgraph-resize-handle",
    },
    closed: () => {
      clearRecenterTimer();
      clearResizeTimer();
      clearFilterTimer();
      resetZoomPanControllers?.();
      detachMouseNav?.();
      detachMouseNav = null;
      detachLanguageListener?.();
      detachLanguageListener = null;
      stageObserver?.disconnect();
      stageObserver = null;
      if (activeDepGraph === modal) {
        activeDepGraph = null;
      }
    },
  });
  activeDepGraph = modal;
  const { card, dismiss } = modal;

  // ---- Collapsed Single Header Row (Title + Tabs + Summary + Chip | Legend + Refresh + Max + Close) ----
  const tabBar = document.createElement("div");
  tabBar.id = "depgraph-tabbar";
  tabBar.className = "depgraph-tabbar";

  const tabList = document.createElement("div");
  tabList.className = "depgraph-tabs";
  tabList.setAttribute("role", "tablist");
  tabList.setAttribute("aria-label", uiT("ui.vbide.depgraph.tabsAria"));

  const makeTabBtn = (
    id: string,
    tab: DepGraphTab,
    iconClass: string,
  ): { btn: HTMLButtonElement; label: HTMLSpanElement } => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.id = id;
    btn.className = "depgraph-tab";
    btn.setAttribute("role", "tab");
    btn.dataset.tab = tab;
    const icon = document.createElement("span");
    icon.className = `codicon ${iconClass}`;
    icon.setAttribute("aria-hidden", "true");
    const label = document.createElement("span");
    btn.append(icon, label);
    return { btn, label };
  };
  const { btn: modulesTabBtn, label: modulesTabLabel } = makeTabBtn(
    "depgraph-tab-modules",
    "modules",
    "codicon-symbol-module",
  );
  const { btn: proceduresTabBtn, label: proceduresTabLabel } = makeTabBtn(
    "depgraph-tab-procedures",
    "procedures",
    "codicon-symbol-method",
  );
  tabList.append(modulesTabBtn, proceduresTabBtn);

  const summary = document.createElement("span");
  summary.id = "depgraph-summary";
  summary.className = "depgraph-summary";

  const contextChip = document.createElement("div");
  contextChip.id = "depgraph-context-chip";
  contextChip.className = "depgraph-context-chip";
  contextChip.hidden = true;
  const contextChipText = document.createElement("span");
  contextChipText.className = "depgraph-context-chip-text";
  const contextChipClear = document.createElement("button");
  contextChipClear.type = "button";
  contextChipClear.id = "depgraph-context-chip-clear";
  contextChipClear.className = "depgraph-context-chip-clear";
  const clearIcon = document.createElement("span");
  clearIcon.className = "codicon codicon-close";
  clearIcon.setAttribute("aria-hidden", "true");
  contextChipClear.appendChild(clearIcon);
  contextChip.append(contextChipText, contextChipClear);

  tabBar.append(tabList, summary, contextChip);

  const { head, title: headTitle } = createModalHeader({
    title: uiT("ui.vbide.depgraph.modalTitle"),
    closeId: "depgraph-close",
    onClose: () => dismiss(),
    subtitle: tabBar,
    maximize: { id: "depgraph-maximize", modal },
  });

  const legend = document.createElement("div");
  legend.id = "depgraph-legend";
  legend.className = "depgraph-legend";
  legend.hidden = true;
  const legendTexts: { el: HTMLSpanElement; key: string }[] = [];
  const addLegendItem = (cls: string, labelKey: string): void => {
    const item = document.createElement("span");
    item.className = "depgraph-legend-item";
    const swatch = document.createElement("span");
    swatch.className = `depgraph-legend-swatch ${cls}`;
    swatch.setAttribute("aria-hidden", "true");
    const txt = document.createElement("span");
    txt.textContent = uiT(labelKey);
    legendTexts.push({ el: txt, key: labelKey });
    item.append(swatch, txt);
    legend.appendChild(item);
  };
  addLegendItem("depgraph-legend-caller", "ui.vbide.depgraph.legendCaller");
  addLegendItem("depgraph-legend-selected", "ui.vbide.depgraph.legendSelected");
  addLegendItem("depgraph-legend-callee", "ui.vbide.depgraph.legendCallee");
  addLegendItem("depgraph-legend-cycle", "ui.vbide.depgraph.legendCycle");

  const refreshBtn = document.createElement("button");
  refreshBtn.type = "button";
  refreshBtn.id = "depgraph-refresh";
  refreshBtn.className = "modal-close";
  refreshBtn.dataset.sf = sf("xl-modal-close");
  const refreshLabel = uiT("ui.vbide.depgraph.refresh");
  refreshBtn.title = refreshLabel;
  refreshBtn.setAttribute("aria-label", refreshLabel);
  const refreshIcon = document.createElement("span");
  refreshIcon.className = "codicon codicon-refresh";
  refreshIcon.setAttribute("aria-hidden", "true");
  refreshBtn.appendChild(refreshIcon);
  refreshBtn.hidden = !host.refresh;

  head.querySelector(".modal-head-actions")?.prepend(legend, refreshBtn);

  // ---- Stationary Controls Row ----
  const controls = document.createElement("div");
  controls.className = "depgraph-controls";

  const filterWrap = document.createElement("div");
  filterWrap.className = "depgraph-filter-wrap";

  const filterInput = document.createElement("input");
  filterInput.type = "search";
  filterInput.id = "depgraph-filter";
  filterInput.className = "depgraph-filter";
  filterInput.dataset.sf = sf("xl-field", "compact");
  filterInput.dataset.escapeClear = "";
  filterInput.setAttribute("autocomplete", "off");
  filterInput.placeholder = uiT("ui.vbide.depgraph.filterPlaceholder");

  const searchMenu = document.createElement("div");
  searchMenu.id = "depgraph-search-menu";
  searchMenu.className = "depgraph-search-menu";
  searchMenu.dataset.sf = sf("xl-menu-dropdown");
  searchMenu.setAttribute("role", "listbox");
  searchMenu.setAttribute("aria-label", uiT("ui.vbide.depgraph.searchResultsAria"));
  searchMenu.hidden = true;

  filterWrap.append(filterInput, searchMenu);

  // Procedures-only module selector.
  const procModuleSelect = document.createElement("select");
  procModuleSelect.id = "depgraph-proc-module";
  procModuleSelect.className = "depgraph-proc-module";
  procModuleSelect.dataset.sf = sf("xl-select", "dense");
  procModuleSelect.setAttribute("aria-label", uiT("ui.vbide.depgraph.procModuleFilterAria"));
  procModuleSelect.hidden = true;

  const populateModuleSelect = (selectedMod: string | null): void => {
    procModuleSelect.replaceChildren();
    const allOpt = document.createElement("option");
    allOpt.value = "";
    allOpt.textContent = uiT("ui.vbide.depgraph.procAllModules");
    procModuleSelect.appendChild(allOpt);
    for (const mod of procGraph.modules) {
      const opt = document.createElement("option");
      opt.value = mod;
      opt.textContent = mod;
      procModuleSelect.appendChild(opt);
    }
    procModuleSelect.value =
      selectedMod && procGraph.modules.some((m) => m.toLowerCase() === selectedMod.toLowerCase())
        ? procGraph.modules.find((m) => m.toLowerCase() === selectedMod.toLowerCase())!
        : "";
  };

  const procColorLabel = document.createElement("label");
  procColorLabel.className = "depgraph-check";
  procColorLabel.id = "depgraph-proc-color-by-module-label";
  procColorLabel.hidden = true;
  const procColorBox = document.createElement("input");
  procColorBox.type = "checkbox";
  procColorBox.id = "depgraph-proc-color-by-module";
  const procColorText = document.createElement("span");
  procColorText.textContent = uiT("ui.vbide.depgraph.procColorByModule");
  procColorLabel.append(procColorBox, procColorText);

  const cyclesLabel = document.createElement("label");
  cyclesLabel.className = "depgraph-check";
  const cyclesBox = document.createElement("input");
  cyclesBox.type = "checkbox";
  cyclesBox.id = "depgraph-cycles-only";
  const cyclesText = document.createElement("span");
  cyclesText.textContent = uiT("ui.vbide.depgraph.cyclesOnly");
  cyclesLabel.append(cyclesBox, cyclesText);

  const isoLabel = document.createElement("label");
  isoLabel.className = "depgraph-check";
  const isoBox = document.createElement("input");
  isoBox.type = "checkbox";
  isoBox.id = "depgraph-hide-isolated";
  const isoText = document.createElement("span");
  isoText.textContent = uiT("ui.vbide.depgraph.hideIsolated");
  isoLabel.append(isoBox, isoText);

  const findGraphNode = (name: string | undefined): ModuleDependencyNode | null => {
    if (!name) return null;
    const low = name.toLowerCase();
    return graph.nodes.find((n) => n.module.toLowerCase() === low) ?? null;
  };
  const findProcNode = (
    ref: { module: string; procedure: string } | undefined,
  ): ProcedureGraphNode | null => {
    if (!ref) return null;
    return procGraph.nodeById.get(procNodeId(ref.module, ref.procedure)) ?? null;
  };

  let activeTab: DepGraphTab =
    options?.initialTab ??
    (options?.initialProcFocus || options?.initialModuleFilter ? "procedures" : "modules");

  // ---- Per-tab State ----
  let modCyclesOnly = false;
  let modHideIsolated = graph.nodes.length > 10 && graph.edges.length > 0;
  let modFilterText = "";
  let layoutMode: LayoutMode = graph.nodes.length >= 4 ? "layered" : "circular";
  let focusedNode: ModuleDependencyNode | null = findGraphNode(options?.initialFocus);
  let scope: NeighborhoodScope =
    focusedNode && options?.initialScope && options.initialScope !== "all"
      ? options.initialScope
      : "all";
  let activeEditorNode: ModuleDependencyNode | null = findGraphNode(options?.activeModule);

  let procCyclesOnly = false;
  let procHideIsolated = isLargeProcedureGraph(procGraph) && procGraph.edges.length > 0;
  let procFilterText = "";
  let procColorByModule: boolean | null = null;
  let procEffectiveColorByModule = true;
  let procFocused: ProcedureGraphNode | null = findProcNode(options?.initialProcFocus);
  let procModuleFilter: string | null = options?.initialModuleFilter ?? null;
  let procEdgePairFilter: { fromModule: string; toModule: string } | null = null;
  let procCycleModulesFilter: readonly string[] | null = null;
  let procScope: ProcedureScope = procFocused && isLargeProcedureGraph(procGraph) ? "1-hop" : "all";
  let procAutoScoped = false;
  const procCustomPositions = new Map<string, { x: number; y: number }>();

  const procScopeMaxHops = (s: ProcedureScope): number =>
    s === "1-hop" ? 1 : s === "2-hop" ? 2 : Number.POSITIVE_INFINITY;

  // If opening straight onto Procedures on a large/dense workbook with no focus/filter, auto-scope to activeModule.
  const maybeApplyLargeProcAutoScope = (): void => {
    if (
      !isLargeProcedureGraph(procGraph) ||
      procFocused ||
      procModuleFilter ||
      procEdgePairFilter ||
      procCycleModulesFilter ||
      procFilterText.trim().length > 0 ||
      procCyclesOnly
    ) {
      return;
    }
    const candidateMod = focusedNode?.module ?? activeEditorNode?.module ?? procGraph.modules[0];
    if (candidateMod) {
      procModuleFilter = candidateMod;
      procAutoScoped = true;
    }
  };
  if (activeTab === "procedures") {
    maybeApplyLargeProcAutoScope();
  }

  populateModuleSelect(procModuleFilter);

  type HistoryEntry =
    | {
        tab: "modules";
        module: string | null;
      }
    | {
        tab: "procedures";
        procId: string | null;
        moduleFilter: string | null;
        autoScoped: boolean;
        edgePairFilter: { fromModule: string; toModule: string } | null;
        cycleModulesFilter: readonly string[] | null;
      };
  const backHistory: HistoryEntry[] = [];
  const forwardHistory: HistoryEntry[] = [];

  let zoom = 1;
  let userManualZoom = false;

  const scopeGroup = document.createElement("div");
  scopeGroup.id = "depgraph-scope-group";
  scopeGroup.className = "depgraph-scope-group";
  scopeGroup.setAttribute("role", "group");
  scopeGroup.setAttribute("aria-label", uiT("ui.vbide.depgraph.scopeAria"));

  const applyScopeChoice = (mode: ProcedureScope): void => {
    if (activeTab === "modules") {
      if (mode === "chain") return;
      if (scope === mode) return;
      clearRecenterTimer();
      scope = mode;
      if (!focusedNode) {
        if (mode === "1-hop" && layoutMode === "circular") {
          layoutMode = "layered";
          updateLayoutBtn();
        }
        syncFooter();
        return;
      }
      if (mode !== "all" && filterInput.value.trim().length > 0) {
        filterInput.value = "";
        modFilterText = "";
      }
      if (mode === "1-hop" && layoutMode === "circular") {
        layoutMode = "layered";
        updateLayoutBtn();
      }
      userManualZoom = false;
      rerender(true);
    } else {
      if (procScope === mode) return;
      clearRecenterTimer();
      procScope = mode;
      if (!procFocused) {
        syncFooter();
        return;
      }
      if (mode !== "all" && filterInput.value.trim().length > 0) {
        filterInput.value = "";
        procFilterText = "";
      }
      if (mode !== "all" && (procAutoScoped || mode === "2-hop" || mode === "chain")) {
        procModuleFilter = null;
        procAutoScoped = false;
      }
      procCustomPositions.clear();
      userManualZoom = false;
      rerender(true);
    }
  };

  const makeScopeBtn = (
    id: string,
    mode: ProcedureScope,
    labelKey:
      | "ui.vbide.depgraph.scopeAll"
      | "ui.vbide.depgraph.scope1Hop"
      | "ui.vbide.depgraph.scope2Hop"
      | "ui.vbide.depgraph.scopeChain",
  ): HTMLButtonElement => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.id = id;
    btn.className = "depgraph-scope-btn";
    btn.textContent = uiT(labelKey);
    btn.addEventListener("click", () => applyScopeChoice(mode));
    return btn;
  };

  const scopeAllBtn = makeScopeBtn("depgraph-scope-all", "all", "ui.vbide.depgraph.scopeAll");
  const scope1HopBtn = makeScopeBtn("depgraph-scope-1hop", "1-hop", "ui.vbide.depgraph.scope1Hop");
  const scope2HopBtn = makeScopeBtn("depgraph-scope-2hop", "2-hop", "ui.vbide.depgraph.scope2Hop");
  const scopeChainBtn = makeScopeBtn(
    "depgraph-scope-chain",
    "chain",
    "ui.vbide.depgraph.scopeChain",
  );
  scopeGroup.append(scopeAllBtn, scope1HopBtn, scope2HopBtn, scopeChainBtn);

  const syncScopeButtons = (): void => {
    const isMod = activeTab === "modules";
    scopeChainBtn.hidden = isMod;
    const hasFocus = isMod ? focusedNode !== null : procFocused !== null;
    const activeMode: ProcedureScope = isMod ? scope : procScope;
    const needFocusTip = uiT(
      isMod ? "ui.vbide.depgraph.scopeNeedFocus" : "ui.vbide.depgraph.procNeedFocus",
    );
    const chainTip = uiT("ui.vbide.depgraph.scopeChainTitle");
    for (const [btn, mode] of [
      [scopeAllBtn, "all"],
      [scope1HopBtn, "1-hop"],
      [scope2HopBtn, "2-hop"],
      [scopeChainBtn, "chain"],
    ] as const) {
      const active = activeMode === mode;
      btn.setAttribute("aria-pressed", String(active));
      btn.classList.toggle("active", active);
      btn.disabled = false;
      if (mode === "chain") {
        btn.title = chainTip;
      } else if (!hasFocus && mode !== "all") {
        btn.title = needFocusTip;
      } else {
        btn.removeAttribute("title");
      }
    }
  };

  const layoutBtn = document.createElement("button");
  layoutBtn.type = "button";
  layoutBtn.id = "depgraph-layout";
  layoutBtn.className = "modal-button";
  const updateLayoutBtn = (): void => {
    layoutBtn.textContent = uiT(
      layoutMode === "layered"
        ? "ui.vbide.depgraph.layoutLayered"
        : "ui.vbide.depgraph.layoutCircular",
    );
  };
  updateLayoutBtn();

  // Procedures-only Reset Layout button (always mounted when on Procedures tab, disabled when clean -> 0px shift).
  const resetLayoutBtn = document.createElement("button");
  resetLayoutBtn.type = "button";
  resetLayoutBtn.id = "depgraph-proc-reset-layout";
  resetLayoutBtn.className = "modal-button";
  resetLayoutBtn.textContent = uiT("ui.vbide.depgraph.procResetLayout");
  resetLayoutBtn.hidden = true;
  resetLayoutBtn.disabled = true;
  resetLayoutBtn.addEventListener("click", () => {
    if (procCustomPositions.size === 0) return;
    procCustomPositions.clear();
    resetLayoutBtn.disabled = true;
    userManualZoom = false;
    rerender(true);
  });

  const zoomGroup = document.createElement("div");
  zoomGroup.className = "depgraph-zoom-group";

  const zoomOutBtn = document.createElement("button");
  zoomOutBtn.type = "button";
  zoomOutBtn.id = "depgraph-zoom-out";
  zoomOutBtn.className = "modal-button depgraph-zoom-btn";
  zoomOutBtn.title = uiT("ui.vbide.depgraph.zoomOut");
  zoomOutBtn.setAttribute("aria-label", uiT("ui.vbide.depgraph.zoomOut"));
  zoomOutBtn.textContent = "-";

  const zoomPctBtn = document.createElement("button");
  zoomPctBtn.type = "button";
  zoomPctBtn.id = "depgraph-zoom-pct";
  zoomPctBtn.className = "modal-button depgraph-zoom-pct";
  zoomPctBtn.title = uiT("ui.vbide.depgraph.zoomReset");
  zoomPctBtn.setAttribute("aria-label", uiT("ui.vbide.depgraph.zoomReset"));
  zoomPctBtn.textContent = "100%";

  const zoomFitBtn = document.createElement("button");
  zoomFitBtn.type = "button";
  zoomFitBtn.id = "depgraph-zoom-fit";
  zoomFitBtn.className = "modal-button";
  zoomFitBtn.textContent = uiT("ui.vbide.depgraph.zoomFit");

  const zoomInBtn = document.createElement("button");
  zoomInBtn.type = "button";
  zoomInBtn.id = "depgraph-zoom-in";
  zoomInBtn.className = "modal-button depgraph-zoom-btn";
  zoomInBtn.title = uiT("ui.vbide.depgraph.zoomIn");
  zoomInBtn.setAttribute("aria-label", uiT("ui.vbide.depgraph.zoomIn"));
  zoomInBtn.textContent = "+";

  zoomGroup.append(zoomOutBtn, zoomPctBtn, zoomFitBtn, zoomInBtn);

  let currentVisibleGraph: ModuleDependencyGraph = graph;
  let currentVisibleProc: FilteredProcedureGraph = {
    nodes: procGraph.nodes,
    connectedNodes: procGraph.nodes.filter((n) => !n.isIsolated),
    isolatedNodes: procGraph.nodes.filter((n) => n.isIsolated),
    edges: procGraph.edges,
    flow: null,
  };
  let currentBuiltProcSvg: BuiltProcedureSvg | null = null;

  const copyMermaidBtn = document.createElement("button");
  copyMermaidBtn.type = "button";
  copyMermaidBtn.id = "depgraph-copy-mermaid";
  copyMermaidBtn.className = "modal-button";
  copyMermaidBtn.textContent = uiT("ui.vbide.depgraph.copyMermaid");
  copyMermaidBtn.addEventListener("click", () => {
    const mmd =
      activeTab === "modules"
        ? formatDependencyGraphMermaid(currentVisibleGraph)
        : formatProcedureGraphMermaid(
            currentVisibleProc.connectedNodes,
            currentVisibleProc.edges,
            currentVisibleProc.isolatedNodes,
            procGraph.project ?? "",
          );
    copyWithButtonFeedback(copyMermaidBtn, mmd, {
      copiedLabel: uiT("ui.vbide.depgraph.copied"),
      idleLabel: () => uiT("ui.vbide.depgraph.copyMermaid"),
      durationMs: 1400,
      optimistic: true,
    });
  });

  controls.append(
    filterWrap,
    procModuleSelect,
    scopeGroup,
    procColorLabel,
    cyclesLabel,
    isoLabel,
    layoutBtn,
    resetLayoutBtn,
    zoomGroup,
    copyMermaidBtn,
  );

  const stage = document.createElement("div");
  stage.id = "depgraph-stage";
  stage.className = "depgraph-stage";

  // Drag-to-pan and Ctrl/Shift+Wheel pan use GPU-composited `translate3d` clamped to exact
  // scroll bounds (zero per-frame scroll-raster hitches or SVG hit-testing), committing to
  // native scrollLeft/scrollTop on release/settle with 0.0px jump.
  let dragging = false;
  let didDrag = false;
  let dragPointerId: number | null = null;
  let suppressNextModuleClick = false;
  let dragStartX = 0;
  let dragStartY = 0;
  let scrollStartX = 0;
  let scrollStartY = 0;
  let panMaxScrollX = 0;
  let panMaxScrollY = 0;
  let pendingDragClientX = 0;
  let pendingDragClientY = 0;
  let wheelPanCommitTimer: number | null = null;

  interface GpuWheelPanSession {
    startScrollX: number;
    startScrollY: number;
    maxScrollX: number;
    maxScrollY: number;
    curScrollX: number;
    curScrollY: number;
    targetScrollX: number;
    targetScrollY: number;
    lastFrameTime: number;
  }
  let wheelPanSession: GpuWheelPanSession | null = null;

  let currentSvgW = 680;
  let currentSvgH = 340;
  let currentSvgEl: SVGSVGElement | null = null;
  let lastDisplayedZoomPct = -1;

  interface ZoomStageGeom {
    originX: number;
    originY: number;
    innerW: number;
    innerH: number;
  }

  const measureStageGeom = (): ZoomStageGeom => {
    const sRect = stage.getBoundingClientRect();
    const cs = getComputedStyle(stage);
    const padL = parseFloat(cs.paddingLeft) || 12;
    const padR = parseFloat(cs.paddingRight) || 12;
    const padT = parseFloat(cs.paddingTop) || 12;
    const padB = parseFloat(cs.paddingBottom) || 12;
    return {
      originX: sRect.left + stage.clientLeft + padL,
      originY: sRect.top + stage.clientTop + padT,
      innerW: Math.max(0, stage.clientWidth - padL - padR),
      innerH: Math.max(0, stage.clientHeight - padT - padB),
    };
  };

  const clampAxisPos = (
    rawPos: number,
    contentSize: number,
    innerSize: number,
    origin: number,
  ): number => {
    if (contentSize <= innerSize) {
      return origin + (innerSize - contentSize) / 2;
    }
    return Math.max(origin - (contentSize - innerSize), Math.min(origin, rawPos));
  };

  const updateZoomPctLabel = (z: number): void => {
    const pct = Math.round(z * 100);
    if (pct !== lastDisplayedZoomPct) {
      lastDisplayedZoomPct = pct;
      zoomPctBtn.textContent = `${pct}%`;
    }
  };

  // GPU-composited wheel-zoom session: applies pure `translate3d + scale` on the SVG layer
  // during active wheel gestures (zero layout/SVG re-rasterization per frame) and commits
  // exact vector width/height + scrollLeft/scrollTop once settled with 0.0px jump.
  interface GpuZoomSession {
    geom: ZoomStageGeom;
    baseZoom: number;
    baseSvgX: number;
    baseSvgY: number;
    curZoom: number;
    curSvgX: number;
    curSvgY: number;
    targetZoom: number;
    anchorX: number;
    anchorY: number;
    lastFrameTime: number;
  }
  let zoomSession: GpuZoomSession | null = null;

  const prefersReducedMotion = (): boolean =>
    typeof window.matchMedia === "function" &&
    window.matchMedia("(prefers-reduced-motion: reduce)").matches;

  const clearZoomCommitTimer = (): void => {
    if (zoomCommitTimer !== null) {
      window.clearTimeout(zoomCommitTimer);
      zoomCommitTimer = null;
    }
  };

  const clearZoomAnimRaf = (): void => {
    if (zoomAnimRaf !== null) {
      cancelAnimationFrame(zoomAnimRaf);
      zoomAnimRaf = null;
    }
  };

  const clearWheelPanCommitTimer = (): void => {
    if (wheelPanCommitTimer !== null) {
      window.clearTimeout(wheelPanCommitTimer);
      wheelPanCommitTimer = null;
    }
  };

  const cancelPendingPanRafs = (): void => {
    if (panRaf !== null) {
      cancelAnimationFrame(panRaf);
      panRaf = null;
    }
    if (wheelPanRaf !== null) {
      cancelAnimationFrame(wheelPanRaf);
      wheelPanRaf = null;
    }
    clearWheelPanCommitTimer();
    wheelPanSession = null;
  };

  const commitWheelPanNow = (snapToTarget = true): void => {
    if (wheelPanRaf !== null) {
      cancelAnimationFrame(wheelPanRaf);
      wheelPanRaf = null;
    }
    clearWheelPanCommitTimer();
    const p = wheelPanSession;
    wheelPanSession = null;
    if (!p || !currentSvgEl) {
      return;
    }
    const finalX = snapToTarget ? p.targetScrollX : p.curScrollX;
    const finalY = snapToTarget ? p.targetScrollY : p.curScrollY;
    currentSvgEl.style.transform = "";
    stage.scrollLeft = Math.round(finalX);
    stage.scrollTop = Math.round(finalY);
  };

  const applyZoom = (): void => {
    updateZoomPctLabel(zoom);
    if (!currentSvgEl) return;
    currentSvgEl.style.width = `${Math.round(currentSvgW * zoom)}px`;
    currentSvgEl.style.height = `${Math.round(currentSvgH * zoom)}px`;
  };

  /** Commits any active GPU zoom transform into crisp native vector size and scroll offsets. */
  const commitZoomTransformNow = (snapToTarget = true): void => {
    clearZoomAnimRaf();
    clearZoomCommitTimer();
    const s = zoomSession;
    zoomSession = null;
    if (!s || !currentSvgEl) return;

    let finalZoom = s.curZoom;
    let finalSvgX = s.curSvgX;
    let finalSvgY = s.curSvgY;
    if (snapToTarget && Math.abs(s.targetZoom - s.curZoom) > 1e-5) {
      const u = (s.anchorX - s.curSvgX) / s.curZoom;
      const v = (s.anchorY - s.curSvgY) / s.curZoom;
      finalZoom = s.targetZoom;
      finalSvgX = clampAxisPos(
        s.anchorX - u * finalZoom,
        currentSvgW * finalZoom,
        s.geom.innerW,
        s.geom.originX,
      );
      finalSvgY = clampAxisPos(
        s.anchorY - v * finalZoom,
        currentSvgH * finalZoom,
        s.geom.innerH,
        s.geom.originY,
      );
    }

    currentSvgEl.style.transform = "";
    zoom = finalZoom;
    applyZoom();
    stage.scrollLeft = Math.max(0, Math.round(s.geom.originX - finalSvgX));
    stage.scrollTop = Math.max(0, Math.round(s.geom.originY - finalSvgY));
  };

  const cancelActiveZoomPan = (): void => {
    clearZoomAnimRaf();
    clearZoomCommitTimer();
    cancelPendingPanRafs();
    zoomSession = null;
    dragging = false;
    didDrag = false;
    dragPointerId = null;
    stage.classList.remove("depgraph-stage-panning");
    if (currentSvgEl) {
      currentSvgEl.style.transform = "";
    }
  };
  resetZoomPanControllers = cancelActiveZoomPan;

  const scheduleZoomCommit = (): void => {
    clearZoomCommitTimer();
    zoomCommitTimer = window.setTimeout(() => {
      zoomCommitTimer = null;
      commitZoomTransformNow(true);
    }, 95);
  };

  const stepGpuZoom = (now: number): void => {
    zoomAnimRaf = null;
    const s = zoomSession;
    if (!s || !currentSvgEl) {
      return;
    }

    const dt = Math.max(1, Math.min(48, now - s.lastFrameTime));
    s.lastFrameTime = now;

    // Tight critically-damped interpolation (24ms time constant -> 94% in 67ms, zero mushy lag).
    const relDiff = Math.abs(s.targetZoom - s.curZoom) / Math.max(0.01, s.targetZoom);
    const nextZoom =
      prefersReducedMotion() || relDiff < 0.0015
        ? s.targetZoom
        : s.curZoom + (s.targetZoom - s.curZoom) * (1 - Math.exp(-dt / 24));

    const u = (s.anchorX - s.curSvgX) / s.curZoom;
    const v = (s.anchorY - s.curSvgY) / s.curZoom;
    const nextSvgX = clampAxisPos(
      s.anchorX - u * nextZoom,
      currentSvgW * nextZoom,
      s.geom.innerW,
      s.geom.originX,
    );
    const nextSvgY = clampAxisPos(
      s.anchorY - v * nextZoom,
      currentSvgH * nextZoom,
      s.geom.innerH,
      s.geom.originY,
    );

    s.curZoom = nextZoom;
    s.curSvgX = nextSvgX;
    s.curSvgY = nextSvgY;
    zoom = nextZoom;

    const relScale = s.curZoom / s.baseZoom;
    // Keep continuous wheel sweeps pure GPU (zero mid-sweep SVG raster hitches); rebase only
    // across extreme >3.2x single-gesture sweeps before the idle crisp-vector settle commit.
    if (relScale > 3.2 || relScale < 0.31) {
      currentSvgEl.style.transform = "";
      applyZoom();
      stage.scrollLeft = Math.max(0, Math.round(s.geom.originX - s.curSvgX));
      stage.scrollTop = Math.max(0, Math.round(s.geom.originY - s.curSvgY));
      const freshRect = currentSvgEl.getBoundingClientRect();
      s.baseZoom = s.curZoom;
      s.baseSvgX = freshRect.left;
      s.baseSvgY = freshRect.top;
      s.curSvgX = freshRect.left;
      s.curSvgY = freshRect.top;
    } else {
      const tx = s.curSvgX - s.baseSvgX;
      const ty = s.curSvgY - s.baseSvgY;
      currentSvgEl.style.transform = `translate3d(${tx.toFixed(2)}px, ${ty.toFixed(2)}px, 0) scale(${relScale.toFixed(5)})`;
    }

    if (Math.abs(s.targetZoom - s.curZoom) / Math.max(0.01, s.targetZoom) >= 0.0015) {
      zoomAnimRaf = requestAnimationFrame(stepGpuZoom);
    } else {
      scheduleZoomCommit();
    }
  };

  stage.addEventListener("selectstart", (e) => e.preventDefault());
  stage.addEventListener("dragstart", (e) => e.preventDefault());
  stage.addEventListener("mousedown", (e) => {
    if (e.button === 0 || e.button === 1) {
      e.preventDefault();
    }
  });
  // Commit any in-flight GPU wheel zoom/pan before clicks, node drags, or canvas pans read geometry.
  stage.addEventListener(
    "pointerdown",
    () => {
      if (zoomSession) {
        commitZoomTransformNow(true);
      }
      if (wheelPanSession) {
        commitWheelPanNow(true);
      }
    },
    true,
  );
  stage.addEventListener("pointerdown", (e) => {
    if (e.button !== 0 && e.button !== 1) return;
    if (!currentSvgEl) return;
    const hitNodeOrEdge = (e.target as HTMLElement).closest(".depgraph-node, .depgraph-edge-hit");
    // Middle-mouse always pans; left-mouse pans on empty canvas or anywhere on Modules tab.
    if (e.button === 0 && hitNodeOrEdge && activeTab === "procedures") return;
    closeContextMenu();
    e.preventDefault();
    dragging = true;
    didDrag = false;
    dragPointerId = e.pointerId;
    dragStartX = e.clientX;
    dragStartY = e.clientY;
    pendingDragClientX = e.clientX;
    pendingDragClientY = e.clientY;
    scrollStartX = stage.scrollLeft;
    scrollStartY = stage.scrollTop;
    panMaxScrollX = Math.max(0, stage.scrollWidth - stage.clientWidth);
    panMaxScrollY = Math.max(0, stage.scrollHeight - stage.clientHeight);
  });
  const computeClampedDragScroll = (): { x: number; y: number } => ({
    x: Math.max(0, Math.min(panMaxScrollX, scrollStartX - (pendingDragClientX - dragStartX))),
    y: Math.max(0, Math.min(panMaxScrollY, scrollStartY - (pendingDragClientY - dragStartY))),
  });
  const flushDragPan = (): void => {
    panRaf = null;
    if (!dragging || !didDrag || !currentSvgEl) return;
    const target = computeClampedDragScroll();
    const tx = scrollStartX - target.x;
    const ty = scrollStartY - target.y;
    currentSvgEl.style.transform = `translate3d(${tx.toFixed(1)}px, ${ty.toFixed(1)}px, 0)`;
  };
  stage.addEventListener("pointermove", (e) => {
    if (!dragging) return;
    pendingDragClientX = e.clientX;
    pendingDragClientY = e.clientY;
    if (!didDrag) {
      const dx = pendingDragClientX - dragStartX;
      const dy = pendingDragClientY - dragStartY;
      if (Math.hypot(dx, dy) <= 4) return;
      didDrag = true;
      stage.classList.add("depgraph-stage-panning");
      // Defer pointer capture until an actual drag begins so simple clicks on module nodes
      // or clickable edges are never retargeted away from the clicked SVG element.
      if (dragPointerId !== null) {
        try {
          stage.setPointerCapture(dragPointerId);
        } catch {
          // Ignore if pointer capture is unavailable.
        }
      }
    }
    if (panRaf === null) {
      panRaf = requestAnimationFrame(flushDragPan);
    }
  });
  const endDrag = (): void => {
    if (panRaf !== null) {
      cancelAnimationFrame(panRaf);
      panRaf = null;
    }
    if (dragPointerId !== null) {
      try {
        if (stage.hasPointerCapture(dragPointerId)) {
          stage.releasePointerCapture(dragPointerId);
        }
      } catch {
        // Ignore if pointer capture is unavailable.
      }
      dragPointerId = null;
    }
    if (dragging && didDrag) {
      const target = computeClampedDragScroll();
      if (currentSvgEl) {
        currentSvgEl.style.transform = "";
      }
      stage.scrollLeft = Math.round(target.x);
      stage.scrollTop = Math.round(target.y);
      suppressNextModuleClick = true;
      window.setTimeout(() => {
        suppressNextModuleClick = false;
      }, 0);
    }
    dragging = false;
    didDrag = false;
    stage.classList.remove("depgraph-stage-panning");
  };
  stage.addEventListener("pointerup", endDrag);
  stage.addEventListener("pointercancel", endDrag);
  // Clicking empty background never deselects the active node; double-clicking empty background fits the graph.
  stage.addEventListener("dblclick", (e) => {
    if ((e.target as HTMLElement).closest(".depgraph-node, .depgraph-edge-hit")) return;
    userManualZoom = false;
    fitToStage(1.15);
  });

  const syncZoomControlsDisabled = (empty: boolean): void => {
    zoomOutBtn.disabled = empty;
    zoomPctBtn.disabled = empty;
    zoomFitBtn.disabled = empty;
    zoomInBtn.disabled = empty;
  };

  /** Zooms smoothly anchored at the current stage viewport center (used by +/-/100%/Ctrl+=/Ctrl+-). */
  const zoomAroundCenter = (nextZoom: number): void => {
    if (!currentSvgEl) return;
    commitZoomTransformNow(true);
    commitWheelPanNow(true);
    const clamped = Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, nextZoom));
    if (clamped === zoom) return;
    const geom = measureStageGeom();
    const svgRect = currentSvgEl.getBoundingClientRect();
    const centerX = geom.originX + geom.innerW / 2;
    const centerY = geom.originY + geom.innerH / 2;
    const u = (centerX - svgRect.left) / zoom;
    const v = (centerY - svgRect.top) / zoom;
    const nextSvgX = clampAxisPos(
      centerX - u * clamped,
      currentSvgW * clamped,
      geom.innerW,
      geom.originX,
    );
    const nextSvgY = clampAxisPos(
      centerY - v * clamped,
      currentSvgH * clamped,
      geom.innerH,
      geom.originY,
    );
    zoom = clamped;
    userManualZoom = true;
    applyZoom();
    stage.scrollLeft = Math.max(0, Math.round(geom.originX - nextSvgX));
    stage.scrollTop = Math.max(0, Math.round(geom.originY - nextSvgY));
  };

  const fitToStage = (maxZoom = 1.15): void => {
    if (!currentSvgEl) return;
    cancelActiveZoomPan();
    const availW = Math.max(240, stage.clientWidth - 24);
    const availH = Math.max(180, stage.clientHeight - 24);
    zoom = Math.max(
      MIN_ZOOM,
      Math.min(maxZoom, Math.min(availW / currentSvgW, availH / currentSvgH)),
    );
    applyZoom();
    stage.scrollLeft = Math.max(0, Math.round((stage.scrollWidth - stage.clientWidth) / 2));
    stage.scrollTop = Math.max(0, Math.round((stage.scrollHeight - stage.clientHeight) / 2));
  };

  const scheduleWheelPanCommit = (): void => {
    clearWheelPanCommitTimer();
    wheelPanCommitTimer = window.setTimeout(() => {
      wheelPanCommitTimer = null;
      commitWheelPanNow(true);
    }, 95);
  };

  const stepGpuWheelPan = (now: number): void => {
    wheelPanRaf = null;
    const p = wheelPanSession;
    if (!p || !currentSvgEl) return;
    const dt = Math.max(1, Math.min(48, now - p.lastFrameTime));
    p.lastFrameTime = now;
    const dx = p.targetScrollX - p.curScrollX;
    const dy = p.targetScrollY - p.curScrollY;
    if (prefersReducedMotion() || Math.hypot(dx, dy) < 0.5) {
      p.curScrollX = p.targetScrollX;
      p.curScrollY = p.targetScrollY;
    } else {
      const alpha = 1 - Math.exp(-dt / 24);
      p.curScrollX += dx * alpha;
      p.curScrollY += dy * alpha;
    }
    const tx = p.startScrollX - p.curScrollX;
    const ty = p.startScrollY - p.curScrollY;
    currentSvgEl.style.transform = `translate3d(${tx.toFixed(1)}px, ${ty.toFixed(1)}px, 0)`;
    if (Math.hypot(p.targetScrollX - p.curScrollX, p.targetScrollY - p.curScrollY) >= 0.5) {
      wheelPanRaf = requestAnimationFrame(stepGpuWheelPan);
    } else {
      scheduleWheelPanCommit();
    }
  };

  // Default mouse wheel smoothly zooms anchored under the cursor using GPU-composited
  // transforms (zero SVG layout/re-rasterization per frame); Ctrl+Wheel and Shift+Wheel
  // pan smoothly on the GPU compositor too.
  stage.addEventListener(
    "wheel",
    (e) => {
      e.preventDefault();
      closeContextMenu();
      if (!currentSvgEl) return;
      if (e.ctrlKey || e.shiftKey) {
        if (zoomSession) {
          commitZoomTransformNow(true);
        }
        const panX = e.shiftKey && e.deltaX === 0 ? e.deltaY : e.deltaX;
        const panY = e.shiftKey && e.deltaX === 0 ? 0 : e.deltaY;
        if (!wheelPanSession) {
          const sx = stage.scrollLeft;
          const sy = stage.scrollTop;
          wheelPanSession = {
            startScrollX: sx,
            startScrollY: sy,
            maxScrollX: Math.max(0, stage.scrollWidth - stage.clientWidth),
            maxScrollY: Math.max(0, stage.scrollHeight - stage.clientHeight),
            curScrollX: sx,
            curScrollY: sy,
            targetScrollX: sx,
            targetScrollY: sy,
            lastFrameTime: performance.now(),
          };
        }
        const nextX = Math.max(
          0,
          Math.min(wheelPanSession.maxScrollX, wheelPanSession.targetScrollX + panX),
        );
        const nextY = Math.max(
          0,
          Math.min(wheelPanSession.maxScrollY, wheelPanSession.targetScrollY + panY),
        );
        wheelPanSession.targetScrollX = nextX;
        wheelPanSession.targetScrollY = nextY;
        clearWheelPanCommitTimer();
        if (wheelPanRaf === null) {
          wheelPanSession.lastFrameTime = performance.now();
          wheelPanRaf = requestAnimationFrame(stepGpuWheelPan);
        }
        return;
      }
      if (wheelPanSession) {
        commitWheelPanNow(true);
      }
      const clampedDelta = Math.max(-180, Math.min(180, e.deltaY));
      const factor = Math.exp(-clampedDelta * 0.00145);
      if (!zoomSession) {
        const geom = measureStageGeom();
        const svgRect = currentSvgEl.getBoundingClientRect();
        zoomSession = {
          geom,
          baseZoom: zoom,
          baseSvgX: svgRect.left,
          baseSvgY: svgRect.top,
          curZoom: zoom,
          curSvgX: svgRect.left,
          curSvgY: svgRect.top,
          targetZoom: zoom,
          anchorX: e.clientX,
          anchorY: e.clientY,
          lastFrameTime: performance.now(),
        };
      }
      const nextTarget = Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, zoomSession.targetZoom * factor));
      zoomSession.anchorX = e.clientX;
      zoomSession.anchorY = e.clientY;
      if (nextTarget === zoomSession.targetZoom) {
        scheduleZoomCommit();
        return;
      }
      zoomSession.targetZoom = nextTarget;
      userManualZoom = true;
      updateZoomPctLabel(nextTarget);
      clearZoomCommitTimer();
      if (zoomAnimRaf === null) {
        zoomSession.lastFrameTime = performance.now();
        zoomAnimRaf = requestAnimationFrame(stepGpuZoom);
      }
    },
    { passive: false },
  );

  // ---- Stationary Footer ----
  const foot = document.createElement("div");
  foot.className = "modal-buttons depgraph-foot";

  const focusInfo = document.createElement("span");
  focusInfo.id = "depgraph-focus-info";
  focusInfo.className = "depgraph-focus-info";

  const navGroup = document.createElement("div");
  navGroup.className = "depgraph-nav-group";

  const backBtn = document.createElement("button");
  backBtn.type = "button";
  backBtn.id = "depgraph-back";
  backBtn.className = "modal-button depgraph-back-btn";
  backBtn.disabled = true;
  const backIcon = document.createElement("span");
  backIcon.className = "codicon codicon-arrow-left";
  backIcon.setAttribute("aria-hidden", "true");
  const backLabel = document.createElement("span");
  backLabel.className = "depgraph-nav-label";
  backLabel.hidden = true;
  backBtn.append(backIcon, backLabel);

  const forwardBtn = document.createElement("button");
  forwardBtn.type = "button";
  forwardBtn.id = "depgraph-forward";
  forwardBtn.className = "modal-button depgraph-back-btn";
  forwardBtn.disabled = true;
  const forwardLabel = document.createElement("span");
  forwardLabel.className = "depgraph-nav-label";
  forwardLabel.hidden = true;
  const forwardIcon = document.createElement("span");
  forwardIcon.className = "codicon codicon-arrow-right";
  forwardIcon.setAttribute("aria-hidden", "true");
  forwardBtn.append(forwardLabel, forwardIcon);

  navGroup.append(backBtn, forwardBtn);

  const doneBtn = document.createElement("button");
  doneBtn.type = "button";
  doneBtn.className = "modal-button primary";
  doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");
  doneBtn.addEventListener("click", () => dismiss());
  foot.append(focusInfo, navGroup, doneBtn);

  const scrollNodeIntoView = (selectorAttr: string, attrVal: string): void => {
    if (!currentSvgEl) return;
    const el = [...currentSvgEl.querySelectorAll<SVGGElement>("g.depgraph-node")].find(
      (n) => n.getAttribute(selectorAttr) === attrVal,
    );
    if (!el) return;
    const m = /translate\(([\d.-]+),\s*([\d.-]+)\)/.exec(el.getAttribute("transform") ?? "");
    if (!m) return;
    const nx = Number(m[1]) * zoom;
    const ny = Number(m[2]) * zoom;
    if (stage.scrollWidth > stage.clientWidth + 4) {
      stage.scrollLeft = Math.max(0, nx - stage.clientWidth / 2);
    }
    if (stage.scrollHeight > stage.clientHeight + 4) {
      stage.scrollTop = Math.max(0, ny - stage.clientHeight / 2);
    }
  };

  const captureCurrentHistoryEntry = (): HistoryEntry => {
    if (activeTab === "modules") {
      return {
        tab: "modules",
        module: focusedNode?.module ?? null,
      };
    }
    return {
      tab: "procedures",
      procId: procFocused?.id ?? null,
      moduleFilter: procModuleFilter,
      autoScoped: procAutoScoped,
      edgePairFilter: procEdgePairFilter ? { ...procEdgePairFilter } : null,
      cycleModulesFilter: procCycleModulesFilter ? [...procCycleModulesFilter] : null,
    };
  };

  const sameHistoryEntry = (a: HistoryEntry | undefined, b: HistoryEntry): boolean => {
    if (!a || a.tab !== b.tab) return false;
    if (a.tab === "modules" && b.tab === "modules") {
      return a.module === b.module;
    }
    if (a.tab === "procedures" && b.tab === "procedures") {
      return (
        a.procId === b.procId &&
        a.moduleFilter === b.moduleFilter &&
        a.edgePairFilter?.fromModule === b.edgePairFilter?.fromModule &&
        a.edgePairFilter?.toModule === b.edgePairFilter?.toModule &&
        (a.cycleModulesFilter?.join("\0") ?? "") === (b.cycleModulesFilter?.join("\0") ?? "")
      );
    }
    return false;
  };

  const isHistoryEntryValid = (entry: HistoryEntry): boolean => {
    if (entry.tab === "modules") {
      return entry.module === null || findGraphNode(entry.module) !== null;
    }
    if (entry.procId !== null && !procGraph.nodeById.has(entry.procId)) {
      return false;
    }
    if (
      entry.moduleFilter !== null &&
      !procGraph.modules.some((m) => m.toLowerCase() === entry.moduleFilter!.toLowerCase())
    ) {
      return false;
    }
    return true;
  };

  const pruneHistoryStack = (stack: HistoryEntry[]): void => {
    for (let i = stack.length - 1; i >= 0; i--) {
      if (!isHistoryEntryValid(stack[i]!)) {
        stack.splice(i, 1);
      }
    }
  };

  const isBlankOverviewEntry = (entry: HistoryEntry): boolean =>
    entry.tab === "modules"
      ? entry.module === null
      : entry.procId === null &&
        entry.moduleFilter === null &&
        entry.edgePairFilter === null &&
        entry.cycleModulesFilter === null;

  const pushCurrentHistory = (isTabSwitch = false): void => {
    const entry = captureCurrentHistoryEntry();
    // Skip transient auto-scoped Procedures landings and mid-trail blank overviews so Back
    // never creates duplicate same-name or empty steps between real visited targets.
    if (!isTabSwitch && backHistory.length > 0) {
      if (entry.tab === "procedures" && entry.procId === null && entry.autoScoped) {
        return;
      }
      if (isBlankOverviewEntry(entry)) {
        return;
      }
    }
    if (sameHistoryEntry(backHistory[backHistory.length - 1], entry)) {
      return;
    }
    backHistory.push(entry);
    forwardHistory.length = 0;
    if (backHistory.length > 40) {
      backHistory.shift();
    }
  };

  const syncHeaderDensity = (): void => {
    const cardW = card.clientWidth;
    const isMod = activeTab === "modules";
    legend.hidden = isMod || (cardW > 0 && cardW < 1040);
    summary.hidden = cardW > 0 && cardW < 640;
  };

  const syncTabChrome = (): void => {
    const isMod = activeTab === "modules";
    modulesTabLabel.textContent = uiT("ui.vbide.depgraph.tabModules", {
      count: String(graph.nodes.length),
    });
    proceduresTabLabel.textContent = uiT("ui.vbide.depgraph.tabProcedures", {
      count: String(procGraph.nodes.length),
    });
    modulesTabBtn.setAttribute("aria-selected", String(isMod));
    modulesTabBtn.classList.toggle("active", isMod);
    modulesTabBtn.tabIndex = isMod ? 0 : -1;
    proceduresTabBtn.setAttribute("aria-selected", String(!isMod));
    proceduresTabBtn.classList.toggle("active", !isMod);
    proceduresTabBtn.tabIndex = !isMod ? 0 : -1;

    syncHeaderDensity();
    scopeGroup.hidden = false;
    layoutBtn.hidden = !isMod;

    procModuleSelect.hidden = isMod;
    procColorLabel.hidden = isMod;
    resetLayoutBtn.hidden = isMod;

    filterInput.placeholder = uiT(
      isMod ? "ui.vbide.depgraph.filterPlaceholder" : "ui.vbide.depgraph.procFilterPlaceholder",
    );
    filterInput.value = isMod ? modFilterText : procFilterText;
    cyclesBox.checked = isMod ? modCyclesOnly : procCyclesOnly;
    isoBox.checked = isMod ? modHideIsolated : procHideIsolated;
    procColorBox.checked = procColorByModule ?? procEffectiveColorByModule;
    resetLayoutBtn.disabled = procCustomPositions.size === 0;
    populateModuleSelect(procModuleFilter);

    // Context chip (only on Procedures tab when an interplay drill-down or large auto-scope is active).
    if (!isMod && procEdgePairFilter) {
      contextChipText.textContent = uiT("ui.vbide.depgraph.chipEdgeCalls", {
        from: procEdgePairFilter.fromModule,
        to: procEdgePairFilter.toModule,
      });
      contextChipClear.title = uiT("ui.vbide.depgraph.chipClear");
      contextChipClear.setAttribute("aria-label", uiT("ui.vbide.depgraph.chipClear"));
      contextChip.hidden = false;
    } else if (!isMod && procCycleModulesFilter && procCycleModulesFilter.length > 0) {
      contextChipText.textContent = uiT("ui.vbide.depgraph.chipCycleTrace", {
        modules: procCycleModulesFilter.join(", "),
      });
      contextChipClear.title = uiT("ui.vbide.depgraph.chipClear");
      contextChipClear.setAttribute("aria-label", uiT("ui.vbide.depgraph.chipClear"));
      contextChip.hidden = false;
    } else if (!isMod && procAutoScoped && procModuleFilter) {
      contextChipText.textContent = uiT("ui.vbide.depgraph.chipAutoScoped", {
        module: procModuleFilter,
        total: String(procGraph.nodes.length),
      });
      contextChipClear.title = uiT("ui.vbide.depgraph.chipShowAll");
      contextChipClear.setAttribute("aria-label", uiT("ui.vbide.depgraph.chipShowAll"));
      contextChip.hidden = false;
    } else {
      contextChip.hidden = true;
    }
  };

  contextChipClear.addEventListener("click", () => {
    pushCurrentHistory();
    procEdgePairFilter = null;
    procCycleModulesFilter = null;
    if (procAutoScoped) {
      procModuleFilter = null;
      procAutoScoped = false;
    }
    procCustomPositions.clear();
    userManualZoom = false;
    rerender(true);
  });

  const switchTab = (
    nextTab: DepGraphTab,
    opts?: { recordHistory?: boolean; preserveAutoScope?: boolean },
  ): void => {
    if (activeTab === nextTab) return;
    clearRecenterTimer();
    closeSearchMenu();
    if (opts?.recordHistory !== false) {
      pushCurrentHistory(true);
    }
    activeTab = nextTab;
    if (nextTab === "procedures" && !opts?.preserveAutoScope) {
      maybeApplyLargeProcAutoScope();
    }
    userManualZoom = false;
    rerender(true);
  };

  modulesTabBtn.addEventListener("click", () => switchTab("modules"));
  proceduresTabBtn.addEventListener("click", () => switchTab("procedures"));
  tabList.addEventListener("keydown", (event) => {
    if (event.key === "ArrowRight" || event.key === "ArrowLeft") {
      event.preventDefault();
      const targetTab: DepGraphTab = activeTab === "modules" ? "procedures" : "modules";
      switchTab(targetTab);
      (targetTab === "modules" ? modulesTabBtn : proceduresTabBtn).focus();
    }
  });

  // ---- Interplay Helpers (Modules <-> Procedures) ----
  const drillToModuleProcedures = (moduleName: string): void => {
    clearRecenterTimer();
    closeSearchMenu();
    pushCurrentHistory(true);
    activeTab = "procedures";
    procModuleFilter = moduleName;
    procEdgePairFilter = null;
    procCycleModulesFilter = null;
    procAutoScoped = false;
    procCyclesOnly = false;
    procScope = "all";
    procFocused = null;
    procFilterText = "";
    procCustomPositions.clear();
    userManualZoom = false;
    rerender(true);
  };

  const drillToEdgeCalls = (fromModule: string, toModule: string): void => {
    clearRecenterTimer();
    closeSearchMenu();
    pushCurrentHistory(true);
    activeTab = "procedures";
    procModuleFilter = null;
    procEdgePairFilter = { fromModule, toModule };
    procCycleModulesFilter = null;
    procAutoScoped = false;
    procCyclesOnly = false;
    procScope = "all";
    procFocused = null;
    procFilterText = "";
    procCustomPositions.clear();
    userManualZoom = false;
    rerender(true);
  };

  const drillToCycleProcedures = (sccModules: readonly string[]): void => {
    clearRecenterTimer();
    closeSearchMenu();
    pushCurrentHistory(true);
    activeTab = "procedures";
    procModuleFilter = null;
    procEdgePairFilter = null;
    procCycleModulesFilter = [...sccModules];
    procAutoScoped = false;
    procCyclesOnly = false;
    procScope = "all";
    procFocused = null;
    procFilterText = "";
    procCustomPositions.clear();
    userManualZoom = false;
    rerender(true);
  };

  const zoomOutToModule = (moduleName: string): void => {
    const modNode = findGraphNode(moduleName);
    if (!modNode) return;
    clearRecenterTimer();
    closeSearchMenu();
    pushCurrentHistory(true);
    activeTab = "modules";
    modFilterText = "";
    if (modCyclesOnly && !modNode.inCycle) modCyclesOnly = false;
    focusedNode = modNode;
    scope = "1-hop";
    if (layoutMode === "circular") {
      layoutMode = "layered";
      updateLayoutBtn();
    }
    userManualZoom = false;
    rerender(true);
    requestAnimationFrame(() => scrollNodeIntoView("data-module", modNode.module));
  };

  const jumpToModule = (
    target: ModuleDependencyNode,
    opts?: { nextScope?: NeighborhoodScope; recordHistory?: boolean; autoFit?: boolean },
  ): void => {
    clearRecenterTimer();
    if (
      opts?.recordHistory !== false &&
      (activeTab !== "modules" || focusedNode?.module !== target.module)
    ) {
      pushCurrentHistory(activeTab !== "modules");
    }
    activeTab = "modules";
    if (modFilterText.trim().length > 0) {
      modFilterText = "";
      filterInput.value = "";
    }
    closeSearchMenu();
    if (modCyclesOnly && !target.inCycle) {
      modCyclesOnly = false;
    }
    focusedNode = target;
    if (opts?.nextScope !== undefined) {
      scope = opts.nextScope;
      if (scope === "1-hop" && layoutMode === "circular") {
        layoutMode = "layered";
        updateLayoutBtn();
      }
    }
    const shouldFit = opts?.autoFit ?? (scope !== "all" || !userManualZoom);
    if (shouldFit) {
      userManualZoom = false;
    }
    rerender(shouldFit);
    requestAnimationFrame(() => scrollNodeIntoView("data-module", target.module));
  };

  const jumpToProcedure = (
    target: ProcedureGraphNode,
    opts?: { nextScope?: ProcedureScope; recordHistory?: boolean; autoFit?: boolean },
  ): void => {
    clearRecenterTimer();
    if (
      opts?.recordHistory !== false &&
      (activeTab !== "procedures" || procFocused?.id !== target.id)
    ) {
      pushCurrentHistory(activeTab !== "procedures");
    }
    activeTab = "procedures";
    procFilterText = "";
    filterInput.value = "";
    closeSearchMenu();
    procEdgePairFilter = null;
    procCycleModulesFilter = null;
    if (procCyclesOnly && !target.inCycle) {
      procCyclesOnly = false;
    }
    if (procModuleFilter && target.module.toLowerCase() !== procModuleFilter.toLowerCase()) {
      procModuleFilter = null;
      procAutoScoped = false;
    }
    if (target.isIsolated && procHideIsolated) {
      procHideIsolated = false;
    }
    procFocused = target;
    if (opts?.nextScope !== undefined) {
      procScope = opts.nextScope;
    } else if (
      isLargeProcedureGraph(procGraph) &&
      (!procModuleFilter || procAutoScoped) &&
      procScope === "all"
    ) {
      procModuleFilter = null;
      procAutoScoped = false;
      procScope = "1-hop";
    }
    if (procScope !== "all" && (procAutoScoped || procScope === "2-hop" || procScope === "chain")) {
      procModuleFilter = null;
      procAutoScoped = false;
    }
    procCustomPositions.clear();
    const shouldFit = opts?.autoFit ?? (procScope !== "all" || !userManualZoom);
    if (shouldFit) userManualZoom = false;
    rerender(shouldFit);
    const targetDomKey = domProcKey(target.id);
    requestAnimationFrame(() => scrollNodeIntoView("data-proc-id", targetDomKey));
  };

  const applyHistoryEntry = (entry: HistoryEntry): void => {
    clearRecenterTimer();
    closeSearchMenu();
    closeContextMenu();
    const prevTab = activeTab;
    if (entry.tab === "modules") {
      const nextNode = entry.module ? findGraphNode(entry.module) : null;
      const filterCleared = modFilterText.trim().length > 0;
      const cyclesChanged = Boolean(nextNode && modCyclesOnly && !nextNode.inCycle);
      const isoChanged = Boolean(nextNode?.isIsolated && modHideIsolated);
      activeTab = "modules";
      focusedNode = nextNode;
      if (filterCleared) {
        modFilterText = "";
        filterInput.value = "";
      }
      if (cyclesChanged) modCyclesOnly = false;
      if (isoChanged) modHideIsolated = false;

      const canUpdateInPlace =
        prevTab === "modules" &&
        scope === "all" &&
        !filterCleared &&
        !cyclesChanged &&
        !isoChanged &&
        currentSvgEl !== null;
      if (canUpdateInPlace) {
        applyModuleFocusState();
      } else {
        userManualZoom = false;
        rerender(true);
      }
      const scrollMod = focusedNode?.module ?? null;
      if (scrollMod) {
        requestAnimationFrame(() => scrollNodeIntoView("data-module", scrollMod));
      }
    } else {
      const nextProc = entry.procId ? (procGraph.nodeById.get(entry.procId) ?? null) : null;
      const nextModFilter =
        nextProc &&
        (procScope === "2-hop" ||
          procScope === "chain" ||
          (procScope === "1-hop" && entry.autoScoped))
          ? null
          : entry.moduleFilter;
      const nextAutoScoped = nextModFilter ? entry.autoScoped : false;
      const sliceChanged =
        procModuleFilter !== nextModFilter ||
        procEdgePairFilter?.fromModule !== entry.edgePairFilter?.fromModule ||
        procEdgePairFilter?.toModule !== entry.edgePairFilter?.toModule ||
        (procCycleModulesFilter?.join("\0") ?? "") !== (entry.cycleModulesFilter?.join("\0") ?? "");
      const filterCleared = procFilterText.trim().length > 0;
      const cyclesChanged = Boolean(nextProc && procCyclesOnly && !nextProc.inCycle);
      const isoChanged = Boolean(nextProc?.isIsolated && procHideIsolated);

      activeTab = "procedures";
      procFocused = nextProc;
      procModuleFilter = nextModFilter;
      procEdgePairFilter = entry.edgePairFilter ? { ...entry.edgePairFilter } : null;
      procCycleModulesFilter = entry.cycleModulesFilter ? [...entry.cycleModulesFilter] : null;
      procAutoScoped = nextAutoScoped;
      if (filterCleared) {
        procFilterText = "";
        filterInput.value = "";
      }
      if (cyclesChanged) procCyclesOnly = false;
      if (isoChanged) procHideIsolated = false;

      const canUpdateInPlace =
        prevTab === "procedures" &&
        procScope === "all" &&
        !sliceChanged &&
        !filterCleared &&
        !cyclesChanged &&
        !isoChanged &&
        currentBuiltProcSvg !== null;
      if (canUpdateInPlace) {
        applyProcedureFocusState();
      } else {
        procCustomPositions.clear();
        userManualZoom = false;
        rerender(true);
      }
      const scrollProcKey = procFocused ? domProcKey(procFocused.id) : null;
      if (scrollProcKey) {
        requestAnimationFrame(() => scrollNodeIntoView("data-proc-id", scrollProcKey));
      }
    }
  };

  const navigateBack = (): void => {
    const cur = captureCurrentHistoryEntry();
    let prev: HistoryEntry | undefined;
    while (backHistory.length > 0) {
      const candidate = backHistory.pop()!;
      if (isHistoryEntryValid(candidate) && !sameHistoryEntry(candidate, cur)) {
        prev = candidate;
        break;
      }
    }
    if (!prev) {
      syncFooter();
      return;
    }
    if (!sameHistoryEntry(forwardHistory[forwardHistory.length - 1], cur)) {
      forwardHistory.push(cur);
      if (forwardHistory.length > 40) forwardHistory.shift();
    }
    applyHistoryEntry(prev);
  };

  const navigateForward = (): void => {
    const cur = captureCurrentHistoryEntry();
    let next: HistoryEntry | undefined;
    while (forwardHistory.length > 0) {
      const candidate = forwardHistory.pop()!;
      if (isHistoryEntryValid(candidate) && !sameHistoryEntry(candidate, cur)) {
        next = candidate;
        break;
      }
    }
    if (!next) {
      syncFooter();
      return;
    }
    if (!sameHistoryEntry(backHistory[backHistory.length - 1], cur)) {
      backHistory.push(cur);
      if (backHistory.length > 40) backHistory.shift();
    }
    applyHistoryEntry(next);
  };

  // Support mouse side Back/Forward buttons (XButton1 = button 3, XButton2 = button 4)
  // across both Modules and Procedures views while preventing WebView2 browser history nav.
  const onMouseBackForwardDown = (e: MouseEvent): void => {
    if (e.button === 3 || e.button === 4) {
      e.preventDefault();
      e.stopPropagation();
    }
  };
  const onMouseBackForwardUp = (e: MouseEvent): void => {
    if (e.button === 3) {
      e.preventDefault();
      e.stopPropagation();
      navigateBack();
    } else if (e.button === 4) {
      e.preventDefault();
      e.stopPropagation();
      navigateForward();
    }
  };
  const onMouseBackForwardAux = (e: MouseEvent): void => {
    if (e.button === 3 || e.button === 4) {
      e.preventDefault();
      e.stopPropagation();
    }
  };
  window.addEventListener("mousedown", onMouseBackForwardDown, true);
  window.addEventListener("mouseup", onMouseBackForwardUp, true);
  window.addEventListener("auxclick", onMouseBackForwardAux, true);
  detachMouseNav = () => {
    window.removeEventListener("mousedown", onMouseBackForwardDown, true);
    window.removeEventListener("mouseup", onMouseBackForwardUp, true);
    window.removeEventListener("auxclick", onMouseBackForwardAux, true);
  };

  backBtn.addEventListener("click", () => navigateBack());
  forwardBtn.addEventListener("click", () => navigateForward());

  const historyEntryLabels = (entry: HistoryEntry): { label: string; fullLabel: string } => {
    if (entry.tab === "modules") {
      const label = entry.module ?? uiT("ui.vbide.depgraph.tabModulesShort");
      return { label, fullLabel: label };
    }
    if (entry.procId) {
      const node = procGraph.nodeById.get(entry.procId);
      if (node) {
        return { label: node.name, fullLabel: `${node.module}.${node.name}` };
      }
    }
    const fallback = entry.edgePairFilter
      ? `${entry.edgePairFilter.fromModule} -> ${entry.edgePairFilter.toModule}`
      : entry.cycleModulesFilter && entry.cycleModulesFilter.length > 0
        ? entry.cycleModulesFilter.join(", ")
        : (entry.moduleFilter ?? uiT("ui.vbide.depgraph.tabProceduresShort"));
    return { label: fallback, fullLabel: fallback };
  };

  const formatHistoryTipTarget = (entry: HistoryEntry): string => {
    const { fullLabel } = historyEntryLabels(entry);
    if (entry.tab === activeTab) return fullLabel;
    const tabTag = uiT(
      entry.tab === "modules"
        ? "ui.vbide.depgraph.tabModulesShort"
        : "ui.vbide.depgraph.tabProceduresShort",
    );
    return fullLabel === tabTag ? fullLabel : `${fullLabel} (${tabTag})`;
  };

  const syncFooter = (): void => {
    syncTabChrome();
    syncScopeButtons();
    const curEntry = captureCurrentHistoryEntry();
    while (
      backHistory.length > 0 &&
      sameHistoryEntry(backHistory[backHistory.length - 1], curEntry)
    ) {
      backHistory.pop();
    }
    while (
      forwardHistory.length > 0 &&
      sameHistoryEntry(forwardHistory[forwardHistory.length - 1], curEntry)
    ) {
      forwardHistory.pop();
    }
    const prev = backHistory[backHistory.length - 1];
    if (prev) {
      const tip = uiT("ui.vbide.depgraph.back", { module: formatHistoryTipTarget(prev) });
      backBtn.disabled = false;
      backBtn.title = tip;
      backBtn.setAttribute("aria-label", tip);
      backLabel.textContent = historyEntryLabels(prev).label;
      backLabel.hidden = false;
    } else {
      backBtn.disabled = true;
      backBtn.removeAttribute("title");
      backBtn.setAttribute("aria-label", uiT("ui.vbide.monaco.back"));
      backLabel.textContent = "";
      backLabel.hidden = true;
    }
    const next = forwardHistory[forwardHistory.length - 1];
    if (next) {
      const tip = uiT("ui.vbide.depgraph.forward", { module: formatHistoryTipTarget(next) });
      forwardBtn.disabled = false;
      forwardBtn.title = tip;
      forwardBtn.setAttribute("aria-label", tip);
      forwardLabel.textContent = historyEntryLabels(next).label;
      forwardLabel.hidden = false;
    } else {
      forwardBtn.disabled = true;
      forwardBtn.removeAttribute("title");
      forwardBtn.setAttribute(
        "aria-label",
        uiT("ui.vbide.depgraph.forward", { module: "" }).trim(),
      );
      forwardLabel.textContent = "";
      forwardLabel.hidden = true;
    }

    if (activeTab === "modules") {
      if (focusedNode) {
        focusInfo.textContent = uiT("ui.vbide.depgraph.nodeTooltip", {
          module: focusedNode.module,
          procs: String(focusedNode.procedureCount),
          incoming: String(focusedNode.inDegree),
          outgoing: String(focusedNode.outDegree),
        });
      } else {
        focusInfo.textContent = uiT("ui.vbide.depgraph.idleHint");
      }
    } else {
      if (procFocused) {
        const flow = computeProcedureFlow(procGraph, procFocused.id, procScopeMaxHops(procScope));
        focusInfo.textContent = uiT("ui.vbide.depgraph.procFocusSummary", {
          module: procFocused.module,
          procedure: procFocused.name,
          callers: String(flow.callers.size),
          callees: String(flow.callees.size),
        });
      } else {
        focusInfo.textContent = uiT("ui.vbide.depgraph.procIdleHint");
      }
    }
  };

  // ---- Quick-jump Search Dropdown (modules on Modules tab, procedures on Procedures tab) ----
  let searchModMatches: ModuleDependencyNode[] = [];
  let searchProcMatches: ProcedureGraphNode[] = [];
  let searchActiveIdx = 0;

  const closeSearchMenu = (): void => {
    searchModMatches = [];
    searchProcMatches = [];
    searchActiveIdx = 0;
    searchMenu.hidden = true;
    searchMenu.replaceChildren();
  };

  const renderSearchMenu = (): void => {
    const q = filterInput.value.trim();
    if (!q || document.activeElement !== filterInput) {
      closeSearchMenu();
      return;
    }
    if (activeTab === "modules") {
      searchProcMatches = [];
      searchModMatches = rankModuleSearchMatches(graph.nodes, q, 12);
      if (searchModMatches.length === 0) {
        closeSearchMenu();
        return;
      }
      if (searchActiveIdx >= searchModMatches.length) searchActiveIdx = 0;
      const frag = document.createDocumentFragment();
      let activeRow: HTMLButtonElement | null = null;
      searchModMatches.forEach((node, idx) => {
        const row = document.createElement("button");
        row.type = "button";
        row.className =
          idx === searchActiveIdx ? "depgraph-search-item active" : "depgraph-search-item";
        row.setAttribute("role", "option");
        row.setAttribute("aria-selected", String(idx === searchActiveIdx));
        row.dataset.module = node.module;
        if (idx === searchActiveIdx) activeRow = row;

        const nameEl = document.createElement("span");
        nameEl.className = "depgraph-search-name";
        nameEl.textContent = node.module;

        const metaEl = document.createElement("span");
        metaEl.className = node.inCycle
          ? "depgraph-search-meta depgraph-search-meta-cycle"
          : "depgraph-search-meta";
        metaEl.textContent = uiT("ui.vbide.depgraph.searchMeta", {
          incoming: String(node.inDegree),
          outgoing: String(node.outDegree),
        });

        row.append(nameEl, metaEl);
        row.addEventListener("mousedown", (e) => e.preventDefault());
        row.addEventListener("click", () => jumpToModule(node));
        frag.appendChild(row);
      });
      searchMenu.replaceChildren(frag);
      searchMenu.hidden = false;
      (activeRow as HTMLButtonElement | null)?.scrollIntoView?.({ block: "nearest" });
    } else {
      searchModMatches = [];
      searchProcMatches = rankProcedureSearchMatches(procGraph.nodes, q, 14);
      if (searchProcMatches.length === 0) {
        closeSearchMenu();
        return;
      }
      if (searchActiveIdx >= searchProcMatches.length) searchActiveIdx = 0;
      const frag = document.createDocumentFragment();
      let activeRow: HTMLButtonElement | null = null;
      searchProcMatches.forEach((node, idx) => {
        const row = document.createElement("button");
        row.type = "button";
        row.className =
          idx === searchActiveIdx ? "depgraph-search-item active" : "depgraph-search-item";
        row.setAttribute("role", "option");
        row.setAttribute("aria-selected", String(idx === searchActiveIdx));
        row.dataset.procId = domProcKey(node.id);
        if (idx === searchActiveIdx) activeRow = row;

        const nameEl = document.createElement("span");
        nameEl.className = "depgraph-search-name";
        nameEl.textContent = `${node.name} [${node.module}]`;

        const metaEl = document.createElement("span");
        metaEl.className = node.inCycle
          ? "depgraph-search-meta depgraph-search-meta-cycle"
          : "depgraph-search-meta";
        metaEl.textContent = uiT("ui.vbide.depgraph.searchMeta", {
          incoming: String(node.inDegree),
          outgoing: String(node.outDegree),
        });

        row.append(nameEl, metaEl);
        row.addEventListener("mousedown", (e) => e.preventDefault());
        row.addEventListener("click", () => jumpToProcedure(node));
        frag.appendChild(row);
      });
      searchMenu.replaceChildren(frag);
      searchMenu.hidden = false;
      (activeRow as HTMLButtonElement | null)?.scrollIntoView?.({ block: "nearest" });
    }
  };

  /** In-place module focus/dimming update so native dblclick always fires cleanly. */
  const applyModuleFocusState = (): void => {
    syncFooter();
    if (!currentSvgEl || activeTab !== "modules") return;

    const focusedMod = focusedNode?.module ?? null;
    const neighborSet = new Set<string>();
    const edgeGroup = currentSvgEl.querySelector<SVGGElement>('g[data-layer="edges"]');
    const edgeEls = [...currentSvgEl.querySelectorAll<SVGPathElement>("path.depgraph-edge")];
    const nodeEls = [...currentSvgEl.querySelectorAll<SVGGElement>("g.depgraph-node")];

    if (focusedMod) {
      neighborSet.add(focusedMod);
      for (const edgeEl of edgeEls) {
        const from = edgeEl.getAttribute("data-from") ?? "";
        const to = edgeEl.getAttribute("data-to") ?? "";
        if (from === focusedMod) neighborSet.add(to);
        if (to === focusedMod) neighborSet.add(from);
      }
    }
    const hasFocus = focusedMod !== null;
    const liftFocused: SVGPathElement[] = [];

    for (const edgeEl of edgeEls) {
      const from = edgeEl.getAttribute("data-from") ?? "";
      const to = edgeEl.getAttribute("data-to") ?? "";
      const inCycle = edgeEl.getAttribute("data-cycle") === "1";
      const isDirect = hasFocus && (from === focusedMod || to === focusedMod);
      const isRelevant = !hasFocus || isDirect || scope === "2-hop";
      const isFocusedEdge = isDirect;
      edgeEl.classList.toggle("depgraph-edge-focused", isFocusedEdge);
      edgeEl.classList.toggle("depgraph-dimmed", hasFocus && !isRelevant);
      edgeEl.setAttribute(
        "marker-end",
        inCycle
          ? "url(#dg-arrow-cycle)"
          : isFocusedEdge || edgeEl.classList.contains("depgraph-edge-hover")
            ? "url(#dg-arrow-focused)"
            : "url(#dg-arrow)",
      );
      if (isFocusedEdge) liftFocused.push(edgeEl);
    }
    if (edgeGroup) {
      for (const edgeEl of liftFocused) edgeGroup.appendChild(edgeEl);
    }

    for (const nodeEl of nodeEls) {
      const mod = nodeEl.getAttribute("data-module") ?? "";
      const isFocused = focusedMod === mod;
      const isDimmed = hasFocus && scope === "all" && !neighborSet.has(mod);
      nodeEl.classList.toggle("depgraph-node-focused", isFocused);
      nodeEl.classList.toggle("depgraph-dimmed", isDimmed);
    }
  };

  /** In-place transitive/hop upstream+downstream highlighting on the Procedures SVG. */
  const applyProcedureFocusState = (): void => {
    syncFooter();
    if (!currentBuiltProcSvg || activeTab !== "procedures") return;
    const flow = procFocused
      ? computeProcedureFlow(procGraph, procFocused.id, procScopeMaxHops(procScope))
      : null;
    currentBuiltProcSvg.applyFlowHighlight(flow);
  };

  const stageAspect = (): number => {
    const w = stage.clientWidth;
    const h = stage.clientHeight;
    return w > 200 && h > 160 ? Math.max(1.2, Math.min(2.4, w / h)) : 1.85;
  };

  const rerenderModules = (autoFit: boolean): void => {
    currentBuiltProcSvg = null;
    const built = buildGraphSvg(
      graph,
      {
        filter: modFilterText,
        cyclesOnly: modCyclesOnly,
        hideIsolated: modHideIsolated,
        scope,
        layout: layoutMode,
        focusedModule: focusedNode?.module ?? null,
        preferredAspect: stageAspect(),
      },
      {
        onFocusModule: (node, detail) => {
          if (suppressNextModuleClick) return;
          if (detail >= 2) {
            clearRecenterTimer();
            return;
          }
          if (scope === "all") {
            if (focusedNode?.module === node.module) {
              pushCurrentHistory();
              focusedNode = null;
            } else {
              pushCurrentHistory();
              focusedNode = node;
            }
            applyModuleFocusState();
            return;
          }
          if (focusedNode?.module === node.module) return;
          pushCurrentHistory();
          focusedNode = node;
          applyModuleFocusState();
          clearRecenterTimer();
          recenterTimer = window.setTimeout(() => {
            recenterTimer = null;
            if (activeTab === "modules" && focusedNode?.module === node.module && scope !== "all") {
              if (scope === "1-hop" && layoutMode === "circular") {
                layoutMode = "layered";
                updateLayoutBtn();
              }
              userManualZoom = false;
              rerender(true);
            }
          }, 220);
        },
        onOpenModule: (node) => {
          clearRecenterTimer();
          dismiss();
          host.navigate(node.module, 1, node.project);
        },
        onKeyboardFocus: (node) => {
          clearRecenterTimer();
          if (scope === "all") {
            pushCurrentHistory();
            focusedNode = focusedNode?.module === node.module ? null : node;
            applyModuleFocusState();
          } else if (focusedNode?.module !== node.module) {
            pushCurrentHistory();
            focusedNode = node;
            userManualZoom = false;
            rerender(true);
          }
        },
        onContextMenu: (node, event) => {
          const items: ContextMenuItem[] = [
            {
              label: uiT("ui.vbide.depgraph.openModule", { module: node.module }),
              run: () => {
                clearRecenterTimer();
                dismiss();
                host.navigate(node.module, 1, node.project);
              },
            },
            {},
            {
              label: uiT("ui.vbide.depgraph.scope1Hop"),
              run: () => jumpToModule(node, { nextScope: "1-hop", autoFit: true }),
            },
            {
              label: uiT("ui.vbide.depgraph.scope2Hop"),
              run: () => jumpToModule(node, { nextScope: "2-hop", autoFit: true }),
            },
            {
              label: uiT("ui.vbide.depgraph.scopeAll"),
              run: () => jumpToModule(node, { nextScope: "all", autoFit: true }),
            },
          ];
          if (procGraph.nodes.length > 0) {
            items.push(
              {},
              {
                label: uiT("ui.vbide.depgraph.viewProceduresInModule", { module: node.module }),
                run: () => drillToModuleProcedures(node.module),
              },
            );
            if (node.inCycle) {
              const scc = graph.cycles.find((c) => c.includes(node.module));
              if (scc && scc.length > 1) {
                items.push({
                  label: uiT("ui.vbide.depgraph.traceCycleInProcedures"),
                  run: () => drillToCycleProcedures(scc),
                });
              }
            }
          }
          items.push(
            {},
            {
              label: uiT("ui.vbide.explorer.copyModuleName"),
              run: () => {
                void writeClipboardText(node.module);
              },
            },
          );
          showContextMenu(event.clientX, event.clientY, items);
        },
        onEdgeAction: (edge, event) => {
          if (event.type === "click" && suppressNextModuleClick) return;
          const items: ContextMenuItem[] = [];
          if (procGraph.nodes.length > 0) {
            items.push({
              label: uiT("ui.vbide.depgraph.inspectEdgeCalls", {
                from: edge.from,
                to: edge.to,
                count: String(edge.callCount),
              }),
              run: () => drillToEdgeCalls(edge.from, edge.to),
            });
          }
          const fromNode = findGraphNode(edge.from);
          const toNode = findGraphNode(edge.to);
          if (fromNode || toNode) {
            if (items.length > 0) items.push({});
            if (fromNode) {
              items.push({
                label: uiT("ui.vbide.depgraph.focusActive", { module: fromNode.module }),
                run: () => jumpToModule(fromNode, { nextScope: "1-hop", autoFit: true }),
              });
            }
            if (toNode) {
              items.push({
                label: uiT("ui.vbide.depgraph.focusActive", { module: toNode.module }),
                run: () => jumpToModule(toNode, { nextScope: "1-hop", autoFit: true }),
              });
            }
          }
          if (items.length > 0) {
            showContextMenu(event.clientX, event.clientY, items);
          }
        },
      },
    );

    currentSvgEl = built.svg;
    currentSvgW = built.width;
    currentSvgH = built.height;
    currentVisibleGraph =
      built.visibleNodes.length === graph.nodes.length &&
      built.visibleEdges.length === graph.edges.length
        ? graph
        : {
            nodes: built.visibleNodes,
            edges: built.visibleEdges,
            cycles: graph.cycles.filter((cycle) =>
              cycle.every((m) => built.visibleNodes.some((n) => n.module === m)),
            ),
          };

    const fullModSummary = uiT("ui.vbide.depgraph.summary", {
      modules: String(graph.nodes.length),
      edges: String(graph.edges.length),
      cycles: String(graph.cycles.length),
    });
    const isFiltered =
      built.visibleNodes.length !== graph.nodes.length ||
      built.visibleEdges.length !== graph.edges.length;
    summary.textContent = isFiltered
      ? uiT("ui.vbide.depgraph.summaryFiltered", {
          visible: String(built.visibleNodes.length),
          total: String(graph.nodes.length),
          edges: String(built.visibleEdges.length),
        })
      : fullModSummary;

    const renderedNodes = built.svg.querySelectorAll<SVGGElement>("g.depgraph-node");
    if (
      modFilterText.trim().length === 0 &&
      focusedNode &&
      ![...renderedNodes].some((el) => el.getAttribute("data-module") === focusedNode?.module)
    ) {
      focusedNode = null;
    }
    copyMermaidBtn.disabled = renderedNodes.length === 0;
    syncZoomControlsDisabled(renderedNodes.length === 0);
    if (renderedNodes.length === 0) {
      const empty = document.createElement("div");
      empty.className = "health-empty";
      empty.textContent = uiT("ui.vbide.depgraph.emptyFiltered");
      stage.replaceChildren(empty);
      currentSvgEl = null;
    } else {
      stage.replaceChildren(built.svg);
      if (autoFit) {
        fitToStage(focusedNode !== null && scope !== "all" ? 1.15 : 1);
      } else {
        applyZoom();
      }
    }
  };

  const rerenderProcedures = (autoFit: boolean): void => {
    const filtered = filterProcedureGraph(procGraph, {
      moduleFilter: procModuleFilter,
      includeModuleNeighbors: true,
      edgePairFilter: procEdgePairFilter,
      cycleModulesFilter: procCycleModulesFilter,
      query: procFilterText,
      cyclesOnly: procCyclesOnly,
      hideIsolated: procHideIsolated,
      focusId: procFocused?.id ?? null,
      scope: procScope,
    });
    currentVisibleProc = filtered;

    if (
      procFilterText.trim().length === 0 &&
      procFocused &&
      !filtered.nodes.some((n) => n.id === procFocused?.id)
    ) {
      procFocused = null;
    }
    const visibleFocusId =
      procFocused && filtered.nodes.some((n) => n.id === procFocused?.id) ? procFocused.id : null;

    const built = buildProcedureGraphSvg(
      filtered,
      {
        focusId: visibleFocusId,
        compactFocused: visibleFocusId !== null && procScope !== "all",
        scope: procScope,
        colorByModule: procColorByModule,
        customPositions: procCustomPositions,
        getZoom: () => zoom,
      },
      {
        onSelectProc: (node, detail) => {
          if (detail >= 2) {
            clearRecenterTimer();
            return;
          }
          if (procScope !== "all") {
            // Walk-the-graph parity with Modules tab: clicking a neighbor highlights it
            // immediately and re-centers after 220ms (cancelled if the user double-clicks to open).
            if (procFocused?.id === node.id) return;
            pushCurrentHistory();
            procFocused = node;
            applyProcedureFocusState();
            clearRecenterTimer();
            recenterTimer = window.setTimeout(() => {
              recenterTimer = null;
              if (
                activeTab === "procedures" &&
                procFocused?.id === node.id &&
                procScope !== "all"
              ) {
                if (procAutoScoped || procScope === "2-hop" || procScope === "chain") {
                  procModuleFilter = null;
                  procAutoScoped = false;
                }
                procCustomPositions.clear();
                userManualZoom = false;
                rerender(true);
              }
            }, 220);
            return;
          }
          if (procFocused?.id === node.id) {
            pushCurrentHistory();
            procFocused = null;
          } else {
            pushCurrentHistory();
            procFocused = node;
          }
          applyProcedureFocusState();
        },
        onOpenProc: (node) => {
          clearRecenterTimer();
          dismiss();
          host.navigate(node.module, node.line, node.project);
        },
        onContextMenu: (node, event) => {
          const items: ContextMenuItem[] = [
            {
              label: uiT("ui.vbide.depgraph.openProcLine", {
                procedure: `${node.module}.${node.name}`,
                line: String(node.line),
              }),
              run: () => {
                clearRecenterTimer();
                dismiss();
                host.navigate(node.module, node.line, node.project);
              },
            },
            {},
            {
              label: uiT("ui.vbide.depgraph.scope1Hop"),
              run: () => jumpToProcedure(node, { nextScope: "1-hop", autoFit: true }),
            },
            {
              label: uiT("ui.vbide.depgraph.scope2Hop"),
              run: () => jumpToProcedure(node, { nextScope: "2-hop", autoFit: true }),
            },
            {
              label: uiT("ui.vbide.depgraph.scopeChain"),
              run: () => jumpToProcedure(node, { nextScope: "chain", autoFit: true }),
            },
            {
              label: uiT("ui.vbide.depgraph.scopeAll"),
              run: () => jumpToProcedure(node, { nextScope: "all", autoFit: true }),
            },
          ];
          if (findGraphNode(node.module)) {
            items.push(
              {},
              {
                label: uiT("ui.vbide.depgraph.showModuleInModules", { module: node.module }),
                run: () => zoomOutToModule(node.module),
              },
            );
          }
          items.push(
            {},
            {
              label: uiT("ui.vbide.depgraph.copyProcName"),
              run: () => {
                void writeClipboardText(`${node.module}.${node.name}`);
              },
            },
          );
          showContextMenu(event.clientX, event.clientY, items);
        },
        onNodeDragged: (nodeId, pos, newW, newH) => {
          procCustomPositions.set(nodeId, pos);
          currentSvgW = newW;
          currentSvgH = newH;
          resetLayoutBtn.disabled = false;
        },
      },
    );

    currentBuiltProcSvg = built;
    procEffectiveColorByModule = built.effectiveColorByModule;
    currentSvgEl = built.svg;
    currentSvgW = built.width;
    currentSvgH = built.height;

    const fullProcSummary = uiT("ui.vbide.depgraph.procSummary", {
      procedures: String(procGraph.nodes.length),
      calls: String(procGraph.edges.length),
      cycles: String(procGraph.cycles.length),
    });
    const isFiltered =
      filtered.nodes.length !== procGraph.nodes.length ||
      filtered.edges.length !== procGraph.edges.length;
    summary.textContent = isFiltered
      ? uiT("ui.vbide.depgraph.procSummaryFiltered", {
          visible: String(filtered.nodes.length),
          total: String(procGraph.nodes.length),
          calls: String(filtered.edges.length),
        })
      : fullProcSummary;

    copyMermaidBtn.disabled = filtered.nodes.length === 0;
    syncZoomControlsDisabled(filtered.nodes.length === 0);
    if (filtered.nodes.length === 0) {
      const empty = document.createElement("div");
      empty.className = "health-empty";
      empty.textContent = uiT("ui.vbide.depgraph.procEmptyFiltered");
      stage.replaceChildren(empty);
      currentSvgEl = null;
      currentBuiltProcSvg = null;
    } else {
      stage.replaceChildren(built.svg);
      if (autoFit) {
        fitToStage(procFocused !== null && procScope !== "all" ? 1.15 : 1);
      } else {
        applyZoom();
      }
    }
  };

  const rerender = (autoFit = false): void => {
    clearRecenterTimer();
    clearFilterTimer();
    cancelActiveZoomPan();
    closeContextMenu();
    if (activeTab === "modules") {
      rerenderModules(autoFit);
    } else {
      rerenderProcedures(autoFit);
    }
    syncFooter();
  };

  // Manual Refresh: re-fetches reference map for both tabs without closing the modal.
  refreshBtn.addEventListener("click", () => {
    if (!host.refresh || refreshing) return;
    refreshing = true;
    refreshBtn.disabled = true;
    refreshIcon.classList.add("codicon-modifier-spin");
    void host
      .refresh()
      .then((next) => {
        if (!next || activeDepGraph !== modal) return;
        const prevModName = focusedNode?.module;
        const prevProcId = procFocused?.id;
        graph = next.moduleGraph;
        procGraph = next.procGraph;
        if (
          procModuleFilter &&
          !procGraph.modules.some((m) => m.toLowerCase() === procModuleFilter!.toLowerCase())
        ) {
          procModuleFilter = null;
          procAutoScoped = false;
        }
        if (
          procEdgePairFilter &&
          (!procGraph.modules.some(
            (m) => m.toLowerCase() === procEdgePairFilter!.fromModule.toLowerCase(),
          ) ||
            !procGraph.modules.some(
              (m) => m.toLowerCase() === procEdgePairFilter!.toModule.toLowerCase(),
            ))
        ) {
          procEdgePairFilter = null;
        }
        if (procCycleModulesFilter) {
          const valid = procCycleModulesFilter.filter((cm) =>
            procGraph.modules.some((m) => m.toLowerCase() === cm.toLowerCase()),
          );
          procCycleModulesFilter = valid.length > 0 ? valid : null;
        }
        populateModuleSelect(procModuleFilter);
        activeEditorNode = findGraphNode(options?.activeModule);
        focusedNode = prevModName ? findGraphNode(prevModName) : null;
        procFocused = prevProcId ? (procGraph.nodeById.get(prevProcId) ?? null) : null;
        for (const key of [...procCustomPositions.keys()]) {
          if (!procGraph.nodeById.has(key)) procCustomPositions.delete(key);
        }
        pruneHistoryStack(backHistory);
        pruneHistoryStack(forwardHistory);
        rerender(false);
      })
      .finally(() => {
        refreshing = false;
        refreshBtn.disabled = false;
        refreshIcon.classList.remove("codicon-modifier-spin");
      });
  });

  handleMaximizeChange = (): void => {
    clearResizeTimer();
    userManualZoom = false;
    requestAnimationFrame(() => {
      if (!currentSvgEl) return;
      rerender(true);
      const scrollMod = activeTab === "modules" ? (focusedNode?.module ?? null) : null;
      const scrollProc =
        activeTab === "procedures" && procFocused ? domProcKey(procFocused.id) : null;
      if (scrollMod) {
        scrollNodeIntoView("data-module", scrollMod);
      } else if (scrollProc) {
        scrollNodeIntoView("data-proc-id", scrollProc);
      }
    });
  };

  // Standard Ctrl+= / Ctrl+- / Ctrl+0 zoom, Ctrl+F search focus, Alt+Left/Right history,
  // and quick non-input keys (0/1/2/3 scope, f fit, r refresh).
  card.addEventListener("keydown", (event) => {
    if (event.altKey && !event.ctrlKey && event.key === "ArrowLeft") {
      if (backHistory.length > 0) {
        event.preventDefault();
        navigateBack();
      }
      return;
    }
    if (event.altKey && !event.ctrlKey && event.key === "ArrowRight") {
      if (forwardHistory.length > 0) {
        event.preventDefault();
        navigateForward();
      }
      return;
    }
    const inTextControl =
      (event.target instanceof HTMLInputElement &&
        event.target.type !== "checkbox" &&
        event.target.type !== "radio" &&
        event.target.type !== "button") ||
      event.target instanceof HTMLSelectElement ||
      event.target instanceof HTMLTextAreaElement;
    if (!event.ctrlKey && !event.altKey && !event.metaKey && !inTextControl) {
      if (event.key === "0") {
        event.preventDefault();
        applyScopeChoice("all");
        return;
      }
      if (event.key === "1") {
        event.preventDefault();
        applyScopeChoice("1-hop");
        return;
      }
      if (event.key === "2") {
        event.preventDefault();
        applyScopeChoice("2-hop");
        return;
      }
      if (event.key === "3" && activeTab === "procedures") {
        event.preventDefault();
        applyScopeChoice("chain");
        return;
      }
      if (event.key === "f" || event.key === "F") {
        event.preventDefault();
        userManualZoom = false;
        fitToStage(1.15);
        return;
      }
      if ((event.key === "r" || event.key === "R") && host.refresh && !refreshing) {
        event.preventDefault();
        refreshBtn.click();
        return;
      }
    }
    if (!event.ctrlKey || event.altKey) return;
    if (event.key === "f" || event.key === "F") {
      event.preventDefault();
      filterInput.focus();
      filterInput.select();
    } else if (event.key === "=" || event.key === "+") {
      event.preventDefault();
      zoomAroundCenter(zoom * 1.2);
    } else if (event.key === "-") {
      event.preventDefault();
      zoomAroundCenter(zoom / 1.2);
    } else if (event.key === "0") {
      event.preventDefault();
      userManualZoom = false;
      fitToStage((activeTab === "modules" ? scope === "all" : procScope === "all") ? 1 : 1.15);
    }
  });

  // Dynamically re-adapt tier column count & fit when user drags the resize handle or resizes Excel.
  let lastObservedW = 0;
  let lastObservedH = 0;
  if (typeof ResizeObserver === "function") {
    stageObserver = new ResizeObserver(() => {
      syncHeaderDensity();
      const w = stage.clientWidth;
      const h = stage.clientHeight;
      if (w < 200 || h < 120) return;
      if (lastObservedW === 0 && lastObservedH === 0) {
        lastObservedW = w;
        lastObservedH = h;
        return;
      }
      if (Math.abs(w - lastObservedW) <= 24 && Math.abs(h - lastObservedH) <= 24) {
        return;
      }
      lastObservedW = w;
      lastObservedH = h;
      if (userManualZoom || !currentSvgEl) return;
      clearResizeTimer();
      resizeTimer = window.setTimeout(() => {
        resizeTimer = null;
        if (!currentSvgEl || userManualZoom) return;
        if (activeTab === "modules" && layoutMode === "layered" && scope !== "1-hop") {
          rerender(true);
        } else {
          fitToStage(activeTab === "modules" && scope === "all" ? 1 : 1.15);
        }
      }, 90);
    });
    stageObserver.observe(stage);
  }

  layoutBtn.addEventListener("click", () => {
    layoutMode = layoutMode === "layered" ? "circular" : "layered";
    updateLayoutBtn();
    userManualZoom = false;
    rerender(true);
  });
  zoomInBtn.addEventListener("click", () => zoomAroundCenter(zoom * 1.2));
  zoomOutBtn.addEventListener("click", () => zoomAroundCenter(zoom / 1.2));
  zoomPctBtn.addEventListener("click", () => zoomAroundCenter(1));
  zoomFitBtn.addEventListener("click", () => {
    userManualZoom = false;
    fitToStage(1.2);
  });

  procModuleSelect.addEventListener("change", () => {
    pushCurrentHistory();
    procModuleFilter = procModuleSelect.value || null;
    procEdgePairFilter = null;
    procCycleModulesFilter = null;
    procAutoScoped = false;
    procCustomPositions.clear();
    userManualZoom = false;
    rerender(true);
  });
  procColorBox.addEventListener("change", () => {
    procColorByModule = procColorBox.checked;
    procEffectiveColorByModule = procColorByModule;
    if (currentBuiltProcSvg) {
      currentBuiltProcSvg.svg.classList.toggle("procgraph-mono", !procColorByModule);
    } else {
      rerender(false);
    }
  });

  filterInput.addEventListener("input", () => {
    searchActiveIdx = 0;
    const isEmpty = filterInput.value.length === 0;
    if (activeTab === "modules") {
      modFilterText = filterInput.value;
      if (!isEmpty && graph.nodes.length > 60) {
        clearFilterTimer();
        filterTimer = window.setTimeout(() => {
          filterTimer = null;
          rerender(false);
        }, 60);
      } else {
        rerender(false);
      }
    } else {
      procFilterText = filterInput.value;
      procCustomPositions.clear();
      if (!isEmpty && procGraph.nodes.length > 60) {
        clearFilterTimer();
        filterTimer = window.setTimeout(() => {
          filterTimer = null;
          rerender(false);
        }, 60);
      } else {
        rerender(false);
      }
    }
    renderSearchMenu();
  });
  filterInput.addEventListener("focus", () => renderSearchMenu());
  filterInput.addEventListener("blur", () => closeSearchMenu());
  filterInput.addEventListener("keydown", (event) => {
    const activeCount =
      activeTab === "modules" ? searchModMatches.length : searchProcMatches.length;
    if (event.key === "ArrowDown") {
      if (activeCount === 0 && filterInput.value.trim().length > 0) {
        renderSearchMenu();
      }
      const nextCount =
        activeTab === "modules" ? searchModMatches.length : searchProcMatches.length;
      if (nextCount > 0) {
        event.preventDefault();
        searchActiveIdx = (searchActiveIdx + 1) % nextCount;
        renderSearchMenu();
      }
    } else if (event.key === "ArrowUp" && activeCount > 0) {
      event.preventDefault();
      searchActiveIdx = (searchActiveIdx - 1 + activeCount) % activeCount;
      renderSearchMenu();
    } else if (event.key === "Enter") {
      if (activeTab === "modules") {
        const pick =
          searchModMatches[searchActiveIdx] ??
          rankModuleSearchMatches(graph.nodes, filterInput.value, 1)[0];
        if (pick) {
          event.preventDefault();
          jumpToModule(pick);
        }
      } else {
        const pick =
          searchProcMatches[searchActiveIdx] ??
          rankProcedureSearchMatches(procGraph.nodes, filterInput.value, 1)[0];
        if (pick) {
          event.preventDefault();
          jumpToProcedure(pick);
        }
      }
    } else if (event.key === "Escape" && !searchMenu.hidden) {
      closeSearchMenu();
    }
  });

  cyclesBox.addEventListener("change", () => {
    if (activeTab === "modules") {
      modCyclesOnly = cyclesBox.checked;
    } else {
      procCyclesOnly = cyclesBox.checked;
      procCustomPositions.clear();
    }
    userManualZoom = false;
    rerender(true);
  });
  isoBox.addEventListener("change", () => {
    if (activeTab === "modules") {
      modHideIsolated = isoBox.checked;
    } else {
      procHideIsolated = isoBox.checked;
      procCustomPositions.clear();
    }
    userManualZoom = false;
    rerender(true);
  });

  detachLanguageListener = onDidChangeUiLanguage(() => {
    const modalTitle = uiT("ui.vbide.depgraph.modalTitle");
    card.setAttribute("aria-label", modalTitle);
    headTitle.textContent = modalTitle;
    tabList.setAttribute("aria-label", uiT("ui.vbide.depgraph.tabsAria"));
    for (const entry of legendTexts) {
      entry.el.textContent = uiT(entry.key);
    }
    const nextRefresh = uiT("ui.vbide.depgraph.refresh");
    refreshBtn.title = nextRefresh;
    refreshBtn.setAttribute("aria-label", nextRefresh);
    searchMenu.setAttribute("aria-label", uiT("ui.vbide.depgraph.searchResultsAria"));
    procModuleSelect.setAttribute("aria-label", uiT("ui.vbide.depgraph.procModuleFilterAria"));
    procColorText.textContent = uiT("ui.vbide.depgraph.procColorByModule");
    cyclesText.textContent = uiT("ui.vbide.depgraph.cyclesOnly");
    isoText.textContent = uiT("ui.vbide.depgraph.hideIsolated");
    scopeGroup.setAttribute("aria-label", uiT("ui.vbide.depgraph.scopeAria"));
    scopeAllBtn.textContent = uiT("ui.vbide.depgraph.scopeAll");
    scope1HopBtn.textContent = uiT("ui.vbide.depgraph.scope1Hop");
    scope2HopBtn.textContent = uiT("ui.vbide.depgraph.scope2Hop");
    scopeChainBtn.textContent = uiT("ui.vbide.depgraph.scopeChain");
    updateLayoutBtn();
    resetLayoutBtn.textContent = uiT("ui.vbide.depgraph.procResetLayout");
    const outLbl = uiT("ui.vbide.depgraph.zoomOut");
    zoomOutBtn.title = outLbl;
    zoomOutBtn.setAttribute("aria-label", outLbl);
    const rstLbl = uiT("ui.vbide.depgraph.zoomReset");
    zoomPctBtn.title = rstLbl;
    zoomPctBtn.setAttribute("aria-label", rstLbl);
    zoomFitBtn.textContent = uiT("ui.vbide.depgraph.zoomFit");
    const inLbl = uiT("ui.vbide.depgraph.zoomIn");
    zoomInBtn.title = inLbl;
    zoomInBtn.setAttribute("aria-label", inLbl);
    copyMermaidBtn.textContent = uiT("ui.vbide.depgraph.copyMermaid");
    doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");
    rerender(false);
  });

  card.append(head, controls, stage, foot);

  // Measure the real mounted stage geometry before initial layout + auto-fit so wide graphs
  // immediately fill the horizontal viewport cleanly on first paint.
  rerender(false);
  requestAnimationFrame(() => {
    if (stage.clientWidth > 200 && stage.clientHeight > 160) {
      rerender(false);
      if (activeTab === "modules") {
        if (scope !== "all") {
          fitToStage(1.15);
        } else if (currentSvgW > stage.clientWidth - 24 || currentSvgH > stage.clientHeight - 24) {
          fitToStage(1);
        }
        if (focusedNode) {
          scrollNodeIntoView("data-module", focusedNode.module);
        }
      } else {
        if (procScope !== "all") {
          fitToStage(1.15);
        } else if (currentSvgW > stage.clientWidth - 24 || currentSvgH > stage.clientHeight - 24) {
          fitToStage(1);
        }
        if (procFocused) {
          scrollNodeIntoView("data-proc-id", domProcKey(procFocused.id));
        }
      }
    }
  });
}
