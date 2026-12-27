/*
 * Module Dependency Graph modal: renders an interactive SVG architecture map of all
 * modules in the project, designed to stay readable on both small and wide/complex
 * workbooks (30-100+ modules):
 *   - Layered topological layout (default for >= 8 modules) & Circular layout toggle
 *   - Hide-isolated toggle (auto-enabled on large workbooks with edges)
 *   - Smooth Bezier edges, wheel zoom + drag-to-pan + Zoom/Fit toolbar
 *   - Single-click neighborhood focus highlighting + double-click or button to open module
 *   - Circular dependency (SCC) highlighting and Mermaid export
 */

import {
  formatDependencyGraphMermaid,
  type ModuleDependencyEdge,
  type ModuleDependencyGraph,
  type ModuleDependencyNode,
} from "./callgraph.js";
import { copyWithButtonFeedback } from "./clipboard.js";
import "./i18nCatalog.js";
import { compareLocaleStrings, uiT } from "./i18n.js";
import { clampModalSize, createModalHeader, openModal } from "./modal.js";
import { sf } from "./sf.js";

export interface DepGraphDialogHost {
  navigate(module: string, line: number, project: string | null): void;
}

export const DEPGRAPH_MIN_WIDTH = 480;
export const DEPGRAPH_MIN_HEIGHT = 360;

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

/**
 * Truncates an SVG node label by estimated visual width using grapheme clusters so fullwidth
 * CJK/Hangul module names stay inside the node box and surrogate pairs / combining marks are
 * never split.
 */
export function truncateGraphLabel(label: string, maxUnits = 17): string {
  const segmenter =
    typeof Intl !== "undefined" && "Segmenter" in Intl
      ? new Intl.Segmenter(undefined, { granularity: "grapheme" })
      : null;
  const graphemes = segmenter
    ? [...segmenter.segment(label)].map((s) => s.segment)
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

type LayoutMode = "layered" | "circular";

function computeLayeredPositions(
  nodes: readonly ModuleDependencyNode[],
  edges: readonly ModuleDependencyEdge[],
): { pos: Map<string, { x: number; y: number }>; width: number; height: number } {
  const pos = new Map<string, { x: number; y: number }>();
  if (nodes.length === 0) return { pos, width: 680, height: 300 };

  const nodeNames = new Set(nodes.map((n) => n.module));
  const outMap = new Map<string, string[]>();
  const inDeg = new Map<string, number>();
  for (const n of nodes) {
    outMap.set(n.module, []);
    inDeg.set(n.module, 0);
  }
  for (const e of edges) {
    if (!nodeNames.has(e.from) || !nodeNames.has(e.to)) continue;
    outMap.get(e.from)!.push(e.to);
    inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);
  }

  // Assign columns via Kahn-style longest-path layering (cycles placed cleanly by remaining degree).
  const colOf = new Map<string, number>();
  const remainingIn = new Map(inDeg);
  const queue: string[] = [];
  for (const n of nodes) {
    if (!n.isIsolated && (remainingIn.get(n.module) ?? 0) === 0) {
      queue.push(n.module);
      colOf.set(n.module, 0);
    }
  }
  while (queue.length > 0) {
    const cur = queue.shift()!;
    const curCol = colOf.get(cur) ?? 0;
    for (const next of outMap.get(cur) ?? []) {
      const nextCol = Math.max(colOf.get(next) ?? 0, Math.min(curCol + 1, 8));
      colOf.set(next, nextCol);
      const deg = (remainingIn.get(next) ?? 1) - 1;
      remainingIn.set(next, deg);
      if (deg === 0) queue.push(next);
    }
  }

  // Place any cycle members not reached by zero-in-degree roots.
  for (const n of nodes) {
    if (n.isIsolated) continue;
    if (!colOf.has(n.module)) {
      colOf.set(n.module, n.inDegree === 0 ? 0 : 1);
    }
  }

  // Group connected nodes into columns; cap column height by wrapping very tall columns.
  const cols = new Map<number, ModuleDependencyNode[]>();
  const isolated: ModuleDependencyNode[] = [];
  for (const n of nodes) {
    if (n.isIsolated) {
      isolated.push(n);
      continue;
    }
    const c = colOf.get(n.module) ?? 0;
    const list = cols.get(c) ?? [];
    list.push(n);
    cols.set(c, list);
  }

  const colKeys = [...cols.keys()].sort((a, b) => a - b);
  const colSpacing = NODE_W + 64;
  const rowSpacing = NODE_H + 16;
  const padX = 96;
  const padY = 44;

  let maxColRows = 0;
  colKeys.forEach((cKey, colIdx) => {
    const list = cols.get(cKey)!;
    list.sort(
      (a, b) =>
        b.inDegree + b.outDegree - (a.inDegree + a.outDegree) ||
        compareLocaleStrings(a.module, b.module),
    );
    maxColRows = Math.max(maxColRows, list.length);
    const x = padX + colIdx * colSpacing;
    list.forEach((node, rowIdx) => {
      pos.set(node.module, { x, y: padY + rowIdx * rowSpacing });
    });
  });

  // Place isolated modules in a neat bottom grid so they never distort connected columns.
  const connectedH = maxColRows > 0 ? padY + maxColRows * rowSpacing + 16 : padY;
  const gridCols = Math.max(3, colKeys.length, Math.min(6, Math.ceil(Math.sqrt(isolated.length))));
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
  const width = Math.round(Math.max(680, contentW + 80));
  const shiftX = (width - contentW) / 2 - contentMinX;
  if (Math.abs(shiftX) > 0.5) {
    for (const p of pos.values()) {
      p.x += shiftX;
    }
  }
  const maxY = Math.max(320, maxIsoY + NODE_H + 36);
  return { pos, width, height: Math.round(maxY) };
}

function computeCircularPositions(nodes: readonly ModuleDependencyNode[]): {
  pos: Map<string, { x: number; y: number }>;
  width: number;
  height: number;
} {
  const pos = new Map<string, { x: number; y: number }>();
  const n = nodes.length;
  if (n === 0) return { pos, width: 680, height: 300 };

  const minPerimeter = n * 148;
  const radius = Math.max(120, Math.ceil(minPerimeter / (2 * Math.PI)));
  const width = Math.max(680, radius * 2 + 220);
  const height = Math.max(340, Math.min(900, Math.round(radius * 1.55 + 120)));
  const cx = width / 2;
  const cy = height / 2;
  const rx = Math.max(120, width / 2 - 100);
  const ry = Math.max(96, height / 2 - 48);

  nodes.forEach((node, idx) => {
    const angle = (2 * Math.PI * idx) / n - Math.PI / 2;
    const x = n === 1 ? cx : cx + rx * Math.cos(angle);
    const y = n === 1 ? cy : cy + ry * Math.sin(angle);
    pos.set(node.module, { x, y });
  });
  return { pos, width, height };
}

function buildGraphSvg(
  graph: ModuleDependencyGraph,
  opts: {
    filter: string;
    cyclesOnly: boolean;
    hideIsolated: boolean;
    layout: LayoutMode;
    focusedModule: string | null;
  },
  handlers: {
    onFocusModule: (node: ModuleDependencyNode) => void;
    onOpenModule: (node: ModuleDependencyNode) => void;
  },
): { svg: SVGSVGElement; width: number; height: number } {
  const q = opts.filter.trim().toLowerCase();
  const visibleNodes = graph.nodes.filter((n) => {
    if (opts.cyclesOnly && !n.inCycle) return false;
    if (opts.hideIsolated && n.isIsolated) return false;
    if (q && !n.module.toLowerCase().includes(q)) return false;
    return true;
  });
  const visibleSet = new Set(visibleNodes.map((n) => n.module));
  const visibleEdges = graph.edges.filter(
    (e) => visibleSet.has(e.from) && visibleSet.has(e.to) && (!opts.cyclesOnly || e.inCycle),
  );

  // Neighborhood highlight set when a node is focused.
  const neighborSet = new Set<string>();
  if (opts.focusedModule && visibleSet.has(opts.focusedModule)) {
    neighborSet.add(opts.focusedModule);
    for (const e of visibleEdges) {
      if (e.from === opts.focusedModule) neighborSet.add(e.to);
      if (e.to === opts.focusedModule) neighborSet.add(e.from);
    }
  }
  const hasFocus = neighborSet.size > 0;

  const { pos, width, height } =
    opts.layout === "layered"
      ? computeLayeredPositions(visibleNodes, visibleEdges)
      : computeCircularPositions(visibleNodes);

  const svg = document.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svg.setAttribute("width", String(width));
  svg.setAttribute("height", String(height));
  svg.setAttribute("class", "depgraph-svg");
  svg.setAttribute("dir", "ltr");
  svg.setAttribute("role", "img");
  svg.setAttribute("aria-label", uiT("ui.vbide.depgraph.title"));

  if (visibleNodes.length === 0) {
    return { svg, width, height };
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

  // Draw curved Bezier edges first so nodes sit cleanly on top.
  for (const edge of visibleEdges) {
    const a = pos.get(edge.from);
    const b = pos.get(edge.to);
    if (!a || !b) continue;

    const isRelevant =
      !hasFocus || edge.from === opts.focusedModule || edge.to === opts.focusedModule;

    let d: string;
    if (opts.layout === "layered" && Math.abs(b.x - a.x) > 10) {
      const x1 = b.x > a.x ? a.x + NODE_W / 2 : a.x - NODE_W / 2;
      const y1 = a.y;
      const x2 = b.x > a.x ? b.x - NODE_W / 2 - 4 : b.x + NODE_W / 2 + 4;
      const y2 = b.y;
      const ctrlDx = Math.max(36, Math.abs(x2 - x1) * 0.45);
      const c1x = b.x > a.x ? x1 + ctrlDx : x1 - ctrlDx;
      const c2x = b.x > a.x ? x2 - ctrlDx : x2 + ctrlDx;
      d = `M ${x1.toFixed(1)} ${y1.toFixed(1)} C ${c1x.toFixed(1)} ${y1.toFixed(1)}, ${c2x.toFixed(1)} ${y2.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
    } else {
      const dx = b.x - a.x;
      const dy = b.y - a.y;
      const dist = Math.hypot(dx, dy) || 1;
      const padStart = Math.min(48, dist / 3);
      const padEnd = Math.min(56, dist / 3);
      const x1 = a.x + (dx / dist) * padStart;
      const y1 = a.y + (dy / dist) * padStart;
      const x2 = b.x - (dx / dist) * padEnd;
      const y2 = b.y - (dy / dist) * padEnd;
      // Gentle curve offset to keep reciprocal edges visually distinct.
      const mx = (x1 + x2) / 2 - (dy / dist) * 14;
      const my = (y1 + y2) / 2 + (dx / dist) * 14;
      d = `M ${x1.toFixed(1)} ${y1.toFixed(1)} Q ${mx.toFixed(1)} ${my.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
    }

    const path = document.createElementNS(SVG_NS, "path");
    path.setAttribute("d", d);
    path.setAttribute("fill", "none");
    path.setAttribute("data-from", edge.from);
    path.setAttribute("data-to", edge.to);
    if (edge.inCycle) path.setAttribute("data-cycle", "1");
    const isFocusedEdge = hasFocus && isRelevant;
    path.setAttribute(
      "class",
      [
        "depgraph-edge",
        edge.inCycle ? "depgraph-edge-cycle" : "",
        isFocusedEdge ? "depgraph-edge-focused" : "",
        !isRelevant ? "depgraph-dimmed" : "",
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
    svg.appendChild(path);
  }

  // Draw module nodes.
  for (const node of visibleNodes) {
    const p = pos.get(node.module)!;
    const isFocused = opts.focusedModule === node.module;
    const isDimmed = hasFocus && !neighborSet.has(node.module);
    const g = document.createElementNS(SVG_NS, "g");
    const cls = [
      "depgraph-node",
      node.inCycle ? "depgraph-node-cycle" : "",
      node.isHub ? "depgraph-node-hub" : "",
      node.isIsolated ? "depgraph-node-isolated" : "",
      isFocused ? "depgraph-node-focused" : "",
      isDimmed ? "depgraph-dimmed" : "",
    ]
      .filter(Boolean)
      .join(" ");
    g.setAttribute("class", cls);
    g.setAttribute("data-module", node.module);
    g.setAttribute("transform", `translate(${p.x.toFixed(1)}, ${p.y.toFixed(1)})`);
    g.setAttribute("tabindex", "0");
    g.setAttribute("role", "button");
    g.addEventListener("click", (event) => {
      event.stopPropagation();
      handlers.onFocusModule(node);
    });
    g.addEventListener("dblclick", (event) => {
      event.stopPropagation();
      handlers.onOpenModule(node);
    });
    g.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        handlers.onOpenModule(node);
      } else if (event.key === " ") {
        event.preventDefault();
        handlers.onFocusModule(node);
      }
    });

    const rect = document.createElementNS(SVG_NS, "rect");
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

    g.append(rect, label, tip);
    svg.appendChild(g);
  }

  return { svg, width, height };
}

export function openDepGraphDialog(graph: ModuleDependencyGraph, host: DepGraphDialogHost): void {
  closeDepGraphDialog();

  const modal = openModal({
    backdropId: "depgraph-backdrop",
    cardId: "depgraph-card",
    label: uiT("ui.vbide.depgraph.title"),
    variant: "tool",
    resizable: {
      preferenceKey: "depGraphDialog",
      minWidth: DEPGRAPH_MIN_WIDTH,
      minHeight: DEPGRAPH_MIN_HEIGHT,
      handleId: "depgraph-resize-handle",
    },
    closed: () => {
      if (activeDepGraph === modal) {
        activeDepGraph = null;
      }
    },
  });
  activeDepGraph = modal;
  const { card, dismiss } = modal;

  const { head } = createModalHeader({
    title: uiT("ui.vbide.depgraph.title"),
    closeId: "depgraph-close",
    onClose: () => dismiss(),
  });

  const summary = document.createElement("p");
  summary.className = "health-summary";
  summary.textContent = uiT("ui.vbide.depgraph.summary", {
    modules: String(graph.nodes.length),
    edges: String(graph.edges.length),
    cycles: String(graph.cycles.length),
  });

  const controls = document.createElement("div");
  controls.className = "depgraph-controls";

  const filterInput = document.createElement("input");
  filterInput.type = "search";
  filterInput.id = "depgraph-filter";
  filterInput.className = "depgraph-filter";
  filterInput.dataset.sf = sf("xl-field");
  filterInput.placeholder = uiT("ui.vbide.depgraph.filterPlaceholder");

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
  // Auto-hide isolated sheet/utility modules on large workbooks so connected architecture stands out.
  isoBox.checked = graph.nodes.length > 10 && graph.edges.length > 0;
  const isoText = document.createElement("span");
  isoText.textContent = uiT("ui.vbide.depgraph.hideIsolated");
  isoLabel.append(isoBox, isoText);

  let layoutMode: LayoutMode = graph.nodes.length >= 8 ? "layered" : "circular";
  let focusedNode: ModuleDependencyNode | null = null;
  let zoom = 1;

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

  const zoomOutBtn = document.createElement("button");
  zoomOutBtn.type = "button";
  zoomOutBtn.className = "modal-button";
  zoomOutBtn.title = uiT("ui.vbide.depgraph.zoomOut");
  zoomOutBtn.setAttribute("aria-label", uiT("ui.vbide.depgraph.zoomOut"));
  zoomOutBtn.textContent = "-";

  const zoomFitBtn = document.createElement("button");
  zoomFitBtn.type = "button";
  zoomFitBtn.id = "depgraph-zoom-fit";
  zoomFitBtn.className = "modal-button";
  zoomFitBtn.textContent = uiT("ui.vbide.depgraph.zoomFit");

  const zoomInBtn = document.createElement("button");
  zoomInBtn.type = "button";
  zoomInBtn.className = "modal-button";
  zoomInBtn.title = uiT("ui.vbide.depgraph.zoomIn");
  zoomInBtn.setAttribute("aria-label", uiT("ui.vbide.depgraph.zoomIn"));
  zoomInBtn.textContent = "+";

  const copyMermaidBtn = document.createElement("button");
  copyMermaidBtn.type = "button";
  copyMermaidBtn.id = "depgraph-copy-mermaid";
  copyMermaidBtn.className = "modal-button";
  copyMermaidBtn.textContent = uiT("ui.vbide.depgraph.copyMermaid");
  copyMermaidBtn.addEventListener("click", () => {
    copyWithButtonFeedback(copyMermaidBtn, formatDependencyGraphMermaid(graph), {
      copiedLabel: uiT("ui.vbide.depgraph.copied"),
      idleLabel: () => uiT("ui.vbide.depgraph.copyMermaid"),
      durationMs: 1400,
      optimistic: true,
    });
  });

  controls.append(
    filterInput,
    cyclesLabel,
    isoLabel,
    layoutBtn,
    zoomOutBtn,
    zoomFitBtn,
    zoomInBtn,
    copyMermaidBtn,
  );

  const stage = document.createElement("div");
  stage.id = "depgraph-stage";
  stage.className = "depgraph-stage";

  // Drag-to-pan inside the scrollable stage for wide/complex graphs.
  let dragging = false;
  let didDrag = false;
  let dragStartX = 0;
  let dragStartY = 0;
  let scrollStartX = 0;
  let scrollStartY = 0;
  stage.addEventListener("pointerdown", (e) => {
    if (e.button !== 0) return;
    if ((e.target as HTMLElement).closest(".depgraph-node")) return;
    dragging = true;
    didDrag = false;
    dragStartX = e.clientX;
    dragStartY = e.clientY;
    scrollStartX = stage.scrollLeft;
    scrollStartY = stage.scrollTop;
    try {
      stage.setPointerCapture(e.pointerId);
    } catch {
      // Ignore if pointer capture is unavailable.
    }
  });
  stage.addEventListener("pointermove", (e) => {
    if (!dragging) return;
    const dx = e.clientX - dragStartX;
    const dy = e.clientY - dragStartY;
    if (!didDrag && Math.hypot(dx, dy) > 4) {
      didDrag = true;
    }
    stage.scrollLeft = scrollStartX - dx;
    stage.scrollTop = scrollStartY - dy;
  });
  const endDrag = (): void => {
    dragging = false;
  };
  stage.addEventListener("pointerup", endDrag);
  stage.addEventListener("pointercancel", endDrag);
  stage.addEventListener("click", () => {
    if (didDrag) {
      didDrag = false;
      return;
    }
    if (focusedNode) {
      focusedNode = null;
      applyFocusState();
    }
  });

  let currentSvgW = 680;
  let currentSvgH = 340;
  let currentSvgEl: SVGSVGElement | null = null;

  const applyZoom = (): void => {
    if (!currentSvgEl) return;
    currentSvgEl.style.width = `${Math.round(currentSvgW * zoom)}px`;
    currentSvgEl.style.height = `${Math.round(currentSvgH * zoom)}px`;
  };

  stage.addEventListener(
    "wheel",
    (e) => {
      if (!e.ctrlKey) return;
      e.preventDefault();
      zoom = Math.max(0.35, Math.min(2.5, zoom * (e.deltaY < 0 ? 1.15 : 0.87)));
      applyZoom();
    },
    { passive: false },
  );

  const foot = document.createElement("div");
  foot.className = "modal-buttons depgraph-foot";

  const focusInfo = document.createElement("span");
  focusInfo.id = "depgraph-focus-info";
  focusInfo.className = "depgraph-focus-info";

  const openFocusedBtn = document.createElement("button");
  openFocusedBtn.type = "button";
  openFocusedBtn.id = "depgraph-open-focused";
  openFocusedBtn.className = "modal-button";
  openFocusedBtn.hidden = true;
  openFocusedBtn.addEventListener("click", () => {
    if (!focusedNode) return;
    dismiss();
    host.navigate(focusedNode.module, 1, focusedNode.project);
  });

  const doneBtn = document.createElement("button");
  doneBtn.type = "button";
  doneBtn.className = "modal-button primary";
  doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");
  doneBtn.addEventListener("click", () => dismiss());
  foot.append(focusInfo, openFocusedBtn, doneBtn);

  const syncFooter = (): void => {
    if (focusedNode) {
      focusInfo.textContent = uiT("ui.vbide.depgraph.nodeTooltip", {
        module: focusedNode.module,
        procs: String(focusedNode.procedureCount),
        incoming: String(focusedNode.inDegree),
        outgoing: String(focusedNode.outDegree),
      });
      openFocusedBtn.textContent = uiT("ui.vbide.depgraph.openModule", {
        module: focusedNode.module,
      });
      openFocusedBtn.hidden = false;
    } else {
      focusInfo.textContent = "";
      openFocusedBtn.hidden = true;
    }
  };

  /**
   * Updates focus & neighborhood dimming classes in-place on the existing SVG DOM.
   * Preserving the node elements ensures native dblclick opens the module reliably and
   * keeps keyboard focus on the selected node instead of resetting to document.body.
   */
  const applyFocusState = (): void => {
    syncFooter();
    if (!currentSvgEl) return;

    const focusedMod = focusedNode?.module ?? null;
    const neighborSet = new Set<string>();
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

    for (const edgeEl of edgeEls) {
      const from = edgeEl.getAttribute("data-from") ?? "";
      const to = edgeEl.getAttribute("data-to") ?? "";
      const inCycle = edgeEl.getAttribute("data-cycle") === "1";
      const isRelevant = !hasFocus || from === focusedMod || to === focusedMod;
      const isFocusedEdge = hasFocus && isRelevant;
      edgeEl.classList.toggle("depgraph-edge-focused", isFocusedEdge);
      edgeEl.classList.toggle("depgraph-dimmed", !isRelevant);
      edgeEl.setAttribute(
        "marker-end",
        inCycle
          ? "url(#dg-arrow-cycle)"
          : isFocusedEdge
            ? "url(#dg-arrow-focused)"
            : "url(#dg-arrow)",
      );
    }

    for (const nodeEl of nodeEls) {
      const mod = nodeEl.getAttribute("data-module") ?? "";
      const isFocused = focusedMod === mod;
      const isDimmed = hasFocus && !neighborSet.has(mod);
      nodeEl.classList.toggle("depgraph-node-focused", isFocused);
      nodeEl.classList.toggle("depgraph-dimmed", isDimmed);
    }
  };

  const rerender = (): void => {
    const built = buildGraphSvg(
      graph,
      {
        filter: filterInput.value,
        cyclesOnly: cyclesBox.checked,
        hideIsolated: isoBox.checked,
        layout: layoutMode,
        focusedModule: focusedNode?.module ?? null,
      },
      {
        onFocusModule: (node) => {
          focusedNode = focusedNode?.module === node.module ? null : node;
          applyFocusState();
        },
        onOpenModule: (node) => {
          dismiss();
          host.navigate(node.module, 1, node.project);
        },
      },
    );
    currentSvgEl = built.svg;
    currentSvgW = built.width;
    currentSvgH = built.height;
    const renderedNodes = built.svg.querySelectorAll<SVGGElement>("g.depgraph-node");
    if (
      focusedNode &&
      ![...renderedNodes].some((el) => el.getAttribute("data-module") === focusedNode?.module)
    ) {
      focusedNode = null;
    }
    if (renderedNodes.length === 0) {
      const empty = document.createElement("div");
      empty.className = "health-empty";
      empty.textContent = uiT("ui.vbide.depgraph.emptyFiltered");
      stage.replaceChildren(empty);
      currentSvgEl = null;
    } else {
      stage.replaceChildren(built.svg);
      applyZoom();
    }

    syncFooter();
  };

  layoutBtn.addEventListener("click", () => {
    layoutMode = layoutMode === "layered" ? "circular" : "layered";
    updateLayoutBtn();
    zoom = 1;
    rerender();
  });
  zoomInBtn.addEventListener("click", () => {
    zoom = Math.min(2.5, zoom * 1.2);
    applyZoom();
  });
  zoomOutBtn.addEventListener("click", () => {
    zoom = Math.max(0.35, zoom / 1.2);
    applyZoom();
  });
  zoomFitBtn.addEventListener("click", () => {
    const availW = Math.max(300, stage.clientWidth - 20);
    const availH = Math.max(220, stage.clientHeight - 20);
    zoom = Math.max(0.35, Math.min(1.2, Math.min(availW / currentSvgW, availH / currentSvgH)));
    applyZoom();
  });

  filterInput.addEventListener("input", rerender);
  cyclesBox.addEventListener("change", rerender);
  isoBox.addEventListener("change", rerender);
  rerender();

  card.append(head, summary, controls, stage, foot);

  // Auto-fit wide graphs on initial open so the full architecture is immediately visible.
  requestAnimationFrame(() => {
    const availW = stage.clientWidth - 24;
    const availH = stage.clientHeight - 24;
    if (availW > 200 && availH > 160 && (currentSvgW > availW || currentSvgH > availH)) {
      zoom = Math.max(0.35, Math.min(1, Math.min(availW / currentSvgW, availH / currentSvgH)));
      applyZoom();
    }
  });
}
