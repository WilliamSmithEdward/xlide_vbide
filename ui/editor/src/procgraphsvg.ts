/*
 * SVG renderer, in-place transitive upstream/downstream highlighter, O(deg) hover wire
 * tracer, and 60 FPS O(deg) manual node drag controller for the Procedure Dependency Graph tab.
 */

import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import {
  buildProcedureEdgePath,
  computeProcedureLayout,
  domProcKey,
  PROC_NODE_H,
  PROC_NODE_W,
  type FilteredProcedureGraph,
  type ProcedureFlowHighlight,
  type ProcedureGraphEdge,
  type ProcedureGraphNode,
  type ProcedureScope,
} from "./procgraph.js";

const SVG_NS = "http://www.w3.org/2000/svg";
const ASCII_PRINTABLE_RE = /^[\x20-\x7E]*$/;
const WIDE_CHAR_RE =
  /[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE10-\uFE6F\uFF00-\uFF60\uFFE0-\uFFE6\p{Extended_Pictographic}]/u;
const GRAPHEME_SEGMENTER =
  typeof Intl !== "undefined" && "Segmenter" in Intl
    ? new Intl.Segmenter(undefined, { granularity: "grapheme" })
    : null;

function visualUnits(text: string): number {
  if (ASCII_PRINTABLE_RE.test(text)) {
    return text.length;
  }
  let total = 0;
  if (GRAPHEME_SEGMENTER) {
    for (const { segment: g } of GRAPHEME_SEGMENTER.segment(text)) {
      const cp = g.codePointAt(0) ?? 0;
      total += cp >= 0x20000 || WIDE_CHAR_RE.test(g) ? 1.85 : 1;
    }
  } else {
    for (const g of text) {
      const cp = g.codePointAt(0) ?? 0;
      total += cp >= 0x20000 || WIDE_CHAR_RE.test(g) ? 1.85 : 1;
    }
  }
  return total;
}

function truncateUnits(text: string, maxUnits: number): string {
  if (ASCII_PRINTABLE_RE.test(text)) {
    if (text.length <= maxUnits) return text;
    return `${text.slice(0, Math.max(1, Math.floor(maxUnits - 1.5)))}\u2026`;
  }
  if (visualUnits(text) <= maxUnits) return text;
  const budget = Math.max(1, maxUnits - 1.5);
  let used = 0;
  let out = "";
  if (GRAPHEME_SEGMENTER) {
    for (const { segment: g } of GRAPHEME_SEGMENTER.segment(text)) {
      const cp = g.codePointAt(0) ?? 0;
      const w = cp >= 0x20000 || WIDE_CHAR_RE.test(g) ? 1.85 : 1;
      if (used + w > budget) break;
      out += g;
      used += w;
    }
  } else {
    for (const g of text) {
      const cp = g.codePointAt(0) ?? 0;
      const w = cp >= 0x20000 || WIDE_CHAR_RE.test(g) ? 1.85 : 1;
      if (used + w > budget) break;
      out += g;
      used += w;
    }
  }
  return `${out}\u2026`;
}

/** Splits visual width budget between procedure name and `[Module]` tag inside a 218px node. */
function formatProcNodeLabels(
  procName: string,
  moduleName: string,
): { procText: string; modText: string } {
  const totalBudget = 26.5;
  const modUnits = visualUnits(moduleName);
  const procUnits = visualUnits(procName);
  if (procUnits + modUnits + 3 <= totalBudget) {
    return { procText: procName, modText: `[${moduleName}]` };
  }
  const modBudget = Math.min(10.5, Math.max(6, totalBudget - Math.min(procUnits, 17) - 3));
  const procBudget = Math.max(9, totalBudget - Math.min(modUnits, modBudget) - 3);
  return {
    procText: truncateUnits(procName, procBudget),
    modText: `[${truncateUnits(moduleName, modBudget)}]`,
  };
}

export interface ProcedureSvgRenderOptions {
  focusId: string | null;
  compactFocused: boolean;
  scope?: ProcedureScope;
  /** null = auto (ON <= 12 visible modules, OFF > 12); boolean = explicit user toggle override. */
  colorByModule?: boolean | null;
  customPositions: ReadonlyMap<string, { x: number; y: number }>;
  getZoom: () => number;
}

export interface ProcedureSvgHandlers {
  onSelectProc(node: ProcedureGraphNode, detail: number): void;
  onOpenProc(node: ProcedureGraphNode): void;
  onContextMenu(node: ProcedureGraphNode, event: MouseEvent): void;
  onNodeDragged(nodeId: string, pos: { x: number; y: number }, newW: number, newH: number): void;
}

export interface BuiltProcedureSvg {
  svg: SVGSVGElement;
  width: number;
  height: number;
  effectiveColorByModule: boolean;
  applyFlowHighlight: (flow: ProcedureFlowHighlight | null) => void;
  posMap: Map<string, { x: number; y: number }>;
}

const DENSE_PROC_EDGE_THRESHOLD = 90;
const DENSE_FLOW_EDGE_THRESHOLD = 35;
const MANY_MODULES_TINT_THRESHOLD = 12;

export function buildProcedureGraphSvg(
  filtered: FilteredProcedureGraph,
  options: ProcedureSvgRenderOptions,
  handlers: ProcedureSvgHandlers,
): BuiltProcedureSvg {
  const layout = computeProcedureLayout(
    filtered.connectedNodes,
    filtered.isolatedNodes,
    filtered.edges,
    {
      focusId: options.focusId,
      compactFocused: options.compactFocused,
      flow: filtered.flow,
    },
  );

  // Overlay any user manual drag overrides and expand bounds if dragged outside initial canvas.
  const posMap = new Map(layout.pos);
  let width = layout.width;
  let height = layout.height;
  for (const node of filtered.nodes) {
    const override = options.customPositions.get(node.id);
    if (override) {
      posMap.set(node.id, { x: override.x, y: override.y });
      width = Math.max(width, Math.ceil(override.x + PROC_NODE_W / 2 + 32));
      height = Math.max(height, Math.ceil(override.y + PROC_NODE_H / 2 + 32));
    }
  }

  const svg = document.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svg.setAttribute("width", String(width));
  svg.setAttribute("height", String(height));
  svg.setAttribute("class", "depgraph-svg procgraph-svg");
  svg.setAttribute("dir", "ltr");
  svg.setAttribute("role", "img");
  svg.setAttribute("aria-label", uiT("ui.vbide.depgraph.tabProceduresShort"));
  if (filtered.edges.length >= DENSE_PROC_EDGE_THRESHOLD) {
    svg.classList.add("depgraph-dense");
  }

  // Assign the 6 module tint slots dynamically to the visible modules (ranked by visible node count)
  // so focused chains / small workbooks never get accidental color collisions, and switch to calm
  // neutral cards above 12 visible modules so rainbow noise never competes with flow highlights.
  const visibleModCounts = new Map<string, number>();
  for (const n of filtered.nodes) {
    const low = n.module.toLowerCase();
    visibleModCounts.set(low, (visibleModCounts.get(low) ?? 0) + 1);
  }
  const visibleModsRanked = [...visibleModCounts.entries()].sort(
    (a, b) => b[1] - a[1] || a[0].localeCompare(b[0]),
  );
  const visibleColorSlot = new Map<string, number>();
  visibleModsRanked.forEach(([low], idx) => {
    visibleColorSlot.set(low, idx % 6);
  });
  const effectiveColorByModule =
    options.colorByModule === null || options.colorByModule === undefined
      ? visibleModCounts.size <= MANY_MODULES_TINT_THRESHOLD
      : options.colorByModule;
  if (!effectiveColorByModule) {
    svg.classList.add("procgraph-mono");
  }

  // Arrowhead markers for idle, upstream caller, downstream callee, and cycle edges.
  const defs = document.createElementNS(SVG_NS, "defs");
  const addMarker = (id: string, cls: string): void => {
    const marker = document.createElementNS(SVG_NS, "marker");
    marker.setAttribute("id", id);
    marker.setAttribute("viewBox", "0 0 10 10");
    marker.setAttribute("refX", "8");
    marker.setAttribute("refY", "5");
    marker.setAttribute("markerWidth", "6");
    marker.setAttribute("markerHeight", "6");
    marker.setAttribute("orient", "auto-start-reverse");
    const poly = document.createElementNS(SVG_NS, "path");
    poly.setAttribute("d", "M 0 1.5 L 9 5 L 0 8.5 z");
    poly.setAttribute("class", cls);
    marker.appendChild(poly);
    defs.appendChild(marker);
  };
  addMarker("pg-arrow", "depgraph-arrow");
  addMarker("pg-arrow-caller", "procgraph-arrow-caller");
  addMarker("pg-arrow-callee", "procgraph-arrow-callee");
  addMarker("pg-arrow-cycle", "depgraph-arrow-cycle");
  svg.appendChild(defs);

  // Isolated procedures band divider and heading.
  if (filtered.isolatedNodes.length > 0 && layout.isolatedHeadingY !== null) {
    const isoGroup = document.createElementNS(SVG_NS, "g");
    isoGroup.setAttribute("data-layer", "isolated-header");
    if (layout.isolatedDividerY !== null) {
      const line = document.createElementNS(SVG_NS, "line");
      line.setAttribute("x1", "20");
      line.setAttribute("x2", String(width - 20));
      line.setAttribute("y1", String(layout.isolatedDividerY));
      line.setAttribute("y2", String(layout.isolatedDividerY));
      line.setAttribute("class", "procgraph-iso-divider");
      isoGroup.appendChild(line);
    }
    const heading = document.createElementNS(SVG_NS, "text");
    heading.setAttribute("x", "28");
    heading.setAttribute("y", String(layout.isolatedHeadingY));
    heading.setAttribute("class", "procgraph-iso-heading");
    heading.textContent = uiT("ui.vbide.depgraph.procIsolatedHeading", {
      count: String(filtered.isolatedNodes.length),
    });
    isoGroup.appendChild(heading);
    svg.appendChild(isoGroup);
  }

  // Edges layer + O(deg) incident lookup for 60 FPS manual node dragging and hover wire tracing.
  const edgeGroup = document.createElementNS(SVG_NS, "g");
  edgeGroup.setAttribute("data-layer", "edges");
  const edgeFrag = document.createDocumentFragment();

  interface EdgeBinding {
    edge: ProcedureGraphEdge;
    pathEl: SVGPathElement;
    routeIndex: number;
  }
  const edgeBindings: EdgeBinding[] = [];
  const incidentByNode = new Map<string, EdgeBinding[]>();
  const registerIncident = (nodeId: string, binding: EdgeBinding): void => {
    let list = incidentByNode.get(nodeId);
    if (!list) {
      list = [];
      incidentByNode.set(nodeId, list);
    }
    list.push(binding);
  };

  let backArcCounter = 0;
  let longForwardCounter = 0;
  for (const edge of filtered.edges) {
    const src = posMap.get(edge.from);
    const dst = posMap.get(edge.to);
    if (!src || !dst) continue;
    const dx = dst.x - src.x;
    const dy = dst.y - src.y;
    const isBack = !edge.isSelfLoop && dx <= PROC_NODE_W * 0.55;
    const isLongFlatForward = !edge.isSelfLoop && dx > PROC_NODE_W * 2 + 100 && Math.abs(dy) < 22;
    const routeIdx = isBack ? backArcCounter++ : isLongFlatForward ? longForwardCounter++ : 0;

    const path = document.createElementNS(SVG_NS, "path");
    path.setAttribute(
      "d",
      buildProcedureEdgePath(src, dst, PROC_NODE_W, PROC_NODE_H, edge.isSelfLoop, routeIdx),
    );
    path.setAttribute("fill", "none");
    path.setAttribute("data-edge-id", `${domProcKey(edge.from)}->${domProcKey(edge.to)}`);
    path.setAttribute("data-from", domProcKey(edge.from));
    path.setAttribute("data-to", domProcKey(edge.to));
    path.setAttribute("data-cycle", edge.inCycle ? "1" : "0");
    path.setAttribute(
      "class",
      edge.inCycle ? "depgraph-edge depgraph-edge-cycle" : "depgraph-edge",
    );
    path.setAttribute("marker-end", edge.inCycle ? "url(#pg-arrow-cycle)" : "url(#pg-arrow)");

    const tip = document.createElementNS(SVG_NS, "title");
    tip.textContent = `${edge.fromModule}.${edge.fromProcedure} \u2192 ${edge.toModule}.${edge.toProcedure} (${edge.callCount})`;
    path.appendChild(tip);

    edgeFrag.appendChild(path);
    const binding: EdgeBinding = { edge, pathEl: path, routeIndex: routeIdx };
    edgeBindings.push(binding);
    registerIncident(edge.from, binding);
    if (edge.to !== edge.from) {
      registerIncident(edge.to, binding);
    }
  }
  edgeGroup.appendChild(edgeFrag);
  svg.appendChild(edgeGroup);

  // Nodes layer with batched construction and single-delegated interaction handlers
  // (avoids allocating ~8 closures per node on 1,200+ procedure workbooks).
  const nodeGroup = document.createElementNS(SVG_NS, "g");
  nodeGroup.setAttribute("data-layer", "nodes");
  const nodeFrag = document.createDocumentFragment();
  const nodeElById = new Map<string, SVGGElement>();
  const nodeByDomKey = new Map<string, ProcedureGraphNode>();
  const connectedIdSet = new Set(filtered.connectedNodes.map((n) => n.id));

  for (const node of filtered.nodes) {
    const p = posMap.get(node.id);
    if (!p) continue;

    const dKey = domProcKey(node.id);
    nodeByDomKey.set(dKey, node);

    const g = document.createElementNS(SVG_NS, "g");
    const colorSlot = visibleColorSlot.get(node.module.toLowerCase()) ?? node.moduleColorIndex;
    const cls = ["depgraph-node", "procgraph-node", `procgraph-mod-${colorSlot}`];
    if (node.inCycle) cls.push("depgraph-node-cycle");
    if (node.isIsolated || !connectedIdSet.has(node.id)) {
      cls.push("depgraph-node-isolated");
    }
    g.setAttribute("class", cls.join(" "));
    g.setAttribute("transform", `translate(${p.x}, ${p.y})`);
    g.setAttribute("data-proc-id", dKey);
    g.setAttribute("data-module", node.module);
    g.setAttribute("data-proc", node.name);
    g.setAttribute("tabindex", "0");
    g.setAttribute("role", "button");
    g.setAttribute("aria-label", `${node.name} [${node.module}]`);

    // Unified semi-opaque backing mask (+2px halo) matching Modules tab so passing wires
    // stay subtly traceable without obscuring node labels across any theme.
    const bgRect = document.createElementNS(SVG_NS, "rect");
    bgRect.setAttribute("class", "depgraph-node-bg");
    bgRect.setAttribute("x", String(-PROC_NODE_W / 2 - 2));
    bgRect.setAttribute("y", String(-PROC_NODE_H / 2 - 2));
    bgRect.setAttribute("width", String(PROC_NODE_W + 4));
    bgRect.setAttribute("height", String(PROC_NODE_H + 4));
    bgRect.setAttribute("rx", "7");

    const rect = document.createElementNS(SVG_NS, "rect");
    rect.setAttribute("class", "depgraph-node-card");
    rect.setAttribute("x", String(-PROC_NODE_W / 2));
    rect.setAttribute("y", String(-PROC_NODE_H / 2));
    rect.setAttribute("width", String(PROC_NODE_W));
    rect.setAttribute("height", String(PROC_NODE_H));
    rect.setAttribute("rx", "6");

    const { procText, modText } = formatProcNodeLabels(node.name, node.module);
    const label = document.createElementNS(SVG_NS, "text");
    label.setAttribute("text-anchor", "middle");
    label.setAttribute("dominant-baseline", "central");

    const nameSpan = document.createElementNS(SVG_NS, "tspan");
    nameSpan.setAttribute("class", "procgraph-name");
    nameSpan.textContent = procText;

    const modSpan = document.createElementNS(SVG_NS, "tspan");
    modSpan.setAttribute("class", "procgraph-mod-tag");
    modSpan.textContent = ` ${modText}`;

    label.append(nameSpan, modSpan);

    const tip = document.createElementNS(SVG_NS, "title");
    tip.textContent = uiT("ui.vbide.depgraph.procTooltip", {
      module: node.module,
      procedure: node.name,
      kind: node.kind,
      line: String(node.line),
      incoming: String(node.inDegree),
      outgoing: String(node.outDegree),
    });

    g.append(bgRect, rect, label, tip);
    nodeFrag.appendChild(g);
    nodeElById.set(node.id, g);
  }
  nodeGroup.appendChild(nodeFrag);
  svg.appendChild(nodeGroup);

  // ---- Delegated Drag, Click, Context Menu, Keyboard, and O(deg) Hover Wire Tracing ----

  const resolveNodeTarget = (
    target: EventTarget | null,
  ): { g: SVGGElement; node: ProcedureGraphNode; dKey: string } | null => {
    const g =
      target instanceof Element ? (target.closest("g.procgraph-node") as SVGGElement | null) : null;
    if (!g) return null;
    const dKey = g.getAttribute("data-proc-id");
    if (!dKey) return null;
    const node = nodeByDomKey.get(dKey);
    return node ? { g, node, dKey } : null;
  };

  let activeDrag: {
    node: ProcedureGraphNode;
    g: SVGGElement;
    dKey: string;
    pointerId: number;
    moved: boolean;
    startClientX: number;
    startClientY: number;
    startNodeX: number;
    startNodeY: number;
    latestClientX: number;
    latestClientY: number;
  } | null = null;
  let dragRaf: number | null = null;
  let suppressClickDomKey: string | null = null;

  let hoveredNodeId: string | null = null;
  const setHoveredNode = (nextId: string | null): void => {
    if (hoveredNodeId === nextId) return;
    if (hoveredNodeId) {
      for (const b of incidentByNode.get(hoveredNodeId) ?? []) {
        b.pathEl.classList.remove("depgraph-edge-hover");
      }
    }
    hoveredNodeId = nextId;
    if (hoveredNodeId) {
      for (const b of incidentByNode.get(hoveredNodeId) ?? []) {
        b.pathEl.classList.add("depgraph-edge-hover");
      }
    }
  };

  nodeGroup.addEventListener("pointerover", (e) => {
    const hit = resolveNodeTarget(e.target);
    setHoveredNode(hit ? hit.node.id : null);
  });
  nodeGroup.addEventListener("pointerout", (e) => {
    const nextHit = resolveNodeTarget(e.relatedTarget);
    setHoveredNode(nextHit ? nextHit.node.id : null);
  });
  nodeGroup.addEventListener("pointerleave", () => setHoveredNode(null));

  nodeGroup.addEventListener("pointerdown", (e) => {
    if (e.button !== 0) return;
    const hit = resolveNodeTarget(e.target);
    if (!hit) return;
    e.preventDefault();
    e.stopPropagation();
    const cur = posMap.get(hit.node.id);
    if (!cur) return;
    activeDrag = {
      node: hit.node,
      g: hit.g,
      dKey: hit.dKey,
      pointerId: e.pointerId,
      moved: false,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startNodeX: cur.x,
      startNodeY: cur.y,
      latestClientX: e.clientX,
      latestClientY: e.clientY,
    };
  });

  const applyPendingNodeDrag = (): void => {
    dragRaf = null;
    if (!activeDrag || !activeDrag.moved) return;
    const dxClient = activeDrag.latestClientX - activeDrag.startClientX;
    const dyClient = activeDrag.latestClientY - activeDrag.startClientY;
    const z = Math.max(0.1, options.getZoom());
    const nx = Math.round(Math.max(PROC_NODE_W / 2 + 12, activeDrag.startNodeX + dxClient / z));
    const ny = Math.round(Math.max(PROC_NODE_H / 2 + 12, activeDrag.startNodeY + dyClient / z));
    const nextPos = { x: nx, y: ny };
    posMap.set(activeDrag.node.id, nextPos);
    activeDrag.g.setAttribute("transform", `translate(${nx}, ${ny})`);

    // Update only incident edges in O(deg).
    for (const b of incidentByNode.get(activeDrag.node.id) ?? []) {
      const src = posMap.get(b.edge.from);
      const dst = posMap.get(b.edge.to);
      if (!src || !dst) continue;
      b.pathEl.setAttribute(
        "d",
        buildProcedureEdgePath(src, dst, PROC_NODE_W, PROC_NODE_H, b.edge.isSelfLoop, b.routeIndex),
      );
    }

    // Expand SVG bounds dynamically if dragged past current right/bottom edge.
    const neededW = Math.ceil(nx + PROC_NODE_W / 2 + 32);
    const neededH = Math.ceil(ny + PROC_NODE_H / 2 + 32);
    if (neededW > width || neededH > height) {
      width = Math.max(width, neededW);
      height = Math.max(height, neededH);
      svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
      svg.setAttribute("width", String(width));
      svg.setAttribute("height", String(height));
      svg.style.width = `${Math.round(width * z)}px`;
      svg.style.height = `${Math.round(height * z)}px`;
    }
  };

  nodeGroup.addEventListener("pointermove", (e) => {
    if (!activeDrag) return;
    activeDrag.latestClientX = e.clientX;
    activeDrag.latestClientY = e.clientY;
    if (!activeDrag.moved) {
      const dxClient = e.clientX - activeDrag.startClientX;
      const dyClient = e.clientY - activeDrag.startClientY;
      if (Math.hypot(dxClient, dyClient) <= 4) return;
      activeDrag.moved = true;
      activeDrag.g.classList.add("procgraph-node-dragging");
      nodeGroup.appendChild(activeDrag.g);
      try {
        activeDrag.g.setPointerCapture(activeDrag.pointerId);
      } catch {
        // Ignore if pointer capture is unavailable.
      }
    }
    if (dragRaf === null) {
      dragRaf = requestAnimationFrame(applyPendingNodeDrag);
    }
  });

  const finishDrag = (e: PointerEvent): void => {
    if (!activeDrag) return;
    if (dragRaf !== null) {
      cancelAnimationFrame(dragRaf);
      dragRaf = null;
    }
    if (activeDrag.moved) {
      applyPendingNodeDrag();
    }
    const finished = activeDrag;
    activeDrag = null;
    finished.g.classList.remove("procgraph-node-dragging");
    try {
      if (finished.g.hasPointerCapture(e.pointerId)) {
        finished.g.releasePointerCapture(e.pointerId);
      }
    } catch {
      // Ignore.
    }
    if (finished.moved) {
      const draggedKey = finished.dKey;
      suppressClickDomKey = draggedKey;
      window.setTimeout(() => {
        if (suppressClickDomKey === draggedKey) {
          suppressClickDomKey = null;
        }
      }, 0);
      const finalPos = posMap.get(finished.node.id);
      if (finalPos) {
        handlers.onNodeDragged(finished.node.id, finalPos, width, height);
      }
    }
  };
  nodeGroup.addEventListener("pointerup", finishDrag);
  nodeGroup.addEventListener("pointercancel", finishDrag);

  nodeGroup.addEventListener("click", (e) => {
    const hit = resolveNodeTarget(e.target);
    if (!hit) return;
    e.stopPropagation();
    if (suppressClickDomKey === hit.dKey) {
      suppressClickDomKey = null;
      return;
    }
    suppressClickDomKey = null;
    handlers.onSelectProc(hit.node, e.detail);
  });

  nodeGroup.addEventListener("dblclick", (e) => {
    const hit = resolveNodeTarget(e.target);
    if (!hit) return;
    e.stopPropagation();
    handlers.onOpenProc(hit.node);
  });

  nodeGroup.addEventListener("contextmenu", (e) => {
    const hit = resolveNodeTarget(e.target);
    if (!hit) return;
    e.preventDefault();
    e.stopPropagation();
    handlers.onContextMenu(hit.node, e);
  });

  nodeGroup.addEventListener("keydown", (e) => {
    const hit = resolveNodeTarget(e.target);
    if (!hit) return;
    if (e.key === "Enter") {
      e.preventDefault();
      handlers.onOpenProc(hit.node);
    } else if (e.key === " ") {
      e.preventDefault();
      handlers.onSelectProc(hit.node, 1);
    }
  });

  const showHop2Dash = options.scope === "2-hop";

  const applyFlowHighlight = (flow: ProcedureFlowHighlight | null): void => {
    const hasFocus = flow !== null;
    svg.classList.toggle("procgraph-has-focus", hasFocus);
    const liftEdges: SVGPathElement[] = [];
    let highlightedCount = 0;

    for (const b of edgeBindings) {
      const el = b.pathEl;
      const id = b.edge.id;
      const isCaller = hasFocus && flow.callerEdges.has(id);
      const isCallee = hasFocus && flow.calleeEdges.has(id);
      const isCycle = b.edge.inCycle;
      const isRelevant = !hasFocus || isCaller || isCallee;
      const isDirect =
        hasFocus &&
        (isCaller || isCallee) &&
        (b.edge.from === flow.focusId || b.edge.to === flow.focusId);

      el.classList.toggle("procgraph-edge-caller", isCaller && !isCallee);
      el.classList.toggle("procgraph-edge-callee", isCallee && !isCaller);
      el.classList.toggle("procgraph-edge-both", isCaller && isCallee);
      el.classList.toggle("procgraph-edge-direct", isDirect);
      el.classList.toggle("depgraph-dimmed", hasFocus && !isRelevant);

      if (hasFocus && (isCaller || isCallee)) {
        highlightedCount++;
        el.setAttribute(
          "marker-end",
          isCaller && isCallee
            ? "url(#pg-arrow-cycle)"
            : isCaller
              ? "url(#pg-arrow-caller)"
              : "url(#pg-arrow-callee)",
        );
        liftEdges.push(el);
      } else {
        el.setAttribute("marker-end", isCycle ? "url(#pg-arrow-cycle)" : "url(#pg-arrow)");
      }
    }

    svg.classList.toggle(
      "procgraph-flow-dense",
      hasFocus && highlightedCount >= DENSE_FLOW_EDGE_THRESHOLD,
    );

    // Only reparent highlighted edges above dimmed edges when there is a mix of highlighted and dimmed edges.
    if (liftEdges.length > 0 && liftEdges.length < edgeBindings.length) {
      const liftFrag = document.createDocumentFragment();
      for (const el of liftEdges) {
        liftFrag.appendChild(el);
      }
      edgeGroup.appendChild(liftFrag);
    }

    for (const [id, el] of nodeElById) {
      const isSelected = hasFocus && flow.focusId === id;
      const isBoth = hasFocus && flow.both.has(id);
      const isCaller = hasFocus && !isBoth && flow.callers.has(id);
      const isCallee = hasFocus && !isBoth && flow.callees.has(id);
      const isRelevant = !hasFocus || isSelected || isBoth || isCaller || isCallee;

      el.classList.toggle("procgraph-node-selected", isSelected);
      el.classList.toggle("procgraph-node-caller", isCaller);
      el.classList.toggle("procgraph-node-callee", isCallee);
      el.classList.toggle("procgraph-node-both", isBoth);
      el.classList.toggle(
        "depgraph-node-hop2",
        hasFocus && showHop2Dash && !isSelected && (flow.distances.get(id) ?? 0) >= 2,
      );
      el.classList.toggle("depgraph-dimmed", hasFocus && !isRelevant);
    }
  };

  applyFlowHighlight(filtered.flow);

  return { svg, width, height, effectiveColorByModule, applyFlowHighlight, posMap };
}
