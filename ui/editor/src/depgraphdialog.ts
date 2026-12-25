/*
 * Module Dependency Graph modal: renders an interactive SVG architecture map of all
 * modules in the project, highlighting circular dependencies (SCCs), hub modules, and
 * isolated modules, with click-to-open navigation and Mermaid/SVG export.
 */

import {
  formatDependencyGraphMermaid,
  type ModuleDependencyGraph,
  type ModuleDependencyNode,
} from "./callgraph.js";
import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import { openModal } from "./modal.js";

export interface DepGraphDialogHost {
  navigate(module: string, line: number, project: string | null): void;
}

const SVG_NS = "http://www.w3.org/2000/svg";

function buildGraphSvg(
  graph: ModuleDependencyGraph,
  filter: string,
  cyclesOnly: boolean,
  onSelectModule: (node: ModuleDependencyNode) => void,
): SVGSVGElement {
  const q = filter.trim().toLowerCase();
  const visibleNodes = graph.nodes.filter((n) => {
    if (cyclesOnly && !n.inCycle) return false;
    if (q && !n.module.toLowerCase().includes(q)) return false;
    return true;
  });
  const visibleSet = new Set(visibleNodes.map((n) => n.module));
  const visibleEdges = graph.edges.filter(
    (e) => visibleSet.has(e.from) && visibleSet.has(e.to) && (!cyclesOnly || e.inCycle),
  );

  // Scale viewport circumference with node count so 15-40+ modules never overlap.
  const n = visibleNodes.length;
  const minPerimeter = n * 140;
  const dynamicRadius = Math.max(110, Math.ceil(minPerimeter / (2 * Math.PI)));
  const width = Math.max(680, dynamicRadius * 2 + 200);
  const height = Math.max(300, Math.min(760, dynamicRadius * 1.45 + 120));
  const svg = document.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svg.setAttribute("class", "depgraph-svg");
  svg.setAttribute("role", "img");
  svg.setAttribute("aria-label", uiT("ui.vbide.depgraph.title"));

  if (n === 0) {
    return svg;
  }

  const defs = document.createElementNS(SVG_NS, "defs");
  for (const [id, cls] of [
    ["dg-arrow", "depgraph-arrow"],
    ["dg-arrow-cycle", "depgraph-arrow-cycle"],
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

  // Circular layout centered in viewport for clean readability with up to ~30 modules.
  const cx = width / 2;
  const cy = height / 2;
  const rx = Math.max(120, width / 2 - 96);
  const ry = Math.max(90, height / 2 - 44);
  const pos = new Map<string, { x: number; y: number }>();
  visibleNodes.forEach((node, idx) => {
    const angle = (2 * Math.PI * idx) / n - Math.PI / 2;
    const x = n === 1 ? cx : cx + rx * Math.cos(angle);
    const y = n === 1 ? cy : cy + ry * Math.sin(angle);
    pos.set(node.module, { x, y });
  });

  // Draw edges first so nodes sit cleanly on top.
  for (const edge of visibleEdges) {
    const a = pos.get(edge.from);
    const b = pos.get(edge.to);
    if (!a || !b) continue;
    const dx = b.x - a.x;
    const dy = b.y - a.y;
    const dist = Math.hypot(dx, dy) || 1;
    const padStart = 44;
    const padEnd = 52;
    const x1 = a.x + (dx / dist) * Math.min(padStart, dist / 3);
    const y1 = a.y + (dy / dist) * Math.min(padStart, dist / 3);
    const x2 = b.x - (dx / dist) * Math.min(padEnd, dist / 3);
    const y2 = b.y - (dy / dist) * Math.min(padEnd, dist / 3);

    const line = document.createElementNS(SVG_NS, "line");
    line.setAttribute("x1", x1.toFixed(1));
    line.setAttribute("y1", y1.toFixed(1));
    line.setAttribute("x2", x2.toFixed(1));
    line.setAttribute("y2", y2.toFixed(1));
    line.setAttribute(
      "class",
      edge.inCycle ? "depgraph-edge depgraph-edge-cycle" : "depgraph-edge",
    );
    line.setAttribute("marker-end", edge.inCycle ? "url(#dg-arrow-cycle)" : "url(#dg-arrow)");

    const title = document.createElementNS(SVG_NS, "title");
    title.textContent = `${edge.from} -> ${edge.to} (${edge.callCount})`;
    line.appendChild(title);
    svg.appendChild(line);
  }

  // Draw module nodes.
  for (const node of visibleNodes) {
    const p = pos.get(node.module)!;
    const g = document.createElementNS(SVG_NS, "g");
    const cls = [
      "depgraph-node",
      node.inCycle ? "depgraph-node-cycle" : "",
      node.isHub ? "depgraph-node-hub" : "",
      node.isIsolated ? "depgraph-node-isolated" : "",
    ]
      .filter(Boolean)
      .join(" ");
    g.setAttribute("class", cls);
    g.setAttribute("transform", `translate(${p.x.toFixed(1)}, ${p.y.toFixed(1)})`);
    g.setAttribute("tabindex", "0");
    g.setAttribute("role", "button");
    g.addEventListener("click", () => onSelectModule(node));
    g.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        onSelectModule(node);
      }
    });

    const rect = document.createElementNS(SVG_NS, "rect");
    rect.setAttribute("x", "-62");
    rect.setAttribute("y", "-16");
    rect.setAttribute("width", "124");
    rect.setAttribute("height", "32");
    rect.setAttribute("rx", "6");

    const label = document.createElementNS(SVG_NS, "text");
    label.setAttribute("text-anchor", "middle");
    label.setAttribute("dominant-baseline", "central");
    const trimmed = node.module.length > 15 ? `${node.module.slice(0, 14)}...` : node.module;
    label.textContent = trimmed;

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

  return svg;
}

export function openDepGraphDialog(graph: ModuleDependencyGraph, host: DepGraphDialogHost): void {
  const { card, dismiss } = openModal({
    backdropId: "depgraph-backdrop",
    cardId: "depgraph-card",
    label: uiT("ui.vbide.depgraph.title"),
  });

  const head = document.createElement("div");
  head.className = "modal-head";
  const title = document.createElement("h2");
  title.className = "health-title";
  title.textContent = uiT("ui.vbide.depgraph.title");

  const close = document.createElement("button");
  close.type = "button";
  close.id = "depgraph-close";
  close.className = "toolbar-button";
  close.dataset.sf = "xl-toolbar-btn";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.tabs.menuClose"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", () => dismiss());
  head.append(title, close);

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
  filterInput.dataset.sf = "xl-field";
  filterInput.placeholder = uiT("ui.vbide.depgraph.filterPlaceholder");

  const cyclesLabel = document.createElement("label");
  cyclesLabel.className = "depgraph-check";
  const cyclesBox = document.createElement("input");
  cyclesBox.type = "checkbox";
  cyclesBox.id = "depgraph-cycles-only";
  const cyclesText = document.createElement("span");
  cyclesText.textContent = uiT("ui.vbide.depgraph.cyclesOnly");
  cyclesLabel.append(cyclesBox, cyclesText);

  const copyMermaidBtn = document.createElement("button");
  copyMermaidBtn.type = "button";
  copyMermaidBtn.id = "depgraph-copy-mermaid";
  copyMermaidBtn.className = "toolbar-button";
  copyMermaidBtn.dataset.sf = "xl-btn";
  copyMermaidBtn.textContent = uiT("ui.vbide.depgraph.copyMermaid");
  copyMermaidBtn.addEventListener("click", () => {
    const mermaid = formatDependencyGraphMermaid(graph);
    void navigator.clipboard?.writeText(mermaid).catch(() => {});
    copyMermaidBtn.textContent = uiT("ui.vbide.depgraph.copied");
    setTimeout(() => {
      copyMermaidBtn.textContent = uiT("ui.vbide.depgraph.copyMermaid");
    }, 1400);
  });

  controls.append(filterInput, cyclesLabel, copyMermaidBtn);

  const stage = document.createElement("div");
  stage.id = "depgraph-stage";
  stage.className = "depgraph-stage";

  const rerender = (): void => {
    const svg = buildGraphSvg(graph, filterInput.value, cyclesBox.checked, (node) => {
      dismiss();
      host.navigate(node.module, 1, node.project);
    });
    stage.replaceChildren(svg);
  };

  filterInput.addEventListener("input", rerender);
  cyclesBox.addEventListener("change", rerender);
  rerender();

  const foot = document.createElement("div");
  foot.className = "health-foot";
  const doneBtn = document.createElement("button");
  doneBtn.type = "button";
  doneBtn.className = "toolbar-button";
  doneBtn.dataset.sf = "xl-btn primary";
  doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");
  doneBtn.addEventListener("click", () => dismiss());
  foot.appendChild(doneBtn);

  card.append(head, summary, controls, stage, foot);
}
