/*
 * Docked Call Hierarchy pane: displays recursive Incoming Callers and Outgoing Callees
 * trees for any VBA procedure, with cycle badges, entry-point badges, keyboard navigation,
 * and click-to-jump directly to the call site or procedure declaration.
 */

import {
  buildCallHierarchy,
  buildProjectCallGraph,
  type CallGraphModuleInput,
  type CallHierarchyNode,
  type ProjectCallGraph,
} from "./callgraph.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import { wireListKeyboardNav } from "./listnav.js";
import { createPanelEmpty } from "./panelempty.js";

export interface CallHierarchyPaneHost {
  navigate(module: string, line: number, project: string | null): void;
  getModules(): readonly CallGraphModuleInput[];
  getProjectCallGraph?: () => Promise<ProjectCallGraph>;
  openInDependencyGraph?: (module: string, procedure: string, project: string | null) => void;
  focusEditor?: () => void;
}

interface FlatHierarchyRow {
  node: CallHierarchyNode;
  depth: number;
  expanded: boolean;
  key: string;
}

export class CallHierarchyPane {
  private readonly list: HTMLElement;
  private readonly incomingBtn: HTMLButtonElement;
  private readonly outgoingBtn: HTMLButtonElement;
  private readonly refreshBtn: HTMLButtonElement;
  private readonly depGraphBtn: HTMLButtonElement | null;
  private readonly summary: HTMLElement;
  private readonly focusRow: (index: number) => void;

  private targetModule: string | null = null;
  private targetProcedure: string | null = null;
  private direction: "incoming" | "outgoing" = "incoming";
  private rootNode: CallHierarchyNode | null = null;
  private readonly collapsedKeys = new Set<string>();
  private rows: FlatHierarchyRow[] = [];

  constructor(
    root: HTMLElement,
    private readonly host: CallHierarchyPaneHost,
  ) {
    this.list = root.querySelector("#callhierarchy-list") as HTMLElement;
    this.incomingBtn = root.querySelector("#callhierarchy-incoming") as HTMLButtonElement;
    this.outgoingBtn = root.querySelector("#callhierarchy-outgoing") as HTMLButtonElement;
    this.refreshBtn = root.querySelector("#callhierarchy-refresh") as HTMLButtonElement;
    this.depGraphBtn = root.querySelector("#callhierarchy-depgraph") as HTMLButtonElement | null;
    this.summary = root.querySelector("#callhierarchy-summary") as HTMLElement;

    this.incomingBtn.addEventListener("click", () => {
      if (this.direction !== "incoming") {
        this.direction = "incoming";
        this.collapsedKeys.clear();
        this.rebuild();
      }
    });
    this.outgoingBtn.addEventListener("click", () => {
      if (this.direction !== "outgoing") {
        this.direction = "outgoing";
        this.collapsedKeys.clear();
        this.rebuild();
      }
    });
    this.refreshBtn.addEventListener("click", () => this.rebuild());
    this.depGraphBtn?.addEventListener("click", () => {
      if (!this.targetModule || !this.targetProcedure) return;
      this.host.openInDependencyGraph?.(
        this.targetModule,
        this.targetProcedure,
        this.rootNode?.project ?? null,
      );
    });

    onDidChangeUiLanguage(() => this.render());

    this.list.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const toggle = target.closest<HTMLElement>("[data-ch-toggle]");
      if (toggle) {
        const key = toggle.dataset.chToggle!;
        if (this.collapsedKeys.has(key)) this.collapsedKeys.delete(key);
        else this.collapsedKeys.add(key);
        this.render();
        return;
      }
      const row = target.closest<HTMLElement>("[data-ch-i]");
      if (row) {
        this.goTo(Number(row.dataset.chI));
      }
    });

    this.focusRow = wireListKeyboardNav(this.list, {
      indexAttr: "data-ch-i",
      getCount: () => this.rows.length,
      onActivate: (index) => this.goTo(index),
      onEscape: () => this.host.focusEditor?.(),
      onKey: (event, index) => {
        const item = this.rows[index];
        if (!item || item.node.children.length === 0) return false;
        if (event.key === "ArrowRight") {
          this.collapsedKeys.delete(item.key);
          this.render();
          this.focusRow(index);
          return true;
        }
        if (event.key === "ArrowLeft") {
          this.collapsedKeys.add(item.key);
          this.render();
          this.focusRow(index);
          return true;
        }
        return false;
      },
    });

    this.render();
  }

  /** Inspects a target procedure and rebuilds the hierarchy tree. */
  inspect(
    module: string,
    procedure: string,
    direction?: "incoming" | "outgoing",
    precomputedGraph?: ProjectCallGraph,
  ): void {
    this.targetModule = module;
    this.targetProcedure = procedure;
    if (direction) {
      this.direction = direction;
    }
    this.collapsedKeys.clear();
    if (precomputedGraph) {
      this.rootNode = buildCallHierarchy(
        precomputedGraph,
        this.targetModule,
        this.targetProcedure,
        this.direction,
      );
      this.render();
      return;
    }
    this.rebuild();
  }

  rebuild(): void {
    if (!this.targetModule || !this.targetProcedure) {
      this.rootNode = null;
      this.render();
      return;
    }
    const targetMod = this.targetModule;
    const targetProc = this.targetProcedure;
    const dir = this.direction;
    if (this.host.getProjectCallGraph) {
      void this.host.getProjectCallGraph().then((graph) => {
        if (
          this.targetModule !== targetMod ||
          this.targetProcedure !== targetProc ||
          this.direction !== dir
        ) {
          return;
        }
        this.rootNode = buildCallHierarchy(graph, targetMod, targetProc, dir);
        this.render();
      });
      return;
    }
    const graph = buildProjectCallGraph(this.host.getModules());
    this.rootNode = buildCallHierarchy(graph, targetMod, targetProc, dir);
    this.render();
  }

  private goTo(index: number): void {
    const item = this.rows[index];
    if (!item) return;
    const line = item.node.callSiteLine ?? item.node.line;
    this.host.navigate(item.node.module, line, item.node.project);
  }

  private flatten(node: CallHierarchyNode, depth: number, pathKey: string): void {
    const key = `${pathKey}/${node.module}:${node.procedure}:${node.callSiteLine ?? node.line}`;
    const expanded = !this.collapsedKeys.has(key);
    this.rows.push({ node, depth, expanded, key });
    if (expanded) {
      for (const child of node.children) {
        this.flatten(child, depth + 1, key);
      }
    }
  }

  render(): void {
    this.incomingBtn.setAttribute("aria-pressed", String(this.direction === "incoming"));
    this.outgoingBtn.setAttribute("aria-pressed", String(this.direction === "outgoing"));
    this.incomingBtn.classList.toggle("active", this.direction === "incoming");
    this.outgoingBtn.classList.toggle("active", this.direction === "outgoing");
    if (this.depGraphBtn) {
      this.depGraphBtn.disabled = !this.targetModule || !this.targetProcedure;
    }

    this.rows = [];
    if (this.rootNode) {
      this.flatten(this.rootNode, 0, "root");
    }

    const childCount = Math.max(0, this.rows.length - 1);

    if (!this.rootNode) {
      this.summary.textContent = "";
      this.list.replaceChildren(createPanelEmpty(uiT("ui.vbide.callhierarchy.empty")));
      return;
    }

    this.summary.textContent = uiT(
      this.direction === "incoming"
        ? "ui.vbide.callhierarchy.summaryIncoming"
        : "ui.vbide.callhierarchy.summaryOutgoing",
      {
        procedure: `${this.rootNode.module}.${this.rootNode.procedure}`,
        count: String(childCount),
      },
    );

    const fragment = document.createDocumentFragment();
    this.rows.forEach((item, index) => {
      const row = document.createElement("div");
      row.className = "row ch-row";
      row.setAttribute("role", "treeitem");
      row.setAttribute("aria-level", String(item.depth + 1));
      row.tabIndex = 0;
      row.dataset.chI = String(index);
      row.style.paddingInlineStart = `${10 + item.depth * 14}px`;

      const twist = document.createElement("span");
      twist.className = "ch-twist";
      if (item.node.children.length > 0) {
        twist.dataset.chToggle = item.key;
        twist.innerHTML = `<span class="codicon ${item.expanded ? "codicon-chevron-down" : "codicon-chevron-right"}" aria-hidden="true"></span>`;
      }

      const icon = document.createElement("span");
      icon.className = item.node.isCycle
        ? "mark codicon codicon-sync ch-icon-cycle"
        : item.node.isEntryPoint
          ? "mark codicon codicon-play-circle ch-icon-entry"
          : "mark codicon codicon-symbol-method";
      icon.setAttribute("aria-hidden", "true");

      const loc = document.createElement("span");
      loc.className = "ch-loc";
      const lineNum = item.node.callSiteLine ?? item.node.line;
      loc.textContent = `${item.node.module}.${item.node.procedure}:${lineNum}`;

      const badge = document.createElement("span");
      badge.className = "where ch-snippet";
      if (item.node.isCycle) {
        badge.textContent = uiT("ui.vbide.callhierarchy.cycleBadge");
      } else if (item.node.isEntryPoint && item.depth > 0) {
        badge.textContent = uiT("ui.vbide.callhierarchy.entryBadge");
      } else {
        badge.textContent = item.node.snippet;
      }

      row.append(twist, icon, loc, badge);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
  }
}
