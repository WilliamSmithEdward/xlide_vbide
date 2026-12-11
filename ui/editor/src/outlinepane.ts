/*
 * Dedicated dockable Outline pane for the active VBA module.
 *
 * Shows the active module's full symbol hierarchy (procedures, properties, enums + members,
 * UDTs + fields, events, declares, module constants, module variables, and procedure parameters
 * with ByVal/ByRef/Optional/ParamArray/defaults and locals) using matching Codicons and
 * color-coded visibility padlocks.
 *
 * Supports:
 *   - Sort: As in code, By name, By kind, By visibility
 *   - Live substring filter across names, kinds, and details
 *   - Cursor-follow highlighting + automatic expansion of the active member (governed by the
 *     `outlineAutoExpand` setting, collapsing only the previously auto-expanded sibling so
 *     manually expanded nodes stay open)
 *   - Lookahead auto-scroll keeping expanded children and upcoming siblings visible
 *   - Keyboard navigation (Up/Down/Left/Right/Enter) and context menu
 */

import { showContextMenu, type ContextMenuItem } from "./contextmenu.js";
import type { ExplorerProcedure } from "./explorer.js";
import { memberGlyphElement, scrollRowWithLookahead } from "./membericons.js";
import { orderMembers, type MemberSort } from "./memberorder.js";
import { currentSettings, onSettingsApplied } from "./settings.js";

export interface OutlinePaneHandlers {
  navigate(module: string, line: number, project?: string): void;
}

export interface OutlinePaneSnapshot {
  module: string | null;
  project: string | null;
  sort: MemberSort;
  filter: string;
  count: number;
  expanded: string[];
  activeKey: string | null;
}

function symbolKeyOf(entry: ExplorerProcedure, parentKey?: string): string {
  const self = `${entry.kind}:${entry.name.toLowerCase()}@${entry.line}`;
  return parentKey ? `${parentKey}/${self}` : self;
}

export class OutlinePane {
  private readonly actions: HTMLElement;
  private readonly list: HTMLElement;
  private readonly handlers: OutlinePaneHandlers;

  private sortSelect!: HTMLSelectElement;
  private filterInput!: HTMLInputElement;
  private moduleLabel!: HTMLSpanElement;

  private moduleName: string | null = null;
  private projectName: string | null = null;
  private symbols: ExplorerProcedure[] = [];
  private sort: MemberSort = loadOutlineSort();
  private filter = "";
  private caretLine = 0;

  /** Keys manually expanded by the developer (preserved across caret moves). */
  private readonly manualExpanded = new Set<string>();
  /** The single top-level key currently auto-expanded by cursor-follow. */
  private autoExpandedKey: string | null = null;
  /** The active symbol key (top-level or child) matching `caretLine`. */
  private activeKey: string | null = null;

  constructor(actions: HTMLElement, list: HTMLElement, handlers: OutlinePaneHandlers) {
    this.actions = actions;
    this.list = list;
    this.handlers = handlers;

    this.buildToolbar();
    this.list.addEventListener("keydown", (event) => this.onKeyDown(event));
    onSettingsApplied((settings) => {
      if (!settings.outlineAutoExpand && this.autoExpandedKey !== null) {
        this.autoExpandedKey = null;
        this.render();
      }
    });
    this.render();
  }

  private buildToolbar(): void {
    this.actions.textContent = "";

    const sort = document.createElement("select");
    sort.id = "outline-sort";
    sort.className = "outline-select";
    sort.setAttribute("aria-label", "Sort outline symbols");
    sort.title = "Sort outline symbols";
    for (const [value, label] of [
      ["code", "As in code"],
      ["name", "By name"],
      ["kind", "By kind"],
      ["visibility", "By visibility"],
    ] as const) {
      const opt = document.createElement("option");
      opt.value = value;
      opt.textContent = label;
      sort.appendChild(opt);
    }
    sort.value = this.sort;
    sort.addEventListener("change", () => {
      this.sort = sort.value as MemberSort;
      saveOutlineSort(this.sort);
      this.render();
    });
    this.sortSelect = sort;

    const filter = document.createElement("input");
    filter.id = "outline-filter";
    filter.type = "search";
    filter.className = "outline-filter";
    filter.placeholder = "Filter...";
    filter.setAttribute("aria-label", "Filter outline symbols");
    filter.addEventListener("input", () => {
      this.filter = filter.value.trim();
      this.render();
    });
    filter.addEventListener("keydown", (event) => {
      if (event.key === "Escape" && filter.value.length > 0) {
        event.preventDefault();
        filter.value = "";
        this.filter = "";
        this.render();
      } else if (event.key === "ArrowDown") {
        const first = this.list.querySelector<HTMLElement>(".outline-row");
        if (first) {
          event.preventDefault();
          first.focus();
        }
      } else if (event.key === "Enter") {
        const first = this.list.querySelector<HTMLElement>(".outline-row");
        if (first) {
          event.preventDefault();
          first.click();
        }
      }
    });
    this.filterInput = filter;

    const expandAll = document.createElement("button");
    expandAll.type = "button";
    expandAll.id = "outline-expand-all";
    expandAll.className = "outline-icon-btn";
    expandAll.title = "Expand All";
    expandAll.setAttribute("aria-label", "Expand All");
    expandAll.innerHTML = '<span class="codicon codicon-expand-all" aria-hidden="true"></span>';
    expandAll.addEventListener("click", () => this.expandAll());

    const collapseAll = document.createElement("button");
    collapseAll.type = "button";
    collapseAll.id = "outline-collapse-all";
    collapseAll.className = "outline-icon-btn";
    collapseAll.title = "Collapse All";
    collapseAll.setAttribute("aria-label", "Collapse All");
    collapseAll.innerHTML = '<span class="codicon codicon-collapse-all" aria-hidden="true"></span>';
    collapseAll.addEventListener("click", () => this.collapseAll());

    const modLabel = document.createElement("span");
    modLabel.id = "outline-module";
    modLabel.className = "outline-module";
    this.moduleLabel = modLabel;

    this.actions.append(sort, filter, expandAll, collapseAll, modLabel);
  }

  /** Updates the displayed module and its symbol tree. */
  setOutline(moduleName: string | null, projectName: string | null, symbols: ExplorerProcedure[]): void {
    const moduleChanged = moduleName !== this.moduleName || projectName !== this.projectName;
    this.moduleName = moduleName;
    this.projectName = projectName;
    this.symbols = symbols;
    if (moduleChanged) {
      this.manualExpanded.clear();
      this.autoExpandedKey = null;
      this.activeKey = null;
      this.caretLine = 0;
    }
    this.moduleLabel.textContent = moduleName ?? "";
    this.render();
  }

  /** Updates cursor-follow highlight, auto-expansion, and lookahead scroll for the given 1-based line. */
  setCaretLine(moduleName: string | null, projectName: string | null, line: number): void {
    if (!moduleName || moduleName !== this.moduleName
      || (projectName !== null && this.projectName !== null && projectName.toLowerCase() !== this.projectName.toLowerCase())) {
      return;
    }
    if (line === this.caretLine && this.activeKey !== null) {
      return;
    }
    this.caretLine = line;

    const match = this.findSymbolAtLine(line);
    const nextActiveKey = match?.childKey ?? match?.topKey ?? null;
    const nextAutoExpand = currentSettings().outlineAutoExpand && match && match.hasChildren
      ? match.topKey
      : null;

    const expansionChanged = nextAutoExpand !== this.autoExpandedKey;
    const activeChanged = nextActiveKey !== this.activeKey;
    this.autoExpandedKey = nextAutoExpand;
    this.activeKey = nextActiveKey;

    if (expansionChanged) {
      this.render();
    } else if (activeChanged) {
      this.syncActiveRowClass();
    }

    if (nextActiveKey && !this.list.matches(":hover")) {
      this.scrollActiveIntoView(match?.topKey ?? nextActiveKey, nextActiveKey);
    }
  }

  setSort(sort: MemberSort): void {
    this.sort = sort;
    saveOutlineSort(sort);
    this.sortSelect.value = sort;
    this.render();
  }

  expandAll(): void {
    for (const sym of this.symbols) {
      if (sym.children && sym.children.length > 0) {
        this.manualExpanded.add(symbolKeyOf(sym));
      }
    }
    this.render();
  }

  collapseAll(): void {
    this.manualExpanded.clear();
    this.autoExpandedKey = null;
    this.render();
  }

  focusFilter(): void {
    this.filterInput.focus();
    this.filterInput.select();
  }

  snapshot(): OutlinePaneSnapshot {
    const expanded = new Set(this.manualExpanded);
    if (this.autoExpandedKey) {
      expanded.add(this.autoExpandedKey);
    }
    return {
      module: this.moduleName,
      project: this.projectName,
      sort: this.sort,
      filter: this.filter,
      count: this.symbols.length,
      expanded: [...expanded],
      activeKey: this.activeKey,
    };
  }

  private isExpanded(key: string): boolean {
    return this.manualExpanded.has(key) || this.autoExpandedKey === key;
  }

  private findSymbolAtLine(line: number): { topKey: string; childKey: string | null; hasChildren: boolean } | null {
    if (line <= 0) {
      return null;
    }
    let bestTop: ExplorerProcedure | null = null;
    let bestSpan = Number.POSITIVE_INFINITY;
    for (const sym of this.symbols) {
      const end = sym.endLine ?? sym.line;
      if (line >= sym.line && line <= end) {
        const span = end - sym.line;
        if (span <= bestSpan) {
          bestSpan = span;
          bestTop = sym;
        }
      }
    }
    if (!bestTop) {
      return null;
    }
    const topKey = symbolKeyOf(bestTop);
    const children = bestTop.children ?? [];
    let childKey: string | null = null;
    for (const child of children) {
      const childEnd = child.endLine ?? child.line;
      if (line >= child.line && line <= childEnd) {
        childKey = symbolKeyOf(child, topKey);
        break;
      }
    }
    return { topKey, childKey, hasChildren: children.length > 0 };
  }

  private matchesFilter(sym: ExplorerProcedure, needle: string): boolean {
    if (!needle) {
      return true;
    }
    if (sym.name.toLowerCase().includes(needle)
      || sym.kind.toLowerCase().includes(needle)
      || (sym.detail ?? "").toLowerCase().includes(needle)) {
      return true;
    }
    return (sym.children ?? []).some((child) => this.matchesFilter(child, needle));
  }

  private render(): void {
    const scrollTop = this.list.scrollTop;
    this.list.textContent = "";

    if (!this.moduleName) {
      const empty = document.createElement("div");
      empty.className = "outline-empty";
      empty.textContent = "Open a module to inspect its symbols.";
      this.list.appendChild(empty);
      return;
    }

    const needle = this.filter.toLowerCase();
    const ordered = orderMembers(this.symbols, this.sort);
    const visible = needle ? ordered.filter((sym) => this.matchesFilter(sym, needle)) : ordered;

    this.moduleLabel.textContent = needle
      ? `${visible.length}/${this.symbols.length}`
      : (this.moduleName ?? "");

    if (visible.length === 0) {
      const empty = document.createElement("div");
      empty.className = "outline-empty";
      empty.textContent = needle
        ? `No symbols matching "${this.filter}".`
        : "No symbols declared in this module.";
      this.list.appendChild(empty);
      return;
    }

    const frag = document.createDocumentFragment();
    for (const sym of visible) {
      const key = symbolKeyOf(sym);
      const children = sym.children ?? [];
      const hasChildren = children.length > 0;
      const expanded = hasChildren && (needle.length > 0 || this.isExpanded(key));

      frag.appendChild(this.makeRow(sym, key, 0, hasChildren, expanded));

      if (expanded) {
        const shownChildren = needle
          ? children.filter((child) => this.matchesFilter(child, needle) || sym.name.toLowerCase().includes(needle))
          : children;
        for (const child of shownChildren) {
          const childKey = symbolKeyOf(child, key);
          frag.appendChild(this.makeRow(child, childKey, 1, false, false, key));
        }
      }
    }

    this.list.appendChild(frag);
    this.list.scrollTop = scrollTop;
  }

  private makeRow(
    sym: ExplorerProcedure,
    key: string,
    depth: number,
    hasChildren: boolean,
    expanded: boolean,
    parentKey?: string,
  ): HTMLElement {
    const row = document.createElement("button");
    row.type = "button";
    const isCurrent = this.activeKey === key;
    row.className = "outline-row" + (depth > 0 ? " outline-child" : "") + (isCurrent ? " current" : "");
    row.setAttribute("role", "treeitem");
    row.dataset.outlineKey = key;
    row.dataset.outlineLine = String(sym.line);
    if (parentKey) {
      row.dataset.outlineParent = parentKey;
    }
    if (hasChildren) {
      row.setAttribute("aria-expanded", String(expanded));
    }
    if (isCurrent) {
      row.setAttribute("aria-current", "location");
    }
    row.style.paddingLeft = `${6 + depth * 14}px`;

    const visPrefix = sym.visibility ? `${sym.visibility} ` : "";
    const detailText = sym.detail ? ` ${sym.detail}` : "";
    row.title = `${visPrefix}${sym.kind} ${sym.name}${detailText} (Line ${sym.line})`;

    const twisty = document.createElement("span");
    twisty.className = hasChildren
      ? `outline-twisty codicon codicon-chevron-${expanded ? "down" : "right"}`
      : "outline-twisty outline-twisty-empty";
    twisty.setAttribute("aria-hidden", "true");
    if (hasChildren) {
      twisty.addEventListener("click", (event) => {
        event.stopPropagation();
        this.toggleExpand(key);
      });
    }

    const glyph = memberGlyphElement(sym.kind, sym.visibility);

    const nameEl = document.createElement("span");
    nameEl.className = "outline-name";
    nameEl.textContent = sym.name;

    const detailEl = document.createElement("span");
    detailEl.className = "outline-detail";
    detailEl.textContent = sym.detail ?? (depth === 0 ? shortKind(sym.kind) : sym.kind);

    row.append(twisty, glyph, nameEl, detailEl);

    row.addEventListener("click", () => {
      if (this.moduleName) {
        this.handlers.navigate(this.moduleName, sym.line, this.projectName ?? undefined);
      }
    });

    row.addEventListener("dblclick", () => {
      if (hasChildren) {
        this.toggleExpand(key);
      }
    });

    row.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      const items: ContextMenuItem[] = [
        {
          label: "Go To",
          run: () => {
            if (this.moduleName) {
              this.handlers.navigate(this.moduleName, sym.line, this.projectName ?? undefined);
            }
          },
        },
        {
          label: "Copy Name",
          run: () => { void navigator.clipboard?.writeText(sym.name).catch(() => {}); },
        },
        ...(sym.detail
          ? [{
            label: "Copy Signature",
            run: () => {
              const sig = `${sym.visibility ? `${sym.visibility} ` : ""}${sym.kind} ${sym.name}${sym.detail ? ` ${sym.detail}` : ""}`;
              void navigator.clipboard?.writeText(sig).catch(() => {});
            },
          }]
          : []),
        {},
        { label: "Expand All", run: () => this.expandAll() },
        { label: "Collapse All", run: () => this.collapseAll() },
      ];
      showContextMenu(event.clientX, event.clientY, items);
    });

    return row;
  }

  private toggleExpand(key: string): void {
    if (this.isExpanded(key)) {
      this.manualExpanded.delete(key);
      if (this.autoExpandedKey === key) {
        this.autoExpandedKey = null;
      }
    } else {
      this.manualExpanded.add(key);
    }
    this.render();
  }

  private syncActiveRowClass(): void {
    for (const row of this.list.querySelectorAll<HTMLElement>(".outline-row.current")) {
      row.classList.remove("current");
      row.removeAttribute("aria-current");
    }
    if (!this.activeKey) {
      return;
    }
    const target = this.list.querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(this.activeKey)}"]`);
    if (target) {
      target.classList.add("current");
      target.setAttribute("aria-current", "location");
    }
  }

  private scrollActiveIntoView(topKey: string, activeKey: string): void {
    const topEl = this.list.querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(topKey)}"]`);
    const activeEl = activeKey === topKey
      ? topEl
      : this.list.querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(activeKey)}"]`);
    const target = activeEl ?? topEl;
    if (!target) {
      return;
    }
    // Include the last expanded child of the active top-level symbol + 2 lookahead siblings.
    const children = this.list.querySelectorAll<HTMLElement>(`.outline-row[data-outline-parent="${CSS.escape(topKey)}"]`);
    const tailEl = children.length > 0 ? children[children.length - 1] : target;
    scrollRowWithLookahead(this.list, topEl ?? target, tailEl, 2);
  }

  private onKeyDown(event: KeyboardEvent): void {
    const rows = [...this.list.querySelectorAll<HTMLElement>(".outline-row")];
    if (rows.length === 0) {
      return;
    }
    const focused = document.activeElement instanceof HTMLElement ? rows.indexOf(document.activeElement) : -1;
    if (event.key === "ArrowDown") {
      event.preventDefault();
      rows[Math.min(rows.length - 1, focused + 1)]?.focus();
    } else if (event.key === "ArrowUp") {
      event.preventDefault();
      rows[Math.max(0, focused - 1)]?.focus();
    } else if (event.key === "ArrowRight" && focused >= 0) {
      const row = rows[focused]!;
      const key = row.dataset.outlineKey;
      if (key && row.getAttribute("aria-expanded") === "false") {
        event.preventDefault();
        this.toggleExpand(key);
        this.list.querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(key)}"]`)?.focus();
      }
    } else if (event.key === "ArrowLeft" && focused >= 0) {
      const row = rows[focused]!;
      const key = row.dataset.outlineKey;
      if (key && row.getAttribute("aria-expanded") === "true") {
        event.preventDefault();
        this.toggleExpand(key);
        this.list.querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(key)}"]`)?.focus();
      } else if (row.dataset.outlineParent) {
        event.preventDefault();
        this.list.querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(row.dataset.outlineParent)}"]`)?.focus();
      }
    }
  }
}

function shortKind(kind: string): string {
  switch (kind) {
    case "Property Get": return "Get";
    case "Property Let": return "Let";
    case "Property Set": return "Set";
    default: return kind;
  }
}

const OUTLINE_SORT_KEY = "xlide.outlineSort";

function loadOutlineSort(): MemberSort {
  try {
    const raw = localStorage.getItem(OUTLINE_SORT_KEY);
    if (raw === "code" || raw === "name" || raw === "kind" || raw === "visibility") {
      return raw;
    }
  } catch {
    // Storage unavailable in restricted environments.
  }
  return "code";
}

function saveOutlineSort(sort: MemberSort): void {
  try {
    localStorage.setItem(OUTLINE_SORT_KEY, sort);
  } catch {
    // Ignore storage errors.
  }
}
