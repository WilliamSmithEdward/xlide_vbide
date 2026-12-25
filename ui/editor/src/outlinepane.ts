/*
 * Dedicated dockable Outline pane for the active VBA module.
 *
 * Shows the active module's full symbol hierarchy (procedures, properties, enums + members,
 * UDTs + fields, events, declares, module constants, module variables, and procedure parameters
 * with ByVal/ByRef/Optional/ParamArray/defaults and locals) using matching Codicons and
 * color-coded visibility padlocks.
 */

import { showContextMenu, type ContextMenuItem } from "./contextmenu.js";
import type { ExplorerProcedure } from "./explorer.js";
import { memberGlyphElement, scrollRowWithLookahead } from "./membericons.js";
import { orderMembers, type MemberSort } from "./memberorder.js";
import { isImeComposing, onDidChangeUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { readLocalCache, writeLocalCache } from "./preferences.js";
import { currentSettings, onSettingsApplied } from "./settings.js";

export interface OutlinePaneHandlers {
  navigate(module: string, line: number, project?: string, face?: string): void;
  focusEditor?(): void;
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

interface IndexedSymbol {
  sym: ExplorerProcedure;
  key: string;
  children: { sym: ExplorerProcedure; key: string }[];
}

function appendSymbolFingerprint(parts: string[], symbols: readonly ExplorerProcedure[]): void {
  parts.push(String(symbols.length));
  for (const sym of symbols) {
    parts.push(
      sym.name,
      sym.kind,
      String(sym.line),
      String(sym.endLine ?? ""),
      sym.visibility ?? "",
      sym.detail ?? "",
    );
    if (sym.children && sym.children.length > 0) {
      appendSymbolFingerprint(parts, sym.children);
    } else {
      parts.push("0");
    }
  }
}

function fingerprintOutlineInput(
  moduleName: string | null,
  projectName: string | null,
  face: string | null,
  symbols: readonly ExplorerProcedure[],
): string {
  const parts: string[] = [moduleName ?? "", projectName ?? "", face ?? ""];
  appendSymbolFingerprint(parts, symbols);
  return parts.join("\0");
}

function buildIndexedSymbols(symbols: readonly ExplorerProcedure[]): IndexedSymbol[] {
  const topCounts = new Map<string, number>();
  return symbols.map((sym) => {
    const base = `${sym.kind}:${sym.name.toLowerCase()}`;
    const occ = topCounts.get(base) ?? 0;
    topCounts.set(base, occ + 1);
    const key = occ === 0 ? base : `${base}#${occ}`;

    const childCounts = new Map<string, number>();
    const children = (sym.children ?? []).map((child) => {
      const cBase = `${child.kind}:${child.name.toLowerCase()}`;
      const cOcc = childCounts.get(cBase) ?? 0;
      childCounts.set(cBase, cOcc + 1);
      const cKey = `${key}/${cOcc === 0 ? cBase : `${cBase}#${cOcc}`}`;
      return { sym: child, key: cKey };
    });

    return { sym, key, children };
  });
}

function formatFullSignature(sym: ExplorerProcedure, face?: string | null): string {
  if (face === "pq") {
    return sym.detail ? `${sym.name} = ${sym.detail}` : sym.name;
  }
  const vis = sym.visibility ? `${sym.visibility} ` : "";
  const isCallable =
    sym.kind === "Sub" ||
    sym.kind === "Function" ||
    sym.kind === "Event" ||
    sym.kind === "Declare" ||
    sym.kind.startsWith("Property ");
  if (isCallable) {
    const params = (sym.children ?? [])
      .filter((child) => child.kind === "Parameter")
      .map((param) => formatParamSignature(param));
    const ret = sym.detail ? ` ${sym.detail}` : "";
    return `${vis}${sym.kind} ${sym.name}(${params.join(", ")})${ret}`;
  }
  switch (sym.kind) {
    case "Parameter":
      return formatParamSignature(sym);
    case "Local":
      return `Dim ${sym.name}${sym.detail ? ` ${sym.detail}` : ""}`;
    case "Variable":
      return `${vis || "Dim "}${sym.name}${sym.detail ? ` ${sym.detail}` : ""}`;
    case "Field":
    case "EnumMember":
      return `${sym.name}${sym.detail ? ` ${sym.detail}` : ""}`;
    case "Const":
      return `${vis}Const ${sym.name}${sym.detail ? ` ${sym.detail}` : ""}`;
    default:
      return `${vis}${sym.kind} ${sym.name}${sym.detail ? ` ${sym.detail}` : ""}`;
  }
}

function formatParamSignature(param: ExplorerProcedure): string {
  const detail = param.detail ?? "";
  // Detail from engine/src/outline.ts is e.g. "Optional ByVal As Double = 0.1" or "ByVal As Long".
  const asMatch = /\bAs\b/i.exec(detail);
  const eqMatch = /\s*=\s*/.exec(detail);
  const splitAt = Math.min(
    asMatch ? asMatch.index : detail.length,
    eqMatch ? eqMatch.index : detail.length,
  );
  const modifiers = detail.slice(0, splitAt).trim();
  const tail = detail.slice(splitAt).trim();
  const parts: string[] = [];
  if (modifiers) {
    parts.push(modifiers);
  }
  parts.push(param.name);
  if (tail) {
    parts.push(tail);
  }
  return parts.join(" ");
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
  private moduleFace: string | null = null;
  private symbols: ExplorerProcedure[] = [];
  private indexed: IndexedSymbol[] = [];
  private readonly symbolByKey = new Map<string, ExplorerProcedure>();
  private sort: MemberSort = loadOutlineSort();
  private filter = "";
  private filterTimer: ReturnType<typeof setTimeout> | undefined;
  private caretLine = 0;
  private lastOutlineSig: string | null = null;

  /** Keys manually expanded by the developer (line-independent, preserved across edits). */
  private readonly manualExpanded = new Set<string>();
  /** Keys explicitly collapsed while a filter is active. */
  private readonly filterCollapsed = new Set<string>();
  /** The single top-level key currently auto-expanded by cursor-follow. */
  private autoExpandedKey: string | null = null;
  /** The active symbol key (top-level or child) matching `caretLine`. */
  private activeKey: string | null = null;

  constructor(actions: HTMLElement, list: HTMLElement, handlers: OutlinePaneHandlers) {
    this.actions = actions;
    this.list = list;
    this.handlers = handlers;

    this.buildToolbar();
    this.wireListDelegation();
    this.list.addEventListener("keydown", (event) => this.onKeyDown(event));
    onSettingsApplied((settings) => {
      if (!settings.outlineAutoExpand && this.autoExpandedKey !== null) {
        this.autoExpandedKey = null;
        this.render();
      }
    });
    onDidChangeUiLanguage(() => {
      this.buildToolbar();
      this.render();
    });
    this.render();
  }

  private buildToolbar(): void {
    this.actions.textContent = "";

    const sort = document.createElement("select");
    sort.id = "outline-sort";
    sort.className = "outline-select";
    sort.setAttribute("aria-label", uiT("ui.vbide.outline.sortTitle"));
    sort.title = uiT("ui.vbide.outline.sortTitle");
    for (const [value, key] of [
      ["code", "ui.vbide.explorer.sortCode"],
      ["name", "ui.vbide.explorer.sortName"],
      ["kind", "ui.vbide.explorer.sortKind"],
      ["visibility", "ui.vbide.explorer.sortVisibility"],
    ] as const) {
      const opt = document.createElement("option");
      opt.value = value;
      opt.textContent = uiT(key);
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
    filter.placeholder = uiT("ui.vbide.outline.filterPlaceholder");
    filter.setAttribute("aria-label", uiT("ui.vbide.outline.filterAria"));
    filter.value = this.filter;
    filter.addEventListener("input", () => {
      const next = filter.value.trim();
      clearTimeout(this.filterTimer);
      if (this.symbols.length <= 200 || next.length === 0) {
        this.applyFilter(next);
      } else {
        this.filterTimer = setTimeout(() => this.applyFilter(next), 90);
      }
    });
    filter.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        if (filter.value.length > 0) {
          clearTimeout(this.filterTimer);
          filter.value = "";
          this.applyFilter("");
        } else {
          this.handlers.focusEditor?.();
        }
      } else if (event.key === "ArrowDown") {
        const first = this.list.querySelector<HTMLElement>(".outline-row");
        if (first) {
          event.preventDefault();
          first.focus();
        }
      } else if (event.key === "Enter") {
        clearTimeout(this.filterTimer);
        if (filter.value.trim() !== this.filter) {
          this.applyFilter(filter.value.trim());
        }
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
    expandAll.dataset.sf = "@icon-btn";
    expandAll.title = uiT("ui.vbide.outline.expandAll");
    expandAll.setAttribute("aria-label", uiT("ui.vbide.outline.expandAll"));
    expandAll.innerHTML = '<span class="codicon codicon-expand-all" aria-hidden="true"></span>';
    expandAll.addEventListener("click", () => this.expandAll());

    const collapseAll = document.createElement("button");
    collapseAll.type = "button";
    collapseAll.id = "outline-collapse-all";
    collapseAll.className = "outline-icon-btn";
    collapseAll.dataset.sf = "@icon-btn";
    collapseAll.title = uiT("ui.vbide.outline.collapseAll");
    collapseAll.setAttribute("aria-label", uiT("ui.vbide.outline.collapseAll"));
    collapseAll.innerHTML = '<span class="codicon codicon-collapse-all" aria-hidden="true"></span>';
    collapseAll.addEventListener("click", () => this.collapseAll());

    const modLabel = document.createElement("span");
    modLabel.id = "outline-module";
    modLabel.className = "outline-module";
    modLabel.dataset.sf = "@summary";
    this.moduleLabel = modLabel;

    this.actions.append(sort, filter, expandAll, collapseAll, modLabel);
  }

  private applyFilter(next: string): void {
    this.filter = next;
    this.filterCollapsed.clear();
    this.render();
  }

  private wireListDelegation(): void {
    this.list.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const row = target.closest<HTMLElement>(".outline-row");
      if (!row || !this.list.contains(row)) {
        return;
      }
      const key = row.dataset.outlineKey;
      if (target.closest(".outline-twisty") && key && row.hasAttribute("aria-expanded")) {
        event.stopPropagation();
        this.toggleExpand(key);
        return;
      }
      const line = Number(row.dataset.outlineLine);
      if (this.moduleName && Number.isFinite(line) && line > 0) {
        this.handlers.navigate(
          this.moduleName,
          line,
          this.projectName ?? undefined,
          this.moduleFace ?? undefined,
        );
      }
    });

    this.list.addEventListener("dblclick", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>(".outline-row");
      const key = row?.dataset.outlineKey;
      if (key && row?.hasAttribute("aria-expanded")) {
        this.toggleExpand(key);
      }
    });

    this.list.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      const row = (event.target as HTMLElement).closest<HTMLElement>(".outline-row");
      const key = row?.dataset.outlineKey;
      const sym = key ? this.symbolByKey.get(key) : undefined;
      if (!row || !sym || !key) {
        if (this.symbols.length === 0) {
          return;
        }
        showContextMenu(event.clientX, event.clientY, [
          { label: uiT("ui.vbide.outline.expandAll"), run: () => this.expandAll() },
          { label: uiT("ui.vbide.outline.collapseAll"), run: () => this.collapseAll() },
        ]);
        return;
      }
      const fullSig = formatFullSignature(sym, this.moduleFace);
      const items: ContextMenuItem[] = [
        {
          label: uiT("ui.vbide.common.goTo"),
          run: () => {
            if (this.moduleName) {
              this.handlers.navigate(
                this.moduleName,
                sym.line,
                this.projectName ?? undefined,
                this.moduleFace ?? undefined,
              );
            }
          },
        },
        {
          label: uiT("ui.vbide.common.copyName"),
          run: () => {
            void navigator.clipboard?.writeText(sym.name).catch(() => {});
          },
        },
        {
          label: uiT("ui.vbide.common.copySignature"),
          run: () => {
            void navigator.clipboard?.writeText(fullSig).catch(() => {});
          },
        },
        {},
      ];
      if (row.hasAttribute("aria-expanded")) {
        const isExpanded = row.getAttribute("aria-expanded") === "true";
        items.push({
          label: isExpanded ? uiT("ui.vbide.outline.collapse") : uiT("ui.vbide.outline.expand"),
          run: () => this.toggleExpand(key),
        });
      }
      items.push(
        { label: uiT("ui.vbide.outline.expandAll"), run: () => this.expandAll() },
        { label: uiT("ui.vbide.outline.collapseAll"), run: () => this.collapseAll() },
      );
      showContextMenu(event.clientX, event.clientY, items);
    });
  }

  /** Updates the displayed module and its symbol tree in a single render pass. */
  setOutline(
    moduleName: string | null,
    projectName: string | null,
    symbols: ExplorerProcedure[],
    caretLine?: number,
    face?: string | null,
  ): void {
    const nextFace = face ?? null;
    const nextSig = fingerprintOutlineInput(moduleName, projectName, nextFace, symbols);
    if (nextSig === this.lastOutlineSig) {
      if (caretLine !== undefined && moduleName) {
        this.setCaretLine(moduleName, projectName, caretLine, nextFace);
      }
      return;
    }
    this.lastOutlineSig = nextSig;

    const moduleChanged =
      moduleName !== this.moduleName ||
      projectName !== this.projectName ||
      nextFace !== this.moduleFace;
    this.moduleName = moduleName;
    this.projectName = projectName;
    this.moduleFace = nextFace;
    this.symbols = symbols;
    this.indexed = buildIndexedSymbols(symbols);

    this.symbolByKey.clear();
    const validTopKeys = new Set<string>();
    for (const item of this.indexed) {
      validTopKeys.add(item.key);
      this.symbolByKey.set(item.key, item.sym);
      for (const child of item.children) {
        this.symbolByKey.set(child.key, child.sym);
      }
    }

    if (moduleChanged) {
      this.manualExpanded.clear();
      this.filterCollapsed.clear();
      this.autoExpandedKey = null;
      this.activeKey = null;
      this.caretLine = caretLine ?? 0;
    } else {
      for (const key of this.manualExpanded) {
        if (!validTopKeys.has(key)) {
          this.manualExpanded.delete(key);
        }
      }
      if (caretLine !== undefined) {
        this.caretLine = caretLine;
      }
    }

    const match = this.caretLine > 0 ? this.findSymbolAtLine(this.caretLine) : null;
    this.activeKey = match?.childKey ?? match?.topKey ?? null;
    this.autoExpandedKey =
      currentSettings().outlineAutoExpand && match && match.hasChildren ? match.topKey : null;

    this.moduleLabel.textContent = moduleName ?? "";
    this.render();

    if (this.activeKey && !this.list.matches(":hover")) {
      this.scrollActiveIntoView(match?.topKey ?? this.activeKey, this.activeKey);
    }
  }

  /** Updates cursor-follow highlight, auto-expansion, and lookahead scroll for the given 1-based line. */
  setCaretLine(
    moduleName: string | null,
    projectName: string | null,
    line: number,
    face?: string | null,
  ): void {
    if (
      !moduleName ||
      moduleName !== this.moduleName ||
      (face !== undefined && (face ?? null) !== this.moduleFace) ||
      (projectName !== null &&
        this.projectName !== null &&
        projectName.toLowerCase() !== this.projectName.toLowerCase())
    ) {
      return;
    }
    if (line === this.caretLine) {
      return;
    }
    this.caretLine = line;

    const match = this.findSymbolAtLine(line);
    const nextActiveKey = match?.childKey ?? match?.topKey ?? null;
    const nextAutoExpand =
      currentSettings().outlineAutoExpand && match && match.hasChildren ? match.topKey : null;

    const expansionChanged = nextAutoExpand !== this.autoExpandedKey;
    const activeChanged = nextActiveKey !== this.activeKey;
    this.autoExpandedKey = nextAutoExpand;
    this.activeKey = nextActiveKey;

    if (expansionChanged) {
      this.render();
    } else if (activeChanged) {
      this.syncActiveRowClass();
    }

    if ((expansionChanged || activeChanged) && nextActiveKey && !this.list.matches(":hover")) {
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
    this.filterCollapsed.clear();
    for (const item of this.indexed) {
      if (item.children.length > 0) {
        this.manualExpanded.add(item.key);
      }
    }
    this.render();
  }

  collapseAll(): void {
    this.manualExpanded.clear();
    this.autoExpandedKey = null;
    if (this.filter.length > 0) {
      for (const item of this.indexed) {
        if (item.children.length > 0) {
          this.filterCollapsed.add(item.key);
        }
      }
    }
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

  private isExpanded(key: string, filtering: boolean, autoExpandFiltered: boolean): boolean {
    if (filtering) {
      if (this.filterCollapsed.has(key)) {
        return false;
      }
      return autoExpandFiltered || this.manualExpanded.has(key) || this.autoExpandedKey === key;
    }
    return this.manualExpanded.has(key) || this.autoExpandedKey === key;
  }

  private findSymbolAtLine(
    line: number,
  ): { topKey: string; childKey: string | null; hasChildren: boolean } | null {
    if (line <= 0) {
      return null;
    }
    let bestTop: IndexedSymbol | null = null;
    let bestSpan = Number.POSITIVE_INFINITY;
    for (const item of this.indexed) {
      const end = item.sym.endLine ?? item.sym.line;
      if (line >= item.sym.line && line <= end) {
        const span = end - item.sym.line;
        if (span <= bestSpan) {
          bestSpan = span;
          bestTop = item;
        }
      }
    }
    if (!bestTop) {
      return null;
    }
    let childKey: string | null = null;
    for (const child of bestTop.children) {
      // Parameters share the procedure header line; keep the procedure itself highlighted there.
      if (line === bestTop.sym.line && child.sym.kind === "Parameter") {
        continue;
      }
      const childEnd = child.sym.endLine ?? child.sym.line;
      if (line >= child.sym.line && line <= childEnd) {
        childKey = child.key;
        break;
      }
    }
    return { topKey: bestTop.key, childKey, hasChildren: bestTop.children.length > 0 };
  }

  private matchesOwn(sym: ExplorerProcedure, needle: string): boolean {
    return (
      sym.name.toLowerCase().includes(needle) ||
      sym.kind.toLowerCase().includes(needle) ||
      (sym.detail ?? "").toLowerCase().includes(needle)
    );
  }

  private matchesFilter(sym: ExplorerProcedure, needle: string): boolean {
    if (!needle) {
      return true;
    }
    if (this.matchesOwn(sym, needle)) {
      return true;
    }
    return (sym.children ?? []).some((child) => this.matchesFilter(child, needle));
  }

  private render(): void {
    const scrollTop = this.list.scrollTop;
    const active =
      document.activeElement instanceof HTMLElement && this.list.contains(document.activeElement)
        ? document.activeElement.closest<HTMLElement>(".outline-row")
        : null;
    const focusedKey = active?.dataset.outlineKey ?? null;
    this.list.textContent = "";

    if (!this.moduleName) {
      const empty = document.createElement("div");
      empty.className = "outline-empty";
      empty.textContent = uiT("ui.vbide.outline.emptyNoModule");
      this.list.appendChild(empty);
      return;
    }

    const needle = this.filter.toLowerCase();
    const indexBySym = new Map<ExplorerProcedure, IndexedSymbol>();
    for (const item of this.indexed) {
      indexBySym.set(item.sym, item);
    }
    const ordered = orderMembers(this.symbols, this.sort)
      .map((sym) => indexBySym.get(sym)!)
      .filter(Boolean);
    const visible = needle
      ? ordered.filter((item) => this.matchesFilter(item.sym, needle))
      : ordered;

    this.moduleLabel.textContent = needle
      ? `${visible.length}/${this.symbols.length}`
      : (this.moduleName ?? "");

    if (visible.length === 0) {
      const empty = document.createElement("div");
      empty.className = "outline-empty";
      empty.textContent = needle
        ? uiT("ui.vbide.outline.emptyNoMatches", { query: this.filter })
        : uiT("ui.vbide.outline.emptyNoSymbols");
      this.list.appendChild(empty);
      return;
    }

    const filtering = needle.length > 0;
    const autoExpandFiltered = filtering && visible.length <= 200;
    const frag = document.createDocumentFragment();
    for (const item of visible) {
      const { sym, key, children } = item;
      const hasChildren = children.length > 0;
      const expanded = hasChildren && this.isExpanded(key, filtering, autoExpandFiltered);

      frag.appendChild(this.makeRow(sym, key, 0, hasChildren, expanded));

      if (expanded) {
        const parentMatched = filtering && this.matchesOwn(sym, needle);
        const shownChildren =
          filtering && !parentMatched
            ? children.filter((child) => this.matchesFilter(child.sym, needle))
            : children;
        for (const child of shownChildren) {
          frag.appendChild(this.makeRow(child.sym, child.key, 1, false, false, key));
        }
      }
    }

    this.list.appendChild(frag);
    this.list.scrollTop = scrollTop;
    if (focusedKey !== null) {
      this.list
        .querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(focusedKey)}"]`)
        ?.focus({ preventScroll: true });
    }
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
    row.className =
      "outline-row" + (depth > 0 ? " outline-child" : "") + (isCurrent ? " current" : "");
    row.dataset.sf = "xl-outline-row";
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
    row.style.paddingInlineStart = `${6 + depth * 14}px`;
    row.title = `${formatFullSignature(sym, this.moduleFace)} ${uiT("ui.vbide.common.lineParen", { line: sym.line })}`;

    const twisty = document.createElement("span");
    twisty.className = hasChildren
      ? `outline-twisty codicon codicon-chevron-${expanded ? "down" : "right"}`
      : "outline-twisty outline-twisty-empty";
    twisty.setAttribute("aria-hidden", "true");

    const glyph = memberGlyphElement(sym.kind, sym.visibility);

    const nameEl = document.createElement("span");
    nameEl.className = "outline-name";
    nameEl.textContent = sym.name;

    const detailEl = document.createElement("span");
    detailEl.className = "outline-detail";
    detailEl.textContent = sym.detail ?? (depth === 0 ? shortKind(sym.kind) : sym.kind);

    row.append(twisty, glyph, nameEl, detailEl);
    return row;
  }

  private toggleExpand(key: string): void {
    const filtering = this.filter.length > 0;
    if (filtering) {
      const visibleCount = this.list.querySelectorAll<HTMLElement>(
        ".outline-row:not(.outline-child)",
      ).length;
      const currentlyExpanded = this.isExpanded(key, true, visibleCount <= 200);
      if (currentlyExpanded) {
        this.filterCollapsed.add(key);
        this.manualExpanded.delete(key);
        if (this.autoExpandedKey === key) {
          this.autoExpandedKey = null;
        }
      } else {
        this.filterCollapsed.delete(key);
        this.manualExpanded.add(key);
      }
      this.render();
      return;
    }

    if (this.manualExpanded.has(key) || this.autoExpandedKey === key) {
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
    const row = this.list.querySelector<HTMLElement>(
      `.outline-row[data-outline-key="${CSS.escape(this.activeKey)}"]`,
    );
    if (row) {
      row.classList.add("current");
      row.setAttribute("aria-current", "location");
    }
  }

  private scrollActiveIntoView(topKey: string, activeKey: string): void {
    const topEl = this.list.querySelector<HTMLElement>(
      `.outline-row[data-outline-key="${CSS.escape(topKey)}"]`,
    );
    const activeEl =
      activeKey === topKey
        ? topEl
        : this.list.querySelector<HTMLElement>(
            `.outline-row[data-outline-key="${CSS.escape(activeKey)}"]`,
          );
    const target = activeEl ?? topEl;
    if (!target) {
      return;
    }

    // When a child row is active and far below its parent header (larger than the viewport),
    // scroll the active child itself into view rather than snapping back to the parent header.
    if (activeEl && topEl && activeEl !== topEl) {
      const viewHeight = this.list.clientHeight;
      const span = activeEl.getBoundingClientRect().bottom - topEl.getBoundingClientRect().top;
      if (viewHeight > 0 && span > viewHeight - 36) {
        scrollRowWithLookahead(this.list, activeEl, activeEl, 2);
        return;
      }
    }

    let tailEl: HTMLElement | null = target;
    if (topEl) {
      const children = this.list.querySelectorAll<HTMLElement>(
        `.outline-row[data-outline-parent="${CSS.escape(topKey)}"]`,
      );
      if (children.length > 0) {
        tailEl = children[children.length - 1]!;
      }
    }
    scrollRowWithLookahead(this.list, topEl ?? target, tailEl, 2);
  }

  private onKeyDown(event: KeyboardEvent): void {
    const active =
      document.activeElement instanceof HTMLElement &&
      document.activeElement.classList.contains("outline-row") &&
      this.list.contains(document.activeElement)
        ? document.activeElement
        : null;

    if (event.key === "Escape") {
      event.preventDefault();
      this.handlers.focusEditor?.();
      return;
    }

    if (
      (event.ctrlKey || event.metaKey) &&
      event.key.toLowerCase() === "c" &&
      active &&
      !window.getSelection()?.toString().length
    ) {
      const key = active.dataset.outlineKey;
      const sym = key ? this.symbolByKey.get(key) : undefined;
      if (sym) {
        event.preventDefault();
        void navigator.clipboard?.writeText(sym.name).catch(() => {});
      }
      return;
    }

    if (event.key === "Home" || event.key === "End") {
      const rows = [...this.list.querySelectorAll<HTMLElement>(".outline-row")];
      if (rows.length > 0) {
        event.preventDefault();
        (event.key === "Home" ? rows[0] : rows[rows.length - 1])?.focus();
      }
      return;
    }

    if (event.key === "ArrowDown") {
      event.preventDefault();
      const next = active ? active.nextElementSibling : this.list.firstElementChild;
      if (next instanceof HTMLElement && next.classList.contains("outline-row")) {
        next.focus();
      }
    } else if (event.key === "ArrowUp") {
      event.preventDefault();
      const prev = active ? active.previousElementSibling : this.list.lastElementChild;
      if (prev instanceof HTMLElement && prev.classList.contains("outline-row")) {
        prev.focus();
      }
    } else if (event.key === "ArrowRight" && active) {
      const key = active.dataset.outlineKey;
      if (key && active.getAttribute("aria-expanded") === "false") {
        event.preventDefault();
        this.toggleExpand(key);
        this.list
          .querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(key)}"]`)
          ?.focus();
      } else if (active.getAttribute("aria-expanded") === "true") {
        const next = active.nextElementSibling;
        if (next instanceof HTMLElement && next.classList.contains("outline-child")) {
          event.preventDefault();
          next.focus();
        }
      }
    } else if (event.key === "ArrowLeft" && active) {
      const key = active.dataset.outlineKey;
      if (key && active.getAttribute("aria-expanded") === "true") {
        event.preventDefault();
        this.toggleExpand(key);
        this.list
          .querySelector<HTMLElement>(`.outline-row[data-outline-key="${CSS.escape(key)}"]`)
          ?.focus();
      } else if (active.dataset.outlineParent) {
        event.preventDefault();
        this.list
          .querySelector<HTMLElement>(
            `.outline-row[data-outline-key="${CSS.escape(active.dataset.outlineParent)}"]`,
          )
          ?.focus();
      }
    }
  }
}

function shortKind(kind: string): string {
  switch (kind) {
    case "Property Get":
      return "Get";
    case "Property Let":
      return "Let";
    case "Property Set":
      return "Set";
    default:
      return kind;
  }
}

const OUTLINE_SORT_KEY = "xlide.outlineSort";

function loadOutlineSort(): MemberSort {
  const raw = readLocalCache(OUTLINE_SORT_KEY);
  if (raw === "code" || raw === "name" || raw === "kind" || raw === "visibility") {
    return raw;
  }
  return "code";
}

function saveOutlineSort(sort: MemberSort): void {
  writeLocalCache(OUTLINE_SORT_KEY, sort);
}
