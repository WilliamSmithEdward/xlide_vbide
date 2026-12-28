import { localizeHostMessage } from "../../hostmessagei18n.js";
import { uiT, uiTPlural } from "../../i18n.js";
import { pqQueryGlyphClass } from "../../membericons.js";
import {
  buildWorkbookQueryHierarchy,
  loadTargetBadge,
  type PowerQueryItem,
  type PowerQueryStore,
  type PowerQueryWorkbook,
} from "../pqStore.js";

export function uniqueNameInWorkbook(wb: PowerQueryWorkbook, base: string): string {
  const existing = new Set(wb.queries.map((q) => q.name.toLowerCase()));
  if (!existing.has(base.toLowerCase())) return base;
  const stripped = base.replace(/\d+$/, "");
  let n = 1;
  while (existing.has(`${stripped}${n}`.toLowerCase())) n++;
  return `${stripped}${n}`;
}

export function syncWorkbooksDropdown(opts: {
  readonly wbSelect: HTMLSelectElement | null;
  readonly store: PowerQueryStore;
  readonly currentWorkbook: () => PowerQueryWorkbook | undefined;
  readonly onSelectedProject: (project: string) => void;
}): void {
  const { wbSelect, store, currentWorkbook, onSelectedProject } = opts;
  if (!wbSelect) return;
  const snap = store.getSnapshot();
  const frag = document.createDocumentFragment();
  for (const wb of snap.workbooks) {
    const opt = document.createElement("option");
    opt.value = wb.display;
    opt.textContent = `${wb.display} (${wb.queries.length})`;
    frag.appendChild(opt);
  }
  wbSelect.replaceChildren(frag);
  const activeWb = currentWorkbook();
  if (activeWb) {
    onSelectedProject(activeWb.display);
    wbSelect.value = activeWb.display;
  }
}

export interface RenderTreeContext {
  readonly treeContainer: HTMLElement | null;
  readonly queryCountEl: HTMLElement | null;
  readonly fastCombineBadge: HTMLElement | null;
  readonly store: PowerQueryStore;
  readonly workbook: PowerQueryWorkbook | undefined;
  readonly selectedQuery: string;
  readonly filterText: string;
  readonly groupedView: boolean;
  readonly collapsedGroups: Set<string>;
  readonly onSelectQuery: (project: string, queryName: string) => void;
  readonly onRerenderTree: () => void;
}

export function renderQueryTree(ctx: RenderTreeContext): void {
  const { treeContainer, queryCountEl, fastCombineBadge, store, workbook: wb } = ctx;
  if (!treeContainer) return;
  const frag = document.createDocumentFragment();

  if (!wb) {
    if (queryCountEl) queryCountEl.textContent = "0";
    const empty = document.createElement("div");
    empty.className = "pq-empty-note";
    const refusal = store.getSnapshot().refusal;
    empty.textContent = refusal
      ? localizeHostMessage(refusal, uiT)
      : uiT("ui.vbide.pq.tree.noWorkbook");
    frag.appendChild(empty);
    treeContainer.replaceChildren(frag);
    return;
  }

  if (queryCountEl) queryCountEl.textContent = String(wb.queries.length);
  if (fastCombineBadge) {
    fastCombineBadge.hidden = !wb.fastCombine;
  }

  const needle = ctx.filterText.trim().toLowerCase();
  const filtered = needle
    ? wb.queries.filter(
        (q) =>
          q.name.toLowerCase().includes(needle) ||
          q.description.toLowerCase().includes(needle) ||
          store.getEffectiveFormula(wb.display, q.name).toLowerCase().includes(needle),
      )
    : wb.queries;

  if (filtered.length === 0) {
    const empty = document.createElement("div");
    empty.className = "pq-empty-note";
    empty.textContent = needle
      ? uiT("ui.vbide.pq.tree.noMatches", { query: ctx.filterText })
      : uiT("ui.vbide.pq.tree.empty");
    frag.appendChild(empty);
    treeContainer.replaceChildren(frag);
    return;
  }

  const appendQueryRow = (q: PowerQueryItem, depth: number): void => {
    const analysis = store.getAnalysis(wb.display, q.name);
    const isSelected = q.name.toLowerCase() === ctx.selectedQuery.toLowerCase();
    const isDirty = store.isDirty(wb.display, q.name);
    const diags = store.getDiagnostics(wb.display, q.name);
    const errCount = diags.filter((d) => d.severity === "error").length;
    const warnCount = diags.filter((d) => d.severity === "warning").length;
    const issueCount = diags.length;

    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "pq-tree-row" + (isSelected ? " active" : "") + (isDirty ? " dirty" : "");
    btn.dataset.queryName = q.name;
    if (isSelected) btn.setAttribute("aria-current", "true");
    btn.style.paddingInlineStart = `${10 + depth * 14}px`;

    const icon = document.createElement("span");
    const kindIcon = pqQueryGlyphClass(q.isParameterQuery, analysis.queryKind);
    icon.className = `codicon ${kindIcon} pq-tree-icon`;

    const label = document.createElement("span");
    label.className = "pq-tree-name";
    label.textContent = isDirty ? `${q.name} *` : q.name;

    const badge = document.createElement("span");
    badge.className = "pq-tree-badge";
    badge.textContent = loadTargetBadge(q.connection);

    btn.append(icon, label);
    if (issueCount > 0) {
      const err = document.createElement("span");
      const badgeType = errCount > 0 ? "error" : warnCount > 0 ? "warn" : "info";
      err.className = "pq-tree-err" + (badgeType === "error" ? "" : ` ${badgeType}`);
      err.dataset.badgeType = badgeType;
      err.textContent = String(issueCount);
      const parts: string[] = [];
      if (errCount > 0)
        parts.push(
          uiTPlural(
            "ui.vbide.pq.inspector.errorsCountOne",
            "ui.vbide.pq.inspector.errorsCount",
            errCount,
          ),
        );
      if (warnCount > 0)
        parts.push(
          uiTPlural(
            "ui.vbide.pq.inspector.warningsCountOne",
            "ui.vbide.pq.inspector.warningsCount",
            warnCount,
          ),
        );
      const infoCount = issueCount - errCount - warnCount;
      if (infoCount > 0) parts.push(uiT("ui.vbide.pq.inspector.infoCount", { count: infoCount }));
      err.title = parts.join(", ");
      btn.appendChild(err);
    }
    btn.appendChild(badge);
    btn.addEventListener("click", () => ctx.onSelectQuery(wb.display, q.name));
    frag.appendChild(btn);
  };

  const liveGroupIds = new Set<string>();
  for (const oneWb of store.getSnapshot().workbooks) {
    for (const g of oneWb.groups) liveGroupIds.add(g.id);
  }
  for (const id of [...ctx.collapsedGroups]) {
    if (!liveGroupIds.has(id)) ctx.collapsedGroups.delete(id);
  }

  if (!ctx.groupedView || needle || wb.groups.length === 0) {
    for (const q of filtered) {
      appendQueryRow(q, 0);
    }
    treeContainer.replaceChildren(frag);
    return;
  }

  const { childrenByParent, queriesByGroup } = buildWorkbookQueryHierarchy({
    groups: wb.groups,
    queries: filtered,
  });

  const walk = (parentId: string, depth: number, visited: Set<string>): void => {
    for (const g of childrenByParent.get(parentId) ?? []) {
      if (visited.has(g.id)) continue;
      visited.add(g.id);
      const isOpen = !ctx.collapsedGroups.has(g.id);
      const gBtn = document.createElement("button");
      gBtn.type = "button";
      gBtn.className = "pq-tree-group";
      gBtn.dataset.groupId = g.id;
      gBtn.setAttribute("aria-expanded", String(isOpen));
      gBtn.style.paddingInlineStart = `${8 + depth * 14}px`;
      const chev = document.createElement("span");
      chev.className = `codicon codicon-chevron-${isOpen ? "down" : "right"}`;
      const folder = document.createElement("span");
      folder.className = `codicon codicon-folder${isOpen ? "-opened" : ""}`;
      const gName = document.createElement("span");
      gName.className = "pq-tree-name";
      gName.textContent = g.name;
      gBtn.append(chev, folder, gName);
      gBtn.addEventListener("click", () => {
        const groupId = g.id;
        if (ctx.collapsedGroups.has(groupId)) ctx.collapsedGroups.delete(groupId);
        else ctx.collapsedGroups.add(groupId);
        ctx.onRerenderTree();
        treeContainer
          .querySelector<HTMLElement>(`.pq-tree-group[data-group-id="${CSS.escape(groupId)}"]`)
          ?.focus();
      });
      frag.appendChild(gBtn);
      if (isOpen) {
        walk(g.id, depth + 1, visited);
        for (const q of queriesByGroup.get(g.id) ?? []) {
          appendQueryRow(q, depth + 1);
        }
      }
    }
  };

  walk("", 0, new Set());
  for (const q of queriesByGroup.get("") ?? []) {
    appendQueryRow(q, 0);
  }

  treeContainer.replaceChildren(frag);
}

/**
 * Wires standard roving arrow-key navigation (ArrowUp/ArrowDown/Home/End + ArrowLeft/ArrowRight
 * group expand/collapse) onto the Power Query modal's query tree container.
 */
export function wireQueryTreeKeyboardNav(treeContainer: HTMLElement): void {
  treeContainer.addEventListener("keydown", (event) => {
    const item = (event.target as HTMLElement | null)?.closest<HTMLElement>(
      ".pq-tree-group, .pq-tree-row",
    );
    if (!item || !treeContainer.contains(item)) {
      return;
    }

    if (
      event.key === "ArrowDown" ||
      event.key === "ArrowUp" ||
      event.key === "Home" ||
      event.key === "End"
    ) {
      const items = [
        ...treeContainer.querySelectorAll<HTMLElement>(".pq-tree-group, .pq-tree-row"),
      ];
      const idx = items.indexOf(item);
      if (idx >= 0 && items.length > 0) {
        event.preventDefault();
        const next =
          event.key === "Home"
            ? items[0]
            : event.key === "End"
              ? items[items.length - 1]
              : event.key === "ArrowDown"
                ? items[Math.min(items.length - 1, idx + 1)]
                : items[Math.max(0, idx - 1)];
        next?.focus();
      }
      return;
    }

    if (event.key === "ArrowRight" && item.classList.contains("pq-tree-group")) {
      event.preventDefault();
      if (item.getAttribute("aria-expanded") !== "true") {
        item.click();
      } else {
        const items = [
          ...treeContainer.querySelectorAll<HTMLElement>(".pq-tree-group, .pq-tree-row"),
        ];
        const idx = items.indexOf(item);
        items[idx + 1]?.focus();
      }
      return;
    }

    if (event.key === "ArrowLeft") {
      if (
        item.classList.contains("pq-tree-group") &&
        item.getAttribute("aria-expanded") === "true"
      ) {
        event.preventDefault();
        item.click();
        return;
      }
      const items = [
        ...treeContainer.querySelectorAll<HTMLElement>(".pq-tree-group, .pq-tree-row"),
      ];
      const idx = items.indexOf(item);
      const myPad = parseFloat(item.style.paddingInlineStart) || 0;
      for (let i = idx - 1; i >= 0; i--) {
        const candidate = items[i];
        if (
          candidate &&
          candidate.classList.contains("pq-tree-group") &&
          (parseFloat(candidate.style.paddingInlineStart) || 0) < myPad
        ) {
          event.preventDefault();
          candidate.focus();
          return;
        }
      }
    }
  });
}

export function updateTreeRowBadgesInPlace(opts: {
  readonly treeContainer: HTMLElement | null;
  readonly store: PowerQueryStore;
  readonly workbook: PowerQueryWorkbook | undefined;
  readonly onFallbackRerender: () => void;
}): void {
  const { treeContainer, store, workbook: wb } = opts;
  if (!treeContainer || !wb) {
    opts.onFallbackRerender();
    return;
  }
  const rows = treeContainer.querySelectorAll<HTMLButtonElement>(".pq-tree-row[data-query-name]");
  if (rows.length === 0) {
    opts.onFallbackRerender();
    return;
  }
  for (const btn of rows) {
    const qName = btn.dataset.queryName ?? "";
    if (!qName) continue;
    const isDirty = store.isDirty(wb.display, qName);
    btn.classList.toggle("dirty", isDirty);
    const label = btn.querySelector<HTMLElement>(".pq-tree-name");
    if (label) {
      const nextText = isDirty ? `${qName} *` : qName;
      if (label.textContent !== nextText) label.textContent = nextText;
    }
    const diags = store.getDiagnostics(wb.display, qName);
    const issueCount = diags.length;
    let errEl = btn.querySelector<HTMLElement>(".pq-tree-err");
    if (issueCount > 0) {
      let errCount = 0;
      let warnCount = 0;
      for (const d of diags) {
        if (d.severity === "error") errCount++;
        else if (d.severity === "warning") warnCount++;
      }
      const infoCount = issueCount - errCount - warnCount;
      const parts: string[] = [];
      if (errCount > 0)
        parts.push(
          uiTPlural(
            "ui.vbide.pq.inspector.errorsCountOne",
            "ui.vbide.pq.inspector.errorsCount",
            errCount,
          ),
        );
      if (warnCount > 0)
        parts.push(
          uiTPlural(
            "ui.vbide.pq.inspector.warningsCountOne",
            "ui.vbide.pq.inspector.warningsCount",
            warnCount,
          ),
        );
      if (infoCount > 0) parts.push(uiT("ui.vbide.pq.inspector.infoCount", { count: infoCount }));
      if (!errEl) {
        errEl = document.createElement("span");
        const badge = btn.querySelector(".pq-tree-badge");
        btn.insertBefore(errEl, badge);
      }
      const badgeType = errCount > 0 ? "error" : warnCount > 0 ? "warn" : "info";
      errEl.className = "pq-tree-err" + (badgeType === "error" ? "" : ` ${badgeType}`);
      errEl.dataset.badgeType = badgeType;
      errEl.textContent = String(issueCount);
      errEl.title = parts.join(", ");
    } else if (errEl) {
      errEl.remove();
    }
  }
}
