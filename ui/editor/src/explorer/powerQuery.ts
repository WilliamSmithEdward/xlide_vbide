import { formatBadgeCount } from "../badges.js";
import { currentSettings } from "../settings.js";
import { compareLocaleStrings, uiT } from "../i18n.js";
import { memberGlyphElement, pqQueryGlyphClass, scrollRowWithLookahead } from "../membericons.js";
import {
  buildWorkbookQueryHierarchy,
  loadTargetBadge,
  loadTargetLabel,
  type PowerQueryItem,
  type PowerQueryStore,
} from "../powerquery/pqStore.js";
import {
  indent,
  type ExplorerPowerQueryHandlers,
  type ExplorerPowerQuerySnapshot,
  type ExplorerProject,
} from "./model.js";

/**
 * Manages Power Query tree state, store subscription, active query/step tracking,
 * and DOM rendering inside the Explorer tree.
 */
export class ExplorerPowerQuerySection {
  private store: PowerQueryStore | null = null;
  private handlers: ExplorerPowerQueryHandlers | null = null;
  private unsubStore: (() => void) | null = null;
  private readonly expandedSections = new Set<string>();
  private readonly collapsedGroups = new Set<string>();
  private readonly expandedQueries = new Set<string>();
  private activeQuery: { project: string; name: string } | null = null;
  private currentStep: { project: string; queryName: string; name: string; line: number } | null =
    null;

  get actionHandlers(): ExplorerPowerQueryHandlers | null {
    return this.handlers;
  }

  /** Attaches the Power Query workbook store and action handlers (Excel host). */
  attach(store: PowerQueryStore, handlers: ExplorerPowerQueryHandlers, onRender: () => void): void {
    this.unsubStore?.();
    this.store = store;
    this.handlers = handlers;
    this.unsubStore = store.onChanged((reason) => {
      // Live preview updates do not affect tree nodes, dirty markers, or diagnostic badges.
      if (reason === "preview") {
        return;
      }
      const snap = store.getSnapshot();
      const liveWbs = new Set<string>();
      const liveGroups = new Set<string>();
      const liveQueries = new Set<string>();
      for (const wb of snap.workbooks) {
        const projKeys = new Set<string>();
        if (wb.display) projKeys.add(wb.display.toLowerCase());
        if (wb.projectId) projKeys.add(wb.projectId.toLowerCase());
        for (const pk of projKeys) {
          liveWbs.add(pk);
          for (const g of wb.groups) {
            liveGroups.add(`${pk}\0${g.id}`);
          }
          for (const q of wb.queries) {
            liveQueries.add(`${pk}\0${q.name.toLowerCase()}`);
          }
        }
      }
      for (const k of [...this.expandedSections]) {
        if (!liveWbs.has(k)) this.expandedSections.delete(k);
      }
      for (const k of [...this.collapsedGroups]) {
        if (!liveGroups.has(k)) this.collapsedGroups.delete(k);
      }
      for (const k of [...this.expandedQueries]) {
        if (!liveQueries.has(k)) this.expandedQueries.delete(k);
      }
      onRender();
    });
    onRender();
  }

  /** Highlights the active Power Query tab row in the Explorer tree. Returns true when state changed. */
  setActiveQuery(project: string | null, queryName: string | null): boolean {
    const next = project && queryName ? { project, name: queryName } : null;
    if (this.activeQuery?.project === next?.project && this.activeQuery?.name === next?.name) {
      return false;
    }
    this.activeQuery = next;
    if (next) {
      this.expandedSections.add(next.project.toLowerCase());
      // Auto-expand ancestor QueryGroups so activating a nested query reveals it in the tree.
      const found = this.store?.findQuery(next.project, next.name);
      if (found?.query.groupId) {
        const groupById = new Map(found.workbook.groups.map((g) => [g.id, g]));
        const seen = new Set<string>();
        let curId: string | null = found.query.groupId;
        while (curId && !seen.has(curId)) {
          seen.add(curId);
          this.collapsedGroups.delete(`${next.project.toLowerCase()}\0${curId}`);
          curId = groupById.get(curId)?.parentId ?? null;
        }
      }
    } else {
      this.currentStep = null;
    }
    return true;
  }

  /** Marks the active M step row under an unfolded Power Query without rebuilding the tree. */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }
    if (this.expandedSections.delete(oldLow)) {
      this.expandedSections.add(nextLow);
    }
    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextLow}\0`;
    for (const key of [...this.collapsedGroups]) {
      if (key.startsWith(prefix)) {
        this.collapsedGroups.delete(key);
        this.collapsedGroups.add(`${nextPrefix}${key.slice(prefix.length)}`);
      }
    }
    for (const key of [...this.expandedQueries]) {
      if (key.startsWith(prefix)) {
        this.expandedQueries.delete(key);
        this.expandedQueries.add(`${nextPrefix}${key.slice(prefix.length)}`);
      }
    }
    if (this.activeQuery && this.activeQuery.project.toLowerCase() === oldLow) {
      this.activeQuery = { ...this.activeQuery, project: nextTrimmed };
    }
    if (this.currentStep && this.currentStep.project.toLowerCase() === oldLow) {
      this.currentStep = { ...this.currentStep, project: nextTrimmed };
    }
  }

  /** Marks the active M step row under an unfolded Power Query without rebuilding the tree. */
  setCaret(
    root: HTMLElement,
    project: string | null,
    queryName: string | null,
    line: number,
    stepName: string | null,
  ): void {
    const next =
      project && queryName && stepName ? { project, queryName, name: stepName, line } : null;
    const same =
      (this.currentStep === null && next === null) ||
      (this.currentStep !== null &&
        next !== null &&
        this.currentStep.project.toLowerCase() === next.project.toLowerCase() &&
        this.currentStep.queryName.toLowerCase() === next.queryName.toLowerCase() &&
        this.currentStep.name === next.name &&
        this.currentStep.line === next.line);
    this.currentStep = next;
    if (same) {
      return;
    }

    let target: HTMLElement | null = null;
    if (next) {
      const candidates = root.querySelectorAll<HTMLElement>(
        `.tree-pq-step[data-pq-step="${CSS.escape(next.queryName)}" i][data-pq-project="${CSS.escape(next.project)}" i]`,
      );
      for (const row of candidates) {
        const rowLine = Number(row.dataset.pqStepLine ?? "0");
        const rowName = row.querySelector(".tree-proc-name")?.textContent ?? "";
        if (rowName === next.name && (rowLine === next.line || target === null)) {
          target = row;
          if (rowLine === next.line) break;
        }
      }
    }

    for (const row of root.querySelectorAll<HTMLElement>(".tree-proc.current")) {
      if (row !== target) {
        row.classList.remove("current");
        row.removeAttribute("aria-current");
      }
    }

    if (target) {
      target.classList.add("current");
      target.setAttribute("aria-current", "location");
      if (currentSettings().treeFollowsEditor && !root.matches(":hover")) {
        scrollRowWithLookahead(root, target, null, 2);
      }
    }
  }

  hasExpanded(): boolean {
    return this.expandedQueries.size > 0 || this.expandedSections.size > 0;
  }

  collapseAll(projects: readonly ExplorerProject[]): void {
    this.expandedQueries.clear();
    this.expandedSections.clear();
    if (this.store?.isSupported()) {
      for (const project of projects) {
        const wb = this.store.findWorkbook(project.name);
        for (const g of wb?.groups ?? []) {
          this.collapsedGroups.add(`${project.name.toLowerCase()}\0${g.id}`);
        }
      }
    }
  }

  snapshot(): ExplorerPowerQuerySnapshot | undefined {
    if (!this.store) {
      return undefined;
    }
    const store = this.store;
    return {
      supported: store.isSupported(),
      activeQuery: this.activeQuery ? { ...this.activeQuery } : null,
      currentStep: this.currentStep ? { ...this.currentStep } : null,
      workbooks: store.getSnapshot().workbooks.map((wb) => ({
        project: wb.display,
        queries: wb.queries.length,
        expanded: this.expandedSections.has(wb.display.toLowerCase()),
        dirty: wb.queries.filter((q) => store.isDirty(wb.display, q.name)).length,
        problems: wb.queries.reduce(
          (sum, q) => sum + store.getDiagnostics(wb.display, q.name).length,
          0,
        ),
      })),
    };
  }

  hasMatchingQueries(project: string, needle: string): boolean {
    if (!this.store?.isSupported()) {
      return false;
    }
    const wb = this.store.findWorkbook(project);
    if (!wb) {
      return false;
    }
    const pqGroupNames = new Map(wb.groups.map((g) => [g.id, g.name.toLowerCase()]));
    return wb.queries.some(
      (q) =>
        q.name.toLowerCase().includes(needle) ||
        q.description.toLowerCase().includes(needle) ||
        (q.groupId ? (pqGroupNames.get(q.groupId)?.includes(needle) ?? false) : false) ||
        loadTargetLabel(q.connection).toLowerCase().includes(needle) ||
        loadTargetBadge(q.connection).toLowerCase().includes(needle),
    );
  }

  toggleSection(project: string): void {
    const key = project.toLowerCase();
    if (this.expandedSections.has(key)) this.expandedSections.delete(key);
    else this.expandedSections.add(key);
  }

  setSectionExpanded(project: string, open: boolean): void {
    const key = project.toLowerCase();
    if (open) this.expandedSections.add(key);
    else this.expandedSections.delete(key);
  }

  toggleGroup(project: string, groupId: string): void {
    const key = `${project.toLowerCase()}\0${groupId}`;
    if (this.collapsedGroups.has(key)) this.collapsedGroups.delete(key);
    else this.collapsedGroups.add(key);
  }

  setGroupExpanded(project: string, groupId: string, open: boolean): void {
    const key = `${project.toLowerCase()}\0${groupId}`;
    if (open) this.collapsedGroups.delete(key);
    else this.collapsedGroups.add(key);
  }

  toggleQuery(project: string, queryName: string): void {
    const key = `${project.toLowerCase()}\0${queryName.toLowerCase()}`;
    if (this.expandedQueries.has(key)) this.expandedQueries.delete(key);
    else this.expandedQueries.add(key);
  }

  setQueryExpanded(project: string, queryName: string, open: boolean): void {
    const key = `${project.toLowerCase()}\0${queryName.toLowerCase()}`;
    if (open) this.expandedQueries.add(key);
    else this.expandedQueries.delete(key);
  }

  activateQueryRow(project: string, queryName: string): void {
    const key = `${project.toLowerCase()}\0${queryName.toLowerCase()}`;
    this.expandedQueries.add(key);
    this.activeQuery = { project, name: queryName };
  }

  renderSection(rows: DocumentFragment, project: string, needle: string): void {
    if (!this.store?.isSupported()) {
      return;
    }
    const wb = this.store.findWorkbook(project);
    if (!wb || !wb.supported) {
      return;
    }

    const groupNameById = new Map<string, string>();
    for (const g of wb.groups) {
      groupNameById.set(g.id, g.name);
    }

    const filteredQueries =
      needle.length > 0
        ? wb.queries.filter((q) => {
            const groupName = q.groupId ? (groupNameById.get(q.groupId) ?? "") : "";
            const loadBadge = loadTargetBadge(q.connection);
            const loadLabel = loadTargetLabel(q.connection);
            return (
              q.name.toLowerCase().includes(needle) ||
              q.description.toLowerCase().includes(needle) ||
              groupName.toLowerCase().includes(needle) ||
              loadBadge.toLowerCase().includes(needle) ||
              loadLabel.toLowerCase().includes(needle)
            );
          })
        : wb.queries;

    const sort = currentSettings().explorerSort;
    const sortPq = (list: readonly PowerQueryItem[]): PowerQueryItem[] => {
      if (sort === "name") {
        return [...list].sort((a, b) => compareLocaleStrings(a.name, b.name));
      }
      if (sort === "kind") {
        const rankOf = (q: PowerQueryItem): number => {
          if (q.isParameterQuery) return 0;
          const kind = this.store!.getAnalysis(project, q.name).queryKind;
          if (kind === "parameter") return 0;
          if (kind === "function") return 1;
          if (kind === "value") return 2;
          return 3;
        };
        return [...list].sort(
          (a, b) => rankOf(a) - rankOf(b) || compareLocaleStrings(a.name, b.name),
        );
      }
      return [...list];
    };
    const queries = sortPq(filteredQueries);
    const isOpen =
      (needle.length > 0 && queries.length > 0) || this.expandedSections.has(project.toLowerCase());

    const row = document.createElement("div");
    row.className = "tree-folder tree-pq-root";
    row.dataset.pqRoot = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    row.title =
      wb.queries.length === 1
        ? uiT("ui.vbide.explorer.pqRootTitleOne", { project })
        : uiT("ui.vbide.explorer.pqRootTitleMany", { count: wb.queries.length, project });

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");

    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-database tree-pq-glyph";
    glyph.setAttribute("aria-hidden", "true");

    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = "Power Query";

    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = String(wb.queries.length);

    const actions = document.createElement("span");
    actions.className = "tree-pq-actions";

    const modalBtn = document.createElement("button");
    modalBtn.type = "button";
    modalBtn.className = "tree-pq-action-btn codicon codicon-window";
    modalBtn.dataset.pqModal = project;
    modalBtn.title = uiT("ui.vbide.explorer.pqOpenWorkbench");
    modalBtn.setAttribute("aria-label", uiT("ui.vbide.explorer.pqOpenWorkbenchAria", { project }));

    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "tree-pq-action-btn codicon codicon-add";
    addBtn.dataset.pqAdd = project;
    addBtn.title = uiT("ui.vbide.explorer.pqNewQuery");
    addBtn.setAttribute("aria-label", uiT("ui.vbide.explorer.pqNewQueryAria", { project }));

    actions.append(modalBtn, addBtn);
    row.append(chevron, glyph, label, count, actions);
    rows.appendChild(row);

    if (!isOpen) {
      return;
    }

    if (queries.length === 0) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = uiT("ui.vbide.explorer.pqEmpty");
      rows.appendChild(empty);
      return;
    }

    if (needle.length > 0 || wb.groups.length === 0) {
      for (const q of queries) {
        this.renderQueryRow(rows, project, q, 1);
      }
      return;
    }

    // Build parent -> child group hierarchy from DataMashup QueryGroups
    const { childrenByParent, queriesByGroup } = buildWorkbookQueryHierarchy({
      groups: wb.groups,
      queries,
    });

    const visitedGroups = new Set<string>();
    const walkGroup = (parentId: string, depth: number): void => {
      for (const g of childrenByParent.get(parentId) ?? []) {
        if (visitedGroups.has(g.id)) continue;
        visitedGroups.add(g.id);
        const gKey = `${project.toLowerCase()}\0${g.id}`;
        const gOpen = !this.collapsedGroups.has(gKey);
        const gRow = document.createElement("div");
        gRow.className = "tree-folder tree-pq-group";
        gRow.dataset.pqGroup = g.id;
        gRow.dataset.pqProject = project;
        gRow.tabIndex = 0;
        gRow.setAttribute("role", "treeitem");
        gRow.setAttribute("aria-level", String(depth + 2));
        gRow.setAttribute("aria-expanded", String(gOpen));
        indent(gRow, depth);

        const gChev = document.createElement("span");
        gChev.className = `codicon codicon-chevron-${gOpen ? "down" : "right"} tree-twisty`;
        gChev.setAttribute("aria-hidden", "true");
        const gIcon = document.createElement("span");
        gIcon.className = `codicon codicon-folder${gOpen ? "-opened" : ""} tree-folder-glyph`;
        gIcon.setAttribute("aria-hidden", "true");
        const gName = document.createElement("span");
        gName.className = "tree-folder-name";
        gName.textContent = g.name;
        gRow.append(gChev, gIcon, gName);
        rows.appendChild(gRow);

        if (gOpen) {
          walkGroup(g.id, depth + 1);
          for (const q of queriesByGroup.get(g.id) ?? []) {
            this.renderQueryRow(rows, project, q, depth + 1);
          }
        }
      }
    };

    walkGroup("", 1);
    for (const q of queriesByGroup.get("") ?? []) {
      this.renderQueryRow(rows, project, q, 1);
    }
  }

  private renderQueryRow(
    rows: DocumentFragment,
    project: string,
    q: PowerQueryItem,
    depth: number,
  ): void {
    const store = this.store!;
    const analysis = store.getAnalysis(project, q.name);
    const steps = analysis.outline;
    const expandKey = `${project.toLowerCase()}\0${q.name.toLowerCase()}`;
    const isExpanded = this.expandedQueries.has(expandKey);
    const isActive =
      this.activeQuery !== null &&
      this.activeQuery.project.toLowerCase() === project.toLowerCase() &&
      this.activeQuery.name.toLowerCase() === q.name.toLowerCase();
    const isDirty = store.isDirty(project, q.name);

    const hasSteps = steps.length > 0;
    const diags = store.getDiagnostics(project, q.name);
    const errCount = diags.filter((d) => d.severity === "error").length;
    const warnCount = diags.filter((d) => d.severity === "warning").length;
    const issueCount = diags.length;

    const row = document.createElement("div");
    row.className =
      "tree-item tree-pq-item" + (isActive ? " active" : "") + (isDirty ? " dirty" : "");
    row.dataset.pqQuery = q.name;
    row.dataset.pqProject = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", String(depth + 2));
    if (hasSteps) {
      row.setAttribute("aria-expanded", String(isExpanded));
    }
    indent(row, depth);

    const toggle = document.createElement("span");
    toggle.className = hasSteps
      ? `codicon codicon-chevron-${isExpanded ? "down" : "right"} tree-twisty`
      : "tree-twisty empty";
    if (hasSteps) {
      toggle.dataset.pqToggle = q.name;
      toggle.dataset.pqProject = project;
    }
    toggle.setAttribute("aria-hidden", "true");

    const icon = document.createElement("span");
    const kindIcon = pqQueryGlyphClass(q.isParameterQuery, analysis.queryKind);
    icon.className = `codicon ${kindIcon} tree-item-glyph`;
    icon.setAttribute("aria-hidden", "true");

    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    nameEl.textContent = isDirty ? `${q.name} *` : q.name;

    const loadEl = document.createElement("span");
    loadEl.className = "tree-kind";
    loadEl.textContent = loadTargetBadge(q.connection);

    row.append(toggle, icon, nameEl);
    if (issueCount > 0) {
      const badge = document.createElement("span");
      badge.className = "tree-badge";
      badge.dataset.badgeType = errCount > 0 ? "error" : warnCount > 0 ? "warn" : "info";
      badge.dataset.count = String(issueCount);
      badge.textContent = formatBadgeCount(issueCount);
      const parts: string[] = [];
      if (errCount > 0) {
        parts.push(
          errCount === 1
            ? uiT("ui.vbide.explorer.pqDiagErrorOne")
            : uiT("ui.vbide.explorer.pqDiagErrorMany", { count: errCount }),
        );
      }
      if (warnCount > 0) {
        parts.push(
          warnCount === 1
            ? uiT("ui.vbide.explorer.pqDiagWarningOne")
            : uiT("ui.vbide.explorer.pqDiagWarningMany", { count: warnCount }),
        );
      }
      const infoCount = issueCount - errCount - warnCount;
      if (infoCount > 0) parts.push(uiT("ui.vbide.explorer.pqDiagInfo", { count: infoCount }));
      const fullTitle = uiT("ui.vbide.explorer.pqDiagTitle", { summary: parts.join(", ") });
      badge.title = fullTitle;
      badge.setAttribute("aria-label", fullTitle);
      row.appendChild(badge);
    }
    row.appendChild(loadEl);
    rows.appendChild(row);

    if (!isExpanded || steps.length === 0) {
      return;
    }

    for (const step of steps) {
      const sRow = document.createElement("button");
      sRow.type = "button";
      const isCurrentStep =
        this.currentStep !== null &&
        this.currentStep.project.toLowerCase() === project.toLowerCase() &&
        this.currentStep.queryName.toLowerCase() === q.name.toLowerCase() &&
        this.currentStep.name === step.name &&
        this.currentStep.line === step.line;
      sRow.className = "tree-item tree-proc tree-pq-step" + (isCurrentStep ? " current" : "");
      if (isCurrentStep) {
        sRow.setAttribute("aria-current", "location");
      }
      sRow.dataset.pqStep = q.name;
      sRow.dataset.pqProject = project;
      sRow.dataset.pqStepLine = String(step.line);
      sRow.setAttribute("role", "treeitem");
      sRow.setAttribute("aria-level", String(depth + 3));
      indent(sRow, depth);

      const glyph = memberGlyphElement(step.kind);
      const sName = document.createElement("span");
      sName.className = "tree-proc-name";
      sName.textContent = step.name;

      const sKind = document.createElement("span");
      sKind.className = "tree-proc-kind";
      sKind.textContent = step.operation || step.kind;

      sRow.append(glyph, sName, sKind);
      rows.appendChild(sRow);
    }
  }
}
