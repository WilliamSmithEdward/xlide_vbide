import { formatBadgeCount, type ProblemBadgeSummary, type ProblemBadgeType } from "../badges.js";
import { currentSettings } from "../settings.js";
import { isImeComposing, uiEn, uiT } from "../i18n.js";
import type { FolderNode } from "../foldertree.js";
import { memberGlyphElement, scrollRowWithLookahead } from "../membericons.js";
import { orderMembers } from "../memberorder.js";
import {
  ComponentKind,
  buildTypeGroups,
  countModules,
  indent,
  kindFolderLabelKey,
  kindFolderName,
  kindMeta,
  moduleOrder,
  orderExplorerProjects,
  problemCountKey,
  selectorForTreeItem,
  typeGroupIdOf,
  typeGroupLabelKey,
  type ExplorerComponent,
  type ExplorerProcedure,
  type ExplorerProject,
  type ExplorerSort,
  type ExplorerTypeGroup,
  type ExplorerView,
  type TypeGroupId,
} from "./model.js";
import type { ExplorerPowerQuerySection } from "./powerQuery.js";
import { sf } from "../sf.js";

export interface ExplorerHeaderCallbacks {
  onChangeView(view: ExplorerView): void;
  onChangeSort(sort: ExplorerSort): void;
  onCollapseAll(): void;
  onFilterChange(value: string): void;
  totalComponentCount(): number;
  focusFirstTreeItem(): boolean;
}

export interface ExplorerHeaderHandle {
  paintViewTabs(view: ExplorerView): void;
  syncSort(sort: ExplorerSort): void;
  refreshLocalization(): void;
}

/**
 * Builds the explorer header (layout tabs, sort picker, collapse-all button, and filter input)
 * inside `views` and returns a handle for syncing settings and localization updates.
 */
export function createExplorerHeader(
  views: HTMLElement,
  callbacks: ExplorerHeaderCallbacks,
): ExplorerHeaderHandle {
  const sortLabelEl = document.createElement("label");
  sortLabelEl.className = "explorer-sort";
  const sortText = document.createElement("span");
  sortText.className = "explorer-sort-label";
  sortText.textContent = uiT("ui.vbide.explorer.sortLabel");
  const sortSelect = document.createElement("select");
  sortSelect.id = "explorer-sort";
  sortSelect.dataset.sf = sf("xl-select", "compact");
  sortSelect.title = uiT("ui.vbide.explorer.sortTitle");
  for (const [value, key] of [
    ["code", "ui.vbide.explorer.sortCode"],
    ["name", "ui.vbide.explorer.sortName"],
    ["kind", "ui.vbide.explorer.sortKind"],
    ["visibility", "ui.vbide.explorer.sortVisibility"],
  ] as const) {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = uiT(key);
    sortSelect.appendChild(option);
  }
  sortSelect.value = currentSettings().explorerSort;
  sortSelect.addEventListener("change", () => {
    const sort = sortSelect.value as ExplorerSort;
    if (currentSettings().explorerSort !== sort) {
      callbacks.onChangeSort(sort);
    }
  });
  sortLabelEl.append(sortText, sortSelect);

  const topRow = document.createElement("div");
  topRow.className = "explorer-views-top";
  const tabs = document.createElement("div");
  tabs.className = "explorer-view-tabs";
  tabs.setAttribute("role", "tablist");
  tabs.setAttribute("aria-label", uiT("ui.vbide.explorer.layoutAria"));

  const collapseBtn = document.createElement("button");
  collapseBtn.type = "button";
  collapseBtn.className = "explorer-collapse-btn";
  collapseBtn.title = uiT("ui.vbide.explorer.collapseAll");
  collapseBtn.setAttribute("aria-label", uiT("ui.vbide.explorer.collapseAllAria"));
  collapseBtn.innerHTML = '<span class="codicon codicon-collapse-all" aria-hidden="true"></span>';
  collapseBtn.addEventListener("click", () => callbacks.onCollapseAll());

  topRow.append(sortLabelEl, collapseBtn);

  const filterInput = document.createElement("input");
  filterInput.id = "explorer-filter";
  filterInput.type = "search";
  filterInput.placeholder = uiT("ui.vbide.explorer.filterPlaceholder");
  filterInput.setAttribute("aria-label", uiT("ui.vbide.explorer.filterAria"));
  let filterTimer: ReturnType<typeof setTimeout> | null = null;
  filterInput.addEventListener("input", () => {
    const next = filterInput.value.trim().toLowerCase();
    if (filterTimer !== null) {
      clearTimeout(filterTimer);
      filterTimer = null;
    }
    const total = callbacks.totalComponentCount();
    if (next.length === 0 || total <= 120) {
      callbacks.onFilterChange(next);
    } else {
      filterTimer = setTimeout(() => {
        filterTimer = null;
        callbacks.onFilterChange(next);
      }, 80);
    }
  });
  filterInput.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      if (filterTimer !== null) {
        clearTimeout(filterTimer);
        filterTimer = null;
      }
      if (filterInput.value.length > 0) {
        filterInput.value = "";
        callbacks.onFilterChange("");
      } else {
        callbacks.focusFirstTreeItem();
      }
    } else if (event.key === "ArrowDown") {
      if (callbacks.focusFirstTreeItem()) {
        event.preventDefault();
      }
    }
  });

  views.replaceChildren(tabs, topRow, filterInput);
  for (const [view, key] of [
    ["tree", "ui.vbide.explorer.tabTree"],
    ["type", "ui.vbide.explorer.tabType"],
    ["folders", "ui.vbide.explorer.tabFolders"],
  ] as const) {
    const tab = document.createElement("button");
    tab.type = "button";
    tab.className = "explorer-view";
    tab.dataset.view = view;
    tab.textContent = uiT(key);
    tab.setAttribute("role", "tab");
    tab.addEventListener("click", () => {
      if (currentSettings().explorerView !== view) {
        callbacks.onChangeView(view);
      }
    });
    tabs.appendChild(tab);
  }
  tabs.addEventListener("keydown", (event) => {
    if (
      event.key !== "ArrowLeft" &&
      event.key !== "ArrowRight" &&
      event.key !== "Home" &&
      event.key !== "End"
    ) {
      return;
    }
    const buttons = [...tabs.querySelectorAll<HTMLButtonElement>('[role="tab"]')];
    if (buttons.length < 2) {
      return;
    }
    const currentIdx = buttons.findIndex((b) => b === document.activeElement);
    if (currentIdx < 0) {
      return;
    }
    event.preventDefault();
    const nextIdx =
      event.key === "Home"
        ? 0
        : event.key === "End"
          ? buttons.length - 1
          : (currentIdx + (event.key === "ArrowRight" ? 1 : -1) + buttons.length) % buttons.length;
    const target = buttons[nextIdx];
    if (target) {
      const nextView = target.dataset.view as ExplorerView | undefined;
      if (nextView && currentSettings().explorerView !== nextView) {
        callbacks.onChangeView(nextView);
      }
      target.focus();
    }
  });

  const paintViewTabs = (view: ExplorerView): void => {
    for (const tab of views.querySelectorAll<HTMLElement>("[data-view]")) {
      const selected = tab.dataset.view === view;
      tab.classList.toggle("selected", selected);
      tab.setAttribute("aria-selected", String(selected));
      tab.tabIndex = selected ? 0 : -1;
    }
  };

  paintViewTabs(currentSettings().explorerView);

  return {
    paintViewTabs,
    syncSort(sort: ExplorerSort): void {
      sortSelect.value = sort;
    },
    refreshLocalization(): void {
      tabs.setAttribute("aria-label", uiT("ui.vbide.explorer.layoutAria"));
      const treeTab = views.querySelector<HTMLElement>('[data-view="tree"]');
      if (treeTab) {
        treeTab.textContent = uiT("ui.vbide.explorer.tabTree");
      }
      const typeTab = views.querySelector<HTMLElement>('[data-view="type"]');
      if (typeTab) {
        typeTab.textContent = uiT("ui.vbide.explorer.tabType");
      }
      const foldersTab = views.querySelector<HTMLElement>('[data-view="folders"]');
      if (foldersTab) {
        foldersTab.textContent = uiT("ui.vbide.explorer.tabFolders");
      }
      sortText.textContent = uiT("ui.vbide.explorer.sortLabel");
      sortSelect.title = uiT("ui.vbide.explorer.sortTitle");
      const sortKeys: Record<string, string> = {
        code: "ui.vbide.explorer.sortCode",
        name: "ui.vbide.explorer.sortName",
        kind: "ui.vbide.explorer.sortKind",
        visibility: "ui.vbide.explorer.sortVisibility",
      };
      for (const option of sortSelect.options) {
        const key = sortKeys[option.value];
        if (key) {
          option.textContent = uiT(key);
        }
      }
      collapseBtn.title = uiT("ui.vbide.explorer.collapseAll");
      collapseBtn.setAttribute("aria-label", uiT("ui.vbide.explorer.collapseAllAria"));
      filterInput.placeholder = uiT("ui.vbide.explorer.filterPlaceholder");
      filterInput.setAttribute("aria-label", uiT("ui.vbide.explorer.filterAria"));
    },
  };
}

/**
 * A folder's row: a twisty, a folder glyph, the name, and while it is folded, how many
 * modules are inside, so a shut folder says what it hides.
 */
export function createFolderRow(
  folder: FolderNode<ExplorerComponent>,
  project: string,
  depth: number,
  isOpen: boolean,
  isKindFallback = false,
): HTMLElement {
  const row = document.createElement("div");
  row.className = "tree-folder";
  row.dataset.folder = folder.path;
  row.dataset.folderProject = project;
  if (isKindFallback) {
    row.dataset.kindFolder = "true";
  }
  row.tabIndex = 0;
  row.title = isKindFallback
    ? uiT("ui.vbide.explorer.folderKindFallbackTitle")
    : uiT("ui.vbide.explorer.folderAnnotationTitle", { path: folder.path });
  row.setAttribute("role", "treeitem");
  row.setAttribute("aria-level", String(depth + 2));
  row.setAttribute("aria-expanded", String(isOpen));
  indent(row, depth);

  const chevron = document.createElement("span");
  chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
  chevron.setAttribute("aria-hidden", "true");

  const glyph = document.createElement("span");
  glyph.className = `codicon codicon-${isOpen ? "folder-opened" : "folder"}`;
  glyph.setAttribute("aria-hidden", "true");

  const label = document.createElement("span");
  label.className = "tree-folder-name";
  const folderLabelKey = isKindFallback ? kindFolderLabelKey(folder.name) : null;
  label.textContent = folderLabelKey ? uiT(folderLabelKey) : folder.name;

  row.append(chevron, glyph, label);

  if (!isOpen) {
    const count = countModules(folder);
    const badge = document.createElement("span");
    badge.className = "tree-kind";
    badge.textContent =
      count === 1
        ? uiT("ui.views.explorer.oneModule")
        : uiT("ui.views.explorer.manyModules", { count });
    row.appendChild(badge);
  }

  return row;
}

/**
 * A native VBE-style component type bucket row in Type view (#631): twisty, folder glyph,
 * host-appropriate type label, and a module count when folded.
 */
export function createTypeGroupRow(
  group: ExplorerTypeGroup,
  project: string,
  labelText: string,
  isOpen: boolean,
): HTMLElement {
  const row = document.createElement("div");
  row.className = "tree-folder";
  row.dataset.typeGroup = group.id;
  row.dataset.typeGroupProject = project;
  row.tabIndex = 0;
  row.setAttribute("role", "treeitem");
  row.setAttribute("aria-level", "2");
  row.setAttribute("aria-expanded", String(isOpen));

  const chevron = document.createElement("span");
  chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
  chevron.setAttribute("aria-hidden", "true");

  const glyph = document.createElement("span");
  glyph.className = `codicon codicon-${isOpen ? "folder-opened" : "folder"}`;
  glyph.setAttribute("aria-hidden", "true");

  const label = document.createElement("span");
  label.className = "tree-folder-name";
  label.textContent = labelText;

  row.append(chevron, glyph, label);

  if (!isOpen) {
    const count = group.components.length;
    const badge = document.createElement("span");
    badge.className = "tree-kind";
    badge.textContent =
      count === 1
        ? uiT("ui.views.explorer.oneModule")
        : uiT("ui.views.explorer.manyModules", { count });
    row.appendChild(badge);
  }

  return row;
}

/**
 * A project's row: the twisty, the name, and the button that adds to it.
 */
export function createProjectRow(project: ExplorerProject, isOpen: boolean): HTMLElement {
  const { name } = project;
  const locked = project.locked === true;
  const ignored = project.ignored === true;
  const row = document.createElement("div");
  row.className = `tree-project${locked ? " locked" : ""}${ignored ? " ignored" : ""}`;
  row.dataset.project = name;
  row.tabIndex = 0;
  row.title = locked
    ? ignored
      ? uiT("ui.vbide.explorer.projectLockedIgnoredTitle", { name })
      : uiT("ui.vbide.explorer.projectLockedTitle", { name })
    : ignored
      ? uiT("ui.vbide.explorer.projectIgnoredTitle", { name })
      : name;
  row.setAttribute("role", "treeitem");
  row.setAttribute("aria-level", "1");
  row.setAttribute("aria-expanded", String(isOpen));
  if (locked) {
    row.setAttribute(
      "aria-label",
      ignored
        ? uiT("ui.vbide.explorer.projectLockedIgnoredAria", { name })
        : uiT("ui.vbide.explorer.projectLockedAria", { name }),
    );
  } else if (ignored) {
    row.setAttribute("aria-label", uiT("ui.vbide.explorer.projectIgnoredAria", { name }));
  }

  const chevron = document.createElement("span");
  chevron.className = `codicon codicon-${locked ? "lock" : `chevron-${isOpen ? "down" : "right"}`}`;
  chevron.setAttribute("aria-hidden", "true");

  const icon = document.createElement("span");
  icon.className = "codicon codicon-file-code";
  icon.setAttribute("aria-hidden", "true");

  const label = document.createElement("span");
  label.className = "tree-project-name";
  label.textContent = name;

  const add = document.createElement("button");
  add.type = "button";
  add.className = "tree-add";
  add.dataset.addProject = name;
  const addLabel = uiT("ui.vbide.explorer.addToProject", { name });
  add.setAttribute("aria-label", addLabel);
  add.title = addLabel;

  const plus = document.createElement("span");
  plus.className = "codicon codicon-add";
  plus.setAttribute("aria-hidden", "true");
  add.appendChild(plus);

  if (locked) {
    const badge = document.createElement("span");
    badge.className = "tree-kind";
    badge.textContent = ignored
      ? `${uiT("ui.views.explorer.badgeLocked")}, ${uiT("ui.vbide.explorer.badgeIgnored")}`
      : uiT("ui.views.explorer.badgeLocked");
    row.append(chevron, icon, label, badge);
  } else if (ignored) {
    const badge = document.createElement("span");
    badge.className = "tree-kind";
    badge.textContent = uiT("ui.vbide.explorer.badgeIgnored");
    row.append(chevron, icon, label, badge, add);
  } else {
    row.append(chevron, icon, label, add);
  }
  return row;
}

export interface ModuleRowState {
  isUnfolded: boolean;
  isActive: boolean;
  isSelected: boolean;
  problems: number;
  problemBadgeType: ProblemBadgeType;
}

export function createModuleRow(
  component: ExplorerComponent,
  project: string,
  depth: number,
  state: ModuleRowState,
): HTMLElement {
  const meta = kindMeta(component.kind);
  const { isUnfolded, isActive, isSelected, problems } = state;

  const button = document.createElement("button");
  button.type = "button";
  indent(button, depth);

  button.className = "tree-item" + (isActive ? " active" : "") + (isSelected ? " selected" : "");
  button.dataset.component = component.name;
  button.dataset.inProject = project;
  button.dataset.kind = String(component.kind);
  button.setAttribute("role", "treeitem");
  button.setAttribute("aria-level", String(depth + 2));
  button.setAttribute("aria-selected", String(isSelected));
  button.setAttribute("aria-expanded", String(isUnfolded));

  const chevron = document.createElement("span");
  chevron.className = `codicon codicon-chevron-${isUnfolded ? "down" : "right"} tree-twisty`;
  chevron.dataset.toggle = component.name;
  chevron.dataset.inProject = project;
  chevron.setAttribute("aria-hidden", "true");

  const glyph = document.createElement("span");
  glyph.className = `codicon codicon-${meta.icon}`;
  glyph.setAttribute("aria-hidden", "true");

  const kind = document.createElement("span");
  kind.className = "tree-kind";
  kind.textContent = uiT(meta.labelKey);

  const label = document.createElement("span");
  label.className = "tree-item-label";
  label.append(document.createTextNode(component.name));

  // The tab name beside the code name, as the native Project Explorer draws it (#98).
  if (component.caption) {
    const caption = document.createElement("span");
    caption.className = "tree-caption";
    caption.textContent = ` (${component.caption})`;
    label.appendChild(caption);
  }

  button.append(chevron, glyph, label, kind);

  if (problems > 0) {
    const badge = document.createElement("span");
    badge.className = "tree-badge";
    badge.dataset.badgeType = state.problemBadgeType;
    badge.dataset.count = String(problems);
    badge.textContent = formatBadgeCount(problems);
    const fullTitle =
      problems === 1
        ? uiT("ui.vbide.explorer.problemOne")
        : uiT("ui.vbide.explorer.problemMany", { count: problems });
    badge.title = fullTitle;
    badge.setAttribute("aria-label", fullTitle);
    button.appendChild(badge);
  }

  return button;
}

/**
 * The designer, as a child of its form. Carries its own data attribute rather than reusing the
 * procedure's, because it is not a line in a file.
 */
export function createDesignerRow(
  module: string,
  project: string,
  depth = 0,
  isActive = false,
): HTMLElement {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "tree-item tree-proc" + (isActive ? " active" : "");
  indent(button, depth);
  button.dataset.designerModule = module;
  button.dataset.designerProject = project;
  button.title = uiT("ui.vbide.explorer.openDesignerFor", { module });
  button.setAttribute("role", "treeitem");
  button.setAttribute("aria-level", String(depth + 3));
  button.setAttribute("aria-selected", String(isActive));
  if (isActive) {
    button.setAttribute("aria-current", "page");
  }

  const glyph = document.createElement("span");
  glyph.className = "codicon codicon-symbol-color";
  glyph.setAttribute("aria-hidden", "true");

  const label = document.createElement("span");
  label.className = "tree-proc-name";
  label.textContent = uiT("ui.views.explorer.designerLabel");

  button.append(glyph, label);
  return button;
}

export function createProcedureRow(
  module: string,
  procedure: ExplorerProcedure,
  project: string,
  depth = 0,
  isCurrent = false,
): HTMLElement {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "tree-item tree-proc" + (isCurrent ? " current" : "");
  button.dataset.procModule = module;
  button.dataset.procLine = String(procedure.line);
  button.dataset.procProject = project;
  button.dataset.procName = procedure.name;
  button.dataset.procKind = procedure.kind;
  if (procedure.visibility) {
    button.dataset.procVisibility = procedure.visibility;
  }
  button.setAttribute("role", "treeitem");
  button.setAttribute("aria-level", String(depth + 3));
  if (isCurrent) {
    // The mark is a colour, and a colour alone says nothing to a reader without one.
    button.setAttribute("aria-current", "location");
  }
  indent(button, depth);

  const visPrefix = procedure.visibility ? `${procedure.visibility} ` : "";
  const detailSuffix = procedure.detail ? ` ${procedure.detail}` : "";
  button.title = `${visPrefix}${procedure.kind} ${procedure.name}${detailSuffix} ${uiT("ui.vbide.common.lineParen", { line: procedure.line })}`;

  const glyph = memberGlyphElement(procedure.kind, procedure.visibility);
  const nameEl = document.createElement("span");
  nameEl.className = "tree-proc-name";
  nameEl.textContent = procedure.name;

  const kindShort =
    procedure.kind === "Property Get"
      ? "Get"
      : procedure.kind === "Property Let"
        ? "Let"
        : procedure.kind === "Property Set"
          ? "Set"
          : procedure.kind;
  const metaEl = document.createElement("span");
  metaEl.className = "tree-proc-kind";
  metaEl.textContent = kindShort;

  button.append(glyph, nameEl, metaEl);
  return button;
}

export interface ExplorerTreeRenderContext {
  root: HTMLElement;
  projects: readonly ExplorerProject[];
  filterText: string;
  active: string | null;
  activeProject: string | null;
  activeFace?: string | null;
  selected: string | null;
  selectedProject: string | null;
  currentProcedure: { module: string; project: string | null; name: string; line: number } | null;
  problemCounts: ReadonlyMap<string, ProblemBadgeSummary>;
  outlines: ReadonlyMap<string, ExplorerProcedure[]>;
  pq: ExplorerPowerQuerySection;
  hostApp: string | null;
  isProjectExpanded(project: string): boolean;
  isFolderExpanded(project: string, path: string): boolean;
  isTypeGroupExpanded(project: string, group: TypeGroupId): boolean;
  hasExplicitFolders(project: ExplorerProject): boolean;
  folderTreeOf(project: ExplorerProject): FolderNode<ExplorerComponent>;
  isUnfolded(module: string, project: string): boolean;
  markedRow(current: {
    module: string;
    project: string | null;
    name: string;
    line: number;
  }): number | null;
}

interface ExplorerDomProcIndex {
  byKey: Map<string, HTMLElement>;
  byModuleLine: Map<string, HTMLElement>;
  renderedModules: Set<string>;
  currentRow: HTMLElement | null;
}

/** Per-tree O(1) index of drawn procedure rows so caret movement never scans the full Explorer DOM (#579). */
const procDomIndex = new WeakMap<HTMLElement, ExplorerDomProcIndex>();

/**
 * Renders the complete explorer tree into `ctx.root`, preserving scroll position and keyboard focus.
 * Returns the active ExplorerView that was rendered.
 */
export function renderExplorerTree(ctx: ExplorerTreeRenderContext): ExplorerView {
  const { root } = ctx;
  const scrollTop = root.scrollTop;
  const focused =
    document.activeElement instanceof HTMLElement && root.contains(document.activeElement)
      ? document.activeElement.closest<HTMLElement>('[role="treeitem"]')
      : null;
  const focusSelector = focused ? selectorForTreeItem(focused) : null;

  const rows = document.createDocumentFragment();
  const domIndex: ExplorerDomProcIndex = {
    byKey: new Map(),
    byModuleLine: new Map(),
    renderedModules: new Set(),
    currentRow: null,
  };
  const view = currentSettings().explorerView;
  const sort = currentSettings().explorerSort;
  const needle = ctx.filterText;
  let matchedAny = false;

  const renderModule = (component: ExplorerComponent, project: string, depth: number): void => {
    const compLower = component.name.toLowerCase();
    const projLower = project.toLowerCase();
    const isUnfolded = ctx.isUnfolded(component.name, project);
    const isActiveComponent =
      ctx.active !== null &&
      ctx.activeProject !== null &&
      compLower === ctx.active.toLowerCase() &&
      projLower === ctx.activeProject.toLowerCase();
    const isSelectedComponent =
      ctx.selected !== null &&
      ctx.selectedProject !== null &&
      compLower === ctx.selected.toLowerCase() &&
      projLower === ctx.selectedProject.toLowerCase();
    const isDesignActive =
      component.kind === ComponentKind.Form && isActiveComponent && ctx.activeFace === "design";
    const showDesignerActive = isDesignActive && isUnfolded;
    const isActive = isActiveComponent && !showDesignerActive;
    const isSelected = isSelectedComponent && !(showDesignerActive && isActiveComponent);
    const problemSummary = ctx.problemCounts.get(problemCountKey(project, component.name));

    rows.appendChild(
      createModuleRow(component, project, depth, {
        isUnfolded,
        isActive,
        isSelected,
        problems: problemSummary?.count ?? 0,
        problemBadgeType: problemSummary?.badgeType ?? "error",
      }),
    );

    if (!isUnfolded) {
      return;
    }

    if (component.kind === ComponentKind.Form) {
      rows.appendChild(createDesignerRow(component.name, project, depth, showDesignerActive));
    }

    const current = ctx.currentProcedure;
    const marked =
      !showDesignerActive &&
      current !== null &&
      current.module.toLowerCase() === compLower &&
      (current.project === null || current.project.toLowerCase() === projLower)
        ? ctx.markedRow(current)
        : null;

    for (const procedure of orderMembers(
      ctx.outlines.get(problemCountKey(project, component.name)) ?? [],
      sort,
    )) {
      const isCurrent =
        marked !== null && procedure.line === marked && procedure.name === current!.name;
      const procRow = createProcedureRow(component.name, procedure, project, depth, isCurrent);
      const exactKey = `${projLower}\0${compLower}\0${procedure.line}`;
      const modLineKey = `${compLower}\0${procedure.line}`;
      domIndex.byKey.set(exactKey, procRow);
      if (!domIndex.byModuleLine.has(modLineKey)) {
        domIndex.byModuleLine.set(modLineKey, procRow);
      }
      domIndex.renderedModules.add(`${projLower}\0${compLower}`);
      domIndex.renderedModules.add(`\0${compLower}`);
      if (isCurrent) {
        domIndex.currentRow = procRow;
      }
      rows.appendChild(procRow);
    }
  };

  const renderFolder = (
    node: FolderNode<ExplorerComponent>,
    project: string,
    depth: number,
    isKindFallback = false,
  ): void => {
    for (const folder of node.folders) {
      const isOpen = ctx.isFolderExpanded(project, folder.path);
      rows.appendChild(createFolderRow(folder, project, depth, isOpen, isKindFallback));
      if (isOpen) {
        renderFolder(folder, project, depth + 1, isKindFallback);
      }
    }

    for (const component of node.modules) {
      renderModule(component, project, depth);
    }
  };

  const renderTypeGroups = (
    groups: readonly ExplorerTypeGroup[],
    project: string,
    forceOpen = false,
  ): void => {
    for (const group of groups) {
      const isOpen = forceOpen || ctx.isTypeGroupExpanded(project, group.id);
      const label = uiT(typeGroupLabelKey(group.id, ctx.hostApp));
      rows.appendChild(createTypeGroupRow(group, project, label, isOpen));
      if (isOpen) {
        for (const component of group.components) {
          renderModule(component, project, 1);
        }
      }
    }
  };

  const orderedProjects = orderExplorerProjects(
    ctx.projects,
    currentSettings().explorerPersonalWorkbookMode,
  );
  for (const project of orderedProjects) {
    if (needle.length > 0) {
      if (project.locked) {
        continue;
      }
      const matching = project.components.filter((c) => {
        if (
          c.name.toLowerCase().includes(needle) ||
          (c.caption ?? "").toLowerCase().includes(needle) ||
          (c.folder ?? "").toLowerCase().includes(needle)
        ) {
          return true;
        }
        if (view === "type") {
          const groupKey = typeGroupLabelKey(typeGroupIdOf(c.kind), ctx.hostApp);
          return (
            uiEn(groupKey).toLowerCase().includes(needle) ||
            uiT(groupKey).toLowerCase().includes(needle)
          );
        }
        if (view === "folders" && !ctx.hasExplicitFolders(project)) {
          const rawKindFolder = kindFolderName(c.kind);
          const labelKey = kindFolderLabelKey(rawKindFolder);
          const localizedKindFolder = labelKey ? uiT(labelKey) : rawKindFolder;
          return (
            rawKindFolder.toLowerCase().includes(needle) ||
            localizedKindFolder.toLowerCase().includes(needle)
          );
        }
        return false;
      });
      const hasMatchingPq = ctx.pq.hasMatchingQueries(project.name, needle);
      if (matching.length === 0 && !hasMatchingPq) {
        continue;
      }
      matchedAny = true;
      rows.appendChild(createProjectRow(project, true));
      if (view === "type") {
        renderTypeGroups(buildTypeGroups(matching, sort), project.name, true);
      } else {
        for (const component of matching.sort(moduleOrder(sort))) {
          renderModule(component, project.name, 0);
        }
      }
      if (hasMatchingPq) {
        ctx.pq.renderSection(rows, project.name, needle);
      }
      continue;
    }

    const isOpen = !project.locked && ctx.isProjectExpanded(project.name);
    rows.appendChild(createProjectRow(project, isOpen));

    if (!isOpen) {
      continue;
    }

    if (view === "type") {
      renderTypeGroups(buildTypeGroups(project.components, sort), project.name);
      ctx.pq.renderSection(rows, project.name, "");
      continue;
    }

    if (view === "folders") {
      renderFolder(ctx.folderTreeOf(project), project.name, 0, !ctx.hasExplicitFolders(project));
      ctx.pq.renderSection(rows, project.name, "");
      continue;
    }

    for (const component of [...project.components].sort(moduleOrder(sort))) {
      renderModule(component, project.name, 0);
    }
    ctx.pq.renderSection(rows, project.name, "");
  }

  if (needle.length > 0 && !matchedAny) {
    const empty = document.createElement("div");
    empty.className = "explorer-empty";
    empty.textContent = uiT("ui.vbide.explorer.noMatches", { query: needle });
    rows.appendChild(empty);
  } else if (needle.length === 0 && orderedProjects.length === 0 && ctx.projects.length > 0) {
    const empty = document.createElement("div");
    empty.className = "explorer-empty";
    empty.textContent = uiT("ui.vbide.explorer.allStartupHidden");
    rows.appendChild(empty);
  }

  root.replaceChildren(rows);
  procDomIndex.set(root, domIndex);
  if (scrollTop !== 0) {
    root.scrollTop = scrollTop;
  }
  if (focusSelector) {
    root.querySelector<HTMLElement>(focusSelector)?.focus({ preventScroll: true });
  }
  return view;
}

/**
 * Moves the caret's mark from one drawn procedure row to another without rebuilding the tree.
 * Returns false when the module's rows are drawn and the target row is not among them.
 */
export function moveProcedureMarkInDom(
  root: HTMLElement,
  isModuleUnfolded: (module: string, project: string | null) => boolean,
  next: { module: string; project: string | null; name: string; line: number } | null,
  line: number | null,
): boolean {
  const index = procDomIndex.get(root);
  if (index) {
    let target: HTMLElement | null = null;
    if (next !== null && line !== null) {
      const modLower = next.module.toLowerCase();
      const projLower = next.project?.toLowerCase() ?? null;
      target =
        projLower !== null
          ? (index.byKey.get(`${projLower}\0${modLower}\0${line}`) ?? null)
          : (index.byModuleLine.get(`${modLower}\0${line}`) ?? null);

      if (target === null && isModuleUnfolded(next.module, next.project)) {
        const renderedKey = projLower !== null ? `${projLower}\0${modLower}` : `\0${modLower}`;
        if (index.renderedModules.has(renderedKey)) {
          return false;
        }
      }
    }

    if (index.currentRow && index.currentRow !== target) {
      index.currentRow.classList.remove("current");
      index.currentRow.removeAttribute("aria-current");
    }
    index.currentRow = target;

    if (target !== null) {
      target.classList.add("current");
      target.setAttribute("aria-current", "location");
      if (currentSettings().treeFollowsEditor && !root.matches(":hover")) {
        scrollRowWithLookahead(root, target, null, 2);
      }
    }
    return true;
  }

  let target: HTMLElement | null = null;
  if (next !== null && line !== null) {
    const nextModLower = next.module.toLowerCase();
    const nextProjLower = next.project?.toLowerCase() ?? null;
    for (const row of root.querySelectorAll<HTMLElement>(`.tree-proc[data-proc-line="${line}"]`)) {
      if (
        row.dataset.procModule?.toLowerCase() === nextModLower &&
        (nextProjLower === null || row.dataset.procProject?.toLowerCase() === nextProjLower)
      ) {
        target = row;
        break;
      }
    }

    if (target === null && isModuleUnfolded(next.module, next.project)) {
      const selector =
        next.project !== null
          ? `.tree-proc[data-proc-module="${CSS.escape(next.module)}"][data-proc-project="${CSS.escape(next.project)}"]`
          : `.tree-proc[data-proc-module="${CSS.escape(next.module)}"]`;
      if (root.querySelector(selector) !== null) {
        return false;
      }
    }
  }

  for (const row of root.querySelectorAll<HTMLElement>(".tree-proc.current")) {
    if (row !== target) {
      row.classList.remove("current");
      row.removeAttribute("aria-current");
    }
  }

  if (target !== null) {
    target.classList.add("current");
    target.setAttribute("aria-current", "location");
    if (currentSettings().treeFollowsEditor && !root.matches(":hover")) {
      scrollRowWithLookahead(root, target, null, 2);
    }
  }
  return true;
}

/** Finds the project header row under a pointer coordinate for inter-project drag-and-drop (#493). */
export function findProjectDropTarget(
  root: HTMLElement,
  clientX: number,
  clientY: number,
  sourceProject: string | null,
  isProjectLocked: (project: string) => boolean,
): { project: string; headerRow: HTMLElement | null } | null {
  const stack = document.elementsFromPoint(clientX, clientY);
  let targetProject: string | null = null;
  for (const el of stack) {
    if (!(el instanceof HTMLElement) || !root.contains(el)) {
      continue;
    }
    const proj =
      el.dataset.project ??
      el.dataset.inProject ??
      el.dataset.typeGroupProject ??
      el.dataset.procProject ??
      el.dataset.designerProject ??
      el.dataset.folderProject ??
      el.dataset.pqProject ??
      el.dataset.pqRoot ??
      null;
    if (proj) {
      targetProject = proj;
      break;
    }
  }

  if (
    !targetProject ||
    (sourceProject !== null && targetProject.toLowerCase() === sourceProject.toLowerCase()) ||
    isProjectLocked(targetProject)
  ) {
    return null;
  }

  let headerRow: HTMLElement | null = null;
  for (const candidate of root.querySelectorAll<HTMLElement>("[data-project]")) {
    if (candidate.dataset.project?.toLowerCase() === targetProject.toLowerCase()) {
      headerRow = candidate;
      break;
    }
  }

  return { project: targetProject, headerRow };
}
