/*
 * The project explorer.
 *
 * This replaces the host's own, which is closed rather than covered: the host will hide a tool
 * window on request, and a hidden window cannot be uncovered by anything the host does later. The
 * project itself is untouched, so everything that reads it keeps working.
 *
 * The shape is the companion editor's tree, behaviour included. Each project is its own unit,
 * named by its file; its modules sit flat beneath it in document, form, module, class order with
 * their kind spelled out; a module unfolds into its procedures, and clicking one goes to its
 * line. Expansion is an accordion: one module open at a time, following the module being edited,
 * and activating a module in another project moves the whole tree's attention there. A project
 * the developer collapsed by hand stays collapsed until the attention genuinely moves again.
 * Closing the last tab folds the whole thing back, projects included: with nothing open there is
 * nothing for the tree to be following, and it should read as at rest rather than half unpacked.
 *
 * All of that following is one setting - "Explorer follows the editor", on by default. Off, the
 * tree does nothing on its own: it unfolds what is clicked and stays as it was left, which is the
 * right answer for anyone who arranges the tree deliberately and does not want it rearranged
 * underneath them (the developer, 2026-08-07).
 *
 * TWO LAYOUTS, tabbed at the top of the pane (#23). "Tree" is the flat list above. "Folders"
 * groups a project's modules by the '@Folder("Parent.Child") comment at the top of each one -
 * the Rubberduck convention, so a project organised there is organised here without editing a
 * line. A folder row unfolds and folds like a project, and FOLLOWS like one: the folders on the
 * way to the module being edited open and the project's others fold when the attention moves
 * between folders, under the same setting as everything else that follows. A module row is the
 * same row it is in the flat list, one level deeper per folder, and the accordion, the selection
 * and the following all work the same way. Modules with no annotation sit at the project's
 * root. Which layout shows is a setting, so it survives the session; the tabs are the handle on
 * it.
 *
 * And the CURRENT PROCEDURE: the row of the procedure the caret is in, under the unfolded module,
 * wears a mark, so where the developer is reads off the tree as well as off the status bar.
 */

import type { ProblemBadgeSummary } from "./badges.js";
import {
  currentSettings,
  onSettingsApplied,
  type ExplorerModuleAutoCollapse,
  type PersonalWorkbookMode,
} from "./settings.js";
import { compareLocaleStrings, onDidChangeUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import {
  allFolders,
  ancestorPaths,
  buildFolderTree,
  folderKey,
  folderSegments,
  type FolderNode,
} from "./foldertree.js";
import type { PowerQueryStore } from "./powerquery/pqStore.js";
import {
  TYPE_GROUP_ORDER,
  buildTypeGroups,
  countModules,
  countsDelta,
  diffExcerpt,
  isPersonalWorkbook,
  kindFolderName,
  kindFolderOrder,
  kindMeta,
  moduleOrder,
  orderExplorerProjects,
  problemCountKey,
  typeGroupIdOf,
  typeGroupLabelKey,
  type ExplorerComponent,
  type ExplorerHandlers,
  type ExplorerPowerQueryHandlers,
  type ExplorerProcedure,
  type ExplorerProject,
  type ExplorerSnapshot,
  type ExplorerSort,
  type ExplorerView,
  type TypeGroupId,
} from "./explorer/model.js";
import {
  createExplorerHeader,
  findProjectDropTarget,
  moveProcedureMarkInDom,
  renderExplorerTree,
  type ExplorerHeaderHandle,
} from "./explorer/renderers.js";
import { ExplorerPowerQuerySection } from "./explorer/powerQuery.js";
import { bindExplorerEvents } from "./explorer/events.js";

export {
  ComponentKind,
  TYPE_GROUP_ORDER,
  buildTypeGroups,
  componentOrder,
  isPersonalWorkbook,
  kindFolderLabelKey,
  kindFolderName,
  moduleOrder,
  orderExplorerProjects,
  problemCountKey,
  typeGroupIdOf,
  typeGroupLabelKey,
  type ExplorerComponent,
  type ExplorerHandlers,
  type ExplorerPowerQueryHandlers,
  type ExplorerProcedure,
  type ExplorerProject,
  type ExplorerSnapshot,
  type ExplorerSort,
  type ExplorerView,
  type TypeGroupId,
} from "./explorer/model.js";

export class Explorer {
  private readonly root: HTMLElement;
  private readonly handlers: ExplorerHandlers;
  private readonly header: ExplorerHeaderHandle | null;
  private readonly pq = new ExplorerPowerQuerySection();

  /** True while a primary pointer press is in flight inside the tree so background refreshes do not detach the click target before click fires. */
  private pointerPressed = false;
  private pointerPressToken = 0;
  private renderDeferred = false;
  private clearPointerGuard: (() => void) | null = null;

  private projects: ExplorerProject[] = [];
  private active: string | null = null;
  private selected: string | null = null;

  /*
   * WHICH PROJECT the active and selected rows belong to.
   * A module is a name IN a project, so the pair is what identifies it.
   */
  private activeProject: string | null = null;
  private activeFace: string | null = null;
  private selectedProject: string | null = null;
  private problemCounts = new Map<string, ProblemBadgeSummary>();

  /** Which projects are open. They start closed; the first one is opened on arrival. */
  private readonly expandedProjects = new Map<string, boolean>();

  /** Unfolded modules keyed by `problemCountKey(project, module)` in expansion order (#579). */
  private readonly expandedModules = new Map<string, { module: string; project: string | null }>();

  /** Most recently expanded module key, preserved for backward-compatible `treeState().unfolded`. */
  private lastExpandedKey: string | null = null;

  /** The project the attention is in, so collapsing others happens only when it moves. */
  private attentionProject: string | null = null;

  /** The folder the attention is in (project and path), so folding the others happens only when it moves. */
  private attentionFolder: string | null = null;

  /** The Type view bucket the attention is in (project and group id), independent of Folders view (#631). */
  private attentionTypeGroup: string | null = null;

  /** Host application token (`excel`, `word`, `powerpoint`, `access`, etc.) for host-appropriate Type group labels (#631). */
  private hostApp: string | null = null;

  /** Fetched procedures by module, dropped whenever the project set is republished. */
  private readonly outlines = new Map<string, ExplorerProcedure[]>();

  private firstProjectsSeen = false;
  private firstNonStartupExpanded = false;

  /** Fires when startup/personal visibility changes so dependent pickers stay in sync (#566). */
  onVisibilityChanged?: () => void;

  /** Folded folders, by project and path. Folders start OPEN. */
  private readonly collapsedFolders = new Set<string>();

  /** Folded Type view groups, by project and group id. Type groups start OPEN (#631). */
  private readonly collapsedTypeGroups = new Set<string>();

  /** The procedure row wearing the caret's mark. See setCaret. */
  private currentProcedure: {
    module: string;
    project: string | null;
    name: string;
    line: number;
  } | null = null;

  /** The layout last drawn, so a settings echo that changed something else redraws nothing. */
  private drawnView: ExplorerView = currentSettings().explorerView;

  /** The member order last drawn, for the same reason. */
  private drawnSort: ExplorerSort = currentSettings().explorerSort;
  private drawnPersonalMode: PersonalWorkbookMode = currentSettings().explorerPersonalWorkbookMode;
  private drawnModuleAutoCollapse: ExplorerModuleAutoCollapse =
    currentSettings().explorerModuleAutoCollapse;

  private filterText = "";
  private dropTargetRow: HTMLElement | null = null;

  /** The last projects payload applied, so an identical republish is a no-op. */
  private projectsKey = "";

  /** Cached folder trees per project, invalidated whenever projects or explorerSort change. */
  private folderTreeCache = new Map<string, FolderNode<ExplorerComponent>>();
  private folderTreeCacheSort: ExplorerSort = currentSettings().explorerSort;

  /** True while a click is being served, so setExpandedModule knows this was asked for. */
  private unfoldingByHand = false;

  /**
   * Tracks a module or procedure just opened by a direct click inside Explorer, so the host's
   * echoed `setActive` does not treat that manual Explorer click as an automatic editor follow
   * and collapse sibling folders under `explorerFolderAutoCollapse: "onEditorFollow"` (#562).
   */
  private pendingManualOpen: { module: string; project: string | null; expiresAt: number } | null =
    null;

  /**
   * True when the developer manually toggled a module caret (peeking at another module or folding
   * the active module's procedures), so background `setProjects` refreshes do not yank the
   * unfolded module back to `this.active` or collapse open folders (#562).
   */
  private manualModuleOverride = false;

  /** Debounces outline refetches per unfolded module when live document text edits arrive (#562, #579). */
  private readonly outlineRefreshTimers = new Map<string, ReturnType<typeof setTimeout>>();

  /** Coalesces bursts of concurrent outline arrivals into a single tree render (#579). */
  private outlineRenderPending = false;
  private outlineRenderDirty = false;

  /** Modules with an outline request in flight (keyed by project + module), so pushes queue one trailing refresh at most. */
  private readonly outlineFetching = new Set<string>();
  private readonly outlineRefetch = new Set<string>();

  constructor(root: HTMLElement, handlers: ExplorerHandlers, views: HTMLElement | null = null) {
    this.root = root;
    this.handlers = handlers;

    this.header = views
      ? createExplorerHeader(views, {
          onChangeView: (view) => this.handlers.changeView(view),
          onChangeSort: (sort) => this.handlers.changeSort(sort),
          onCollapseAll: () => this.collapseAll(true),
          onFilterChange: (value) => {
            this.filterText = value;
            this.render();
          },
          totalComponentCount: () => this.projects.reduce((sum, p) => sum + p.components.length, 0),
          focusFirstTreeItem: () => {
            const first = this.root.querySelector<HTMLElement>('[role="treeitem"]');
            if (!first) {
              return false;
            }
            first.focus();
            return true;
          },
        })
      : null;

    onSettingsApplied((settings) => {
      const moduleCollapseChanged =
        settings.explorerModuleAutoCollapse !== this.drawnModuleAutoCollapse;
      if (moduleCollapseChanged) {
        this.drawnModuleAutoCollapse = settings.explorerModuleAutoCollapse;
        if (settings.explorerModuleAutoCollapse === "always" && this.expandedModules.size > 1) {
          const kept = this.primaryUnfolded();
          this.expandedModules.clear();
          this.clearOutlineRefreshTimers();
          if (kept) {
            const keptKey = problemCountKey(kept.project, kept.module);
            this.expandedModules.set(keptKey, kept);
            this.lastExpandedKey = keptKey;
          } else {
            this.lastExpandedKey = null;
          }
          this.render();
        }
      }

      if (
        settings.explorerView !== this.drawnView ||
        settings.explorerSort !== this.drawnSort ||
        settings.explorerPersonalWorkbookMode !== this.drawnPersonalMode
      ) {
        const modeChanged = settings.explorerPersonalWorkbookMode !== this.drawnPersonalMode;
        this.drawnSort = settings.explorerSort;
        this.drawnPersonalMode = settings.explorerPersonalWorkbookMode;
        if (modeChanged) {
          const ordered = orderExplorerProjects(
            this.projects,
            settings.explorerPersonalWorkbookMode,
          );
          if (
            settings.explorerPersonalWorkbookMode === "pinToBottom" &&
            ordered.some((p) => !isPersonalWorkbook(p))
          ) {
            for (const project of ordered) {
              if (isPersonalWorkbook(project)) {
                this.expandedProjects.set(project.name, false);
              }
            }
          }
          const anyOpen = ordered.some((p) => !p.locked && this.expandedProjects.get(p.name));
          if (!anyOpen) {
            const firstUnlocked = ordered.find((p) => !p.locked);
            if (firstUnlocked) {
              this.expandedProjects.set(firstUnlocked.name, true);
            }
          }
        }
        this.header?.syncSort(settings.explorerSort);
        this.drawnView = settings.explorerView;
        this.header?.paintViewTabs(settings.explorerView);
        this.render();
        if (modeChanged) {
          this.onVisibilityChanged?.();
        }
      }
    });

    onDidChangeUiLanguage(() => {
      this.header?.refreshLocalization();
      this.render();
    });

    bindExplorerEvents({
      root: this.root,
      handlers: this.handlers,
      pq: this.pq,
      beginPointerPress: (onScrollbar) => this.beginPointerPress(onScrollbar),
      endPointerPressForClick: () => {
        this.pointerPressed = false;
      },
      isProjectLocked: (project) => this.isProjectLocked(project),
      isProjectExpanded: (project) => this.expandedProjects.get(project) ?? false,
      isFiltered: () => this.filterText.trim().length > 0,
      setProjectExpandedState: (project, open) => {
        this.expandedProjects.set(project, open);
      },
      toggleModule: (name, project) => this.toggleModule(name, project),
      toggleFolder: (project, path) => this.toggleFolder(project, path),
      toggleTypeGroup: (project, group) => this.toggleTypeGroup(project, group),
      openDesigner: (module, project) => {
        this.noteManualOpen(module, project);
        this.handlers.openDesigner(module, project);
      },
      openProcedure: (module, line, project) => {
        this.noteManualOpen(module, project);
        this.unfoldingByHand = true;
        try {
          this.setExpandedModule(module, project, true, true);
        } finally {
          this.unfoldingByHand = false;
        }
        this.render();
        this.handlers.openProcedure(module, line, project);
      },
      selectAndOpenModule: (name, project) => {
        this.selected = name;
        this.selectedProject = project ?? null;
        this.noteManualOpen(name, project);
        this.unfoldingByHand = true;
        try {
          this.setExpandedModule(name, project, true, true);
        } finally {
          this.unfoldingByHand = false;
        }
        this.render();
        this.handlers.select(name, project);
        this.handlers.open(name, project);
      },
      selectModuleForContext: (name, kind, x, y, project) => {
        this.selected = name;
        this.selectedProject = project ?? null;
        this.render();
        this.handlers.select(name, this.selectedProject);
        this.handlers.context(name, kind, x, y, project);
      },
      render: (force) => this.render(force),
    });
  }

  private beginPointerPress(onScrollbar: boolean): void {
    this.clearPointerGuard?.();
    this.clearPointerGuard = null;
    if (onScrollbar) {
      return;
    }

    this.pointerPressed = true;
    const pressToken = ++this.pointerPressToken;
    const removeListeners = (): void => {
      window.removeEventListener("pointerup", releasePointer, true);
      window.removeEventListener("pointercancel", releasePointer, true);
      window.removeEventListener("blur", releasePointer);
      if (this.clearPointerGuard === removeListeners) {
        this.clearPointerGuard = null;
      }
    };
    const releasePointer = (): void => {
      removeListeners();
      window.setTimeout(() => {
        if (this.pointerPressToken !== pressToken) {
          return;
        }
        this.pointerPressed = false;
        if (this.renderDeferred) {
          this.renderDeferred = false;
          this.render(true);
        }
      }, 0);
    };
    this.clearPointerGuard = removeListeners;
    window.addEventListener("pointerup", releasePointer, true);
    window.addEventListener("pointercancel", releasePointer, true);
    window.addEventListener("blur", releasePointer);
  }

  /**
   * Highlights the destination project header row when dragging an exportable component over
   * another open, unlocked project in the Explorer (#493). Returns the target project name or null.
   */
  highlightProjectDropTarget(
    clientX: number,
    clientY: number,
    sourceProject: string | null,
  ): string | null {
    const found = findProjectDropTarget(this.root, clientX, clientY, sourceProject, (project) =>
      this.isProjectLocked(project),
    );
    if (!found) {
      this.clearProjectDropTarget();
      return null;
    }

    if (this.dropTargetRow !== found.headerRow) {
      this.dropTargetRow?.classList.remove("tree-drop-target");
      this.dropTargetRow = found.headerRow;
      this.dropTargetRow?.classList.add("tree-drop-target");
    }
    return found.project;
  }

  /** Names of all currently open unlocked projects in display order (#494, #514). */
  unlockedProjects(): string[] {
    return orderExplorerProjects(this.projects, currentSettings().explorerPersonalWorkbookMode)
      .filter((p) => !p.locked)
      .map((p) => p.name);
  }

  /** Clears any active inter-project drop highlight in the Explorer (#493). */
  clearProjectDropTarget(): void {
    this.dropTargetRow?.classList.remove("tree-drop-target");
    this.dropTargetRow = null;
  }

  /** The Explorer-visible workspace, respecting startup/personal project visibility (#514, #566). */
  snapshot(): ExplorerProject[] {
    return orderExplorerProjects(this.projects, currentSettings().explorerPersonalWorkbookMode);
  }

  /** All live open projects reported by the host, including hidden startup projects (#566). */
  allProjects(): ExplorerProject[] {
    return [...this.projects];
  }

  setProjects(projects: ExplorerProject[], host?: string): void {
    const hostChanged = host !== undefined && host !== this.hostApp;
    if (host !== undefined) {
      this.hostApp = host;
    }

    const key = JSON.stringify(projects);
    if (key === this.projectsKey) {
      if (hostChanged) {
        this.render();
      }
      return;
    }

    if (this.projectsKey !== "") {
      this.handlers.trace?.(`tree: projects push changed, ${diffExcerpt(this.projectsKey, key)}`);
    }

    this.projectsKey = key;
    this.projects = projects;
    this.folderTreeCache.clear();

    const liveProjects = new Set(projects.map((project) => project.name));
    const liveProjectsLower = new Set(projects.map((project) => project.name.toLowerCase()));
    for (const projectName of [...this.expandedProjects.keys()]) {
      if (!liveProjects.has(projectName)) {
        this.expandedProjects.delete(projectName);
      }
    }
    for (const folderKeyEntry of [...this.collapsedFolders]) {
      const sep = folderKeyEntry.indexOf("\0");
      if (sep >= 0 && !liveProjectsLower.has(folderKeyEntry.slice(0, sep))) {
        this.collapsedFolders.delete(folderKeyEntry);
      }
    }
    for (const typeGroupKeyEntry of [...this.collapsedTypeGroups]) {
      const sep = typeGroupKeyEntry.indexOf("\0");
      if (sep >= 0 && !liveProjectsLower.has(typeGroupKeyEntry.slice(0, sep))) {
        this.collapsedTypeGroups.delete(typeGroupKeyEntry);
      }
    }

    const names = new Set(
      projects.flatMap((project) =>
        project.components.map((component) => problemCountKey(project.name, component.name)),
      ),
    );
    for (const known of [...this.outlines.keys()]) {
      if (!names.has(known)) {
        this.outlines.delete(known);
      }
    }

    const personalMode = currentSettings().explorerPersonalWorkbookMode;
    const ordered = orderExplorerProjects(projects, personalMode);
    const firstUnlocked = ordered.find((p) => !p.locked) ?? ordered[0];
    const hasNonStartup = ordered.some((p) => !isPersonalWorkbook(p));
    if (!this.firstProjectsSeen && firstUnlocked) {
      this.firstProjectsSeen = true;
      if (!this.expandedProjects.has(firstUnlocked.name)) {
        this.expandedProjects.set(firstUnlocked.name, true);
      }
      if (hasNonStartup) {
        this.firstNonStartupExpanded = true;
        if (personalMode === "pinToBottom") {
          for (const project of ordered) {
            if (isPersonalWorkbook(project)) {
              this.expandedProjects.set(project.name, false);
            }
          }
        }
      }
    } else if (!hasNonStartup) {
      this.firstNonStartupExpanded = false;
    } else if (!this.firstNonStartupExpanded && hasNonStartup) {
      // Transitioned from startup-only projects to having a normal workbook open (#566):
      // expand the first unlocked non-startup workbook and auto-collapse startup projects under pinToBottom.
      this.firstNonStartupExpanded = true;
      const firstNormal = ordered.find((p) => !p.locked && !isPersonalWorkbook(p));
      if (firstNormal) {
        this.expandedProjects.set(firstNormal.name, true);
      }
      if (personalMode === "pinToBottom") {
        for (const project of ordered) {
          if (isPersonalWorkbook(project)) {
            this.expandedProjects.set(project.name, false);
          }
        }
      }
    }

    if (this.selected !== null) {
      const owner = this.ownerOf(this.selected, this.selectedProject ?? undefined);
      if (!owner || !names.has(problemCountKey(owner.name, this.selected))) {
        const activeOwner =
          this.active !== null
            ? this.ownerOf(this.active, this.activeProject ?? undefined)
            : undefined;
        if (
          this.active !== null &&
          activeOwner &&
          names.has(problemCountKey(activeOwner.name, this.active))
        ) {
          this.selected = this.active;
          this.selectedProject = this.activeProject;
        } else {
          this.selected = null;
          this.selectedProject = null;
        }
      }
    }

    if (this.expandedModules.size > 0) {
      const nextExpanded = new Map<string, { module: string; project: string | null }>();
      let nextLastKey: string | null = null;
      for (const [oldKey, entry] of this.expandedModules) {
        const owner = this.ownerOf(entry.module, entry.project ?? undefined);
        const ownerName = owner?.name ?? null;
        if (!ownerName || !names.has(problemCountKey(ownerName, entry.module))) {
          this.clearOutlineRefreshTimer(oldKey);
          continue;
        }
        const canonicalKey = problemCountKey(ownerName, entry.module);
        nextExpanded.set(canonicalKey, { module: entry.module, project: ownerName });
        if (oldKey === this.lastExpandedKey) {
          nextLastKey = canonicalKey;
        }
      }
      this.expandedModules.clear();
      for (const [k, v] of nextExpanded) {
        this.expandedModules.set(k, v);
      }
      this.lastExpandedKey = nextLastKey ?? this.lastKeyOf(this.expandedModules);
      if (this.expandedModules.size === 0) {
        this.manualModuleOverride = false;
      }
    }

    // Only auto-expand the active module on a projects push when no module is unfolded and the
    // developer has not manually toggled a module caret (for example, startup when setActive
    // landed before the first setProjects, or after the previously expanded module was removed).
    if (this.expandedModules.size === 0 && !this.manualModuleOverride && this.active !== null) {
      const activeOwner = this.ownerOf(this.active, this.activeProject ?? undefined);
      if (activeOwner && names.has(problemCountKey(activeOwner.name, this.active))) {
        this.setExpandedModule(this.active, this.activeProject ?? undefined, false, true);
      }
    }

    for (const [key, entry] of this.expandedModules) {
      if (entry.project && names.has(key) && !this.outlineFetching.has(key)) {
        void this.fetchOutline(entry.module, entry.project);
      }
    }

    this.render();
  }

  /** The project a module belongs to: the one named, or the first visible project holding it (#566). */
  private ownerOf(name: string, project?: string): ExplorerProject | undefined {
    const lower = name.toLowerCase();
    if (project) {
      return this.projects.find((one) => one.name.toLowerCase() === project.toLowerCase());
    }
    const visible = orderExplorerProjects(
      this.projects,
      currentSettings().explorerPersonalWorkbookMode,
    );
    return (
      visible.find((one) =>
        one.components.some((component) => component.name.toLowerCase() === lower),
      ) ??
      this.projects.find((one) =>
        one.components.some((component) => component.name.toLowerCase() === lower),
      )
    );
  }

  private noteManualOpen(name: string, project?: string): void {
    const ownerName = this.ownerOf(name, project)?.name ?? project ?? null;
    this.pendingManualOpen = {
      module: name,
      project: ownerName,
      expiresAt: Date.now() + 2500,
    };
    this.manualModuleOverride = false;
  }

  private consumeManualOpen(name: string, project?: string): boolean {
    const pending = this.pendingManualOpen;
    if (!pending) {
      return false;
    }
    if (Date.now() > pending.expiresAt) {
      this.pendingManualOpen = null;
      return false;
    }
    if (pending.module.toLowerCase() !== name.toLowerCase()) {
      return false;
    }
    const incomingProject = (project ?? this.ownerOf(name, project)?.name ?? "").toLowerCase();
    const pendingProject = (pending.project ?? "").toLowerCase();
    if (
      pendingProject.length > 0 &&
      incomingProject.length > 0 &&
      pendingProject !== incomingProject
    ) {
      return false;
    }
    this.pendingManualOpen = null;
    return true;
  }

  setActive(name: string | null, project?: string, face: string | null = null): void {
    const nextFace = face ?? null;
    const wasManualOpen = name !== null && this.consumeManualOpen(name, project);
    if (
      name === this.active &&
      (project ?? null) === this.activeProject &&
      nextFace === this.activeFace
    ) {
      return;
    }

    this.active = name;
    this.activeProject = project ?? null;
    this.activeFace = nextFace;
    this.selected = name;
    this.selectedProject = project ?? null;
    this.manualModuleOverride = false;
    if (!wasManualOpen) {
      this.pendingManualOpen = null;
    }
    if (name) {
      this.setExpandedModule(name, project, wasManualOpen, true);
    }

    this.render();
  }

  /**
   * Refreshes matching unfolded module procedures when the engine comes online, analysis
   * finishes seeding, or live document text changes (#562, #579).
   */
  refreshExpandedOutline(module?: string, project?: string | null, immediate = false): void {
    if (this.expandedModules.size === 0) {
      return;
    }

    const targets: [string, { module: string; project: string | null }][] = [];
    if (module === undefined) {
      for (const pair of this.expandedModules) {
        targets.push(pair);
      }
    } else {
      const modLower = module.toLowerCase();
      const projLower = project ? project.toLowerCase() : null;
      for (const [key, entry] of this.expandedModules) {
        if (entry.module.toLowerCase() !== modLower) {
          continue;
        }
        if (projLower && entry.project && entry.project.toLowerCase() !== projLower) {
          continue;
        }
        targets.push([key, entry]);
      }
    }

    if (targets.length === 0) {
      return;
    }

    for (const [key, entry] of targets) {
      if (immediate) {
        this.clearOutlineRefreshTimer(key);
        void this.fetchOutline(entry.module, entry.project);
        continue;
      }

      this.clearOutlineRefreshTimer(key);
      const timer = setTimeout(() => {
        this.outlineRefreshTimers.delete(key);
        const current = this.expandedModules.get(key);
        if (current) {
          void this.fetchOutline(current.module, current.project);
        }
      }, 250);
      this.outlineRefreshTimers.set(key, timer);
    }
  }

  /** Puts the selection back on the module that is actually open. */
  restoreSelectionToActive(): void {
    if (this.selected === this.active && this.selectedProject === this.activeProject) {
      return;
    }

    this.selected = this.active;
    this.selectedProject = this.activeProject;
    this.render();

    if (this.active) {
      this.handlers.select(this.active, this.activeProject);
    }
  }

  /** Problem counts and highest severity by component, so a defect is visible without opening the module. */
  setProblemCounts(counts: Map<string, ProblemBadgeSummary>): void {
    const same =
      counts.size === this.problemCounts.size &&
      [...counts].every(([name, entry]) => {
        const prev = this.problemCounts.get(name);
        return prev?.count === entry.count && prev?.badgeType === entry.badgeType;
      });
    if (same) {
      return;
    }

    this.handlers.trace?.(`tree: counts push changed, ${countsDelta(this.problemCounts, counts)}`);
    const previousCounts = this.problemCounts;
    this.problemCounts = counts;

    for (const [key, entry] of this.expandedModules) {
      const prev = previousCounts.get(key);
      const next = counts.get(key);
      const changed = prev?.count !== next?.count || prev?.badgeType !== next?.badgeType;
      if (changed || !this.outlines.has(key)) {
        void this.fetchOutline(entry.module, entry.project);
      }
    }

    this.render();
  }

  /**
   * Unfolds a module's procedures and opens its project and ancestor folders. Collapsing other
   * expanded modules is governed by `explorerModuleAutoCollapse` (#579); collapsing sibling
   * folders and other projects is governed by `explorerFolderAutoCollapse` (#562).
   */
  private setExpandedModule(
    name: string,
    project?: string,
    manual = false,
    syncAttention = !manual,
  ): void {
    if (!currentSettings().treeFollowsEditor && !this.unfoldingByHand) {
      return;
    }

    const owner = this.ownerOf(name, project);
    const ownerName = owner?.name ?? null;
    const outlineKey = problemCountKey(ownerName, name);

    const moduleCollapseMode = currentSettings().explorerModuleAutoCollapse;
    const shouldCollapseOtherModules =
      moduleCollapseMode === "always" || (moduleCollapseMode === "onEditorFollow" && !manual);
    if (shouldCollapseOtherModules) {
      for (const existingKey of [...this.expandedModules.keys()]) {
        if (existingKey !== outlineKey) {
          this.expandedModules.delete(existingKey);
          this.clearOutlineRefreshTimer(existingKey);
        }
      }
    }

    const alreadyExpanded = this.expandedModules.has(outlineKey);
    this.expandedModules.set(outlineKey, { module: name, project: ownerName });
    this.lastExpandedKey = outlineKey;
    if (
      !alreadyExpanded ||
      !this.outlines.has(outlineKey) ||
      (this.outlines.get(outlineKey)?.length ?? 0) === 0
    ) {
      // Fetch on first unfold, or recover when an initial pre-open outline request failed or
      // returned empty before the module finished opening (#562).
      void this.fetchOutline(name, ownerName);
    }

    const collapseMode = currentSettings().explorerFolderAutoCollapse;
    const shouldCollapseOthers =
      collapseMode === "always" || (collapseMode === "onEditorFollow" && !manual);
    const shouldUpdateAttention = syncAttention || collapseMode === "always";
    const forceCollapse = manual && collapseMode === "always";
    const ownerHidden =
      owner !== undefined &&
      currentSettings().explorerPersonalWorkbookMode === "hidden" &&
      isPersonalWorkbook(owner);

    if (owner && !ownerHidden) {
      this.followFolders(owner, name, shouldCollapseOthers, shouldUpdateAttention, forceCollapse);
      this.followTypeGroups(
        owner,
        name,
        shouldCollapseOthers,
        shouldUpdateAttention,
        forceCollapse,
      );
      if (shouldUpdateAttention && this.attentionProject !== owner.name) {
        if (
          this.attentionProject !== null &&
          shouldCollapseOthers &&
          currentSettings().treeFollowsEditor
        ) {
          for (const proj of this.projects) {
            this.expandedProjects.set(proj.name, proj.name === owner.name);
          }
        }
        this.attentionProject = owner.name;
      }
      this.expandedProjects.set(owner.name, true);
    }
  }

  private followFolders(
    owner: ExplorerProject,
    name: string,
    shouldCollapseOthers: boolean,
    shouldUpdateAttention: boolean,
    forceCollapse = false,
  ): void {
    const lower = name.toLowerCase();
    const component = owner.components.find((one) => one.name.toLowerCase() === lower);
    const folder = component ? this.effectiveFolder(owner, component) : null;
    const path = ancestorPaths(folder);
    const attention = this.folderStateKey(owner.name, path[path.length - 1] ?? "");
    const folderChanged = this.attentionFolder !== attention;
    if (shouldUpdateAttention && folderChanged) {
      this.attentionFolder = attention;
    }
    if (shouldCollapseOthers && ((shouldUpdateAttention && folderChanged) || forceCollapse)) {
      const onPath = new Set(path.map((one) => folderKey(one)));
      for (const one of allFolders(this.folderTreeOf(owner))) {
        if (!onPath.has(folderKey(one.path))) {
          this.collapsedFolders.add(this.folderStateKey(owner.name, one.path));
        }
      }
    }
    for (const one of path) {
      this.collapsedFolders.delete(this.folderStateKey(owner.name, one));
    }
  }

  private followTypeGroups(
    owner: ExplorerProject,
    name: string,
    shouldCollapseOthers: boolean,
    shouldUpdateAttention: boolean,
    forceCollapse = false,
  ): void {
    const lower = name.toLowerCase();
    const component = owner.components.find((one) => one.name.toLowerCase() === lower);
    if (!component) {
      return;
    }
    const groupId = typeGroupIdOf(component.kind);
    const attention = this.typeGroupStateKey(owner.name, groupId);
    const groupChanged = this.attentionTypeGroup !== attention;
    if (shouldUpdateAttention && groupChanged) {
      this.attentionTypeGroup = attention;
    }
    if (
      currentSettings().explorerView === "type" &&
      shouldCollapseOthers &&
      ((shouldUpdateAttention && groupChanged) || forceCollapse)
    ) {
      for (const id of TYPE_GROUP_ORDER) {
        if (id !== groupId) {
          this.collapsedTypeGroups.add(this.typeGroupStateKey(owner.name, id));
        }
      }
    }
    this.collapsedTypeGroups.delete(attention);
  }

  /** Folds the tree all the way back: every module's procedures, folders/type groups, and projects. */
  collapseAll(force = false): void {
    if (!force && !currentSettings().treeFollowsEditor) {
      return;
    }

    const visibleProjects = orderExplorerProjects(
      this.projects,
      currentSettings().explorerPersonalWorkbookMode,
    );
    const soleProject = visibleProjects.length <= 1;
    const hasOpenPq = this.pq.hasExpanded();
    const view = currentSettings().explorerView;
    const inFoldersView = view === "folders";
    const inTypeView = view === "type";
    const shouldCollapseFolders =
      inFoldersView && (force || currentSettings().explorerFolderAutoCollapse !== "keepOpen");
    const shouldCollapseTypeGroups =
      inTypeView && (force || currentSettings().explorerFolderAutoCollapse !== "keepOpen");
    const shouldCollapseModules =
      force || currentSettings().explorerModuleAutoCollapse !== "keepOpen";
    const sort = currentSettings().explorerSort;

    const wasUnfolded =
      (shouldCollapseModules && this.expandedModules.size > 0) ||
      hasOpenPq ||
      (!soleProject && [...this.expandedProjects.values()].some((open) => open)) ||
      (shouldCollapseFolders &&
        visibleProjects.some((project) =>
          allFolders(this.folderTreeOf(project)).some((folder) =>
            this.isFolderExpanded(project.name, folder.path),
          ),
        )) ||
      (shouldCollapseTypeGroups &&
        visibleProjects.some((project) =>
          buildTypeGroups(project.components, sort).some((group) =>
            this.isTypeGroupExpanded(project.name, group.id),
          ),
        ));

    if (!wasUnfolded) {
      return;
    }

    if (shouldCollapseModules) {
      this.expandedModules.clear();
      this.lastExpandedKey = null;
      this.manualModuleOverride = false;
      this.clearOutlineRefreshTimers();
    }
    this.pq.collapseAll(this.projects);

    if (shouldCollapseFolders) {
      for (const project of this.projects) {
        for (const folder of allFolders(this.folderTreeOf(project))) {
          this.collapsedFolders.add(this.folderStateKey(project.name, folder.path));
        }
      }
      this.attentionFolder = null;
    }

    if (shouldCollapseTypeGroups) {
      for (const project of this.projects) {
        for (const group of buildTypeGroups(project.components, sort)) {
          this.collapsedTypeGroups.add(this.typeGroupStateKey(project.name, group.id));
        }
      }
      this.attentionTypeGroup = null;
    }

    if (!soleProject) {
      this.expandedProjects.clear();
      this.attentionProject = null;
    }

    this.render();
  }

  /** The tree as data, for the xlide api's `ui` route. */
  treeState(): ExplorerSnapshot {
    const pqSnap = this.pq.snapshot();
    return {
      selected: this.selected,
      active: this.active,
      attentionProject: this.attentionProject,
      unfolded: this.primaryUnfolded(),
      unfoldedModules: [...this.expandedModules.values()].map((entry) => ({
        module: entry.module,
        project: entry.project,
      })),
      follows: currentSettings().treeFollowsEditor,
      view: currentSettings().explorerView,
      sort: currentSettings().explorerSort,
      currentProcedure: this.currentProcedure === null ? null : { ...this.currentProcedure },
      projects: this.projects.map((project) => ({
        name: project.name,
        locked: project.locked === true,
        ignored: project.ignored === true,
        startup: isPersonalWorkbook(project),
        expanded: !project.locked && (this.expandedProjects.get(project.name) ?? false),
        folders: allFolders(this.folderTreeOf(project)).map((folder) => ({
          path: folder.path,
          expanded: this.isFolderExpanded(project.name, folder.path),
          modules: countModules(folder),
        })),
        typeGroups: buildTypeGroups(project.components, currentSettings().explorerSort).map(
          (group) => ({
            id: group.id,
            label: uiT(typeGroupLabelKey(group.id, this.hostApp)),
            expanded: this.isTypeGroupExpanded(project.name, group.id),
            modules: group.components.length,
          }),
        ),
        modules: project.components.map((component) => ({
          name: component.name,
          kind: kindMeta(component.kind).type,
          folder: component.folder ?? null,
          problems:
            this.problemCounts.get(problemCountKey(project.name, component.name))?.count ?? 0,
          unfolded: this.isUnfolded(component.name, project.name),
          procedures: (this.outlines.get(problemCountKey(project.name, component.name)) ?? []).map(
            (one) => ({ ...one }),
          ),
        })),
      })),
      ...(pqSnap ? { powerQuery: pqSnap } : {}),
    };
  }

  /** Opens or shuts a folder the way its row does. False when no such folder is drawn. */
  setFolderExpanded(named: string, path: string, open: boolean): boolean {
    const project = this.projects.find((one) => one.name === named);
    if (
      !project ||
      !allFolders(this.folderTreeOf(project)).some(
        (folder) => folderKey(folder.path) === folderKey(path),
      )
    ) {
      return false;
    }

    const key = this.folderStateKey(named, path);
    if (open) {
      this.collapsedFolders.delete(key);
    } else {
      this.collapsedFolders.add(key);
    }
    this.render();
    return true;
  }

  /** Opens or shuts a Type view bucket row the way a click does (#631). False when absent. */
  setTypeGroupExpanded(named: string, group: string, open: boolean): boolean {
    const project = this.projects.find((one) => one.name === named);
    if (!project) {
      return false;
    }
    const lower = group.trim().toLowerCase();
    const matched = buildTypeGroups(project.components, currentSettings().explorerSort).find(
      (one) => one.id.toLowerCase() === lower,
    );
    if (!matched) {
      return false;
    }

    const key = this.typeGroupStateKey(project.name, matched.id);
    if (open) {
      this.collapsedTypeGroups.delete(key);
    } else {
      this.collapsedTypeGroups.add(key);
    }
    this.render();
    return true;
  }

  /** Where the caret is, so the tree can mark the procedure it is in. */
  setCaret(
    module: string | null,
    project: string | null,
    line: number,
    procedure: string | null,
  ): void {
    const next =
      module !== null && procedure !== null ? { module, project, name: procedure, line } : null;
    const same =
      (this.currentProcedure === null && next === null) ||
      (this.currentProcedure !== null &&
        next !== null &&
        this.currentProcedure.module === next.module &&
        this.currentProcedure.project === next.project &&
        this.currentProcedure.name === next.name &&
        this.markedRow(this.currentProcedure) === this.markedRow(next));
    this.currentProcedure = next;
    if (!same && !this.moveMark(next)) {
      this.render();
    }
  }

  private moveMark(
    next: { module: string; project: string | null; name: string; line: number } | null,
  ): boolean {
    const line = next === null ? null : this.markedRow(next);
    return moveProcedureMarkInDom(
      this.root,
      (module, project) => this.isModuleUnfolded(module, project),
      next,
      line,
    );
  }

  /** The line of the outline row the mark sits on, resolved the same way the render resolves it. */
  private markedRow(current: {
    module: string;
    project: string | null;
    name: string;
    line: number;
  }): number | null {
    const resolvedProject =
      current.project ??
      this.ownerOf(current.module)?.name ??
      this.primaryUnfolded()?.project ??
      null;
    const rows = (this.outlines.get(problemCountKey(resolvedProject, current.module)) ?? []).filter(
      (one) => one.name === current.name,
    );
    if (rows.length === 0) {
      return null;
    }
    const below = rows.filter((one) => one.line <= current.line);
    return (below[below.length - 1] ?? rows[0])!.line;
  }

  private folderStateKey(project: string, path: string): string {
    return `${project.toLowerCase()}\0${folderKey(path)}`;
  }

  private isFolderExpanded(project: string, path: string): boolean {
    return !this.collapsedFolders.has(this.folderStateKey(project, path));
  }

  private toggleFolder(project: string, path: string): void {
    this.setFolderExpanded(project, path, !this.isFolderExpanded(project, path));
  }

  private typeGroupStateKey(project: string, group: TypeGroupId): string {
    return `${project.toLowerCase()}\0${group}`;
  }

  private isTypeGroupExpanded(project: string, group: TypeGroupId): boolean {
    return !this.collapsedTypeGroups.has(this.typeGroupStateKey(project, group));
  }

  private toggleTypeGroup(project: string, group: TypeGroupId): void {
    this.setTypeGroupExpanded(project, group, !this.isTypeGroupExpanded(project, group));
  }

  /** True when at least one module in the project declares an '@Folder annotation. */
  private hasExplicitFolders(project: ExplorerProject): boolean {
    return project.components.some((component) => folderSegments(component.folder).length > 0);
  }

  /** The folder path a component belongs to in Folders view. */
  private effectiveFolder(project: ExplorerProject, component: ExplorerComponent): string | null {
    return this.hasExplicitFolders(project)
      ? (component.folder ?? null)
      : kindFolderName(component.kind);
  }

  /** The project's modules arranged into folders, respecting the active sort order. */
  private folderTreeOf(project: ExplorerProject): FolderNode<ExplorerComponent> {
    const sort = currentSettings().explorerSort;
    if (this.folderTreeCacheSort !== sort) {
      this.folderTreeCache.clear();
      this.folderTreeCacheSort = sort;
    }

    const cached = this.folderTreeCache.get(project.name);
    if (cached) {
      return cached;
    }

    const order = moduleOrder(sort);
    let tree: FolderNode<ExplorerComponent>;
    if (this.hasExplicitFolders(project)) {
      tree = buildFolderTree(project.components, order);
    } else {
      tree = buildFolderTree(
        project.components.map((component) => ({
          ...component,
          folder: kindFolderName(component.kind),
        })),
        order,
      );
      if (sort !== "name") {
        tree.folders.sort(
          (a, b) =>
            kindFolderOrder(a.name) - kindFolderOrder(b.name) ||
            compareLocaleStrings(a.name, b.name),
        );
      }
    }

    this.folderTreeCache.set(project.name, tree);
    return tree;
  }

  /** Opens or shuts a project the way its row does, for a script that would otherwise click. */
  setProjectExpanded(named: string, open: boolean): boolean {
    if (!this.projects.some((project) => project.name === named && !project.locked)) {
      return false;
    }

    this.expandedProjects.set(named, open);
    this.render();
    return true;
  }

  isProjectLocked(named: string): boolean {
    return this.projects.find((project) => project.name === named)?.locked === true;
  }

  isProjectIgnored(named: string): boolean {
    return this.projects.find((project) => project.name === named)?.ignored === true;
  }

  /** Unfolds a module's procedures the way its chevron does. */
  unfold(module: string, project?: string): void {
    this.toggleModule(module, project);
  }

  private clearOutlineRefreshTimer(key: string): void {
    const timer = this.outlineRefreshTimers.get(key);
    if (timer !== undefined) {
      clearTimeout(timer);
      this.outlineRefreshTimers.delete(key);
    }
  }

  private clearOutlineRefreshTimers(): void {
    for (const timer of this.outlineRefreshTimers.values()) {
      clearTimeout(timer);
    }
    this.outlineRefreshTimers.clear();
  }

  private lastKeyOf(map: Map<string, { module: string; project: string | null }>): string | null {
    let last: string | null = null;
    for (const key of map.keys()) {
      last = key;
    }
    return last;
  }

  /** Primary unfolded module for backward-compatible `treeState().unfolded` callers. */
  private primaryUnfolded(): { module: string; project: string | null } | null {
    if (this.expandedModules.size === 0) {
      return null;
    }
    if (this.active !== null) {
      const activeOwner =
        this.ownerOf(this.active, this.activeProject ?? undefined)?.name ?? this.activeProject;
      const activeHit = this.expandedModules.get(problemCountKey(activeOwner, this.active));
      if (activeHit) {
        return { module: activeHit.module, project: activeHit.project };
      }
    }
    if (this.lastExpandedKey !== null) {
      const lastHit = this.expandedModules.get(this.lastExpandedKey);
      if (lastHit) {
        return { module: lastHit.module, project: lastHit.project };
      }
    }
    const lastKey = this.lastKeyOf(this.expandedModules);
    const fallback = lastKey !== null ? this.expandedModules.get(lastKey) : undefined;
    return fallback ? { module: fallback.module, project: fallback.project } : null;
  }

  /** Whether any unfolded entry matches `(module, project)` (null project matches any owner). */
  private isModuleUnfolded(module: string, project: string | null): boolean {
    if (this.expandedModules.size === 0) {
      return false;
    }
    if (project !== null) {
      return this.expandedModules.has(problemCountKey(project, module));
    }
    const lower = module.toLowerCase();
    for (const entry of this.expandedModules.values()) {
      if (entry.module.toLowerCase() === lower) {
        return true;
      }
    }
    return false;
  }

  /** Whether this project's copy of the module is unfolded. */
  private isUnfolded(module: string, project: string): boolean {
    return this.expandedModules.has(problemCountKey(project, module));
  }

  private toggleModule(name: string, project?: string): void {
    this.manualModuleOverride = true;
    const ownerName = this.ownerOf(name, project)?.name ?? project ?? null;
    let existingKey: string | null = problemCountKey(ownerName, name);
    if (!this.expandedModules.has(existingKey)) {
      existingKey = null;
      if (!project) {
        const lower = name.toLowerCase();
        for (const [key, entry] of this.expandedModules) {
          if (entry.module.toLowerCase() === lower) {
            existingKey = key;
            break;
          }
        }
      }
    }

    if (existingKey !== null) {
      this.expandedModules.delete(existingKey);
      this.clearOutlineRefreshTimer(existingKey);
      if (this.lastExpandedKey === existingKey) {
        this.lastExpandedKey = this.lastKeyOf(this.expandedModules);
      }
    } else {
      this.unfoldingByHand = true;
      try {
        this.setExpandedModule(name, project, true, false);
      } finally {
        this.unfoldingByHand = false;
      }
    }
    this.render();
  }

  private scheduleOutlineRender(): void {
    this.outlineRenderDirty = true;
    if (this.outlineRenderPending) {
      return;
    }
    this.outlineRenderPending = true;
    queueMicrotask(() => {
      this.outlineRenderPending = false;
      if (this.outlineRenderDirty) {
        this.render();
      }
    });
  }

  private async fetchOutline(module: string, project?: string | null): Promise<void> {
    const owner = project !== undefined ? project : (this.ownerOf(module)?.name ?? null);
    const fetchKey = problemCountKey(owner, module);

    if (this.outlineFetching.has(fetchKey)) {
      this.outlineRefetch.add(fetchKey);
      return;
    }

    this.outlineFetching.add(fetchKey);
    try {
      const procedures = await this.handlers.outline(module, owner ?? undefined);
      if (this.expandedModules.has(fetchKey)) {
        this.applyOutline(module, owner, procedures);
      }
    } catch {
      // Keep existing outline state on transient bridge/host errors.
    } finally {
      this.outlineFetching.delete(fetchKey);
      if (this.outlineRefetch.delete(fetchKey) && this.expandedModules.has(fetchKey)) {
        void this.fetchOutline(module, owner);
      }
    }
  }

  private applyOutline(
    module: string,
    project: string | null,
    procedures: ExplorerProcedure[] | null,
  ): void {
    const key = problemCountKey(project, module);
    if (procedures === null || !this.expandedModules.has(key)) {
      return;
    }

    const known = this.outlines.get(key);
    if (
      known &&
      known.length === procedures.length &&
      known.every(
        (procedure, i) =>
          procedure.name === procedures[i]?.name &&
          procedure.kind === procedures[i]?.kind &&
          procedure.line === procedures[i]?.line &&
          procedure.visibility === procedures[i]?.visibility &&
          procedure.detail === procedures[i]?.detail,
      )
    ) {
      return;
    }

    this.outlines.set(key, procedures);
    this.scheduleOutlineRender();
  }

  private render(force = false): void {
    if (this.pointerPressed && !force) {
      this.renderDeferred = true;
      return;
    }
    this.renderDeferred = false;
    this.outlineRenderDirty = false;

    this.drawnView = renderExplorerTree({
      root: this.root,
      projects: this.projects,
      filterText: this.filterText,
      active: this.active,
      activeProject: this.activeProject,
      activeFace: this.activeFace,
      selected: this.selected,
      selectedProject: this.selectedProject,
      currentProcedure: this.currentProcedure,
      problemCounts: this.problemCounts,
      outlines: this.outlines,
      pq: this.pq,
      hostApp: this.hostApp,
      isProjectExpanded: (project) => this.expandedProjects.get(project) ?? false,
      isFolderExpanded: (project, path) => this.isFolderExpanded(project, path),
      isTypeGroupExpanded: (project, group) => this.isTypeGroupExpanded(project, group),
      hasExplicitFolders: (project) => this.hasExplicitFolders(project),
      folderTreeOf: (project) => this.folderTreeOf(project),
      isUnfolded: (module, project) => this.isUnfolded(module, project),
      markedRow: (current) => this.markedRow(current),
    });
  }

  /** Attaches the Power Query workbook store and action handlers (Excel host). */
  setPowerQueryStore(store: PowerQueryStore, handlers: ExplorerPowerQueryHandlers): void {
    this.pq.attach(store, handlers, () => this.render());
  }

  /** Highlights the active Power Query tab row in the Explorer tree. */
  setActivePowerQuery(project: string | null, queryName: string | null): void {
    if (this.pq.setActiveQuery(project, queryName)) {
      this.render();
    }
  }

  /** Marks the active M step row under an unfolded Power Query without rebuilding the tree. */
  setPowerQueryCaret(
    project: string | null,
    queryName: string | null,
    line: number,
    stepName: string | null,
  ): void {
    this.pq.setCaret(this.root, project, queryName, line, stepName);
  }

  /**
   * Migrates expanded project, unfolded module, outline, folder, Type-view bucket, selection,
   * and Power Query tree keys in place when a workbook changes identity on `Save As` (#658).
   */
  renameProject(oldProject: string, newProject: string): void {
    const oldTrimmed = oldProject.trim();
    const nextTrimmed = newProject.trim();
    const oldLow = oldTrimmed.toLowerCase();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }

    for (const [key, val] of [...this.expandedProjects]) {
      if (key.toLowerCase() === oldLow) {
        this.expandedProjects.delete(key);
        this.expandedProjects.set(nextTrimmed, val);
      }
    }
    for (const [key, val] of [...this.folderTreeCache]) {
      if (key.toLowerCase() === oldLow) {
        this.folderTreeCache.delete(key);
        this.folderTreeCache.set(nextTrimmed, val);
      }
    }

    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextLow}\0`;
    const rekeyPrefixedSet = (set: Set<string>): void => {
      for (const key of [...set]) {
        if (key.startsWith(prefix)) {
          set.delete(key);
          set.add(`${nextPrefix}${key.slice(prefix.length)}`);
        }
      }
    };
    const rekeyPrefixedMap = <T>(map: Map<string, T>, mapVal?: (v: T) => T): void => {
      const entries = [...map.entries()];
      if (!entries.some(([k]) => k.startsWith(prefix))) {
        return;
      }
      map.clear();
      for (const [k, v] of entries) {
        if (k.startsWith(prefix)) {
          map.set(`${nextPrefix}${k.slice(prefix.length)}`, mapVal ? mapVal(v) : v);
        } else {
          map.set(k, v);
        }
      }
    };

    rekeyPrefixedMap(this.problemCounts);
    rekeyPrefixedMap(this.outlines);
    rekeyPrefixedMap(this.expandedModules, (v) => ({ ...v, project: nextTrimmed }));
    if (this.lastExpandedKey?.startsWith(prefix)) {
      this.lastExpandedKey = `${nextPrefix}${this.lastExpandedKey.slice(prefix.length)}`;
    }
    rekeyPrefixedSet(this.collapsedFolders);
    rekeyPrefixedSet(this.collapsedTypeGroups);
    rekeyPrefixedSet(this.outlineFetching);
    rekeyPrefixedSet(this.outlineRefetch);
    for (const key of [...this.outlineRefreshTimers.keys()]) {
      if (key.startsWith(prefix)) {
        this.clearOutlineRefreshTimer(key);
      }
    }

    if (this.activeProject?.toLowerCase() === oldLow) {
      this.activeProject = nextTrimmed;
    }
    if (this.selectedProject?.toLowerCase() === oldLow) {
      this.selectedProject = nextTrimmed;
    }
    if (this.attentionProject?.toLowerCase() === oldLow) {
      this.attentionProject = nextTrimmed;
    }
    if (this.attentionFolder?.startsWith(prefix)) {
      this.attentionFolder = `${nextPrefix}${this.attentionFolder.slice(prefix.length)}`;
    }
    if (this.attentionTypeGroup?.startsWith(prefix)) {
      this.attentionTypeGroup = `${nextPrefix}${this.attentionTypeGroup.slice(prefix.length)}`;
    }
    if (this.currentProcedure?.project?.toLowerCase() === oldLow) {
      this.currentProcedure = { ...this.currentProcedure, project: nextTrimmed };
    }
    if (this.pendingManualOpen?.project?.toLowerCase() === oldLow) {
      this.pendingManualOpen = { ...this.pendingManualOpen, project: nextTrimmed };
    }

    let renamedInList = false;
    this.projects = this.projects.map((proj) => {
      if (proj.name.toLowerCase() === oldLow) {
        renamedInList = true;
        return { ...proj, name: nextTrimmed };
      }
      return proj;
    });
    if (renamedInList) {
      this.projectsKey = "";
    }

    this.pq.renameProject(oldTrimmed, nextTrimmed);
    if (renamedInList) {
      this.render();
    }
  }
}
