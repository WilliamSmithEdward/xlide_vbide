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
import { currentSettings, onSettingsApplied, type PersonalWorkbookMode } from "./settings.js";
import { compareLocaleStrings, onDidChangeUiLanguage } from "./i18n.js";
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
  type ExplorerComponent,
  type ExplorerHandlers,
  type ExplorerPowerQueryHandlers,
  type ExplorerProcedure,
  type ExplorerProject,
  type ExplorerSnapshot,
  type ExplorerSort,
  type ExplorerView,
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
  componentOrder,
  isPersonalWorkbook,
  kindFolderLabelKey,
  kindFolderName,
  moduleOrder,
  orderExplorerProjects,
  problemCountKey,
  type ExplorerComponent,
  type ExplorerHandlers,
  type ExplorerPowerQueryHandlers,
  type ExplorerProcedure,
  type ExplorerProject,
  type ExplorerSnapshot,
  type ExplorerSort,
  type ExplorerView,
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
  private selectedProject: string | null = null;
  private problemCounts = new Map<string, ProblemBadgeSummary>();

  /** Which projects are open. They start closed; the first one is opened on arrival. */
  private readonly expandedProjects = new Map<string, boolean>();

  /** The one module whose procedures are unfolded: the accordion. */
  private expandedModule: string | null = null;

  /** The project that module belongs to, so a shared name unfolds the right project's list. */
  private expandedModuleProject: string | null = null;

  /** The project the attention is in, so collapsing others happens only when it moves. */
  private attentionProject: string | null = null;

  /** The folder the attention is in (project and path), so folding the others happens only when it moves. */
  private attentionFolder: string | null = null;

  /** Fetched procedures by module, dropped whenever the project set is republished. */
  private readonly outlines = new Map<string, ExplorerProcedure[]>();

  private firstProjectsSeen = false;
  private firstNonStartupExpanded = false;

  /** Fires when startup/personal visibility changes so dependent pickers stay in sync (#566). */
  onVisibilityChanged?: () => void;

  /** Folded folders, by project and path. Folders start OPEN. */
  private readonly collapsedFolders = new Set<string>();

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

  /** Debounces outline refetches when live document text edits arrive for the unfolded module. */
  private outlineRefreshTimer: ReturnType<typeof setTimeout> | undefined;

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

  setProjects(projects: ExplorerProject[]): void {
    const key = JSON.stringify(projects);
    if (key === this.projectsKey) {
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

    if (this.expandedModule !== null) {
      const owner = this.unfoldedProject();
      if (!owner || !names.has(problemCountKey(owner, this.expandedModule))) {
        this.expandedModule = null;
        this.expandedModuleProject = null;
        this.manualModuleOverride = false;
      } else {
        this.expandedModuleProject = owner;
      }
    }

    // Only auto-expand the active module on a projects push when no module is unfolded and the
    // developer has not manually toggled a module caret (for example, startup when setActive
    // landed before the first setProjects, or after the previously expanded module was removed).
    if (this.expandedModule === null && !this.manualModuleOverride && this.active !== null) {
      const activeOwner = this.ownerOf(this.active, this.activeProject ?? undefined);
      if (activeOwner && names.has(problemCountKey(activeOwner.name, this.active))) {
        this.setExpandedModule(this.active, this.activeProject ?? undefined, false, true);
      }
    }

    if (this.expandedModule) {
      const owner = this.unfoldedProject();
      if (
        owner &&
        names.has(problemCountKey(owner, this.expandedModule)) &&
        !this.outlineFetching.has(problemCountKey(owner, this.expandedModule))
      ) {
        void this.fetchOutline(this.expandedModule, owner);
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

  setActive(name: string | null, project?: string): void {
    const wasManualOpen = name !== null && this.consumeManualOpen(name, project);
    if (name === this.active && (project ?? null) === this.activeProject) {
      return;
    }

    this.active = name;
    this.activeProject = project ?? null;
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
   * Refreshes the currently unfolded module's procedures when the engine comes online, analysis
   * finishes seeding, or live document text changes (#562).
   */
  refreshExpandedOutline(module?: string, project?: string | null, immediate = false): void {
    if (this.expandedModule === null) {
      return;
    }
    const expanded = this.expandedModule;
    const owner = this.unfoldedProject();
    if (module !== undefined) {
      if (expanded.toLowerCase() !== module.toLowerCase()) {
        return;
      }
      if (project && owner && project.toLowerCase() !== owner.toLowerCase()) {
        return;
      }
    }

    if (immediate) {
      if (this.outlineRefreshTimer !== undefined) {
        clearTimeout(this.outlineRefreshTimer);
        this.outlineRefreshTimer = undefined;
      }
      void this.fetchOutline(expanded, owner);
      return;
    }

    if (this.outlineRefreshTimer !== undefined) {
      clearTimeout(this.outlineRefreshTimer);
    }
    this.outlineRefreshTimer = setTimeout(() => {
      this.outlineRefreshTimer = undefined;
      if (
        this.expandedModule !== null &&
        this.expandedModule.toLowerCase() === expanded.toLowerCase()
      ) {
        void this.fetchOutline(this.expandedModule, this.unfoldedProject());
      }
    }, 250);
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
    this.problemCounts = counts;

    if (this.expandedModule) {
      void this.fetchOutline(this.expandedModule, this.unfoldedProject());
    }

    this.render();
  }

  /**
   * The accordion: this module's procedures unfold and every other module folds. Its project
   * opens; sibling folders and other projects collapse only when configured by
   * `explorerFolderAutoCollapse` (#562).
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
    const sameExpanded =
      this.expandedModule !== null &&
      this.expandedModule.toLowerCase() === name.toLowerCase() &&
      (this.expandedModuleProject ?? "").toLowerCase() === (ownerName ?? "").toLowerCase();
    if (!sameExpanded) {
      this.expandedModule = name;
      this.expandedModuleProject = ownerName;
      void this.fetchOutline(name, ownerName);
    } else if (
      !this.outlines.has(outlineKey) ||
      (this.outlines.get(outlineKey)?.length ?? 0) === 0
    ) {
      // Recover when an initial pre-open outline request failed or returned empty before the
      // module finished opening (#562).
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

  /** Folds the tree all the way back: every module's procedures, folders, and projects. */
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
    const inFoldersView = currentSettings().explorerView === "folders";
    const shouldCollapseFolders =
      inFoldersView && (force || currentSettings().explorerFolderAutoCollapse !== "keepOpen");

    const wasUnfolded =
      this.expandedModule !== null ||
      hasOpenPq ||
      (!soleProject && [...this.expandedProjects.values()].some((open) => open)) ||
      (shouldCollapseFolders &&
        visibleProjects.some((project) =>
          allFolders(this.folderTreeOf(project)).some((folder) =>
            this.isFolderExpanded(project.name, folder.path),
          ),
        ));

    if (!wasUnfolded) {
      return;
    }

    this.expandedModule = null;
    this.expandedModuleProject = null;
    this.manualModuleOverride = false;
    this.pq.collapseAll(this.projects);

    if (shouldCollapseFolders) {
      for (const project of this.projects) {
        for (const folder of allFolders(this.folderTreeOf(project))) {
          this.collapsedFolders.add(this.folderStateKey(project.name, folder.path));
        }
      }
      this.attentionFolder = null;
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
      unfolded:
        this.expandedModule === null
          ? null
          : {
              module: this.expandedModule,
              project: this.unfoldedProject(),
            },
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
    return moveProcedureMarkInDom(this.root, this.expandedModule, next, line);
  }

  /** The line of the outline row the mark sits on, resolved the same way the render resolves it. */
  private markedRow(current: {
    module: string;
    project: string | null;
    name: string;
    line: number;
  }): number | null {
    const rows = (
      this.outlines.get(
        problemCountKey(current.project ?? this.unfoldedProject(), current.module),
      ) ?? []
    ).filter((one) => one.name === current.name);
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

  private unfoldedProject(): string | null {
    if (this.expandedModule === null) {
      return null;
    }

    if (this.expandedModuleProject !== null) {
      return this.expandedModuleProject;
    }

    const name = this.expandedModule;
    const visible = orderExplorerProjects(
      this.projects,
      currentSettings().explorerPersonalWorkbookMode,
    );
    return (
      visible.find((project) =>
        project.components.some((component) => component.name.toLowerCase() === name.toLowerCase()),
      )?.name ??
      this.projects.find((project) =>
        project.components.some((component) => component.name.toLowerCase() === name.toLowerCase()),
      )?.name ??
      null
    );
  }

  /** Whether this project's copy of the module is the one unfolded. */
  private isUnfolded(module: string, project: string): boolean {
    if (
      this.expandedModule === null ||
      this.expandedModule.toLowerCase() !== module.toLowerCase()
    ) {
      return false;
    }
    const unfolded = this.unfoldedProject();
    return unfolded !== null && unfolded.toLowerCase() === project.toLowerCase();
  }

  private toggleModule(name: string, project?: string): void {
    this.manualModuleOverride = true;
    if (
      this.expandedModule !== null &&
      this.expandedModule.toLowerCase() === name.toLowerCase() &&
      (!project || (this.unfoldedProject() ?? "").toLowerCase() === project.toLowerCase())
    ) {
      this.expandedModule = null;
      this.expandedModuleProject = null;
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

  private async fetchOutline(module: string, project?: string | null): Promise<void> {
    const asked = project !== undefined ? project : this.expandedModuleProject;
    const owner = asked ?? this.unfoldedProject();
    const fetchKey = problemCountKey(owner, module);

    if (this.outlineFetching.has(fetchKey)) {
      this.outlineRefetch.add(fetchKey);
      return;
    }

    this.outlineFetching.add(fetchKey);
    try {
      const procedures = await this.handlers.outline(module, asked ?? owner ?? undefined);
      if (
        this.expandedModule !== null &&
        this.expandedModule.toLowerCase() === module.toLowerCase() &&
        (this.unfoldedProject() ?? "").toLowerCase() === (owner ?? "").toLowerCase()
      ) {
        this.applyOutline(module, owner, procedures);
      }
    } catch {
      // Keep existing outline state on transient bridge/host errors.
    } finally {
      this.outlineFetching.delete(fetchKey);
      if (
        this.outlineRefetch.delete(fetchKey) &&
        this.expandedModule !== null &&
        this.expandedModule.toLowerCase() === module.toLowerCase() &&
        (this.unfoldedProject() ?? "").toLowerCase() === (owner ?? "").toLowerCase()
      ) {
        void this.fetchOutline(module, owner);
      }
    }
  }

  private applyOutline(
    module: string,
    project: string | null,
    procedures: ExplorerProcedure[] | null,
  ): void {
    if (
      procedures === null ||
      this.expandedModule === null ||
      this.expandedModule.toLowerCase() !== module.toLowerCase()
    ) {
      return;
    }

    const key = problemCountKey(project, module);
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
    this.render();
  }

  private render(force = false): void {
    if (this.pointerPressed && !force) {
      this.renderDeferred = true;
      return;
    }
    this.renderDeferred = false;

    this.drawnView = renderExplorerTree({
      root: this.root,
      projects: this.projects,
      filterText: this.filterText,
      active: this.active,
      activeProject: this.activeProject,
      selected: this.selected,
      selectedProject: this.selectedProject,
      currentProcedure: this.currentProcedure,
      problemCounts: this.problemCounts,
      outlines: this.outlines,
      pq: this.pq,
      isProjectExpanded: (project) => this.expandedProjects.get(project) ?? false,
      isFolderExpanded: (project, path) => this.isFolderExpanded(project, path),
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
}
