/*
 * The frame around the editor: a tab strip over the open modules, and a panel below it.
 *
 * These are ours rather than the host's because the host will not let them be the host's. Its own
 * tool windows refuse to be sized in any state: setting a width or a height throws whether the
 * window floats or is docked, and docking one produces a band six pixels high with a negative
 * client area. A panel put in one is invisible. Owning the layout here is the only way to have a
 * panel that can be read, and it is also the only way to have tabs at all, because the host has no
 * concept of them.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import type { AnalysisStatus } from "./bridgeTypes.js";
import {
  defaultBadgeTypeForPane,
  formatBadgeCount,
  isBadgeCapablePane,
  type BadgeType,
  type ProblemBadgeType,
} from "./badges.js";
import { showContextMenu } from "./contextmenu.js";
import {
  Explorer,
  type ExplorerPowerQueryHandlers,
  type ExplorerProcedure,
  type ExplorerProject,
} from "./explorer.js";
import type { PowerQueryStore } from "./powerquery/pqStore.js";
import type { ImmediateEntry } from "./immediateentry.js";
import { Menubar, type MenuItem } from "./menubar.js";
import { OutlinePane } from "./outlinepane.js";
import { PanelDocks, type PanelSeat } from "./paneldocks.js";
import { uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { translateStaticShellDom } from "./staticDomI18n.js";
import type { PaneVisibilityControl } from "./settingsdialog.js";
import { describeProcedure, type ProcedureRange } from "./procedureat.js";
import { isProfilerControlLine } from "./profiler.js";
import { currentSettings } from "./settings.js";
import {
  buildToolbar,
  closeGroupIfDisabled,
  openToolbarGroup,
  pressGroupedCommand,
  toolbarEntries,
} from "./toolbar.js";
import { DebugPanels, type LocalRow, type WatchRow } from "./shell/debugPanels.js";
import { ImmediatePanel } from "./shell/immediatePanel.js";
import {
  ShellModalsAndMenus,
  describeBreakEditReason,
  type BreakEditConfirmOptions,
} from "./shell/modalsAndMenus.js";
import { ProblemsPanel } from "./shell/problemsPanel.js";
import { PropertiesPanel } from "./shell/propertiesPanel.js";
import type { ProcedureComplexity } from "./complexity.js";
import { computeWorkbookHealth, type HealthProblemInput } from "./workbookhealth.js";
import { openWorkbookHealthDialog } from "./workbookhealthdialog.js";
import { sf } from "./sf.js";

export type { ShellFinding, ShellProperty } from "./shellTypes.js";
import type { ShellFinding, ShellHandlers, ShellProperty } from "./shellTypes.js";

export class Shell {
  private readonly handlers: ShellHandlers;
  private readonly shell: HTMLElement;

  /** The active tab's module, project, and face, for the Current Module scope and status bar. */
  private activeModuleName: string | null = null;
  private activeModuleProject: string | null = null;
  private activeModuleFace: string | null = null;
  private workspaceEmpty: boolean | null = null;

  /**
   * Told whenever the active module changes, however it changed. The Tests pane's own scope
   * follows the same tab, and this is the one place both roads through - the host's setActive
   * and the workspace's own tab activation - already meet.
   */
  activeModuleChanged:
    ((module: string | null, project: string | null, face?: string | null) => void) | null = null;

  /** The four sections around the editor, and everything docked in them. */
  private readonly docks: PanelDocks;

  /** Panel tabs by panel id, so badge updates still reach detached/closed panes before reopen. */
  private readonly panelTabs = new Map<string, HTMLButtonElement>();

  private readonly statusProblems: HTMLElement;
  private readonly statusPosition: HTMLElement;
  private readonly statusModule: HTMLElement;
  private readonly statusProcedure: HTMLElement;
  private readonly statusNotice: HTMLElement;
  private noticeTimer: ReturnType<typeof setTimeout> | undefined;
  private readonly explorer: Explorer;
  private readonly outline: OutlinePane;
  private readonly menubar: Menubar;
  /** Which application the session is hosted in ("excel", "word", "access"...), from setProjects. */
  private hostApp = "excel";
  private readonly toolbarRoot: HTMLElement;

  private readonly propertiesPanel: PropertiesPanel;
  private readonly problemsPanel: ProblemsPanel;
  private readonly immediatePanel: ImmediatePanel;
  private readonly debugPanels: DebugPanels;
  private readonly modalsAndMenus: ShellModalsAndMenus;

  /** The entry line: a one-line code editor, with the code window's completions (#97). */
  readonly immediateInput: ImmediateEntry;

  private lastPositionState: {
    line: number;
    column: number;
    selectedChars: number;
    selectedLines: number;
    rawColumn?: number;
  } | null = null;
  private debugMode = "design";
  private debugPendingEdits: string | null = null;
  private debugBlockingModule: string | null = null;
  private debugBlockingReason: string | null = null;
  private powerQueryAvailable = true;
  private lastPqCaretStepName: string | null = null;
  private lastPqCaretHasQuery = false;

  constructor(root: HTMLElement, handlers: ShellHandlers) {
    this.handlers = handlers;

    this.shell = root.querySelector("#shell") as HTMLElement;
    this.statusProblems = root.querySelector("#status-problems") as HTMLElement;
    this.statusPosition = root.querySelector("#status-position") as HTMLElement;
    this.statusModule = root.querySelector("#status-module") as HTMLElement;
    this.statusProcedure = root.querySelector("#status-procedure") as HTMLElement;
    this.statusNotice = root.querySelector("#status-notice") as HTMLElement;

    this.modalsAndMenus = new ShellModalsAndMenus({
      closeModule: (name, project, action) => handlers.closeModule(name, project, action),
      menuClosed: () => handlers.menuClosed(),
      exportComponent: (name, project) => handlers.exportComponent(name, project),
      openDesigner: (name, project) => handlers.openDesigner(name, project),
      removeComponent: (name, project, exportFirst) =>
        handlers.removeComponent(name, project, exportFirst),
      insertComponent: (kind, project) => handlers.insertComponent(kind, project),
      renameModule: (name, project, newName) => handlers.renameModule(name, project, newName),
      ...(handlers.openReferenceMap ? { openReferenceMap: handlers.openReferenceMap } : {}),
      hostCommand: (id, project) => this.hostCommand(id, project),
      getHostApp: () => this.hostApp,
      restorePaneDefaults: () => this.docks.restoreDefaults(),
      hideExplorerProblemBadges: () => handlers.hideExplorerProblemBadges?.(),
      showExplorerProblemBadges: () => handlers.showExplorerProblemBadges?.(),
      getExplorer: () => this.explorer,
    });

    this.statusProblems.title = uiT("ui.vbide.status.showProblems");
    this.statusProblems.classList.add("status-clickable");
    this.statusProblems.addEventListener("click", () => this.docks.reveal("problems"));
    this.statusProblems.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        this.docks.reveal("problems");
      }
    });

    const bindStatusKey = (el: HTMLElement, action: () => void): void => {
      el.setAttribute("role", "button");
      el.tabIndex = 0;
      el.addEventListener("keydown", (event) => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          action();
        }
      });
    };

    this.statusPosition.title = uiT("ui.vbide.status.goToLine");
    this.statusPosition.classList.add("status-clickable");
    this.statusPosition.addEventListener("click", () => handlers.goToLine?.());
    bindStatusKey(this.statusPosition, () => handlers.goToLine?.());

    this.statusModule.title = uiT("ui.vbide.status.revealModule");
    this.statusModule.classList.add("status-clickable");
    const revealActiveModule = (): void => {
      if (this.activeModuleName) {
        this.showExplorer();
      }
    };
    this.statusModule.addEventListener("click", revealActiveModule);
    bindStatusKey(this.statusModule, revealActiveModule);

    const statusDebug = root.querySelector<HTMLElement>("#status-debug");
    const reviewBreak = (): void => {
      if (this.debugMode === "break" && this.debugPendingEdits === "reset") {
        handlers.reviewBreakEdit?.();
      }
    };
    if (statusDebug) {
      statusDebug.addEventListener("click", reviewBreak);
      statusDebug.addEventListener("keydown", (event) => {
        if (
          this.debugMode === "break" &&
          this.debugPendingEdits === "reset" &&
          (event.key === "Enter" || event.key === " ")
        ) {
          event.preventDefault();
          reviewBreak();
        }
      });
    }
    this.statusModule.addEventListener("contextmenu", (event) => {
      const mod = this.activeModuleName;
      if (!mod) {
        return;
      }
      event.preventDefault();
      if (this.activeModuleFace === "pq") {
        showContextMenu(event.clientX, event.clientY, [
          {
            label: uiT("ui.vbide.tabs.copyQueryName"),
            run: () => {
              void navigator.clipboard?.writeText(mod).catch(() => {});
            },
          },
        ]);
        return;
      }
      const proj = this.activeModuleProject;
      showContextMenu(event.clientX, event.clientY, [
        {
          label: uiT("ui.vbide.tabs.copyModuleName"),
          run: () => {
            void navigator.clipboard?.writeText(mod).catch(() => {});
          },
        },
        {
          label: uiT("ui.vbide.common.renameMenu"),
          run: () => this.modalsAndMenus.beginRename(mod, proj),
        },
      ]);
    });

    this.statusProcedure.title = uiT("ui.vbide.status.goToSymbol");
    this.statusProcedure.classList.add("status-clickable");
    this.statusProcedure.hidden = true;
    this.statusModule.hidden = true;
    this.statusProcedure.addEventListener("click", () => {
      if (this.statusProcedure.textContent) this.showOutline(true);
    });
    bindStatusKey(this.statusProcedure, () => {
      if (this.statusProcedure.textContent) this.showOutline(true);
    });

    this.explorer = new Explorer(
      root.querySelector("#sidebar-tree") as HTMLElement,
      {
        select: (name, project) => handlers.selectComponent(name, project),
        changeView: (view) => handlers.changeView(view),
        changeSort: (sort) => handlers.changeSort(sort),
        open: (name, project) => handlers.activateModule(name, project),
        context: (name, kind, x, y, project) =>
          this.modalsAndMenus.componentMenu(name, kind, x, y, project),
        emptyContext: (x, y) => {
          if (currentSettings().explorerHideProblemBadges) {
            if (handlers.showExplorerProblemBadges) {
              showContextMenu(x, y, [
                {
                  label: uiT("ui.vbide.explorer.showProblemBadges"),
                  run: () => handlers.showExplorerProblemBadges?.(),
                },
              ]);
            }
          } else if (handlers.hideExplorerProblemBadges) {
            showContextMenu(x, y, [
              {
                label: uiT("ui.vbide.settings.explorerHideProblemBadges.label"),
                run: () => handlers.hideExplorerProblemBadges?.(),
              },
            ]);
          }
        },
        procedureContext: (module, procedure, line, project, x, y) =>
          this.modalsAndMenus.procedureMenu(module, procedure, line, project, x, y, (m, ln, p) =>
            handlers.navigate(m, ln, 1, true, p),
          ),
        projectContext: (project, x, y) => this.modalsAndMenus.projectMenu(project, x, y),
        projectAdd: (project, x, y) =>
          showContextMenu(x, y, this.modalsAndMenus.newComponentItems(project)),
        unlockProject: (project) => this.hostCommand("unlockProject", project),
        outline: (module, project) => handlers.requestOutline(module, project),
        openProcedure: (module, line, project) => handlers.navigate(module, line, 1, true, project),
        openDesigner: (module, project) => handlers.openDesigner(module, project),
        dragRow: (payload, start, became) => handlers.dragFromTree(payload, start, became),
        dragProject: (project, start, became) =>
          handlers.dragProjectFromTree?.(project, start, became),
        focusEditor: () => handlers.focusEditor?.(),
        trace: (text) => handlers.trace(text),
      },
      root.querySelector("#explorer-views") as HTMLElement | null,
    );
    this.explorer.onVisibilityChanged = () => {
      this.problemsPanel.onProjectsChanged();
      this.projectsChanged?.();
    };

    this.outline = new OutlinePane(
      root.querySelector("#outline-actions") as HTMLElement,
      root.querySelector("#outline-list") as HTMLElement,
      {
        navigate: (module, line, project, face) =>
          handlers.navigate(module, line, 1, true, project, face),
        focusEditor: () => handlers.focusEditor?.(),
      },
    );

    this.menubar = new Menubar(root.querySelector("#menubar") as HTMLElement, {
      request: (path) => handlers.menuRequest(path),
      execute: (path) => handlers.menuExecute(path),
      closed: (dismissed) => {
        // A menu opens without taking the focus. Dismissed with nothing chosen, the focus is
        // still on the Immediate line or the Properties field it was opened from, and sending
        // it to the code took the developer's place away. The editor gets it when a command
        // ran, or when nothing in particular holds it.
        const at = document.activeElement;
        if (dismissed && at instanceof HTMLElement && at !== document.body && at.isConnected) {
          return;
        }

        handlers.menuClosed();
      },
    });

    this.propertiesPanel = new PropertiesPanel(root, {
      editProperty: (component, name, value) => handlers.editProperty(component, name, value),
      pickPicture: (component, name) => handlers.pickPicture(component, name),
      ...(handlers.focusEditor ? { focusEditor: handlers.focusEditor } : {}),
    });

    this.toolbarRoot = root.querySelector("#toolbar") as HTMLElement;
    this.rebuildToolbar();
    this.renderDebugStatusBadge();

    this.problemsPanel = new ProblemsPanel(root, this.statusProblems, {
      navigate: (module, line, column, selectLine, project, face) =>
        handlers.navigate(module, line, column, selectLine, project, face),
      quickFixesFor: (module, project, line, column, face) =>
        handlers.quickFixesFor(module, project, line, column, face),
      quickFixAt: (module, project, line, column, face) =>
        handlers.quickFixAt(module, project, line, column, face),
      canSuppressRule: (code) => handlers.canSuppressRule(code),
      suppressFinding: (module, project, line, code) =>
        handlers.suppressFinding(module, project, line, code),
      canTurnOffRule: (code) => handlers.canTurnOffRule(code),
      turnOffRule: (code) => handlers.turnOffRule(code),
      ...(handlers.formatRuleLabel
        ? { formatRuleLabel: (code: string) => handlers.formatRuleLabel!(code) }
        : {}),
      openAnalysisRules: (focusCode) => handlers.openAnalysisRules(focusCode),
      ...(handlers.isCodeStyleRule ? { isCodeStyleRule: handlers.isCodeStyleRule } : {}),
      ...(handlers.canFixCodeStyleRule
        ? { canFixCodeStyleRule: handlers.canFixCodeStyleRule }
        : {}),
      ...(handlers.fixCodeStyleRule ? { fixCodeStyleRule: handlers.fixCodeStyleRule } : {}),
      ...(handlers.suppressCodeStyleFinding
        ? { suppressCodeStyleFinding: handlers.suppressCodeStyleFinding }
        : {}),
      ...(handlers.hideCodeStyleRuleFromProblems
        ? { hideCodeStyleRuleFromProblems: handlers.hideCodeStyleRuleFromProblems }
        : {}),
      ...(handlers.openCodeStyle ? { openCodeStyle: handlers.openCodeStyle } : {}),
      reanalyse: () => this.hostCommand("reanalyse"),
      unignoreProject: (project) => this.hostCommand("unignoreProject", project),
      ...(handlers.focusEditor ? { focusEditor: handlers.focusEditor } : {}),
      getProjects: () => this.explorer.snapshot(),
      setTabBadge: (count, badgeType) => this.setProblemsTabBadge(count, badgeType),
      setExplorerProblemCounts: (counts) => this.explorer.setProblemCounts(counts),
    });

    this.immediatePanel = new ImmediatePanel(root, {
      clearImmediate: () => {
        handlers.command({
          id: "clearImmediate",
          target: "host",
        });
      },
      evaluate: (text) => handlers.evaluate(text),
      ...(handlers.focusEditor ? { focusEditor: handlers.focusEditor } : {}),
      ...(handlers.toggleImmediateFreeEdit
        ? { toggleImmediateFreeEdit: handlers.toggleImmediateFreeEdit }
        : {}),
      toggleImmediateFocus: () => this.toggleImmediateFocus(),
      toggleNativeImmediate: () => {
        handlers.command({
          id: "toggleNativeImmediate",
          target: "host",
        });
      },
    });
    this.immediateInput = this.immediatePanel.input;

    this.debugPanels = new DebugPanels(root, {
      toggleLocal: (index, expression, depth, context) =>
        handlers.toggleLocal(index, expression, depth, context),
      ...(handlers.toggleWatch
        ? {
            toggleWatch: (index, expression, depth, context, rootOrdinal) =>
              handlers.toggleWatch!(index, expression, depth, context, rootOrdinal),
          }
        : {}),
      ...(handlers.editWatch
        ? {
            editWatch: (index, expression, context) =>
              handlers.editWatch!(index, expression, context),
          }
        : {}),
      ...(handlers.deleteWatch
        ? {
            deleteWatch: (index, expression, context) =>
              handlers.deleteWatch!(index, expression, context),
          }
        : {}),
      ...(handlers.setLocalValue
        ? { setLocalValue: (expression, value) => handlers.setLocalValue!(expression, value) }
        : {}),
      notify: (text) => this.notify(text),
      runHostCommand: (id) =>
        handlers.command({
          id,
          target: "host",
        }),
      evaluateInImmediate: (expr) => {
        this.showImmediate();
        this.immediatePanel.seedExpression(`? ${expr}`);
      },
      ...(handlers.focusEditor ? { focusEditor: handlers.focusEditor } : {}),
    });

    // Every tool pane is a SEAT the dock system moves around: its title tab and its body
    // elements travel together. Problems brings its filter row, and the explorer and the
    // properties inspector are panes like any other now - dockable to any side, tabbable
    // onto any group (the developer's ask, 2026-08-06).
    const seat = (
      name: string,
      title: string,
      bodies: HTMLElement[],
      onShown?: () => void,
    ): PanelSeat => ({
      name,
      title,
      tab: this.makePanelTab(name, title),
      bodies,
      ...(onShown ? { onShown } : {}),
    });

    const seats: PanelSeat[] = [
      // The layout tabs travel with the tree: they are the pane's own header row.
      {
        ...seat("explorer", uiT("ui.vbide.pane.explorer"), [
          root.querySelector("#explorer-views") as HTMLElement,
          root.querySelector("#sidebar-tree") as HTMLElement,
        ]),
        permanent: true,
      },
      seat("properties", uiT("ui.vbide.pane.properties"), [
        this.propertiesPanel.objectElement,
        this.propertiesPanel.filterElement,
        this.propertiesPanel.listElement,
      ]),
      seat(
        "outline",
        uiT("ui.vbide.pane.outline"),
        [
          root.querySelector("#outline-actions") as HTMLElement,
          root.querySelector("#outline-list") as HTMLElement,
        ],
        () => handlers.outlineShown(),
      ),
      seat(
        "problems",
        uiT("ui.vbide.pane.problems"),
        [this.problemsPanel.filtersElement, this.problemsPanel.listElement],
        () => this.problemsPanel.render(),
      ),
      seat("immediate", uiT("ui.vbide.pane.immediate"), [this.immediatePanel.bodyElement], () => {
        this.immediatePanel.onPaneShown();
      }),
      seat("locals", uiT("ui.vbide.pane.locals"), [this.debugPanels.localsBodyElement]),
      seat("watch", uiT("ui.vbide.pane.watch"), [this.debugPanels.watchBodyElement]),
      seat("tests", uiT("ui.vbide.pane.tests"), [root.querySelector("#tests") as HTMLElement], () =>
        handlers.testsShown(),
      ),
      // The change log is READ when the pane is opened and not before: every count in it is a
      // comparison of two whole module texts, and that belongs nowhere near the write path.
      seat(
        "changes",
        uiT("ui.vbide.pane.changes"),
        [root.querySelector("#changes") as HTMLElement],
        () => handlers.changesShown(),
      ),
      // Source control runs git, which is seconds rather than milliseconds: read when the pane
      // is looked at and when the host taps it, never on the write path.
      seat("scm", uiT("ui.vbide.pane.scm"), [root.querySelector("#scm") as HTMLElement], () =>
        handlers.scmShown(),
      ),
      // Structured comment tags ('TODO, 'BUG, 'FIXME, 'NOTE, 'HACK, 'TAG) across open projects (#352).
      seat("tags", uiT("ui.vbide.pane.tags"), [root.querySelector("#tags") as HTMLElement], () =>
        handlers.tagsShown(),
      ),
      // Every module's bookmarks at once (#111), drawn by bookmarkspane.ts from the store.
      seat("bookmarks", uiT("ui.vbide.pane.bookmarks"), [
        root.querySelector("#bookmarks") as HTMLElement,
      ]),
      // Custom foldable VBA regions ('@Region / '#region) across open modules (#550).
      seat(
        "regions",
        uiT("ui.vbide.pane.regions"),
        [root.querySelector("#regions") as HTMLElement],
        () => handlers.regionsShown?.(),
      ),
      // Project-wide breakpoints list, drawn by breakpointspane.ts from the session store.
      seat("breakpoints", uiT("ui.vbide.pane.breakpoints"), [
        root.querySelector("#breakpoints") as HTMLElement,
      ]),
      // Docked Break-Mode call stack, drawn by callstackpane.ts.
      seat("callstack", uiT("ui.vbide.pane.callstack"), [
        root.querySelector("#callstack") as HTMLElement,
      ]),
      // Interactive Call Hierarchy (Incoming/Outgoing callers), drawn by callhierarchypane.ts.
      seat("callhierarchy", uiT("ui.vbide.pane.callhierarchy"), [
        root.querySelector("#callhierarchy") as HTMLElement,
      ]),
      // Built-in Procedure Profiler hotspots pane, drawn by profilerpane.ts.
      seat("profiler", uiT("ui.vbide.pane.profiler"), [
        root.querySelector("#profiler") as HTMLElement,
      ]),
    ];

    const dockOf = (side: string) => root.querySelector(`#dock-${side}`) as HTMLElement;
    const splitterOf = (side: string) =>
      root.querySelector(`#dock-${side}-splitter`) as HTMLElement;

    this.docks = new PanelDocks(
      {
        left: dockOf("left"),
        right: dockOf("right"),
        top: dockOf("top"),
        bottom: dockOf("bottom"),
      },
      {
        left: splitterOf("left"),
        right: splitterOf("right"),
        top: splitterOf("top"),
        bottom: splitterOf("bottom"),
      },
      root.querySelector("#editor-area") as HTMLElement,
      // Stands in the editor area's place while no module is open, when the area itself is
      // display:none and measures nothing.
      root.querySelector("#empty-view") as HTMLElement | null,
      root.querySelector("#pane-bodies") as HTMLElement,
      seats,
      {
        visibilityChanged: (name, visible) => handlers.panelChanged(name, visible),
        layoutChanged: () => handlers.layoutChanged(),
        canToggleBadge: (name) => isBadgeCapablePane(name),
        isBadgeHidden: (name) => currentSettings().hiddenPaneBadges.includes(name),
        toggleBadgeHidden: (name) => handlers.togglePaneBadgeHidden?.(name),
      },
    );
  }

  /** The tree itself, for the xlide api's `ui` route, which reports its state and drives it. */
  explorerTree(): Explorer {
    return this.explorer;
  }

  /** The panes, for the settings dialog's visibility section. */
  paneVisibility(): PaneVisibilityControl {
    return {
      list: () => this.docks.paneStates(),
      // Through the method a real drop calls, so driving the docks exercises the product rather
      // than a synthesised pointer sequence.
      moveTo: (name, side) => this.docks.movePaneTo(name, side),
      setOpen: (name, open) => {
        if (open) {
          this.docks.open(name);
        } else {
          this.docks.close(name);
        }
      },
    };
  }

  /** One pane's title tab, the handle it is dragged by. */
  private makePanelTab(name: string, title: string): HTMLButtonElement {
    const tab = document.createElement("button");
    tab.type = "button";
    tab.className = "panel-tab";
    tab.dataset.sf = sf("xl-panel-tab");
    tab.dataset.panel = name;
    tab.textContent = title;
    tab.setAttribute("role", "tab");
    tab.setAttribute("aria-selected", "false");
    this.panelTabs.set(name, tab);
    return tab;
  }

  /**
   * The count on the Problems tab: the findings the pane is listing, or nothing at all when it
   * lists none. Looked up by name rather than held, because the docks move tabs between strips
   * and the element they move is this one.
   */
  private setProblemsTabBadge(count: number, badgeType: ProblemBadgeType = "error"): void {
    this.setTabBadge("problems", uiT("ui.vbide.pane.problems"), count, badgeType);
  }

  /** Refreshes pane tab accessible labels when per-pane badge visibility changes. */
  syncHiddenPaneBadges(): void {
    const hidden = new Set(currentSettings().hiddenPaneBadges);
    for (const [panel, tab] of this.panelTabs) {
      const badge = tab.querySelector<HTMLElement>(".tab-badge");
      const title = this.docks.seatTitle(panel) ?? tab.textContent ?? panel;
      if (badge && !hidden.has(panel)) {
        const exactCount = badge.dataset.count ?? badge.textContent ?? "0";
        tab.setAttribute(
          "aria-label",
          uiT("ui.vbide.pane.shownCount", { title, count: exactCount }),
        );
      } else {
        tab.setAttribute("aria-label", title);
      }
    }
  }

  /** A pane tab's count, the way Problems wears one; zero takes it off. */
  setTabBadge(panel: string, title: string, count: number, badgeType?: BadgeType): void {
    const tab =
      this.panelTabs.get(panel) ??
      document.querySelector<HTMLElement>(`.panel-tab[data-panel="${panel}"]`);
    if (!tab) {
      return;
    }
    let badge = tab.querySelector<HTMLElement>(".tab-badge");
    if (count === 0) {
      badge?.remove();
      tab.setAttribute("aria-label", title);
      return;
    }
    if (!badge) {
      badge = document.createElement("span");
      badge.className = "tab-badge";
      badge.setAttribute("aria-hidden", "true");
      tab.appendChild(badge);
    }
    badge.dataset.badgeType = badgeType ?? defaultBadgeTypeForPane(panel);
    badge.dataset.count = String(count);
    badge.textContent = formatBadgeCount(count);
    const fullCountLabel = uiT("ui.vbide.pane.shownCount", { title, count });
    badge.title = fullCountLabel;
    const isHidden = currentSettings().hiddenPaneBadges.includes(panel);
    tab.setAttribute("aria-label", isHidden ? title : fullCountLabel);
  }

  /**
   * The active module changed, however it changed. The tabs themselves are the workspace's;
   * the shell keeps the status line and the explorer highlight honest.
   */
  setActiveModule(
    active: string | null,
    activeProject: string | null,
    face: string | null = null,
  ): void {
    const nextFace = face ?? null;
    const isPq = nextFace === "pq";
    this.statusModule.textContent = active ? (isPq ? `${active} [PQ]` : active) : "";
    this.statusModule.hidden = !this.statusModule.textContent;
    if (isPq) {
      this.explorer.setActive(null);
      this.explorer.setActivePowerQuery(activeProject, active);
    } else {
      this.explorer.setActivePowerQuery(null, null);
      this.explorer.setActive(active, activeProject ?? undefined, nextFace);
    }

    // A Current Module scope follows the tab, so the panel is rebuilt behind it - and the
    // Tests pane, whose scope follows the same tab, hears it here.
    const moved =
      active !== this.activeModuleName ||
      activeProject !== this.activeModuleProject ||
      nextFace !== this.activeModuleFace;
    this.activeModuleName = active;
    this.activeModuleProject = activeProject;
    this.activeModuleFace = nextFace;
    if (moved) {
      this.problemsPanel.onActiveModuleChanged(active, activeProject, nextFace);
      this.activeModuleChanged?.(active, activeProject, nextFace);
    }
  }

  /** The Explorer-visible workspace (respecting Startup & personal project visibility, #514, #566). */
  currentProjects(): ExplorerProject[] {
    return this.explorer.snapshot();
  }

  /** All live open projects reported by the host, including hidden startup projects (#566). */
  allProjects(): ExplorerProject[] {
    return this.explorer.allProjects();
  }

  /** Replaces the project explorer's contents. */
  setProjects(projects: ExplorerProject[], host?: string): void {
    // Which application the tree belongs to, kept for what the menus may offer: Access VBA
    // has no UserForms, so its add menus must not promise one. Absent (an older shim, the
    // demo) keeps the full menu, which is what every host but Access wants anyway.
    if (host !== undefined) {
      this.hostApp = host;
      if (host !== "excel") {
        this.setPowerQueryAvailable(false);
      }

      // The Immediate hint speaks the host's own tongue (the owner, 2026-08-19: the Excel
      // example read wrong in Word). The template's static hint is the generic fallback for
      // the beat before the first setProjects arrives.
      const hint: Record<string, string> = {
        excel: '? Range("A1").Value',
        word: "? ActiveDocument.Name",
        powerpoint: "? ActivePresentation.Name",
        access: "? CurrentProject.Name",
      };
      this.immediatePanel.setPlaceholder(hint[host] ?? "? 1 + 1");
    }
    this.explorer.setProjects(projects, host);
    this.problemsPanel.onProjectsChanged();

    // And so does the change log's, for the stronger reason: a file that has closed must stop
    // being offered at all, or the pane goes on answering about a project nobody has open.
    this.projectsChanged?.();
  }

  /** The set of open files moved. The Changes pane rebuilds its file select from it. */
  projectsChanged?: () => void;

  /** Migrates Problems scope filter and active project label when an unsaved project is saved as a new name. */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    if (!oldLow || !nextTrimmed || oldLow === nextTrimmed.toLowerCase()) {
      return;
    }
    if (this.activeModuleProject && this.activeModuleProject.toLowerCase() === oldLow) {
      this.activeModuleProject = nextTrimmed;
    }
    this.problemsPanel.renameProject(oldProject, newProject);
  }

  /** Takes one menu's items from the host: the bar for an empty path, a dropdown otherwise. */
  setMenu(path: number[], items: MenuItem[]): void {
    this.menubar.setItems(path, items);
  }

  /** Shows or withdraws the menu bar; while it is withdrawn the native bar is the visible one. */
  setMenuBarVisible(visible: boolean): void {
    this.menubar.setVisible(visible);
  }

  /** Asks the host for the top-level menus. Called once the transport is up. */
  requestMenus(): void {
    this.menubar.refresh();
  }

  /**
   * Shows or hides the empty workspace, which is what the editor area becomes when every tab is
   * closed. The rest of the shell stays: the explorer is how a module gets opened again.
   */
  setWorkspaceEmpty(empty: boolean): void {
    if (this.workspaceEmpty === empty) {
      return;
    }
    this.workspaceEmpty = empty;
    this.shell.classList.toggle("empty", empty);
    this.statusModule.textContent = empty ? "" : this.statusModule.textContent;
    this.statusModule.hidden = !this.statusModule.textContent;
    if (empty) {
      this.statusPosition.textContent = "";
      this.statusPosition.hidden = true;
      this.setCaret(null, null, 1, null);
      this.explorer.setActivePowerQuery(null, null);
      this.explorer.setPowerQueryCaret(null, null, 1, null);
    }

    // Nothing open means nothing is being worked on, so the tree stops claiming otherwise and
    // folds all the way back: procedures and projects both. Opening anything unfolds its
    // project again on the way in.
    if (empty) {
      this.explorer.collapseAll();
    }

    this.handlers.layoutChanged();
  }

  /** Replaces the properties panel with the selected component's properties. */
  setProperties(component: string, kind: string, properties: ShellProperty[]): void {
    this.propertiesPanel.setProperties(component, kind, properties);
  }

  /** Brings the Properties pane forward wherever it is docked, and puts focus in it. */
  revealProperties(): void {
    this.docks.reveal("properties");
    this.propertiesPanel.focusFirstInput();
  }

  showPane(name: string): void {
    this.docks.reveal(name);
  }

  private immediateInterceptor: ((text: string, kind: "result" | "failed") => boolean) | null =
    null;
  private readonly debugModeListeners = new Set<(mode: string) => void>();

  /** Installs or clears an interceptor for structured Immediate output lines (used by Profiler). */
  setImmediateInterceptor(fn: ((text: string, kind: "result" | "failed") => boolean) | null): void {
    this.immediateInterceptor = fn;
  }

  /** Returns the current host debug mode ("design", "run", or "break"). */
  getDebugMode(): string {
    return this.debugMode;
  }

  /** Subscribes to host debug mode changes; returns an unsubscribe callback. */
  onDebugModeChange(listener: (mode: string) => void): () => void {
    this.debugModeListeners.add(listener);
    return () => {
      this.debugModeListeners.delete(listener);
    };
  }

  /** Appends a line to the Immediate panel's output. */
  appendImmediate(text: string, kind: "echo" | "result" | "failed" = "result"): void {
    if ((kind === "result" || kind === "failed") && this.immediateInterceptor?.(text, kind)) {
      return;
    }
    if (kind === "result" && isProfilerControlLine(text)) {
      return;
    }
    this.immediatePanel.append(text, kind);
  }

  /** Opens the Workbook Health & Dead-Code Audit modal using live projects and Monaco markers. */
  openWorkbookHealth(
    navigate: (module: string, line: number, project: string | null) => void,
    extras?: {
      fixMissingOptionExplicit?: () => number;
      openDepGraph?: () => void;
      complexityHotspots?: readonly ProcedureComplexity[];
      refOverrides?: {
        moduleCount: number;
        procedureCount: number;
        unreferencedCount: number;
      };
    },
  ): void {
    const markers = monaco.editor.getModelMarkers({});
    const problems: HealthProblemInput[] = markers.map((m) => {
      const segs = m.resource.path.split("/").filter(Boolean);
      const moduleName = (segs[segs.length - 1] ?? "").replace(/\.[^.]+$/, "");
      const projectName = segs.length > 1 ? decodeURIComponent(segs[0]!) : null;
      const severity =
        m.severity === monaco.MarkerSeverity.Error
          ? "error"
          : m.severity === monaco.MarkerSeverity.Warning
            ? "warning"
            : "info";
      const code = typeof m.code === "string" ? m.code : (m.code?.value ?? null);
      return {
        project: projectName,
        module: moduleName,
        line: m.startLineNumber,
        severity,
        code,
        message: m.message,
      };
    });
    const visibleProjects = this.currentProjects();
    const visibleProjectKeys = new Set(visibleProjects.map((p) => p.name.toLowerCase()));
    const visibleProblems = problems.filter(
      (p) => !p.project || visibleProjectKeys.has(p.project.toLowerCase()),
    );
    const baseReport = computeWorkbookHealth(visibleProjects, visibleProblems);
    const report = extras?.refOverrides
      ? {
          ...baseReport,
          moduleCount: Math.max(baseReport.moduleCount, extras.refOverrides.moduleCount),
          procedureCount: Math.max(baseReport.procedureCount, extras.refOverrides.procedureCount),
          unusedCount: Math.max(baseReport.unusedCount, extras.refOverrides.unreferencedCount),
        }
      : baseReport;
    openWorkbookHealthDialog(report, {
      navigate,
      ...(extras?.fixMissingOptionExplicit
        ? { fixMissingOptionExplicit: extras.fixMissingOptionExplicit }
        : {}),
      ...(extras?.openDepGraph ? { openDepGraph: extras.openDepGraph } : {}),
      ...(extras?.complexityHotspots ? { complexityHotspots: extras.complexityHotspots } : {}),
    });
  }

  /** True while keyboard focus is inside the Immediate pane (#471). */
  isImmediateFocused(): boolean {
    return this.immediatePanel.isFocused();
  }

  /** Brings the Immediate pane forward wherever it is docked. */
  showImmediate(): void {
    this.docks.reveal("immediate");
    this.immediatePanel.focus();
  }

  /**
   * Toggles focus between the active code editor and the Immediate pane (Ctrl+G, #471).
   * Pressing Ctrl+G while already focused in Immediate returns focus to the editor's previous caret.
   */
  toggleImmediateFocus(): void {
    if (this.isImmediateFocused()) {
      this.handlers.focusEditor?.();
      return;
    }
    this.showImmediate();
  }

  /** Brings the Locals pane forward wherever it is docked. */
  showLocalsPanel(): void {
    this.docks.reveal("locals");
  }

  /** Brings the explorer forward wherever it is docked: the native editor's Ctrl+R. */
  showExplorer(): void {
    this.docks.reveal("explorer");
    const tree = document.getElementById("sidebar-tree");
    const target =
      tree?.querySelector<HTMLElement>('[role="treeitem"].active') ??
      tree?.querySelector<HTMLElement>('[role="treeitem"].selected') ??
      tree?.querySelector<HTMLElement>('[role="treeitem"]');
    target?.focus();
  }

  /** Brings the Outline pane forward and optionally focuses its filter input (Ctrl+Shift+O). */
  showOutline(focusFilter = false): void {
    this.docks.reveal("outline");
    if (focusFilter) {
      this.outline.focusFilter();
    }
  }

  /**
   * Replaces the Locals panel content. Stopped false is the idle state. Stopped true with no
   * rows is a break with nothing readable in scope - the panel must not claim "not stopped"
   * while the editor sits at a breakpoint, whatever the reader managed to see.
   */
  setLocals(stopped: boolean, context: string | null, rows: LocalRow[]): void {
    this.debugPanels.setLocals(stopped, context, rows);
  }

  /** Cancels any active inline Locals/Watch value editor on step, frame switch, or mode change. */
  cancelActiveLocalEdit(): void {
    this.debugPanels?.cancelActiveInlineEdit();
  }

  /** Shows or hides the Immediate pane's "Native Immediate window is open" banner (#464). */
  setNativeImmediateOpen(open: boolean): void {
    this.immediatePanel.setNativeOpen(open);
  }

  /** Rebuilds the toolbar strip, custom tray, and live debug/PQ button states. */
  rebuildToolbar(preservePicker = false): void {
    buildToolbar(
      this.toolbarRoot,
      (command) => this.handlers.command(command),
      (command) => this.handlers.commandAvailable(command),
      {
        pinnedCommands: currentSettings().toolbarPinnedCommands,
        onChangePinned: (next) => this.handlers.pinnedCommandsChanged(next),
        preservePicker,
      },
    );
    this.setPowerQueryAvailable(this.powerQueryAvailable);
    this.setDebugMode(this.debugMode);
  }

  /**
   * The editor's debug mode - "design", "run", or "break". Controls that only mean
   * something stopped (the Call Stack button) grey with it, honestly, instead of
   * clicking into silence.
   */
  setDebugMode(
    mode: string,
    pendingEdits?: string | null,
    blockingModule?: string | null,
    blockingReason?: string | null,
  ): void {
    this.debugMode = mode;
    if (mode !== "break") {
      this.debugPanels?.cancelActiveInlineEdit();
    }
    this.debugPendingEdits = mode === "break" ? (pendingEdits ?? "none") : null;
    this.debugBlockingModule = mode === "break" ? (blockingModule ?? null) : null;
    this.debugBlockingReason = mode === "break" ? (blockingReason ?? null) : null;
    const stopped = mode === "break";
    for (const button of this.toolbarRoot.querySelectorAll<HTMLButtonElement>(
      "[data-needs-break]",
    )) {
      button.disabled = !stopped;
    }

    const runButton = this.toolbarRoot.querySelector<HTMLButtonElement>(
      'button[data-command="run"]',
    );
    if (runButton) {
      const label = stopped
        ? uiT("ui.vbide.toolbar.cmd.continue")
        : uiT("ui.vbide.toolbar.cmd.run");
      runButton.title = label;
      runButton.setAttribute("aria-label", label);
    }

    this.renderDebugStatusBadge();

    // Rows opened at a break do not outlive it.
    closeGroupIfDisabled();

    for (const listener of this.debugModeListeners) {
      listener(mode);
    }
  }

  private renderDebugStatusBadge(): void {
    const badge = document.getElementById("status-debug");
    if (!badge) {
      return;
    }
    if (this.debugMode === "break") {
      badge.hidden = false;
      badge.dataset.mode = "break";
      if (this.debugPendingEdits === "reset") {
        badge.dataset.pending = "reset";
        badge.classList.add("status-clickable");
        badge.setAttribute("role", "button");
        badge.tabIndex = 0;
        badge.textContent = uiT("ui.vbide.status.pausedResetNeeded");
        const reasonLabel =
          describeBreakEditReason(this.debugBlockingReason) ??
          uiT("ui.vbide.confirm.breakEditLabel");
        const moduleLabel = this.debugBlockingModule || this.activeModuleName || "VBA";
        badge.title = uiT("ui.vbide.status.pausedResetNeededTitle", {
          name: moduleLabel,
          reason: reasonLabel,
        });
      } else if (this.debugPendingEdits === "safe") {
        badge.dataset.pending = "safe";
        badge.classList.remove("status-clickable");
        badge.removeAttribute("role");
        badge.removeAttribute("tabindex");
        badge.textContent = uiT("ui.vbide.status.pausedEditsStaged");
        badge.title = uiT("ui.vbide.status.pausedEditsStagedTitle");
      } else {
        delete badge.dataset.pending;
        badge.classList.remove("status-clickable");
        badge.removeAttribute("role");
        badge.removeAttribute("tabindex");
        badge.textContent = uiT("ui.vbide.status.paused");
        badge.title = uiT("ui.vbide.status.pausedTitle");
      }
    } else if (this.debugMode === "run") {
      badge.hidden = false;
      badge.dataset.mode = "run";
      delete badge.dataset.pending;
      badge.classList.remove("status-clickable");
      badge.removeAttribute("role");
      badge.removeAttribute("tabindex");
      badge.textContent = uiT("ui.vbide.status.running");
      badge.title = uiT("ui.vbide.status.runningTitle");
    } else {
      badge.hidden = true;
      badge.textContent = "";
      delete badge.dataset.mode;
      delete badge.dataset.pending;
      badge.classList.remove("status-clickable");
      badge.removeAttribute("role");
      badge.removeAttribute("tabindex");
      badge.removeAttribute("title");
    }
  }

  /**
   * Replaces the Watch panel content. Not stopped is the idle state; stopped with no rows
   * means no watches are set.
   */
  setWatches(stopped: boolean, rows: WatchRow[], context: string | null = null): void {
    this.debugPanels.setWatches(stopped, rows, context);
  }

  /**
   * Shows a message briefly in the status line.
   *
   * The status line rather than a dialog: this is for actions that were legitimately declined, and
   * a modal reply to a click the developer has already moved on from is worse than the silence it
   * replaces. It clears itself, so nothing has to be dismissed.
   */
  notify(text: string, sticky = false): void {
    // Any new notice replaces whatever was there, including a sticky one, so a held condition
    // never outlives a later message about something else.
    if (this.noticeTimer !== undefined) {
      clearTimeout(this.noticeTimer);
      this.noticeTimer = undefined;
    }

    // A sticky notice with nothing to say is how a held condition ends.
    if (sticky && text === "") {
      this.statusNotice.classList.remove("visible");
      this.statusNotice.textContent = "";
      return;
    }

    this.statusNotice.textContent = text;
    this.statusNotice.classList.add("visible");

    if (sticky) {
      return;
    }

    this.noticeTimer = setTimeout(() => {
      this.statusNotice.classList.remove("visible");
      this.statusNotice.textContent = "";
      this.noticeTimer = undefined;
    }, 5000);
  }

  /**
   * The properties panel as it stands, for the snapshot: the component it is showing, its kind,
   * and every row with the value the grid is displaying.
   */
  propertiesShown(): { component: string; kind: string; round: number; rows: ShellProperty[] } {
    return this.propertiesPanel.propertiesShown();
  }

  /**
   * Edits a property THROUGH THE PANEL, which is the only path a developer has to the object
   * model's own property setter.
   */
  editPropertyByName(name: string, value: string): boolean {
    return this.propertiesPanel.editPropertyByName(name, value);
  }

  /**
   * Presses a toolbar button by its command id, through the button's own click.
   *
   * THE STRIP IS THE PRODUCT'S COMMAND SURFACE and nothing could reach it. Thirty commands live
   * there - the Object Browser, the sync dialog, the Panes menu, Help, the indent and fold
   * cluster - and the only way in was to find the element by its data-command attribute and click
   * it, which three harness files do. A test that finds its own button keeps passing after the
   * button is renamed, removed, or left out of the build because its editor action was not
   * bundled, because it never went through the dispatch that would have noticed.
   *
   * Clicked rather than dispatched to the handler directly: the click listener is the path, and
   * a disabled button swallows a click exactly as it does for a person, which is the behaviour
   * the needsBreak commands rely on.
   */
  pressToolbarCommand(id: string): { did: boolean; detail: string } {
    const wanted = id.trim().toLowerCase();
    const buttons = [
      ...this.toolbarRoot.querySelectorAll<HTMLButtonElement>("button[data-command]"),
    ];
    const button = buttons.find((one) => (one.dataset.command ?? "").toLowerCase() === wanted);

    if (!button || button.hidden) {
      // A grouped command has no button of its own: its group is opened and its row clicked.
      const grouped = pressGroupedCommand(this.toolbarRoot, id);
      if (grouped) {
        return grouped;
      }

      if (button?.hidden) {
        return { did: false, detail: `${id} is not available in this host` };
      }

      const drawn = toolbarEntries(this.toolbarRoot)
        .map((one) => one.id)
        .filter(Boolean);
      return {
        did: false,
        detail:
          `the toolbar has no ${id}. A command whose editor action was not bundled is left ` +
          `out of the strip rather than drawn dead. It is showing: ${drawn.join(", ")}`,
      };
    }

    if (button.disabled) {
      return {
        did: false,
        detail:
          `${id} is on the strip and disabled` +
          (button.dataset.needsBreak === "1" ? "; it needs break mode" : ""),
      };
    }

    button.click();
    return { did: true, detail: `pressed ${id}` };
  }

  /**
   * The commands the strip is drawing, and whether each can be pressed.
   *
   * A command missing from this list is a command whose editor action was not bundled: those are
   * left out and named in the console rather than drawn dead, so the list is the honest answer to
   * "what can this build actually do" - which menu-bar.mjs was scraping the DOM for.
   */
  toolbarCommandsShown(): { id: string; label: string; disabled: boolean; group?: string }[] {
    return toolbarEntries(this.toolbarRoot);
  }

  /** Opens a toolbar group as a hover would, and answers the commands its rows offer. */
  openToolbarGroup(name: string): { did: boolean; detail: string; rows: string[] } {
    return openToolbarGroup(this.toolbarRoot, name);
  }

  /** What the status line is saying, for the snapshot. Empty when it is showing nothing. */
  currentNotice(): string {
    return this.statusNotice.classList.contains("visible")
      ? (this.statusNotice.textContent ?? "")
      : "";
  }

  /**
   * The status bar's caret readout and module name, for the snapshot - read from the elements
   * the render writes, not from any record of what was last computed, because the readout the
   * developer trusts about where a Run will land is the one on screen.
   */
  currentPosition(): string {
    return this.statusPosition.textContent ?? "";
  }

  currentModule(): string {
    return this.statusModule.textContent ?? "";
  }

  /**
   * The host is holding a tab close because the module has unsaved changes. Ask, and answer
   * the close with the choice: Save writes the project and closes, Don't Save puts the
   * module back to its saved text and closes, Cancel leaves everything as it is.
   */
  confirmClose(
    name: string,
    project: string | null,
    answer?: (chosen: "save" | "discard") => void,
    face?: string,
  ): void {
    this.modalsAndMenus.confirmClose(name, project, answer, face);
  }

  /** Highlights an unlocked target project row during inter-project module drag (#493). */
  highlightProjectDropTarget(
    clientX: number,
    clientY: number,
    sourceProject: string | null,
  ): string | null {
    return this.explorer.highlightProjectDropTarget(clientX, clientY, sourceProject);
  }

  /** Names of all currently open unlocked projects in display order (#494). */
  unlockedProjects(): string[] {
    return this.explorer.unlockedProjects();
  }

  /** Refreshes the currently unfolded Explorer module's procedures (#562). */
  refreshExplorerOutline(module?: string, project?: string | null, immediate = false): void {
    this.explorer.refreshExpandedOutline(module, project, immediate);
  }

  /** Clears any inter-project module drop highlight (#493). */
  clearProjectDropTarget(): void {
    this.explorer.clearProjectDropTarget();
  }

  /** Restores the live dock/pane arrangement immediately (used by Reset All Settings, #475). */
  restorePaneDefaultsNow(): void {
    this.docks.restoreDefaults();
  }

  /** Ask before replacing the shared pane arrangement with its first-run defaults. */
  confirmRestorePaneDefaults(): void {
    this.modalsAndMenus.confirmRestorePaneDefaults();
  }

  /** Keep the changed code visible while VBA is paused, or let the developer reset and apply it. */
  confirmBreakEdit(
    name: string,
    resetAndApply: () => void,
    options?: BreakEditConfirmOptions,
  ): void {
    this.modalsAndMenus.confirmBreakEdit(name, resetAndApply, options);
  }

  /** Shows where the caret is, plus selection size when text is selected. */
  setPosition(
    line: number,
    column: number,
    selectedChars = 0,
    selectedLines = 0,
    rawColumn?: number,
  ): void {
    this.lastPositionState = {
      line,
      column,
      selectedChars,
      selectedLines,
      ...(rawColumn !== undefined ? { rawColumn } : {}),
    };
    const sel =
      selectedChars > 0
        ? selectedLines > 1
          ? ` ${uiT("ui.vbide.status.selectedLinesChars", { lines: selectedLines, chars: selectedChars })}`
          : ` ${uiT("ui.vbide.status.selectedChars", { chars: selectedChars })}`
        : "";
    this.statusPosition.hidden = false;
    this.statusPosition.textContent = `${uiT("ui.vbide.status.position", { line, column })}${sel}`;
    const baseTip = uiT("ui.vbide.status.goToLine");
    this.statusPosition.title =
      rawColumn !== undefined && rawColumn !== column
        ? uiT("ui.vbide.shell.statusPositionRawColTitle", { baseTip, column, rawColumn })
        : baseTip;
  }

  /** Shows which procedure the caret is in, beside the module (#23). */
  setCaret(
    module: string | null,
    project: string | null,
    line: number,
    procedure: ProcedureRange | null,
  ): void {
    this.lastPqCaretHasQuery = false;
    this.lastPqCaretStepName = null;
    this.statusProcedure.textContent =
      module === null
        ? ""
        : procedure === null
          ? uiT("ui.vbide.shell.declarations")
          : describeProcedure(procedure);
    this.statusProcedure.hidden = !this.statusProcedure.textContent;
    this.explorer.setPowerQueryCaret(null, null, 1, null);
    this.explorer.setCaret(module, project, line, procedure?.name ?? null);
    if (this.isOutlineVisible()) {
      this.outline.setCaretLine(module, project, line, null);
    }
  }

  /** Updates status bar, Explorer step highlight, and Outline caret for a Power Query M tab. */
  setPowerQueryCaret(
    project: string | null,
    queryName: string | null,
    stepLine: number,
    stepName: string | null,
    caretLine: number = stepLine,
  ): void {
    this.lastPqCaretHasQuery = queryName !== null;
    this.lastPqCaretStepName = stepName;
    this.statusProcedure.textContent =
      queryName === null
        ? ""
        : stepName
          ? uiT("ui.vbide.status.pqStep", { step: stepName })
          : uiT("ui.vbide.shell.powerQueryM");
    this.statusProcedure.hidden = !this.statusProcedure.textContent;
    this.explorer.setCaret(null, null, 1, null);
    this.explorer.setPowerQueryCaret(project, queryName, stepLine, stepName);
    if (this.isOutlineVisible()) {
      this.outline.setCaretLine(queryName, project, caretLine, "pq");
    }
  }

  /** True when the Outline pane is currently docked and the active tab of its group. */
  isOutlineVisible(): boolean {
    return this.docks.isVisible("outline");
  }

  /** Updates the Outline pane's module and symbol hierarchy. */
  setOutline(
    moduleName: string | null,
    projectName: string | null,
    symbols: ExplorerProcedure[],
    caretLine?: number,
    face?: string | null,
  ): void {
    this.outline.setOutline(moduleName, projectName, symbols, caretLine, face);
  }

  /** The procedure readout as it stands, for the xlide api's `ui` route. */
  currentProcedure(): string {
    return this.statusProcedure.textContent ?? "";
  }

  /** Shows or hides the Power Query toolbar button based on whether the host is Excel. */
  setPowerQueryAvailable(available: boolean): void {
    this.powerQueryAvailable = available;
    const btn = this.toolbarRoot.querySelector<HTMLElement>('[data-command="openPowerQuery"]');
    if (btn) {
      btn.hidden = !available;
    }
  }

  /** Re-translates static shell DOM, dock seat tabs, toolbar buttons, status bar, and panes in place. */
  refreshLocalization(): void {
    translateStaticShellDom();
    this.docks.retitleSeats({
      explorer: uiT("ui.vbide.pane.explorer"),
      properties: uiT("ui.vbide.pane.properties"),
      outline: uiT("ui.vbide.pane.outline"),
      problems: uiT("ui.vbide.pane.problems"),
      immediate: uiT("ui.vbide.pane.immediate"),
      locals: uiT("ui.vbide.pane.locals"),
      watch: uiT("ui.vbide.pane.watch"),
      tests: uiT("ui.vbide.pane.tests"),
      changes: uiT("ui.vbide.pane.changes"),
      scm: uiT("ui.vbide.pane.scm"),
      tags: uiT("ui.vbide.pane.tags"),
      bookmarks: uiT("ui.vbide.pane.bookmarks"),
      regions: uiT("ui.vbide.pane.regions"),
      breakpoints: uiT("ui.vbide.pane.breakpoints"),
      callstack: uiT("ui.vbide.pane.callstack"),
      callhierarchy: uiT("ui.vbide.pane.callhierarchy"),
      profiler: uiT("ui.vbide.pane.profiler"),
    });
    this.rebuildToolbar();
    this.renderDebugStatusBadge();

    this.statusProblems.title = uiT("ui.vbide.status.showProblems");
    this.statusPosition.title = uiT("ui.vbide.status.goToLine");
    this.statusModule.title = uiT("ui.vbide.status.revealModule");
    this.statusProcedure.title = uiT("ui.vbide.status.goToSymbol");
    if (this.lastPositionState && !this.statusPosition.hidden) {
      const { line, column, selectedChars, selectedLines, rawColumn } = this.lastPositionState;
      this.setPosition(line, column, selectedChars, selectedLines, rawColumn);
    }
    if (this.lastPqCaretHasQuery && !this.statusProcedure.hidden) {
      this.statusProcedure.textContent = this.lastPqCaretStepName
        ? uiT("ui.vbide.status.pqStep", { step: this.lastPqCaretStepName })
        : uiT("ui.vbide.shell.powerQueryM");
    }

    this.problemsPanel.refreshLocalization();
    this.propertiesPanel.refreshLocalization();
    this.debugPanels.refreshLocalization();
    this.immediatePanel.refreshLocalization();
  }

  /** Attaches the Power Query store to the Explorer tree (Excel host). */
  setPowerQueryStore(store: PowerQueryStore, handlers: ExplorerPowerQueryHandlers): void {
    this.explorer.setPowerQueryStore(store, handlers);
  }

  /** Syncs the active Power Query highlight in the Explorer tree. */
  setActivePowerQuery(project: string | null, queryName: string | null): void {
    this.explorer.setActivePowerQuery(project, queryName);
  }

  /** Replaces the VBA host findings, merging with live Power Query M diagnostics. */
  setFindings(findings: ShellFinding[]): void {
    this.problemsPanel.setFindings(findings);
  }

  /** Reports analysis engine lifecycle state ("starting", "ready", "restarting", "unavailable"). */
  setAnalysisStatus(status: AnalysisStatus, detail?: string): void {
    this.problemsPanel.setAnalysisStatus(status, detail);
  }

  /** Replaces the live Power Query M diagnostics, merging with VBA host findings. */
  setPowerQueryFindings(findings: ShellFinding[]): void {
    this.problemsPanel.setPowerQueryFindings(findings);
  }

  /** Replaces the live Code Style info diagnostics, merging with analyzer and Power Query findings (#673). */
  setCodeStyleFindings(findings: ShellFinding[]): void {
    this.problemsPanel.setCodeStyleFindings(findings);
  }

  private hostCommand(id: string, project?: string): void {
    this.handlers.command({
      id,
      target: "host",
      ...(project ? { project } : {}),
    });
  }
}
