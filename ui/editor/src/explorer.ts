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

import {
  currentSettings,
  onSettingsApplied,
  type EditorSettings,
  type PersonalWorkbookMode,
} from "./settings.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import {
  allFolders,
  ancestorPaths,
  buildFolderTree,
  folderKey,
  folderSegments,
  type FolderNode,
} from "./foldertree.js";
import { memberGlyphElement, pqQueryGlyphClass, scrollRowWithLookahead } from "./membericons.js";
import { orderMembers } from "./memberorder.js";
import {
  buildWorkbookQueryHierarchy,
  loadTargetBadge,
  loadTargetLabel,
  type PowerQueryItem,
  type PowerQueryStore,
} from "./powerquery/pqStore.js";

export interface ExplorerPowerQueryHandlers {
  openCode(project: string, queryName: string, line?: number): void;
  openModal(project: string, queryName?: string): void;
  newQuery(project: string): void;
  queryContext(project: string, queryName: string, x: number, y: number): void;
  sectionContext(project: string, x: number, y: number): void;
}

/** Component kinds, as the host numbers them. */
export const enum ComponentKind {
  StandardModule = 1,
  ClassModule = 2,
  Form = 3,
  ActiveXDesigner = 11,
  Document = 100,
}

export interface ExplorerComponent {
  name: string;
  kind: number;
  /** The folder its '@Folder annotation names, dotted, or nothing: the host read it. */
  folder?: string | null;
  /**
   * A worksheet's or chart's name on its tab, shown in brackets after the code name the way the
   * native Project Explorer shows "Sheet4 (Sheet1)" (#98). Absent for every other module.
   */
  caption?: string | null;
}

/** The two layouts the pane offers. */
export type ExplorerView = EditorSettings["explorerView"];
export type ExplorerSort = EditorSettings["explorerSort"];

export interface ExplorerProject {
  name: string;
  components: ExplorerComponent[];
  /** The VBE will not expose components until its own password prompt unlocks this project. */
  locked?: boolean;
  /** Excluded from linting, Problems, and Tests (#344). Rendered muted in the explorer. */
  ignored?: boolean;
}

/** One member of a module: kind, 1-based line, and optional endLine, visibility, detail, and children. */
export interface ExplorerProcedure {
  name: string;
  kind: string;
  line: number;
  endLine?: number;
  visibility?: string;
  detail?: string;
  children?: ExplorerProcedure[];
}

/** The tree as the xlide api reports it. */
export interface ExplorerSnapshot {
  selected: string | null;
  active: string | null;
  attentionProject: string | null;
  unfolded: { module: string; project: string | null } | null;
  /** Whether the "Explorer follows the editor" setting is on, since it gates every automatic move. */
  follows: boolean;
  /** Which layout is showing. */
  view: ExplorerView;
  /** How an unfolded module lists its members. */
  sort: ExplorerSort;
  /** The procedure row wearing the caret's mark, or null when no row does. */
  currentProcedure: { module: string; project: string | null; name: string; line: number } | null;
  projects: {
    name: string;
    locked: boolean;
    ignored: boolean;
    expanded: boolean;
    /** Every folder the project's annotations make, parents first, whether the folder view is showing or not. */
    folders: { path: string; expanded: boolean; modules: number }[];
    modules: {
      name: string;
      kind: string;
      /** The folder the module's annotation names, or null at the root. */
      folder: string | null;
      problems: number;
      unfolded: boolean;
      procedures: ExplorerProcedure[];
    }[];
  }[];
  /** Power Query tree summary when attached on Excel hosts. */
  powerQuery?: {
    supported: boolean;
    activeQuery: { project: string; name: string } | null;
    currentStep: { project: string; queryName: string; name: string; line: number } | null;
    workbooks: {
      project: string;
      queries: number;
      expanded: boolean;
      dirty: number;
      problems: number;
    }[];
  };
}

interface KindMeta {
  /** The kind spelled the way the companion editor spells it beside a module's name. */
  type: string;
  icon: string;
  order: number;
}

const KIND_META: Record<number, KindMeta> = {
  [ComponentKind.Document]: { type: "document", icon: "symbol-namespace", order: 0 },
  [ComponentKind.Form]: { type: "userform", icon: "window", order: 1 },
  [ComponentKind.ActiveXDesigner]: { type: "designer", icon: "window", order: 1 },
  [ComponentKind.StandardModule]: { type: "standard", icon: "symbol-module", order: 2 },
  [ComponentKind.ClassModule]: { type: "class", icon: "symbol-class", order: 3 },
};

const KIND_FALLBACK: KindMeta = { type: "module", icon: "symbol-module", order: 4 };

function kindMeta(kind: number): KindMeta {
  return KIND_META[kind] ?? KIND_FALLBACK;
}

export interface ExplorerHandlers {
  /** Single click: the component becomes the selection, and nothing opens. The project says
   *  WHICH one: the Properties pane follows the selection, and two projects can share a name. */
  select(name: string, project?: string | null): void;
  /** Double click, or Enter on the focused item: the component's code opens. The project says
   *  WHICH one when two projects share the name. */
  open(name: string, project?: string): void;
  /** Right click on a component: the menu for its class, at this position. The PROJECT is part
   *  of it, because every action the menu offers acts on a module, and a module is a name in a
   *  project. Without it the menu's Open, Rename and Close all resolved by bare name and would
   *  act on whichever project answered first (2026-08-08). */
  context(name: string, kind: number, x: number, y: number, project?: string): void;
  /** Right click on a project's row. */
  projectContext(project: string, x: number, y: number): void;
  /** The developer pressed a project's plus: what can be added to it, under the button. */
  projectAdd(project: string, x: number, y: number): void;
  /** Open the native VBE Project Explorer for its password prompt. */
  unlockProject(project: string): void;
  /** A module's procedures, for its unfolded node; null when no answer came. */
  outline(module: string, project?: string): Promise<ExplorerProcedure[] | null>;
  /** A procedure was picked: go to its line in its module, in its project. */
  openProcedure(module: string, line: number, project?: string): void;

  /** A form's designer was picked in the tree: open its design face, the way the tab's own menu
   * does. */
  openDesigner(module: string, project?: string): void;
  /**
   * A row is being dragged toward the editor: a module, or a procedure carrying its line.
   * `became` fires if the press turns into a real drag, so the click it would otherwise be
   * can be swallowed - a drag that ALSO clicked would unfold the accordion mid-gesture. The
   * flag it sets is reset on the next pointerdown, not on a timer, so a drag ending outside
   * the tree cannot leave a click eaten later.
   */
  dragRow(
    payload: {
      module: string;
      project?: string;
      kind?: number;
      line?: number;
      member?: string;
      face?: string;
    },
    start: PointerEvent,
    became: () => void,
  ): void;
  /** Dragging a project row out of the window exports a full reference map .txt (#494). */
  dragProject?: (project: string, start: PointerEvent, became: () => void) => void;
  /**
   * The developer pressed the other layout's tab. The layout is a SETTING, so this asks the host
   * to change it the way the dialog does; the tree redraws when the echo lands, and not before.
   */
  changeView(view: ExplorerView): void;
  /** The developer picked another member order in the header: a settings change, echoed back. */
  changeSort(sort: ExplorerSort): void;
  /** Right-click on a red diagnostic problem badge in Explorer (#470). */
  badgeContext?(x: number, y: number): void;
  /** A line for the host's log, for the defects only the log's data cadence explains. */
  trace?(text: string): void;
}

export class Explorer {
  private readonly root: HTMLElement;
  private readonly handlers: ExplorerHandlers;
  /** True while a primary pointer press is in flight inside the tree so background refreshes do not detach the click target before click fires. */
  private pointerPressed = false;
  private pointerPressToken = 0;
  private renderDeferred = false;
  private clearPointerGuard: (() => void) | null = null;
  private unsubPqStore: (() => void) | null = null;

  private projects: ExplorerProject[] = [];
  private active: string | null = null;
  private selected: string | null = null;

  /*
   * WHICH PROJECT the active and selected rows belong to.
   *
   * A row used to be matched by NAME alone, and every project has a ThisWorkbook and a Sheet1.
   * With two projects open, clicking one lit BOTH rows: the tree said the module was open in
   * two places at once, and the properties panel and the twisty followed whichever the render
   * reached first (reported 2026-08-08, with two unsaved projects side by side).
   *
   * A module is a name IN a project, so the pair is what identifies it.
   */
  private activeProject: string | null = null;
  private selectedProject: string | null = null;
  private problemCounts = new Map<string, number>();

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

  /** True from a row drag until the click it would otherwise become has been swallowed. */
  private dragConsumedClick = false;

  /**
   * Folded folders, by project and path. Folders start OPEN: the view exists to show the
   * structure, and a fresh tree hiding every module behind a click would show none of it. From
   * there they follow the editor like the projects do (see setExpandedModule): the folders on
   * the way to the module being edited open, the rest fold when the attention moves, and a
   * folder the developer opened or shut by hand keeps that until the attention genuinely moves.
   */
  private readonly collapsedFolders = new Set<string>();

  /** The procedure row wearing the caret's mark. See setCaret. */
  private currentProcedure: {
    module: string;
    project: string | null;
    name: string;
    line: number;
  } | null = null;

  /** The tab strip above the tree, when the shell gave it one. */
  private readonly views: HTMLElement | null;

  /** Power Query workbook store & handlers (active when host is Excel). */
  private pqStore: PowerQueryStore | null = null;
  private pqHandlers: ExplorerPowerQueryHandlers | null = null;
  private readonly expandedPqSections = new Set<string>();
  private readonly collapsedPqGroups = new Set<string>();
  private readonly expandedPqQueries = new Set<string>();
  private activePqQuery: { project: string; name: string } | null = null;
  private currentPqStep: { project: string; queryName: string; name: string; line: number } | null =
    null;

  /** The layout last drawn, so a settings echo that changed something else redraws nothing. */
  private drawnView: ExplorerView = currentSettings().explorerView;

  /** The member order last drawn, for the same reason. */
  private drawnSort: ExplorerSort = currentSettings().explorerSort;
  private drawnPersonalMode: PersonalWorkbookMode = currentSettings().explorerPersonalWorkbookMode;

  /** The member-order picker in the header, kept to follow the setting's echo. */
  private sortSelect: HTMLSelectElement | null = null;
  private filterText = "";

  /**
   * The member-order picker: a labelled select, because three choices with words are clearer
   * than an icon that cycles. It ASKS, like the layout tabs: the order is a setting the host
   * owns, and the tree redraws on the echo.
   */
  private sortControl(): HTMLElement {
    const label = document.createElement("label");
    label.className = "explorer-sort";
    const text = document.createElement("span");
    text.className = "explorer-sort-label";
    text.textContent = uiT("ui.vbide.explorer.sortLabel");
    const select = document.createElement("select");
    select.id = "explorer-sort";
    select.title = uiT("ui.vbide.explorer.sortTitle");
    for (const [value, key] of [
      ["code", "ui.vbide.explorer.sortCode"],
      ["name", "ui.vbide.explorer.sortName"],
      ["kind", "ui.vbide.explorer.sortKind"],
      ["visibility", "ui.vbide.explorer.sortVisibility"],
    ] as const) {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = uiT(key);
      select.appendChild(option);
    }
    select.value = currentSettings().explorerSort;
    select.addEventListener("change", () => {
      const sort = select.value as ExplorerSort;
      if (currentSettings().explorerSort !== sort) {
        this.handlers.changeSort(sort);
      }
    });
    this.sortSelect = select;
    label.append(text, select);
    return label;
  }

  constructor(root: HTMLElement, handlers: ExplorerHandlers, views: HTMLElement | null = null) {
    this.root = root;
    this.handlers = handlers;
    this.views = views;

    // The two layout tabs. They ASK for the layout rather than switching to it: the layout is a
    // setting the host owns, and the tree redraws on the echo, the same road the dialog takes.
    if (views) {
      // The header row: the layout tabs, sort control, manual Collapse All, and compact filter input.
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
      collapseBtn.innerHTML =
        '<span class="codicon codicon-collapse-all" aria-hidden="true"></span>';
      collapseBtn.addEventListener("click", () => this.collapseAll(true));

      topRow.append(tabs, this.sortControl(), collapseBtn);

      const filterInput = document.createElement("input");
      filterInput.id = "explorer-filter";
      filterInput.type = "search";
      filterInput.placeholder = uiT("ui.vbide.explorer.filterPlaceholder");
      filterInput.setAttribute("aria-label", uiT("ui.vbide.explorer.filterAria"));
      let filterTimer: ReturnType<typeof setTimeout> | null = null;
      filterInput.addEventListener("input", () => {
        this.filterText = filterInput.value.trim().toLowerCase();
        if (filterTimer !== null) {
          clearTimeout(filterTimer);
          filterTimer = null;
        }
        const total = this.projects.reduce((sum, p) => sum + p.components.length, 0);
        if (this.filterText.length === 0 || total <= 120) {
          this.render();
        } else {
          filterTimer = setTimeout(() => {
            filterTimer = null;
            this.render();
          }, 80);
        }
      });
      filterInput.addEventListener("keydown", (event) => {
        if (event.key === "Escape") {
          event.preventDefault();
          if (filterTimer !== null) {
            clearTimeout(filterTimer);
            filterTimer = null;
          }
          if (filterInput.value.length > 0) {
            filterInput.value = "";
            this.filterText = "";
            this.render();
          } else {
            this.root.querySelector<HTMLElement>('[role="treeitem"]')?.focus();
          }
        } else if (event.key === "ArrowDown") {
          const first = this.root.querySelector<HTMLElement>('[role="treeitem"]');
          if (first) {
            event.preventDefault();
            first.focus();
          }
        }
      });

      views.replaceChildren(topRow, filterInput);
      for (const [view, key] of [
        ["tree", "ui.vbide.explorer.tabTree"],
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
            this.handlers.changeView(view);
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
              : (currentIdx + (event.key === "ArrowRight" ? 1 : -1) + buttons.length) %
                buttons.length;
        const target = buttons[nextIdx];
        if (target) {
          const nextView = target.dataset.view as "tree" | "folders" | undefined;
          if (nextView && currentSettings().explorerView !== nextView) {
            this.handlers.changeView(nextView);
          }
          target.focus();
        }
      });
      this.paintViewTabs();
    }

    onSettingsApplied((settings) => {
      if (
        settings.explorerView !== this.drawnView ||
        settings.explorerSort !== this.drawnSort ||
        settings.explorerPersonalWorkbookMode !== this.drawnPersonalMode
      ) {
        const modeChanged = settings.explorerPersonalWorkbookMode !== this.drawnPersonalMode;
        this.drawnSort = settings.explorerSort;
        this.drawnPersonalMode = settings.explorerPersonalWorkbookMode;
        if (
          modeChanged &&
          settings.explorerPersonalWorkbookMode === "pinToBottom" &&
          this.projects.some((p) => !isPersonalWorkbook(p))
        ) {
          for (const project of this.projects) {
            if (isPersonalWorkbook(project)) {
              this.expandedProjects.set(project.name, false);
            }
          }
        }
        if (this.sortSelect) {
          this.sortSelect.value = settings.explorerSort;
        }
        this.paintViewTabs();
        this.render();
      }
    });

    onDidChangeUiLanguage(() => {
      this.refreshHeaderLocalization();
      this.render();
    });

    // A row can be DRAGGED to the editor: a module row opens where it lands, a procedure row
    // opens and goes to its line. The press only becomes a drag past the movement threshold,
    // so ordinary clicks are untouched; when it does, the click it would still produce is
    // swallowed below, or the gesture would also unfold the accordion on its way out.
    this.root.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) {
        return;
      }

      // EVERY fresh press starts with a clean slate. This is the whole click-suppression: a
      // drag sets the flag, the click that drag produces consumes it - and if the drag ended
      // OUTSIDE the tree there is no such click, so the flag would linger and eat the next
      // honest press. Clearing it here, deterministically, at the start of the very gesture
      // that would be eaten, is what a timer could only race ("clicking the project row
      // sometimes takes two clicks", 2026-08-12).
      this.dragConsumedClick = false;
      this.clearPointerGuard?.();
      this.clearPointerGuard = null;

      // Skip native scrollbar drags on this.root (which may not fire pointerup in WebView2).
      const onScrollbar =
        event.target === this.root ||
        event.offsetX > this.root.clientWidth ||
        event.offsetY > this.root.clientHeight;
      if (!onScrollbar) {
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

      const target = event.target as HTMLElement;
      if (
        target.closest(
          "[data-toggle], [data-add-project], [data-pq-root], [data-pq-group], [data-pq-toggle], [data-pq-modal], [data-pq-add]",
        )
      ) {
        return;
      }

      const pqStepRow = target.closest<HTMLElement>("[data-pq-step]");
      if (pqStepRow?.dataset.pqStep && pqStepRow.dataset.pqProject) {
        const line = Number(pqStepRow.dataset.pqStepLine ?? "1");
        const stepName = pqStepRow.querySelector(".tree-proc-name")?.textContent?.trim();
        this.handlers.dragRow(
          {
            module: pqStepRow.dataset.pqStep,
            project: pqStepRow.dataset.pqProject,
            line: Number.isFinite(line) ? line : 1,
            ...(stepName ? { member: stepName } : {}),
            face: "pq",
          },
          event,
          () => {
            this.dragConsumedClick = true;
          },
        );
        return;
      }

      const pqQueryRow = target.closest<HTMLElement>("[data-pq-query]");
      if (pqQueryRow?.dataset.pqQuery && pqQueryRow.dataset.pqProject) {
        this.handlers.dragRow(
          {
            module: pqQueryRow.dataset.pqQuery,
            project: pqQueryRow.dataset.pqProject,
            face: "pq",
          },
          event,
          () => {
            this.dragConsumedClick = true;
          },
        );
        return;
      }

      const procedure = this.procedureAt(event);
      // The ghost chip wears the member's name as the row spells it; the row is in hand.
      const spelled = (target.closest("[data-proc-module]")?.textContent ?? "").trim();
      const compRow = procedure ? null : target.closest<HTMLElement>("[data-component]");
      const component = compRow?.dataset.component ?? null;
      const compKind = compRow?.dataset.kind ? Number(compRow.dataset.kind) : undefined;
      const project = this.projectOf(event);
      const payload = procedure
        ? { ...procedure, ...(spelled ? { member: spelled } : {}) }
        : component
          ? {
              module: component,
              ...(project ? { project } : {}),
              ...(compKind !== undefined && Number.isFinite(compKind) ? { kind: compKind } : {}),
            }
          : null;

      if (payload) {
        // The click this press will produce, if the press becomes a drag, is swallowed below.
        // The flag is RESET by the next pointerdown (above), not by a timer, so a drag that
        // ends outside the tree cannot leave it armed for the next click.
        this.handlers.dragRow(payload, event, () => {
          this.dragConsumedClick = true;
        });
        return;
      }

      const projHeader = target.closest<HTMLElement>("[data-project]");
      const projName = projHeader?.dataset.project ?? null;
      if (projName && !this.isProjectLocked(projName) && this.handlers.dragProject) {
        this.handlers.dragProject(projName, event, () => {
          this.dragConsumedClick = true;
        });
      }
    });

    // One listener for the whole tree. The tree is rebuilt whenever the project changes, and
    // per-item listeners would have to be torn down with it.
    this.root.addEventListener("click", (event) => {
      // The click has arrived, so subsequent renders inside this handler may update the DOM immediately.
      this.pointerPressed = false;

      // A click that was really the tail of a drag has already had its effect at the drop.
      if (this.dragConsumedClick) {
        this.dragConsumedClick = false;
        return;
      }

      // The chevron toggles and does nothing else, so unfolding is never also an open.
      const toggle = (event.target as HTMLElement).closest("[data-toggle]") as HTMLElement | null;
      if (toggle?.dataset.toggle) {
        this.toggleModule(toggle.dataset.toggle, toggle.dataset.inProject);
        return;
      }

      // Before the row itself: the plus sits INSIDE the project row, so without this the same
      // click would also toggle the project open or shut underneath the menu it just opened.
      const add = (event.target as HTMLElement).closest("[data-add-project]") as HTMLElement | null;
      if (add?.dataset.addProject) {
        const box = add.getBoundingClientRect();
        // Under the button rather than at the pointer, so the menu hangs off the control that
        // opened it however it was opened - including from the keyboard, where there is no pointer
        // and a click reports 0,0.
        this.handlers.projectAdd(
          add.dataset.addProject,
          Math.round(box.left),
          Math.round(box.bottom),
        );
        return;
      }

      // Power Query tree interactions (add button, modal button, step chevron, step row, query row, group, section).
      const pqAdd = (event.target as HTMLElement).closest("[data-pq-add]") as HTMLElement | null;
      if (pqAdd?.dataset.pqAdd) {
        this.pqHandlers?.newQuery(pqAdd.dataset.pqAdd);
        return;
      }
      const pqModal = (event.target as HTMLElement).closest(
        "[data-pq-modal]",
      ) as HTMLElement | null;
      if (pqModal?.dataset.pqModal) {
        this.pqHandlers?.openModal(
          pqModal.dataset.pqModal,
          pqModal.dataset.pqModalQuery || undefined,
        );
        return;
      }
      const pqToggle = (event.target as HTMLElement).closest(
        "[data-pq-toggle]",
      ) as HTMLElement | null;
      if (pqToggle?.dataset.pqToggle && pqToggle.dataset.pqProject) {
        const key = `${pqToggle.dataset.pqProject.toLowerCase()}\0${pqToggle.dataset.pqToggle.toLowerCase()}`;
        if (this.expandedPqQueries.has(key)) this.expandedPqQueries.delete(key);
        else this.expandedPqQueries.add(key);
        this.render();
        return;
      }
      const pqStep = (event.target as HTMLElement).closest("[data-pq-step]") as HTMLElement | null;
      if (pqStep?.dataset.pqStep && pqStep.dataset.pqProject) {
        const line = Number(pqStep.dataset.pqStepLine ?? "1");
        this.pqHandlers?.openCode(
          pqStep.dataset.pqProject,
          pqStep.dataset.pqStep,
          Number.isFinite(line) ? line : 1,
        );
        return;
      }
      const pqQuery = (event.target as HTMLElement).closest(
        "[data-pq-query]",
      ) as HTMLElement | null;
      if (pqQuery?.dataset.pqQuery && pqQuery.dataset.pqProject) {
        const proj = pqQuery.dataset.pqProject;
        const name = pqQuery.dataset.pqQuery;
        const key = `${proj.toLowerCase()}\0${name.toLowerCase()}`;
        this.expandedPqQueries.add(key);
        this.activePqQuery = { project: proj, name };
        this.render();
        this.pqHandlers?.openCode(proj, name);
        return;
      }
      const pqGroup = (event.target as HTMLElement).closest(
        "[data-pq-group]",
      ) as HTMLElement | null;
      if (pqGroup?.dataset.pqGroup && pqGroup.dataset.pqProject) {
        const key = `${pqGroup.dataset.pqProject.toLowerCase()}\0${pqGroup.dataset.pqGroup}`;
        if (this.collapsedPqGroups.has(key)) this.collapsedPqGroups.delete(key);
        else this.collapsedPqGroups.add(key);
        this.render();
        return;
      }
      const pqRoot = (event.target as HTMLElement).closest("[data-pq-root]") as HTMLElement | null;
      if (pqRoot?.dataset.pqRoot) {
        const key = pqRoot.dataset.pqRoot.toLowerCase();
        if (this.expandedPqSections.has(key)) this.expandedPqSections.delete(key);
        else this.expandedPqSections.add(key);
        this.render();
        return;
      }

      // Before the procedure test, because a designer row is not one and both are children of
      // the same component.
      const designer = (event.target as HTMLElement).closest(
        "[data-designer-module]",
      ) as HTMLElement | null;
      if (designer?.dataset.designerModule) {
        this.handlers.openDesigner(
          designer.dataset.designerModule,
          designer.dataset.designerProject,
        );
        return;
      }

      const procedure = this.procedureAt(event);
      if (procedure) {
        this.handlers.openProcedure(procedure.module, procedure.line, procedure.project);
        return;
      }

      // A single click selects AND opens. The properties panel follows the selection either
      // way, but a click that only selected read as a tree that had stopped working: opening
      // on a single click is the ergonomic this product follows, deliberately unlike the
      // host's own tree, which asks for a double click.
      const name = this.componentAt(event);
      if (name) {
        const project = this.projectOf(event);
        this.selected = name;
        this.selectedProject = project ?? null;
        this.setExpandedModule(name, project);
        this.render();
        this.handlers.select(name, project);
        this.handlers.open(name, project);
        return;
      }

      // A folder row folds and unfolds, and nothing else: there is nothing to open.
      const folder = this.folderAt(event);
      if (folder) {
        this.toggleFolder(folder.project, folder.path);
        return;
      }

      const project = this.projectAt(event);
      if (project) {
        if (this.isProjectLocked(project)) {
          this.handlers.unlockProject(project);
          return;
        }
        this.expandedProjects.set(project, !(this.expandedProjects.get(project) ?? false));
        this.render();
      }
    });

    this.root.addEventListener("dblclick", (event) => {
      const name = this.componentAt(event);
      if (name) {
        this.handlers.open(name, this.projectOf(event));
      }
    });

    this.root.addEventListener("keydown", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>('[role="treeitem"]');
      if (!row || !this.root.contains(row)) {
        return;
      }

      if (
        event.key === "ArrowDown" ||
        event.key === "ArrowUp" ||
        event.key === "Home" ||
        event.key === "End"
      ) {
        const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
        const idx = items.indexOf(row);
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

      if (event.key === "ArrowRight") {
        if (row.classList.contains("tree-project") && row.dataset.project) {
          event.preventDefault();
          const project = row.dataset.project;
          if (this.isProjectLocked(project)) {
            this.handlers.unlockProject(project);
            return;
          }
          if (!(this.expandedProjects.get(project) ?? false)) {
            this.expandedProjects.set(project, true);
            this.render();
            this.root
              .querySelector<HTMLElement>(`[data-project="${CSS.escape(project)}"]`)
              ?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            items[idx + 1]?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
          event.preventDefault();
          const proj = row.dataset.pqRoot;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.expandedPqSections.add(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            const next = items[idx + 1];
            if (
              next &&
              Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))
            ) {
              next.focus();
            }
          }
          return;
        }
        if (
          row.classList.contains("tree-pq-group") &&
          row.dataset.pqGroup &&
          row.dataset.pqProject
        ) {
          event.preventDefault();
          const gid = row.dataset.pqGroup;
          const proj = row.dataset.pqProject;
          const gKey = `${proj.toLowerCase()}\0${gid}`;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.collapsedPqGroups.delete(gKey);
            this.render(true);
            this.root
              .querySelector<HTMLElement>(
                `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
              )
              ?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            const next = items[idx + 1];
            if (
              next &&
              Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))
            ) {
              next.focus();
            }
          }
          return;
        }
        if (
          row.classList.contains("tree-pq-item") &&
          row.dataset.pqQuery &&
          row.dataset.pqProject
        ) {
          event.preventDefault();
          const qName = row.dataset.pqQuery;
          const proj = row.dataset.pqProject;
          const expandKey = `${proj.toLowerCase()}\0${qName.toLowerCase()}`;
          if (row.getAttribute("aria-expanded") === "false") {
            this.expandedPqQueries.add(expandKey);
            this.render();
            this.root
              .querySelector<HTMLElement>(
                `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
              )
              ?.focus();
          } else if (row.getAttribute("aria-expanded") === "true") {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            items[idx + 1]?.focus();
          }
          return;
        }
        if (
          row.classList.contains("tree-folder") &&
          row.dataset.folder !== undefined &&
          row.dataset.folderProject
        ) {
          event.preventDefault();
          const { folder, folderProject } = row.dataset;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.toggleFolder(folderProject, folder);
            this.root
              .querySelector<HTMLElement>(
                `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`,
              )
              ?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            items[idx + 1]?.focus();
          }
          return;
        }
        const compName = row.dataset.component;
        if (compName && !row.classList.contains("tree-proc")) {
          event.preventDefault();
          const proj = row.dataset.inProject;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.toggleModule(compName, proj);
            const projSel = proj ? `[data-in-project="${CSS.escape(proj)}"]` : "";
            this.root
              .querySelector<HTMLElement>(`[data-component="${CSS.escape(compName)}"]${projSel}`)
              ?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            items[idx + 1]?.focus();
          }
          return;
        }
        return;
      }

      if (event.key === "ArrowLeft") {
        if (row.classList.contains("tree-project") && row.dataset.project) {
          if (this.expandedProjects.get(row.dataset.project) ?? false) {
            event.preventDefault();
            const project = row.dataset.project;
            this.expandedProjects.set(project, false);
            this.render();
            this.root
              .querySelector<HTMLElement>(`[data-project="${CSS.escape(project)}"]`)
              ?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            const proj = row.dataset.pqRoot;
            this.expandedPqSections.delete(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        if (
          row.classList.contains("tree-pq-group") &&
          row.dataset.pqGroup &&
          row.dataset.pqProject
        ) {
          event.preventDefault();
          const gid = row.dataset.pqGroup;
          const proj = row.dataset.pqProject;
          if (row.getAttribute("aria-expanded") === "true") {
            this.collapsedPqGroups.add(`${proj.toLowerCase()}\0${gid}`);
            this.render(true);
            this.root
              .querySelector<HTMLElement>(
                `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
              )
              ?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-pq-step") && row.dataset.pqStep && row.dataset.pqProject) {
          event.preventDefault();
          const qName = row.dataset.pqStep;
          const proj = row.dataset.pqProject;
          this.root
            .querySelector<HTMLElement>(
              `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )
            ?.focus();
          return;
        }
        if (
          row.classList.contains("tree-pq-item") &&
          row.dataset.pqQuery &&
          row.dataset.pqProject
        ) {
          event.preventDefault();
          const qName = row.dataset.pqQuery;
          const proj = row.dataset.pqProject;
          if (row.getAttribute("aria-expanded") === "true") {
            this.expandedPqQueries.delete(`${proj.toLowerCase()}\0${qName.toLowerCase()}`);
            this.render();
            this.root
              .querySelector<HTMLElement>(
                `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
              )
              ?.focus();
          } else {
            const parent = this.previousAncestorTreeItem(row);
            parent?.focus();
          }
          return;
        }
        if (
          row.classList.contains("tree-folder") &&
          row.dataset.folder !== undefined &&
          row.dataset.folderProject
        ) {
          event.preventDefault();
          const { folder, folderProject } = row.dataset;
          if (row.getAttribute("aria-expanded") === "true") {
            this.toggleFolder(folderProject, folder);
            this.root
              .querySelector<HTMLElement>(
                `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`,
              )
              ?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        const parentMod = row.dataset.procModule ?? row.dataset.designerModule;
        if (row.classList.contains("tree-proc") && parentMod) {
          event.preventDefault();
          const proj = row.dataset.procProject ?? row.dataset.designerProject;
          const projSel = proj ? `[data-in-project="${CSS.escape(proj)}"]` : "";
          this.root
            .querySelector<HTMLElement>(`[data-component="${CSS.escape(parentMod)}"]${projSel}`)
            ?.focus();
          return;
        }
        const compName = row.dataset.component;
        if (compName) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            const proj = row.dataset.inProject;
            this.toggleModule(compName, proj);
            const projSel = proj ? `[data-in-project="${CSS.escape(proj)}"]` : "";
            this.root
              .querySelector<HTMLElement>(`[data-component="${CSS.escape(compName)}"]${projSel}`)
              ?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        return;
      }

      // A button already turns Enter into a click; this turns it into an open instead, so the
      // keyboard can do everything the mouse can. Procedure rows keep the click.
      if (event.key === "Enter") {
        const name = this.componentAt(event);
        if (name) {
          event.preventDefault();
          this.handlers.open(name, this.projectOf(event));
          return;
        }
      }

      // The project row stopped being a button when it grew one, and with the element went the
      // keyboard behaviour the element carried. Enter and Space toggle it, as they did.
      if (event.key !== "Enter" && event.key !== " ") {
        return;
      }

      if (
        (event.target as HTMLElement).closest("[data-add-project], [data-pq-modal], [data-pq-add]")
      ) {
        return;
      }

      if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
        event.preventDefault();
        const proj = row.dataset.pqRoot;
        const key = proj.toLowerCase();
        if (this.expandedPqSections.has(key)) this.expandedPqSections.delete(key);
        else this.expandedPqSections.add(key);
        this.render();
        this.root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
        return;
      }

      if (row.classList.contains("tree-pq-group") && row.dataset.pqGroup && row.dataset.pqProject) {
        event.preventDefault();
        const gid = row.dataset.pqGroup;
        const proj = row.dataset.pqProject;
        const gKey = `${proj.toLowerCase()}\0${gid}`;
        if (this.collapsedPqGroups.has(gKey)) this.collapsedPqGroups.delete(gKey);
        else this.collapsedPqGroups.add(gKey);
        this.render();
        this.root
          .querySelector<HTMLElement>(
            `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
          )
          ?.focus();
        return;
      }

      if (row.classList.contains("tree-pq-item") && row.dataset.pqQuery && row.dataset.pqProject) {
        event.preventDefault();
        const qName = row.dataset.pqQuery;
        const proj = row.dataset.pqProject;
        if (event.key === " ") {
          const expandKey = `${proj.toLowerCase()}\0${qName.toLowerCase()}`;
          if (this.expandedPqQueries.has(expandKey)) this.expandedPqQueries.delete(expandKey);
          else this.expandedPqQueries.add(expandKey);
          this.render();
          this.root
            .querySelector<HTMLElement>(
              `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )
            ?.focus();
        } else {
          this.pqHandlers?.openCode(proj, qName);
        }
        return;
      }

      if (row.classList.contains("tree-project") && row.dataset.project) {
        event.preventDefault();
        const project = row.dataset.project;
        if (this.isProjectLocked(project)) {
          this.handlers.unlockProject(project);
          return;
        }
        this.expandedProjects.set(project, !(this.expandedProjects.get(project) ?? false));
        this.render();

        // The rebuild threw away the element the keyboard was on, and focus went to the body with
        // it: the next Tab would start from the top of the page rather than from the tree.
        (
          this.root.querySelector(`[data-project="${CSS.escape(project)}"]`) as HTMLElement | null
        )?.focus();
        return;
      }

      // A folder row is a treeitem the same way, and keeps the keyboard the same way.
      if (
        row.classList.contains("tree-folder") &&
        row.dataset.folder !== undefined &&
        row.dataset.folderProject
      ) {
        event.preventDefault();
        const { folder, folderProject } = row.dataset;
        this.toggleFolder(folderProject, folder);
        (
          this.root.querySelector(
            `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`,
          ) as HTMLElement | null
        )?.focus();
      }
    });

    this.root.addEventListener("contextmenu", (event) => {
      const badge = (event.target as HTMLElement).closest(".tree-badge") as HTMLElement | null;
      if (badge && this.handlers.badgeContext) {
        event.preventDefault();
        event.stopPropagation();
        this.handlers.badgeContext(event.clientX, event.clientY);
        return;
      }

      const pqQuery = (event.target as HTMLElement).closest(
        "[data-pq-query]",
      ) as HTMLElement | null;
      if (pqQuery?.dataset.pqQuery && pqQuery.dataset.pqProject) {
        event.preventDefault();
        this.pqHandlers?.queryContext(
          pqQuery.dataset.pqProject,
          pqQuery.dataset.pqQuery,
          event.clientX,
          event.clientY,
        );
        return;
      }
      const pqRoot = (event.target as HTMLElement).closest("[data-pq-root]") as HTMLElement | null;
      if (pqRoot?.dataset.pqRoot) {
        event.preventDefault();
        this.pqHandlers?.sectionContext(pqRoot.dataset.pqRoot, event.clientX, event.clientY);
        return;
      }

      const item = (event.target as HTMLElement).closest("[data-component]") as HTMLElement | null;
      if (item?.dataset.component) {
        event.preventDefault();
        this.selected = item.dataset.component;
        this.selectedProject = item.dataset.inProject ?? null;
        this.render();
        this.handlers.select(item.dataset.component, this.selectedProject);
        this.handlers.context(
          item.dataset.component,
          Number(item.dataset.kind ?? "0"),
          event.clientX,
          event.clientY,
          item.dataset.inProject,
        );
        return;
      }

      const project = this.projectAt(event);
      if (project) {
        event.preventDefault();
        this.handlers.projectContext(project, event.clientX, event.clientY);
      }
    });
  }

  private dropTargetRow: HTMLElement | null = null;

  /**
   * Highlights the destination project header row when dragging an exportable component over
   * another open, unlocked project in the Explorer (#493). Returns the target project name or null.
   */
  highlightProjectDropTarget(
    clientX: number,
    clientY: number,
    sourceProject: string | null,
  ): string | null {
    const stack = document.elementsFromPoint(clientX, clientY);
    let targetProject: string | null = null;
    for (const el of stack) {
      if (!(el instanceof HTMLElement) || !this.root.contains(el)) {
        continue;
      }
      const proj =
        el.dataset.project ??
        el.dataset.inProject ??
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
      this.isProjectLocked(targetProject)
    ) {
      this.clearProjectDropTarget();
      return null;
    }

    let headerRow: HTMLElement | null = null;
    for (const candidate of this.root.querySelectorAll<HTMLElement>("[data-project]")) {
      if (candidate.dataset.project?.toLowerCase() === targetProject.toLowerCase()) {
        headerRow = candidate;
        break;
      }
    }

    if (this.dropTargetRow !== headerRow) {
      this.dropTargetRow?.classList.remove("tree-drop-target");
      this.dropTargetRow = headerRow;
      this.dropTargetRow?.classList.add("tree-drop-target");
    }
    return targetProject;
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

  private componentAt(event: Event): string | null {
    const item = (event.target as HTMLElement).closest("[data-component]") as HTMLElement | null;
    return item?.dataset.component ?? null;
  }

  private projectAt(event: Event): string | null {
    const row = (event.target as HTMLElement).closest("[data-project]") as HTMLElement | null;
    return row?.dataset.project ?? null;
  }

  private folderAt(event: Event): { project: string; path: string } | null {
    const row = (event.target as HTMLElement).closest("[data-folder]") as HTMLElement | null;
    if (!row || row.dataset.folder === undefined || !row.dataset.folderProject) {
      return null;
    }
    return { project: row.dataset.folderProject, path: row.dataset.folder };
  }

  private procedureAt(event: Event): { module: string; line: number; project?: string } | null {
    const row = (event.target as HTMLElement).closest("[data-proc-module]") as HTMLElement | null;
    if (!row?.dataset.procModule) {
      return null;
    }
    return {
      module: row.dataset.procModule,
      line: Number(row.dataset.procLine ?? "1"),
      ...(row.dataset.procProject ? { project: row.dataset.procProject } : {}),
    };
  }

  /** The project of the component row an event landed on, when the row carries one. */
  private projectOf(event: Event): string | undefined {
    const item = (event.target as HTMLElement).closest("[data-component]") as HTMLElement | null;
    return item?.dataset.inProject || undefined;
  }

  /** The workspace as last published, respecting PERSONAL.XLSB visibility (#514). */
  snapshot(): ExplorerProject[] {
    return orderExplorerProjects(this.projects, currentSettings().explorerPersonalWorkbookMode);
  }

  setProjects(projects: ExplorerProject[]): void {
    // The host republishes the tree on all sorts of occasions, usually unchanged. An identical
    // push must change nothing on screen: acting on it cleared and refetched the unfolded
    // procedures, which blinked them out and back in a loop.
    const key = JSON.stringify(projects);
    if (key === this.projectsKey) {
      return;
    }

    // A push that got past the guard names itself in the host's log, because a push that
    // CHANGES on a timer is a defect upstream and the diff is the only witness.
    if (this.projectsKey !== "") {
      this.handlers.trace?.(`tree: projects push changed, ${diffExcerpt(this.projectsKey, key)}`);
    }

    this.projectsKey = key;
    this.projects = projects;
    this.folderTreeCache.clear();

    // Outlines for modules that no longer exist go. The rest stay as shown until their refresh
    // lands, so an unfolded list is replaced, never blanked.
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

    // The first visible project opens itself so modules are visible without a click.
    // When PERSONAL.XLSB is pinned to bottom alongside other workbooks (#514), auto-collapse it
    // on initial load so it stays out of the way until explicitly expanded.
    const personalMode = currentSettings().explorerPersonalWorkbookMode;
    const ordered = orderExplorerProjects(projects, personalMode);
    const first = ordered[0];
    if (!this.firstProjectsSeen && first) {
      this.firstProjectsSeen = true;
      if (!this.expandedProjects.has(first.name)) {
        this.expandedProjects.set(first.name, true);
      }
      if (personalMode === "pinToBottom" && ordered.some((p) => !isPersonalWorkbook(p))) {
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

    // THE ACTIVE MODULE IS ANNOUNCED BEFORE THE TREE ARRIVES at a session's start, so the follow
    // that ran then found no owner: no project took the attention, and no folder folded around
    // the module being edited - the first folder layout a developer saw had every folder open
    // (the folders suite, 2026-09-05, on a fresh launch and never on a rerun). The whole follow
    // runs again here, with the projects in hand; setExpandedModule is idempotent for a module
    // already unfolded, and honours the setting itself.
    if (this.active !== null) {
      const activeOwner = this.ownerOf(this.active, this.activeProject ?? undefined);
      if (activeOwner && names.has(problemCountKey(activeOwner.name, this.active))) {
        this.setExpandedModule(this.active, this.activeProject ?? undefined);
      }
    }

    if (this.expandedModule) {
      const owner = this.unfoldedProject();
      if (!owner || !names.has(problemCountKey(owner, this.expandedModule))) {
        this.expandedModule = null;
        this.expandedModuleProject = null;
      } else if (!this.outlineFetching.has(problemCountKey(owner, this.expandedModule))) {
        void this.fetchOutline(this.expandedModule, owner);
      }
    }

    this.render();
  }

  /** The project a module belongs to: the one named, or the first that holds the name. */
  private ownerOf(name: string, project?: string): ExplorerProject | undefined {
    const lower = name.toLowerCase();
    return project
      ? this.projects.find((one) => one.name.toLowerCase() === project.toLowerCase())
      : this.projects.find((one) =>
          one.components.some((component) => component.name.toLowerCase() === lower),
        );
  }

  /** The last projects payload applied, so an identical republish is a no-op. */
  private projectsKey = "";

  /** Cached folder trees per project, invalidated whenever projects or explorerSort change. */
  private folderTreeCache = new Map<string, FolderNode<ExplorerComponent>>();
  private folderTreeCacheSort: ExplorerSort = currentSettings().explorerSort;

  setActive(name: string | null, project?: string): void {
    // The tree follows the module being edited - but only when it genuinely changed. The host
    // republishes the module list on all sorts of occasions with the same active module;
    // following every push would fold what was just unfolded by hand, and even redrawing on
    // every push wipes and rebuilds a large unfolded list, which reads as flicker.
    // BOTH halves, or switching between two projects' ThisWorkbook is "no change" and the
    // tree never follows the tab.
    if (name === this.active && (project ?? null) === this.activeProject) {
      return;
    }

    this.active = name;
    this.activeProject = project ?? null;

    /*
     * THE SELECTION COMES WITH IT, or a closed module keeps its highlight forever.
     *
     * `selected` was set by a click and never by anything else, so it outlived whatever it
     * pointed at. Close the tab of the module you last clicked and its row keeps the grey while
     * a different row goes blue: a highlight on something that is not open, not active, and not
     * being looked at (reported 2026-08-08).
     *
     * Moving it here is not a workaround for that, it is what the two states already mean. A
     * click in this tree SELECTS AND OPENS in one gesture, so they are the same thing every time
     * a developer makes them happen; they diverge only on a right-click, which selects without
     * opening, and the next activation is entitled to take the selection back.
     *
     * The properties panel follows the selection, so this also means it describes the module on
     * screen rather than the last one clicked, which is what every editor does.
     */
    this.selected = name;
    this.selectedProject = project ?? null;
    if (name) {
      this.setExpandedModule(name, project);
    }

    this.render();
  }

  /**
   * Puts the selection back on the module that is actually open.
   *
   * A right-click marks the row the menu is about, which it must: a menu with no visible target
   * is a menu about nothing. But the mark is part of the GESTURE, and the gesture ends when the
   * menu does - left alone it becomes a grey row pointing at a module nobody is looking at, which
   * is the same defect as a selection outliving its tab (2026-08-08).
   *
   * Restored to the active module rather than cleared to nothing, because the selection is what
   * the properties panel describes: clearing it would leave the panel with no subject, and the
   * module on screen is the honest answer to "what am I looking at".
   */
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

  /** Problem counts by component, so a defect is visible without opening the module. */
  setProblemCounts(counts: Map<string, number>): void {
    // Identical counts arrive constantly and must change nothing: neither a redraw of a large
    // unfolded list, nor a re-parse of its module.
    const same =
      counts.size === this.problemCounts.size &&
      [...counts].every(([name, count]) => this.problemCounts.get(name) === count);
    if (same) {
      return;
    }

    this.handlers.trace?.(`tree: counts push changed, ${countsDelta(this.problemCounts, counts)}`);
    this.problemCounts = counts;

    // Analysis just described the project again; an unfolded procedure list follows it, so a
    // procedure renamed or added while typing appears without any clicking.
    if (this.expandedModule) {
      void this.fetchOutline(this.expandedModule, this.unfoldedProject());
    }

    this.render();
  }

  /**
   * The accordion: this module's procedures unfold and every other module folds. Its project
   * opens; other projects close only when the attention genuinely moved between projects, so
   * a project collapsed by hand stays collapsed while work continues inside another.
   */
  private setExpandedModule(name: string, project?: string): void {
    // Following is what the setting governs. A module CLICKED in the tree still unfolds - that
    // goes through toggleModule - so switching this off makes the tree passive, not inert.
    if (!currentSettings().treeFollowsEditor && !this.unfoldingByHand) {
      return;
    }

    const owner = this.ownerOf(name, project);

    const ownerName = owner?.name ?? null;
    const sameExpanded =
      this.expandedModule !== null &&
      this.expandedModule.toLowerCase() === name.toLowerCase() &&
      (this.expandedModuleProject ?? "").toLowerCase() === (ownerName ?? "").toLowerCase();
    if (!sameExpanded) {
      this.expandedModule = name;
      this.expandedModuleProject = ownerName;
      void this.fetchOutline(name, ownerName);
    }

    if (owner) {
      this.followFolders(owner, name);
    }

    if (owner) {
      if (this.attentionProject !== owner.name) {
        if (this.attentionProject !== null) {
          for (const project of this.projects) {
            this.expandedProjects.set(project.name, project.name === owner.name);
          }
        }
        this.attentionProject = owner.name;
      }
      this.expandedProjects.set(owner.name, true);
    }
  }

  /**
   * THE FOLDERS FOLLOW THE SAME RULE AS THE PROJECTS (the owner, 2026-09-05). The folders above
   * the module being edited open on the way to it, or the accordion would unfold a row the
   * developer cannot see; and when the attention moves into a DIFFERENT folder, the project's
   * other folders fold - so the tree reads as "where I am", the way the accordion does. Only
   * then: while work continues inside one folder, a folder opened by hand elsewhere stays open,
   * exactly as a project collapsed by hand stays collapsed.
   */
  private followFolders(owner: ExplorerProject, name: string): void {
    const lower = name.toLowerCase();
    const component = owner.components.find((one) => one.name.toLowerCase() === lower);
    const folder = component ? this.effectiveFolder(owner, component) : null;
    const path = ancestorPaths(folder);
    const attention = this.folderStateKey(owner.name, path[path.length - 1] ?? "");
    if (this.attentionFolder !== attention) {
      this.attentionFolder = attention;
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

  /**
   * Folds the tree all the way back: every module's procedures, and every project.
   *
   * Called when the last tab closes. The unfolded module is the accordion's memory of what was
   * being worked on, and once nothing is open there is no such thing, so procedures hanging open
   * under an empty editor point at work that is no longer there.
   *
   * The projects go too, UNLESS THERE IS ONLY ONE. Folding them back was a reversal of the first
   * version, which kept them on the grounds that an expanded project is a hand-made choice: with
   * nothing open at all, the tree should be back where it starts rather than half unpacked (the
   * developer, 2026-08-07). Opening anything expands its project again on the way in.
   *
   * With a single project that leaves a tree of one closed row, which is every module in the
   * project hidden behind a click that has one possible answer. Folding several projects is real
   * tidying and folding the only one is just an empty tree, so the count decides (the developer,
   * 2026-08-10). Its procedures still fold: those are the accordion's memory of what was being
   * worked on, and with nothing open there is no such thing.
   *
   * Nothing here happens when the tree has been told not to follow the editor.
   */
  collapseAll(force = false): void {
    if (!force && !currentSettings().treeFollowsEditor) {
      return;
    }

    const soleProject = this.projects.length <= 1;

    const hasOpenPq = this.expandedPqQueries.size > 0 || this.expandedPqSections.size > 0;

    const wasUnfolded =
      this.expandedModule !== null ||
      hasOpenPq ||
      (!soleProject && [...this.expandedProjects.values()].some((open) => open)) ||
      this.projects.some((project) =>
        allFolders(this.folderTreeOf(project)).some((folder) =>
          this.isFolderExpanded(project.name, folder.path),
        ),
      );

    if (!wasUnfolded) {
      return;
    }

    this.expandedModule = null;
    this.expandedModuleProject = null;
    this.expandedPqQueries.clear();
    this.expandedPqSections.clear();
    if (this.pqStore?.isSupported()) {
      for (const project of this.projects) {
        const wb = this.pqStore.findWorkbook(project.name);
        for (const g of wb?.groups ?? []) {
          this.collapsedPqGroups.add(`${project.name.toLowerCase()}\0${g.id}`);
        }
      }
    }

    // The folders fold with everything else, whatever the project count: folded folders still
    // show the shape of the project, where a folded sole project shows nothing at all. The
    // attention goes with them, so the next activation opens its path rather than reading "the
    // attention has not moved" over a tree it just folded.
    for (const project of this.projects) {
      for (const folder of allFolders(this.folderTreeOf(project))) {
        this.collapsedFolders.add(this.folderStateKey(project.name, folder.path));
      }
    }
    this.attentionFolder = null;

    if (!soleProject) {
      this.expandedProjects.clear();

      // Forgotten with them, or the next activation would count as "the attention has not moved"
      // and leave the project it lands in closed. Kept when the sole project stays open, since
      // there is no closed project for it to strand.
      this.attentionProject = null;
    }

    this.render();
  }

  /**
   * The tree as data, for the xlide api's `ui` route.
   *
   * Reported from the fields the render reads rather than from the rendered rows, so a probe
   * asks what the tree BELIEVES. Scraping `.tree-item` was how this was measured before, and it
   * cannot see the difference between "collapsed" and "rendered wrong".
   */
  treeState(): ExplorerSnapshot {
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
          problems: this.problemCounts.get(problemCountKey(project.name, component.name)) ?? 0,
          unfolded: this.isUnfolded(component.name, project.name),
          procedures: (this.outlines.get(problemCountKey(project.name, component.name)) ?? []).map(
            (one) => ({ ...one }),
          ),
        })),
      })),
      ...(this.pqStore
        ? {
            powerQuery: {
              supported: this.pqStore.isSupported(),
              activeQuery: this.activePqQuery ? { ...this.activePqQuery } : null,
              currentStep: this.currentPqStep ? { ...this.currentPqStep } : null,
              workbooks: this.pqStore.getSnapshot().workbooks.map((wb) => ({
                project: wb.display,
                queries: wb.queries.length,
                expanded: this.expandedPqSections.has(wb.display.toLowerCase()),
                dirty: wb.queries.filter((q) => this.pqStore!.isDirty(wb.display, q.name)).length,
                problems: wb.queries.reduce(
                  (sum, q) => sum + this.pqStore!.getDiagnostics(wb.display, q.name).length,
                  0,
                ),
              })),
            },
          }
        : {}),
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

  /**
   * Where the caret is, so the tree can mark the procedure it is in.
   *
   * The NAME is decided by the page's own scan of the text, the same one the status bar shows;
   * the line only picks between rows of one name, which is what a property's Get and Let are.
   * Null clears the mark - the caret left every procedure, or the editor is empty.
   */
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

  /**
   * Moves the caret's mark from one drawn row to another, and says whether the rows on screen
   * could carry it.
   *
   * THE MARK IS TWO ATTRIBUTES ON ONE ROW, and redrawing the tree to move it rebuilt every row
   * there is. In a module of 7,200 procedures that was 130 to 175 ms inside every caret move
   * that crossed into another procedure, on the thread the typing is on. Nothing else about the
   * tree changes with the caret, so the old row gives the mark up and the new one takes it.
   *
   * False when the module's rows are drawn and none of them is the one, which the render that
   * follows settles the way it always did.
   */
  private moveMark(
    next: { module: string; project: string | null; name: string; line: number } | null,
  ): boolean {
    const line = next === null ? null : this.markedRow(next);
    let target: HTMLElement | null = null;
    if (next !== null && line !== null) {
      for (const row of this.root.querySelectorAll<HTMLElement>(
        `.tree-proc[data-proc-line="${line}"]`,
      )) {
        if (
          row.dataset.procModule === next.module &&
          (next.project === null || row.dataset.procProject === next.project)
        ) {
          target = row;
          break;
        }
      }

      // The module's rows are on screen and this one is not among them: not ours to guess at.
      // Check that rows for this exact (project, module) are actually rendered in the DOM so a
      // collapsed ancestor or a same-named module in another project does not trigger a full tree
      // rebuild on every caret move.
      if (target === null && this.expandedModule === next.module) {
        const selector =
          next.project !== null
            ? `.tree-proc[data-proc-module="${CSS.escape(next.module)}"][data-proc-project="${CSS.escape(next.project)}"]`
            : `.tree-proc[data-proc-module="${CSS.escape(next.module)}"]`;
        if (this.root.querySelector(selector) !== null) {
          return false;
        }
      }
    }

    for (const row of this.root.querySelectorAll<HTMLElement>(".tree-proc.current")) {
      if (row !== target) {
        row.classList.remove("current");
        row.removeAttribute("aria-current");
      }
    }

    if (target !== null) {
      target.classList.add("current");
      // The mark is a colour, and a colour alone says nothing to a reader without one.
      target.setAttribute("aria-current", "location");
      if (currentSettings().treeFollowsEditor && !this.root.matches(":hover")) {
        scrollRowWithLookahead(this.root, target, null, 2);
      }
    }
    return true;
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
    // The last row at or above the caret, or the first of the name when the caret is above them
    // all (the leading comments of the first leg).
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

  /** The folder path a component belongs to in Folders view: its '@Folder annotation when the
   * project uses annotations, or its component-kind folder otherwise. */
  private effectiveFolder(project: ExplorerProject, component: ExplorerComponent): string | null {
    return this.hasExplicitFolders(project)
      ? (component.folder ?? null)
      : kindFolderName(component.kind);
  }

  /** The project's modules arranged into folders, respecting the active sort order. Projects with
   * '@Folder annotations use those paths; projects without any annotations group by component kind. */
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
            a.name.localeCompare(b.name, undefined, { sensitivity: "base" }),
        );
      }
    }

    this.folderTreeCache.set(project.name, tree);
    return tree;
  }

  private paintViewTabs(): void {
    const view = currentSettings().explorerView;
    this.drawnView = view;
    for (const tab of this.views?.querySelectorAll<HTMLElement>("[data-view]") ?? []) {
      const selected = tab.dataset.view === view;
      tab.classList.toggle("selected", selected);
      tab.setAttribute("aria-selected", String(selected));
      tab.tabIndex = selected ? 0 : -1;
    }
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

  /**
   * Which project the unfolded module belongs to, resolved rather than trusted.
   *
   * `expandedModuleProject` is null whenever the owner could not be worked out when the module
   * was unfolded - the projects had not arrived yet, or the caller had no project to give. The
   * render and the snapshot both used to read that null as "every project", so with two
   * projects holding a `Helpers` the accordion unfolded BOTH of them, which is not an accordion.
   * Found by a randomised walk on 2026-08-07; the fourth defect in this codebase of the form "a
   * name is not an identity across projects".
   *
   * A null now means "the first project that has one", so exactly one row can ever be unfolded.
   */
  private unfoldedProject(): string | null {
    if (this.expandedModule === null) {
      return null;
    }

    if (this.expandedModuleProject !== null) {
      return this.expandedModuleProject;
    }

    const name = this.expandedModule;
    return (
      this.projects.find((project) =>
        project.components.some((component) => component.name.toLowerCase() === name.toLowerCase()),
      )?.name ?? null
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

  /** True while a click is being served, so setExpandedModule knows this was asked for. */
  private unfoldingByHand = false;

  private toggleModule(name: string, project?: string): void {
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
        this.setExpandedModule(name, project);
      } finally {
        this.unfoldingByHand = false;
      }
    }
    this.render();
  }

  /** Modules with an outline request in flight (keyed by project + module), so pushes queue one trailing refresh at most. */
  private readonly outlineFetching = new Set<string>();
  private readonly outlineRefetch = new Set<string>();

  private async fetchOutline(module: string, project?: string | null): Promise<void> {
    const asked = project !== undefined ? project : this.expandedModuleProject;
    const owner = asked ?? this.unfoldedProject();
    const fetchKey = problemCountKey(owner, module);

    // One request per (project, module) at a time. The pushes that trigger refreshes arrive faster than a
    // busy host answers, and concurrent requests came home out of order: a late empty answer
    // landing after a full one is exactly how an unfolded list vanished mid-show.
    if (this.outlineFetching.has(fetchKey)) {
      this.outlineRefetch.add(fetchKey);
      return;
    }

    this.outlineFetching.add(fetchKey);
    try {
      // Asked of one project and filed under it: two workbooks can each hold a module of this
      // name, and an answer filed by the name alone listed one's procedures under the other.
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
    // No answer is not an answer: a timeout or a host failure says nothing about the module,
    // and what is already unfolded stays. Only a real answer may replace it - including a real
    // empty one, which is a module whose procedures were genuinely deleted.
    if (
      procedures === null ||
      this.expandedModule === null ||
      this.expandedModule.toLowerCase() !== module.toLowerCase()
    ) {
      return;
    }

    // An unchanged list redraws nothing: refreshes arrive with every analysis pass, and most
    // of them confirm what is already on screen.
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
    // Do not replace the tree rows mid-click: detaching the pointerdown target before pointerup
    // cancels the browser's click event (e.g. a window-focus refresh racing with clicking a PQ row).
    if (this.pointerPressed && !force) {
      this.renderDeferred = true;
      return;
    }
    this.renderDeferred = false;

    // Rebuilding the rows resets the scroll and drops keyboard focus; capture both first.
    const scrollTop = this.root.scrollTop;
    const focused =
      document.activeElement instanceof HTMLElement && this.root.contains(document.activeElement)
        ? document.activeElement.closest<HTMLElement>('[role="treeitem"]')
        : null;
    const focusSelector = focused ? this.selectorForTreeItem(focused) : null;

    // Built off the page and put in at once: a row appended to the live tree is a row the
    // browser has to account for before the next one is made.
    this.rows = document.createDocumentFragment();

    const view = currentSettings().explorerView;
    this.drawnView = view;

    const needle = this.filterText;
    let matchedAny = false;
    const orderedProjects = orderExplorerProjects(
      this.projects,
      currentSettings().explorerPersonalWorkbookMode,
    );
    for (const project of orderedProjects) {
      if (needle.length > 0) {
        if (project.locked) {
          continue;
        }
        const matching = project.components.filter(
          (c) =>
            c.name.toLowerCase().includes(needle) ||
            (c.caption ?? "").toLowerCase().includes(needle) ||
            (c.folder ?? "").toLowerCase().includes(needle),
        );
        const pqWb = this.pqStore?.isSupported()
          ? this.pqStore.findWorkbook(project.name)
          : undefined;
        const pqGroupNames = pqWb
          ? new Map(pqWb.groups.map((g) => [g.id, g.name.toLowerCase()]))
          : null;
        const matchingPq = pqWb
          ? pqWb.queries.filter(
              (q) =>
                q.name.toLowerCase().includes(needle) ||
                q.description.toLowerCase().includes(needle) ||
                (q.groupId ? (pqGroupNames?.get(q.groupId)?.includes(needle) ?? false) : false) ||
                loadTargetLabel(q.connection).toLowerCase().includes(needle) ||
                loadTargetBadge(q.connection).toLowerCase().includes(needle),
            )
          : [];
        if (matching.length === 0 && matchingPq.length === 0) {
          continue;
        }
        matchedAny = true;
        this.rows.appendChild(this.projectRow(project, true));
        for (const component of matching.sort(moduleOrder(currentSettings().explorerSort))) {
          this.renderModule(component, project.name, 0);
        }
        if (matchingPq.length > 0) {
          this.renderPowerQuerySection(project.name, needle);
        }
        continue;
      }

      const isOpen = !project.locked && (this.expandedProjects.get(project.name) ?? false);
      this.rows.appendChild(this.projectRow(project, isOpen));

      if (!isOpen) {
        continue;
      }

      if (view === "folders") {
        this.renderFolder(
          this.folderTreeOf(project),
          project.name,
          0,
          !this.hasExplicitFolders(project),
        );
        this.renderPowerQuerySection(project.name, "");
        continue;
      }

      for (const component of [...project.components].sort(
        moduleOrder(currentSettings().explorerSort),
      )) {
        this.renderModule(component, project.name, 0);
      }
      this.renderPowerQuerySection(project.name, "");
    }

    if (needle.length > 0 && !matchedAny) {
      const empty = document.createElement("div");
      empty.className = "explorer-empty";
      empty.textContent = uiT("ui.vbide.explorer.noMatches", { query: needle });
      this.rows.appendChild(empty);
    }

    this.root.replaceChildren(this.rows);
    this.rows = document.createDocumentFragment();
    if (scrollTop !== 0) {
      this.root.scrollTop = scrollTop;
    }
    if (focusSelector) {
      this.root.querySelector<HTMLElement>(focusSelector)?.focus({ preventScroll: true });
    }
  }

  private previousAncestorTreeItem(row: HTMLElement): HTMLElement | null {
    const level = Number(row.getAttribute("aria-level") ?? "1");
    if (level <= 1) {
      return null;
    }
    const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
    const index = items.indexOf(row);
    for (let i = index - 1; i >= 0; i--) {
      const candidate = items[i];
      if (!candidate) {
        continue;
      }
      const candidateLevel = Number(candidate.getAttribute("aria-level") ?? "1");
      if (candidateLevel < level) {
        return candidate;
      }
    }
    return null;
  }

  private selectorForTreeItem(row: HTMLElement): string | null {
    if (row.dataset.component && row.dataset.inProject) {
      return `[data-in-project="${CSS.escape(row.dataset.inProject)}"][data-component="${CSS.escape(row.dataset.component)}"]`;
    }
    if (row.dataset.project) {
      return `[data-project="${CSS.escape(row.dataset.project)}"]`;
    }
    if (row.dataset.folder !== undefined && row.dataset.folderProject) {
      return `[data-folder-project="${CSS.escape(row.dataset.folderProject)}"][data-folder="${CSS.escape(row.dataset.folder)}"]`;
    }
    if (row.dataset.designerModule) {
      const projSel = row.dataset.designerProject
        ? `[data-designer-project="${CSS.escape(row.dataset.designerProject)}"]`
        : "";
      return `[data-designer-module="${CSS.escape(row.dataset.designerModule)}"]${projSel}`;
    }
    if (row.dataset.procModule && row.dataset.procLine) {
      const projSel = row.dataset.procProject
        ? `[data-proc-project="${CSS.escape(row.dataset.procProject)}"]`
        : "";
      return `[data-proc-module="${CSS.escape(row.dataset.procModule)}"][data-proc-line="${CSS.escape(row.dataset.procLine)}"]${projSel}`;
    }
    if (row.dataset.pqQuery && row.dataset.pqProject) {
      return `[data-pq-query="${CSS.escape(row.dataset.pqQuery)}"][data-pq-project="${CSS.escape(row.dataset.pqProject)}"]`;
    }
    if (row.dataset.pqStep && row.dataset.pqProject && row.dataset.pqStepLine) {
      return `[data-pq-step="${CSS.escape(row.dataset.pqStep)}"][data-pq-project="${CSS.escape(row.dataset.pqProject)}"][data-pq-step-line="${CSS.escape(row.dataset.pqStepLine)}"]`;
    }
    if (row.dataset.pqGroup && row.dataset.pqProject) {
      return `[data-pq-group="${CSS.escape(row.dataset.pqGroup)}"][data-pq-project="${CSS.escape(row.dataset.pqProject)}"]`;
    }
    if (row.dataset.pqRoot) {
      return `[data-pq-root="${CSS.escape(row.dataset.pqRoot)}"]`;
    }
    return null;
  }

  /** Where a render's rows are gathered before they go into the tree. */
  private rows: DocumentFragment = document.createDocumentFragment();

  /** A folder's contents: its folders first, then its modules, each one level deeper. */
  private renderFolder(
    node: FolderNode<ExplorerComponent>,
    project: string,
    depth: number,
    isKindFallback = false,
  ): void {
    for (const folder of node.folders) {
      const isOpen = this.isFolderExpanded(project, folder.path);
      this.rows.appendChild(this.folderRow(folder, project, depth, isOpen, isKindFallback));
      if (isOpen) {
        this.renderFolder(folder, project, depth + 1, isKindFallback);
      }
    }

    for (const component of node.modules) {
      this.renderModule(component, project, depth);
    }
  }

  /** A module's row, and the rows under it when it is the unfolded one. */
  private renderModule(component: ExplorerComponent, project: string, depth: number): void {
    this.rows.appendChild(this.item(component, project, depth));

    // The unfolded module is one (name, project) pair, so a shared name unfolds only in
    // the project whose row was opened.
    if (!this.isUnfolded(component.name, project)) {
      return;
    }

    // A FORM'S DESIGNER, ALWAYS FIRST. It is the thing a developer opens a form for, and
    // until now the only ways in were the tab's own menu and a keyboard command - neither
    // of which announces itself (the owner, 2026-08-18). Its siblings are the handlers,
    // so it sits above them: the design comes before the code that answers it, and a fixed
    // position means the row never moves as procedures are added and renamed.
    if (component.kind === ComponentKind.Form) {
      this.rows.appendChild(this.designerRow(component.name, project, depth));
    }

    // The caret's mark, on one row: the one markedRow resolves for the module the caret is in.
    const current = this.currentProcedure;
    const marked =
      current !== null &&
      current.module === component.name &&
      (current.project === null || current.project === project)
        ? this.markedRow(current)
        : null;

    for (const procedure of orderMembers(
      this.outlines.get(problemCountKey(project, component.name)) ?? [],
      currentSettings().explorerSort,
    )) {
      const isCurrent =
        marked !== null && procedure.line === marked && procedure.name === current!.name;
      this.rows.appendChild(
        this.procedureRow(component.name, procedure, project, depth, isCurrent),
      );
    }
  }

  /**
   * A folder's row: a twisty, a folder glyph, the name, and - while it is folded - how many
   * modules are inside, so a shut folder says what it hides. A treeitem that takes the keyboard
   * the way the project row does. The tooltip is the annotation that makes the folder, which is
   * what a developer types into a module to put it here.
   */
  private folderRow(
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
    row.tabIndex = 0;
    row.title = isKindFallback
      ? 'Grouped by component kind. Add \'@Folder("Name") to modules to define custom folders.'
      : `'@Folder("${folder.path}")`;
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
    label.textContent = folder.name;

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
   * A project's row: the twisty, the name, and the button that adds to it.
   *
   * NOT A BUTTON ANY MORE, and it cannot be one. The row carries its own control now, and a button
   * inside a button is not valid HTML: the browser un-nests it and which one a click lands on stops
   * being predictable. So the row is a treeitem that takes the keyboard for itself - Enter and
   * Space toggle it in the tree's own keydown, which is what the button element used to give free.
   *
   * The name is the part that gives way. A long project name truncates rather than pushing the
   * plus off the edge of a narrow pane, because a control that is only sometimes reachable is worse
   * than a name that is only sometimes complete, and the full name is on the row's tooltip.
   */
  private projectRow(project: ExplorerProject, isOpen: boolean): HTMLElement {
    const { name } = project;
    const locked = project.locked === true;
    const ignored = project.ignored === true;
    const row = document.createElement("div");
    row.className = `tree-project${locked ? " locked" : ""}${ignored ? " ignored" : ""}`;
    row.dataset.project = name;
    row.tabIndex = 0;
    row.title = locked
      ? ignored
        ? `${name} is locked and ignored. Activate to enter its password.`
        : `${name} is locked. Activate to enter its password.`
      : ignored
        ? `${name} (ignored)`
        : name;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "1");
    row.setAttribute("aria-expanded", String(isOpen));
    if (locked) {
      row.setAttribute(
        "aria-label",
        ignored
          ? `${name}, locked, ignored. Press Enter to unlock.`
          : `${name}, locked. Press Enter to unlock.`,
      );
    } else if (ignored) {
      row.setAttribute("aria-label", `${name}, ignored`);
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
    // The icon is decorative and the plus is not a word, so the name of the project has to be in
    // the label or a screen reader hears "button" beside nine identical ones.
    add.setAttribute("aria-label", `Add to ${name}`);
    add.title = `Add to ${name}`;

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

  private item(component: ExplorerComponent, project: string, depth = 0): HTMLElement {
    const meta = kindMeta(component.kind);
    const isUnfolded = this.isUnfolded(component.name, project);

    const button = document.createElement("button");
    button.type = "button";
    indent(button, depth);
    // Name AND project (case-insensitive). See activeProject.
    const compLower = component.name.toLowerCase();
    const projLower = project.toLowerCase();
    const isActive =
      this.active !== null &&
      this.activeProject !== null &&
      compLower === this.active.toLowerCase() &&
      projLower === this.activeProject.toLowerCase();
    const isSelected =
      this.selected !== null &&
      this.selectedProject !== null &&
      compLower === this.selected.toLowerCase() &&
      projLower === this.selectedProject.toLowerCase();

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
    kind.textContent = meta.type;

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

    const problems = this.problemCounts.get(problemCountKey(project, component.name)) ?? 0;
    if (problems > 0) {
      const badge = document.createElement("span");
      badge.className = "tree-badge";
      badge.textContent = String(problems);
      badge.title = `${problems} problem${problems === 1 ? "" : "s"}`;
      button.appendChild(badge);
    }

    return button;
  }

  /**
   * The designer, as a child of its form. Carries its own data attribute rather than reusing the
   * procedure's, because it is not a line in a file: clicking it opens the design FACE of the
   * form's document, where a procedure row navigates to a line of its code.
   */
  private designerRow(module: string, project: string, depth = 0): HTMLElement {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "tree-item tree-proc tree-designer";
    indent(button, depth);
    button.dataset.designerModule = module;
    button.dataset.designerProject = project;
    button.title = `Open the designer for ${module}`;
    button.setAttribute("role", "treeitem");
    button.setAttribute("aria-level", String(depth + 3));

    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-symbol-color";
    glyph.setAttribute("aria-hidden", "true");

    button.append(glyph, document.createTextNode(uiT("ui.views.explorer.designerLabel")));
    return button;
  }

  private refreshHeaderLocalization(): void {
    if (!this.views) {
      return;
    }
    const tabs = this.views.querySelector<HTMLElement>(".explorer-view-tabs");
    tabs?.setAttribute("aria-label", uiT("ui.vbide.explorer.layoutAria"));
    const treeTab = this.views.querySelector<HTMLElement>('[data-view="tree"]');
    if (treeTab) {
      treeTab.textContent = uiT("ui.vbide.explorer.tabTree");
    }
    const foldersTab = this.views.querySelector<HTMLElement>('[data-view="folders"]');
    if (foldersTab) {
      foldersTab.textContent = uiT("ui.vbide.explorer.tabFolders");
    }
    const sortLabel = this.views.querySelector<HTMLElement>(".explorer-sort-label");
    if (sortLabel) {
      sortLabel.textContent = uiT("ui.vbide.explorer.sortLabel");
    }
    if (this.sortSelect) {
      this.sortSelect.title = uiT("ui.vbide.explorer.sortTitle");
      const sortKeys: Record<string, string> = {
        code: "ui.vbide.explorer.sortCode",
        name: "ui.vbide.explorer.sortName",
        kind: "ui.vbide.explorer.sortKind",
        visibility: "ui.vbide.explorer.sortVisibility",
      };
      for (const option of this.sortSelect.options) {
        const key = sortKeys[option.value];
        if (key) {
          option.textContent = uiT(key);
        }
      }
    }
    const collapseBtn = this.views.querySelector<HTMLButtonElement>(".explorer-collapse-btn");
    if (collapseBtn) {
      collapseBtn.title = uiT("ui.vbide.explorer.collapseAll");
      collapseBtn.setAttribute("aria-label", uiT("ui.vbide.explorer.collapseAllAria"));
    }
    const filterInput = this.views.querySelector<HTMLInputElement>("#explorer-filter");
    if (filterInput) {
      filterInput.placeholder = uiT("ui.vbide.explorer.filterPlaceholder");
      filterInput.setAttribute("aria-label", uiT("ui.vbide.explorer.filterAria"));
    }
  }

  private procedureRow(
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
    button.title = `${visPrefix}${procedure.kind} ${procedure.name}${detailSuffix} (Line ${procedure.line})`;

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

  /** Attaches the Power Query workbook store and action handlers (Excel host). */
  setPowerQueryStore(store: PowerQueryStore, handlers: ExplorerPowerQueryHandlers): void {
    this.unsubPqStore?.();
    this.pqStore = store;
    this.pqHandlers = handlers;
    this.unsubPqStore = store.onChanged((reason) => {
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
      for (const k of [...this.expandedPqSections]) {
        if (!liveWbs.has(k)) this.expandedPqSections.delete(k);
      }
      for (const k of [...this.collapsedPqGroups]) {
        if (!liveGroups.has(k)) this.collapsedPqGroups.delete(k);
      }
      for (const k of [...this.expandedPqQueries]) {
        if (!liveQueries.has(k)) this.expandedPqQueries.delete(k);
      }
      this.render();
    });
    this.render();
  }

  /** Highlights the active Power Query tab row in the Explorer tree. */
  setActivePowerQuery(project: string | null, queryName: string | null): void {
    const next = project && queryName ? { project, name: queryName } : null;
    if (this.activePqQuery?.project === next?.project && this.activePqQuery?.name === next?.name) {
      return;
    }
    this.activePqQuery = next;
    if (next) {
      this.expandedPqSections.add(next.project.toLowerCase());
      // Auto-expand ancestor QueryGroups so activating a nested query reveals it in the tree.
      const found = this.pqStore?.findQuery(next.project, next.name);
      if (found?.query.groupId) {
        const groupById = new Map(found.workbook.groups.map((g) => [g.id, g]));
        const seen = new Set<string>();
        let curId: string | null = found.query.groupId;
        while (curId && !seen.has(curId)) {
          seen.add(curId);
          this.collapsedPqGroups.delete(`${next.project.toLowerCase()}\0${curId}`);
          curId = groupById.get(curId)?.parentId ?? null;
        }
      }
    } else {
      this.currentPqStep = null;
    }
    this.render();
  }

  /** Marks the active M step row under an unfolded Power Query without rebuilding the tree. */
  setPowerQueryCaret(
    project: string | null,
    queryName: string | null,
    line: number,
    stepName: string | null,
  ): void {
    const next =
      project && queryName && stepName ? { project, queryName, name: stepName, line } : null;
    const same =
      (this.currentPqStep === null && next === null) ||
      (this.currentPqStep !== null &&
        next !== null &&
        this.currentPqStep.project.toLowerCase() === next.project.toLowerCase() &&
        this.currentPqStep.queryName.toLowerCase() === next.queryName.toLowerCase() &&
        this.currentPqStep.name === next.name &&
        this.currentPqStep.line === next.line);
    this.currentPqStep = next;
    if (same) {
      return;
    }

    let target: HTMLElement | null = null;
    if (next) {
      const candidates = this.root.querySelectorAll<HTMLElement>(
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

    for (const row of this.root.querySelectorAll<HTMLElement>(".tree-proc.current")) {
      if (row !== target) {
        row.classList.remove("current");
        row.removeAttribute("aria-current");
      }
    }

    if (target) {
      target.classList.add("current");
      target.setAttribute("aria-current", "location");
      if (currentSettings().treeFollowsEditor && !this.root.matches(":hover")) {
        scrollRowWithLookahead(this.root, target, null, 2);
      }
    }
  }

  private renderPowerQuerySection(project: string, needle: string): void {
    if (!this.pqStore?.isSupported()) {
      return;
    }
    const wb = this.pqStore.findWorkbook(project);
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
        return [...list].sort((a, b) =>
          a.name.localeCompare(b.name, undefined, { sensitivity: "base" }),
        );
      }
      if (sort === "kind") {
        const rankOf = (q: PowerQueryItem): number => {
          if (q.isParameterQuery) return 0;
          const kind = this.pqStore!.getAnalysis(project, q.name).queryKind;
          if (kind === "parameter") return 0;
          if (kind === "function") return 1;
          if (kind === "value") return 2;
          return 3;
        };
        return [...list].sort(
          (a, b) =>
            rankOf(a) - rankOf(b) ||
            a.name.localeCompare(b.name, undefined, { sensitivity: "base" }),
        );
      }
      return [...list];
    };
    const queries = sortPq(filteredQueries);
    const isOpen =
      (needle.length > 0 && queries.length > 0) ||
      this.expandedPqSections.has(project.toLowerCase());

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
    this.rows.appendChild(row);

    if (!isOpen) {
      return;
    }

    if (queries.length === 0) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = uiT("ui.vbide.explorer.pqEmpty");
      this.rows.appendChild(empty);
      return;
    }

    if (needle.length > 0 || wb.groups.length === 0) {
      for (const q of queries) {
        this.renderPqQueryRow(project, q, 1);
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
        const gOpen = !this.collapsedPqGroups.has(gKey);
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
        this.rows.appendChild(gRow);

        if (gOpen) {
          walkGroup(g.id, depth + 1);
          for (const q of queriesByGroup.get(g.id) ?? []) {
            this.renderPqQueryRow(project, q, depth + 1);
          }
        }
      }
    };

    walkGroup("", 1);
    for (const q of queriesByGroup.get("") ?? []) {
      this.renderPqQueryRow(project, q, 1);
    }
  }

  private renderPqQueryRow(project: string, q: PowerQueryItem, depth: number): void {
    const store = this.pqStore!;
    const analysis = store.getAnalysis(project, q.name);
    const steps = analysis.outline;
    const expandKey = `${project.toLowerCase()}\0${q.name.toLowerCase()}`;
    const isExpanded = this.expandedPqQueries.has(expandKey);
    const isActive =
      this.activePqQuery !== null &&
      this.activePqQuery.project.toLowerCase() === project.toLowerCase() &&
      this.activePqQuery.name.toLowerCase() === q.name.toLowerCase();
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
      badge.textContent = String(issueCount);
      const parts: string[] = [];
      if (errCount > 0) parts.push(`${errCount} error${errCount === 1 ? "" : "s"}`);
      if (warnCount > 0) parts.push(`${warnCount} warning${warnCount === 1 ? "" : "s"}`);
      const infoCount = issueCount - errCount - warnCount;
      if (infoCount > 0) parts.push(`${infoCount} info`);
      badge.title = `Power Query: ${parts.join(", ")}`;
      row.appendChild(badge);
    }
    row.appendChild(loadEl);
    this.rows.appendChild(row);

    if (!isExpanded || steps.length === 0) {
      return;
    }

    for (const step of steps) {
      const sRow = document.createElement("button");
      sRow.type = "button";
      const isCurrentStep =
        this.currentPqStep !== null &&
        this.currentPqStep.project.toLowerCase() === project.toLowerCase() &&
        this.currentPqStep.queryName.toLowerCase() === q.name.toLowerCase() &&
        this.currentPqStep.name === step.name &&
        this.currentPqStep.line === step.line;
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
      this.rows.appendChild(sRow);
    }
  }
}

/** The flat tree's default order: documents, forms, modules, classes, and by name within a kind. */
/** Whether an Explorer project entry represents Excel's PERSONAL.XLSB macro workbook (#470). */
export function isPersonalWorkbook(project: Pick<ExplorerProject, "name">): boolean {
  const leaf = project.name.trim().replace(/^.*[/\\]/, "");
  return leaf.toLowerCase() === "personal.xlsb";
}

/**
 * Returns projects in display order according to the PERSONAL.XLSB mode (#470, #514):
 * - `"hidden"`: removes PERSONAL.XLSB completely from the list.
 * - `"pinToBottom"` (or legacy `true`): stably pins PERSONAL.XLSB to the bottom.
 * - `"noChange"` (or legacy `false`): preserves original order.
 */
export function orderExplorerProjects<T extends Pick<ExplorerProject, "name">>(
  projects: readonly T[],
  mode: PersonalWorkbookMode | boolean,
): T[] {
  if (mode === "hidden") {
    return projects.filter((project) => !isPersonalWorkbook(project));
  }
  const pinToBottom = mode === true || mode === "pinToBottom";
  if (!pinToBottom || projects.length <= 1) {
    return [...projects];
  }
  const regular: T[] = [];
  const personal: T[] = [];
  for (const project of projects) {
    if (isPersonalWorkbook(project)) {
      personal.push(project);
    } else {
      regular.push(project);
    }
  }
  return personal.length === 0 ? [...projects] : [...regular, ...personal];
}

export function componentOrder(a: ExplorerComponent, b: ExplorerComponent): number {
  const left = kindMeta(a.kind);
  const right = kindMeta(b.kind);
  if (left.order !== right.order) {
    return left.order - right.order;
  }
  return a.name.localeCompare(b.name, undefined, { sensitivity: "base" });
}

/** Module comparator for the active explorer sort setting. */
export function moduleOrder(
  sort: ExplorerSort,
): (a: ExplorerComponent, b: ExplorerComponent) => number {
  if (sort === "name") {
    return (a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" });
  }
  return componentOrder;
}

/** Default folder name for a component kind when a project has no '@Folder annotations. */
export function kindFolderName(kind: number): string {
  switch (kind) {
    case ComponentKind.Document:
      return "Documents";
    case ComponentKind.Form:
      return "Forms";
    case ComponentKind.ActiveXDesigner:
      return "Designers";
    case ComponentKind.ClassModule:
      return "Class Modules";
    default:
      return "Modules";
  }
}

const KIND_FOLDER_RANK: Record<string, number> = {
  Documents: 0,
  Forms: 1,
  Designers: 2,
  Modules: 3,
  "Class Modules": 4,
};

function kindFolderOrder(name: string): number {
  return KIND_FOLDER_RANK[name] ?? 99;
}

/** How many modules a folder holds, its subfolders included. */
function countModules(folder: FolderNode<ExplorerComponent>): number {
  return (
    folder.modules.length + folder.folders.reduce((sum, child) => sum + countModules(child), 0)
  );
}

/**
 * One level of indent per folder, as a variable the stylesheet reads. Only set past the root, so
 * the flat tree's rows carry exactly the attributes they always did.
 */
function indent(row: HTMLElement, depth: number): void {
  if (depth > 0) {
    row.style.setProperty("--tree-depth", String(depth));
  }
}

/**
 * The key a problem count is filed under: the project and the module, lowercased, because a
 * count belongs to one project's module and a shared name must not pool them. The shell files
 * counts by this and the tree looks them up by it.
 */
export function problemCountKey(project: string | null | undefined, name: string): string {
  return `${(project ?? "").toLowerCase()}\0${name.toLowerCase()}`;
}

/** Where two serialized payloads part ways, with enough of each side to name the field. */
function diffExcerpt(before: string, after: string): string {
  let at = 0;
  const limit = Math.min(before.length, after.length);
  while (at < limit && before[at] === after[at]) {
    at += 1;
  }

  const window = (text: string): string =>
    text.slice(Math.max(0, at - 24), at + 48).replaceAll('"', "'");
  return (
    `${before.length} -> ${after.length} chars, first diff at ${at}:` +
    ` was "${window(before)}" now "${window(after)}"`
  );
}

/** The entries that differ between two count maps, capped so the log line stays a line. */
function countsDelta(before: Map<string, number>, after: Map<string, number>): string {
  const names = new Set([...before.keys(), ...after.keys()]);
  const changes: string[] = [];
  for (const name of names) {
    const was = before.get(name);
    const now = after.get(name);
    if (was !== now) {
      changes.push(`${name} ${was ?? "-"} -> ${now ?? "-"}`);
    }
  }

  const shown = changes.slice(0, 4).join(", ");
  return changes.length > 4 ? `${shown}, +${changes.length - 4} more` : shown;
}
