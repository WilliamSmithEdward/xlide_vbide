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

import { currentSettings, onSettingsApplied, type EditorSettings } from "./settings.js";
import { allFolders, ancestorPaths, buildFolderTree, folderKey, folderSegments, type FolderNode } from "./foldertree.js";
import { memberGlyphElement, pqQueryGlyphClass, scrollRowWithLookahead } from "./membericons.js";
import { orderMembers } from "./memberorder.js";
import { loadTargetBadge, loadTargetLabel, type PowerQueryGroup, type PowerQueryItem, type PowerQueryStore } from "./powerquery/pqStore.js";
import type { DefinedName, NameStore } from "./names/nameStore.js";
import type { PythonCell, PythonStore } from "./python/pythonStore.js";
import type { RibbonStore } from "./ribbon/ribbonStore.js";
import type { ExplorerRibbonHandlers } from "./ribbon/ribbonEditor.js";
import type { DaxStore } from "./dax/daxStore.js";
import type { ExplorerDaxHandlers } from "./dax/daxEditor.js";
import type { MdxStore } from "./mdx/mdxStore.js";
import type { ExplorerMdxHandlers } from "./mdx/mdxEditor.js";
import { isPythonBusy, isPythonError } from "./python/pythonShown.js";
import type { OfficeScript, ScriptLocation, ScriptStore } from "./scripts/scriptStore.js";
import type { ExplorerScriptHandlers } from "./scripts/officeScripts.js";
import type { LibraryItem, LibraryStore } from "./library/libraryStore.js";
import type { ExplorerLibraryHandlers } from "./library/codeLibrary.js";

export interface ExplorerNameHandlers {
  openName(project: string, fullName: string): void;
  newName(project: string): void;
  nameContext(project: string, fullName: string, x: number, y: number): void;
  sectionContext(project: string, x: number, y: number): void;
}

/** How a library row names its kind; kept here so the Explorer imports nothing at run time from the library. */
function libraryKindText(kind: string): string {
  switch (kind) {
    case "vba": return "VBA";
    case "name": return "Name";
    case "pq": return "Power Query";
    case "python": return "Python";
    case "script": return "Office Script";
    default: return kind;
  }
}

export interface ExplorerPythonHandlers {
  openCell(project: string, fullName: string): void;
  newCell(project: string): void;
  cellContext(project: string, fullName: string, x: number, y: number): void;
  sectionContext(project: string, x: number, y: number): void;
}

/** The glyph a defined name wears, by what its definition holds. */
const NAME_GLYPHS: Record<DefinedName["kind"], { icon: string; label: string }> = {
  lambda: { icon: "codicon-symbol-method", label: "LAMBDA function" },
  range: { icon: "codicon-symbol-field", label: "Range" },
  constant: { icon: "codicon-symbol-constant", label: "Constant" },
  formula: { icon: "codicon-symbol-variable", label: "Formula" },
  broken: { icon: "codicon-warning", label: "Broken reference (#REF!)" },
};

/** A picture's size, as a person reads it. */
function formatBytes(bytes: number): string {
  return bytes < 1024 ? `${bytes} B` : bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(1)} KB` : `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

/** 1st, 2nd, 3rd, 4th... for where a Python cell runs. */
function ordinal(n: number): string {
  const tens = n % 100;
  const suffix = tens >= 11 && tens <= 13 ? "th" : (["th", "st", "nd", "rd"][n % 10] ?? "th");
  return `${n}${suffix}`;
}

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
  dragRow(payload: { module: string; project?: string; line?: number; member?: string; face?: string }, start: PointerEvent, became: () => void): void;
  /**
   * The developer pressed the other layout's tab. The layout is a SETTING, so this asks the host
   * to change it the way the dialog does; the tree redraws when the echo lands, and not before.
   */
  changeView(view: ExplorerView): void;
  /** The developer picked another member order in the header: a settings change, echoed back. */
  changeSort(sort: ExplorerSort): void;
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
  private unsubNameStore: (() => void) | null = null;
  private pythonStore: PythonStore | null = null;
  private pythonHandlers: ExplorerPythonHandlers | null = null;
  private unsubPythonStore: (() => void) | null = null;
  /** Workbooks whose Python folder is open. Shut until opened, as the Names folder is. */
  private readonly expandedPythonSections = new Set<string>();
  private activePython: { project: string; fullName: string } | null = null;
  private ribbonStore: RibbonStore | null = null;
  private ribbonHandlers: ExplorerRibbonHandlers | null = null;
  private unsubRibbonStore: (() => void) | null = null;
  /** Workbooks whose Ribbon folder is open. Shut until opened, as the Python folder is. */
  private readonly expandedRibbonSections = new Set<string>();
  private activeRibbon: { project: string; part: string } | null = null;
  private daxStore: DaxStore | null = null;
  private daxHandlers: ExplorerDaxHandlers | null = null;
  private unsubDaxStore: (() => void) | null = null;
  /** Workbooks whose Data Model folder is open, and the tables open in them (project\0table). */
  private readonly expandedDaxSections = new Set<string>();
  private readonly expandedDaxTables = new Set<string>();
  private activeDax: { project: string; item: string } | null = null;
  private mdxStore: MdxStore | null = null;
  private mdxHandlers: ExplorerMdxHandlers | null = null;
  private unsubMdxStore: (() => void) | null = null;
  private readonly expandedMdxSections = new Set<string>();
  /** PivotTables shut by hand: they are open by default, having few sets each. */
  private readonly collapsedMdxPivots = new Set<string>();
  private activeMdx: { project: string; item: string } | null = null;
  private scriptStore: ScriptStore | null = null;
  private scriptHandlers: ExplorerScriptHandlers | null = null;
  private unsubScriptStore: (() => void) | null = null;
  /** Whether the Office Scripts root is open. Shut until opened. */
  private scriptsExpanded = false;
  /** Office Scripts folders folded shut, by path; a folder is open until it is folded. */
  private readonly collapsedScriptLocations = new Set<string>();
  private activeScript: string | null = null;
  private libraryStore: LibraryStore | null = null;
  private libraryHandlers: ExplorerLibraryHandlers | null = null;
  private unsubLibraryStore: (() => void) | null = null;
  /** Whether the Library root is open. Shut until opened. */
  private libraryExpanded = false;
  private activeLibrary: string | null = null;
  private nameStore: NameStore | null = null;
  private nameHandlers: ExplorerNameHandlers | null = null;
  /** Workbooks whose Names folder is open: shut by default, since a workbook may hold hundreds. */
  private readonly expandedNameSections = new Set<string>();
  private activeName: { project: string; fullName: string } | null = null;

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
  private currentProcedure: { module: string; project: string | null; name: string; line: number } | null = null;

  /** The tab strip above the tree, when the shell gave it one. */
  private readonly views: HTMLElement | null;

  /** Power Query workbook store & handlers (active when host is Excel). */
  private pqStore: PowerQueryStore | null = null;
  private pqHandlers: ExplorerPowerQueryHandlers | null = null;
  private readonly collapsedPqSections = new Set<string>();
  private readonly collapsedPqGroups = new Set<string>();
  private readonly expandedPqQueries = new Set<string>();
  private activePqQuery: { project: string; name: string } | null = null;
  private currentPqStep: { project: string; queryName: string; name: string; line: number } | null = null;

  /** The layout last drawn, so a settings echo that changed something else redraws nothing. */
  private drawnView: ExplorerView = currentSettings().explorerView;

  /** The member order last drawn, for the same reason. */
  private drawnSort: ExplorerSort = currentSettings().explorerSort;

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
    text.textContent = "Sort";
    const select = document.createElement("select");
    select.id = "explorer-sort";
    select.title = "Sort modules and members";
    for (const [value, title] of [
      ["code", "As in code"],
      ["name", "By name"],
      ["kind", "By kind"],
      ["visibility", "By visibility"],
    ] as const) {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = title;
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
      tabs.setAttribute("aria-label", "Explorer layout");

      const collapseBtn = document.createElement("button");
      collapseBtn.type = "button";
      collapseBtn.className = "explorer-collapse-btn";
      collapseBtn.title = "Collapse All";
      collapseBtn.setAttribute("aria-label", "Collapse all folders and modules");
      collapseBtn.innerHTML = '<span class="codicon codicon-collapse-all" aria-hidden="true"></span>';
      collapseBtn.addEventListener("click", () => this.collapseAll(true));

      topRow.append(tabs, this.sortControl(), collapseBtn);

      const filterInput = document.createElement("input");
      filterInput.id = "explorer-filter";
      filterInput.type = "search";
      filterInput.placeholder = "Filter modules...";
      filterInput.setAttribute("aria-label", "Filter modules in explorer");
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
      for (const [view, title] of [["tree", "Tree"], ["folders", "Folders"]] as const) {
        const tab = document.createElement("button");
        tab.type = "button";
        tab.className = "explorer-view";
        tab.dataset.view = view;
        tab.textContent = title;
        tab.setAttribute("role", "tab");
        tab.addEventListener("click", () => {
          if (currentSettings().explorerView !== view) {
            this.handlers.changeView(view);
          }
        });
        tabs.appendChild(tab);
      }
      tabs.addEventListener("keydown", (event) => {
        if (event.key !== "ArrowLeft" && event.key !== "ArrowRight" && event.key !== "Home" && event.key !== "End") {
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
        const nextIdx = event.key === "Home"
          ? 0
          : event.key === "End"
            ? buttons.length - 1
            : (currentIdx + (event.key === "ArrowRight" ? 1 : -1) + buttons.length) % buttons.length;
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
      if (settings.explorerView !== this.drawnView || settings.explorerSort !== this.drawnSort) {
        this.drawnSort = settings.explorerSort;
        if (this.sortSelect) {
          this.sortSelect.value = settings.explorerSort;
        }
        this.paintViewTabs();
        this.render();
      }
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
        event.target === this.root
        || event.offsetX > this.root.clientWidth
        || event.offsetY > this.root.clientHeight;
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
      if (target.closest("[data-toggle], [data-add-project], [data-pq-root], [data-pq-group], [data-pq-toggle], [data-pq-modal], [data-pq-add], [data-name-root], [data-name-add], [data-name-full], [data-py-root], [data-py-add], [data-py-cell], [data-os-root], [data-os-add], [data-os-script], [data-lib-root], [data-lib-item]")) {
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
          () => { this.dragConsumedClick = true; },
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
          () => { this.dragConsumedClick = true; },
        );
        return;
      }

      const procedure = this.procedureAt(event);
      // The ghost chip wears the member's name as the row spells it; the row is in hand.
      const spelled = (target.closest("[data-proc-module]")?.textContent ?? "").trim();
      const component = procedure ? null : this.componentAt(event);
      const project = this.projectOf(event);
      const payload = procedure
        ? { ...procedure, ...(spelled ? { member: spelled } : {}) }
        : component
          ? { module: component, ...(project ? { project } : {}) }
          : null;

      if (payload) {
        // The click this press will produce, if the press becomes a drag, is swallowed below.
        // The flag is RESET by the next pointerdown (above), not by a timer, so a drag that
        // ends outside the tree cannot leave it armed for the next click.
        this.handlers.dragRow(payload, event, () => {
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
        this.handlers.projectAdd(add.dataset.addProject, Math.round(box.left), Math.round(box.bottom));
        return;
      }

      // The code library: an item, the root.
      const libRow = (event.target as HTMLElement).closest("[data-lib-item]") as HTMLElement | null;
      if (libRow?.dataset.libItem) {
        this.activeLibrary = libRow.dataset.libItem;
        this.render();
        this.libraryHandlers?.openItem(libRow.dataset.libItem);
        return;
      }
      if ((event.target as HTMLElement).closest("[data-lib-root]")) {
        this.libraryExpanded = !this.libraryExpanded;
        this.render();
        return;
      }

      // Office Scripts: the add button, a script, the root.
      const osAdd = (event.target as HTMLElement).closest("[data-os-add]") as HTMLElement | null;
      if (osAdd) {
        this.scriptHandlers?.newScript();
        return;
      }
      const osRow = (event.target as HTMLElement).closest("[data-os-script]") as HTMLElement | null;
      if (osRow?.dataset.osScript) {
        this.activeScript = osRow.dataset.osScript;
        this.render();
        this.scriptHandlers?.openScript(osRow.dataset.osScript);
        return;
      }
      const osLocation = (event.target as HTMLElement).closest("[data-os-location]") as HTMLElement | null;
      if (osLocation?.dataset.osLocation) {
        this.toggleScriptLocation(osLocation.dataset.osLocation);
        return;
      }
      if ((event.target as HTMLElement).closest("[data-os-root]")) {
        this.scriptsExpanded = !this.scriptsExpanded;
        this.render();
        return;
      }

      // The Data Model: the new-query button, a measure or query, a table, the folder.
      const daxAdd = (event.target as HTMLElement).closest("[data-dax-add]") as HTMLElement | null;
      if (daxAdd?.dataset.daxAdd) {
        this.daxHandlers?.newQuery(daxAdd.dataset.daxAdd);
        return;
      }
      const daxItem = (event.target as HTMLElement).closest("[data-dax-item]") as HTMLElement | null;
      if (daxItem?.dataset.daxItem && daxItem.dataset.daxProject) {
        this.activeDax = { project: daxItem.dataset.daxProject, item: daxItem.dataset.daxItem };
        this.render();
        this.daxHandlers?.openItem(daxItem.dataset.daxProject, daxItem.dataset.daxItem);
        return;
      }
      if ((event.target as HTMLElement).closest("[data-dax-column]")) {
        return;
      }
      const daxTable = (event.target as HTMLElement).closest("[data-dax-table]") as HTMLElement | null;
      if (daxTable?.dataset.daxTable && daxTable.dataset.daxProject) {
        this.toggleDaxTable(daxTable.dataset.daxProject, daxTable.dataset.daxTable);
        return;
      }
      const daxRoot = (event.target as HTMLElement).closest("[data-dax-root]") as HTMLElement | null;
      if (daxRoot?.dataset.daxRoot) {
        const key = daxRoot.dataset.daxRoot.toLowerCase();
        if (this.expandedDaxSections.has(key)) this.expandedDaxSections.delete(key);
        else this.expandedDaxSections.add(key);
        this.render();
        return;
      }

      // MDX: the new-query button, a set or query, a PivotTable, the folder.
      const mdxAdd = (event.target as HTMLElement).closest("[data-mdx-add]") as HTMLElement | null;
      if (mdxAdd?.dataset.mdxAdd) {
        this.mdxHandlers?.newQuery(mdxAdd.dataset.mdxAdd);
        return;
      }
      const mdxItem = (event.target as HTMLElement).closest("[data-mdx-item]") as HTMLElement | null;
      if (mdxItem?.dataset.mdxItem && mdxItem.dataset.mdxProject) {
        this.activeMdx = { project: mdxItem.dataset.mdxProject, item: mdxItem.dataset.mdxItem };
        this.render();
        this.mdxHandlers?.openItem(mdxItem.dataset.mdxProject, mdxItem.dataset.mdxItem);
        return;
      }
      const mdxPivot = (event.target as HTMLElement).closest("[data-mdx-pivot]") as HTMLElement | null;
      if (mdxPivot?.dataset.mdxPivot && mdxPivot.dataset.mdxProject) {
        this.toggleMdxRow(mdxPivot);
        return;
      }
      const mdxRoot = (event.target as HTMLElement).closest("[data-mdx-root]") as HTMLElement | null;
      if (mdxRoot?.dataset.mdxRoot) {
        this.toggleMdxRow(mdxRoot);
        return;
      }

      // Ribbon XML: the add button, a picture, a part, the folder.
      const rbxAdd = (event.target as HTMLElement).closest("[data-rbx-add]") as HTMLElement | null;
      if (rbxAdd?.dataset.rbxAdd) {
        const box = rbxAdd.getBoundingClientRect();
        this.ribbonHandlers?.addPart(rbxAdd.dataset.rbxAdd, box.left, box.bottom);
        return;
      }
      const rbxImage = (event.target as HTMLElement).closest("[data-rbx-image]") as HTMLElement | null;
      if (rbxImage?.dataset.rbxImage && rbxImage.dataset.rbxProject && rbxImage.dataset.rbxPart) {
        this.ribbonHandlers?.imageContext(rbxImage.dataset.rbxProject, rbxImage.dataset.rbxPart, rbxImage.dataset.rbxImage, event.clientX, event.clientY);
        return;
      }
      const rbxRow = (event.target as HTMLElement).closest("[data-rbx-part]") as HTMLElement | null;
      if (rbxRow?.dataset.rbxPart && rbxRow.dataset.rbxProject) {
        this.activeRibbon = { project: rbxRow.dataset.rbxProject, part: rbxRow.dataset.rbxPart };
        this.render();
        this.ribbonHandlers?.openPart(rbxRow.dataset.rbxProject, rbxRow.dataset.rbxPart);
        return;
      }
      const rbxRoot = (event.target as HTMLElement).closest("[data-rbx-root]") as HTMLElement | null;
      if (rbxRoot?.dataset.rbxRoot) {
        const key = rbxRoot.dataset.rbxRoot.toLowerCase();
        if (this.expandedRibbonSections.has(key)) this.expandedRibbonSections.delete(key);
        else this.expandedRibbonSections.add(key);
        this.render();
        return;
      }

      // Python cells: the add button, a cell, the folder.
      const pyAdd = (event.target as HTMLElement).closest("[data-py-add]") as HTMLElement | null;
      if (pyAdd?.dataset.pyAdd) {
        this.pythonHandlers?.newCell(pyAdd.dataset.pyAdd);
        return;
      }
      const pyRow = (event.target as HTMLElement).closest("[data-py-cell]") as HTMLElement | null;
      if (pyRow?.dataset.pyCell && pyRow.dataset.pyProject) {
        this.activePython = { project: pyRow.dataset.pyProject, fullName: pyRow.dataset.pyCell };
        this.render();
        this.pythonHandlers?.openCell(pyRow.dataset.pyProject, pyRow.dataset.pyCell);
        return;
      }
      const pyRoot = (event.target as HTMLElement).closest("[data-py-root]") as HTMLElement | null;
      if (pyRoot?.dataset.pyRoot) {
        const key = pyRoot.dataset.pyRoot.toLowerCase();
        if (this.expandedPythonSections.has(key)) this.expandedPythonSections.delete(key);
        else this.expandedPythonSections.add(key);
        this.render();
        return;
      }

      // Defined names: the add button, a name, the folder.
      const nameAdd = (event.target as HTMLElement).closest("[data-name-add]") as HTMLElement | null;
      if (nameAdd?.dataset.nameAdd) {
        this.nameHandlers?.newName(nameAdd.dataset.nameAdd);
        return;
      }
      const nameRow = (event.target as HTMLElement).closest("[data-name-full]") as HTMLElement | null;
      if (nameRow?.dataset.nameFull && nameRow.dataset.nameProject) {
        this.activeName = { project: nameRow.dataset.nameProject, fullName: nameRow.dataset.nameFull };
        this.render();
        this.nameHandlers?.openName(nameRow.dataset.nameProject, nameRow.dataset.nameFull);
        return;
      }
      const nameRoot = (event.target as HTMLElement).closest("[data-name-root]") as HTMLElement | null;
      if (nameRoot?.dataset.nameRoot) {
        const key = nameRoot.dataset.nameRoot.toLowerCase();
        if (this.expandedNameSections.has(key)) this.expandedNameSections.delete(key);
        else this.expandedNameSections.add(key);
        this.render();
        return;
      }

      // Power Query tree interactions (add button, modal button, step chevron, step row, query row, group, section).
      const pqAdd = (event.target as HTMLElement).closest("[data-pq-add]") as HTMLElement | null;
      if (pqAdd?.dataset.pqAdd) {
        this.pqHandlers?.newQuery(pqAdd.dataset.pqAdd);
        return;
      }
      const pqModal = (event.target as HTMLElement).closest("[data-pq-modal]") as HTMLElement | null;
      if (pqModal?.dataset.pqModal) {
        this.pqHandlers?.openModal(pqModal.dataset.pqModal, pqModal.dataset.pqModalQuery || undefined);
        return;
      }
      const pqToggle = (event.target as HTMLElement).closest("[data-pq-toggle]") as HTMLElement | null;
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
        this.pqHandlers?.openCode(pqStep.dataset.pqProject, pqStep.dataset.pqStep, Number.isFinite(line) ? line : 1);
        return;
      }
      const pqQuery = (event.target as HTMLElement).closest("[data-pq-query]") as HTMLElement | null;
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
      const pqGroup = (event.target as HTMLElement).closest("[data-pq-group]") as HTMLElement | null;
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
        if (this.collapsedPqSections.has(key)) this.collapsedPqSections.delete(key);
        else this.collapsedPqSections.add(key);
        this.render();
        return;
      }

      // Before the procedure test, because a designer row is not one and both are children of
      // the same component.
      const designer = (event.target as HTMLElement).closest("[data-designer-module]") as HTMLElement | null;
      if (designer?.dataset.designerModule) {
        this.handlers.openDesigner(designer.dataset.designerModule, designer.dataset.designerProject);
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

      if (event.key === "ArrowDown" || event.key === "ArrowUp" || event.key === "Home" || event.key === "End") {
        const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
        const idx = items.indexOf(row);
        if (idx >= 0 && items.length > 0) {
          event.preventDefault();
          const next = event.key === "Home"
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
            this.root.querySelector<HTMLElement>(`[data-project="${CSS.escape(project)}"]`)?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            items[idx + 1]?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-lib-root")) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") !== "true") {
            this.libraryExpanded = true;
            this.render(true);
            this.root.querySelector<HTMLElement>("[data-lib-root]")?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            items[items.indexOf(row) + 1]?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-os-root")) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") !== "true") {
            this.scriptsExpanded = true;
            this.render(true);
            this.root.querySelector<HTMLElement>("[data-os-root]")?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            items[items.indexOf(row) + 1]?.focus();
          }
          return;
        }
        if ((row.classList.contains("tree-dax-root") || row.classList.contains("tree-dax-table")) && row.getAttribute("aria-expanded") !== "true") {
          event.preventDefault();
          this.toggleDaxRow(row);
          return;
        }
        if ((row.classList.contains("tree-mdx-root") || row.classList.contains("tree-mdx-pivot")) && row.getAttribute("aria-expanded") !== "true") {
          event.preventDefault();
          this.toggleMdxRow(row);
          return;
        }
        if (row.classList.contains("tree-rbx-root") && row.dataset.rbxRoot) {
          event.preventDefault();
          const proj = row.dataset.rbxRoot;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.expandedRibbonSections.add(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-rbx-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            items[items.indexOf(row) + 1]?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-py-root") && row.dataset.pyRoot) {
          event.preventDefault();
          const proj = row.dataset.pyRoot;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.expandedPythonSections.add(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-py-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const next = items[items.indexOf(row) + 1];
            if (next && Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))) {
              next.focus();
            }
          }
          return;
        }
        if (row.classList.contains("tree-name-root") && row.dataset.nameRoot) {
          event.preventDefault();
          const proj = row.dataset.nameRoot;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.expandedNameSections.add(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-name-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const next = items[items.indexOf(row) + 1];
            if (next && Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))) {
              next.focus();
            }
          }
          return;
        }
        if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
          event.preventDefault();
          const proj = row.dataset.pqRoot;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.collapsedPqSections.delete(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            const next = items[idx + 1];
            if (next && Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))) {
              next.focus();
            }
          }
          return;
        }
        if (row.classList.contains("tree-pq-group") && row.dataset.pqGroup && row.dataset.pqProject) {
          event.preventDefault();
          const gid = row.dataset.pqGroup;
          const proj = row.dataset.pqProject;
          const gKey = `${proj.toLowerCase()}\0${gid}`;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.collapsedPqGroups.delete(gKey);
            this.render(true);
            this.root.querySelector<HTMLElement>(
              `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )?.focus();
          } else {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            const next = items[idx + 1];
            if (next && Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))) {
              next.focus();
            }
          }
          return;
        }
        if (row.classList.contains("tree-pq-item") && row.dataset.pqQuery && row.dataset.pqProject) {
          event.preventDefault();
          const qName = row.dataset.pqQuery;
          const proj = row.dataset.pqProject;
          const expandKey = `${proj.toLowerCase()}\0${qName.toLowerCase()}`;
          if (row.getAttribute("aria-expanded") === "false") {
            this.expandedPqQueries.add(expandKey);
            this.render();
            this.root.querySelector<HTMLElement>(
              `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )?.focus();
          } else if (row.getAttribute("aria-expanded") === "true") {
            const items = [...this.root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
            const idx = items.indexOf(row);
            items[idx + 1]?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-folder") && row.dataset.folder !== undefined && row.dataset.folderProject) {
          event.preventDefault();
          const { folder, folderProject } = row.dataset;
          if (row.getAttribute("aria-expanded") !== "true") {
            this.toggleFolder(folderProject, folder);
            this.root.querySelector<HTMLElement>(
              `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`)?.focus();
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
            this.root.querySelector<HTMLElement>(
              `[data-component="${CSS.escape(compName)}"]${projSel}`)?.focus();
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
            this.root.querySelector<HTMLElement>(`[data-project="${CSS.escape(project)}"]`)?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-lib-root")) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            this.libraryExpanded = false;
            this.render(true);
            this.root.querySelector<HTMLElement>("[data-lib-root]")?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-lib-item")) {
          event.preventDefault();
          this.root.querySelector<HTMLElement>("[data-lib-root]")?.focus();
          return;
        }
        if (row.classList.contains("tree-os-root")) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            this.scriptsExpanded = false;
            this.render(true);
            this.root.querySelector<HTMLElement>("[data-os-root]")?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-os-item")) {
          event.preventDefault();
          this.root.querySelector<HTMLElement>("[data-os-root]")?.focus();
          return;
        }
        if ((row.classList.contains("tree-dax-root") || row.classList.contains("tree-dax-table")) && row.getAttribute("aria-expanded") === "true") {
          event.preventDefault();
          this.toggleDaxRow(row);
          return;
        }
        if ((row.classList.contains("tree-mdx-root") || row.classList.contains("tree-mdx-pivot")) && row.getAttribute("aria-expanded") === "true") {
          event.preventDefault();
          this.toggleMdxRow(row);
          return;
        }
        if (row.classList.contains("tree-rbx-root") && row.dataset.rbxRoot) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            const proj = row.dataset.rbxRoot;
            this.expandedRibbonSections.delete(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-rbx-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-py-root") && row.dataset.pyRoot) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            const proj = row.dataset.pyRoot;
            this.expandedPythonSections.delete(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-py-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-name-root") && row.dataset.nameRoot) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            const proj = row.dataset.nameRoot;
            this.expandedNameSections.delete(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-name-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-name-item")) {
          event.preventDefault();
          this.previousAncestorTreeItem(row)?.focus();
          return;
        }
        if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            const proj = row.dataset.pqRoot;
            this.collapsedPqSections.add(proj.toLowerCase());
            this.render(true);
            this.root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-pq-group") && row.dataset.pqGroup && row.dataset.pqProject) {
          event.preventDefault();
          const gid = row.dataset.pqGroup;
          const proj = row.dataset.pqProject;
          if (row.getAttribute("aria-expanded") === "true") {
            this.collapsedPqGroups.add(`${proj.toLowerCase()}\0${gid}`);
            this.render(true);
            this.root.querySelector<HTMLElement>(
              `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )?.focus();
          } else {
            this.previousAncestorTreeItem(row)?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-pq-step") && row.dataset.pqStep && row.dataset.pqProject) {
          event.preventDefault();
          const qName = row.dataset.pqStep;
          const proj = row.dataset.pqProject;
          this.root.querySelector<HTMLElement>(
            `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
          )?.focus();
          return;
        }
        if (row.classList.contains("tree-pq-item") && row.dataset.pqQuery && row.dataset.pqProject) {
          event.preventDefault();
          const qName = row.dataset.pqQuery;
          const proj = row.dataset.pqProject;
          if (row.getAttribute("aria-expanded") === "true") {
            this.expandedPqQueries.delete(`${proj.toLowerCase()}\0${qName.toLowerCase()}`);
            this.render();
            this.root.querySelector<HTMLElement>(
              `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )?.focus();
          } else {
            const parent = this.previousAncestorTreeItem(row);
            parent?.focus();
          }
          return;
        }
        if (row.classList.contains("tree-folder") && row.dataset.folder !== undefined && row.dataset.folderProject) {
          event.preventDefault();
          const { folder, folderProject } = row.dataset;
          if (row.getAttribute("aria-expanded") === "true") {
            this.toggleFolder(folderProject, folder);
            this.root.querySelector<HTMLElement>(
              `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`)?.focus();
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
          this.root.querySelector<HTMLElement>(
            `[data-component="${CSS.escape(parentMod)}"]${projSel}`)?.focus();
          return;
        }
        const compName = row.dataset.component;
        if (compName) {
          event.preventDefault();
          if (row.getAttribute("aria-expanded") === "true") {
            const proj = row.dataset.inProject;
            this.toggleModule(compName, proj);
            const projSel = proj ? `[data-in-project="${CSS.escape(proj)}"]` : "";
            this.root.querySelector<HTMLElement>(
              `[data-component="${CSS.escape(compName)}"]${projSel}`)?.focus();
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

      if ((event.target as HTMLElement).closest("[data-add-project], [data-pq-modal], [data-pq-add], [data-name-add], [data-py-add], [data-os-add]")) {
        return;
      }

      if (row.classList.contains("tree-dax-root") || row.classList.contains("tree-dax-table")) {
        event.preventDefault();
        this.toggleDaxRow(row);
        return;
      }

      if (row.classList.contains("tree-dax-item") && row.dataset.daxItem && row.dataset.daxProject) {
        event.preventDefault();
        this.daxHandlers?.openItem(row.dataset.daxProject, row.dataset.daxItem);
        return;
      }

      if (row.classList.contains("tree-mdx-root") || row.classList.contains("tree-mdx-pivot")) {
        event.preventDefault();
        this.toggleMdxRow(row);
        return;
      }

      if (row.classList.contains("tree-mdx-item") && row.dataset.mdxItem && row.dataset.mdxProject) {
        event.preventDefault();
        this.mdxHandlers?.openItem(row.dataset.mdxProject, row.dataset.mdxItem);
        return;
      }

      if (row.classList.contains("tree-dax-column") && row.dataset.daxColumn && row.dataset.daxTable && row.dataset.daxProject) {
        event.preventDefault();
        const box = row.getBoundingClientRect();
        this.daxHandlers?.columnContext(row.dataset.daxProject, row.dataset.daxTable, row.dataset.daxColumn, box.left + 24, box.bottom);
        return;
      }

      if (row.classList.contains("tree-rbx-root") && row.dataset.rbxRoot) {
        event.preventDefault();
        const proj = row.dataset.rbxRoot;
        const key = proj.toLowerCase();
        if (this.expandedRibbonSections.has(key)) this.expandedRibbonSections.delete(key);
        else this.expandedRibbonSections.add(key);
        this.render();
        this.root.querySelector<HTMLElement>(`[data-rbx-root="${CSS.escape(proj)}"]`)?.focus();
        return;
      }

      if (row.classList.contains("tree-rbx-item") && row.dataset.rbxPart && row.dataset.rbxProject) {
        event.preventDefault();
        this.ribbonHandlers?.openPart(row.dataset.rbxProject, row.dataset.rbxPart);
        return;
      }

      if (row.classList.contains("tree-rbx-image") && row.dataset.rbxImage && row.dataset.rbxPart && row.dataset.rbxProject) {
        event.preventDefault();
        const box = row.getBoundingClientRect();
        this.ribbonHandlers?.imageContext(row.dataset.rbxProject, row.dataset.rbxPart, row.dataset.rbxImage, box.left + 24, box.bottom);
        return;
      }

      if (row.classList.contains("tree-py-root") && row.dataset.pyRoot) {
        event.preventDefault();
        const proj = row.dataset.pyRoot;
        const key = proj.toLowerCase();
        if (this.expandedPythonSections.has(key)) this.expandedPythonSections.delete(key);
        else this.expandedPythonSections.add(key);
        this.render();
        this.root.querySelector<HTMLElement>(`[data-py-root="${CSS.escape(proj)}"]`)?.focus();
        return;
      }

      if (row.classList.contains("tree-py-item") && row.dataset.pyCell && row.dataset.pyProject) {
        event.preventDefault();
        this.pythonHandlers?.openCell(row.dataset.pyProject, row.dataset.pyCell);
        return;
      }

      if (row.classList.contains("tree-lib-root")) {
        event.preventDefault();
        this.libraryExpanded = !this.libraryExpanded;
        this.render();
        this.root.querySelector<HTMLElement>("[data-lib-root]")?.focus();
        return;
      }

      if (row.classList.contains("tree-lib-item") && row.dataset.libItem) {
        event.preventDefault();
        this.libraryHandlers?.openItem(row.dataset.libItem);
        return;
      }

      if (row.classList.contains("tree-os-root")) {
        event.preventDefault();
        this.scriptsExpanded = !this.scriptsExpanded;
        this.render();
        this.root.querySelector<HTMLElement>("[data-os-root]")?.focus();
        return;
      }

      if (row.classList.contains("tree-os-item") && row.dataset.osScript) {
        event.preventDefault();
        this.scriptHandlers?.openScript(row.dataset.osScript);
        return;
      }

      if (row.classList.contains("tree-os-location") && row.dataset.osLocation) {
        event.preventDefault();
        this.toggleScriptLocation(row.dataset.osLocation);
        return;
      }

      if (row.classList.contains("tree-name-root") && row.dataset.nameRoot) {
        event.preventDefault();
        const proj = row.dataset.nameRoot;
        const key = proj.toLowerCase();
        if (this.expandedNameSections.has(key)) this.expandedNameSections.delete(key);
        else this.expandedNameSections.add(key);
        this.render();
        this.root.querySelector<HTMLElement>(`[data-name-root="${CSS.escape(proj)}"]`)?.focus();
        return;
      }

      if (row.classList.contains("tree-name-item") && row.dataset.nameFull && row.dataset.nameProject) {
        event.preventDefault();
        this.nameHandlers?.openName(row.dataset.nameProject, row.dataset.nameFull);
        return;
      }

      if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
        event.preventDefault();
        const proj = row.dataset.pqRoot;
        const key = proj.toLowerCase();
        if (this.collapsedPqSections.has(key)) this.collapsedPqSections.delete(key);
        else this.collapsedPqSections.add(key);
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
        this.root.querySelector<HTMLElement>(
          `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
        )?.focus();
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
          this.root.querySelector<HTMLElement>(
            `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
          )?.focus();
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
        (this.root.querySelector(`[data-project="${CSS.escape(project)}"]`) as HTMLElement | null)?.focus();
        return;
      }

      // A folder row is a treeitem the same way, and keeps the keyboard the same way.
      if (row.classList.contains("tree-folder") && row.dataset.folder !== undefined && row.dataset.folderProject) {
        event.preventDefault();
        const { folder, folderProject } = row.dataset;
        this.toggleFolder(folderProject, folder);
        (this.root.querySelector(
          `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`) as HTMLElement | null)?.focus();
      }
    });

    this.root.addEventListener("contextmenu", (event) => {
      const libItem = (event.target as HTMLElement).closest("[data-lib-item]") as HTMLElement | null;
      if (libItem?.dataset.libItem) {
        event.preventDefault();
        this.libraryHandlers?.itemContext(libItem.dataset.libItem, event.clientX, event.clientY);
        return;
      }
      if ((event.target as HTMLElement).closest("[data-lib-root]")) {
        event.preventDefault();
        this.libraryHandlers?.sectionContext(event.clientX, event.clientY);
        return;
      }
      const osItem = (event.target as HTMLElement).closest("[data-os-script]") as HTMLElement | null;
      if (osItem?.dataset.osScript) {
        event.preventDefault();
        this.scriptHandlers?.scriptContext(osItem.dataset.osScript, event.clientX, event.clientY);
        return;
      }
      const osLocationItem = (event.target as HTMLElement).closest("[data-os-location]") as HTMLElement | null;
      if (osLocationItem?.dataset.osLocation) {
        event.preventDefault();
        this.scriptHandlers?.locationContext(osLocationItem.dataset.osLocation, event.clientX, event.clientY);
        return;
      }
      if ((event.target as HTMLElement).closest("[data-os-root]")) {
        event.preventDefault();
        this.scriptHandlers?.sectionContext(event.clientX, event.clientY);
        return;
      }
      const mdxItemRow = (event.target as HTMLElement).closest("[data-mdx-item]") as HTMLElement | null;
      if (mdxItemRow?.dataset.mdxItem && mdxItemRow.dataset.mdxProject) {
        event.preventDefault();
        if (mdxItemRow.classList.contains("tree-mdx-set")) {
          this.mdxHandlers?.setContext(mdxItemRow.dataset.mdxProject, mdxItemRow.dataset.mdxItem, event.clientX, event.clientY);
        } else {
          this.mdxHandlers?.queryContext(mdxItemRow.dataset.mdxProject, mdxItemRow.dataset.mdxItem, event.clientX, event.clientY);
        }
        return;
      }
      const mdxPivotRow = (event.target as HTMLElement).closest("[data-mdx-pivot]") as HTMLElement | null;
      if (mdxPivotRow?.dataset.mdxPivot && mdxPivotRow.dataset.mdxSheet && mdxPivotRow.dataset.mdxProject) {
        event.preventDefault();
        this.mdxHandlers?.pivotContext(mdxPivotRow.dataset.mdxProject, mdxPivotRow.dataset.mdxSheet, mdxPivotRow.dataset.mdxPivot, event.clientX, event.clientY);
        return;
      }
      const mdxRootRow = (event.target as HTMLElement).closest("[data-mdx-root]") as HTMLElement | null;
      if (mdxRootRow?.dataset.mdxRoot) {
        event.preventDefault();
        this.mdxHandlers?.sectionContext(mdxRootRow.dataset.mdxRoot, event.clientX, event.clientY);
        return;
      }
      const daxColumnItem = (event.target as HTMLElement).closest("[data-dax-column]") as HTMLElement | null;
      if (daxColumnItem?.dataset.daxColumn && daxColumnItem.dataset.daxTable && daxColumnItem.dataset.daxProject) {
        event.preventDefault();
        this.daxHandlers?.columnContext(daxColumnItem.dataset.daxProject, daxColumnItem.dataset.daxTable, daxColumnItem.dataset.daxColumn, event.clientX, event.clientY);
        return;
      }
      const daxItemRow = (event.target as HTMLElement).closest("[data-dax-item]") as HTMLElement | null;
      if (daxItemRow?.dataset.daxItem && daxItemRow.dataset.daxProject) {
        event.preventDefault();
        if (daxItemRow.classList.contains("tree-dax-measure")) {
          this.daxHandlers?.measureContext(daxItemRow.dataset.daxProject, daxItemRow.dataset.daxItem, event.clientX, event.clientY);
        } else {
          this.daxHandlers?.queryContext(daxItemRow.dataset.daxProject, daxItemRow.dataset.daxItem, event.clientX, event.clientY);
        }
        return;
      }
      const daxTableRow = (event.target as HTMLElement).closest("[data-dax-table]") as HTMLElement | null;
      if (daxTableRow?.dataset.daxTable && daxTableRow.dataset.daxProject) {
        event.preventDefault();
        this.daxHandlers?.tableContext(daxTableRow.dataset.daxProject, daxTableRow.dataset.daxTable, event.clientX, event.clientY);
        return;
      }
      const daxRootRow = (event.target as HTMLElement).closest("[data-dax-root]") as HTMLElement | null;
      if (daxRootRow?.dataset.daxRoot) {
        event.preventDefault();
        this.daxHandlers?.sectionContext(daxRootRow.dataset.daxRoot, event.clientX, event.clientY);
        return;
      }
      const rbxImageItem = (event.target as HTMLElement).closest("[data-rbx-image]") as HTMLElement | null;
      if (rbxImageItem?.dataset.rbxImage && rbxImageItem.dataset.rbxProject && rbxImageItem.dataset.rbxPart) {
        event.preventDefault();
        this.ribbonHandlers?.imageContext(rbxImageItem.dataset.rbxProject, rbxImageItem.dataset.rbxPart, rbxImageItem.dataset.rbxImage, event.clientX, event.clientY);
        return;
      }
      const rbxItem = (event.target as HTMLElement).closest("[data-rbx-part]") as HTMLElement | null;
      if (rbxItem?.dataset.rbxPart && rbxItem.dataset.rbxProject) {
        event.preventDefault();
        this.ribbonHandlers?.partContext(rbxItem.dataset.rbxProject, rbxItem.dataset.rbxPart, event.clientX, event.clientY);
        return;
      }
      const rbxRootItem = (event.target as HTMLElement).closest("[data-rbx-root]") as HTMLElement | null;
      if (rbxRootItem?.dataset.rbxRoot) {
        event.preventDefault();
        this.ribbonHandlers?.sectionContext(rbxRootItem.dataset.rbxRoot, event.clientX, event.clientY);
        return;
      }
      const pyItem = (event.target as HTMLElement).closest("[data-py-cell]") as HTMLElement | null;
      if (pyItem?.dataset.pyCell && pyItem.dataset.pyProject) {
        event.preventDefault();
        this.pythonHandlers?.cellContext(pyItem.dataset.pyProject, pyItem.dataset.pyCell, event.clientX, event.clientY);
        return;
      }
      const pyRootItem = (event.target as HTMLElement).closest("[data-py-root]") as HTMLElement | null;
      if (pyRootItem?.dataset.pyRoot) {
        event.preventDefault();
        this.pythonHandlers?.sectionContext(pyRootItem.dataset.pyRoot, event.clientX, event.clientY);
        return;
      }
      const nameItem = (event.target as HTMLElement).closest("[data-name-full]") as HTMLElement | null;
      if (nameItem?.dataset.nameFull && nameItem.dataset.nameProject) {
        event.preventDefault();
        this.nameHandlers?.nameContext(nameItem.dataset.nameProject, nameItem.dataset.nameFull, event.clientX, event.clientY);
        return;
      }
      const nameRootItem = (event.target as HTMLElement).closest("[data-name-root]") as HTMLElement | null;
      if (nameRootItem?.dataset.nameRoot) {
        event.preventDefault();
        this.nameHandlers?.sectionContext(nameRootItem.dataset.nameRoot, event.clientX, event.clientY);
        return;
      }
      const pqQuery = (event.target as HTMLElement).closest("[data-pq-query]") as HTMLElement | null;
      if (pqQuery?.dataset.pqQuery && pqQuery.dataset.pqProject) {
        event.preventDefault();
        this.pqHandlers?.queryContext(pqQuery.dataset.pqProject, pqQuery.dataset.pqQuery, event.clientX, event.clientY);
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
          item.dataset.inProject);
        return;
      }

      const project = this.projectAt(event);
      if (project) {
        event.preventDefault();
        this.handlers.projectContext(project, event.clientX, event.clientY);
      }
    });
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

  /** The workspace as last published, for whoever else browses it (the Object Browser). */
  snapshot(): ExplorerProject[] {
    return this.projects;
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

    const names = new Set(projects.flatMap((project) =>
      project.components.map((component) => problemCountKey(project.name, component.name))));
    for (const known of [...this.outlines.keys()]) {
      if (!names.has(known)) {
        this.outlines.delete(known);
      }
    }

    // The first project opens itself so modules are visible without a click.
    const first = projects[0];
    if (!this.firstProjectsSeen && first) {
      this.firstProjectsSeen = true;
      if (!this.expandedProjects.has(first.name)) {
        this.expandedProjects.set(first.name, true);
      }
    }

    if (this.selected !== null) {
      const owner = this.ownerOf(this.selected, this.selectedProject ?? undefined);
      if (!owner || !names.has(problemCountKey(owner.name, this.selected))) {
        const activeOwner = this.active !== null
          ? this.ownerOf(this.active, this.activeProject ?? undefined)
          : undefined;
        if (this.active !== null && activeOwner && names.has(problemCountKey(activeOwner.name, this.active))) {
          this.selected = this.active;
          this.selectedProject = this.activeProject;
        } else {
          this.selected = null;
          this.selectedProject = null;
        }
      }
    }

    if (this.expandedModule) {
      const owner = this.unfoldedProject();
      if (!owner || !names.has(problemCountKey(owner, this.expandedModule))) {
        this.expandedModule = null;
        this.expandedModuleProject = null;
      } else {
        void this.fetchOutline(this.expandedModule);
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

    this.render();
  }

  /** The project a module belongs to: the one named, or the first that holds the name. */
  private ownerOf(name: string, project?: string): ExplorerProject | undefined {
    const lower = name.toLowerCase();
    return project
      ? this.projects.find((one) => one.name.toLowerCase() === project.toLowerCase())
      : this.projects.find((one) => one.components.some((component) => component.name.toLowerCase() === lower));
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
    const same = counts.size === this.problemCounts.size
      && [...counts].every(([name, count]) => this.problemCounts.get(name) === count);
    if (same) {
      return;
    }

    this.handlers.trace?.(`tree: counts push changed, ${countsDelta(this.problemCounts, counts)}`);
    this.problemCounts = counts;

    // Analysis just described the project again; an unfolded procedure list follows it, so a
    // procedure renamed or added while typing appears without any clicking.
    if (this.expandedModule) {
      void this.fetchOutline(this.expandedModule);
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
    if (this.expandedModule !== name || this.expandedModuleProject !== ownerName) {
      this.expandedModule = name;
      this.expandedModuleProject = ownerName;
      void this.fetchOutline(name);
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
    const component = owner.components.find((one) => one.name === name);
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

    const hasOpenPq = this.expandedPqQueries.size > 0
      || (this.pqStore?.isSupported() === true && this.projects.some((p) => !this.collapsedPqSections.has(p.name.toLowerCase())));

    const wasUnfolded = this.expandedModule !== null
      || hasOpenPq
      || (!soleProject && [...this.expandedProjects.values()].some((open) => open))
      || this.projects.some((project) =>
        allFolders(this.folderTreeOf(project)).some((folder) => this.isFolderExpanded(project.name, folder.path)));

    if (!wasUnfolded) {
      return;
    }

    this.expandedModule = null;
    this.expandedModuleProject = null;
    this.expandedPqQueries.clear();
    if (this.pqStore?.isSupported()) {
      for (const project of this.projects) {
        this.collapsedPqSections.add(project.name.toLowerCase());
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
      unfolded: this.expandedModule === null ? null : {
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
          procedures: (this.outlines.get(problemCountKey(project.name, component.name)) ?? []).map((one) => ({ ...one })),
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
              expanded: !this.collapsedPqSections.has(wb.display.toLowerCase()),
              dirty: wb.queries.filter((q) => this.pqStore!.isDirty(wb.display, q.name)).length,
              problems: wb.queries.reduce((sum, q) => sum + this.pqStore!.getDiagnostics(wb.display, q.name).length, 0),
            })),
          },
        }
        : {}),
    };
  }

  /** Opens or shuts a folder the way its row does. False when no such folder is drawn. */
  setFolderExpanded(named: string, path: string, open: boolean): boolean {
    const project = this.projects.find((one) => one.name === named);
    if (!project || !allFolders(this.folderTreeOf(project)).some((folder) => folderKey(folder.path) === folderKey(path))) {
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
  setCaret(module: string | null, project: string | null, line: number, procedure: string | null): void {
    const next = module !== null && procedure !== null ? { module, project, name: procedure, line } : null;
    const same = (this.currentProcedure === null && next === null)
      || (this.currentProcedure !== null && next !== null
        && this.currentProcedure.module === next.module
        && this.currentProcedure.project === next.project
        && this.currentProcedure.name === next.name
        && this.markedRow(this.currentProcedure) === this.markedRow(next));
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
  private moveMark(next: { module: string; project: string | null; name: string; line: number } | null): boolean {
    const line = next === null ? null : this.markedRow(next);
    let target: HTMLElement | null = null;
    if (next !== null && line !== null) {
      for (const row of this.root.querySelectorAll<HTMLElement>(`.tree-proc[data-proc-line="${line}"]`)) {
        if (row.dataset.procModule === next.module
          && (next.project === null || row.dataset.procProject === next.project)) {
          target = row;
          break;
        }
      }

      // The module's rows are on screen and this one is not among them: not ours to guess at.
      // Check that rows for this exact (project, module) are actually rendered in the DOM so a
      // collapsed ancestor or a same-named module in another project does not trigger a full tree
      // rebuild on every caret move.
      if (target === null && this.expandedModule === next.module) {
        const selector = next.project !== null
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
  private markedRow(current: { module: string; project: string | null; name: string; line: number }): number | null {
    const rows = (this.outlines.get(problemCountKey(current.project ?? this.unfoldedProject(), current.module)) ?? [])
      .filter((one) => one.name === current.name);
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
    return this.hasExplicitFolders(project) ? (component.folder ?? null) : kindFolderName(component.kind);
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
        project.components.map((component) => ({ ...component, folder: kindFolderName(component.kind) })),
        order,
      );
      if (sort !== "name") {
        tree.folders.sort((a, b) => kindFolderOrder(a.name) - kindFolderOrder(b.name)
          || a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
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
    return this.projects.find((project) =>
      project.components.some((component) => component.name.toLowerCase() === name.toLowerCase()))?.name ?? null;
  }

  /** Whether this project's copy of the module is the one unfolded. */
  private isUnfolded(module: string, project: string): boolean {
    return this.expandedModule === module && this.unfoldedProject() === project;
  }

  /** True while a click is being served, so setExpandedModule knows this was asked for. */
  private unfoldingByHand = false;

  private toggleModule(name: string, project?: string): void {
    if (this.expandedModule === name
      && (!project || this.expandedModuleProject === project)) {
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

  /** Modules with an outline request in flight, so pushes queue one trailing refresh at most. */
  private readonly outlineFetching = new Set<string>();
  private readonly outlineRefetch = new Set<string>();

  private async fetchOutline(module: string): Promise<void> {
    // One request per module at a time. The pushes that trigger refreshes arrive faster than a
    // busy host answers, and concurrent requests came home out of order: a late empty answer
    // landing after a full one is exactly how an unfolded list vanished mid-show.
    if (this.outlineFetching.has(module)) {
      this.outlineRefetch.add(module);
      return;
    }

    this.outlineFetching.add(module);
    try {
      // Asked of one project and filed under it: two workbooks can each hold a module of this
      // name, and an answer filed by the name alone listed one's procedures under the other.
      const asked = this.expandedModuleProject;
      const owner = this.unfoldedProject();
      const procedures = await this.handlers.outline(module, asked ?? undefined);
      if (this.expandedModuleProject === asked) {
        this.applyOutline(module, owner, procedures);
      }
    } catch {
      // Keep existing outline state on transient bridge/host errors.
    } finally {
      this.outlineFetching.delete(module);
      if (this.outlineRefetch.delete(module) && this.expandedModule === module) {
        void this.fetchOutline(module);
      }
    }
  }

  private applyOutline(module: string, project: string | null, procedures: ExplorerProcedure[] | null): void {
    // No answer is not an answer: a timeout or a host failure says nothing about the module,
    // and what is already unfolded stays. Only a real answer may replace it - including a real
    // empty one, which is a module whose procedures were genuinely deleted.
    if (procedures === null || this.expandedModule !== module) {
      return;
    }

    // An unchanged list redraws nothing: refreshes arrive with every analysis pass, and most
    // of them confirm what is already on screen.
    const key = problemCountKey(project, module);
    const known = this.outlines.get(key);
    if (known && known.length === procedures.length
      && known.every((procedure, i) => procedure.name === procedures[i]?.name
        && procedure.kind === procedures[i]?.kind
        && procedure.line === procedures[i]?.line
        && procedure.visibility === procedures[i]?.visibility
        && procedure.detail === procedures[i]?.detail)) {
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
    const focused = document.activeElement instanceof HTMLElement && this.root.contains(document.activeElement)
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
    for (const project of this.projects) {
      if (needle.length > 0) {
        if (project.locked) {
          continue;
        }
        const matching = project.components.filter((c) =>
          c.name.toLowerCase().includes(needle)
          || (c.caption ?? "").toLowerCase().includes(needle)
          || (c.folder ?? "").toLowerCase().includes(needle));
        const pqWb = this.pqStore?.isSupported() ? this.pqStore.findWorkbook(project.name) : undefined;
        const pqGroupNames = pqWb ? new Map(pqWb.groups.map((g) => [g.id, g.name.toLowerCase()])) : null;
        const matchingPq = pqWb
          ? pqWb.queries.filter((q) =>
              q.name.toLowerCase().includes(needle)
              || q.description.toLowerCase().includes(needle)
              || (q.groupId ? (pqGroupNames?.get(q.groupId)?.includes(needle) ?? false) : false)
              || loadTargetLabel(q.connection).toLowerCase().includes(needle)
              || loadTargetBadge(q.connection).toLowerCase().includes(needle))
          : [];
        const namesWb = this.nameStore?.isSupported() ? this.nameStore.findWorkbook(project.name) : undefined;
        const matchingNames = namesWb ? namesWb.names.filter((one) => this.nameMatches(one, needle)) : [];
        const pythonWb = this.pythonStore?.isSupported() ? this.pythonStore.findWorkbook(project.name) : undefined;
        const matchingPython = pythonWb ? pythonWb.cells.filter((one) => this.pythonMatches(one, needle)) : [];
        const matchingRibbon = this.ribbonMatches(project.name, needle);
        const matchingDax = this.daxMatches(project.name, needle);
        const matchingMdx = this.mdxMatches(project.name, needle);
        if (matching.length === 0 && matchingPq.length === 0 && matchingNames.length === 0 && matchingPython.length === 0 && !matchingRibbon && !matchingDax && !matchingMdx) {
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
        if (matchingNames.length > 0) {
          this.renderNamesSection(project.name, needle);
        }
        if (matchingPython.length > 0) {
          this.renderPythonSection(project.name, needle);
        }
        if (matchingRibbon) {
          this.renderRibbonSection(project.name, needle);
        }
        if (matchingDax) {
          this.renderDaxSection(project.name, needle);
        }
        if (matchingMdx) {
          this.renderMdxSection(project.name, needle);
        }
        continue;
      }

      const isOpen = !project.locked && (this.expandedProjects.get(project.name) ?? false);
      this.rows.appendChild(this.projectRow(project, isOpen));

      if (!isOpen) {
        continue;
      }

      if (view === "folders") {
        this.renderFolder(this.folderTreeOf(project), project.name, 0, !this.hasExplicitFolders(project));
        this.renderPowerQuerySection(project.name, "");
        this.renderNamesSection(project.name, "");
        this.renderPythonSection(project.name, "");
        this.renderRibbonSection(project.name, "");
        this.renderDaxSection(project.name, "");
        this.renderMdxSection(project.name, "");
        continue;
      }

      for (const component of [...project.components].sort(moduleOrder(currentSettings().explorerSort))) {
        this.renderModule(component, project.name, 0);
      }
      this.renderPowerQuerySection(project.name, "");
      this.renderNamesSection(project.name, "");
      this.renderPythonSection(project.name, "");
      this.renderRibbonSection(project.name, "");
      this.renderDaxSection(project.name, "");
      this.renderMdxSection(project.name, "");
    }

    if (this.renderScriptsSection(needle)) {
      matchedAny = true;
    }
    if (this.renderLibrarySection(needle)) {
      matchedAny = true;
    }

    if (needle.length > 0 && !matchedAny) {
      const empty = document.createElement("div");
      empty.className = "explorer-empty";
      empty.textContent = `No modules matching "${needle}".`;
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
  private renderFolder(node: FolderNode<ExplorerComponent>, project: string, depth: number, isKindFallback = false): void {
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
    const marked = current !== null && current.module === component.name
      && (current.project === null || current.project === project)
      ? this.markedRow(current)
      : null;

    for (const procedure of orderMembers(this.outlines.get(problemCountKey(project, component.name)) ?? [], currentSettings().explorerSort)) {
      const isCurrent = marked !== null && procedure.line === marked && procedure.name === current!.name;
      this.rows.appendChild(this.procedureRow(component.name, procedure, project, depth, isCurrent));
    }
  }

  /**
   * A folder's row: a twisty, a folder glyph, the name, and - while it is folded - how many
   * modules are inside, so a shut folder says what it hides. A treeitem that takes the keyboard
   * the way the project row does. The tooltip is the annotation that makes the folder, which is
   * what a developer types into a module to put it here.
   */
  private folderRow(folder: FolderNode<ExplorerComponent>, project: string, depth: number, isOpen: boolean, isKindFallback = false): HTMLElement {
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
      badge.textContent = `${count} module${count === 1 ? "" : "s"}`;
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
      ? (ignored ? `${name} is locked and ignored. Activate to enter its password.` : `${name} is locked. Activate to enter its password.`)
      : (ignored ? `${name} (ignored)` : name);
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "1");
    row.setAttribute("aria-expanded", String(isOpen));
    if (locked) {
      row.setAttribute("aria-label", ignored
        ? `${name}, locked, ignored. Press Enter to unlock.`
        : `${name}, locked. Press Enter to unlock.`);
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
      badge.textContent = ignored ? "locked, ignored" : "locked";
      row.append(chevron, icon, label, badge);
    } else if (ignored) {
      const badge = document.createElement("span");
      badge.className = "tree-kind";
      badge.textContent = "ignored";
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
    // Name AND project. See activeProject.
    const isActive = component.name === this.active && project === this.activeProject;
    const isSelected = component.name === this.selected && project === this.selectedProject;

    button.className = "tree-item"
      + (isActive ? " active" : "")
      + (isSelected ? " selected" : "");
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

    button.append(glyph, document.createTextNode("Designer"));
    return button;
  }

  private procedureRow(module: string, procedure: ExplorerProcedure, project: string, depth = 0, isCurrent = false): HTMLElement {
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

    const kindShort = procedure.kind === "Property Get" ? "Get"
      : procedure.kind === "Property Let" ? "Let"
        : procedure.kind === "Property Set" ? "Set"
          : procedure.kind;
    const metaEl = document.createElement("span");
    metaEl.className = "tree-proc-kind";
    metaEl.textContent = kindShort;

    button.append(glyph, nameEl, metaEl);
    return button;
  }

  /** Attaches the defined-names store and its handlers (Excel host). */
  setNameStore(store: NameStore, handlers: ExplorerNameHandlers): void {
    this.unsubNameStore?.();
    this.nameStore = store;
    this.nameHandlers = handlers;
    this.unsubNameStore = store.onChanged(() => this.render());
    this.render();
  }

  /** Marks the name whose tab is active, opening its workbook's Names folder to show it. */
  setActiveName(project: string | null, fullName: string | null): void {
    const next = project && fullName ? { project, fullName } : null;
    if (this.activeName?.project === next?.project && this.activeName?.fullName === next?.fullName) {
      return;
    }
    this.activeName = next;
    if (next) {
      this.expandedNameSections.add(next.project.toLowerCase());
    }
    this.render();
  }

  private nameMatches(one: DefinedName, needle: string): boolean {
    return one.fullName.toLowerCase().includes(needle)
      || one.comment.toLowerCase().includes(needle)
      || one.refersTo.toLowerCase().includes(needle);
  }

  /** A workbook's defined names: a folder, then one row per name, the way the Name Manager lists them. */
  private renderNamesSection(project: string, needle: string): void {
    if (!this.nameStore?.isSupported()) {
      return;
    }
    const wb = this.nameStore.findWorkbook(project);
    if (!wb) {
      return;
    }

    const names = needle.length > 0 ? wb.names.filter((one) => this.nameMatches(one, needle)) : wb.names;
    const isOpen = needle.length > 0 || this.expandedNameSections.has(project.toLowerCase());

    const row = document.createElement("div");
    row.className = "tree-folder tree-name-root";
    row.dataset.nameRoot = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    row.title = `Defined names (${wb.names.length} in ${project})`;

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");

    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-symbol-namespace tree-name-glyph";
    glyph.setAttribute("aria-hidden", "true");

    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = "Names";

    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = String(wb.names.length);

    const actions = document.createElement("span");
    actions.className = "tree-pq-actions";
    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "tree-pq-action-btn codicon codicon-add";
    addBtn.dataset.nameAdd = project;
    addBtn.title = "New Name";
    addBtn.setAttribute("aria-label", `New defined name in ${project}`);
    actions.append(addBtn);

    row.append(chevron, glyph, label, count, actions);
    this.rows.appendChild(row);

    if (!isOpen) {
      return;
    }

    if (wb.refusal) {
      // A refusal is an explanation, so it wraps.
      const refused = document.createElement("div");
      refused.className = "tree-name-refusal";
      indent(refused, 1);
      refused.textContent = wb.refusal;
      this.rows.appendChild(refused);
    }

    if (names.length === 0 && !wb.refusal) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = "No names yet (click + to define one)";
      this.rows.appendChild(empty);
      return;
    }

    const ordered = currentSettings().explorerSort === "kind"
      ? [...names].sort((a, b) => a.kind.localeCompare(b.kind) || a.fullName.localeCompare(b.fullName, undefined, { sensitivity: "base" }))
      : names;
    for (const one of ordered) {
      this.renderNameRow(project, one);
    }
  }

  private renderNameRow(project: string, one: DefinedName): void {
    const store = this.nameStore!;
    const isActive = this.activeName !== null
      && this.activeName.project.toLowerCase() === project.toLowerCase()
      && this.activeName.fullName.toLowerCase() === one.fullName.toLowerCase();
    const isDirty = store.isDirty(project, one.fullName);

    const row = document.createElement("div");
    row.className = "tree-item tree-name-item" + (isActive ? " active" : "") + (isDirty ? " dirty" : "")
      + (one.visible ? "" : " hidden-name");
    row.dataset.nameFull = one.fullName;
    row.dataset.nameProject = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "3");
    indent(row, 1);

    const spacer = document.createElement("span");
    spacer.className = "tree-twisty empty";
    spacer.setAttribute("aria-hidden", "true");

    const glyph = NAME_GLYPHS[one.kind] ?? NAME_GLYPHS.formula;
    const icon = document.createElement("span");
    icon.className = `codicon ${glyph.icon} tree-item-glyph`;
    icon.setAttribute("aria-hidden", "true");

    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    nameEl.textContent = isDirty ? `${one.name} *` : one.name;

    row.append(spacer, icon, nameEl);
    if (one.scope) {
      const scope = document.createElement("span");
      scope.className = "tree-kind";
      scope.textContent = one.scope;
      row.appendChild(scope);
    }
    if (!one.visible) {
      const hidden = document.createElement("span");
      hidden.className = "tree-kind";
      hidden.textContent = "hidden";
      row.appendChild(hidden);
    }

    // The hover says what the row cannot: what kind it is, where it applies, and what it says.
    const definition = one.refersTo.length > 300 ? `${one.refersTo.slice(0, 300)}...` : one.refersTo;
    row.title = [
      `${one.fullName} (${glyph.label}${one.scope ? `, ${one.scope} only` : ""}${one.visible ? "" : ", hidden"})`,
      definition,
      one.comment,
    ].filter((line) => line.length > 0).join("\n");
    this.rows.appendChild(row);
  }

  /** Attaches the code library store and its handlers (every host). */
  setLibraryStore(store: LibraryStore, handlers: ExplorerLibraryHandlers): void {
    this.unsubLibraryStore?.();
    this.libraryStore = store;
    this.libraryHandlers = handlers;
    this.unsubLibraryStore = store.onChanged(() => this.render());
    this.render();
  }

  /** Marks the library item whose tab is active, opening the root to show it. */
  setActiveLibrary(fullName: string | null): void {
    if (this.activeLibrary === fullName) return;
    this.activeLibrary = fullName;
    if (fullName) this.libraryExpanded = true;
    this.render();
  }

  private libraryMatches(one: LibraryItem, needle: string): boolean {
    return one.name.toLowerCase().includes(needle)
      || one.description.toLowerCase().includes(needle)
      || one.source.toLowerCase().includes(needle)
      || one.content.toLowerCase().includes(needle);
  }

  /** The code library: a root of its own at the bottom, one row per item, by kind then name. */
  private renderLibrarySection(needle: string): boolean {
    if (!this.libraryStore?.isSupported()) return false;
    const folder = this.libraryStore.folder();
    if (!folder) return false;

    const items = needle.length > 0 ? folder.items.filter((one) => this.libraryMatches(one, needle)) : folder.items;
    if (needle.length > 0 && items.length === 0) return false;
    const isOpen = needle.length > 0 || this.libraryExpanded;

    const row = document.createElement("div");
    row.className = "tree-project tree-lib-root";
    row.dataset.libRoot = "1";
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "1");
    row.setAttribute("aria-expanded", String(isOpen));
    row.title = folder.path ? `Code library (${folder.items.length}): ${folder.path}` : "Code library";

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");

    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-database tree-lib-glyph";
    glyph.setAttribute("aria-hidden", "true");

    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = "Library";

    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = String(folder.items.length);

    row.append(chevron, glyph, label, count);
    this.rows.appendChild(row);
    if (!isOpen) return true;

    if (folder.refusal) {
      const refused = document.createElement("div");
      refused.className = "tree-name-refusal";
      indent(refused, 1);
      refused.textContent = folder.refusal;
      this.rows.appendChild(refused);
      return true;
    }

    if (items.length === 0) {
      const empty = document.createElement("div");
      empty.className = "tree-name-refusal";
      indent(empty, 1);
      empty.textContent = "Nothing in the library yet. Right-click a tab, a name, a Python cell or an Office Script and choose Save to Library.";
      this.rows.appendChild(empty);
      return true;
    }

    for (const one of items) {
      this.renderLibraryRow(one);
    }
    return true;
  }

  private renderLibraryRow(one: LibraryItem): void {
    const store = this.libraryStore!;
    const isActive = this.activeLibrary !== null && this.activeLibrary.toLowerCase() === one.fullName.toLowerCase();
    const folder = store.folder();
    const isDirty = folder ? store.isDirty(folder.display, one.fullName) : false;

    const row = document.createElement("div");
    row.className = "tree-item tree-lib-item" + (isActive ? " active" : "") + (isDirty ? " dirty" : "");
    row.dataset.libItem = one.fullName;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    indent(row, 1);

    const spacer = document.createElement("span");
    spacer.className = "tree-twisty empty";
    spacer.setAttribute("aria-hidden", "true");

    const icon = document.createElement("span");
    const glyph = one.kind === "name" ? "codicon-symbol-constant"
      : one.kind === "pq" ? "codicon-table"
      : one.kind === "python" ? "codicon-symbol-event"
      : one.kind === "script" ? "codicon-file-code"
      : "codicon-symbol-module";
    icon.className = `codicon tree-item-glyph ${glyph}`;
    icon.setAttribute("aria-hidden", "true");

    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    nameEl.textContent = isDirty ? `${one.name} *` : one.name;

    const kind = document.createElement("span");
    kind.className = "tree-kind tree-lib-kind";
    kind.textContent = libraryKindText(one.kind);

    row.append(spacer, icon, nameEl, kind);

    const modified = one.modified ? new Date(one.modified) : null;
    row.title = [
      `${one.name} (${libraryKindText(one.kind)}, in the library)`,
      one.source ? `Saved from ${one.source}` : "",
      modified && !Number.isNaN(modified.getTime()) ? `Changed ${modified.toLocaleString()}` : "",
      one.versions > 0 ? `${one.versions} earlier version${one.versions === 1 ? "" : "s"} kept` : "",
      one.description,
    ].filter((line) => line.length > 0).join("\n");
    this.rows.appendChild(row);
  }

  /** Attaches the Office Scripts store and its handlers (Excel host). */
  setScriptStore(store: ScriptStore, handlers: ExplorerScriptHandlers): void {
    this.unsubScriptStore?.();
    this.scriptStore = store;
    this.scriptHandlers = handlers;
    this.unsubScriptStore = store.onChanged(() => this.render());
    this.render();
  }

  /** Marks the Office Script whose tab is active, opening the root to show it. */
  setActiveScript(fullName: string | null): void {
    if (this.activeScript === fullName) return;
    this.activeScript = fullName;
    if (fullName) this.scriptsExpanded = true;
    this.render();
  }

  private scriptMatches(one: OfficeScript, needle: string): boolean {
    return one.fullName.toLowerCase().includes(needle)
      || one.description.toLowerCase().includes(needle)
      || one.body.toLowerCase().includes(needle);
  }

  /**
   * The Office Scripts in OneDrive: a root of its own below the workbooks, since a script belongs
   * to none of them. Returns whether it drew anything (a search may leave nothing to draw).
   */
  private renderScriptsSection(needle: string): boolean {
    if (!this.scriptStore?.isSupported()) return false;
    const folder = this.scriptStore.folder();
    if (!folder) return false;

    const scripts = needle.length > 0 ? folder.scripts.filter((one) => this.scriptMatches(one, needle)) : folder.scripts;
    if (needle.length > 0 && scripts.length === 0) return false;
    const isOpen = needle.length > 0 || this.scriptsExpanded;

    const row = document.createElement("div");
    row.className = "tree-project tree-os-root";
    row.dataset.osRoot = "1";
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "1");
    row.setAttribute("aria-expanded", String(isOpen));
    const locations = folder.locations ?? [];
    row.title = locations.length > 1
      ? [`Office Scripts (${folder.scripts.length}), from:`, ...locations.map((one) => `${one.label}: ${one.path}`)].join("\n")
      : folder.folder
        ? `Office Scripts (${folder.scripts.length}): ${folder.folder}`
        : "Office Scripts";

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");

    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-cloud tree-os-glyph";
    glyph.setAttribute("aria-hidden", "true");

    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = "Office Scripts";

    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = String(folder.scripts.length);

    const actions = document.createElement("span");
    actions.className = "tree-pq-actions";
    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "tree-pq-action-btn codicon codicon-add";
    addBtn.dataset.osAdd = "1";
    addBtn.title = "New Office Script";
    addBtn.setAttribute("aria-label", "New Office Script");
    actions.append(addBtn);

    row.append(chevron, glyph, label, count, actions);
    this.rows.appendChild(row);
    if (!isOpen) return true;

    if (folder.refusal) {
      const refused = document.createElement("div");
      refused.className = "tree-name-refusal";
      indent(refused, 1);
      refused.textContent = folder.refusal;
      this.rows.appendChild(refused);
      return true;
    }

    // More than one folder: each is a group of its own, its scripts by their own names.
    if (locations.length > 1) {
      for (const location of locations) {
        const inLocation = scripts.filter((one) => one.location === location.label);
        if (needle.length > 0 && inLocation.length === 0) continue;
        const locationOpen = needle.length > 0 || !this.collapsedScriptLocations.has(location.path);
        this.renderScriptLocationRow(location, inLocation.length, locationOpen);
        if (!locationOpen) continue;
        if (inLocation.length === 0) {
          const empty = document.createElement("div");
          empty.className = "tree-name-refusal";
          indent(empty, 2);
          empty.textContent = !location.exists
            ? (location.added
              ? `This folder is not there any more (${location.path}). Right-click it to remove it.`
              : "No Office Scripts folder in this OneDrive yet. Right-click it for New Office Script Here..., or make one in Excel's Automate tab.")
            : "No .osts files in this folder.";
          this.rows.appendChild(empty);
          continue;
        }
        for (const one of inLocation) {
          this.renderScriptRow(one, 2);
        }
      }
      return true;
    }

    if (scripts.length === 0) {
      // An explanation, so it wraps.
      const empty = document.createElement("div");
      empty.className = "tree-name-refusal";
      indent(empty, 1);
      empty.textContent = folder.folderExists
        ? "No Office Scripts yet (click + to write one)."
        : `No Office Scripts folder in OneDrive yet. Click + to make the first script there (${folder.folder}), or make one in Excel's Automate tab and let OneDrive sync it.`;
      this.rows.appendChild(empty);
      return true;
    }

    for (const one of scripts) {
      this.renderScriptRow(one);
    }
    return true;
  }

  private toggleScriptLocation(path: string): void {
    if (!this.collapsedScriptLocations.delete(path)) this.collapsedScriptLocations.add(path);
    this.render();
    this.root.querySelector<HTMLElement>(`[data-os-location="${CSS.escape(path)}"]`)?.focus();
  }

  /** One folder's group row under Office Scripts: a OneDrive's own, or one the developer added. */
  private renderScriptLocationRow(location: ScriptLocation, count: number, isOpen: boolean): void {
    const row = document.createElement("div");
    row.className = "tree-item tree-os-location" + (location.exists ? "" : " failed");
    row.dataset.osLocation = location.path;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    indent(row, 1);

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");

    const glyph = document.createElement("span");
    glyph.className = "codicon tree-item-glyph " + (location.added ? "codicon-folder" : "codicon-cloud");
    glyph.setAttribute("aria-hidden", "true");

    const label = document.createElement("span");
    label.className = "tree-item-name";
    label.textContent = location.label;

    const kind = document.createElement("span");
    kind.className = "tree-kind";
    kind.textContent = String(count);

    row.append(chevron, glyph, label, kind);
    row.title = [
      location.path,
      location.added
        ? "A folder you added: Excel only runs scripts that are in OneDrive or SharePoint."
        : "This OneDrive's Office Scripts folder, where Excel keeps scripts.",
      location.exists ? "" : "The folder is not there.",
    ].filter((line) => line.length > 0).join("\n");
    this.rows.appendChild(row);
  }

  private renderScriptRow(one: OfficeScript, level = 1): void {
    const store = this.scriptStore!;
    const isActive = this.activeScript !== null && this.activeScript.toLowerCase() === one.fullName.toLowerCase();
    const folder = store.folder();
    const isDirty = folder ? store.isDirty(folder.display, one.fullName) : false;
    const broken = !!one.refusal;

    const row = document.createElement("div");
    row.className = "tree-item tree-os-item" + (isActive ? " active" : "") + (isDirty ? " dirty" : "") + (broken ? " failed" : "");
    row.dataset.osScript = one.fullName;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", String(level + 1));
    indent(row, level);

    const spacer = document.createElement("span");
    spacer.className = "tree-twisty empty";
    spacer.setAttribute("aria-hidden", "true");

    const icon = document.createElement("span");
    icon.className = "codicon tree-item-glyph " + (broken ? "codicon-warning" : "codicon-file-code");
    icon.setAttribute("aria-hidden", "true");

    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    // Under its folder's row, a script needs only its own name.
    const shown = level > 1 ? one.name : one.fullName;
    nameEl.textContent = isDirty ? `${shown} *` : shown;

    row.append(spacer, icon, nameEl);
    if (one.description) {
      const described = document.createElement("span");
      described.className = "tree-kind tree-os-description";
      described.textContent = one.description;
      row.appendChild(described);
    }

    const modified = one.modified ? new Date(one.modified) : null;
    row.title = [
      `${one.name} (Office Script, ${one.location})`,
      modified && !Number.isNaN(modified.getTime()) ? `Changed ${modified.toLocaleString()}` : "",
      one.refusal ?? one.description,
    ].filter((line) => line.length > 0).join("\n");
    this.rows.appendChild(row);
  }

  /** Attaches the workbooks' Data Models, the DAX queries and their handlers (Excel host). */
  setDaxStore(store: DaxStore, handlers: ExplorerDaxHandlers): void {
    this.unsubDaxStore?.();
    this.daxStore = store;
    this.daxHandlers = handlers;
    this.unsubDaxStore = store.onChanged(() => this.render());
    this.render();
  }

  /** Marks the measure or query whose tab is active, opening the folders that show it. */
  setActiveDax(project: string | null, item: string | null): void {
    const next = project && item ? { project, item } : null;
    if (this.activeDax?.project === next?.project && this.activeDax?.item === next?.item) {
      return;
    }
    this.activeDax = next;
    if (next) {
      this.expandedDaxSections.add(next.project.toLowerCase());
      const measure = this.daxStore?.findMeasure(next.project, next.item) ?? null;
      const table = measure?.table ?? this.daxStore?.newMeasureOf(next.project, next.item)?.table;
      if (table) this.expandedDaxTables.add(`${next.project.toLowerCase()}\0${table.toLowerCase()}`);
    }
    this.render();
  }

  private toggleDaxTable(project: string, table: string): void {
    const key = `${project.toLowerCase()}\0${table.toLowerCase()}`;
    if (this.expandedDaxTables.has(key)) this.expandedDaxTables.delete(key);
    else this.expandedDaxTables.add(key);
    this.render();
  }

  /** Opens or shuts a Data Model folder or table row from the keyboard, keeping the focus on it. */
  private toggleDaxRow(row: HTMLElement): void {
    if (row.dataset.daxRoot) {
      const proj = row.dataset.daxRoot;
      const key = proj.toLowerCase();
      if (this.expandedDaxSections.has(key)) this.expandedDaxSections.delete(key);
      else this.expandedDaxSections.add(key);
      this.render(true);
      this.root.querySelector<HTMLElement>(`[data-dax-root="${CSS.escape(proj)}"]`)?.focus();
    } else if (row.dataset.daxTable && row.dataset.daxProject) {
      const proj = row.dataset.daxProject;
      const table = row.dataset.daxTable;
      this.toggleDaxTable(proj, table);
      this.root.querySelector<HTMLElement>(`[data-dax-table="${CSS.escape(table)}"][data-dax-project="${CSS.escape(proj)}"]`)?.focus();
    }
  }

  /** Whether the search finds anything in a workbook's model: a table, column or measure, a query. */
  private daxMatches(project: string, needle: string): boolean {
    const store = this.daxStore;
    if (!store?.isSupported()) return false;
    const wb = store.findWorkbook(project);
    if (!wb) return false;
    return wb.tables.some((t) => t.name.toLowerCase().includes(needle) || t.columns.some((c) => c.name.toLowerCase().includes(needle)))
      || wb.measures.some((m) => m.name.toLowerCase().includes(needle) || store.getEffective(project, m.fullName).toLowerCase().includes(needle))
      || store.queriesOf(project).some((q) => q.toLowerCase().includes(needle) || (store.queryText(project, q) ?? "").toLowerCase().includes(needle));
  }

  /** A workbook's Data Model: a folder, its queries, then each table with its measures and columns. */
  private renderDaxSection(project: string, needle: string): void {
    const store = this.daxStore;
    if (!store?.isSupported()) return;
    const wb = store.findWorkbook(project);
    if (!wb) return;
    const queries = store.queriesOf(project);
    // A workbook with no model and no queries shows nothing: most workbooks have no Data Model.
    if (!wb.hasModel && queries.length === 0 && !wb.refusal) return;

    const isOpen = needle.length > 0 || this.expandedDaxSections.has(project.toLowerCase());
    const dirty = store.dirtyMeasures(project).length > 0;
    const row = document.createElement("div");
    row.className = "tree-folder tree-dax-root" + (dirty ? " dirty" : "");
    row.dataset.daxRoot = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    const relationships = wb.relationships.map((one) => `${one.fromTable}[${one.fromColumn}] -> ${one.toTable}[${one.toColumn}]${one.active ? "" : " (inactive)"}`);
    row.title = wb.hasModel
      ? `Data Model: ${wb.tables.length} table${wb.tables.length === 1 ? "" : "s"}, ${wb.measures.length} measure${wb.measures.length === 1 ? "" : "s"}`
        + (relationships.length > 0 ? `\nRelationships:\n${relationships.join("\n")}` : "")
        + (dirty ? "\nMeasures not applied yet: Ctrl+S applies them." : "")
      : "Data Model: empty. Add a table to it (Power Pivot > Add to Data Model, or load a query to the Data Model).";

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");
    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-database tree-dax-glyph";
    glyph.setAttribute("aria-hidden", "true");
    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = dirty ? "Data Model *" : "Data Model";
    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = wb.hasModel ? `${wb.tables.length} / ${wb.measures.length}` : "empty";
    row.append(chevron, glyph, label, count);

    const actions = document.createElement("span");
    actions.className = "tree-pq-actions";
    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "tree-pq-action-btn codicon codicon-add";
    addBtn.dataset.daxAdd = project;
    addBtn.title = "New DAX Query";
    addBtn.setAttribute("aria-label", `New DAX query on ${project}`);
    actions.append(addBtn);
    row.appendChild(actions);
    this.rows.appendChild(row);

    if (!isOpen) return;

    if (wb.refusal) {
      const refused = document.createElement("div");
      refused.className = "tree-name-refusal";
      indent(refused, 1);
      refused.textContent = wb.refusal;
      this.rows.appendChild(refused);
    }

    for (const name of queries) {
      if (needle && !name.toLowerCase().includes(needle) && !(store.queryText(project, name) ?? "").toLowerCase().includes(needle)) continue;
      this.rows.appendChild(this.daxItemRow(project, name, name, "query", 1, false, false, "DAX query: F5 in its tab runs it"));
    }

    if (!wb.hasModel) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = "The Data Model is empty";
      this.rows.appendChild(empty);
      return;
    }

    for (const table of wb.tables) {
      const measures = store.measuresOn(project, table.name);
      const tableHit = !needle || table.name.toLowerCase().includes(needle);
      const columnHits = needle ? table.columns.filter((c) => c.name.toLowerCase().includes(needle)) : table.columns;
      const measureHits = needle
        ? measures.filter((m) => m.name.toLowerCase().includes(needle) || store.getEffective(project, m.fullName).toLowerCase().includes(needle))
        : measures;
      if (needle && !tableHit && columnHits.length === 0 && measureHits.length === 0) continue;

      const tableKey = `${project.toLowerCase()}\0${table.name.toLowerCase()}`;
      const tableOpen = needle.length > 0 || this.expandedDaxTables.has(tableKey);
      const tableRow = document.createElement("div");
      tableRow.className = "tree-folder tree-dax-table";
      tableRow.dataset.daxTable = table.name;
      tableRow.dataset.daxProject = project;
      tableRow.tabIndex = 0;
      tableRow.setAttribute("role", "treeitem");
      tableRow.setAttribute("aria-level", "3");
      tableRow.setAttribute("aria-expanded", String(tableOpen));
      indent(tableRow, 1);
      const related = wb.relationships.filter((one) => one.fromTable.toLowerCase() === table.name.toLowerCase() || one.toTable.toLowerCase() === table.name.toLowerCase())
        .map((one) => `${one.fromTable}[${one.fromColumn}] -> ${one.toTable}[${one.toColumn}]${one.active ? "" : " (inactive)"}`);
      tableRow.title = `'${table.name}': ${typeof table.rows === "number" ? `${table.rows.toLocaleString()} rows, ` : ""}${table.columns.length} columns, ${measures.length} measures`
        + (related.length > 0 ? `\n${related.join("\n")}` : "");
      const tableChevron = document.createElement("span");
      tableChevron.className = `codicon codicon-chevron-${tableOpen ? "down" : "right"} tree-twisty`;
      tableChevron.setAttribute("aria-hidden", "true");
      const tableGlyph = document.createElement("span");
      tableGlyph.className = "codicon codicon-table tree-dax-table-glyph";
      tableGlyph.setAttribute("aria-hidden", "true");
      const tableName = document.createElement("span");
      tableName.className = "tree-folder-name";
      tableName.textContent = table.name;
      const tableCount = document.createElement("span");
      tableCount.className = "tree-kind";
      tableCount.textContent = typeof table.rows === "number" ? table.rows.toLocaleString() : "";
      tableRow.append(tableChevron, tableGlyph, tableName, tableCount);
      this.rows.appendChild(tableRow);
      if (!tableOpen) continue;

      for (const measure of measureHits) {
        const saved = store.findMeasure(project, measure.fullName);
        this.rows.appendChild(this.daxItemRow(project, measure.fullName, measure.name, "measure", 2, store.isDirty(project, measure.fullName), measure.isNew,
          `[${measure.name}]${saved?.format ? ` (${saved.format})` : ""}\n${store.getEffective(project, measure.fullName)}${saved?.description ? `\n\n${saved.description}` : ""}`));
      }
      for (const column of columnHits) {
        const columnRow = document.createElement("div");
        columnRow.className = "tree-item tree-dax-column";
        columnRow.dataset.daxColumn = column.name;
        columnRow.dataset.daxTable = table.name;
        columnRow.dataset.daxProject = project;
        columnRow.tabIndex = 0;
        columnRow.setAttribute("role", "treeitem");
        columnRow.setAttribute("aria-level", "4");
        indent(columnRow, 2);
        columnRow.title = `'${table.name}'[${column.name}]: ${column.dataType}`;
        const spacer = document.createElement("span");
        spacer.className = "tree-twisty empty";
        spacer.setAttribute("aria-hidden", "true");
        const icon = document.createElement("span");
        icon.className = "codicon tree-item-glyph codicon-symbol-field tree-dax-column-glyph";
        icon.setAttribute("aria-hidden", "true");
        const nameEl = document.createElement("span");
        nameEl.className = "tree-item-name";
        nameEl.textContent = column.name;
        const type = document.createElement("span");
        type.className = "tree-kind";
        type.textContent = column.dataType;
        columnRow.append(spacer, icon, nameEl, type);
        this.rows.appendChild(columnRow);
      }
    }
  }

  /** A measure's or query's row: clicking opens its tab. */
  private daxItemRow(project: string, item: string, shown: string, kind: "measure" | "query", depth: number, dirty: boolean, isNew: boolean, title: string): HTMLElement {
    const isActive = this.activeDax !== null
      && this.activeDax.project.toLowerCase() === project.toLowerCase()
      && this.activeDax.item.toLowerCase() === item.toLowerCase();
    const row = document.createElement("div");
    row.className = `tree-item tree-dax-item tree-dax-${kind}` + (isActive ? " active" : "") + (dirty ? " dirty" : "");
    row.dataset.daxItem = item;
    row.dataset.daxProject = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", String(depth + 2));
    indent(row, depth);
    row.title = title + (isNew ? "\nNew: not in Excel until applied (Ctrl+S)." : dirty ? "\nChanged: not applied to Excel yet (Ctrl+S)." : "");
    const spacer = document.createElement("span");
    spacer.className = "tree-twisty empty";
    spacer.setAttribute("aria-hidden", "true");
    const icon = document.createElement("span");
    icon.className = `codicon tree-item-glyph ${kind === "measure" ? "codicon-symbol-method tree-dax-measure-glyph" : "codicon-symbol-event tree-dax-query-glyph"}`;
    icon.setAttribute("aria-hidden", "true");
    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    nameEl.textContent = dirty ? `${shown} *` : shown;
    row.append(spacer, icon, nameEl);
    if (isNew) {
      const badge = document.createElement("span");
      badge.className = "tree-kind";
      badge.textContent = "new";
      row.appendChild(badge);
    }
    return row;
  }

  /** Attaches the workbooks' Data Model PivotTables, their sets, the MDX queries and their handlers (Excel host). */
  setMdxStore(store: MdxStore, handlers: ExplorerMdxHandlers): void {
    this.unsubMdxStore?.();
    this.mdxStore = store;
    this.mdxHandlers = handlers;
    this.unsubMdxStore = store.onChanged(() => this.render());
    this.render();
  }

  /** Marks the set or query whose tab is active, opening the folders that show it. */
  setActiveMdx(project: string | null, item: string | null): void {
    const next = project && item ? { project, item } : null;
    if (this.activeMdx?.project === next?.project && this.activeMdx?.item === next?.item) {
      return;
    }
    this.activeMdx = next;
    if (next) {
      this.expandedMdxSections.add(next.project.toLowerCase());
      const at = next.item.lastIndexOf(" @ ");
      if (at > 0) this.collapsedMdxPivots.delete(`${next.project.toLowerCase()}\0${next.item.slice(at + 3).toLowerCase()}`);
    }
    this.render();
  }

  /** Opens or shuts the MDX folder or a PivotTable row, keeping the focus on it. */
  private toggleMdxRow(row: HTMLElement): void {
    if (row.dataset.mdxRoot) {
      const proj = row.dataset.mdxRoot;
      const key = proj.toLowerCase();
      if (this.expandedMdxSections.has(key)) this.expandedMdxSections.delete(key);
      else this.expandedMdxSections.add(key);
      this.render(true);
      this.root.querySelector<HTMLElement>(`[data-mdx-root="${CSS.escape(proj)}"]`)?.focus();
    } else if (row.dataset.mdxPivot && row.dataset.mdxSheet && row.dataset.mdxProject) {
      const proj = row.dataset.mdxProject;
      const place = `${row.dataset.mdxSheet}!${row.dataset.mdxPivot}`;
      const key = `${proj.toLowerCase()}\0${place.toLowerCase()}`;
      if (this.collapsedMdxPivots.has(key)) this.collapsedMdxPivots.delete(key);
      else this.collapsedMdxPivots.add(key);
      this.render(true);
      this.root.querySelector<HTMLElement>(`[data-mdx-place="${CSS.escape(place)}"][data-mdx-project="${CSS.escape(proj)}"]`)?.focus();
    }
  }

  private mdxMatches(project: string, needle: string): boolean {
    const store = this.mdxStore;
    if (!store?.isSupported()) return false;
    const wb = store.findWorkbook(project);
    if (!wb) return false;
    return wb.pivots.some((p) => p.name.toLowerCase().includes(needle))
      || wb.sets.some((one) => one.name.toLowerCase().includes(needle) || store.getEffective(project, one.fullName).toLowerCase().includes(needle))
      || store.queriesOf(project).some((q) => q.toLowerCase().includes(needle) || (store.queryText(project, q) ?? "").toLowerCase().includes(needle));
  }

  /** A workbook's MDX: a folder, its queries, then each PivotTable on the Data Model with its named sets. */
  private renderMdxSection(project: string, needle: string): void {
    const store = this.mdxStore;
    if (!store?.isSupported()) return;
    const wb = store.findWorkbook(project);
    if (!wb) return;
    const queries = store.queriesOf(project);
    // Only a workbook with a Data Model (or MDX queries kept from one) shows the folder.
    if (!wb.hasModel && queries.length === 0) return;

    const isOpen = needle.length > 0 || this.expandedMdxSections.has(project.toLowerCase());
    const dirty = store.dirtySets(project).length > 0;
    const row = document.createElement("div");
    row.className = "tree-folder tree-mdx-root" + (dirty ? " dirty" : "");
    row.dataset.mdxRoot = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    row.title = `MDX on the Data Model's cube [Model]: ${queries.length} quer${queries.length === 1 ? "y" : "ies"}, ${wb.pivots.length} PivotTable${wb.pivots.length === 1 ? "" : "s"}, ${wb.sets.length} named set${wb.sets.length === 1 ? "" : "s"}`
      + (dirty ? "\nSets not applied yet: Ctrl+S applies them." : "");

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");
    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-symbol-namespace tree-mdx-glyph";
    glyph.setAttribute("aria-hidden", "true");
    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = dirty ? "MDX *" : "MDX";
    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = wb.sets.length > 0 ? `${wb.sets.length} set${wb.sets.length === 1 ? "" : "s"}` : "";
    row.append(chevron, glyph, label, count);

    const actions = document.createElement("span");
    actions.className = "tree-pq-actions";
    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "tree-pq-action-btn codicon codicon-add";
    addBtn.dataset.mdxAdd = project;
    addBtn.title = "New MDX Query";
    addBtn.setAttribute("aria-label", `New MDX query on ${project}`);
    actions.append(addBtn);
    row.appendChild(actions);
    this.rows.appendChild(row);

    if (!isOpen) return;

    if (wb.refusal) {
      const refused = document.createElement("div");
      refused.className = "tree-name-refusal";
      indent(refused, 1);
      refused.textContent = wb.refusal;
      this.rows.appendChild(refused);
    }

    for (const name of queries) {
      if (needle && !name.toLowerCase().includes(needle) && !(store.queryText(project, name) ?? "").toLowerCase().includes(needle)) continue;
      this.rows.appendChild(this.mdxItemRow(project, name, name, "query", 1, false, false, "MDX query: F5 in its tab runs it"));
    }

    for (const pivot of wb.pivots) {
      const sets = store.setsOn(project, pivot.sheet, pivot.name);
      const pivotHit = !needle || pivot.name.toLowerCase().includes(needle);
      const setHits = needle
        ? sets.filter((one) => one.name.toLowerCase().includes(needle) || store.getEffective(project, one.fullName).toLowerCase().includes(needle))
        : sets;
      if (needle && !pivotHit && setHits.length === 0) continue;

      const place = `${pivot.sheet}!${pivot.name}`;
      const pivotOpen = needle.length > 0 || !this.collapsedMdxPivots.has(`${project.toLowerCase()}\0${place.toLowerCase()}`);
      const pivotRow = document.createElement("div");
      pivotRow.className = "tree-folder tree-mdx-pivot";
      pivotRow.dataset.mdxPivot = pivot.name;
      pivotRow.dataset.mdxSheet = pivot.sheet;
      pivotRow.dataset.mdxPlace = place;
      pivotRow.dataset.mdxProject = project;
      pivotRow.tabIndex = 0;
      pivotRow.setAttribute("role", "treeitem");
      pivotRow.setAttribute("aria-level", "3");
      pivotRow.setAttribute("aria-expanded", String(pivotOpen));
      indent(pivotRow, 1);
      pivotRow.title = `PivotTable ${pivot.name} on ${pivot.sheet}, on the Data Model: ${sets.length} named set${sets.length === 1 ? "" : "s"}`
        + "\nRight-click for a new set, or to open the MDX it runs.";
      const pivotChevron = document.createElement("span");
      pivotChevron.className = `codicon codicon-chevron-${pivotOpen ? "down" : "right"} tree-twisty`;
      pivotChevron.setAttribute("aria-hidden", "true");
      const pivotGlyph = document.createElement("span");
      pivotGlyph.className = "codicon codicon-table tree-mdx-pivot-glyph";
      pivotGlyph.setAttribute("aria-hidden", "true");
      const pivotName = document.createElement("span");
      pivotName.className = "tree-folder-name";
      pivotName.textContent = pivot.name;
      const pivotSheet = document.createElement("span");
      pivotSheet.className = "tree-kind";
      pivotSheet.textContent = pivot.sheet;
      pivotRow.append(pivotChevron, pivotGlyph, pivotName, pivotSheet);
      this.rows.appendChild(pivotRow);
      if (!pivotOpen) continue;

      if (sets.length === 0) {
        const empty = document.createElement("div");
        empty.className = "tree-pq-empty";
        indent(empty, 2);
        empty.textContent = "No named sets";
        this.rows.appendChild(empty);
      }
      for (const set of setHits) {
        const saved = store.findSet(project, set.fullName);
        this.rows.appendChild(this.mdxItemRow(project, set.fullName, set.name, "set", 2, store.isDirty(project, set.fullName), set.isNew,
          `${set.name} (named set of ${pivot.name}${saved ? `, ${saved.dynamic ? "dynamic" : "static"}${saved.placed ? ", on the PivotTable" : ""}` : ""})\n${store.getEffective(project, set.fullName)}`));
      }
    }

    if (!wb.hasModel) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = "The Data Model is empty";
      this.rows.appendChild(empty);
    } else if (wb.pivots.length === 0) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = "No PivotTables on the Data Model";
      empty.title = "Named sets belong to a PivotTable on the Data Model (Insert > PivotTable > From Data Model).";
      this.rows.appendChild(empty);
    }
  }

  private mdxItemRow(project: string, item: string, shown: string, kind: "set" | "query", depth: number, dirty: boolean, isNew: boolean, title: string): HTMLElement {
    const isActive = this.activeMdx !== null
      && this.activeMdx.project.toLowerCase() === project.toLowerCase()
      && this.activeMdx.item.toLowerCase() === item.toLowerCase();
    const row = document.createElement("div");
    row.className = `tree-item tree-mdx-item tree-mdx-${kind}` + (isActive ? " active" : "") + (dirty ? " dirty" : "");
    row.dataset.mdxItem = item;
    row.dataset.mdxProject = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", String(depth + 2));
    indent(row, depth);
    row.title = title + (isNew ? "\nNew: not in Excel until applied (Ctrl+S)." : dirty ? "\nChanged: not applied to Excel yet (Ctrl+S)." : "");
    const spacer = document.createElement("span");
    spacer.className = "tree-twisty empty";
    spacer.setAttribute("aria-hidden", "true");
    const icon = document.createElement("span");
    icon.className = `codicon tree-item-glyph ${kind === "set" ? "codicon-symbol-array tree-mdx-set-glyph" : "codicon-symbol-event tree-mdx-query-glyph"}`;
    icon.setAttribute("aria-hidden", "true");
    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    nameEl.textContent = dirty ? `${shown} *` : shown;
    row.append(spacer, icon, nameEl);
    if (isNew) {
      const badge = document.createElement("span");
      badge.className = "tree-kind";
      badge.textContent = "new";
      row.appendChild(badge);
    }
    return row;
  }

  /** Attaches the workbooks' ribbon XML and its handlers (Excel host). */
  setRibbonStore(store: RibbonStore, handlers: ExplorerRibbonHandlers): void {
    this.unsubRibbonStore?.();
    this.ribbonStore = store;
    this.ribbonHandlers = handlers;
    this.unsubRibbonStore = store.onChanged(() => this.render());
    this.render();
  }

  /** Marks the part whose tab is active, opening its workbook's Ribbon folder to show it. */
  setActiveRibbon(project: string | null, part: string | null): void {
    const next = project && part ? { project, part } : null;
    if (this.activeRibbon?.project === next?.project && this.activeRibbon?.part === next?.part) {
      return;
    }
    this.activeRibbon = next;
    if (next) {
      this.expandedRibbonSections.add(next.project.toLowerCase());
    }
    this.render();
  }

  /** Whether the search finds anything in a workbook's ribbon: a part's name or XML, a picture's name. */
  private ribbonMatches(project: string, needle: string): boolean {
    const store = this.ribbonStore;
    if (!store?.isSupported() || !store.findWorkbook(project)) return false;
    return store.partsOf(project).some((part) =>
      part.toLowerCase().includes(needle)
      || store.getEffective(project, part).toLowerCase().includes(needle)
      || store.imagesOf(project, part).some((one) => one.id.toLowerCase().includes(needle)));
  }

  /** A workbook's custom UI: a folder, a row per part, and the part's pictures under it. */
  private renderRibbonSection(project: string, needle: string): void {
    const store = this.ribbonStore;
    if (!store?.isSupported()) {
      return;
    }
    const wb = store.findWorkbook(project);
    if (!wb) {
      return;
    }

    const parts = store.partsOf(project);
    const isOpen = needle.length > 0 || this.expandedRibbonSections.has(project.toLowerCase());
    const dirty = store.isWorkbookDirty(project);

    const row = document.createElement("div");
    row.className = "tree-folder tree-rbx-root" + (dirty ? " dirty" : "");
    row.dataset.rbxRoot = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    row.title = wb.note
      ? `Ribbon XML: ${wb.note}`
      : `Ribbon XML (the custom UI kept in ${wb.path ?? project})${dirty ? "\nChanges not applied yet: Ctrl+S applies them, which saves, closes and reopens the workbook." : ""}`;

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");

    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-layout-panel tree-rbx-glyph";
    glyph.setAttribute("aria-hidden", "true");

    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = dirty ? "Ribbon *" : "Ribbon";

    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = String(parts.length);

    row.append(chevron, glyph, label, count);
    if (!wb.note) {
      const actions = document.createElement("span");
      actions.className = "tree-pq-actions";
      const addBtn = document.createElement("button");
      addBtn.type = "button";
      addBtn.className = "tree-pq-action-btn codicon codicon-add";
      addBtn.dataset.rbxAdd = project;
      addBtn.title = "Add a Custom UI Part";
      addBtn.setAttribute("aria-label", `Add a custom UI part to ${project}`);
      actions.append(addBtn);
      row.appendChild(actions);
    }
    this.rows.appendChild(row);

    if (!isOpen) {
      return;
    }

    const message = wb.refusal ?? wb.note;
    if (message) {
      // An explanation, so it wraps.
      const refused = document.createElement("div");
      refused.className = "tree-name-refusal";
      indent(refused, 1);
      refused.textContent = message;
      this.rows.appendChild(refused);
    }

    if (parts.length === 0 && !message) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = "No custom ribbon yet (click + to add one)";
      this.rows.appendChild(empty);
      return;
    }

    for (const part of parts) {
      this.renderRibbonPart(project, part, needle);
    }
  }

  private renderRibbonPart(project: string, part: string, needle: string): void {
    const store = this.ribbonStore!;
    const isActive = this.activeRibbon !== null
      && this.activeRibbon.project.toLowerCase() === project.toLowerCase()
      && this.activeRibbon.part.toLowerCase() === part.toLowerCase();
    const isNew = store.isNewPart(project, part);
    const isDirty = store.isDirty(project, part);
    const is2007 = part.toLowerCase() === "customui.xml";
    const images = store.imagesOf(project, part);

    const row = document.createElement("div");
    row.className = "tree-item tree-rbx-item" + (isActive ? " active" : "") + (isDirty ? " dirty" : "");
    row.dataset.rbxPart = part;
    row.dataset.rbxProject = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "3");
    indent(row, 1);

    const spacer = document.createElement("span");
    spacer.className = "tree-twisty empty";
    spacer.setAttribute("aria-hidden", "true");

    const icon = document.createElement("span");
    icon.className = "codicon tree-item-glyph codicon-file-code";
    icon.setAttribute("aria-hidden", "true");

    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    nameEl.textContent = isDirty ? `${part} *` : part;

    const badge = document.createElement("span");
    badge.className = "tree-kind tree-rbx-badge";
    badge.textContent = isNew ? `${is2007 ? "2007" : "2010+"}, new` : (is2007 ? "2007" : "2010+");

    row.append(spacer, icon, nameEl, badge);
    row.title = `${part}: the ribbon for ${is2007 ? "Office 2007 (later versions read it only when there is no customUI14.xml)" : "Office 2010 and later"}`
      + (images.length > 0 ? `, ${images.length} picture${images.length === 1 ? "" : "s"}` : "")
      + (isNew ? "\nNot in the file yet: apply the ribbon (Ctrl+S) to write it." : "");
    this.rows.appendChild(row);

    for (const image of images) {
      if (needle.length > 0 && !image.id.toLowerCase().includes(needle) && !part.toLowerCase().includes(needle)
        && !store.getEffective(project, part).toLowerCase().includes(needle)) {
        continue;
      }
      const imageRow = document.createElement("div");
      imageRow.className = "tree-item tree-rbx-image" + (image.state !== "saved" ? " dirty" : "");
      imageRow.dataset.rbxImage = image.id;
      imageRow.dataset.rbxPart = part;
      imageRow.dataset.rbxProject = project;
      imageRow.tabIndex = 0;
      imageRow.setAttribute("role", "treeitem");
      imageRow.setAttribute("aria-level", "4");
      indent(imageRow, 2);

      const imageSpacer = document.createElement("span");
      imageSpacer.className = "tree-twisty empty";
      imageSpacer.setAttribute("aria-hidden", "true");
      imageRow.appendChild(imageSpacer);

      if (image.dataUrl) {
        const thumb = document.createElement("img");
        thumb.className = "tree-rbx-thumb";
        thumb.src = image.dataUrl;
        thumb.alt = "";
        imageRow.appendChild(thumb);
      } else {
        const glyphEl = document.createElement("span");
        glyphEl.className = "codicon tree-item-glyph codicon-file-media";
        glyphEl.setAttribute("aria-hidden", "true");
        imageRow.appendChild(glyphEl);
      }

      const imageName = document.createElement("span");
      imageName.className = "tree-item-name";
      imageName.textContent = image.state !== "saved" ? `${image.id} *` : image.id;
      imageRow.appendChild(imageName);

      const size = document.createElement("span");
      size.className = "tree-kind";
      size.textContent = image.state === "added" ? "new" : image.state === "renamed" ? `was ${image.savedId}` : formatBytes(image.size);
      imageRow.appendChild(size);

      imageRow.title = `image="${image.id}" (${formatBytes(image.size)})`
        + (image.state === "added" ? "\nAdded; written when the ribbon is applied." : "")
        + (image.state === "renamed" ? `\nRenamed from "${image.savedId}"; written when the ribbon is applied.` : "");
      this.rows.appendChild(imageRow);
    }
  }

  /** Attaches the Python cells store and its handlers (Excel host). */
  setPythonStore(store: PythonStore, handlers: ExplorerPythonHandlers): void {
    this.unsubPythonStore?.();
    this.pythonStore = store;
    this.pythonHandlers = handlers;
    this.unsubPythonStore = store.onChanged(() => this.render());
    this.render();
  }

  /** Marks the Python cell whose tab is active, opening its workbook's Python folder to show it. */
  setActivePython(project: string | null, fullName: string | null): void {
    const next = project && fullName ? { project, fullName } : null;
    if (this.activePython?.project === next?.project && this.activePython?.fullName === next?.fullName) {
      return;
    }
    this.activePython = next;
    if (next) {
      this.expandedPythonSections.add(next.project.toLowerCase());
    }
    this.render();
  }

  private pythonMatches(one: PythonCell, needle: string): boolean {
    return one.fullName.toLowerCase().includes(needle)
      || one.code.toLowerCase().includes(needle)
      || (one.shown ?? "").toLowerCase().includes(needle);
  }

  /** A workbook's Python cells: a folder, then one row per cell in the order Excel runs them. */
  private renderPythonSection(project: string, needle: string): void {
    if (!this.pythonStore?.isSupported()) {
      return;
    }
    const wb = this.pythonStore.findWorkbook(project);
    if (!wb) {
      return;
    }

    const cells = needle.length > 0 ? wb.cells.filter((one) => this.pythonMatches(one, needle)) : wb.cells;
    const isOpen = needle.length > 0 || this.expandedPythonSections.has(project.toLowerCase());

    const row = document.createElement("div");
    row.className = "tree-folder tree-py-root";
    row.dataset.pyRoot = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    row.title = `Python in Excel cells (${wb.cells.length} in ${project}, in the order Excel runs them)`;

    const chevron = document.createElement("span");
    chevron.className = `codicon codicon-chevron-${isOpen ? "down" : "right"} tree-twisty`;
    chevron.setAttribute("aria-hidden", "true");

    const glyph = document.createElement("span");
    glyph.className = "codicon codicon-code tree-py-glyph";
    glyph.setAttribute("aria-hidden", "true");

    const label = document.createElement("span");
    label.className = "tree-folder-name";
    label.textContent = "Python";

    const count = document.createElement("span");
    count.className = "tree-kind";
    count.textContent = String(wb.cells.length);

    const actions = document.createElement("span");
    actions.className = "tree-pq-actions";
    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "tree-pq-action-btn codicon codicon-add";
    addBtn.dataset.pyAdd = project;
    addBtn.title = "New Python Cell";
    addBtn.setAttribute("aria-label", `New Python cell in ${project}`);
    actions.append(addBtn);

    row.append(chevron, glyph, label, count, actions);
    this.rows.appendChild(row);

    if (!isOpen) {
      return;
    }

    if (wb.refusal) {
      // A refusal is an explanation, so it wraps.
      const refused = document.createElement("div");
      refused.className = "tree-name-refusal";
      indent(refused, 1);
      refused.textContent = wb.refusal;
      this.rows.appendChild(refused);
    }

    if (cells.length === 0 && !wb.refusal) {
      const empty = document.createElement("div");
      empty.className = "tree-pq-empty";
      indent(empty, 1);
      empty.textContent = "No Python cells yet (click + to write one)";
      this.rows.appendChild(empty);
      return;
    }

    for (const one of cells) {
      this.renderPythonRow(project, one);
    }
  }

  private renderPythonRow(project: string, one: PythonCell): void {
    const store = this.pythonStore!;
    const isActive = this.activePython !== null
      && this.activePython.project.toLowerCase() === project.toLowerCase()
      && this.activePython.fullName.toLowerCase() === one.fullName.toLowerCase();
    const isDirty = store.isDirty(project, one.fullName);
    const busy = isPythonBusy(one.shown);
    const failed = isPythonError(one.shown);

    const row = document.createElement("div");
    row.className = "tree-item tree-py-item" + (isActive ? " active" : "") + (isDirty ? " dirty" : "")
      + (busy ? " busy" : "") + (failed ? " failed" : "");
    row.dataset.pyCell = one.fullName;
    row.dataset.pyProject = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "3");
    indent(row, 1);

    const spacer = document.createElement("span");
    spacer.className = "tree-twisty empty";
    spacer.setAttribute("aria-hidden", "true");

    const icon = document.createElement("span");
    icon.className = "codicon tree-item-glyph "
      + (busy ? "codicon-sync codicon-modifier-spin" : failed ? "codicon-error" : "codicon-symbol-event");
    icon.setAttribute("aria-hidden", "true");

    const nameEl = document.createElement("span");
    nameEl.className = "tree-item-name";
    nameEl.textContent = isDirty ? `${one.address} *` : one.address;

    const sheet = document.createElement("span");
    sheet.className = "tree-kind";
    sheet.textContent = one.sheet;

    row.append(spacer, icon, nameEl, sheet);
    if (one.shown) {
      const shown = document.createElement("span");
      shown.className = "tree-kind tree-py-shown";
      shown.textContent = one.shown;
      row.appendChild(shown);
    }

    // The hover says what the row cannot: where it runs in the order, what it returns, its code.
    const code = one.code.length > 300 ? `${one.code.slice(0, 300)}...` : one.code;
    row.title = [
      `${one.fullName} (Python, runs ${ordinal(one.order)}, returns ${one.output === 0 ? "Excel values" : "a Python object"})`,
      one.shown ? `Shows: ${one.shown}` : "",
      code,
    ].filter((line) => line.length > 0).join("\n");
    this.rows.appendChild(row);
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
      for (const k of [...this.collapsedPqSections]) {
        if (!liveWbs.has(k)) this.collapsedPqSections.delete(k);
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
      this.collapsedPqSections.delete(next.project.toLowerCase());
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
  setPowerQueryCaret(project: string | null, queryName: string | null, line: number, stepName: string | null): void {
    const next = project && queryName && stepName ? { project, queryName, name: stepName, line } : null;
    const same = (this.currentPqStep === null && next === null)
      || (this.currentPqStep !== null && next !== null
        && this.currentPqStep.project.toLowerCase() === next.project.toLowerCase()
        && this.currentPqStep.queryName.toLowerCase() === next.queryName.toLowerCase()
        && this.currentPqStep.name === next.name
        && this.currentPqStep.line === next.line);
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

    const filteredQueries = needle.length > 0
      ? wb.queries.filter((q) => {
          const groupName = q.groupId ? (groupNameById.get(q.groupId) ?? "") : "";
          const loadBadge = loadTargetBadge(q.connection);
          const loadLabel = loadTargetLabel(q.connection);
          return q.name.toLowerCase().includes(needle)
            || q.description.toLowerCase().includes(needle)
            || groupName.toLowerCase().includes(needle)
            || loadBadge.toLowerCase().includes(needle)
            || loadLabel.toLowerCase().includes(needle);
        })
      : wb.queries;

    const sort = currentSettings().explorerSort;
    const sortPq = (list: readonly PowerQueryItem[]): PowerQueryItem[] => {
      if (sort === "name") {
        return [...list].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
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
        return [...list].sort((a, b) => rankOf(a) - rankOf(b) || a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
      }
      return [...list];
    };
    const queries = sortPq(filteredQueries);
    const isOpen = needle.length > 0 || !this.collapsedPqSections.has(project.toLowerCase());

    const row = document.createElement("div");
    row.className = "tree-folder tree-pq-root";
    row.dataset.pqRoot = project;
    row.tabIndex = 0;
    row.setAttribute("role", "treeitem");
    row.setAttribute("aria-level", "2");
    row.setAttribute("aria-expanded", String(isOpen));
    row.title = `Power Query (${wb.queries.length} quer${wb.queries.length === 1 ? "y" : "ies"} in ${project})`;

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
    modalBtn.title = "Open Power Query Explorer & Editor";
    modalBtn.setAttribute("aria-label", `Open Power Query Explorer for ${project}`);

    const addBtn = document.createElement("button");
    addBtn.type = "button";
    addBtn.className = "tree-pq-action-btn codicon codicon-add";
    addBtn.dataset.pqAdd = project;
    addBtn.title = "New Power Query";
    addBtn.setAttribute("aria-label", `New Power Query in ${project}`);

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
      empty.textContent = "No queries yet (click + to create)";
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
    const groupById = new Map<string, PowerQueryGroup>();
    const childrenByParent = new Map<string, PowerQueryGroup[]>();
    for (const g of wb.groups) {
      groupById.set(g.id, g);
    }
    for (const g of wb.groups) {
      const parentKey = g.parentId && groupById.has(g.parentId) ? g.parentId : "";
      let list = childrenByParent.get(parentKey);
      if (!list) {
        list = [];
        childrenByParent.set(parentKey, list);
      }
      list.push(g);
    }

    const queriesByGroup = new Map<string, PowerQueryItem[]>();
    for (const q of queries) {
      const gid = q.groupId && groupById.has(q.groupId) ? q.groupId : "";
      let list = queriesByGroup.get(gid);
      if (!list) {
        list = [];
        queriesByGroup.set(gid, list);
      }
      list.push(q);
    }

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
    row.className = "tree-item tree-pq-item" + (isActive ? " active" : "") + (isDirty ? " dirty" : "");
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
      const isCurrentStep = this.currentPqStep !== null
        && this.currentPqStep.project.toLowerCase() === project.toLowerCase()
        && this.currentPqStep.queryName.toLowerCase() === q.name.toLowerCase()
        && this.currentPqStep.name === step.name
        && this.currentPqStep.line === step.line;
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
export function componentOrder(a: ExplorerComponent, b: ExplorerComponent): number {
  const left = kindMeta(a.kind);
  const right = kindMeta(b.kind);
  if (left.order !== right.order) {
    return left.order - right.order;
  }
  return a.name.localeCompare(b.name, undefined, { sensitivity: "base" });
}

/** Module comparator for the active explorer sort setting. */
export function moduleOrder(sort: ExplorerSort): (a: ExplorerComponent, b: ExplorerComponent) => number {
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
  return folder.modules.length + folder.folders.reduce((sum, child) => sum + countModules(child), 0);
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
  return `${before.length} -> ${after.length} chars, first diff at ${at}:`
    + ` was "${window(before)}" now "${window(after)}"`;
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
