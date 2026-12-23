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

import {
  closeColourPicker,
  colourPickerState,
  onColourPickerClosed,
  openColourPicker,
} from "./colourpicker.js";
import {
  dismissPopups,
  registerPopupDisposer,
  showContextMenu,
  type ContextMenuItem,
} from "./contextmenu.js";
import {
  ComponentKind,
  Explorer,
  problemCountKey,
  type ExplorerPowerQueryHandlers,
  type ExplorerProcedure,
  type ExplorerProject,
  type ExplorerSort,
  type ExplorerView,
} from "./explorer.js";
import type { PowerQueryStore } from "./powerquery/pqStore.js";
import { ImmediateEntry } from "./immediateentry.js";
import { insertBufferResult, insertPlainNewline, prepareLineExecution } from "./immediatebuffer.js";
import { Menubar, type MenuItem } from "./menubar.js";
import { openModal, registerModalBeforeOpen } from "./modal.js";
import { positionAnchoredPopup } from "./popupPosition.js";
import { OutlinePane } from "./outlinepane.js";
import { PanelDocks, type PanelSeat } from "./paneldocks.js";
import { ScopeSelect, type ScopeEntry } from "./scopeselect.js";
import { getActiveUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { translateStaticShellDom } from "./staticDomI18n.js";
import type { PaneVisibilityControl } from "./settingsdialog.js";
import { describeProcedure, type ProcedureRange } from "./procedureat.js";
import { currentSettings, onSettingsApplied } from "./settings.js";
import {
  buildToolbar,
  closeGroupIfDisabled,
  openToolbarGroup,
  pressGroupedCommand,
  toolbarEntries,
  type ToolbarCommand,
} from "./toolbar.js";

type FindingSeverity = "error" | "warning" | "info" | "hint";

const NAME_COLLATOR = new Intl.Collator(undefined, { sensitivity: "base" });

function findingsEqual(left: readonly ShellFinding[], right: readonly ShellFinding[]): boolean {
  if (left.length !== right.length) {
    return false;
  }
  for (let i = 0; i < left.length; i++) {
    const a = left[i]!;
    const b = right[i]!;
    if (
      a.severity !== b.severity ||
      (a.project ?? "") !== (b.project ?? "") ||
      (a.face ?? "") !== (b.face ?? "") ||
      a.module !== b.module ||
      a.line !== b.line ||
      a.column !== b.column ||
      (a.code ?? "") !== (b.code ?? "") ||
      a.message !== b.message
    ) {
      return false;
    }
  }
  return true;
}

export interface ShellFinding {
  module: string;
  code?: string;
  message: string;
  severity: FindingSeverity;
  line: number;
  column: number;
  /** The project the module belongs to, when the host could say. */
  project?: string | null;
  /** Optional document face (e.g. "pq" for Power Query M findings). */
  face?: string;
}

export interface ShellProperty {
  name: string;
  value: string;
  /** Whether an edit will be attempted. The host can still refuse one, and says so. */
  writable: boolean;
  /** True and False rather than free text. */
  boolean: boolean;
  /** The values the type library named for this property - an enum's members, spelled the way
   * the developer writes them. Offered as a dropdown beside a field that still takes typing. */
  options?: string[];
  /** A colour property's value as CSS, system colours already resolved by the host: what the
   * swatch paints and what the picker opens on. */
  swatch?: string;
  /** True for a PICTURE row, which is chosen from a file rather than typed: the row shows what
   * it holds, a thumbnail of it, and the two gestures a picture has - Browse and Clear. */
  picture?: boolean;
  /** The picture itself as a data URI, for the thumbnail. Absent when the row holds nothing, or
   * holds something the host cannot turn into pixels - a metafile is a drawing, not a bitmap. */
  preview?: string;
}

interface ShellHandlers {
  /** The developer picked a module. The tree names the project; the tab strip cannot yet. */
  activateModule(name: string, project?: string): void;
  /** The developer pressed the explorer's other layout tab: a settings change, echoed back. */
  changeView(view: ExplorerView): void;
  /** The developer picked another member order in the explorer's header. */
  changeSort(sort: ExplorerSort): void;
  /** The developer asked for a form's designer tab - markup beside the visual form. */
  openDesigner(name: string, project?: string): void;
  /** The developer picked a finding or a procedure, and wants to be taken to it. */
  navigate(
    module: string,
    line: number,
    column: number,
    selectLine?: boolean,
    project?: string,
    face?: string,
  ): void;
  /**
   * A tree row is being dragged toward the editor: a module, or a procedure with its line.
   * The workspace runs the gesture; `became` says the press turned into a real drag.
   */
  dragFromTree(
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
  dragProjectFromTree?: (project: string, start: PointerEvent, became: () => void) => void;
  openReferenceMap?: (project?: string) => void;
  /** The panel was shown or hidden, so the editor has to re-measure. */
  layoutChanged(): void;
  /** A toolbar command was chosen. */
  command(command: ToolbarCommand): void;
  /** Whether an editor command exists in this build. Buttons for missing ones are not drawn. */
  commandAvailable(command: ToolbarCommand): boolean;
  /** The developer pinned, unpinned, or reordered commands in the custom toolbar tray (#463). */
  pinnedCommandsChanged(next: string[]): void;
  /** The developer asked to suppress one finding inline, from the problems pane's menu. */
  suppressFinding(module: string, project: string | null, line: number, code: string): void;
  /**
   * The quick fixes a finding offers, each with the act of applying it - what the lightbulb shows
   * at the squiggle, for the Problems pane's menu. Null when the page holds no text for the module,
   * which is when there is nothing to compute offsets against.
   */
  quickFixesFor(
    module: string,
    project: string | null,
    line: number,
    column: number,
    face?: string,
  ): Promise<{ title: string; run: () => void }[] | null>;
  /** Goes to the finding and opens the editor's own quick-fix menu there. */
  quickFixAt(
    module: string,
    project: string | null,
    line: number,
    column: number,
    face?: string,
  ): void;
  /** The developer asked to turn one analyzer rule off machine-wide, from the same menu. */
  turnOffRule(code: string): void;
  /** Whether the analyzer permits turning this rule off - the menu leaves the item out otherwise. */
  canTurnOffRule(code: string): boolean;
  /** Whether an inline suppression makes sense for this code - false for the directive rule itself. */
  canSuppressRule(code: string): boolean;
  /** The developer asked for the analyzer rules dialog, focused on one rule when named. */
  openAnalysisRules(focusCode?: string): void;
  /** The developer entered a line in the Immediate panel. */
  evaluate(text: string): void;
  /** The developer expands or collapses an object in the Locals panel. */
  toggleLocal(index: number, expression: string, depth: number, context: string | null): void;
  /** Which panel is showing, and whether the panel is open at all. */
  panelChanged(name: string, open: boolean): void;
  /** The developer selected a component in the explorer without opening it. */
  selectComponent(name: string, project?: string | null): void;
  /** Hides Explorer diagnostic problem count badges via the badge context menu (#470). */
  hideExplorerProblemBadges?(): void;
  /** Toggles Immediate pane free-edit single-buffer mode (#471). */
  toggleImmediateFreeEdit?(enabled: boolean): void;
  /** The developer renamed a module, and everything that names it follows. */
  renameModule(name: string, project: string | null, newName: string): void;
  /** The developer opened a menu; the host is asked for its items. [] is the bar itself. */
  menuRequest(path: number[]): void;
  /** The developer chose a menu item, named by its position chain. */
  menuExecute(path: number[]): void;
  /** Every menu closed, so focus belongs to the editor again. */
  menuClosed(): void;
  /** The developer edited a property of the shown component. */
  editProperty(component: string, name: string, value: string): void;
  /** The developer pressed Browse on a picture row. The HOST raises the file dialog, because a
   * page cannot hand back a path, and writes the property with whatever they chose. */
  pickPicture(component: string, name: string): void;
  /** The developer closed a module's tab, however they did it; the project when known. The
   * action carries their answer to the unsaved-changes question - "save" or "discard" - and
   * is absent on the plain close the host checks. */
  closeModule(name: string, project?: string, action?: string): void;
  /** The developer asked for a new component: 1 module, 2 class module, 3 form. */
  insertComponent(kind: number, project?: string): void;
  /** The developer confirmed removing a component; the project when the tree could say which. */
  removeComponent(name: string, project?: string, exportFirst?: boolean): void;
  /** The developer asked to export a single component to disk (#453). */
  exportComponent(name: string, project?: string): void;
  /** A module's procedures, for its unfolded node in the tree; null when no answer came. */
  requestOutline(module: string, project?: string): Promise<ExplorerProcedure[] | null>;
  /** A line for the host's log, from the corners only the log's data cadence explains. */
  trace(text: string): void;
  /** The Tests pane came forward; it rediscovers so the tree matches the code as it stands. */
  testsShown(): void;
  /** The Changes pane came forward; it reads the change log, which it does at no other time. */
  changesShown(): void;
  /** The Source Control pane came forward; it re-reads the repository's status. */
  scmShown(): void;
  /** The Tags pane came forward; it ensures project tags are loaded. */
  tagsShown(): void;
  /** The Outline pane came forward; it refreshes symbols for the active module. */
  outlineShown(): void;
  /** Return keyboard focus to the active code editor. */
  focusEditor?(): void;
  /** Open Monaco's Go to Line widget on the active code editor. */
  goToLine?(): void;
}

const SEVERITY_MARK: Record<FindingSeverity, string> = {
  error: "x",
  warning: "!",
  info: "i",
  hint: "i",
};

/** One tab: the module, the project it belongs to, and optional non-code face. */
interface TabIdentity {
  name: string;
  project: string | null;
  face?: string;
  /** Set for a question the PAGE is asking on its own behalf - a designer tab's unapplied
   * edits - where the answer goes back to the caller rather than to the host's held close. */
  answer?: (chosen: "save" | "discard") => void;
}

/** The identity two tabs are the same by. Case-insensitive, the way the host compares names. */
function tabKey(tab: TabIdentity): string {
  return `${(tab.project ?? "").toLowerCase()}\0${tab.name.toLowerCase()}\0${(tab.face ?? "").toLowerCase()}`;
}

/** What to call a component in a sentence. Falls back to the word that is true of all of them. */
function kindWord(kind: number): string {
  switch (kind) {
    case ComponentKind.StandardModule:
      return "module";
    case ComponentKind.ClassModule:
      return "class module";
    case ComponentKind.Form:
      return "form";
    case ComponentKind.ActiveXDesigner:
      return "designer";
    default:
      return "component";
  }
}

/** Severity order for sorting, worst first. */
/**
 * How many problem rows the pane will draw at once. Not a limit on what is FOUND - the counts,
 * the badges, the squiggles and the tree keep the whole picture - only on what is built into
 * the DOM, because a list past a few hundred rows is navigated by narrowing rather than by
 * scrolling.
 */
const PROBLEMS_DRAWN_AT_MOST = 500;

const SEVERITY_RANK: Record<FindingSeverity, number> = {
  error: 0,
  warning: 1,
  info: 2,
  hint: 3,
};

/** The Error List's groups: errors, warnings, and everything informational. */
type SeverityGroup = "errors" | "warnings" | "messages";

function severityGroup(severity: FindingSeverity): SeverityGroup {
  switch (severity) {
    case "error":
      return "errors";
    case "warning":
      return "warnings";
    default:
      return "messages";
  }
}

export class Shell {
  private readonly handlers: ShellHandlers;
  private readonly shell: HTMLElement;
  private readonly panelList: HTMLElement;

  /** Counts the Problems menus asked for and the presses since, so a late one knows it is late. */
  private problemMenuAsked = 0;
  private readonly problemsFilters: HTMLElement;

  /** Which module's problems the list shows: everything, the active tab's, or one named. */
  private readonly problemsScope: ScopeSelect;
  private problemsFilterText = "";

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

  /** Which severity groups the problems list shows. All on until the developer says otherwise. */
  private readonly severityFilters: Record<SeverityGroup, boolean> = {
    errors: true,
    warnings: true,
    messages: true,
  };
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
  private readonly problemsBody: HTMLElement;
  private readonly immediateBody: HTMLElement;
  private readonly immediateLog: HTMLElement;
  private readonly immediateBuffer: HTMLTextAreaElement;
  private readonly immediateModeToggle: HTMLButtonElement | null;
  private readonly immediatePrompt: HTMLElement | null;
  private readonly immediateInputHost: HTMLElement | null;
  private readonly immediateFreeHint: HTMLElement | null;
  private immediateFreeEdit = false;
  private immediateBufferPendingOffset: number | null = null;
  /** The entry line: a one-line code editor, with the code window's completions (#97). */
  readonly immediateInput: ImmediateEntry;
  private readonly localsBody: HTMLElement;
  private readonly watchBody: HTMLElement;
  private readonly watchTable: HTMLElement;
  private readonly toolbarRoot: HTMLElement;
  private readonly localsContext: HTMLElement;
  private readonly localsTable: HTMLElement;

  /** Lines entered in the Immediate panel, newest last, walked with the arrow keys. */

  /** True between submitting a line and its first answer, when focus belongs back at the prompt. */
  private immediateAwaitingResult = false;
  private immediateScrollQueued = false;
  private lastLocalsSignature: string | null = null;
  private lastWatchesSignature: string | null = null;
  private lastLocalsState: {
    stopped: boolean;
    context: string | null;
    rows: {
      expression: string;
      value: string;
      kind: string;
      depth?: number;
      expandable?: boolean;
      expanded?: boolean;
      nativeIndex?: number;
    }[];
  } = { stopped: false, context: null, rows: [] };
  private lastWatchesState: {
    stopped: boolean;
    rows: { expression: string; value: string; kind: string; context: string }[];
  } = { stopped: false, rows: [] };
  private lastPositionState: {
    line: number;
    column: number;
    selectedChars: number;
    selectedLines: number;
    rawColumn?: number;
  } | null = null;
  private debugMode = "design";
  private powerQueryAvailable = true;

  private vbaFindings: ShellFinding[] = [];
  private pqFindings: ShellFinding[] = [];
  private findings: ShellFinding[] = [];

  /** Closes the host is holding for an answer about unsaved changes, asked one at a time. */
  private readonly closeConfirms: TabIdentity[] = [];

  /** The close currently being asked about, so a repeated Ctrl+W does not ask twice. */
  private askedCloseConfirm: TabIdentity | null = null;

  private readonly propertiesList: HTMLElement;
  private readonly propertiesFilter: HTMLInputElement;
  private propertiesFilterText = "";
  /** Closes each option list the pane is showing; emptied with the rows on every render. */
  private readonly optionListClosers: (() => void)[] = [];
  private readonly propertiesObject: HTMLElement;
  private propertiesComponent = "";
  private propertiesKind = "";
  private properties: ShellProperty[] = [];
  /** Serialized snapshot of the last rendered Properties panel so identical republishes skip DOM teardown. */
  private propertiesKey = "";
  /** The component name last painted in the Properties panel, to preserve scrollTop across edits. */
  private propertiesPaintedComponent = "";

  /** Bumped every time the HOST republishes the panel. See setProperties. */
  private propertiesRound = 0;

  /** A republish that arrived while a colour picker, options list, or input was active. */
  private propertiesDeferred = false;
  private lastCommittedProperty: { component: string; name: string; value: string } | null = null;
  private findingsRevision = 0;
  private projectsRevision = 0;
  private panelCollatorLang = "";
  private panelCollator = NAME_COLLATOR;
  private cachedProblemScopesKey: string | null = null;

  constructor(root: HTMLElement, handlers: ShellHandlers) {
    this.handlers = handlers;

    this.shell = root.querySelector("#shell") as HTMLElement;
    this.statusProblems = root.querySelector("#status-problems") as HTMLElement;
    this.statusPosition = root.querySelector("#status-position") as HTMLElement;
    this.statusModule = root.querySelector("#status-module") as HTMLElement;
    this.statusProcedure = root.querySelector("#status-procedure") as HTMLElement;
    this.statusNotice = root.querySelector("#status-notice") as HTMLElement;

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
          run: () => this.beginRename(mod, proj),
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
        context: (name, kind, x, y, project) => this.componentMenu(name, kind, x, y, project),
        badgeContext: (x, y) =>
          showContextMenu(x, y, [
            {
              label: uiT("ui.vbide.settings.explorerHideProblemBadges.label"),
              run: () => handlers.hideExplorerProblemBadges?.(),
            },
          ]),
        projectContext: (project, x, y) => this.projectMenu(project, x, y),
        projectAdd: (project, x, y) => showContextMenu(x, y, this.newComponentItems(project)),
        unlockProject: (project) => this.hostCommand("unlockProject", project),
        outline: (module, project) => handlers.requestOutline(module, project),
        openProcedure: (module, line, project) => handlers.navigate(module, line, 1, true, project),
        openDesigner: (module, project) => handlers.openDesigner(module, project),
        dragRow: (payload, start, became) => handlers.dragFromTree(payload, start, became),
        dragProject: (project, start, became) =>
          handlers.dragProjectFromTree?.(project, start, became),
        trace: (text) => handlers.trace(text),
      },
      root.querySelector("#explorer-views") as HTMLElement | null,
    );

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

    const closeOptionLists = (): void => {
      for (const close of this.optionListClosers) {
        close();
      }
    };

    this.propertiesList = root.querySelector("#properties-list") as HTMLElement;
    this.propertiesList.addEventListener(
      "scroll",
      () => {
        closeColourPicker();
        closeOptionLists();
      },
      { passive: true },
    );
    this.propertiesList.addEventListener("focusout", (event) => {
      const next = event.relatedTarget;
      if (next instanceof HTMLInputElement && this.propertiesList.contains(next)) {
        return;
      }
      queueMicrotask(() => this.flushDeferredProperties());
    });
    window.addEventListener("blur", closeOptionLists);
    window.addEventListener("resize", closeOptionLists);
    registerPopupDisposer("prop-options", closeOptionLists);
    registerModalBeforeOpen(closeOptionLists);

    // The republish a colour picker held back paints the moment the picker closes - by a
    // pick, an Escape, a click outside, or the scroll underneath - so the panel never shows
    // rows the host has since replaced.
    onColourPickerClosed(() => this.flushDeferredProperties());
    this.propertiesObject = root.querySelector("#properties-object") as HTMLElement;
    this.propertiesFilter = root.querySelector("#properties-filter") as HTMLInputElement;

    this.propertiesFilter.addEventListener("input", () => {
      this.propertiesFilterText = this.propertiesFilter.value;
      this.renderProperties();
    });
    this.propertiesFilter.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        if (this.propertiesFilter.value.length > 0) {
          this.propertiesFilter.value = "";
          this.propertiesFilterText = "";
          this.renderProperties();
        } else {
          handlers.focusEditor?.();
        }
      } else if (event.key === "Enter" || event.key === "ArrowDown") {
        const first = this.propertiesList.querySelector<HTMLElement>(".prop-value");
        if (first) {
          event.preventDefault();
          first.focus();
        }
      }
    });

    this.propertiesList.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>(".prop-row");
      const propName = row?.dataset.property;
      if (!row || !propName) {
        return;
      }
      const prop = this.properties.find((one) => one.name === propName);
      if (!prop) {
        return;
      }
      event.preventDefault();
      showContextMenu(event.clientX, event.clientY, [
        {
          label: "Copy Value",
          run: () => {
            void navigator.clipboard?.writeText(prop.value).catch(() => {});
          },
        },
        {
          label: "Copy Name = Value",
          run: () => {
            void navigator.clipboard?.writeText(`${prop.name} = ${prop.value}`).catch(() => {});
          },
        },
      ]);
    });

    this.toolbarRoot = root.querySelector("#toolbar") as HTMLElement;
    this.rebuildToolbar();
    this.panelList = root.querySelector("#panel-list") as HTMLElement;
    this.problemsFilters = root.querySelector("#problems-filters") as HTMLElement;

    // The severity toggles: each shows its count always and filters the list when pressed out,
    // the way the studio's Error List reads. State lives here, pressed-ness on the button.
    // Ctrl+click SOLOS a group - only it shows - and soloing the solo brings everything back,
    // the same gesture the Tests pane's filters take.
    this.problemsFilters.addEventListener("click", (event) => {
      const button = (event.target as HTMLElement).closest(
        "[data-severity-filter]",
      ) as HTMLElement | null;
      const group = button?.dataset.severityFilter as SeverityGroup | undefined;
      if (!button || !group) {
        return;
      }

      const groups = Object.keys(this.severityFilters) as SeverityGroup[];
      if (event.ctrlKey || event.metaKey) {
        const alreadySolo =
          this.severityFilters[group] &&
          groups.every((other) => other === group || !this.severityFilters[other]);
        for (const other of groups) {
          this.severityFilters[other] = alreadySolo || other === group;
        }
      } else {
        this.severityFilters[group] = !this.severityFilters[group];
      }

      for (const other of groups) {
        this.problemsFilters
          .querySelector(`[data-severity-filter="${other}"]`)
          ?.setAttribute("aria-pressed", String(this.severityFilters[other]));
      }

      this.renderPanel();
    });

    // The scope selector, at the row's right: the severity toggles say WHICH KIND, this says
    // WHOSE. It sits beside them rather than in a menu because narrowing to the module being
    // worked on is a per-minute gesture, not a setting.
    this.problemsScope = new ScopeSelect(
      "problems-scope",
      () => uiT("ui.vbide.problems.scopeAria"),
      () => uiT("ui.vbide.problems.scopeNoun"),
      () => this.renderPanel(),
    );
    const problemsFilter = document.createElement("input");
    problemsFilter.id = "problems-text-filter";
    problemsFilter.type = "search";
    problemsFilter.className = "problems-text-filter";
    problemsFilter.placeholder = uiT("ui.vbide.problems.textFilterPlaceholder");
    problemsFilter.setAttribute("aria-label", uiT("ui.vbide.problems.textFilterAria"));
    problemsFilter.addEventListener("input", () => {
      this.problemsFilterText = problemsFilter.value.trim().toLowerCase();
      this.renderPanel();
    });
    problemsFilter.addEventListener("keydown", (event) => {
      if (event.key === "Escape" && problemsFilter.value.length > 0) {
        event.preventDefault();
        problemsFilter.value = "";
        this.problemsFilterText = "";
        this.renderPanel();
      } else if (event.key === "ArrowDown") {
        const first = this.panelList.querySelector<HTMLElement>(".row[data-line]");
        if (first) {
          event.preventDefault();
          first.focus();
        }
      }
    });
    this.problemsFilters.append(problemsFilter, this.problemsScope.element);

    this.problemsBody = root.querySelector("#panel-list") as HTMLElement;
    this.immediateBody = root.querySelector("#immediate") as HTMLElement;
    this.immediateLog = root.querySelector("#immediate-log") as HTMLElement;
    this.immediateBuffer = root.querySelector("#immediate-buffer") as HTMLTextAreaElement;
    this.immediateModeToggle = root.querySelector(
      "#immediate-mode-toggle",
    ) as HTMLButtonElement | null;
    this.immediatePrompt = root.querySelector("#immediate-prompt") as HTMLElement | null;
    this.immediateInputHost = root.querySelector("#immediate-input") as HTMLElement | null;
    this.immediateFreeHint = root.querySelector("#immediate-free-hint") as HTMLElement | null;
    this.immediateInput = new ImmediateEntry(
      root.querySelector("#immediate-input") as HTMLElement,
      (text) => this.submitImmediate(text),
      () => this.clearImmediate(),
      () => handlers.focusEditor?.(),
      () => this.toggleImmediateFocus(),
    );

    this.immediateBuffer.addEventListener("keydown", (event) => {
      if (event.ctrlKey && !event.altKey && !event.shiftKey && event.code === "KeyG") {
        event.preventDefault();
        event.stopPropagation();
        this.toggleImmediateFocus();
        return;
      }
      if (event.ctrlKey && !event.altKey && !event.shiftKey && event.code === "KeyK") {
        event.preventDefault();
        event.stopPropagation();
        this.clearImmediate();
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        handlers.focusEditor?.();
        return;
      }
      if (event.key === "Enter") {
        if (event.ctrlKey) {
          event.preventDefault();
          const res = insertPlainNewline(
            this.immediateBuffer.value,
            this.immediateBuffer.selectionStart,
            this.immediateBuffer.selectionEnd,
          );
          this.immediateBuffer.value = res.nextValue;
          this.immediateBuffer.setSelectionRange(res.nextCaret, res.nextCaret);
          return;
        }
        if (!event.shiftKey && !event.altKey) {
          const prep = prepareLineExecution(
            this.immediateBuffer.value,
            this.immediateBuffer.selectionStart,
          );
          if (prep !== null) {
            event.preventDefault();
            this.immediateBuffer.value = prep.nextValue;
            this.immediateBuffer.setSelectionRange(prep.resultOffset, prep.resultOffset);
            this.immediateBufferPendingOffset = prep.resultOffset;
            this.immediateAwaitingResult = true;
            this.handlers.evaluate(prep.command);
          }
        }
      }
    });

    this.immediateModeToggle?.addEventListener("click", () => {
      const next = !this.immediateFreeEdit;
      this.applyImmediateFreeEditMode(next);
      this.handlers.toggleImmediateFreeEdit?.(next);
      this.focusImmediate();
    });
    this.applyImmediateFreeEditMode(currentSettings().immediateFreeEditMode);
    onSettingsApplied((next) => {
      if (next.immediateFreeEditMode !== this.immediateFreeEdit) {
        this.applyImmediateFreeEditMode(next.immediateFreeEditMode);
      }
    });
    this.localsBody = root.querySelector("#locals") as HTMLElement;
    this.watchBody = root.querySelector("#watch") as HTMLElement;
    this.watchTable = root.querySelector("#watch-table") as HTMLElement;
    this.localsContext = root.querySelector("#locals-context") as HTMLElement;
    this.localsTable = root.querySelector("#locals-table") as HTMLElement;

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
        root.querySelector("#properties-object") as HTMLElement,
        this.propertiesFilter,
        this.propertiesList,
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
        [this.problemsFilters, this.problemsBody],
        () => this.renderPanel(),
      ),
      seat("immediate", uiT("ui.vbide.pane.immediate"), [this.immediateBody], () => {
        this.immediateInput.focus();
        this.immediateLog.scrollTop = this.immediateLog.scrollHeight;
      }),
      seat("locals", uiT("ui.vbide.pane.locals"), [this.localsBody]),
      seat("watch", uiT("ui.vbide.pane.watch"), [this.watchBody]),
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
      },
    );

    this.installWatchActions(root);
    this.setLocals(false, null, []);

    this.panelList.addEventListener("click", (event) => {
      const row = (event.target as HTMLElement).closest("[data-line]") as HTMLElement | null;
      this.goTo(row);
    });

    this.panelList.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest("[data-line]") as HTMLElement | null;
      if (!row) {
        return;
      }

      event.preventDefault();
      const message = row.querySelector(".message")?.textContent ?? "";

      /*
       * A PROBLEMS row carries its finding's code, and the code is what earns the extra items:
       * the locals and watch panels share this list element, and their rows get the plain menu.
       *
       * Two scopes on purpose, named so the difference is legible in the menu itself: the inline
       * suppression is a comment that travels with the code, the machine-wide switch is this
       * user's settings file. The third item opens the dialog focused on the rule, for reading
       * what the rule IS before deciding which of the two to reach for.
       */
      const code = row.dataset.code ?? "";
      const module = row.dataset.moduleName ?? "";
      const line = Number(row.dataset.line ?? "0");
      const column = Number(row.dataset.column ?? "1");
      const project = row.dataset.project || null;
      const face = row.dataset.face || undefined;
      const at = { x: event.clientX, y: event.clientY };

      // The fixes are asked of the host, so the menu opens an answer later. A press or a key in
      // that time means the developer has gone on to something else, and a menu arriving at the
      // old point would land under whatever they pressed next.
      const asked = ++this.problemMenuAsked;
      const movedOn = (): void => {
        this.problemMenuAsked++;
      };
      document.addEventListener("pointerdown", movedOn, { capture: true, once: true });
      document.addEventListener("keydown", movedOn, { capture: true, once: true });

      void (async () => {
        try {
          const formattedFinding = `${module} (${line}, ${column})${code ? ` [${code}]` : ""}: ${message}`;
          const items: ContextMenuItem[] = [
            { label: uiT("ui.vbide.common.goTo"), run: () => this.goTo(row) },
            {
              label: uiT("ui.vbide.problems.copyMessage"),
              run: () => {
                void navigator.clipboard?.writeText(message).catch(() => {});
              },
            },
            {
              label: uiT("ui.vbide.problems.copyFinding"),
              run: () => {
                void navigator.clipboard?.writeText(formattedFinding).catch(() => {});
              },
            },
            {
              label: uiT("ui.vbide.problems.copyAllVisible"),
              run: () => {
                const all = [...this.panelList.querySelectorAll<HTMLElement>(".row[data-line]")]
                  .map((r) => {
                    const m = r.dataset.moduleName ?? "";
                    const l = r.dataset.line ?? "1";
                    const c = r.dataset.column ?? "1";
                    const rc = r.dataset.code ?? "";
                    const msg = r.querySelector(".message")?.textContent ?? "";
                    return `${m} (${l}, ${c})${rc ? ` [${rc}]` : ""}: ${msg}`;
                  })
                  .join("\n");
                if (all) {
                  void navigator.clipboard?.writeText(all).catch(() => {});
                }
              },
            },
          ];

          if (code.length > 0 && module.length > 0 && line >= 1 && face === "pq") {
            try {
              const fixes = await this.handlers.quickFixesFor(module, project, line, column, face);
              if (fixes && fixes.length > 0) {
                items.push({});
                for (const fix of fixes) {
                  items.push({ label: fix.title, run: fix.run });
                }
              }
            } catch {
              // Omit quick fixes if lookup failed, and still show the rest of the menu.
            }
          } else if (code.length > 0 && module.length > 0 && line >= 1 && face !== "pq") {
            items.push({});

            // THE FINDING'S OWN FIXES, the ones the lightbulb offers at its squiggle, so the pane is
            // a place to fix from and not only to look from (the owner, 2026-09-05: "missing on
            // right click here too?"). Asked of the host for the finding's module, which need not
            // be the shown one. A module the page holds no text for gets the one item that goes
            // there and opens the editor's own menu, since there is nothing here to place a fix on.
            try {
              const fixes = await this.handlers.quickFixesFor(module, project, line, column, face);
              if (fixes === null) {
                items.push({
                  label: uiT("ui.vbide.problems.quickFixMenu"),
                  run: () => this.handlers.quickFixAt(module, project, line, column, face),
                });
                items.push({});
              } else if (fixes.length > 0) {
                for (const fix of fixes) {
                  items.push({ label: fix.title, run: fix.run });
                }
                items.push({});
              }
            } catch {
              // Omit quick fixes if the host/engine request failed, and still show the rest of the menu.
            }

            // CURATED, the way every menu in this product is: an entry that can never apply to this
            // finding is left out rather than shown disabled. The directive rule's own findings take
            // no suppression comment, and a rule the analyzer will not allow off has no machine-wide
            // switch to offer - the dialog's Always-on section is where that fact lives.
            if (this.handlers.canSuppressRule(code)) {
              items.push({
                label: uiT("ui.vbide.problems.suppressInlineMenu", { code }),
                run: () => this.handlers.suppressFinding(module, project, line, code),
              });
            }

            if (this.handlers.canTurnOffRule(code)) {
              items.push({
                label: uiT("ui.vbide.problems.turnOffRuleMenu", { code }),
                run: () => this.handlers.turnOffRule(code),
              });
            }

            items.push({
              label: uiT("ui.vbide.problems.analyzerRulesMenu"),
              run: () => this.handlers.openAnalysisRules(code),
            });
          }

          if (asked !== this.problemMenuAsked) {
            return;
          }

          showContextMenu(at.x, at.y, items);
        } finally {
          document.removeEventListener("pointerdown", movedOn, { capture: true });
          document.removeEventListener("keydown", movedOn, { capture: true });
        }
      })();
    });

    // Ctrl+A inside the Immediate log selects only the Immediate output instead of the whole page (#491).
    const selectAllImmediateLog = (event: KeyboardEvent): void => {
      if (!event.ctrlKey || event.altKey || event.shiftKey || event.code !== "KeyA") {
        return;
      }
      if (this.immediateFreeEdit) {
        return;
      }
      const target = event.target as HTMLElement | null;
      if (target?.closest("#immediate-input") || target === this.immediateBuffer) {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      const range = document.createRange();
      range.selectNodeContents(this.immediateLog);
      const sel = window.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(range);
    };
    this.immediateBody.addEventListener("keydown", selectAllImmediateLog);

    // Contain mouse drag-selection started inside #immediate-log so dragging past the edges
    // cannot select panel tabs, Explorer, or the code editor (#491).
    const endImmediateDragSelect = (): void => {
      document.documentElement.classList.remove("selecting-immediate");
    };
    this.immediateLog.addEventListener("mousedown", (event) => {
      if (event.button !== 0) {
        return;
      }
      document.documentElement.classList.add("selecting-immediate");
      window.addEventListener("mouseup", endImmediateDragSelect, { once: true });
      window.addEventListener("blur", endImmediateDragSelect, { once: true });
    });

    this.immediateLog.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      const lineEl = (event.target as HTMLElement).closest<HTMLElement>(".immediate-line");
      const lineText = lineEl?.textContent?.trim() ?? "";
      const allText = [...this.immediateLog.querySelectorAll<HTMLElement>(".immediate-line")]
        .map((el) => el.textContent ?? "")
        .join("\r\n");
      const selected = window.getSelection()?.toString() ?? "";
      const items: ContextMenuItem[] = [];
      if (
        selected.length > 0 &&
        this.immediateLog.contains(window.getSelection()?.anchorNode ?? null)
      ) {
        items.push({
          label: "Copy Selection",
          run: () => {
            void navigator.clipboard?.writeText(selected).catch(() => {});
          },
        });
      }
      if (lineText) {
        items.push({
          label: "Copy Line",
          run: () => {
            void navigator.clipboard?.writeText(lineText).catch(() => {});
          },
        });
      }
      if (allText) {
        items.push({
          label: "Copy All",
          run: () => {
            void navigator.clipboard?.writeText(allText).catch(() => {});
          },
        });
      }
      if (items.length > 0) {
        items.push({});
      }
      items.push({ label: "Clear", run: () => this.immediateLog.replaceChildren() });
      showContextMenu(event.clientX, event.clientY, items);
    });

    this.immediateLog.addEventListener("dblclick", (event) => {
      const echo = (event.target as HTMLElement).closest<HTMLElement>(".immediate-line.echo");
      if (!echo) {
        return;
      }
      const raw = (echo.textContent ?? "").replace(/^>\s*/, "").trim();
      if (raw) {
        this.immediateInput.setValue(raw);
        this.immediateInput.focus();
      }
    });

    // Right-click menus on Locals and Watch tables for copying or evaluating in Immediate.
    const installDebugTableContextMenu = (table: HTMLElement): void => {
      table.addEventListener("contextmenu", (event) => {
        const row = (event.target as HTMLElement).closest<HTMLElement>('[role="row"]');
        if (
          !row ||
          row.classList.contains("debug-head") ||
          row.classList.contains("locals-header")
        ) {
          return;
        }
        const cells = [...row.querySelectorAll<HTMLElement>('[role="cell"]')];
        const firstCell = cells[0];
        let expr = (
          firstCell?.querySelector<HTMLElement>("span:last-child")?.textContent ??
          firstCell?.textContent ??
          ""
        ).trim();
        const localPath = row.dataset.local;
        if (localPath && localPath.includes("\0")) {
          const parts = localPath
            .split("\0")
            .map((part) => part.trim())
            .filter(Boolean);
          const root = parts[0];
          if (root) {
            let qualified = root;
            for (const seg of parts.slice(1)) {
              if (seg.toLowerCase().startsWith(`${qualified.toLowerCase()}(`)) {
                qualified = seg;
              } else if (seg.startsWith("(")) {
                qualified += seg;
              } else if (/^[A-Za-z_][A-Za-z0-9_]*$/i.test(seg)) {
                qualified += `.${seg}`;
              } else {
                qualified = seg;
              }
            }
            expr = qualified;
          }
        }
        const val = cells[1]?.textContent?.trim() ?? "";
        if (!expr && !val) {
          return;
        }
        event.preventDefault();
        const items: ContextMenuItem[] = [];
        if (val) {
          items.push({
            label: uiT("ui.vbide.locals.copyValue"),
            run: () => {
              void navigator.clipboard?.writeText(val).catch(() => {});
            },
          });
        }
        if (expr) {
          items.push({
            label: uiT("ui.vbide.locals.copyExpression"),
            run: () => {
              void navigator.clipboard?.writeText(expr).catch(() => {});
            },
          });
          items.push({});
          items.push({
            label: uiT("ui.vbide.locals.evaluateInImmediate"),
            run: () => {
              this.immediateInput.setValue(`? ${expr}`);
              this.showImmediate();
            },
          });
        }
        if (items.length > 0) {
          showContextMenu(event.clientX, event.clientY, items);
        }
      });
    };
    installDebugTableContextMenu(this.localsTable);
    installDebugTableContextMenu(this.watchTable);

    // Full keyboard navigation for Locals and Watch tables.
    const installDebugTableNav = (table: HTMLElement, isWatch: boolean): void => {
      table.addEventListener("keydown", (event) => {
        const row = (event.target as HTMLElement).closest<HTMLElement>(
          '[role="row"]:not(.locals-header)',
        );
        if (!row) {
          return;
        }
        if (event.key === "Escape") {
          event.preventDefault();
          this.handlers.focusEditor?.();
          return;
        }
        if (
          (event.ctrlKey || event.metaKey) &&
          event.key.toLowerCase() === "c" &&
          !window.getSelection()?.toString().length
        ) {
          const cells = [...row.querySelectorAll<HTMLElement>('[role="cell"]')];
          const val = cells[1]?.textContent?.trim() ?? "";
          if (val) {
            event.preventDefault();
            void navigator.clipboard?.writeText(val).catch(() => {});
          }
          return;
        }
        if (!isWatch) {
          const toggle = row.querySelector<HTMLButtonElement>(".locals-toggle");
          if (toggle) {
            const expanded = toggle.getAttribute("aria-expanded") === "true";
            if (
              (event.key === "ArrowRight" && !expanded) ||
              (event.key === "ArrowLeft" && expanded) ||
              ((event.key === "Enter" || event.key === " ") && event.target === row)
            ) {
              event.preventDefault();
              toggle.click();
              return;
            }
          }
          if (event.key === "ArrowLeft") {
            const depth = Number(row.dataset.depth ?? "0");
            if (depth > 0) {
              const rows = [
                ...table.querySelectorAll<HTMLElement>('[role="row"]:not(.locals-header)'),
              ];
              const idx = rows.indexOf(row);
              for (let i = idx - 1; i >= 0; i--) {
                if (Number(rows[i]?.dataset.depth ?? "0") === depth - 1) {
                  event.preventDefault();
                  rows[i]?.focus();
                  return;
                }
              }
            }
          }
        } else if (event.key === "Enter") {
          event.preventDefault();
          this.handlers.command({ id: "editWatch", target: "host", icon: "", label: "" });
          return;
        }
        if (
          event.key !== "ArrowDown" &&
          event.key !== "ArrowUp" &&
          event.key !== "Home" &&
          event.key !== "End"
        ) {
          return;
        }
        const rows = [...table.querySelectorAll<HTMLElement>('[role="row"]:not(.locals-header)')];
        const idx = rows.indexOf(row);
        if (idx < 0 || rows.length === 0) {
          return;
        }
        event.preventDefault();
        const next =
          event.key === "Home"
            ? rows[0]
            : event.key === "End"
              ? rows[rows.length - 1]
              : event.key === "ArrowDown"
                ? rows[Math.min(rows.length - 1, idx + 1)]
                : rows[Math.max(0, idx - 1)];
        next?.focus();
      });
    };
    installDebugTableNav(this.localsTable, false);
    installDebugTableNav(this.watchTable, true);
    this.watchTable.addEventListener("dblclick", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>(
        '[role="row"]:not(.locals-header)',
      );
      if (row) {
        this.handlers.command({ id: "editWatch", target: "host", icon: "", label: "" });
      }
    });

    // The visible twin of the context menu's Clear, sitting in the entry row. It clears
    // this panel's history only; the hidden native window keeps its text, and the mirror
    // appends only what is new, so nothing cleared ever comes back on its own.
    (root.querySelector("#immediate-clear") as HTMLButtonElement).addEventListener("click", () => {
      this.clearImmediate();
      this.focusImmediate();
    });
    const copyImmediateBtn = root.querySelector("#immediate-copy") as HTMLButtonElement | null;
    if (copyImmediateBtn) {
      let copyResetTimer: ReturnType<typeof setTimeout> | null = null;
      copyImmediateBtn.addEventListener("click", () => {
        const text = this.immediateFreeEdit
          ? this.immediateBuffer.value
          : [...this.immediateLog.querySelectorAll<HTMLElement>(".immediate-line")]
              .map((el) => el.textContent ?? "")
              .join("\r\n");
        void navigator.clipboard
          ?.writeText(text)
          .then(() => {
            const icon = copyImmediateBtn.querySelector(".codicon");
            if (icon) {
              icon.classList.remove("codicon-copy");
              icon.classList.add("codicon-check");
              if (copyResetTimer !== null) clearTimeout(copyResetTimer);
              copyResetTimer = setTimeout(() => {
                icon.classList.remove("codicon-check");
                icon.classList.add("codicon-copy");
                copyResetTimer = null;
              }, 1200);
            }
          })
          .catch(() => {});
      });
    }
    const toggleNativeImmediate = (): void => {
      handlers.command({
        id: "toggleNativeImmediate",
        target: "host",
        icon: "terminal",
        label: uiT("ui.vbide.toolbar.cmd.toggleNativeImmediate"),
        labelKey: "ui.vbide.toolbar.cmd.toggleNativeImmediate",
      });
    };
    (root.querySelector("#immediate-popout") as HTMLButtonElement | null)?.addEventListener(
      "click",
      toggleNativeImmediate,
    );
    (root.querySelector("#immediate-native-close") as HTMLButtonElement | null)?.addEventListener(
      "click",
      toggleNativeImmediate,
    );

    this.panelList.addEventListener("keydown", (event) => {
      if (event.target instanceof HTMLButtonElement) {
        return;
      }
      const active =
        document.activeElement instanceof HTMLElement &&
        this.panelList.contains(document.activeElement)
          ? document.activeElement.closest<HTMLElement>(".row[data-line]")
          : null;
      if (event.key === "Escape") {
        event.preventDefault();
        handlers.focusEditor?.();
        return;
      }
      if (
        (event.ctrlKey || event.metaKey) &&
        event.key.toLowerCase() === "c" &&
        active &&
        !window.getSelection()?.toString().length
      ) {
        const m = active.dataset.moduleName ?? "";
        const l = active.dataset.line ?? "1";
        const c = active.dataset.column ?? "1";
        const rc = active.dataset.code ?? "";
        const msg = active.querySelector(".message")?.textContent ?? "";
        event.preventDefault();
        void navigator.clipboard
          ?.writeText(`${m} (${l}, ${c})${rc ? ` [${rc}]` : ""}: ${msg}`)
          .catch(() => {});
        return;
      }
      if (event.key === "Home" || event.key === "End") {
        const rows = [...this.panelList.querySelectorAll<HTMLElement>(".row[data-line]")];
        if (rows.length > 0) {
          event.preventDefault();
          (event.key === "Home" ? rows[0] : rows[rows.length - 1])?.focus();
        }
        return;
      }
      if (event.key === "ArrowDown") {
        const next = active ? active.nextElementSibling : this.panelList.firstElementChild;
        if (next instanceof HTMLElement && next.dataset.line) {
          event.preventDefault();
          next.focus();
        }
        return;
      }
      if (event.key === "ArrowUp") {
        let prev: Element | null = active ? active.previousElementSibling : null;
        if (!active) {
          const rows = this.panelList.querySelectorAll<HTMLElement>(".row[data-line]");
          prev = rows[rows.length - 1] ?? null;
        }
        if (prev instanceof HTMLElement && prev.dataset.line) {
          event.preventDefault();
          prev.focus();
        }
        return;
      }
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        this.goTo(document.activeElement as HTMLElement | null);
      }
    });
  }

  /** The panes, for the settings dialog's visibility section. */
  /** The tree itself, for the xlide api's `ui` route, which reports its state and drives it. */
  explorerTree(): Explorer {
    return this.explorer;
  }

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
    tab.dataset.sf = "xl-panel-tab";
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
  private setProblemsTabBadge(count: number): void {
    this.setTabBadge("problems", uiT("ui.vbide.pane.problems"), count);
  }

  /** A pane tab's count, the way Problems wears one; zero takes it off. */
  setTabBadge(panel: string, title: string, count: number): void {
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
    badge.textContent = String(count);
    tab.setAttribute("aria-label", uiT("ui.vbide.pane.shownCount", { title, count }));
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
      this.explorer.setActive(active, activeProject ?? undefined);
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
      this.problemsScope.setCurrent(this.currentProblemScope());
      this.renderPanel();
      this.activeModuleChanged?.(active, activeProject, nextFace);
    }
  }

  /** Replaces the project explorer's contents. */
  /** The workspace as last published, for the Object Browser. */
  currentProjects(): ExplorerProject[] {
    return this.explorer.snapshot();
  }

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
      this.immediateInput.setPlaceholder(hint[host] ?? "? 1 + 1");
    }
    this.explorer.setProjects(projects);
    this.projectsRevision += 1;

    // The problems scope offers every open file, so it follows the tree: a file opening or
    // closing changes what there is to narrow to, with or without a finding in it.
    this.renderPanel();

    // And so does the change log's, for the stronger reason: a file that has closed must stop
    // being offered at all, or the pane goes on answering about a project nobody has open.
    this.projectsChanged?.();
  }

  /** The set of open files moved. The Changes pane rebuilds its file select from it. */
  projectsChanged?: () => void;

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
    this.propertiesComponent = component;
    this.propertiesKind = kind;
    this.properties = properties;

    // Counted so a caller can tell the HOST's answer from the page's own optimistic echo. The
    // controls set the row as they post the edit, the way every responsive control does, so the
    // value being what was asked for proves only that it was asked for. This number changes when
    // the host republishes, which it does whether it applied the edit or refused it.
    this.propertiesRound += 1;

    // A republish landing while the developer is INSIDE the colour picker waits: rebuilding
    // the rows closes the picker, and the host republishes on every analysis pass, so a
    // picker being browsed vanished under the hand whenever one landed mid-choice (the
    // v0.7.0 gate caught it between "the picker is open" and the pick, 2026-08-19). The
    // freshest answer paints the moment the picker closes, by any of its ways out.
    if (colourPickerState() !== null) {
      this.propertiesDeferred = true;
      return;
    }

    const sameComponent = component !== "" && component === this.propertiesPaintedComponent;
    const activeInput =
      document.activeElement instanceof HTMLInputElement &&
      this.propertiesList.contains(document.activeElement)
        ? document.activeElement
        : null;
    const optionsOpen = this.propertiesList.querySelector(".prop-options:not([hidden])") !== null;
    if (sameComponent && (activeInput || optionsOpen)) {
      this.propertiesDeferred = true;
      this.syncPropertiesInPlace(activeInput);
      return;
    }

    const nextKey = JSON.stringify([component, kind, properties]);
    if (nextKey === this.propertiesKey) {
      return;
    }

    this.propertiesDeferred = false;
    this.propertiesKey = nextKey;
    this.renderProperties();
  }

  private flushDeferredProperties(): void {
    if (!this.propertiesDeferred || colourPickerState() !== null) {
      return;
    }
    if (
      (document.activeElement instanceof HTMLInputElement &&
        this.propertiesList.contains(document.activeElement)) ||
      this.propertiesList.querySelector(".prop-options:not([hidden])") !== null
    ) {
      return;
    }
    this.propertiesDeferred = false;
    this.propertiesKey = JSON.stringify([
      this.propertiesComponent,
      this.propertiesKind,
      this.properties,
    ]);
    this.renderProperties();
  }

  /** Updates non-focused property rows in place so a host echo never destroys the next focused input. */
  private syncPropertiesInPlace(activeInput: HTMLInputElement | null): void {
    const byName = new Map<string, ShellProperty>();
    for (const prop of this.properties) {
      byName.set(prop.name, prop);
    }
    for (const row of this.propertiesList.querySelectorAll<HTMLElement>(
      ".prop-row[data-property]",
    )) {
      const propName = row.dataset.property;
      if (!propName) {
        continue;
      }
      const latest = byName.get(propName);
      if (!latest) {
        continue;
      }
      const swatch = row.querySelector<HTMLElement>(".prop-swatch");
      if (swatch && latest.swatch) {
        swatch.style.background = latest.swatch;
      }

      const input = row.querySelector<HTMLInputElement>("input.prop-value");
      if (input) {
        if (input === activeInput) {
          // Only revert the focused input if the user has not typed past what was just committed.
          if (
            this.lastCommittedProperty &&
            this.lastCommittedProperty.component === this.propertiesComponent &&
            this.lastCommittedProperty.name === propName &&
            input.value === this.lastCommittedProperty.value &&
            latest.value !== input.value
          ) {
            input.value = latest.value;
            input.dataset.committedValue = latest.value;
            this.lastCommittedProperty = null;
          }
          continue;
        }
        input.dataset.committedValue = latest.value;
        if (input.value !== latest.value) {
          input.value = latest.value;
        }
      } else {
        const readonly = row.querySelector<HTMLElement>(".prop-value.readonly");
        if (readonly && readonly.textContent !== latest.value) {
          readonly.textContent = latest.value;
          readonly.title = latest.value;
        }
      }
    }
  }

  /** Brings the Properties pane forward wherever it is docked, and puts focus in it. */
  revealProperties(): void {
    this.docks.reveal("properties");
    this.propertiesList.querySelector<HTMLInputElement>("input")?.focus();
  }

  private renderProperties(): void {
    // Preserve scroll position when republishing the same component (for example after editing a
    // property near the bottom of a 40+ row control), and reset to top when switching objects.
    const sameComponent =
      this.propertiesComponent !== "" &&
      this.propertiesComponent === this.propertiesPaintedComponent;
    const scrollTop = sameComponent ? this.propertiesList.scrollTop : 0;
    this.propertiesPaintedComponent = this.propertiesComponent;

    // A picker belongs to a row that is about to be replaced; the host republishes on every
    // edit, so leaving one open would leave it anchored to an element nothing owns. A DEFERRED
    // republish never reaches here with one open - setProperties holds it - so this close only
    // fires for direct renders, where the selection itself moved.
    closeColourPicker();
    for (const close of this.optionListClosers) {
      close();
    }
    this.optionListClosers.length = 0;

    // The object header, naming the selection and its class the way the editor's own window does.
    // With nothing selected it says so: the header cannot be hidden, because the docks own that
    // flag on it, and a bare rule under a blank line is a panel that looks broken rather than idle.
    this.propertiesObject.replaceChildren();
    const objectName = document.createElement("span");
    objectName.className = this.propertiesComponent ? "prop-object-name" : "prop-object-none";
    objectName.dataset.sf = this.propertiesComponent ? "@name" : "@none";
    objectName.textContent = this.propertiesComponent || uiT("ui.vbide.properties.nothingSelected");
    const objectKind = document.createElement("span");
    objectKind.className = "prop-object-kind";
    objectKind.dataset.sf = "@kind";
    objectKind.textContent = this.propertiesKind;
    this.propertiesObject.append(objectName, objectKind);

    const needle = this.propertiesFilterText.trim().toLowerCase();
    const shownProperties =
      needle.length > 0
        ? this.properties.filter(
            (p) => p.name.toLowerCase().includes(needle) || p.value.toLowerCase().includes(needle),
          )
        : this.properties;

    if (shownProperties.length === 0) {
      const empty = document.createElement("div");
      empty.className = "prop-empty";
      empty.textContent =
        needle.length > 0
          ? uiT("ui.vbide.properties.emptyNoMatch", { query: this.propertiesFilterText.trim() })
          : this.propertiesComponent
            ? uiT("ui.vbide.properties.emptyNone")
            : uiT("ui.vbide.properties.emptyIdle");
      this.propertiesList.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    for (const property of shownProperties) {
      const row = document.createElement("div");
      row.className = "prop-row";
      row.dataset.sf = "xl-prop-row";
      row.setAttribute("role", "listitem");
      // Named on the element, so a probe aims at the row a developer would click rather than
      // counting children.
      row.dataset.property = property.name;

      const name = document.createElement("span");
      name.className = "prop-name";
      name.dataset.sf = "@name";
      name.textContent = property.name;
      name.title = property.name;

      row.appendChild(name);

      // A PICTURE has no value to type. The row says what it holds in the designer's own words,
      // shows it where there are pixels to show, and offers the two gestures a picture has.
      if (property.picture) {
        row.appendChild(this.pictureCell(property));
        fragment.appendChild(row);
        continue;
      }

      if (property.writable) {
        const input = document.createElement("input");
        input.className = "prop-value";
        input.type = "text";
        input.value = property.value;
        input.spellcheck = false;
        input.setAttribute("aria-label", `${property.name} of ${this.propertiesComponent}`);

        // A property whose type library NAMED its values, or a colour, gets a control beside
        // the field rather than instead of it: the field stays typeable either way (the owner,
        // 2026-08-15: "the user should be able to type into a type if it's selected").
        // ONE dropdown in this pane, not two (the owner, 2026-08-16: "the drop down styles are
        // different, can u unify them"). A boolean's two values are just the shortest list a
        // type library ever names, so they go through the same combobox as an enum's fifteen -
        // same caret, same popup, same keys - and gain typing on the way, which a `<select>`
        // could never offer and which the enum rows already had.
        const options = property.options ?? (property.boolean ? ["True", "False"] : []);
        if (options.length > 0) {
          name.addEventListener("dblclick", () => {
            const current = input.value.trim().toLowerCase();
            const idx = options.findIndex((opt) => opt.toLowerCase() === current);
            const next = options[(idx + 1) % options.length] ?? options[0];
            if (next !== undefined) {
              input.value = next;
              this.commitProperty(property, input);
            }
          });
        }
        if (options.length > 0 || property.swatch) {
          const cell = document.createElement("div");
          cell.className = "prop-cell";
          cell.appendChild(input);

          let optionsList: HTMLElement | null = null;
          if (options.length > 0) {
            optionsList = this.attachOptions(cell, input, property, options);
          } else if (property.swatch) {
            this.attachColour(cell, input, property);
          }

          // The field stays typeable beside its list or its picker, and what is typed has to go
          // somewhere: these rows had no Enter, no Escape and no commit on leaving, so a typed
          // False or &H00FF0000& sat in the field until the next republish took it away. After
          // the control's own handler, which prevents the default of every key it used.
          input.addEventListener("keydown", (event) => {
            if (event.defaultPrevented) {
              return;
            }
            if (event.key === "Enter") {
              event.preventDefault();
              this.commitProperty(property, input);
            } else if (event.key === "Escape") {
              event.preventDefault();
              input.value = input.dataset.committedValue ?? property.value;
              input.blur();
            }
          });
          input.addEventListener("blur", (event) => {
            if (
              optionsList &&
              event.relatedTarget instanceof Node &&
              optionsList.contains(event.relatedTarget)
            ) {
              return;
            }
            this.commitProperty(property, input);
          });

          row.appendChild(cell);
          fragment.appendChild(row);
          continue;
        }

        // Committed when the developer is done, not per keystroke: Enter commits and stays,
        // leaving commits, Escape puts the truth back.
        input.addEventListener("keydown", (event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            this.commitProperty(property, input);
          } else if (event.key === "Escape") {
            event.preventDefault();
            input.value = input.dataset.committedValue ?? property.value;
            input.blur();
          }
        });
        input.addEventListener("blur", () => this.commitProperty(property, input));

        row.appendChild(input);
      } else {
        const value = document.createElement("span");
        value.className = "prop-value readonly";
        value.textContent = property.value;
        value.title = property.value;
        row.appendChild(value);
      }

      fragment.appendChild(row);
    }

    this.propertiesList.replaceChildren(fragment);
    this.propertiesList.scrollTop = scrollTop;
  }

  /**
   * An editable combobox: the field the developer types in, and a caret that shows EVERY value
   * the type library named.
   *
   * The first landing used a `<datalist>`, which looks like this from the outside and is not:
   * it filters its list by what the field already holds, so a row showing `fmScrollBarsBoth`
   * offered exactly one choice - itself - and the caret only appeared on hover (the owner, both
   * within a minute). This popup lists everything, filters only while the developer is actually
   * typing something new, and its caret is always there, because a control that hides its
   * affordance until you find it is a control you have to know about already.
   */
  private attachOptions(
    cell: HTMLElement,
    input: HTMLInputElement,
    property: ShellProperty,
    options: string[],
  ): HTMLElement {
    const caret = document.createElement("button");
    caret.type = "button";
    caret.className = "prop-caret";
    caret.tabIndex = -1;
    caret.title = `Choose a value for ${property.name}`;
    caret.setAttribute("aria-label", caret.title);
    caret.innerHTML =
      '<svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true">' +
      '<path d="M2 4l3 3 3-3" fill="none" stroke="currentColor" stroke-width="1.2" ' +
      'stroke-linecap="round" stroke-linejoin="round"/></svg>';

    const list = document.createElement("div");
    list.className = "prop-options";
    list.dataset.sf = "xl-prop-options";
    list.setAttribute("role", "listbox");
    list.tabIndex = -1;
    list.hidden = true;

    input.setAttribute("role", "combobox");
    input.setAttribute("aria-expanded", "false");
    input.autocomplete = "off";

    let active = -1;
    const shown = (): HTMLElement[] => [...list.querySelectorAll<HTMLElement>(".prop-option")];

    const paint = (filter: string): void => {
      list.replaceChildren();
      const needle = filter.trim().toLowerCase();
      // Everything, unless the developer is typing something the list can narrow to. A filter
      // that matches nothing shows the whole list rather than an empty box: they may be typing
      // a number, which is allowed and is in no list.
      const matching =
        needle.length === 0
          ? options
          : options.filter((option) => option.toLowerCase().includes(needle));
      for (const option of matching.length > 0 ? matching : options) {
        const choice = document.createElement("div");
        choice.className = "prop-option";
        choice.setAttribute("role", "option");
        choice.textContent = option;
        choice.setAttribute("aria-selected", String(option === input.value));
        if (option === input.value) {
          choice.classList.add("current");
        }

        choice.addEventListener("pointerdown", (event) => {
          if (event.button !== 0) {
            return;
          }
          // Before the field's blur, or the commit races the click.
          event.preventDefault();
          input.value = option;
          close();
          this.commitProperty(property, input);
        });
        list.appendChild(choice);
      }
    };

    const place = (): void => {
      const box = input.getBoundingClientRect();
      list.style.minWidth = `${box.width}px`;
      const width = Math.max(list.offsetWidth, box.width);
      const height = list.offsetHeight;
      const pos = positionAnchoredPopup(
        box,
        { width, height },
        { width: window.innerWidth, height: window.innerHeight },
        { align: "start", rtl: document.documentElement.dir === "rtl", gap: 2, margin: 4 },
      );
      list.style.left = `${pos.left}px`;
      list.style.top = `${pos.top}px`;
      if (pos.maxHeight !== undefined) {
        list.style.maxHeight = `${pos.maxHeight}px`;
      }
    };

    let removeOutsidePointerDown: (() => void) | null = null;

    const close = (): void => {
      removeOutsidePointerDown?.();
      list.hidden = true;
      input.setAttribute("aria-expanded", "false");
      active = -1;
    };

    const open = (filter = ""): void => {
      dismissPopups("prop-options");
      for (const closeOther of this.optionListClosers) {
        if (closeOther !== close) {
          closeOther();
        }
      }
      paint(filter);
      list.hidden = false;
      input.setAttribute("aria-expanded", "true");
      place();
      active = shown().findIndex((one) => one.classList.contains("current"));
      highlight();
      if (!removeOutsidePointerDown) {
        const onDocPointerDown = (event: PointerEvent): void => {
          const target = event.target;
          if (
            target instanceof Node &&
            (list.contains(target) || caret.contains(target) || target === input)
          ) {
            return;
          }
          close();
          this.flushDeferredProperties();
        };
        const onDismiss = (): void => {
          close();
          this.flushDeferredProperties();
        };
        document.addEventListener("pointerdown", onDocPointerDown, true);
        window.addEventListener("resize", onDismiss);
        window.addEventListener("blur", onDismiss);
        this.propertiesList.addEventListener("scroll", onDismiss, { passive: true });
        removeOutsidePointerDown = () => {
          document.removeEventListener("pointerdown", onDocPointerDown, true);
          window.removeEventListener("resize", onDismiss);
          window.removeEventListener("blur", onDismiss);
          this.propertiesList.removeEventListener("scroll", onDismiss);
          removeOutsidePointerDown = null;
        };
      }
    };

    const highlight = (): void => {
      const items = shown();
      items.forEach((item, at) => item.classList.toggle("active", at === active));
      items[active]?.scrollIntoView({ block: "nearest" });
    };

    const step = (by: number): void => {
      const items = shown();
      if (items.length === 0) {
        return;
      }

      active =
        active < 0 ? (by > 0 ? 0 : items.length - 1) : (active + by + items.length) % items.length;
      highlight();
    };

    caret.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) {
        return;
      }
      event.preventDefault();
      if (list.hidden) {
        input.focus();
        open();
      } else {
        close();
      }
    });

    input.addEventListener("keydown", (event) => {
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        if (list.hidden) {
          open();
        } else {
          step(event.key === "ArrowDown" ? 1 : -1);
        }

        return;
      }

      if (event.key === "Enter" && !list.hidden && active >= 0) {
        event.preventDefault();
        const picked = shown()[active]?.textContent ?? input.value;
        input.value = picked;
        close();
        this.commitProperty(property, input);
        return;
      }

      if (event.key === "Escape" && !list.hidden) {
        // The list closes first; a second Escape puts the value back, which is the field's
        // own behaviour and worth reaching without losing the list's.
        event.preventDefault();
        event.stopPropagation();
        close();
      }
    });

    input.addEventListener("input", () => {
      if (!list.hidden) {
        paint(input.value);
        place();
        active = -1;
      }
    });
    input.addEventListener("blur", (event) => {
      if (event.relatedTarget instanceof Node && list.contains(event.relatedTarget)) {
        return;
      }
      close();
    });
    list.addEventListener("blur", (event) => {
      if (list.hidden) {
        return;
      }
      if (
        event.relatedTarget === input ||
        (event.relatedTarget instanceof Node && list.contains(event.relatedTarget))
      ) {
        return;
      }
      close();
      this.commitProperty(property, input);
    });
    // The list is fixed to the viewport, so anything that moves the panel moves it out from
    // under the field: closing is honest and costs the developer one click. Through the pane's
    // one scroll listener: a listener a row, added on every republish to a list that outlives
    // them all, kept every row ever drawn alive and ran them all on each scroll.
    this.optionListClosers.push(close);

    cell.append(caret, list);
    return list;
  }

  /**
   * A picture row: what it holds, a thumbnail of it, and the two gestures a picture has.
   *
   * There is no text box, unlike every other row in this panel, and that is the point rather
   * than an omission: a picture has no spelling. MSForms stores the pixels in the form's .frx
   * and does not remember the file they came from, so a field showing a path would show a path
   * that is not true a moment later. Browse asks the HOST for the file - a page cannot produce
   * a path - and Clear takes the picture off, which is the empty write.
   */
  private pictureCell(property: ShellProperty): HTMLElement {
    const cell = document.createElement("div");
    cell.className = "prop-cell prop-picture";

    const thumb = document.createElement("span");
    thumb.className = "prop-thumb";
    if (property.preview) {
      // Through a custom property rather than `background-image`, because the class layers the
      // picture over a transparency chequerboard and an inline background-image would replace
      // the whole stack rather than the top of it.
      thumb.style.setProperty("--prop-thumb-picture", `url("${property.preview}")`);
      thumb.classList.add("has-picture");
    }

    const held = document.createElement("span");
    held.className = "prop-value readonly";
    held.textContent = property.value;
    held.title = property.preview ? `${property.name}: ${property.value}` : property.value;

    const browse = document.createElement("button");
    browse.type = "button";
    browse.className = "prop-browse";
    browse.textContent = "...";
    browse.title = `Choose a picture for ${property.name}`;
    browse.setAttribute("aria-label", browse.title);
    browse.addEventListener("click", () => {
      this.handlers.pickPicture(this.propertiesComponent, property.name);
    });

    cell.append(thumb, held, browse);

    // Clear only where there is something to clear, because a button that does nothing is a
    // button a developer has to try to find out about.
    if (property.value !== "(None)") {
      const clear = document.createElement("button");
      clear.type = "button";
      clear.className = "prop-browse prop-clear";
      clear.innerHTML =
        '<svg viewBox="0 0 10 10" width="9" height="9" aria-hidden="true">' +
        '<path d="M2 2l6 6M8 2l-6 6" fill="none" stroke="currentColor" stroke-width="1.4" ' +
        'stroke-linecap="round"/></svg>';
      clear.title = `Remove the picture from ${property.name}`;
      clear.setAttribute("aria-label", clear.title);
      clear.addEventListener("click", () => {
        this.handlers.editProperty(this.propertiesComponent, property.name, "");
      });
      cell.appendChild(clear);
    }

    return cell;
  }

  /**
   * A colour row: the swatch paints what the value MEANS - system colours resolved by the host,
   * because only it knows what the machine calls a button face today - and opens xlide's own
   * picker rather than the platform's (colourpicker.ts says why). The field beside it stays
   * typeable and takes every spelling the picker can produce, plus the two the VBE speaks.
   */
  private attachColour(cell: HTMLElement, input: HTMLInputElement, property: ShellProperty): void {
    const swatch = document.createElement("button");
    swatch.type = "button";
    swatch.className = "prop-swatch";
    swatch.style.background = property.swatch ?? "#000000";
    swatch.tabIndex = -1;
    swatch.title = `Pick a color for ${property.name}`;
    swatch.setAttribute("aria-label", swatch.title);

    const pick = (focusFirst: boolean): void => {
      openColourPicker({
        anchor: swatch,
        property: property.name,
        value: input.value,
        focusFirst,
        onPick: (spelling) => {
          input.value = spelling;
          this.commitProperty(property, input);
        },
      });
    };

    swatch.addEventListener("pointerdown", (event) => {
      // Before the field's blur, which would otherwise commit an unchanged value and close the
      // picker in the same gesture that opened it.
      event.preventDefault();
      pick(false);
    });

    // ArrowDown from the field opens it, exactly as it opens the list on an enum row: the swatch
    // is a mouse target, and a colour row that can only be picked with a pointer is a row half
    // the keyboard cannot reach. Typing a value into the field still works and always did.
    input.addEventListener("keydown", (event) => {
      if (event.key === "ArrowDown") {
        event.preventDefault();
        pick(true);
      }
    });

    cell.appendChild(swatch);
  }

  private commitProperty(property: ShellProperty, input: HTMLInputElement): void {
    const committed = input.dataset.committedValue ?? property.value;
    if (input.value === committed) {
      return;
    }

    // Remembered as sent, so blurring after Enter does not send the same edit twice. Clear
    // propertiesKey so when the host refuses or normalizes the edit back to its previous value,
    // the next setProperties echo still repaints the real value instead of skipping DOM updates.
    property.value = input.value;
    input.dataset.committedValue = input.value;
    if (/^#[0-9a-f]{6}$/i.test(input.value.trim())) {
      const swatch = input.parentElement?.querySelector<HTMLElement>(".prop-swatch");
      if (swatch) {
        swatch.style.background = input.value.trim();
      }
    }
    this.lastCommittedProperty = {
      component: this.propertiesComponent,
      name: property.name,
      value: input.value,
    };
    this.propertiesKey = "";
    this.handlers.editProperty(this.propertiesComponent, property.name, input.value);
  }

  /** Maximum lines retained in the Immediate log so heavy Debug.Print loops stay bounded. */
  private static readonly MAX_IMMEDIATE_LINES = 2000;

  /** Appends a line to the Immediate panel's output. */
  appendImmediate(text: string, kind: "echo" | "result" | "failed" = "result"): void {
    if (this.immediateFreeEdit) {
      if (kind === "echo") {
        return;
      }
      const nearBottom =
        this.immediateBuffer.scrollHeight -
          this.immediateBuffer.scrollTop -
          this.immediateBuffer.clientHeight <=
        24;
      const offset = this.immediateAwaitingResult ? this.immediateBufferPendingOffset : null;
      this.immediateBufferPendingOffset = null;
      const inserted = insertBufferResult(this.immediateBuffer.value, text, offset);
      this.immediateBuffer.value = inserted.nextValue;
      if (this.immediateAwaitingResult) {
        this.immediateAwaitingResult = false;
        this.immediateBuffer.setSelectionRange(inserted.nextCaret, inserted.nextCaret);
        const at = document.activeElement;
        if (!at || at === document.body || document.getElementById("immediate")?.contains(at)) {
          this.immediateBuffer.focus();
        }
      } else if (nearBottom) {
        this.immediateBuffer.scrollTop = this.immediateBuffer.scrollHeight;
      }
      return;
    }

    const line = document.createElement("div");
    line.className = `immediate-line ${kind}`;
    line.textContent = text;

    // Keep pinned to the bottom only when already near the bottom (or when echoing a command),
    // coalesced to one layout per frame so Debug.Print bursts do not force O(N^2) synchronous reflows.
    const wasAtBottom =
      kind === "echo" ||
      this.immediateScrollQueued ||
      this.immediateLog.scrollHeight -
        this.immediateLog.scrollTop -
        this.immediateLog.clientHeight <=
        24;
    this.immediateLog.appendChild(line);
    while (this.immediateLog.childElementCount > Shell.MAX_IMMEDIATE_LINES) {
      this.immediateLog.firstElementChild?.remove();
    }

    if (wasAtBottom && !this.immediateScrollQueued) {
      this.immediateScrollQueued = true;
      requestAnimationFrame(() => {
        this.immediateScrollQueued = false;
        this.immediateLog.scrollTop = this.immediateLog.scrollHeight;
      });
    }

    // The answer to a submitted line puts focus back at the prompt, and only that: output that
    // arrives on its own must not yank focus away from wherever the developer is typing.
    //
    // A statement that prints nothing gets no answer, so the wait it started was still standing
    // when some later Debug.Print arrived, and that took the focus out of the code editor in the
    // middle of a word. The prompt takes it back only from where a submit leaves it: on the
    // prompt, in this pane, or nowhere.
    if (kind !== "echo" && this.immediateAwaitingResult) {
      this.immediateAwaitingResult = false;
      const at = document.activeElement;
      if (!at || at === document.body || document.getElementById("immediate")?.contains(at)) {
        this.immediateInput.focus();
      }
    }
  }

  private clearImmediate(): void {
    if (this.immediateFreeEdit) {
      this.immediateBuffer.value = "";
      this.immediateBufferPendingOffset = null;
    } else {
      this.immediateLog.replaceChildren();
    }
  }

  private focusImmediate(): void {
    if (this.immediateFreeEdit) {
      this.immediateBuffer.focus();
    } else {
      this.immediateInput.focus();
    }
  }

  private applyImmediateFreeEditMode(enabled: boolean): void {
    this.immediateFreeEdit = enabled;
    this.immediateBufferPendingOffset = null;
    this.immediateLog.hidden = enabled;
    this.immediateBuffer.hidden = !enabled;
    if (this.immediatePrompt) {
      this.immediatePrompt.hidden = enabled;
    }
    if (this.immediateInputHost) {
      this.immediateInputHost.hidden = enabled;
    }
    if (this.immediateFreeHint) {
      this.immediateFreeHint.hidden = !enabled;
      this.immediateFreeHint.textContent = uiT("ui.vbide.immediate.freeEditHint");
    }
    if (this.immediateModeToggle) {
      const tip = uiT("ui.vbide.immediate.freeEditToggle");
      this.immediateModeToggle.title = tip;
      this.immediateModeToggle.setAttribute("aria-label", tip);
      this.immediateModeToggle.setAttribute("aria-pressed", String(enabled));
      this.immediateModeToggle.classList.toggle("active", enabled);
    }
    if (enabled && this.immediateBuffer.value.length === 0) {
      const seed = [...this.immediateLog.querySelectorAll<HTMLElement>(".immediate-line")]
        .map((el) => el.textContent ?? "")
        .join("\n");
      if (seed.length > 0) {
        this.immediateBuffer.value = `${seed}\n`;
      }
    }
  }

  /** True while keyboard focus is inside the Immediate pane (#471). */
  isImmediateFocused(): boolean {
    if (this.immediateInput.hasFocus() || document.activeElement === this.immediateBuffer) {
      return true;
    }
    const at = document.activeElement;
    return at instanceof Node && this.immediateBody.contains(at);
  }

  /** Brings the Immediate pane forward wherever it is docked. */
  showImmediate(): void {
    this.docks.reveal("immediate");
    this.focusImmediate();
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
  setLocals(
    stopped: boolean,
    context: string | null,
    rows: {
      expression: string;
      value: string;
      kind: string;
      depth?: number;
      expandable?: boolean;
      expanded?: boolean;
      nativeIndex?: number;
    }[],
  ): void {
    this.lastLocalsState = { stopped, context, rows };
    const signature = `${getActiveUiLanguage()}\u0000${stopped ? "1" : "0"}\u0000${context ?? ""}\u0000${rows.map((r) => `${r.depth ?? 0}|${r.nativeIndex ?? ""}|${r.expression}|${r.value}|${r.kind}|${r.expandable ? "1" : "0"}|${r.expanded ? "1" : "0"}`).join("\u0001")}`;
    if (signature === this.lastLocalsSignature) {
      return;
    }
    this.lastLocalsSignature = signature;

    this.localsContext.textContent = context ?? "";
    this.localsContext.hidden = context === null;

    // Expanding a row by key redraws every row, and the twisty that was pressed is a new element:
    // the focus went to the page. It goes back to the twisty of the same row.
    const scrollTop = stopped ? this.localsTable.scrollTop : 0;
    const at = document.activeElement;
    const focused =
      at instanceof HTMLElement && this.localsTable.contains(at)
        ? (at.dataset.local ?? null)
        : null;
    const focusedWasToggle = at instanceof HTMLElement && at.classList.contains("locals-toggle");

    if (rows.length === 0) {
      const empty = document.createElement("div");
      empty.className = "locals-empty";
      empty.dataset.sf = "@empty";
      empty.textContent = stopped
        ? uiT("ui.vbide.locals.emptyStopped")
        : uiT("ui.vbide.locals.emptyIdle");
      this.localsTable.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    const header = document.createElement("div");
    header.className = "locals-row locals-header";
    header.dataset.sf = "@header";
    header.setAttribute("role", "row");
    for (const title of [
      uiT("ui.vbide.locals.colExpression"),
      uiT("ui.vbide.locals.colValue"),
      uiT("ui.vbide.locals.colType"),
    ]) {
      const cell = document.createElement("span");
      cell.setAttribute("role", "columnheader");
      cell.textContent = title;
      header.appendChild(cell);
    }
    fragment.appendChild(header);

    const pathStack: string[] = [];
    for (const [index, row] of rows.entries()) {
      const depth = row.depth ?? 0;
      pathStack.length = depth;
      pathStack[depth] = row.expression;
      const localKey = pathStack.join("\0");
      const line = document.createElement("div");
      line.className = "locals-row";
      line.dataset.sf = "@row";
      line.tabIndex = 0;
      line.dataset.local = localKey;
      line.dataset.depth = String(depth);
      line.setAttribute("role", "row");

      const nameCell = document.createElement("span");
      nameCell.className = "locals-name";
      nameCell.dataset.sf = "@name";
      nameCell.setAttribute("role", "cell");
      nameCell.style.paddingInlineStart = `${Math.min(depth, 12) * 14}px`;
      if (row.expandable) {
        const toggle = document.createElement("button");
        toggle.className = "locals-toggle";
        toggle.dataset.sf = "@toggle";
        toggle.type = "button";
        toggle.textContent = row.expanded ? "▾" : "▸";
        toggle.setAttribute(
          "aria-label",
          `${row.expanded ? "Collapse" : "Expand"} ${row.expression}`,
        );
        toggle.setAttribute("aria-expanded", String(!!row.expanded));
        toggle.addEventListener("click", () =>
          this.handlers.toggleLocal(row.nativeIndex ?? index, row.expression, depth, context),
        );
        toggle.dataset.local = localKey;
        nameCell.appendChild(toggle);
      } else {
        const spacer = document.createElement("span");
        spacer.className = "locals-toggle-spacer";
        spacer.dataset.sf = "@spacer";
        nameCell.appendChild(spacer);
      }
      const name = document.createElement("span");
      name.textContent = row.expression;
      nameCell.appendChild(name);
      line.appendChild(nameCell);

      for (const text of [row.value, row.kind]) {
        const cell = document.createElement("span");
        cell.setAttribute("role", "cell");
        cell.textContent = text;
        line.appendChild(cell);
      }

      fragment.appendChild(line);
    }

    this.localsTable.replaceChildren(fragment);
    this.localsTable.scrollTop = scrollTop;

    if (focused !== null) {
      const selector = focusedWasToggle ? ".locals-toggle" : ".locals-row";
      for (const target of this.localsTable.querySelectorAll<HTMLElement>(selector)) {
        if (target.dataset.local === focused) {
          target.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  /**
   * The editor's debug mode - "design", "run", or "break". Controls that only mean
   * something stopped (the Call Stack button) grey with it, honestly, instead of
   * clicking into silence.
   */
  /** Shows or hides the Immediate pane's "Native Immediate window is open" banner (#464). */
  setNativeImmediateOpen(open: boolean): void {
    const banner = document.getElementById("immediate-native-banner");
    if (banner) {
      banner.hidden = !open;
    }
    const popout = document.getElementById("immediate-popout");
    if (popout) {
      popout.classList.toggle("active", open);
      popout.setAttribute("aria-pressed", String(open));
    }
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

  setDebugMode(mode: string): void {
    this.debugMode = mode;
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

    const badge = document.getElementById("status-debug");
    if (badge) {
      if (stopped) {
        badge.hidden = false;
        badge.dataset.mode = "break";
        badge.textContent = uiT("ui.vbide.status.paused");
        badge.title = uiT("ui.vbide.status.pausedTitle");
      } else if (mode === "run") {
        badge.hidden = false;
        badge.dataset.mode = "run";
        badge.textContent = uiT("ui.vbide.status.running");
        badge.title = uiT("ui.vbide.status.runningTitle");
      } else {
        badge.hidden = true;
        badge.textContent = "";
        delete badge.dataset.mode;
        badge.removeAttribute("title");
      }
    }

    // Rows opened at a break do not outlive it.
    closeGroupIfDisabled();
  }

  /**
   * Replaces the Watch panel content. Not stopped is the idle state; stopped with no rows
   * means no watches are set.
   */
  setWatches(
    stopped: boolean,
    rows: { expression: string; value: string; kind: string; context: string }[],
  ): void {
    this.lastWatchesState = { stopped, rows };
    const signature = `${getActiveUiLanguage()}\u0000${stopped ? "1" : "0"}\u0000${rows.map((r) => `${r.expression}|${r.value}|${r.kind}|${r.context}`).join("\u0001")}`;
    if (signature === this.lastWatchesSignature) {
      return;
    }
    this.lastWatchesSignature = signature;

    const scrollTop = stopped ? this.watchTable.scrollTop : 0;
    const at = document.activeElement;
    const focused =
      at instanceof HTMLElement && this.watchTable.contains(at) ? (at.dataset.watch ?? null) : null;

    if (rows.length === 0) {
      const empty = document.createElement("div");
      empty.className = "locals-empty";
      empty.dataset.sf = "@empty";
      empty.textContent = stopped
        ? uiT("ui.vbide.watch.emptyStopped")
        : uiT("ui.vbide.watch.emptyIdle");
      this.watchTable.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    const header = document.createElement("div");
    header.className = "locals-row watch-row locals-header";
    header.dataset.sf = "@header";
    header.setAttribute("role", "row");
    for (const title of [
      uiT("ui.vbide.locals.colExpression"),
      uiT("ui.vbide.locals.colValue"),
      uiT("ui.vbide.locals.colType"),
      uiT("ui.vbide.locals.colContext"),
    ]) {
      const cell = document.createElement("span");
      cell.setAttribute("role", "columnheader");
      cell.textContent = title;
      header.appendChild(cell);
    }
    fragment.appendChild(header);

    for (const [index, row] of rows.entries()) {
      const watchKey = `${index}|${row.expression}|${row.context}`;
      const line = document.createElement("div");
      line.className = "locals-row watch-row";
      line.dataset.sf = "@row";
      line.tabIndex = 0;
      line.dataset.watch = watchKey;
      line.setAttribute("role", "row");

      for (const text of [row.expression, row.value, row.kind, row.context]) {
        const cell = document.createElement("span");
        cell.setAttribute("role", "cell");
        cell.textContent = text;
        line.appendChild(cell);
      }

      fragment.appendChild(line);
    }

    this.watchTable.replaceChildren(fragment);
    this.watchTable.scrollTop = scrollTop;

    if (focused !== null) {
      for (const target of this.watchTable.querySelectorAll<HTMLElement>(
        ".watch-row:not(.locals-header)",
      )) {
        if (target.dataset.watch === focused) {
          target.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  /**
   * The Watch panel's own triggers. Watches are created, edited, and deleted through the
   * editor's dialogs (decision 11: they are modal, and driving one invisibly can hang the
   * editor with no window the developer can reach), so these buttons summon those dialogs
   * directly. The panel is where a watch is looked at, so it is where the work belongs; the
   * menu route is retired with them.
   */
  private installWatchActions(root: HTMLElement): void {
    const run = (id: string) =>
      this.handlers.command({
        id,
        target: "host",
        icon: "",
        label: "",
      });

    (root.querySelector("#watch-add") as HTMLButtonElement).addEventListener("click", () =>
      run("addWatch"),
    );
    (root.querySelector("#watch-edit") as HTMLButtonElement).addEventListener("click", () =>
      run("editWatch"),
    );
    (root.querySelector("#watch-quick") as HTMLButtonElement).addEventListener("click", () =>
      run("quickWatch"),
    );
  }

  /** A line the entry ran: Enter, history and the one-line rule live in ImmediateEntry. */
  private submitImmediate(text: string): void {
    this.appendImmediate(text, "echo");
    this.immediateAwaitingResult = true;
    this.handlers.evaluate(text);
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
   *
   * Read from the rows the render draws from, not from the DOM, so it says what the panel means
   * rather than what a selector happened to find.
   */
  propertiesShown(): { component: string; kind: string; round: number; rows: ShellProperty[] } {
    return {
      component: this.propertiesComponent,
      kind: this.propertiesKind,
      round: this.propertiesRound,
      rows: this.properties.map((row) => ({ ...row })),
    };
  }

  /**
   * Edits a property THROUGH THE PANEL, which is the only path a developer has to the object
   * model's own property setter.
   *
   * The controls call `handlers.editProperty` on change; so does this, after updating the row the
   * control would have updated. Answers false for a property this component does not have or one
   * the grid draws as read-only, because both are states a person cannot produce - there is no
   * control to touch.
   */
  editPropertyByName(name: string, value: string): boolean {
    const row = this.properties.find((one) => one.name.toLowerCase() === name.toLowerCase());
    if (!row || !row.writable) {
      return false;
    }

    row.value = value;
    this.propertiesKey = "";
    this.handlers.editProperty(this.propertiesComponent, row.name, value);
    this.renderProperties();
    return true;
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
   * module back to its saved text and closes, Cancel leaves everything as it is. Questions
   * queue one at a time - a Close Others across several dirty modules asks about each in
   * turn, the way answering one file at a time reads everywhere else.
   */
  confirmClose(
    name: string,
    project: string | null,
    answer?: (chosen: "save" | "discard") => void,
    face?: string,
  ): void {
    // Asking twice about the same tab answers nothing twice: a repeated Ctrl+W while the
    // question is up would otherwise queue the same question behind itself.
    const mine = tabKey({ name, project, ...(face ? { face } : {}) });
    if (
      (this.askedCloseConfirm && tabKey(this.askedCloseConfirm) === mine) ||
      this.closeConfirms.some((waiting) => tabKey(waiting) === mine)
    ) {
      return;
    }

    // `answer` is the DESIGNER tab's road. A module's unsaved text is the host's business - it
    // holds the close and asks back - but a designer document's unapplied edits live in the
    // page, so nothing host-side can know to ask. Same question, same three buttons, and the
    // caller says what Save means for the thing being closed.
    this.closeConfirms.push({
      name,
      project,
      ...(face ? { face } : {}),
      ...(answer ? { answer } : {}),
    });
    this.showNextCloseConfirm();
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
    if (document.getElementById("restore-panes-backdrop")) {
      return;
    }
    let restore = false;
    const { card, dismiss } = openModal({
      backdropId: "restore-panes-backdrop",
      cardId: "restore-panes-card",
      label: uiT("ui.vbide.confirm.restorePanesLabel"),
      role: "alertdialog",
      closed: () => {
        if (restore) this.docks.restoreDefaults();
        this.handlers.menuClosed();
      },
    });
    const title = document.createElement("div");
    title.className = "modal-title";
    title.textContent = uiT("ui.vbide.confirm.restorePanesTitle");
    const detail = document.createElement("div");
    detail.className = "modal-detail";
    detail.textContent = uiT("ui.vbide.confirm.restorePanesDetail");
    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "modal-button primary";
    cancel.textContent = uiT("ui.vbide.confirm.cancel");
    cancel.addEventListener("click", dismiss);
    const apply = document.createElement("button");
    apply.type = "button";
    apply.className = "modal-button";
    apply.textContent = uiT("ui.vbide.confirm.restoreDefaultsBtn");
    apply.addEventListener("click", () => {
      restore = true;
      dismiss();
    });
    buttons.append(cancel, apply);
    card.append(title, detail, buttons);
    cancel.focus();
  }

  /** Keep the changed code visible while VBA is paused, or let the developer reset and apply it. */
  confirmBreakEdit(name: string, resetAndApply: () => void): void {
    if (document.getElementById("break-edit-backdrop")) return;
    let reset = false;
    const { card, dismiss } = openModal({
      backdropId: "break-edit-backdrop",
      cardId: "break-edit-card",
      label: uiT("ui.vbide.confirm.breakEditLabel"),
      role: "alertdialog",
      closed: () => {
        this.handlers.menuClosed();
        if (reset) resetAndApply();
      },
    });
    const title = document.createElement("div");
    title.className = "modal-title";
    title.textContent = uiT("ui.vbide.confirm.breakEditTitle", { name });
    const detail = document.createElement("div");
    detail.className = "modal-detail";
    detail.textContent = uiT("ui.vbide.confirm.breakEditDetail");
    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";
    const keep = document.createElement("button");
    keep.type = "button";
    keep.className = "modal-button primary";
    keep.textContent = uiT("ui.vbide.confirm.keepDebugging");
    keep.addEventListener("click", dismiss);
    const apply = document.createElement("button");
    apply.type = "button";
    apply.className = "modal-button";
    apply.textContent = uiT("ui.vbide.confirm.resetAndApply");
    apply.addEventListener("click", () => {
      reset = true;
      dismiss();
    });
    buttons.append(keep, apply);
    card.append(title, detail, buttons);
    keep.focus();
  }

  private showNextCloseConfirm(): void {
    if (document.getElementById("close-confirm-backdrop")) {
      return;
    }

    const asked = this.closeConfirms.shift();
    if (!asked) {
      return;
    }

    this.askedCloseConfirm = asked;

    let action: "save" | "discard" | null = null;

    const { card, dismiss } = openModal({
      backdropId: "close-confirm-backdrop",
      cardId: "close-confirm-card",
      label: uiT("ui.vbide.confirm.unsavedLabel"),
      role: "alertdialog",
      closed: () => {
        this.askedCloseConfirm = null;

        if (action) {
          if (asked.answer) {
            asked.answer(action);
          } else {
            this.handlers.closeModule(asked.name, asked.project ?? undefined, action);
          }
        }

        if (this.closeConfirms.length > 0) {
          this.showNextCloseConfirm();
        } else {
          // The question took focus; the editor is where it belongs afterwards.
          this.handlers.menuClosed();
        }
      },
    });

    const title = document.createElement("div");
    title.id = "close-confirm-title";
    title.className = "modal-title";
    const shownName =
      asked.face === "design"
        ? `${asked.name} [Design]`
        : asked.face === "pq"
          ? `${asked.name} [PQ]`
          : asked.name;
    title.textContent =
      asked.face === "pq"
        ? uiT("ui.vbide.confirm.closeApplyPqTitle", { name: shownName })
        : uiT("ui.vbide.confirm.closeSaveTitle", { name: shownName });

    const detail = document.createElement("div");
    detail.id = "close-confirm-detail";
    detail.className = "modal-detail";
    detail.textContent =
      asked.face === "pq"
        ? uiT("ui.vbide.confirm.closeApplyPqDetail")
        : uiT("ui.vbide.confirm.closeSaveDetail");

    const buttons = document.createElement("div");
    buttons.id = "close-confirm-buttons";
    buttons.className = "modal-buttons";

    const resolve = (chosen: "save" | "discard" | null): void => {
      action = chosen;
      dismiss();
    };

    const button = (
      label: string,
      chosen: "save" | "discard" | null,
      primary = false,
    ): HTMLButtonElement => {
      const control = document.createElement("button");
      control.type = "button";
      control.className = primary
        ? "close-confirm-button modal-button primary"
        : "close-confirm-button modal-button";
      control.textContent = label;
      control.addEventListener("click", () => resolve(chosen));
      buttons.appendChild(control);
      return control;
    };

    const save = button(uiT("ui.vbide.confirm.save"), "save", true);
    button(uiT("ui.vbide.confirm.dontSave"), "discard");
    button(uiT("ui.vbide.confirm.cancel"), null);

    card.append(title, detail, buttons);
    save.focus();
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
        ? `${baseTip} (Col ${column} / Char ${rawColumn})`
        : baseTip;
  }

  private lastPqCaretStepName: string | null = null;
  private lastPqCaretHasQuery = false;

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
      module === null ? "" : procedure === null ? "(Declarations)" : describeProcedure(procedure);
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
          : "Power Query M";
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
    });
    this.rebuildToolbar();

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
        : "Power Query M";
    }

    const problemsFilter =
      this.problemsFilters.querySelector<HTMLInputElement>("#problems-text-filter");
    if (problemsFilter) {
      problemsFilter.placeholder = uiT("ui.vbide.problems.textFilterPlaceholder");
      problemsFilter.setAttribute("aria-label", uiT("ui.vbide.problems.textFilterAria"));
    }

    this.cachedProblemScopesKey = null;
    this.lastPanelKey = null;
    this.renderPanel();

    this.propertiesKey = "";
    this.renderProperties();

    this.lastLocalsSignature = null;
    this.setLocals(
      this.lastLocalsState.stopped,
      this.lastLocalsState.context,
      this.lastLocalsState.rows,
    );

    this.lastWatchesSignature = null;
    this.setWatches(this.lastWatchesState.stopped, this.lastWatchesState.rows);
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
    this.vbaFindings = findings;
    this.applyMergedFindings();
  }

  /** Replaces the live Power Query M diagnostics, merging with VBA host findings. */
  setPowerQueryFindings(findings: ShellFinding[]): void {
    this.pqFindings = findings;
    this.applyMergedFindings();
  }

  private applyMergedFindings(): void {
    const merged =
      this.pqFindings.length === 0 ? this.vbaFindings : [...this.vbaFindings, ...this.pqFindings];
    if (findingsEqual(this.findings, merged)) {
      return;
    }
    this.findings = merged;
    this.findingsRevision += 1;
    this.renderPanel();
  }

  private goTo(row: HTMLElement | null): void {
    if (!row?.dataset.line) {
      return;
    }
    this.handlers.navigate(
      row.dataset.moduleName ?? "",
      Number(row.dataset.line),
      Number(row.dataset.column ?? "1"),
      false,
      row.dataset.project || undefined,
      row.dataset.face || undefined,
    );
  }

  /**
   * The menu for one explorer item, shaped by what the component is. Options that make no sense
   * for the class are left out rather than disabled; the host's own operations arrive as the
   * classes grow them.
   */
  private componentMenu(name: string, kind: number, x: number, y: number, project?: string): void {
    /*
     * WHAT A MENU IS FOR IS WHAT HAS NO SHORTER GESTURE (the developer, 2026-08-10).
     *
     * Open and Close were both here and both are the long way round. Clicking the row opens the
     * module, which is this product's deliberate ergonomic and the reason the tree does not ask
     * for a double click; the tab's own close box and Ctrl+W close it. A menu whose first item
     * repeats the click that opened the menu teaches a developer to stop reading it.
     *
     * What is left is what a click cannot do: rename the module across every reference to it, and
     * remove it.
     */
    const items: ContextMenuItem[] = [
      // WITH THE PROJECT. Every call site outside this menu passed one and this one did not, so
      // a module named the same in two projects was renamed in whichever answered first.
      {
        label: uiT("ui.vbide.common.renameMenu"),
        run: () => this.beginRename(name, project ?? null),
      },
      {
        label: uiT("ui.vbide.explorer.exportFile"),
        run: () => this.handlers.exportComponent(name, project),
      },
      {
        label: uiT("ui.vbide.explorer.copyModuleName"),
        run: () => {
          void navigator.clipboard?.writeText(name).catch(() => {});
        },
      },
    ];

    // A form's designer HAS no shorter gesture - the click opens the code-behind - so the
    // menu is exactly where it belongs by this menu's own rule.
    if (kind === ComponentKind.Form) {
      items.unshift(
        {
          label: uiT("ui.vbide.explorer.openDesigner"),
          run: () => this.handlers.openDesigner(name, project),
        },
        {},
      );
    }

    // A document module cannot be removed: ThisWorkbook and a sheet's code belong to the project
    // and the host refuses Remove on them. Left out rather than shown greyed, the way the rest of
    // this menu treats what does not apply.
    if (kind !== ComponentKind.Document) {
      items.push(
        {},
        {
          label: uiT("ui.vbide.explorer.removeComponent"),
          run: () => this.confirmRemove(name, kind, project),
        },
      );
    }

    // The tree marked the row this menu is about, and that mark is part of the gesture. It comes
    // back when the menu goes, however it goes, or a right-click leaves a grey row pointing at a
    // module nobody is looking at (2026-08-08).
    showContextMenu(x, y, items, () => this.explorer.restoreSelectionToActive());
  }

  /**
   * Asks before removing a component, because nothing brings one back.
   *
   * The editor's undo stack is per module and dies with the module, so a removal is not undoable
   * by any route the developer has - not Ctrl+Z, not closing the project without saving once the
   * host has written it. That is the whole reason this asks at all, and the reason Cancel is what
   * has focus: the safe answer is the one a stray Return should pick.
   */
  private confirmRemove(name: string, kind: number, project?: string): void {
    if (document.getElementById("remove-confirm-backdrop")) {
      return;
    }

    let action: "cancel" | "remove" | "exportAndRemove" = "cancel";

    const { card, dismiss } = openModal({
      backdropId: "remove-confirm-backdrop",
      cardId: "remove-confirm-card",
      label: "Remove component",
      role: "alertdialog",
      closed: () => {
        if (action === "remove") {
          this.handlers.removeComponent(name, project, false);
        } else if (action === "exportAndRemove") {
          this.handlers.removeComponent(name, project, true);
        }

        // The question took focus; the editor is where it belongs afterwards.
        this.handlers.menuClosed();
      },
    });

    const title = document.createElement("div");
    title.id = "remove-confirm-title";
    title.className = "modal-title";
    title.textContent = `Remove ${name}?`;

    const detail = document.createElement("div");
    detail.id = "remove-confirm-detail";
    detail.className = "modal-detail";
    detail.textContent =
      `The ${kindWord(kind)} and all of its code will be deleted` +
      `${project ? ` from ${project}` : ""}. This cannot be undone. ` +
      "Export it first if you want to keep a copy.";

    const buttons = document.createElement("div");
    buttons.id = "remove-confirm-buttons";
    buttons.className = "modal-buttons";

    const resolve = (choice: "cancel" | "remove" | "exportAndRemove"): void => {
      action = choice;
      dismiss();
    };

    const button = (
      label: string,
      choice: "cancel" | "remove" | "exportAndRemove",
      danger = false,
    ): HTMLButtonElement => {
      const control = document.createElement("button");
      control.type = "button";
      control.className = danger ? "modal-button danger" : "modal-button";
      control.textContent = label;
      control.addEventListener("click", () => resolve(choice));
      buttons.appendChild(control);
      return control;
    };

    button("Remove", "remove", true);
    button("Export and Remove", "exportAndRemove", false);
    const cancel = button("Cancel", "cancel", false);

    card.append(title, detail, buttons);
    cancel.focus();
  }

  /**
   * The project's menu: the project's own dialogs, and nothing else.
   *
   * Adding a component is the PLUS on the row, which is visible, one press, and already
   * offers the three kinds - so the right-click menu offering them too was the same list in
   * two places, with the longer path (the owner, 2026-08-20). The dialogs stay here because
   * nothing else on the row can reach them.
   */
  private projectMenu(project: string, x: number, y: number): void {
    const ignored = this.explorer.isProjectIgnored(project);
    const ignoreItem: ContextMenuItem = ignored
      ? { label: "Stop Ignoring Project", run: () => this.hostCommand("unignoreProject", project) }
      : { label: "Ignore Project", run: () => this.hostCommand("ignoreProject", project) };

    if (this.explorer.isProjectLocked(project)) {
      showContextMenu(x, y, [
        { label: "Unlock project...", run: () => this.hostCommand("unlockProject", project) },
        {},
        ignoreItem,
      ]);
      return;
    }
    showContextMenu(x, y, [
      ...this.newComponentItems(project),
      {},
      { label: "References...", run: () => this.hostCommand("references", project) },
      { label: "Project Properties...", run: () => this.hostCommand("projectProperties", project) },
      {
        label: uiT("ui.vbide.toolbar.cmd.openReferenceMap"),
        run: () => this.handlers.openReferenceMap?.(project),
      },
      {},
      ignoreItem,
    ]);
  }

  /**
   * The component creation items shared between a project row's `+` button and its right-click
   * context menu (#483). Keeping one list ensures any future component kind is added in one place.
   */
  private newComponentItems(project: string): ContextMenuItem[] {
    const items: ContextMenuItem[] = [
      { label: "New Module", run: () => this.handlers.insertComponent(1, project) },
      { label: "New Class Module", run: () => this.handlers.insertComponent(2, project) },
    ];

    // Access VBA has no UserForms - its own VBE offers no Insert > UserForm - so the item
    // only exists where MSForms does. The host rides setProjects; the shim refuses kind 3
    // there as well, so hiding this is courtesy, not the guard.
    if (this.hostApp !== "access") {
      items.push({ label: "New UserForm", run: () => this.handlers.insertComponent(3, project) });
    }

    return items;
  }

  private hostCommand(id: string, project?: string): void {
    this.handlers.command({
      id,
      target: "host",
      icon: "",
      label: id,
      ...(project ? { project } : {}),
    });
  }

  /**
   * Renames a module, and with it everything in the project that names it.
   *
   * This used to open the Properties panel and leave the developer to retype "(Name)" - which
   * renames the component and leaves every `OldName.Something` in every other module pointing at
   * a module that no longer exists. The rename goes through the host now; the panel is still
   * where a name can be edited by hand for anyone who wants only that.
   */
  private beginRename(name: string, project: string | null): void {
    if (document.getElementById("rename-module-backdrop")) {
      return;
    }

    const { card, dismiss } = openModal({
      backdropId: "rename-module-backdrop",
      cardId: "rename-module-card",
      label: `Rename ${name}`,
      role: "dialog",
      closed: () => this.handlers.menuClosed(),
    });

    const title = document.createElement("h2");
    title.className = "modal-title";
    title.textContent = `Rename ${name}`;

    const detail = document.createElement("p");
    detail.className = "modal-detail";
    detail.textContent =
      "Enter a new VBA identifier for this module. References across the project will be updated.";

    const input = document.createElement("input");
    input.type = "text";
    input.className = "modal-text-input";
    input.value = name;
    input.setAttribute("aria-label", "New module name");

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const commit = (): void => {
      const trimmed = input.value.trim();
      dismiss();
      if (trimmed.length === 0 || trimmed === name) {
        return;
      }
      this.handlers.renameModule(name, project, trimmed);
    };

    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "modal-button primary";
    ok.textContent = "Rename";
    ok.addEventListener("click", commit);

    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "modal-button";
    cancel.textContent = "Cancel";
    cancel.addEventListener("click", () => dismiss());

    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        commit();
      }
    });

    buttons.append(ok, cancel);
    card.append(title, detail, input, buttons);
    input.focus();
    input.select();
  }

  /** What the panel was last built from, so an identical publish does not rebuild it. */
  private lastPanelKey: string | null = null;

  private problemScopeKeyOf(
    project: string | null | undefined,
    module: string,
    face?: string | null,
  ): string {
    return face === "pq"
      ? `pq\0${problemCountKey(project, module)}`
      : problemCountKey(project, module);
  }

  private currentProblemScope(): { key: string; name: string; file: string } | null {
    if (!this.activeModuleName) {
      return null;
    }
    return {
      key: this.problemScopeKeyOf(
        this.activeModuleProject,
        this.activeModuleName,
        this.activeModuleFace,
      ),
      name:
        this.activeModuleFace === "pq" ? `${this.activeModuleName} [PQ]` : this.activeModuleName,
      file: this.activeModuleProject ?? "",
    };
  }

  private renderPanel(): void {
    // The scope selector's own list, rebuilt from the findings and open projects only when
    // either revision (or the UI language) moved. Settled BEFORE the render key is taken,
    // because a scope whose module or file has gone falls back to All in here and the key
    // must carry what paints.
    const lang = getActiveUiLanguage();
    if (this.panelCollatorLang !== lang) {
      this.panelCollatorLang = lang;
      this.panelCollator = new Intl.Collator(lang, { sensitivity: "base" });
    }
    const collator = this.panelCollator;
    const homeOf = (finding: ShellFinding) =>
      this.problemScopeKeyOf(finding.project ?? null, finding.module, finding.face);
    const current = this.currentProblemScope();

    const scopesRevKey = `${this.findingsRevision}:${this.projectsRevision}:${lang}`;
    if (scopesRevKey !== this.cachedProblemScopesKey) {
      this.cachedProblemScopesKey = scopesRevKey;
      const scopes = new Map<string, ScopeEntry>();
      const fileCounts = new Map<string, { name: string; count: number }>();
      for (const finding of this.findings) {
        const home = homeOf(finding);
        const file = finding.project ?? "";
        const already = scopes.get(home);
        if (already) {
          already.count++;
        } else {
          const displayName = finding.face === "pq" ? `${finding.module} [PQ]` : finding.module;
          scopes.set(home, { key: home, name: displayName, file, count: 1 });
        }

        const holding = fileCounts.get(file.toLowerCase());
        if (holding) {
          holding.count++;
        } else {
          fileCounts.set(file.toLowerCase(), { name: file, count: 1 });
        }
      }

      // EVERY OPEN FILE AND EVERY MODULE IN IT IS OFFERED, not only the ones with findings.
      for (const project of this.explorer.snapshot()) {
        if (!project.name) {
          continue;
        }

        if (!fileCounts.has(project.name.toLowerCase())) {
          fileCounts.set(project.name.toLowerCase(), { name: project.name, count: 0 });
        }

        for (const component of project.components) {
          const home = problemCountKey(project.name, component.name);
          if (!scopes.has(home)) {
            scopes.set(home, { key: home, name: component.name, file: project.name, count: 0 });
          }
        }
      }

      this.problemsScope.setEntries(
        [...scopes.values()].sort(
          (a, b) => collator.compare(a.file, b.file) || collator.compare(a.name, b.name),
        ),
        current,
        [...fileCounts.values()].sort((a, b) => collator.compare(a.name, b.name)),
      );
    }

    const hidden = this.panelList.hidden;
    const key = JSON.stringify([
      lang,
      this.findingsRevision,
      this.severityFilters,
      this.problemsFilterText,
      this.problemsScope.stateKey(),
      this.problemsScope.scopeKind() === "current" ? (current?.key ?? "") : "",
      hidden,
    ]);
    if (key === this.lastPanelKey) {
      return;
    }
    this.lastPanelKey = key;

    // Everything the scope admits. The severity toggles count within it - "2 Errors" beside a
    // list scoped to one module means two in that module, or the number and the list would
    // contradict each other - while the tree badges and the squiggles keep the full picture.
    const inScope = this.findings.filter((finding) =>
      this.problemsScope.admits(homeOf(finding), finding.project ?? ""),
    );

    // A filtered-out severity still says how many it is hiding, which is what makes toggling it
    // back on an informed act.
    const totals: Record<SeverityGroup, number> = { errors: 0, warnings: 0, messages: 0 };
    for (const finding of inScope) {
      totals[severityGroup(finding.severity)]++;
    }

    for (const button of this.problemsFilters.querySelectorAll<HTMLElement>(
      "[data-severity-filter]",
    )) {
      const group = button.dataset.severityFilter as SeverityGroup;
      const label = button.querySelector(".filter-count");
      if (label) {
        const n = totals[group];
        label.textContent =
          group === "errors"
            ? n === 1
              ? uiT("ui.vbide.problems.errorOne")
              : uiT("ui.vbide.problems.errorMany", { count: n })
            : group === "warnings"
              ? n === 1
                ? uiT("ui.vbide.problems.warningOne")
                : uiT("ui.vbide.problems.warningMany", { count: n })
              : n === 1
                ? uiT("ui.vbide.problems.messageOne")
                : uiT("ui.vbide.problems.messageMany", { count: n });
      }
    }

    const needle = this.problemsFilterText;
    const visible = inScope.filter((finding) => {
      if (!this.severityFilters[severityGroup(finding.severity)]) {
        return false;
      }
      if (!needle) {
        return true;
      }
      return (
        finding.message.toLowerCase().includes(needle) ||
        finding.module.toLowerCase().includes(needle) ||
        (finding.code ?? "").toLowerCase().includes(needle)
      );
    });

    // THE TAB WEARS THE NUMBER the list is showing: what the scope admits and the toggles let
    // through, summed - so a pane folded away still says how much is waiting in it, and the
    // number agrees with the rows a click would reveal (the owner, 2026-09-05).
    this.setProblemsTabBadge(visible.length);

    // Ambient status-bar error/warning summary across all findings so issues stay visible even
    // when the bottom dock is collapsed.
    let allErrors = 0;
    let allWarnings = 0;
    for (const f of this.findings) {
      const grp = severityGroup(f.severity);
      if (grp === "errors") {
        allErrors++;
      } else if (grp === "warnings") {
        allWarnings++;
      }
    }
    this.statusProblems.hidden = allErrors === 0 && allWarnings === 0;
    this.statusProblems.innerHTML =
      `<span class="codicon codicon-error" aria-hidden="true"></span>${allErrors}` +
      ` <span class="codicon codicon-warning" aria-hidden="true"></span>${allWarnings}`;
    const summaryLabel =
      allErrors === 1 && allWarnings === 1
        ? uiT("ui.vbide.status.errorsWarningsOneOne")
        : getActiveUiLanguage() === "en"
          ? `${allErrors} error${allErrors === 1 ? "" : "s"}, ${allWarnings} warning${allWarnings === 1 ? "" : "s"}`
          : uiT("ui.vbide.status.errorsWarnings", { errors: allErrors, warnings: allWarnings });
    this.statusProblems.setAttribute("aria-label", summaryLabel);
    this.statusProblems.title = uiT("ui.vbide.status.errorsWarningsTitle", {
      summary: summaryLabel,
    });

    if (hidden) {
      this.publishProblemCounts();
      return;
    }

    const scrollTop = this.panelList.scrollTop;
    const activeRow =
      document.activeElement instanceof HTMLElement &&
      this.panelList.contains(document.activeElement)
        ? document.activeElement.closest<HTMLElement>(".row[data-line]")
        : null;
    const focusedProblem = activeRow
      ? {
          project: activeRow.dataset.project ?? "",
          moduleName: activeRow.dataset.moduleName ?? "",
          line: activeRow.dataset.line ?? "",
          column: activeRow.dataset.column ?? "",
          code: activeRow.dataset.code ?? "",
          face: activeRow.dataset.face ?? "",
        }
      : null;

    // Worst first, then by where they are, so the order does not depend on which module the
    // engine happened to analyse first. Severities the developer pressed out stay out of the
    // list; every other surface - badges, squiggles, tree - keeps the full picture.
    const sorted = visible.sort(
      (a, b) =>
        SEVERITY_RANK[a.severity] - SEVERITY_RANK[b.severity] ||
        collator.compare(a.module, b.module) ||
        a.line - b.line ||
        a.column - b.column,
    );

    if (sorted.length === 0) {
      this.panelList.replaceChildren(this.emptyPanel(inScope.length));
      this.publishProblemCounts();
      return;
    }

    // A module name findings know from more than one project names its project in each row,
    // the way the tabs do; a unique name stays bare.
    const findingHomes = new Map<string, Set<string>>();
    for (const finding of this.findings) {
      const lower = finding.module.toLowerCase();
      let homes = findingHomes.get(lower);
      if (!homes) {
        homes = new Set();
        findingHomes.set(lower, homes);
      }
      homes.add((finding.project ?? "").toLowerCase());
    }

    // A LIST NOBODY CAN READ IS NOT WORTH BUILDING. One malformed `End Function` in a
    // 7,200-procedure module has the analyzer report every later procedure as declared inside
    // one, and the pane then built a row per finding: 36,005 nodes and a 283,239px list, at
    // 182ms of layout, on every publish (measured 2026-08-21). Nobody scrolls seven thousand
    // rows - they narrow the scope, which the two selects above are for - so the pane draws
    // the worst of them and says plainly how many it is not drawing.
    const drawn = sorted.slice(0, PROBLEMS_DRAWN_AT_MOST);
    const fragment = document.createDocumentFragment();

    for (const finding of drawn) {
      const collides = (findingHomes.get(finding.module.toLowerCase())?.size ?? 0) > 1;

      const row = document.createElement("div");
      row.className = `row ${finding.severity}`;
      row.setAttribute("role", "listitem");
      row.tabIndex = 0;
      row.dataset.moduleName = finding.module;
      row.dataset.line = String(finding.line);
      row.dataset.column = String(finding.column);
      row.dataset.project = finding.project ?? "";
      row.dataset.code = finding.code ?? "";
      row.dataset.face = finding.face ?? "";

      // The severity is carried by a glyph and by the text, never by colour alone.
      const mark = document.createElement("span");
      mark.className = "mark";
      mark.textContent = SEVERITY_MARK[finding.severity];
      mark.setAttribute("aria-label", finding.severity);

      const body = document.createElement("div");
      body.className = "body";

      const message = document.createElement("div");
      message.className = "message";
      message.textContent = finding.message;

      const where = document.createElement("div");
      where.className = "where";
      where.textContent =
        `${finding.module}` +
        (finding.face === "pq" ? " [PQ]" : "") +
        (collides && finding.project ? ` (${finding.project})` : "") +
        ` (${finding.line}, ${finding.column})` +
        (finding.code ? `   ${finding.code}` : "");

      body.append(message, where);
      row.append(mark, body);
      fragment.appendChild(row);
    }

    if (sorted.length > drawn.length) {
      const more = document.createElement("div");
      more.className = "panel-more";
      more.dataset.sf = "xl-panel-more";
      more.textContent =
        `${sorted.length.toLocaleString()} problems here. ` +
        `Showing the first ${drawn.length.toLocaleString()} - narrow by file or module to see the rest.`;
      fragment.appendChild(more);
    }

    this.panelList.replaceChildren(fragment);
    if (scrollTop !== 0) {
      this.panelList.scrollTop = scrollTop;
    }
    if (focusedProblem) {
      const target = [...this.panelList.querySelectorAll<HTMLElement>(".row[data-line]")].find(
        (el) =>
          (el.dataset.project ?? "") === focusedProblem.project &&
          (el.dataset.moduleName ?? "") === focusedProblem.moduleName &&
          (el.dataset.line ?? "") === focusedProblem.line &&
          (el.dataset.column ?? "") === focusedProblem.column &&
          (el.dataset.code ?? "") === focusedProblem.code &&
          (el.dataset.face ?? "") === focusedProblem.face,
      );
      target?.focus({ preventScroll: true });
    }

    this.publishProblemCounts();
  }

  /**
   * What the list says when it has no rows to show. An empty pane with no cause reads as a
   * broken pane, and each of the three ways to arrive here has a different answer: nothing is
   * wrong anywhere, nothing is wrong HERE while something is wrong elsewhere, or the severity
   * toggles are holding everything back. The scoped case carries its own way out.
   */
  private emptyPanel(inScope: number): HTMLElement {
    const empty = document.createElement("div");
    empty.className = "panel-empty";
    empty.dataset.sf = "xl-panel-empty";
    const said = document.createElement("span");
    empty.appendChild(said);

    if (inScope > 0) {
      const byText = this.problemsFilterText.trim().length > 0;
      said.textContent = byText
        ? inScope === 1
          ? uiT("ui.vbide.problems.emptyHiddenByTextOne")
          : uiT("ui.vbide.problems.emptyHiddenByTextMany", { count: inScope })
        : inScope === 1
          ? uiT("ui.vbide.problems.emptyHiddenBySeverityOne")
          : uiT("ui.vbide.problems.emptyHiddenBySeverityMany", { count: inScope });
      const clearBtn = document.createElement("button");
      clearBtn.type = "button";
      clearBtn.className = "panel-empty-act";
      clearBtn.dataset.sf = "@act";
      clearBtn.textContent = uiT("ui.vbide.problems.clearFilters");
      clearBtn.addEventListener("click", () => {
        this.problemsFilterText = "";
        const input = this.problemsFilters.querySelector<HTMLInputElement>("#problems-text-filter");
        if (input) {
          input.value = "";
        }
        for (const group of Object.keys(this.severityFilters) as SeverityGroup[]) {
          this.severityFilters[group] = true;
          this.problemsFilters
            .querySelector(`[data-severity-filter="${group}"]`)
            ?.setAttribute("aria-pressed", "true");
        }
        this.renderPanel();
      });
      empty.appendChild(clearBtn);
      return empty;
    }

    // Unscoped and nothing in scope means nothing anywhere: the analyzer has read every module
    // of every open project and found nothing to say.
    if (this.problemsScope.showsEverything()) {
      said.textContent = uiT("ui.vbide.problems.emptyNoneFound");
      return empty;
    }

    const where = this.problemsScope.scopeName();
    const elsewhere = this.findings.length;
    said.textContent =
      (where
        ? uiT("ui.vbide.problems.emptyInWhere", { where })
        : uiT("ui.vbide.shell.emptyTitle")) +
      (elsewhere > 0 ? ` ${uiT("ui.vbide.problems.elsewhere", { count: elsewhere })}` : "");

    const showAll = document.createElement("button");
    showAll.type = "button";
    showAll.className = "panel-empty-act";
    showAll.dataset.sf = "@act";
    showAll.textContent = uiT("ui.vbide.problems.showAll");
    showAll.addEventListener("click", () => {
      this.problemsScope.reset();
      this.renderPanel();
    });
    empty.appendChild(showAll);
    return empty;
  }

  /**
   * Counts per component change with the findings, so the tree follows them. Filed by
   * (project, module), because a count belongs to one project's module and a shared name
   * must not pool them. The tab badges are the workspace's, fed the same findings - and all
   * of them count the WHOLE workspace, whatever the panel's scope is showing.
   */
  private publishProblemCounts(): void {
    const counts = new Map<string, number>();
    for (const finding of this.findings) {
      // Power Query diagnostics are rendered directly from PowerQueryStore on PQ rows;
      // excluding them here prevents polluting a same-named VBA module in Explorer.
      if (finding.face === "pq") {
        continue;
      }
      const key = problemCountKey(finding.project ?? null, finding.module);
      counts.set(key, (counts.get(key) ?? 0) + 1);
    }

    this.explorer.setProblemCounts(counts);
  }
}
