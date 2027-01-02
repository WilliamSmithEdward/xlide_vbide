import type { ProblemBadgeSummary } from "../badges.js";
import { compareLocaleStrings } from "../i18n.js";
import type { EditorSettings, PersonalWorkbookMode } from "../settings.js";
import type { FolderNode } from "../foldertree.js";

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

/** The layouts the Explorer pane offers: flat Tree, VBE Type groups (#631), and '@Folder tree (#23). */
export type ExplorerView = EditorSettings["explorerView"];
export type ExplorerSort = EditorSettings["explorerSort"];

/** Native VBE-style component type bucket identifiers for Type view (#631). */
export type TypeGroupId = "documents" | "forms" | "designers" | "modules" | "classModules";

/** Canonical VBE order for Type view buckets: host document objects, Forms, Designers, Modules, Class Modules. */
export const TYPE_GROUP_ORDER: readonly TypeGroupId[] = [
  "documents",
  "forms",
  "designers",
  "modules",
  "classModules",
];

/** One non-empty component type bucket inside a project in Type view (#631). */
export interface ExplorerTypeGroup {
  id: TypeGroupId;
  components: ExplorerComponent[];
}

export interface ExplorerProject {
  name: string;
  components: ExplorerComponent[];
  /** The VBE will not expose components until its own password prompt unlocks this project. */
  locked?: boolean;
  /** Excluded from linting, Problems, and Tests (#344). Rendered muted in the explorer. */
  ignored?: boolean;
  /** True for host startup or personal macro/template projects (such as XLSTART files or Normal.dotm, #566). */
  startup?: boolean;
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

/** Power Query tree summary reported inside ExplorerSnapshot. */
export interface ExplorerPowerQuerySnapshot {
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
}

/** The tree as the xlide api reports it. */
export interface ExplorerSnapshot {
  selected: string | null;
  active: string | null;
  attentionProject: string | null;
  unfolded: { module: string; project: string | null } | null;
  /** All currently unfolded modules in expansion order (#579). */
  unfoldedModules: { module: string; project: string | null }[];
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
    startup: boolean;
    expanded: boolean;
    /** Every folder the project's annotations make, parents first, whether the folder view is showing or not. */
    folders: { path: string; expanded: boolean; modules: number }[];
    /** Non-empty native VBE-style component type groups for Type view (#631). */
    typeGroups: { id: TypeGroupId; label: string; expanded: boolean; modules: number }[];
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
  powerQuery?: ExplorerPowerQuerySnapshot;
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
  /** Right click on an unfolded procedure row inside a module. */
  procedureContext?(
    module: string,
    procedure: string,
    line: number,
    project: string | null,
    x: number,
    y: number,
  ): void;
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
  /** Right-click on empty space in Project Explorer (toggles Explorer problem badges). */
  emptyContext?(x: number, y: number): void;
  /** Return focus to the active editor on Escape. */
  focusEditor?(): void;
  /** A line for the host's log, for the defects only the log's data cadence explains. */
  trace?(text: string): void;
}

export interface KindMeta {
  /** The canonical kind spelling for snapshots and internal consumers. */
  type: string;
  /** Canonical UI localization key for the displayed Explorer kind label (#553). */
  labelKey: string;
  icon: string;
  order: number;
}

const KIND_META: Record<number, KindMeta> = {
  [ComponentKind.Document]: {
    type: "document",
    labelKey: "ui.vbide.explorer.kind.document",
    icon: "symbol-namespace",
    order: 0,
  },
  [ComponentKind.Form]: {
    type: "userform",
    labelKey: "ui.vbide.explorer.kind.userform",
    icon: "window",
    order: 1,
  },
  [ComponentKind.ActiveXDesigner]: {
    type: "designer",
    labelKey: "ui.vbide.explorer.kind.designer",
    icon: "window",
    order: 1,
  },
  [ComponentKind.StandardModule]: {
    type: "standard",
    labelKey: "ui.vbide.explorer.kind.standard",
    icon: "symbol-module",
    order: 2,
  },
  [ComponentKind.ClassModule]: {
    type: "class",
    labelKey: "ui.vbide.explorer.kind.class",
    icon: "symbol-class",
    order: 3,
  },
};

const KIND_FALLBACK: KindMeta = {
  type: "module",
  labelKey: "ui.vbide.explorer.kind.module",
  icon: "symbol-module",
  order: 4,
};

export function kindMeta(kind: number): KindMeta {
  return KIND_META[kind] ?? KIND_FALLBACK;
}

/**
 * Whether an Explorer project entry is a host startup or personal project (such as any file inside
 * Excel's XLSTART/alternate startup folder, PERSONAL.XLSB, or Word's STARTUP/Normal.dotm, #470, #566).
 */
export function isPersonalWorkbook(project: Pick<ExplorerProject, "name" | "startup">): boolean {
  if (project.startup === true) {
    return true;
  }
  const leaf = project.name
    .trim()
    .replace(/^.*[/\\]/, "")
    .toLowerCase();
  return leaf === "personal.xlsb" || leaf === "personal.xls";
}

/**
 * Returns projects in display order according to ignored status (#562) and startup/personal project
 * mode (#470, #514, #566):
 * - `"hidden"`: removes startup/personal projects completely from the list.
 * - Active (non-ignored) projects are stably ordered ahead of ignored projects.
 * - `"pinToBottom"` (or legacy `true`): stably pins startup/personal projects to the very bottom.
 * - `"noChange"` (or legacy `false`): keeps startup/personal projects with their active/ignored group.
 */
export function orderExplorerProjects<
  T extends Pick<ExplorerProject, "name" | "ignored" | "startup">,
>(projects: readonly T[], mode: PersonalWorkbookMode | boolean): T[] {
  const visible =
    mode === "hidden" ? projects.filter((project) => !isPersonalWorkbook(project)) : projects;
  if (visible.length <= 1) {
    return [...visible];
  }

  const pinToBottom = mode === true || mode === "pinToBottom";
  const active: T[] = [];
  const ignored: T[] = [];
  const personal: T[] = [];

  for (const project of visible) {
    if (pinToBottom && isPersonalWorkbook(project)) {
      personal.push(project);
    } else if (project.ignored === true) {
      ignored.push(project);
    } else {
      active.push(project);
    }
  }

  return [...active, ...ignored, ...personal];
}

/** The flat tree's default order: documents, forms, modules, classes, and by name within a kind. */
export function componentOrder(a: ExplorerComponent, b: ExplorerComponent): number {
  const left = kindMeta(a.kind);
  const right = kindMeta(b.kind);
  if (left.order !== right.order) {
    return left.order - right.order;
  }
  return compareLocaleStrings(a.name, b.name);
}

/** Module comparator for the active explorer sort setting. */
export function moduleOrder(
  sort: ExplorerSort,
): (a: ExplorerComponent, b: ExplorerComponent) => number {
  if (sort === "name") {
    return (a, b) => compareLocaleStrings(a.name, b.name);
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

const KIND_FOLDER_KEYS: Readonly<Record<string, string>> = {
  Documents: "ui.vbide.explorer.folder.documents",
  Forms: "ui.vbide.explorer.folder.forms",
  Designers: "ui.vbide.explorer.folder.designers",
  Modules: "ui.vbide.explorer.folder.modules",
  "Class Modules": "ui.vbide.explorer.folder.classModules",
};

/** Returns the localization key for a default kind-fallback folder name, or null for user folders. */
export function kindFolderLabelKey(name: string): string | null {
  return KIND_FOLDER_KEYS[name] ?? null;
}

export function kindFolderOrder(name: string): number {
  return KIND_FOLDER_RANK[name] ?? 99;
}

/** Maps a VBComponent kind number to its native VBE Type view bucket (#631). */
export function typeGroupIdOf(kind: number): TypeGroupId {
  switch (kind) {
    case ComponentKind.Document:
      return "documents";
    case ComponentKind.Form:
      return "forms";
    case ComponentKind.ActiveXDesigner:
      return "designers";
    case ComponentKind.ClassModule:
      return "classModules";
    default:
      return "modules";
  }
}

/** Returns the localization key for a Type view bucket, using host-appropriate wording for document objects (#631). */
export function typeGroupLabelKey(groupId: TypeGroupId, host?: string | null): string {
  switch (groupId) {
    case "documents":
      switch ((host ?? "").trim().toLowerCase()) {
        case "excel":
          return "ui.vbide.explorer.typeGroup.excelObjects";
        case "word":
          return "ui.vbide.explorer.typeGroup.wordObjects";
        case "powerpoint":
          return "ui.vbide.explorer.typeGroup.powerpointObjects";
        case "access":
          return "ui.vbide.explorer.typeGroup.accessObjects";
        case "outlook":
          return "ui.vbide.explorer.typeGroup.outlookObjects";
        case "visio":
          return "ui.vbide.explorer.typeGroup.visioObjects";
        case "project":
          return "ui.vbide.explorer.typeGroup.projectObjects";
        default:
          return "ui.vbide.explorer.typeGroup.documentObjects";
      }
    case "forms":
      return "ui.vbide.explorer.folder.forms";
    case "designers":
      return "ui.vbide.explorer.folder.designers";
    case "classModules":
      return "ui.vbide.explorer.folder.classModules";
    default:
      return "ui.vbide.explorer.folder.modules";
  }
}

/**
 * Groups a project's components into non-empty VBE-style type buckets in canonical order,
 * preserving the active Tree sort comparator within each group (#631).
 */
export function buildTypeGroups(
  components: readonly ExplorerComponent[],
  sort: ExplorerSort,
): ExplorerTypeGroup[] {
  const buckets = new Map<TypeGroupId, ExplorerComponent[]>();
  for (const component of components) {
    const id = typeGroupIdOf(component.kind);
    let list = buckets.get(id);
    if (!list) {
      list = [];
      buckets.set(id, list);
    }
    list.push(component);
  }

  const order = moduleOrder(sort);
  const groups: ExplorerTypeGroup[] = [];
  for (const id of TYPE_GROUP_ORDER) {
    const list = buckets.get(id);
    if (list && list.length > 0) {
      groups.push({ id, components: [...list].sort(order) });
    }
  }
  return groups;
}

/** How many modules a folder holds, its subfolders included. */
export function countModules(folder: FolderNode<ExplorerComponent>): number {
  return (
    folder.modules.length + folder.folders.reduce((sum, child) => sum + countModules(child), 0)
  );
}

/**
 * One level of indent per folder, as a variable the stylesheet reads. Only set past the root, so
 * the flat tree's rows carry exactly the attributes they always did.
 */
export function indent(row: HTMLElement, depth: number): void {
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
export function diffExcerpt(before: string, after: string): string {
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

/**
 * Formats an internal `problemCountKey` (`project\0module`) into a plain-text label for diagnostic
 * traces so `shim-*.log` stays valid UTF-8 text without embedded NUL (`0x00`) bytes (#687).
 */
export function formatProblemCountKeyForLog(key: string): string {
  const sep = key.indexOf("\0");
  if (sep < 0) {
    return key;
  }
  const project = key.slice(0, sep);
  const module = key.slice(sep + 1).replaceAll("\0", ":");
  return project ? `${project}:${module}` : module;
}

/** The entries that differ between two count maps, capped so the log line stays a line. */
export function countsDelta(
  before: Map<string, ProblemBadgeSummary>,
  after: Map<string, ProblemBadgeSummary>,
): string {
  const names = new Set([...before.keys(), ...after.keys()]);
  const changes: string[] = [];
  for (const name of names) {
    const was = before.get(name);
    const now = after.get(name);
    if (was?.count !== now?.count || was?.badgeType !== now?.badgeType) {
      const format = (entry: ProblemBadgeSummary | undefined): string =>
        entry ? `${entry.count}(${entry.badgeType})` : "-";
      changes.push(`${formatProblemCountKeyForLog(name)} ${format(was)} -> ${format(now)}`);
    }
  }

  const shown = changes.slice(0, 4).join(", ");
  return changes.length > 4 ? `${shown}, +${changes.length - 4} more` : shown;
}

export function previousAncestorTreeItem(root: HTMLElement, row: HTMLElement): HTMLElement | null {
  const level = Number(row.getAttribute("aria-level") ?? "1");
  if (level <= 1) {
    return null;
  }
  const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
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

export function selectorForTreeItem(row: HTMLElement): string | null {
  if (row.dataset.component && row.dataset.inProject) {
    return `[data-in-project="${CSS.escape(row.dataset.inProject)}"][data-component="${CSS.escape(row.dataset.component)}"]`;
  }
  if (row.dataset.project) {
    return `[data-project="${CSS.escape(row.dataset.project)}"]`;
  }
  if (row.dataset.folder !== undefined && row.dataset.folderProject) {
    return `[data-folder-project="${CSS.escape(row.dataset.folderProject)}"][data-folder="${CSS.escape(row.dataset.folder)}"]`;
  }
  if (row.dataset.typeGroup && row.dataset.typeGroupProject) {
    return `[data-type-group-project="${CSS.escape(row.dataset.typeGroupProject)}"][data-type-group="${CSS.escape(row.dataset.typeGroup)}"]`;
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

export function componentAt(event: Event): string | null {
  const item = (event.target as HTMLElement).closest("[data-component]") as HTMLElement | null;
  return item?.dataset.component ?? null;
}

export function projectAt(event: Event): string | null {
  const row = (event.target as HTMLElement).closest("[data-project]") as HTMLElement | null;
  return row?.dataset.project ?? null;
}

export function folderAt(event: Event): { project: string; path: string } | null {
  const row = (event.target as HTMLElement).closest("[data-folder]") as HTMLElement | null;
  if (!row || row.dataset.folder === undefined || !row.dataset.folderProject) {
    return null;
  }
  return { project: row.dataset.folderProject, path: row.dataset.folder };
}

export function typeGroupAt(event: Event): { project: string; group: TypeGroupId } | null {
  const row = (event.target as HTMLElement).closest("[data-type-group]") as HTMLElement | null;
  if (!row || !row.dataset.typeGroup || !row.dataset.typeGroupProject) {
    return null;
  }
  return {
    project: row.dataset.typeGroupProject,
    group: row.dataset.typeGroup as TypeGroupId,
  };
}

export function procedureAt(
  event: Event,
): { module: string; line: number; project?: string } | null {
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
export function projectOf(event: Event): string | undefined {
  const item = (event.target as HTMLElement).closest("[data-component]") as HTMLElement | null;
  return item?.dataset.inProject || undefined;
}
