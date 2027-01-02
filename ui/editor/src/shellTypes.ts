import {
  ComponentKind,
  type ExplorerProcedure,
  type ExplorerSort,
  type ExplorerView,
} from "./explorer.js";
import { compareLocaleStrings } from "./i18n.js";
import type { CommandRef } from "./toolbar.js";

export type FindingSeverity = "error" | "warning" | "info" | "hint";

export const NAME_COLLATOR: Pick<Intl.Collator, "compare"> = {
  compare: (left: string, right: string) => compareLocaleStrings(left, right),
};

export function findingsEqual(
  left: readonly ShellFinding[],
  right: readonly ShellFinding[],
): boolean {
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

export interface ShellHandlers {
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
  /** A toolbar or host command was chosen. */
  command(command: CommandRef): void;
  /** Whether an editor command exists in this build. Buttons for missing ones are not drawn. */
  commandAvailable(command: CommandRef): boolean;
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
  /** Formats a diagnostic code with its localized rule title (`<title> (<code>)`) when available (#606). */
  formatRuleLabel?(code: string): string;
  /** The developer asked for the analyzer rules dialog, focused on one rule when named. */
  openAnalysisRules(focusCode?: string): void;
  /** Whether `code` belongs to the Code Style rule set rather than the host analyzer (#673). */
  isCodeStyleRule?(code: string): boolean;
  /** Whether the Code Style rule supports auto-fixing in place (#673). */
  canFixCodeStyleRule?(code: string): boolean;
  /** Runs one Code Style rule across the finding's open module (#673). */
  fixCodeStyleRule?(module: string, project: string | null, code: string): void;
  /** Inserts an inline `'@xlide-style-ignore-next-line: <code>` directive above the finding (#673). */
  suppressCodeStyleFinding?(
    module: string,
    project: string | null,
    line: number,
    code: string,
  ): void;
  /** Unchecks "Show in Problems" for one Code Style rule (#673). */
  hideCodeStyleRuleFromProblems?(code: string): void;
  /** Opens the Code Style settings dialog, optionally focused on one rule (#673). */
  openCodeStyle?(focusRuleCode?: string): void;
  /** The developer entered a line in the Immediate panel. */
  evaluate(text: string): void;
  /** The developer expands or collapses an object in the Locals panel. */
  toggleLocal(index: number, expression: string, depth: number, context: string | null): void;
  /** The developer expands or collapses an array or object in the Watch panel (#608). */
  toggleWatch?(
    index: number,
    expression: string,
    depth: number,
    context?: string | null,
    rootOrdinal?: number,
  ): void;
  /** The developer requested editing a specific top-level Watch row (#636). */
  editWatch?(index: number, expression: string, context: string): void;
  /** The developer requested deleting a specific top-level Watch row (#636). */
  deleteWatch?(index: number, expression: string, context: string): void;
  /** The developer edited a variable value inline in the Locals panel during Break Mode (#549). */
  setLocalValue?(expression: string, value: string): Promise<{ ok: boolean; error?: string }>;
  /** The developer clicked the status-bar Break-Mode Reset badge to review pending edits (#607). */
  reviewBreakEdit?(): void;
  /** Which panel is showing, and whether the panel is open at all. */
  panelChanged(name: string, open: boolean): void;
  /** The developer selected a component in the explorer without opening it. */
  selectComponent(name: string, project?: string | null): void;
  /** Hides Explorer diagnostic problem count badges via the badge context menu (#470). */
  hideExplorerProblemBadges?(): void;
  /** Re-enables Explorer diagnostic problem count badges when hidden. */
  showExplorerProblemBadges?(): void;
  /** Toggles badge visibility for an individual badge-capable tool pane via its tab context menu. */
  togglePaneBadgeHidden?(pane: string): void;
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
  /** The Regions pane came forward; it refreshes fold states for the active module. */
  regionsShown?(): void;
  /** The Outline pane came forward; it refreshes symbols for the active module. */
  outlineShown(): void;
  /** Return keyboard focus to the active code editor. */
  focusEditor?(): void;
  /** Open Monaco's Go to Line widget on the active code editor. */
  goToLine?(): void;
}

export const SEVERITY_MARK: Record<FindingSeverity, string> = {
  error: "x",
  warning: "!",
  info: "i",
  hint: "i",
};

/** One tab: the module, the project it belongs to, and optional non-code face. */
export interface TabIdentity {
  name: string;
  project: string | null;
  face?: string;
  /** Set for a question the PAGE is asking on its own behalf - a designer tab's unapplied
   * edits - where the answer goes back to the caller rather than to the host's held close. */
  answer?: (chosen: "save" | "discard") => void;
}

/** The identity two tabs are the same by. Case-insensitive, the way the host compares names. */
export function tabKey(tab: TabIdentity): string {
  return `${(tab.project ?? "").toLowerCase()}\0${tab.name.toLowerCase()}\0${(tab.face ?? "").toLowerCase()}`;
}

/** What to call a component in a sentence. Falls back to the word that is true of all of them. */
export function kindWord(kind: number): string {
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
export const PROBLEMS_DRAWN_AT_MOST = 500;

export const SEVERITY_RANK: Record<FindingSeverity, number> = {
  error: 0,
  warning: 1,
  info: 2,
  hint: 3,
};

/** The Error List's groups: errors, warnings, and everything informational. */
export type SeverityGroup = "errors" | "warnings" | "messages";

export function severityGroup(severity: FindingSeverity): SeverityGroup {
  switch (severity) {
    case "error":
      return "errors";
    case "warning":
      return "warnings";
    default:
      return "messages";
  }
}
