import type * as monaco from "monaco-editor";
import type { EditorBridge } from "./bridge.js";
import type { Explorer, ExplorerSnapshot } from "./explorer.js";
import type { Workspace, WorkspaceSnapshot } from "./workspace.js";
import type { ScmPaneProbe } from "./scmpane.js";
import type { BookmarkRow, BookmarksPaneState } from "./bookmarkspane.js";
import type { BreakpointPaneRow, BreakpointsPaneState } from "./breakpointspane.js";
import type { CodeTagItem, TagsGroupMode } from "./codetags.js";
import type { TagsPaneState } from "./tagspane.js";
import type { CodeStyleWelcomeSnapshot } from "./codestylewelcome.js";
import type { LanguageDialogSnapshot } from "./languagedialog.js";
import type { LensDrawn, LensReading } from "./lenses.js";
import type { VimModeState } from "./vimmode.js";

export interface LongTask {
  startedAt: number;
  durationMs: number;
  /** For a long-animation-frame: the script and the call that ran it. Empty for a bare longtask. */
  attribution: string;
}

export interface DialogSnapshot {
  id: string;
  title: string;
}

export interface UiSnapshot {
  workspace: WorkspaceSnapshot;
  explorer: ExplorerSnapshot;
  /** Panes and whether each is showing. */
  panes: { name: string; title: string; open: boolean }[];
  /** Page-side dialogs: settings, help, sponsor, references, object browser. */
  dialogs: DialogSnapshot[];
  /** What has not arrived yet, so a blank surface can be told from a slow one. */
  waiting: { documents: string[]; hostActive: unknown; stoppedRows: number };
  /**
   * The editor the keyboard would reach, and what it holds.
   *
   * `host` is a DIFFERENT editor whenever the active group is not the one showing the
   * host-active module, which a split makes ordinary. Anything driven through the host lands
   * there, so anything measuring the host has to read there: a caret trip that set the host's
   * caret and read the active group's waited four seconds for two editors that were never
   * going to agree (2026-08-07). Null when no group is showing the host-active module.
   */
  focus: {
    model: string | null;
    hasFocus: boolean;
    line: number;
    column: number;
    host: { model: string; line: number; column: number } | null;
  };
  settings: Record<string, unknown>;
  /** Whether the empty view is up, which is a different thing from having no tabs. */
  emptyViewShown: boolean;
  /** The Properties panel: the component it is showing, its kind, and every row it draws. */
  properties: {
    component: string;
    kind: string;
    rows: {
      name: string;
      value: string;
      writable: boolean;
      boolean: boolean;
      options?: string[] | null;
      swatch?: string | null;
      picture?: boolean;
      previewBytes?: number;
    }[];
  };
  /**
   * What the status line is saying right now, empty when it is saying nothing.
   *
   * The status bar was in no snapshot at all, so a whole class of behaviour - an action declined
   * with an explanation - could be driven and could not be observed. The condition that forced it
   * is the engine's cold start, which now holds a notice for the seconds before language features
   * work, and a held notice that fails to clear is exactly the defect nobody would see in a test.
   */
  statusNotice: string;
  /**
   * The status bar's other two readouts, read from the elements the render writes: the caret
   * position ("Ln 4, Col 7") and the module name. They complete what statusNotice started - the
   * caret readout is the one place the developer SEES where a Run would land, so a readout that
   * drifts from the native caret is the misdirection debugger-features exists to catch, and
   * until these were here it could drive the caret and never ask what the bar claimed.
   */
  statusPosition: string;
  statusModule: string;
  /**
   * The procedure the caret is in, as the bar reads it: "Sub Recalculate", "(Declarations)"
   * above the first procedure, "" with no code module showing (#23). Computed on the page
   * from the text; `state.procedureAtCaret` is the native editor's answer to the same question,
   * and the folders suite holds the two to each other line by line.
   */
  statusProcedure: string;
  /**
   * The line the current-statement marker is drawn on, or null when none is drawn.
   *
   * The one thing on screen that claims to say where execution is, and until this existed it
   * could only be read by scraping a decoration class out of the DOM. Issue #9's photograph is
   * this marker on an `Enum` member of a module that had never run, and no probe could have
   * caught that: the surface knew the number and nothing asked it.
   */
  currentLine: number | null;
  /**
   * The sync dialog while it is open, null otherwise: direction, folder, mode, busy, the
   * status sentence, and every row with its tick. Before this the dialog's rows could only be
   * read by querySelector from a harness file, which is a test of the selector as much as of
   * the dialog - and the one thing that catches the api and the dialog disagreeing about an
   * import is comparing exactly this against the sync route's plan.
   */
  sync: {
    direction: string;
    folder: string;
    mode: string;
    busy: boolean;
    status: string;
    rows: { file: string; status: string; detail: string; ticked: boolean; actionable: boolean }[];
  } | null;
  /**
   * The change log as the Changes pane is drawing it: which project, which files it can be
   * pointed at, the newest round marked reviewed, and the rounds with one row per module. Null
   * before the pane has been built.
   */
  /**
   * The agent card while it stands, null otherwise: whether the api door is open, and the
   * instruction text as it is - which is what a developer would paste, read from the box they
   * would paste it out of rather than rebuilt here from the same inputs.
   */
  agent: {
    open: boolean;
    api: boolean;
    busy: boolean;
    text: string;
    copied: boolean;
  } | null;

  /**
   * The extract dialog while it stands, null otherwise. `refused` is the refusal a developer is
   * reading, in the dialog's own words: a check that asserts on it is asserting on what they see
   * rather than on a message the host sent that nothing may have shown.
   */
  extract: {
    open: boolean;
    name: string;
    busy: boolean;
    refused: string | null;
  } | null;
  /** Startup language welcome / Select Language modal state when open, null otherwise. */
  languageDialog: LanguageDialogSnapshot | null;
  /** Startup Code Style welcome modal state when open, null otherwise. */
  codeStyleWelcome: CodeStyleWelcomeSnapshot | null;
  changes: {
    project: string;
    files: string[];
    acceptedAt: number;
    busy: boolean;
    rounds: {
      round: number;
      by: string;
      label: string | null;
      open: boolean;
      accepted: boolean;
      modules: { module: string; added: number; removed: number; held: boolean }[];
    }[];
    showing: string | null;
    full: boolean;
  } | null;
  /** The Source Control pane's state, or null before one has been built. */
  scm: ReturnType<ScmPaneProbe["state"]> | null;
  /** The blame layer for the model on screen: on, how many lines carry a hint, how many do not. */
  blame: {
    on: boolean;
    lines: number;
    uncommitted: number;
    painted: number;
    refused: string | null;
  };
  /**
   * The lenses above procedures in the editor on screen. `planned` is every lens the module
   * should carry, with what each says once the editor has asked (null until its lens has been
   * shown); `drawn` is what the editor actually drew, line by line, read off the page; and
   * `countsAsked` is how many counts have been asked of the host since the page loaded, which is
   * what the feature costs.
   */
  lenses: { planned: LensReading[]; drawn: LensDrawn[]; countsAsked: number };
  /**
   * Vim mode (#173), as the status bar shows it for the editor that last had the caret: whether
   * the setting is on, the mode ("normal", "insert", "visual", "visual line", "visual block",
   * "replace"), the keys of a command still being typed, the label drawn, the `:` or `/` line's
   * text while one is open, and what Vim last said.
   */
  vim: VimModeState;
  /**
   * The minimap (#283): the setting, and for every editor group in order whether its editor has
   * the minimap on and how wide the editor's own layout drew it. `width` is 0 where it is hidden,
   * which is what the developer sees rather than what was asked for.
   */
  minimap: { setting: boolean; groups: { enabled: boolean; width: number }[] };
  /** Main-thread stalls over 50ms, worst first. What the surface felt like, in numbers. */
  longTasks: LongTask[];
  /** Token sets refused because their offsets did not describe the text on screen. */
  semanticMisfits: number;
  /** How many models and documents are alive, since a leak shows here first. */
  census: { models: number; documents: number };
  /** The find/replace widget: open, its query and scope, and how many matches it holds. */
  search: {
    open: boolean;
    query: string;
    replacement: string;
    scope: string;
    scopeLabel: string | null;
    matchCase: boolean;
    wholeWord: boolean;
    /** Whether the query is read as a regular expression, and whether it fails to parse as one. */
    regex: boolean;
    codeOnly: boolean;
    preserveCase: boolean;
    invalid: boolean;
    matches: number;
    current: number;
    replaceShown: boolean;
    scopedMatches: number;
    scopedTruncated: boolean;
    scopedReplaced: number;
  };
  /** The bookmark lines of the model on screen, read from its live decorations. */
  bookmarks: number[];
  /** The Bookmarks pane: its file filter (null while it shows every file), the files it offers, and its rows as drawn. */
  bookmarksPane: BookmarksPaneState;
  /** The Breakpoints pane: workbook filter, search query, enabled state, rules, live hits, and drawn rows (#637). */
  breakpointsPane: BreakpointsPaneState;
  /** The Tags pane: grouping, filters, and drawn rows across open projects (#352). */
  tagsPane: TagsPaneState;
  /** Excel Power Query surface state: support flag, modal workbench state, active PQ tab, and workbook counts. */
  powerQuery: {
    supported: boolean;
    stamp: number;
    modalOpen: boolean;
    modalProject: string | null;
    modalQuery: string | null;
    activeTab: { project: string | null; queryName: string; dirty: boolean } | null;
    workbooks: { display: string; queryCount: number; dirtyCount: number }[];
  };
  /**
   * What is at a position, when `ui` was asked with `line`/`column` or `word`.
   *
   * The COLOUR is read off the rendered span, not derived from a token type and a theme map:
   * what a developer means by "is this word the wrong colour" is the pixel, and every step
   * between the tokeniser and the pixel is a step that can be wrong. The squiggles are monaco's
   * markers at that position, which is exactly what draws the underline.
   */
  at: AtPosition | null;
}

export interface AtPosition {
  line: number;
  column: number;
  word: string | null;
  /**
   * Whether the line was ON SCREEN to be read.
   *
   * Monaco builds spans only for the lines in the viewport, so a colour asked for below the
   * fold has no pixel to report and every field under this one is null. That reads identically
   * to "the tokenizer painted nothing", and the two want opposite fixes: this one is answered
   * by `act("reveal", { line })`, that one by looking at the analysis. Told apart here because
   * guessing wrong cost two misfiled issues - xlide_vscode#54 blamed the analyzer, #17 blamed
   * the semantic pass, and both were ten lines of editor and a twenty-line module.
   */
  rendered: boolean;
  /** The monaco token class on the rendered span, e.g. "mtk12". Null when nothing is rendered. */
  tokenClass: string | null;
  /** The computed colour of that span: what is actually on screen. */
  colour: string | null;
  /** Bold, italic and underline as rendered, since a theme can carry those too. */
  style: { fontWeight: string; fontStyle: string; textDecoration: string } | null;
  /** Every marker covering the position: this is the squiggle. */
  squiggles: {
    severity: string;
    message: string;
    code: string | null;
    owner: string;
    startColumn: number;
    endColumn: number;
  }[];
}

export interface DevSurfaceParts {
  workspace: Workspace;
  explorer: Explorer;
  bridge: EditorBridge;
  /** The Problems pane's fixes for a finding, as its right-click lists them; null when the page holds no text for the module. */
  problemFixes(
    module: string,
    project: string | null,
    line: number,
    column: number,
  ): Promise<{ title: string; run: () => void }[] | null>;
  /** The designer tabs, for driving the markup-apply path a Ctrl+S takes. */
  designer: {
    viewFor(
      module: string,
      project: string | null,
    ): {
      applyDocument(markup: string): Promise<{
        ok: boolean;
        added: string[];
        removed: string[];
        set: number;
        refused?: string | null;
      }>;
      markupText(): string;
      markupCaret(line: number): string;
      setDocument(markup: string): void;
      lintMarkers(): { line: number; message: string; severity: string }[];
      canvasSnapshot(): {
        draft: boolean;
        dirty: boolean;
        undoable: boolean;
        selected: string | null;
        markupLine: number;
        markupColumn: number;
        markupBlock: { from: number; to: number } | null;
        group: string[];
        controls: { name: string; left: number; top: number; width: number; height: number }[];
        containers: { name: string; kind: string; tabs: string[]; open: number; page: string }[];
        pictures: { name: string; bytes: number; where: string }[];
      };
      /** Whether the PROJECTION holds a control of this name, which is a different question
       * from whether the canvas is drawing one: a control on a closed page is both real and
       * undrawn, and selecting it is what opens the page. */
      knows(name: string): boolean;
      /** Whether a Properties row about this target and property is one this document can
       * carry: the form or a control it holds, and an attribute the dialect can spell. */
      spells(target: string, property: string): boolean;
      completions(
        line: number,
        column: number,
      ): {
        label: string;
        detail: string | null;
        documentation: string | null;
        insert: string;
        replaces: { from: number; to: number };
      }[];
      hover(line: number, column: number): string[];
      headerHint(
        line: number,
        column: number,
      ): { label: string; active: number; parameter: string } | null;
      select(name: string, extend?: boolean): void;
      marqueeOver(left: number, top: number, right: number, bottom: number): string;
      arrange(how: string): string;
      zorder(names: string[], front: boolean): string;
      showTabOrder(): string;
      setZoom(what: number | "fit"): string;
      zoomPercent(): number;
      requestEventStub(control: string | null): void;
      dragControl(name: string, dx: number, dy: number, alt?: boolean): string;
      resizeControl(name: string, edge: string, dx: number, dy: number, alt?: boolean): string;
      deleteControl(name: string): string;
      addFromToolbox(kind: string, left: number, top: number): string;
      openTabOn(container: string, which: string): string;
      openTabMenu(container: string, which: string): string;
      format(how: string): Promise<string>;
      copySelection(): string;
      cutSelection(): string;
      pasteClipboard(): string;
      duplicateSelection(): string;
    } | null;
    /** Applies and saves every dirty designer document; sync's export flush rides this. */
    saveDirty(): Promise<{ saved: string[]; refused: string[] }>;
  };
  search: {
    state(): UiSnapshot["search"];
    find(
      query: string,
      options?: {
        scope?: string;
        withReplace?: boolean;
        matchCase?: boolean;
        wholeWord?: boolean;
        regex?: boolean;
        codeOnly?: boolean;
        preserveCase?: boolean;
      },
    ): void;
    open(options?: { scope?: string; withReplace?: boolean; autoScope?: boolean }): void;
    close(): void;
    /**
     * The panel's buttons. `find` types a query and raises `input`, whose only handler searches
     * when the scope is local ("selection", "procedure", "module") - so under "project" or "all"
     * it types and searches nothing until Find All or Replace All is pressed.
     */
    runFindAll(): void;
    setReplacement(text: string): void;
    runReplaceAll(): void;
    runReplaceCurrent(): void;
    goToNextMatch(): void;
    goToPreviousMatch(): void;
    selectAllMatches(): boolean;
  };
  bookmarks: { marksOn(model: monaco.editor.ITextModel): number[] };
  bookmarksPane: {
    rows(): BookmarkRow[];
    state(): BookmarksPaneState;
    showFile(file: string | null): boolean;
    goTo(i: number): boolean;
    removeAt(i: number): boolean;
    clearAll(): void;
  };
  breakpointsPane: {
    rows(): BreakpointPaneRow[];
    state(): BreakpointsPaneState;
    showFile(file: string | null): boolean;
    setQuery(text: string): void;
    goTo(i: number): boolean;
    toggleAt(i: number): boolean;
    removeAt(i: number): boolean;
    setRuleAt(
      i: number,
      input: { condition?: string; hitCountRaw?: string; logMessage?: string },
    ): { ok: boolean; error?: string };
    openRuleEditorFor(
      project: string | null,
      module: string,
      line: number,
      initialFocus?: "condition" | "hitCount" | "logMessage",
    ): void;
    toggleAll(): void;
    clearShown(): void;
    copyShown(): boolean;
  };
  tagsPane: {
    rows(): CodeTagItem[];
    state(): TagsPaneState;
    setGroup(mode: TagsGroupMode): void;
    setTagFilter(tag: string | null): boolean;
    setQuery(text: string): void;
    showFile(file: string | null): boolean;
    goTo(i: number): boolean;
    refresh(): void;
    resetFilters(): void;
  };
  powerQuery: {
    state(): UiSnapshot["powerQuery"];
    openModal(project?: string, queryName?: string): void;
    closeModal(): boolean;
    openCode(project: string, queryName: string, line?: number): void;
    applyTab(project: string, queryName: string): Promise<boolean>;
    refreshList(): Promise<void>;
    preview?(project: string, queryName: string, opts?: Record<string, unknown>): Promise<unknown>;
    load?(
      project: string,
      queryName: string,
      payload: {
        target: "connectionOnly" | "worksheet" | "dataModel" | "worksheetAndModel";
        sheet?: string;
        cell?: string;
      },
    ): Promise<unknown>;
  };
  blame: {
    blameOn(model: monaco.editor.ITextModel): {
      on: boolean;
      lines: number;
      uncommitted: number;
      painted: number;
      refused: string | null;
    };
  };
  lenses: {
    readingOf(editor: monaco.editor.ICodeEditor): LensReading[];
    drawnIn(editor: monaco.editor.ICodeEditor): LensDrawn[];
    press(
      editor: monaco.editor.ICodeEditor,
      line: number,
      title: string,
    ): { did: boolean; detail: string };
    countsAsked(): number;
  };
  vim: { state(): VimModeState };
  panes: {
    list(): { name: string; title: string; open: boolean; permanent: boolean }[];
    /** Moves a pane to a dock side, through the method a real drop calls. */
    moveTo(name: string, side: "left" | "right" | "top" | "bottom"): boolean;
  };
  /**
   * The registered language providers themselves, so the api asks what the editor asks.
   *
   * Not the bridge requests underneath them: every provider refuses to answer for anything but
   * the host-active module, and that refusal is the difference between a feature that works and
   * one that is silent on screen.
   */
  providers: {
    hover: monaco.languages.HoverProvider;
    completion: monaco.languages.CompletionItemProvider;
    signature: monaco.languages.SignatureHelpProvider;
    codeAction: monaco.languages.CodeActionProvider;
    definition: monaco.languages.DefinitionProvider;
    rename: monaco.languages.RenameProvider;
  };
  /**
   * Every use of the symbol at a position, as the references DIALOG is given them.
   *
   * Not a monaco provider: this product deliberately registers none, because Go to References
   * and its peek were gated off in favour of its own list. So the honest mirror is the function
   * the menu entry calls, which is this one.
   */
  referencesAt(position: {
    line: number;
    column: number;
  }): Promise<{ word: string; found: unknown[] } | null>;
  /**
   * Opens the references DIALOG at a position - the same one Shift+F12 opens, through the same
   * lookup referencesAt uses. Answers whether a dialog was opened. The dialog's rendering is the
   * feature (it draws a module with no tab open), so a data-only lookup does not exercise it.
   */
  openReferences(position: { line: number; column: number }): Promise<boolean>;
  openSettings(): void;
  openCodeStyle(): void;
  openCodeStyleWelcome(): void;
  codeStyleWelcomeState(): CodeStyleWelcomeSnapshot | null;
  openLanguageDialog(): void;
  languageDialogState(): LanguageDialogSnapshot | null;
  openSponsors(): void;
  /**
   * The update dialog: bare, opens it the way the wrench's Check for updates does, which also
   * asks the host to check; with a button's action name, presses that button through its own
   * click. Answers what it did.
   */
  updateDialog(button?: string): { did: boolean; detail: string };
  /** What the status line is showing, read from the element the render writes. */
  statusNotice(): string;
  /** The status bar's caret readout ("Ln 4, Col 7"), read the same way. */
  statusPosition(): string;
  /** The status bar's module name, read the same way. */
  statusModule(): string;
  /** The status bar's procedure readout, read the same way. */
  statusProcedure(): string;
  /** Presses a toolbar command by id, through the button's own click, or its group's row. */
  pressToolbar(id: string): { did: boolean; detail: string };
  /** Every command the strip is currently drawing, grouped ones named with their group. */
  toolbarCommands(): { id: string; label: string; disabled: boolean; group?: string }[];
  /** Opens a toolbar group as a hover would, and answers its rows. */
  openToolbarGroup(name: string): { did: boolean; detail: string; rows: string[] };
  /**
   * The Properties panel: what it is showing, and the one way to change a value.
   *
   * It writes real component state through the object model's own setter - renaming a module is
   * the "(Name)" row - and until 2026-08-11 nothing in the api could drive it, read it, or even
   * name it. It was the only user-visible surface with no presence in either direction.
   */
  properties(): {
    component: string;
    kind: string;
    round: number;
    rows: {
      name: string;
      value: string;
      writable: boolean;
      boolean: boolean;
      options?: string[] | null;
      swatch?: string | null;
      picture?: boolean;
      preview?: string;
    }[];
  };
  editProperty(name: string, value: string): boolean;
  /**
   * Changes one setting THROUGH THE PAGE, the way the dialog's own controls do.
   *
   * The `settings` route on the host is a different path and always was a safer one: it reads the
   * stored settings and replaces one field. The page posts what it believes the whole settings
   * object to be, which is where a field can go missing - and one did, silently resetting the
   * chosen sync planner on every unrelated change. Nothing could reach this path, so nothing saw
   * it. The dialog's handlers call exactly this.
   */
  changeSetting(key: string, value: unknown): boolean;
}

export interface ActResult {
  did: boolean;
  detail: string;
  /** What the action found, when it is a question as much as an act. */
  data?: unknown;
  /**
   * `quickFixes` alone: the refactorings the lightbulb asked the engine about and did not offer,
   * each with the planner's own reason - the half of its answer that says an absence was decided
   * rather than a round trip that never came back.
   */
  withheld?: { title: string; refused: string }[];
}
