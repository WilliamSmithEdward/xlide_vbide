/*
 * The search widget: ONE floating search UI where two used to duplicate each other
 * (developer, 2026-08-05: "move the search pane into the search popup window, so we're not
 * duplicating UIs"). Monaco's find widget and the bottom panel's Search tab are both gone;
 * this widget floats where Monaco's find sat and carries the whole job.
 *
 * Scope decides the engine. Module scope is live: matches found in the current model as the
 * query is typed, painted with Monaco's own find-match decoration classes, walked with
 * Enter/F3, replaced through executeEdits so a replace-all is one undoable step that flows
 * the normal didChange path to the host. Project and All scopes ask the host's engine (the
 * panel's old protocol, unchanged) and render the grouped results inside the widget; rows
 * navigate through the same route problem rows use.
 *
 * Monaco's own find cannot be unbundled - the multicursor feature imports its controller
 * module, which self-registers - so this widget's actions claim the keys instead
 * (dynamically added rules outrank built-ins). The command palette still lists Monaco's
 * find entries; that residue is recorded in the handoff.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { showContextMenu } from "./contextmenu.js";
import { expandReplacement, isValidPattern, positionAfterReplacement } from "./searchreplace.js";
import { PatternGuard } from "./patternguard.js";

/** One search hit as the widget draws it; structurally what the host sends. */
export interface SearchMatch {
  project?: string | null;
  module: string;
  line: number;
  column: number;
  length: number;
  preview: string;
}

export interface SearchWidgetHandlers {
  /** Ask the host's engine to search the scope. Returns the request id. */
  search(query: string, matchCase: boolean, wholeWord: boolean, regex: boolean, scope: string): number;
  /** Replace across the scope; answered like a search, plus the replaced count. */
  replaceAll(query: string, matchCase: boolean, wholeWord: boolean, regex: boolean, scope: string, replacement: string): number;
  /** Jump to a result row's line. */
  navigate(module: string, line: number, column: number, selectLine: boolean, project?: string): void;
}

export class SearchWidget {
  /** The active group's editor - the widget searches wherever the developer is. */
  private readonly editorOf: () => monaco.editor.IStandaloneCodeEditor;
  private readonly handlers: SearchWidgetHandlers;

  private get editor(): monaco.editor.IStandaloneCodeEditor {
    return this.editorOf();
  }

  private readonly root: HTMLElement;
  private readonly expandButton: HTMLButtonElement;
  private readonly replaceRow: HTMLElement;
  private readonly findInput: HTMLTextAreaElement;
  private readonly replaceInput: HTMLTextAreaElement;
  private readonly caseButton: HTMLButtonElement;
  private readonly wordButton: HTMLButtonElement;
  private readonly regexButton: HTMLButtonElement;
  private readonly scopeSelect: HTMLSelectElement;
  private readonly counter: HTMLElement;
  private readonly previousButton: HTMLButtonElement;
  private readonly nextButton: HTMLButtonElement;
  private readonly findAllButton: HTMLButtonElement;
  private readonly replaceButton: HTMLButtonElement;
  private readonly replaceAllButton: HTMLButtonElement;
  private readonly results: HTMLElement;

  /** Whether the module-scope match table is showing; it rides every re-find while true. */
  private moduleResultsOpen = false;

  /** Whether the widget is showing; mirrored into a context key PER EDITOR so Escape can be
   * claimed inside whichever editor has it, only while it matters. */
  private readonly openKeys = new Map<monaco.editor.IStandaloneCodeEditor, monaco.editor.IContextKey<boolean>>();
  private isOpen = false;

  /** Find-match paint per editor: all matches and the single current match kept separate so
   * stepping updates one decoration instead of recreating up to thousands. */
  private readonly decorationsBy = new Map<monaco.editor.IStandaloneCodeEditor, monaco.editor.IEditorDecorationsCollection>();
  private readonly currentDecorationsBy = new Map<monaco.editor.IStandaloneCodeEditor, monaco.editor.IEditorDecorationsCollection>();

  private get decorations(): monaco.editor.IEditorDecorationsCollection {
    const editor = this.editor;
    let collection = this.decorationsBy.get(editor);
    if (!collection) {
      collection = editor.createDecorationsCollection([]);
      this.decorationsBy.set(editor, collection);
    }
    return collection;
  }

  private get currentDecorations(): monaco.editor.IEditorDecorationsCollection {
    const editor = this.editor;
    let collection = this.currentDecorationsBy.get(editor);
    if (!collection) {
      collection = editor.createDecorationsCollection([]);
      this.currentDecorationsBy.set(editor, collection);
    }
    return collection;
  }

  private matches: monaco.editor.FindMatch[] = [];
  private current = -1;
  private refindTimer: number | undefined;

  /** The scoped search whose answer is awaited; older answers are ignored. */
  private pendingSearchId = 0;

  /**
   * The last answer to a scoped search, as the host reported it.
   *
   * The module-scope engine below keeps `matches` and `current`; a project or project search is
   * answered by the host and its result lived only in the rows this panel drew. So the two fields
   * a reader would naturally check were 0 and -1 for every scope but one.
   */
  private scopedResult: { matches: number; truncated: boolean; replaced: number; invalid: boolean } | null = null;

  /** Whether the module-scope query is a pattern that does not parse; the counter says so. */
  private invalidPattern = false;

  /** Whether it is one that takes too long to match, which the guard found out off this thread. */
  private runawayPattern = false;
  private readonly guard = new PatternGuard();

  /**
   * Whether the guard is still being asked about the pattern in the box. The matches held are
   * then the last query's, so a replace asked for meanwhile waits here and runs on the answer.
   */
  private verdictPending = false;
  private afterVerdict: (() => void) | null = null;

  constructor(editorOf: () => monaco.editor.IStandaloneCodeEditor, handlers: SearchWidgetHandlers) {
    this.editorOf = editorOf;
    this.handlers = handlers;

    this.root = document.createElement("div");
    this.root.id = "search-widget";
    this.root.hidden = true;

    const findRow = document.createElement("div");
    findRow.className = "search-widget-row";
    this.findInput = this.makeInput("Find", "Search text (Ctrl+Enter for a new line)");
    this.caseButton = this.makeToggle("Aa", "Match case (Alt+C)");
    this.wordButton = this.makeToggle("ab", "Whole word (Alt+W)");
    this.regexButton = this.makeToggle(".*", "Use regular expression (Alt+R)");
    this.scopeSelect = document.createElement("select");
    this.scopeSelect.setAttribute("aria-label", "Search scope");
    for (const [value, label] of [["module", "Module"], ["project", "Project"], ["all", "All projects"]] as const) {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = label;
      this.scopeSelect.appendChild(option);
    }
    this.counter = document.createElement("span");
    this.counter.className = "search-widget-counter";
    this.counter.setAttribute("aria-live", "polite");
    this.findAllButton = this.makeTextButton("Find All");
    this.previousButton = this.makeIconButton("arrow-up", "Previous match (Shift+Enter)");
    this.nextButton = this.makeIconButton("arrow-down", "Next match (Enter)");
    const closeButton = this.makeIconButton("close", "Close (Escape)");
    findRow.append(this.findInput, this.caseButton, this.wordButton, this.regexButton, this.scopeSelect,
      this.findAllButton, this.counter, this.previousButton, this.nextButton, closeButton);

    this.replaceRow = document.createElement("div");
    this.replaceRow.className = "search-widget-row";
    this.replaceInput = this.makeInput("Replace", "Replacement text (Ctrl+Enter for a new line)");
    this.replaceButton = this.makeTextButton("Replace");
    this.replaceAllButton = this.makeTextButton("Replace All");
    this.replaceRow.append(this.replaceInput, this.replaceButton, this.replaceAllButton);

    // The expander: find-only until asked, the way the developer wants it and the way
    // every editor's find widget folds. It spans the input rows' left edge; Ctrl+H forces
    // it open, the chevron remembers its state otherwise.
    this.expandButton = document.createElement("button");
    this.expandButton.type = "button";
    this.expandButton.className = "search-widget-expand";
    this.expandButton.title = "Toggle replace";
    this.expandButton.setAttribute("aria-label", "Toggle replace");
    this.expandButton.setAttribute("aria-expanded", "false");
    const chevron = document.createElement("span");
    chevron.className = "codicon codicon-chevron-right";
    chevron.setAttribute("aria-hidden", "true");
    this.expandButton.appendChild(chevron);
    this.replaceRow.hidden = true;

    const rows = document.createElement("div");
    rows.className = "search-widget-rows";
    rows.append(findRow, this.replaceRow);

    const head = document.createElement("div");
    head.className = "search-widget-head";
    head.append(this.expandButton, rows);

    this.results = document.createElement("div");
    this.results.id = "search-widget-results";
    this.results.setAttribute("role", "list");
    this.results.setAttribute("aria-label", "Search results");
    this.results.hidden = true;

    this.root.append(head, this.results);
    closeButton.addEventListener("click", () => this.close());

    this.wire();
  }

  /**
   * Puts the widget over a group's editor area. Called for the active group at boot and
   * whenever the active group changes, so the widget floats where the developer works.
   */
  attachTo(container: HTMLElement): void {
    if (this.root.parentElement !== container) {
      container.appendChild(this.root);
    }
  }

  /**
   * The active editor changed while the widget may be open: match paint belongs to the new
   * editor's model now, and the stale paint on the old one goes.
   */
  onActiveEditorChanged(): void {
    this.cancelPendingModuleWork();
    if (this.isOpen && this.scope() === "module") {
      this.clearAllDecorations();
      this.findInModule(false);
    }
  }

  private clearAllDecorations(): void {
    for (const collection of this.decorationsBy.values()) {
      collection.clear();
    }
    for (const collection of this.currentDecorationsBy.values()) {
      collection.clear();
    }
  }

  /** The scope the search in flight was asked in; null once the scope has changed under it. */
  private askedScope: string | null = null;

  /** Routes the answer to a scoped search; the bridge calls this on searchResult. */
  showSearchResults(id: number, matches: SearchMatch[], truncated: boolean, replaced: number, invalid = false): void {
    // Ids are monotonic, so "not older than what we asked for last" is the acceptance test.
    // Equality was a race: a transport that answers synchronously - the demo does - delivered
    // the result before the id assignment landed, and the panel ignored its own answer.
    if (!this.isOpen || id < this.pendingSearchId || this.scope() === "module" || this.scope() !== this.askedScope) {
      return;
    }

    this.pendingSearchId = id;

    // KEPT, not only drawn. `matches` and `current` below describe the module-scope engine and
    // are structurally 0 and -1 for every other scope, so a probe reading them after a project
    // search saw "no matches" whatever the panel had just rendered - and a driver that searched
    // nothing looked identical to one that found nothing. Taken from the arguments rather than
    // from the rows, so it is the answer the panel was given and not a re-reading of the DOM.
    this.scopedResult = { matches: matches.length, truncated, replaced, invalid };

    this.results.hidden = false;

    // Said in its own words: "No matches" for a pattern that could not be run reads as an
    // answer about the code.
    // A pattern is checked here before it is asked for, so the host calling it invalid
    // means the engine gave up on it: it ran past its time.
    if (invalid) {
      this.results.replaceChildren(this.note(SearchWidget.RUNAWAY_PATTERN));
      return;
    }

    const fragment = document.createDocumentFragment();

    if (replaced > 0) {
      fragment.appendChild(this.note(
        `${replaced} occurrence${replaced === 1 ? "" : "s"} replaced.`));
    }

    if (matches.length === 0) {
      // A replace answers with no rows. Cut short, it has not reached every match, and
      // "No matches remain" over a project that still holds some is the one thing it must
      // not say.
      fragment.appendChild(this.note(
        replaced > 0 && truncated ? "More matches remain. Replace All again for the rest."
          : replaced > 0 ? "No matches remain." : "No matches."));
      this.results.replaceChildren(fragment);
      return;
    }

    // Group matches by (project, module) so headers show match counts and collapse/expand cleanly.
    const grouped: { key: string; label: string; items: SearchMatch[] }[] = [];
    const byKey = new Map<string, { key: string; label: string; items: SearchMatch[] }>();
    for (const match of matches) {
      const key = `${(match.project ?? "").toLowerCase()}|${match.module.toLowerCase()}`;
      let bucket = byKey.get(key);
      if (!bucket) {
        bucket = {
          key,
          label: match.project ? `${match.module} - ${match.project}` : match.module,
          items: [],
        };
        byKey.set(key, bucket);
        grouped.push(bucket);
      }
      bucket.items.push(match);
    }

    const summaryBar = this.note(
      `${matches.length}${truncated ? "+" : ""} match${matches.length === 1 ? "" : "es"}`
      + (truncated ? " (narrow the query for the rest)" : ""));
    let toggleAllBtn: HTMLButtonElement | null = null;
    const syncToggleAll = (): void => {
      if (!toggleAllBtn) {
        return;
      }
      const headers = [...this.results.querySelectorAll<HTMLButtonElement>(".search-group")];
      const anyOpen = headers.some((h) => h.getAttribute("aria-expanded") !== "false");
      toggleAllBtn.textContent = anyOpen ? "Collapse All" : "Expand All";
    };
    if (grouped.length > 1) {
      const toggleAll = document.createElement("button");
      toggleAllBtn = toggleAll;
      toggleAll.type = "button";
      toggleAll.className = "search-collapse-all";
      toggleAll.textContent = "Collapse All";
      toggleAll.addEventListener("click", () => {
        const headers = [...this.results.querySelectorAll<HTMLButtonElement>(".search-group")];
        const anyOpen = headers.some((h) => h.getAttribute("aria-expanded") !== "false");
        for (const h of headers) {
          h.setAttribute("aria-expanded", anyOpen ? "false" : "true");
          const chev = h.querySelector(".search-group-chevron");
          if (chev) {
            chev.className = `search-group-chevron codicon codicon-chevron-${anyOpen ? "right" : "down"}`;
          }
        }
        for (const r of this.results.querySelectorAll<HTMLElement>(".search-row")) {
          r.hidden = anyOpen;
        }
        syncToggleAll();
      });
      summaryBar.appendChild(toggleAll);
    }
    fragment.appendChild(summaryBar);

    for (const bucket of grouped) {
      const header = document.createElement("button");
      header.type = "button";
      header.className = "search-group";
      header.dataset.group = bucket.key;
      header.setAttribute("aria-expanded", "true");

      const chevron = document.createElement("span");
      chevron.className = "search-group-chevron codicon codicon-chevron-down";
      chevron.setAttribute("aria-hidden", "true");
      const title = document.createElement("span");
      title.className = "search-group-name";
      title.textContent = bucket.label;
      const badge = document.createElement("span");
      badge.className = "search-group-count";
      badge.textContent = String(bucket.items.length);
      header.append(chevron, title, badge);

      const groupKey = bucket.key;
      header.addEventListener("click", () => {
        const expanded = header.getAttribute("aria-expanded") !== "false";
        header.setAttribute("aria-expanded", expanded ? "false" : "true");
        chevron.className = `search-group-chevron codicon codicon-chevron-${expanded ? "right" : "down"}`;
        for (const r of this.results.querySelectorAll<HTMLElement>(`.search-row[data-group="${CSS.escape(groupKey)}"]`)) {
          r.hidden = expanded;
        }
        syncToggleAll();
      });
      fragment.appendChild(header);

      for (const match of bucket.items) {
        const row = document.createElement("button");
        row.type = "button";
        row.className = "search-row";
        row.dataset.group = groupKey;
        row.dataset.copyLine = match.preview.trim();
        row.dataset.copyLocation = `${match.module}:${match.line}`;
        row.setAttribute("role", "listitem");

        const where = document.createElement("span");
        where.className = "search-line";
        where.textContent = String(match.line);
        row.appendChild(where);

        const preview = document.createElement("span");
        preview.className = "search-preview";
        preview.textContent = match.preview.trim();
        preview.title = match.preview;
        row.appendChild(preview);

        const target = match;
        row.addEventListener("click", () => {
          this.handlers.navigate(target.module, target.line, target.column, true, target.project ?? undefined);
        });
        row.addEventListener("contextmenu", (event) => {
          event.preventDefault();
          showContextMenu(event.clientX, event.clientY, [
            {
              label: "Copy Line",
              run: () => { void navigator.clipboard?.writeText(target.preview.trim()).catch(() => {}); },
            },
            {
              label: "Copy Module:Line",
              run: () => { void navigator.clipboard?.writeText(`${target.module}:${target.line}`).catch(() => {}); },
            },
            {},
            {
              label: "Copy All Matches",
              run: () => {
                const all = matches.map((m) => `${m.module} (${m.line}): ${m.preview.trim()}`).join("\n");
                void navigator.clipboard?.writeText(all).catch(() => {});
              },
            },
          ]);
        });

        fragment.appendChild(row);
      }
    }

    this.results.replaceChildren(fragment);
  }

  private static readonly INVALID_PATTERN = "Not a valid regular expression.";

  // An explanation, so it wraps where it has to.
  private static readonly RUNAWAY_PATTERN = "This pattern takes too long to match. Try a simpler one.";

  /** The most lines a box grows to before it scrolls. */
  private static readonly MOST_INPUT_LINES = 6;

  /**
   * A find or replace box. One line until it holds more: text to find or to put in its place
   * can span lines (#259), typed with Ctrl+Enter or pasted, and the box grows with it. Enter
   * alone keeps its job of stepping to the next match.
   */
  private makeInput(placeholder: string, label: string): HTMLTextAreaElement {
    const input = document.createElement("textarea");
    input.rows = 1;
    input.wrap = "off";
    input.spellcheck = false;
    input.autocomplete = "off";
    input.placeholder = placeholder;
    input.title = label;
    input.setAttribute("aria-label", label);
    input.addEventListener("input", () => this.fitInput(input));
    return input;
  }

  /** As many rows as the box has lines, up to the most it grows to. */
  private fitInput(input: HTMLTextAreaElement): void {
    const lines = input.value.split("\n").length;
    input.rows = Math.min(lines, SearchWidget.MOST_INPUT_LINES);
  }

  /** Puts a line break at the caret, as typing one would, and tells the listeners. */
  private breakLine(input: HTMLTextAreaElement): void {
    input.setRangeText("\n", input.selectionStart, input.selectionEnd, "end");
    input.dispatchEvent(new Event("input", { bubbles: true }));
  }

  private makeToggle(text: string, title: string): HTMLButtonElement {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "search-toggle";
    button.textContent = text;
    button.title = title;
    button.setAttribute("aria-pressed", "false");
    return button;
  }

  private makeIconButton(icon: string, title: string): HTMLButtonElement {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "search-widget-icon";
    button.title = title;
    button.setAttribute("aria-label", title);
    const glyph = document.createElement("span");
    glyph.className = `codicon codicon-${icon}`;
    glyph.setAttribute("aria-hidden", "true");
    button.appendChild(glyph);
    return button;
  }

  private makeTextButton(text: string): HTMLButtonElement {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "search-widget-run";
    button.textContent = text;
    return button;
  }

  private scope(): string {
    return this.scopeSelect.value;
  }

  private options(): { matchCase: boolean; wholeWord: boolean; regex: boolean } {
    return {
      matchCase: this.caseButton.getAttribute("aria-pressed") === "true",
      wholeWord: this.wordButton.getAttribute("aria-pressed") === "true",
      regex: this.regexButton.getAttribute("aria-pressed") === "true",
    };
  }

  private wire(): void {
    const retoggle = (button: HTMLButtonElement) => {
      button.addEventListener("click", () => {
        button.setAttribute("aria-pressed", String(button.getAttribute("aria-pressed") !== "true"));
        this.queryChanged();
      });
    };
    retoggle(this.caseButton);
    retoggle(this.wordButton);
    retoggle(this.regexButton);

    this.findInput.addEventListener("input", () => this.queryChanged());
    this.scopeSelect.addEventListener("change", () => this.scopeChanged());
    this.syncScopeControls();

    this.previousButton.addEventListener("click", () => this.previous());
    this.nextButton.addEventListener("click", () => this.next());
    this.replaceButton.addEventListener("click", () => this.replaceCurrent());
    this.replaceAllButton.addEventListener("click", () => this.replaceAllRun());
    this.findAllButton.addEventListener("click", () => {
      if (this.scope() === "module") {
        this.moduleResultsOpen = true;
        this.showModuleResults();
      } else {
        this.runScoped(false);
      }
    });

    this.expandButton.addEventListener("click", () => this.setReplaceShown(this.replaceRow.hidden !== false));

    this.root.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        this.close();
        return;
      }

      if (event.key === "F3") {
        event.preventDefault();
        if (event.shiftKey) { this.previous(); } else { this.next(); }
        return;
      }

      if (event.altKey && !event.ctrlKey && !event.metaKey) {
        const lower = event.key.toLowerCase();
        if (lower === "c") {
          event.preventDefault();
          this.caseButton.click();
          return;
        }
        if (lower === "w") {
          event.preventDefault();
          this.wordButton.click();
          return;
        }
        if (lower === "r") {
          event.preventDefault();
          this.regexButton.click();
          return;
        }
      }

      if (event.key === "Enter" && event.ctrlKey && event.altKey && !this.replaceRow.hidden) {
        event.preventDefault();
        this.replaceAllButton.click();
        return;
      }

      if ((event.key === "ArrowDown" || event.key === "ArrowUp" || event.key === "Home" || event.key === "End")
        && event.target instanceof HTMLElement && this.results.contains(event.target)) {
        const rows = [...this.results.querySelectorAll<HTMLElement>(".search-group, .search-row:not([hidden])")];
        const hit = event.target.closest<HTMLElement>(".search-group, .search-row");
        const idx = hit ? rows.indexOf(hit) : -1;
        if (idx >= 0 && rows.length > 0) {
          event.preventDefault();
          const next = event.key === "Home"
            ? rows[0]
            : event.key === "End"
              ? rows[rows.length - 1]
              : event.key === "ArrowDown"
                ? rows[Math.min(rows.length - 1, idx + 1)]
                : rows[Math.max(0, idx - 1)];
          next?.focus();
          return;
        }
      }

      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "c"
        && event.target instanceof HTMLElement && this.results.contains(event.target)) {
        const hit = event.target.closest<HTMLElement>(".search-row");
        if (hit?.dataset.copyLine) {
          event.preventDefault();
          void navigator.clipboard?.writeText(hit.dataset.copyLine).catch(() => {});
          return;
        }
      }

      if (event.key === "ArrowDown" && event.target === this.findInput && !this.findInput.value.includes("\n")) {
        const first = this.results.querySelector<HTMLElement>(".search-group, .search-row:not([hidden])");
        if (first) {
          event.preventDefault();
          first.focus();
          return;
        }
      }

      // Handle Ctrl+F / Ctrl+H / Ctrl+Shift+F while focus is inside the search widget itself.
      if ((event.ctrlKey || event.metaKey) && !event.altKey) {
        const k = event.key.toLowerCase();
        if (k === "f") {
          event.preventDefault();
          event.stopPropagation();
          this.open(event.shiftKey ? { scope: "project" } : undefined);
          return;
        }
        if (k === "h" && !event.shiftKey) {
          event.preventDefault();
          event.stopPropagation();
          this.open({ withReplace: true });
          return;
        }
      }

      // Ctrl+Enter is a new line in either box, the way VS Code's find box takes one.
      if (event.key === "Enter" && event.ctrlKey
        && (event.target === this.findInput || event.target === this.replaceInput)) {
        event.preventDefault();
        this.breakLine(event.target as HTMLTextAreaElement);
        return;
      }

      if (event.key === "Enter" && event.target === this.findInput) {
        event.preventDefault();
        if (this.scope() === "module") {
          if (event.shiftKey) { this.previous(); } else { this.next(); }
        } else {
          this.runScoped(false);
        }
        return;
      }

      if (event.key === "Enter" && event.target === this.replaceInput) {
        event.preventDefault();
        if (this.scope() === "module") {
          this.replaceCurrent();
        } else {
          this.runScoped(false);
        }
      }
    });

  }

  /**
   * Wires one editor into the widget: the search actions and keys, the Escape claim, and the
   * re-find listeners. Called once per editor as the workspace creates groups, so Ctrl+F
   * works from any group and acts on the group it was pressed in.
   */
  registerOn(editor: monaco.editor.IStandaloneCodeEditor): void {
    const KeyMod = monaco.KeyMod;
    const KeyCode = monaco.KeyCode;

    // The open flag is per editor, because a standalone editor's commands go into a keybinding
    // service shared by every editor on the page and the when-clause is the only scoping there
    // is. Each editor's Escape rule matches only while ITS context says the widget is open.
    const openKey = editor.createContextKey<boolean>("xlideSearchOpen", this.isOpen);
    this.openKeys.set(editor, openKey);

    const disposables: monaco.IDisposable[] = [
      editor.addAction({
        id: "xlide.search.open",
        label: "Find",
        keybindings: [KeyMod.CtrlCmd | KeyCode.KeyF],
        run: () => this.open({ scope: "module" }),
      }),
      editor.addAction({
        id: "xlide.search.replace",
        label: "Replace",
        keybindings: [KeyMod.CtrlCmd | KeyCode.KeyH],
        run: () => this.open({ scope: "module", withReplace: true }),
      }),
      editor.addAction({
        id: "xlide.search.project",
        label: "Search Project",
        keybindings: [KeyMod.CtrlCmd | KeyMod.Shift | KeyCode.KeyF],
        run: () => this.open({ scope: "project" }),
      }),
      editor.addAction({
        id: "xlide.search.next",
        label: "Find Next",
        keybindings: [KeyCode.F3],
        run: () => { if (this.ensureOpenForCycle()) { this.next(); } },
      }),
      editor.addAction({
        id: "xlide.search.previous",
        label: "Find Previous",
        keybindings: [KeyMod.Shift | KeyCode.F3],
        run: () => { if (this.ensureOpenForCycle()) { this.previous(); } },
      }),
      // Registered as an action so its IDisposable cleans up the Escape binding when a split
      // editor disposes; editor.addCommand leaks its rule in the global keybinding registry.
      editor.addAction({
        id: "xlide.search.close",
        label: "Close Find",
        keybindings: [KeyCode.Escape],
        precondition: "xlideSearchOpen",
        run: () => this.close(),
      }),
    ];

    // Module-scope matches ride the text: an edit re-finds after a beat, and a model switch
    // re-finds against the new model - but only for the editor the widget is bound to.
    disposables.push(
      editor.onDidChangeModelContent(() => {
        if (editor !== this.editor || this.root.hidden || this.scope() !== "module" || this.findInput.value.length === 0) {
          return;
        }

        window.clearTimeout(this.refindTimer);
        this.refindTimer = window.setTimeout(() => {
          this.refindTimer = undefined;
          this.findInModule(true);
        }, 150);
      }),
      editor.onDidChangeModel(() => {
        if (editor === this.editor && !this.root.hidden && this.scope() === "module") {
          this.cancelPendingModuleWork();
          this.findInModule(false);
        }
      }),
    );

    const onDispose = editor.onDidDispose(() => {
      this.openKeys.delete(editor);
      this.decorationsBy.get(editor)?.clear();
      this.decorationsBy.delete(editor);
      this.currentDecorationsBy.get(editor)?.clear();
      this.currentDecorationsBy.delete(editor);
      for (const disposable of disposables) {
        disposable.dispose();
      }
      onDispose.dispose();
    });
  }

  /** F3 with the widget closed reopens the last search rather than doing nothing. */
  private ensureOpenForCycle(): boolean {
    if (this.covered) {
      return false;
    }

    if (this.root.hidden) {
      this.open({ scope: "module" });
    }

    return !this.root.hidden && this.findInput.value.length > 0;
  }

  /**
   * What the widget is showing, for the xlide api's `ui` route.
   *
   * Reported from the fields the widget acts on, not scraped from its inputs: the two agreeing
   * is what makes the report worth anything, and a scrape could not tell a stale render from
   * the state.
   */
  state(): {
    open: boolean;
    query: string;
    replacement: string;
    scope: string;
    matchCase: boolean;
    wholeWord: boolean;
    regex: boolean;
    invalid: boolean;
    matches: number;
    current: number;
    replaceShown: boolean;
    scopedMatches: number;
    scopedTruncated: boolean;
    scopedReplaced: number;
  } {
    return {
      open: this.isOpen,
      query: this.findInput.value,
      replacement: this.replaceInput.value,
      scope: this.scopeSelect.value,
      matchCase: this.caseButton.getAttribute("aria-pressed") === "true",
      wholeWord: this.wordButton.getAttribute("aria-pressed") === "true",
      regex: this.regexButton.getAttribute("aria-pressed") === "true",
      // The query is a pattern that does not parse, in whichever scope was asked last.
      invalid: this.scope() === "module"
        ? this.invalidPattern || this.runawayPattern
        : this.scopedResult?.invalid ?? false,
      // MODULE SCOPE ONLY, and the names now say so by having siblings. These two come from the
      // live decorations in the current model, which is a different engine from the host search
      // the other scopes use - so they are 0 and -1 whenever the scope is not "module", however
      // many matches the panel is showing.
      matches: this.matches.length,
      current: this.current,
      replaceShown: !this.replaceRow.hidden,
      // The other scopes' answer, as the host reported it. -1 for "nothing has been asked yet",
      // which is a different state from a search that found nothing.
      scopedMatches: this.scopedResult?.matches ?? -1,
      scopedTruncated: this.scopedResult?.truncated ?? false,
      scopedReplaced: this.scopedResult?.replaced ?? 0,
    };
  }

  /** Types a query and runs the search, the way the find box does when a developer types in it. */
  find(query: string, options?: { scope?: string; matchCase?: boolean; wholeWord?: boolean; regex?: boolean }): void {
    if (this.covered) {
      return;
    }

    if (!this.isOpen) {
      this.open(options?.scope ? { scope: options.scope } : undefined);
    }

    if (options?.scope && this.scopeSelect.value !== options.scope) {
      // Set AND announced. `change` does not fire for a value assigned in script, and everything
      // that reacts to a scope change hangs off that event: clearing the previous scope's
      // decorations, emptying its match table, re-running the search under the new one. Assigning
      // alone left the select reading "project" over a live module-scope result - the same
      // mistake the toggle buttons below are pressed rather than set to avoid, one control over.
      this.scopeSelect.value = options.scope;
      this.scopeSelect.dispatchEvent(new Event("change", { bubbles: true }));
    }

    // The toggles are pressed through their buttons, because pressing them is what runs the
    // handler that re-searches. Setting aria-pressed alone would leave the widget showing one
    // thing and searching by another - the first version accepted matchCase and applied
    // nothing, and a case-sensitive search for `recalculate` still found `Recalculate`.
    for (const [wanted, button] of [
      [options?.matchCase, this.caseButton],
      [options?.wholeWord, this.wordButton],
      [options?.regex, this.regexButton],
    ] as const) {
      if (wanted !== undefined && (button.getAttribute("aria-pressed") === "true") !== wanted) {
        button.click();
      }
    }

    this.findInput.value = query;
    this.findInput.dispatchEvent(new Event("input", { bubbles: true }));
  }

  /**
   * The buttons, as methods, for a driver that has no pointer.
   *
   * `find` above raises an `input` event, and the only handler for that searches when the scope is
   * "module" - so typing a query under any other scope types it and searches nothing. That is the
   * behaviour a person sees too: they type, then press Find All or Enter. These are those presses,
   * going through the same methods the click listeners call rather than round a second path.
   *
   * Replace All is the reason this matters most. It rewrites text across every module of a
   * project, it is the most destructive thing on this surface, and until 2026-08-11 nothing could
   * trigger it except a person with a mouse.
   */
  runFindAll(): void {
    if (this.scope() === "module") {
      this.moduleResultsOpen = true;
      this.showModuleResults();
      return;
    }

    this.runScoped(false);
  }

  /**
   * Types into the replace box and reveals it, which is what a developer does before replacing.
   * The row is hidden until the expander is pressed, and a replace against a hidden box would be
   * a state no person can reach.
   */
  setReplacement(text: string): void {
    if (this.replaceRow.hidden) {
      this.setReplaceShown(true);
    }

    this.replaceInput.value = text;
    this.replaceInput.dispatchEvent(new Event("input", { bubbles: true }));
  }

  runReplaceAll(): void {
    this.replaceAllRun();
  }

  runReplaceCurrent(): void {
    this.replaceCurrent();
  }

  goToNextMatch(): void {
    this.next();
  }

  goToPreviousMatch(): void {
    this.previous();
  }

  /**
   * Stands the widget down while the active tab is not code - a form on the designer, a
   * revision's history - and brings it back with the code.
   *
   * It floats over the group's body whatever that body is showing, and it searches the group's
   * editor, which a designer tab leaves in place underneath. Left up, Find stepped through and
   * Replace All rewrote a module nobody could see.
   */
  setCovered(covered: boolean): void {
    this.covered = covered;
    this.root.hidden = covered || !this.isOpen;
  }

  private covered = false;

  open(options?: { scope?: string; withReplace?: boolean }): void {
    // Nothing to find on a canvas, and the editor underneath is not what is being looked at.
    if (this.covered) {
      return;
    }

    const wasOpen = this.isOpen;
    const scopeSwitched = Boolean(options?.scope && this.scopeSelect.value !== options.scope);
    if (options?.scope && scopeSwitched) {
      this.scopeSelect.value = options.scope;
    }

    const prevQuery = this.findInput.value;
    // A selected run of text is what the developer wants found; multi-line selections
    // keep the previous query, the way every editor treats them.
    const selection = this.editor.getSelection();
    const model = this.editor.getModel();
    if (model && selection && !selection.isEmpty()
      && selection.startLineNumber === selection.endLineNumber) {
      this.findInput.value = model.getValueInRange(selection);
      this.fitInput(this.findInput);
    }
    const queryChanged = this.findInput.value !== prevQuery;

    if (options?.withReplace) {
      this.setReplaceShown(true);
    }

    this.root.hidden = false;
    this.isOpen = true;
    for (const key of this.openKeys.values()) {
      key.set(true);
    }
    if (!wasOpen || scopeSwitched) {
      this.scopeChanged();
    } else if (this.scope() === "module") {
      this.findInModule(false);
    } else if (queryChanged) {
      this.runScoped(false);
    }
    const focused = options?.withReplace && this.findInput.value.length > 0
      ? this.replaceInput
      : this.findInput;
    focused.focus();
    focused.select();
  }

  /** Shows or folds the replace row; the chevron and its announcement follow. */
  private setReplaceShown(shown: boolean): void {
    this.replaceRow.hidden = !shown;
    this.expandButton.setAttribute("aria-expanded", String(shown));
    const chevron = this.expandButton.querySelector(".codicon");
    chevron?.classList.toggle("codicon-chevron-right", !shown);
    chevron?.classList.toggle("codicon-chevron-down", shown);
  }

  private cancelPendingModuleWork(): void {
    this.afterVerdict = null;
    window.clearTimeout(this.refindTimer);
    this.refindTimer = undefined;
  }

  private flushPendingRefind(): void {
    if (this.refindTimer !== undefined) {
      window.clearTimeout(this.refindTimer);
      this.refindTimer = undefined;
      this.findInModule(true);
    }
  }

  close(): void {
    this.cancelPendingModuleWork();
    this.askedScope = null;
    this.root.hidden = true;
    this.isOpen = false;
    for (const key of this.openKeys.values()) {
      key.set(false);
    }
    this.clearAllDecorations();
    this.matches = [];
    this.current = -1;
    this.moduleResultsOpen = false;
    this.editor.focus();
  }

  private queryChanged(): void {
    this.cancelPendingModuleWork();
    if (this.scope() === "module") {
      this.findInModule(false);
    }
  }

  private syncScopeControls(): void {
    const moduleOnlyDisabled = this.scope() !== "module";
    this.previousButton.disabled = moduleOnlyDisabled;
    this.nextButton.disabled = moduleOnlyDisabled;
    this.replaceButton.disabled = moduleOnlyDisabled;
  }

  private scopeChanged(): void {
    this.cancelPendingModuleWork();
    this.syncScopeControls();
    // A result belongs to the scope it was asked in.
    this.scopedResult = null;

    if (this.scope() === "module") {
      this.moduleResultsOpen = false;
      this.results.hidden = true;
      this.results.replaceChildren();
      this.findInModule(false);
    } else {
      this.decorations.clear();
      this.currentDecorations.clear();
      this.matches = [];
      this.current = -1;
      this.counter.textContent = "";
      // The rows go with the scope they answered. A module's Find All table left standing under
      // Project read as the project's matches, and none of its rows did anything when clicked.
      this.moduleResultsOpen = false;
      this.results.replaceChildren();
      this.results.hidden = true;
    }

    // And an answer still on its way was asked in the scope that has just been left.
    this.askedScope = null;
  }

  private runScoped(replace: boolean): void {
    const query = this.findInput.value;
    if (query.length === 0) {
      return;
    }

    const { matchCase, wholeWord, regex } = this.options();
    this.results.hidden = false;

    // A pattern that does not parse is answered here. Nothing is asked of the host, so a
    // Replace All with a broken pattern cannot reach a module.
    if (regex && !isValidPattern(query)) {
      this.askedScope = null;
      this.scopedResult = { matches: 0, truncated: false, replaced: 0, invalid: true };
      this.results.replaceChildren(this.note(SearchWidget.INVALID_PATTERN));
      return;
    }

    this.results.replaceChildren(this.note("Searching..."));

    // Cleared as the question goes out, so "asked and not yet answered" reads as -1 rather than
    // as the previous query's count. A caller polling for the answer needs those to differ.
    this.scopedResult = null;

    this.askedScope = this.scope();
    this.pendingSearchId = replace
      ? this.handlers.replaceAll(query, matchCase, wholeWord, regex, this.scope(), this.replaceInput.value)
      : this.handlers.search(query, matchCase, wholeWord, regex, this.scope());
  }

  private note(text: string): HTMLElement {
    const note = document.createElement("div");
    note.className = "search-note";
    note.textContent = text;
    return note;
  }

  // ---- The module-scope engine: live matches in the current model. ----

  private findInModule(preserveCurrent: boolean): void {
    const model = this.editor.getModel();
    const query = this.findInput.value;
    this.invalidPattern = false;
    this.runawayPattern = false;
    this.verdictPending = false;
    if (!model || query.length === 0) {
      this.afterVerdict = null;
      this.decorations.clear();
      this.currentDecorations.clear();
      this.matches = [];
      this.current = -1;
      this.counter.textContent = "";

      // An emptied query resets the match table too, rather than parking "No matches."
      // over nothing.
      if (this.moduleResultsOpen) {
        this.moduleResultsOpen = false;
        this.results.hidden = true;
        this.results.replaceChildren();
      }

      return;
    }

    const { matchCase, wholeWord, regex } = this.options();
    const separators = wholeWord
      ? this.editor.getOption(monaco.editor.EditorOption.wordSeparators)
      : null;
    const previous = preserveCurrent && this.current >= 0 ? this.matches[this.current]?.range : null;

    // Monaco answers no matches for a pattern it cannot parse, which reads as an answer about
    // the code. Asked first, so the counter can say what is wrong instead.
    this.invalidPattern = regex && !isValidPattern(query);
    this.runawayPattern = false;

    // A pattern is run off this thread first (patternguard.ts): one that never comes back
    // would freeze the page. While it is being asked, what is shown stays shown, and this
    // runs again when the answer is in.
    if (regex && !this.invalidPattern) {
      const verdict = this.guard.verdict(
        query, this.patternFlags(), model.getValue(), this.textKey(model),
        () => { if (this.isOpen && this.scope() === "module") { this.findInModule(preserveCurrent); } });
      if (verdict === "pending") {
        this.verdictPending = true;
        return;
      }

      this.runawayPattern = verdict === "runaway";
    }

    // With a pattern each match carries what it captured, which a replacement may name. A
    // query typed over several lines is matched across them by Monaco itself.
    this.matches = this.invalidPattern || this.runawayPattern
      ? []
      : model.findMatches(query, false, regex, matchCase, separators, regex, 10000);

    if (this.matches.length === 0) {
      this.current = -1;
    } else if (previous) {
      this.current = this.nearestMatch(previous.getStartPosition());
    } else {
      this.current = this.nearestMatch(this.editor.getPosition() ?? new monaco.Position(1, 1));
    }

    this.decorate();
    this.updateCounter();

    if (this.moduleResultsOpen) {
      this.showModuleResults();
    }

    // What was asked for while the guard was answering, now that the matches are this query's.
    const waiting = this.afterVerdict;
    this.afterVerdict = null;
    waiting?.();
  }

  private patternFlags(): string {
    return `gmu${this.options().matchCase ? "" : "i"}`;
  }

  private textKey(model: monaco.editor.ITextModel): string {
    return `${model.uri.toString()}#${model.getVersionId()}`;
  }

  /**
   * After a replace of this widget's own: the pattern ran over the text a moment ago, so it
   * is taken as safe over what the replace made, and the matches can be read back at once.
   */
  private vouchForPattern(): void {
    const model = this.editor.getModel();
    if (model && this.options().regex) {
      this.guard.vouch(this.findInput.value, this.patternFlags(), this.textKey(model));
    }
  }

  /**
   * The module-scope match table: every match as a clickable line-and-preview row under the
   * inputs, refreshed by every re-find while open, so the rows always mirror the matches the
   * counter is counting. A row's click selects and reveals its match in the editor.
   */
  private showModuleResults(): void {
    if (this.findInput.value.length === 0) {
      // A Find All with nothing typed is a no-op; the emptied-query reset lives in
      // findInModule, which every query change runs through.
      this.moduleResultsOpen = false;
      return;
    }

    const scrollTop = this.results.scrollTop;
    this.results.hidden = false;

    if (this.invalidPattern) {
      this.results.replaceChildren(this.note(SearchWidget.INVALID_PATTERN));
      return;
    }

    if (this.runawayPattern) {
      this.results.replaceChildren(this.note(SearchWidget.RUNAWAY_PATTERN));
      return;
    }

    if (this.matches.length === 0) {
      this.results.replaceChildren(this.note("No matches."));
      return;
    }

    const fragment = document.createDocumentFragment();
    const shown = Math.min(this.matches.length, 500);
    fragment.appendChild(this.note(
      `${this.matches.length} match${this.matches.length === 1 ? "" : "es"}`
      + (shown < this.matches.length ? ` (showing the first ${shown})` : "")));

    const model = this.editor.getModel();
    for (let i = 0; i < shown; i++) {
      const match = this.matches[i];
      if (!match) {
        continue;
      }
      const range = match.range;

      const row = document.createElement("button");
      row.type = "button";
      row.className = "search-row";
      row.setAttribute("role", "listitem");

      const where = document.createElement("span");
      where.className = "search-line";
      where.textContent = String(range.startLineNumber);
      row.appendChild(where);

      const preview = document.createElement("span");
      preview.className = "search-preview";
      const line = model?.getLineContent(range.startLineNumber) ?? "";
      row.dataset.copyLine = line.trim();
      preview.textContent = line.trim();
      preview.title = line;
      row.appendChild(preview);

      const index = i;
      row.addEventListener("click", () => {
        // The table re-renders with every re-find, so the index matches the live list
        // unless an edit landed in the same beat; a stale click is dropped, not misaimed.
        if (this.scope() === "module" && index < this.matches.length) {
          this.current = index;
          this.step(0);
        }
      });

      fragment.appendChild(row);
    }

    this.results.replaceChildren(fragment);
    if (scrollTop !== 0) {
      this.results.scrollTop = scrollTop;
    }
  }

  /** The first match at or after the position, wrapping to the first match. */
  private nearestMatch(position: monaco.Position): number {
    for (let i = 0; i < this.matches.length; i++) {
      if (this.matches[i]?.range.getStartPosition().isBefore(position) === false) {
        return i;
      }
    }

    return 0;
  }

  private decorate(): void {
    this.decorations.set(this.matches.map((match) => ({
      range: match.range,
      options: {
        className: "findMatch",
        stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        overviewRuler: {
          color: { id: "editorOverviewRuler.findMatchForeground" },
          position: monaco.editor.OverviewRulerLane.Center,
        },
      },
    })));
    this.decorateCurrent();
  }

  private decorateCurrent(): void {
    const active = this.current >= 0 ? this.matches[this.current] : undefined;
    this.currentDecorations.set(active ? [{
      range: active.range,
      options: {
        className: "currentFindMatch",
        zIndex: 1,
        stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        overviewRuler: {
          color: { id: "editorOverviewRuler.findMatchForeground" },
          position: monaco.editor.OverviewRulerLane.Center,
        },
      },
    }] : []);
  }

  private updateCounter(): void {
    if (this.findInput.value.length === 0) {
      this.counter.textContent = "";
    } else if (this.invalidPattern) {
      this.counter.textContent = "Invalid pattern";
    } else if (this.runawayPattern) {
      this.counter.textContent = "Pattern too slow";
    } else if (this.matches.length === 0) {
      this.counter.textContent = "No results";
    } else {
      this.counter.textContent = `${this.current + 1} of ${this.matches.length}`;
    }
  }

  private next(): void {
    if (this.scope() === "module") {
      this.flushPendingRefind();
      if (!this.verdictPending && this.matches.length > 0) {
        const currentRange = this.matches[this.current]?.range;
        const sel = this.editor.getSelection();
        if (currentRange && (!sel
          || sel.startLineNumber !== currentRange.startLineNumber
          || sel.startColumn !== currentRange.startColumn
          || sel.endLineNumber !== currentRange.endLineNumber
          || sel.endColumn !== currentRange.endColumn)) {
          this.step(0);
          return;
        }
      }
    }
    this.step(1);
  }

  private previous(): void {
    this.step(-1);
  }

  private step(direction: number): void {
    if (this.scope() !== "module") {
      return;
    }

    this.flushPendingRefind();
    if (this.verdictPending) {
      this.afterVerdict = () => this.step(direction);
      return;
    }

    if (this.matches.length === 0) {
      return;
    }

    this.current = (this.current + direction + this.matches.length) % this.matches.length;
    const range = this.matches[this.current]?.range;
    if (!range) {
      return;
    }
    this.editor.setSelection(range);
    this.editor.revealRangeInCenterIfOutsideViewport(range);
    this.decorateCurrent();
    this.updateCounter();
  }

  private replaceCurrent(): void {
    if (this.scope() !== "module") {
      return;
    }

    this.flushPendingRefind();

    if (this.verdictPending) {
      this.afterVerdict = () => this.replaceCurrent();
      return;
    }

    if (this.current < 0 || this.matches.length === 0) {
      return;
    }

    const range = this.matches[this.current]?.range;
    if (!range) {
      return;
    }
    const start = range.getStartPosition();
    const replacement = this.replacementFor(this.matches[this.current]);
    const end = positionAfterReplacement(start.lineNumber, start.column, replacement);
    const afterEnd = new monaco.Position(end.lineNumber, end.column);
    this.editor.pushUndoStop();
    const applied = this.editor.executeEdits("xlide-search", [{ range, text: replacement }]);
    this.editor.pushUndoStop();
    if (!applied) {
      return;
    }
    window.clearTimeout(this.refindTimer);
    this.refindTimer = undefined;
    this.vouchForPattern();
    this.findInModule(false);
    if (this.matches.length > 0) {
      this.current = this.nearestMatch(afterEnd);
      this.step(0);
    }
  }

  private replaceAllRun(): void {
    if (this.scope() !== "module") {
      this.runScoped(true);
      return;
    }

    this.flushPendingRefind();

    if (this.verdictPending) {
      this.afterVerdict = () => this.replaceAllRun();
      return;
    }

    if (this.matches.length === 0) {
      return;
    }

    // One executeEdits, so the whole replace is one undo step and flows the same
    // didChange path as typing; the host and engine learn of it the ordinary way.
    const count = this.matches.length;
    this.editor.pushUndoStop();
    const applied = this.editor.executeEdits("xlide-search",
      this.matches.map((match) => ({ range: match.range, text: this.replacementFor(match) })));
    this.editor.pushUndoStop();
    if (!applied) {
      return;
    }
    window.clearTimeout(this.refindTimer);
    this.refindTimer = undefined;
    this.vouchForPattern();
    this.findInModule(false);
    this.counter.textContent = `${count} replaced`;
  }

  /**
   * What a match becomes: the replace box as written for a plain query, and for a pattern the
   * same with `$1`, `$&`, `$$`, `\n` and `\t` worked out from what this match captured.
   */
  private replacementFor(match: monaco.editor.FindMatch | undefined): string {
    const { regex } = this.options();
    const model = this.editor.getModel();
    const groups = match?.matches
      ?? (match && model ? [model.getValueInRange(match.range, monaco.editor.EndOfLinePreference.LF)] : []);
    return expandReplacement(this.replaceInput.value, groups, regex);
  }
}
