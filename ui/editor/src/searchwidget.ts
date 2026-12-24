/*
 * The search widget: ONE floating search UI where two used to duplicate each other
 * (developer, 2026-08-05: "move the search pane into the search popup window, so we're not
 * duplicating UIs"). Monaco's find widget and the bottom panel's Search tab are both gone;
 * this widget floats where Monaco's find sat and carries the whole job.
 *
 * Scope decides the engine. Local scopes (Selection, Procedure, Module) are live: matches found
 * in the current model as the query is typed, bounded to tracked selection ranges or the active
 * procedure range, optionally filtered to code-only spans, painted with Monaco's find-match
 * decoration classes, walked with Enter/F3, and replaced through executeEdits (with optional
 * Preserve Case) so a replace-all is one undoable step that flows the normal didChange path to
 * the host. Project and All scopes ask the host's engine and render the grouped results inside
 * the widget with inline match and live replace-diff previews; rows navigate through the same
 * route problem rows use.
 *
 * Monaco's own find cannot be unbundled - the multicursor feature imports its controller
 * module, which self-registers - so this widget's actions claim the keys instead
 * (dynamically added rules outrank built-ins). The command palette still lists Monaco's
 * find entries; that residue is recorded in the handoff.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { showContextMenu } from "./contextmenu.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { PatternGuard } from "./patternguard.js";
import { getModelMParse } from "./powerquery/mLanguage.js";
import {
  describeProcedure,
  procedureAt,
  scanProceduresLines,
  type ProcedureRange,
} from "./procedureat.js";
import {
  buildNonCodeSpans,
  expandReplacement,
  isValidPattern,
  overlapsNonCodeSpan,
  positionAfterReplacement,
  type NonCodeSpan,
} from "./searchreplace.js";

type SearchScope = "selection" | "procedure" | "module" | "project" | "all";

/** One search hit as the widget draws it; structurally what the host sends. */
interface SearchMatch {
  project?: string | null;
  module: string;
  line: number;
  column: number;
  length: number;
  preview: string;
}

interface SearchWidgetHandlers {
  /** Ask the host's engine to search the scope. Returns the request id. */
  search(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    scope: string,
  ): number;
  /** Replace across the scope; answered like a search, plus the replaced count. */
  replaceAll(
    query: string,
    matchCase: boolean,
    wholeWord: boolean,
    regex: boolean,
    codeOnly: boolean,
    preserveCase: boolean,
    scope: string,
    replacement: string,
  ): number;
  /** Jump to a result row's line. */
  navigate(
    module: string,
    line: number,
    column: number,
    selectLine: boolean,
    project?: string,
  ): void;
  /** Optional display name of the active module/query for local Find All copy actions. */
  activeModuleName?: () => string;
}

interface RenderedMatchItem {
  readonly module: string;
  readonly project?: string | null | undefined;
  readonly line: number;
  readonly column: number;
  readonly length: number;
  readonly preview: string;
  readonly replacementText: string | null;
  readonly onActivate: () => void;
}

interface ResolvedProcedureScope {
  readonly range: monaco.Range;
  readonly label: string;
  readonly isDeclarations: boolean;
}

interface CachedProcedures {
  readonly uri: string;
  readonly versionId: number;
  readonly procedures: ProcedureRange[];
}

interface CachedNonCodeSpans {
  readonly uri: string;
  readonly versionId: number;
  readonly languageId: string;
  readonly spans: NonCodeSpan[];
}

interface ScopedPayload {
  readonly id: number;
  readonly matches: SearchMatch[];
  readonly truncated: boolean;
  readonly replaced: number;
  readonly invalid: boolean;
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
  private readonly scopeBar: HTMLElement;
  private readonly scopeBarIcon: HTMLElement;
  private readonly scopeBarLabel: HTMLElement;
  private readonly scopeWidenButton: HTMLButtonElement;
  private readonly findInput: HTMLTextAreaElement;
  private readonly replaceInput: HTMLTextAreaElement;
  private readonly caseButton: HTMLButtonElement;
  private readonly wordButton: HTMLButtonElement;
  private readonly regexButton: HTMLButtonElement;
  private readonly codeOnlyButton: HTMLButtonElement;
  private readonly preserveCaseButton: HTMLButtonElement;
  private readonly scopeSelect: HTMLSelectElement;
  private readonly counter: HTMLElement;
  private readonly previousButton: HTMLButtonElement;
  private readonly nextButton: HTMLButtonElement;
  private readonly closeButton: HTMLButtonElement;
  private readonly findAllButton: HTMLButtonElement;
  private readonly replaceButton: HTMLButtonElement;
  private readonly replaceAllButton: HTMLButtonElement;
  private readonly results: HTMLElement;

  /** Whether the local-scope match table is showing; it rides every re-find while true. */
  private moduleResultsOpen = false;

  /** Whether the widget is showing; mirrored into a context key PER EDITOR so Escape can be
   * claimed inside whichever editor has it, only while it matters. */
  private readonly openKeys = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IContextKey<boolean>
  >();
  private isOpen = false;

  /** Find-match paint per editor: all matches, the active match, visual scope bounds, and
   * tracked selection ranges kept in dedicated collections per editor. */
  private readonly decorationsBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();
  private readonly currentDecorationsBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();
  private readonly scopeDecorationsBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();
  private readonly selectionTrackersBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();

  private get decorations(): monaco.editor.IEditorDecorationsCollection {
    return this.getCollection(this.decorationsBy);
  }

  private get currentDecorations(): monaco.editor.IEditorDecorationsCollection {
    return this.getCollection(this.currentDecorationsBy);
  }

  private get scopeDecorations(): monaco.editor.IEditorDecorationsCollection {
    return this.getCollection(this.scopeDecorationsBy);
  }

  private get selectionTrackers(): monaco.editor.IEditorDecorationsCollection {
    return this.getCollection(this.selectionTrackersBy);
  }

  private getCollection(
    map: Map<monaco.editor.IStandaloneCodeEditor, monaco.editor.IEditorDecorationsCollection>,
  ): monaco.editor.IEditorDecorationsCollection {
    const editor = this.editor;
    let collection = map.get(editor);
    if (!collection) {
      collection = editor.createDecorationsCollection([]);
      map.set(editor, collection);
    }
    return collection;
  }

  private matches: monaco.editor.FindMatch[] = [];
  private current = -1;
  private refindTimer: number | undefined;

  /** Guard set while SearchWidget itself drives editor selection so cursor listeners ignore it. */
  private applyingSearchSelection = false;
  /** Last single match range selected by step(), so switching to Selection does not confuse a
   * search-placed match highlight with a user-drawn range selection. */
  private lastNavigatedRange: monaco.Range | null = null;

  /** Caret anchor used to determine the active procedure in Procedure scope. */
  private procedureAnchorPosition: monaco.Position | null = null;
  /** Active scope description for UI badge and devsurface snapshot. */
  private activeScopeLabel: string | null = null;
  /** True when Selection scope is active and no selection range has been captured yet. */
  private emptySelectionScope = false;

  /** Version-keyed caches for large modules. */
  private cachedProcedures: CachedProcedures | null = null;
  private cachedNonCode: CachedNonCodeSpans | null = null;
  /** Tracks last `(editor, model)` scanned by local tab/editor transitions to avoid double re-finds. */
  private lastLocalEditor: monaco.editor.IStandaloneCodeEditor | null = null;
  private lastLocalModel: monaco.editor.ITextModel | null = null;

  /** Session search and replace input histories (Alt+Up / Alt+Down). */
  private static readonly MAX_HISTORY = 30;
  private readonly findHistory: string[] = [];
  private readonly replaceHistory: string[] = [];
  private findHistoryIndex = -1;
  private replaceHistoryIndex = -1;
  private findHistoryDraft = "";
  private replaceHistoryDraft = "";
  private applyingHistory = false;

  /** The scoped search whose answer is awaited; older answers are ignored. */
  private pendingSearchId = 0;

  /**
   * The last answer to a host-scoped search (Project / All), as the host reported it.
   *
   * Local scopes (Selection, Procedure, Module) keep `matches` and `current`; Project and All
   * are answered by the host and keep `matches = 0` and `current = -1`.
   */
  private scopedResult: {
    matches: number;
    truncated: boolean;
    replaced: number;
    invalid: boolean;
  } | null = null;
  private lastScopedPayload: ScopedPayload | null = null;

  /** Whether the local-scope query is a pattern that does not parse; the counter says so. */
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
    this.root.dataset.sf = "xl-search-widget";
    this.root.hidden = true;

    const findRow = document.createElement("div");
    findRow.className = "search-widget-row";
    findRow.dataset.sf = "@row";
    this.findInput = this.makeInput(
      uiT("ui.webviews.moduleSearch.findPlaceholder"),
      uiT("ui.vbide.search.findAria"),
    );
    this.caseButton = this.makeToggle("Aa", uiT("ui.vbide.search.matchCase"));
    this.wordButton = this.makeToggle("ab", uiT("ui.vbide.search.wholeWord"));
    this.regexButton = this.makeToggle(".*", uiT("ui.vbide.search.useRegex"));
    this.codeOnlyButton = this.makeToggle("{}", uiT("ui.vbide.search.codeOnly"));
    this.scopeSelect = document.createElement("select");
    this.scopeSelect.id = "search-scope";
    this.scopeSelect.setAttribute("aria-label", uiT("ui.vbide.search.scopeAria"));
    this.scopeSelect.title = uiT("ui.vbide.search.scopeTitle");
    for (const [value, key] of [
      ["selection", "ui.vbide.search.scopeSelection"],
      ["procedure", "ui.vbide.search.scopeProcedure"],
      ["module", "ui.vbide.search.scopeModule"],
      ["project", "ui.vbide.search.scopeProject"],
      ["all", "ui.vbide.search.scopeAll"],
    ] as const) {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = uiT(key);
      this.scopeSelect.appendChild(option);
    }
    this.scopeSelect.value = "module";

    this.counter = document.createElement("span");
    this.counter.className = "search-widget-counter";
    this.counter.dataset.sf = "@counter";
    this.counter.setAttribute("aria-live", "polite");
    this.findAllButton = this.makeTextButton(uiT("ui.vbide.search.findAll"));
    this.previousButton = this.makeIconButton("arrow-up", uiT("ui.vbide.search.previousMatch"));
    this.nextButton = this.makeIconButton("arrow-down", uiT("ui.vbide.search.nextMatch"));
    this.closeButton = this.makeIconButton("close", uiT("ui.vbide.search.closeEscape"));
    findRow.append(
      this.findInput,
      this.caseButton,
      this.wordButton,
      this.regexButton,
      this.codeOnlyButton,
      this.scopeSelect,
      this.findAllButton,
      this.counter,
      this.previousButton,
      this.nextButton,
      this.closeButton,
    );

    this.replaceRow = document.createElement("div");
    this.replaceRow.className = "search-widget-row";
    this.replaceRow.dataset.sf = "@row";
    this.replaceInput = this.makeInput(
      uiT("ui.vbide.search.replacePlaceholder"),
      uiT("ui.vbide.search.replaceAria"),
    );
    this.preserveCaseButton = this.makeToggle("AB", uiT("ui.vbide.search.preserveCase"));
    this.replaceButton = this.makeTextButton(uiT("ui.webviews.moduleSearch.replaceOne"));
    this.replaceAllButton = this.makeTextButton(uiT("ui.webviews.moduleSearch.replaceAll"));
    this.replaceRow.append(
      this.replaceInput,
      this.preserveCaseButton,
      this.replaceButton,
      this.replaceAllButton,
    );

    // Compact context pill shown when searching a bounded sub-module scope (Selection or Procedure),
    // naming the exact target range and offering a 1-click escape hatch back to the whole module.
    this.scopeBar = document.createElement("div");
    this.scopeBar.className = "search-scope-bar";
    this.scopeBar.hidden = true;
    this.scopeBarIcon = document.createElement("span");
    this.scopeBarIcon.className = "search-scope-icon codicon codicon-symbol-method";
    this.scopeBarIcon.setAttribute("aria-hidden", "true");
    this.scopeBarLabel = document.createElement("span");
    this.scopeBarLabel.className = "search-scope-label";
    this.scopeWidenButton = document.createElement("button");
    this.scopeWidenButton.type = "button";
    this.scopeWidenButton.className = "search-scope-widen";
    this.scopeWidenButton.textContent = uiT("ui.vbide.search.widenToModule");
    this.scopeWidenButton.title = uiT("ui.vbide.search.widenToModuleTitle");
    this.scopeBar.append(this.scopeBarIcon, this.scopeBarLabel, this.scopeWidenButton);

    // The expander: find-only until asked, the way the developer wants it and the way
    // every editor's find widget folds. It spans the input rows' left edge; Ctrl+H forces
    // it open, the chevron remembers its state otherwise.
    this.expandButton = document.createElement("button");
    this.expandButton.type = "button";
    this.expandButton.className = "search-widget-expand";
    this.expandButton.dataset.sf = "@expand";
    this.expandButton.title = uiT("ui.vbide.search.toggleReplace");
    this.expandButton.setAttribute("aria-label", uiT("ui.vbide.search.toggleReplace"));
    this.expandButton.setAttribute("aria-expanded", "false");
    const chevron = document.createElement("span");
    chevron.className = "codicon codicon-chevron-right";
    chevron.setAttribute("aria-hidden", "true");
    this.expandButton.appendChild(chevron);
    this.replaceRow.hidden = true;

    const rows = document.createElement("div");
    rows.className = "search-widget-rows";
    rows.dataset.sf = "@rows";
    rows.append(findRow, this.replaceRow, this.scopeBar);

    const head = document.createElement("div");
    head.className = "search-widget-head";
    head.dataset.sf = "@head";
    head.append(this.expandButton, rows);

    this.results = document.createElement("div");
    this.results.id = "search-widget-results";
    this.results.dataset.sf = "@results";
    this.results.setAttribute("role", "list");
    this.results.setAttribute("aria-label", uiT("ui.vbide.search.resultsAria"));
    this.results.hidden = true;

    this.root.append(head, this.results);
    this.closeButton.addEventListener("click", () => this.close());

    this.wire();
    onDidChangeUiLanguage(() => this.refreshLocalization());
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
    this.lastNavigatedRange = null;
    this.procedureAnchorPosition = null;
    if (this.isOpen && this.isLocalScope()) {
      const currentEditor = this.editor;
      const currentModel = currentEditor.getModel();
      if (currentEditor === this.lastLocalEditor && currentModel === this.lastLocalModel) {
        return;
      }
      this.procedureAnchorPosition = currentEditor.getPosition();
      this.clearAllDecorations(true);
      if (this.scope() === "selection") {
        this.captureSelectionScopeFromEditor(true);
      }
      this.lastLocalEditor = currentEditor;
      this.lastLocalModel = currentModel;
      this.findInLocalScope(false);
    } else {
      this.lastLocalEditor = null;
      this.lastLocalModel = null;
    }
  }

  private clearAllDecorations(clearTrackedSelection = false): void {
    for (const collection of this.decorationsBy.values()) {
      collection.clear();
    }
    for (const collection of this.currentDecorationsBy.values()) {
      collection.clear();
    }
    for (const collection of this.scopeDecorationsBy.values()) {
      collection.clear();
    }
    if (clearTrackedSelection) {
      for (const collection of this.selectionTrackersBy.values()) {
        collection.clear();
      }
    }
  }

  /** The scope the search in flight was asked in; null once the scope has changed under it. */
  private askedScope: string | null = null;

  /** Routes the answer to a scoped search; the bridge calls this on searchResult. */
  showSearchResults(
    id: number,
    matches: SearchMatch[],
    truncated: boolean,
    replaced: number,
    invalid = false,
  ): void {
    // Ids are monotonic, so "not older than what we asked for last" is the acceptance test.
    // Equality was a race: a transport that answers synchronously - the demo does - delivered
    // the result before the id assignment landed, and the panel ignored its own answer.
    if (
      !this.isOpen ||
      id < this.pendingSearchId ||
      this.isLocalScope() ||
      this.scope() !== this.askedScope
    ) {
      return;
    }

    this.pendingSearchId = id;
    this.scopedResult = { matches: matches.length, truncated, replaced, invalid };
    this.lastScopedPayload = { id, matches, truncated, replaced, invalid };
    this.renderScopedPayload(this.lastScopedPayload);
  }

  private renderScopedPayload(payload: ScopedPayload): void {
    const { matches, truncated, replaced, invalid } = payload;
    this.results.hidden = false;

    if (invalid) {
      this.results.replaceChildren(this.note(uiT("ui.vbide.search.runawayNote")));
      return;
    }

    const fragment = document.createDocumentFragment();

    if (replaced > 0) {
      fragment.appendChild(
        this.note(`${replaced} occurrence${replaced === 1 ? "" : "s"} replaced.`),
      );
    }

    if (matches.length === 0) {
      fragment.appendChild(
        this.note(
          replaced > 0 && truncated
            ? "More matches remain. Replace All again for the rest."
            : replaced > 0
              ? "No matches remain."
              : uiT("ui.vbide.search.noMatches"),
        ),
      );
      this.results.replaceChildren(fragment);
      return;
    }

    const previewReplace = !this.replaceRow.hidden;
    const singleLineMatcher = previewReplace ? this.buildPreviewMatcher() : null;
    const items: RenderedMatchItem[] = matches.map((match) => ({
      module: match.module,
      project: match.project,
      line: match.line,
      column: match.column,
      length: match.length,
      preview: match.preview,
      replacementText: previewReplace
        ? this.previewReplacementForMatch(
            match.preview,
            match.column,
            match.length,
            singleLineMatcher,
          )
        : null,
      onActivate: () => {
        this.handlers.navigate(
          match.module,
          match.line,
          match.column,
          true,
          match.project ?? undefined,
        );
      },
    }));

    const summaryText =
      `${matches.length}${truncated ? "+" : ""} match${matches.length === 1 ? "" : "es"}` +
      (truncated ? " (narrow the query for the rest)" : "");
    this.appendGroupedMatchResults(fragment, items, summaryText);
    this.results.replaceChildren(fragment);
  }

  private appendGroupedMatchResults(
    fragment: DocumentFragment,
    items: readonly RenderedMatchItem[],
    summaryText: string,
    copyAllLines?: () => string,
  ): void {
    const grouped: { key: string; label: string; items: RenderedMatchItem[] }[] = [];
    const byKey = new Map<string, { key: string; label: string; items: RenderedMatchItem[] }>();
    for (const item of items) {
      const key = `${(item.project ?? "").toLowerCase()}|${item.module.toLowerCase()}`;
      let bucket = byKey.get(key);
      if (!bucket) {
        bucket = {
          key,
          label: item.project ? `${item.module} - ${item.project}` : item.module,
          items: [],
        };
        byKey.set(key, bucket);
        grouped.push(bucket);
      }
      bucket.items.push(item);
    }

    const summaryBar = this.note(summaryText);
    let toggleAllBtn: HTMLButtonElement | null = null;
    const syncToggleAll = (): void => {
      if (!toggleAllBtn) {
        return;
      }
      const headers = [...this.results.querySelectorAll<HTMLButtonElement>(".search-group")];
      const anyOpen = headers.some((h) => h.getAttribute("aria-expanded") !== "false");
      toggleAllBtn.textContent = anyOpen
        ? uiT("ui.vbide.outline.collapseAll")
        : uiT("ui.vbide.outline.expandAll");
    };
    if (grouped.length > 1) {
      const toggleAll = document.createElement("button");
      toggleAllBtn = toggleAll;
      toggleAll.type = "button";
      toggleAll.className = "search-collapse-all";
      toggleAll.textContent = uiT("ui.vbide.outline.collapseAll");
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
        for (const r of this.results.querySelectorAll<HTMLElement>(
          `.search-row[data-group="${CSS.escape(groupKey)}"]`,
        )) {
          r.hidden = expanded;
        }
        syncToggleAll();
      });
      fragment.appendChild(header);

      for (const item of bucket.items) {
        const row = document.createElement("button");
        row.type = "button";
        row.className = "search-row";
        row.dataset.group = groupKey;
        row.dataset.copyLine = item.preview.trim();
        row.dataset.copyLocation = `${item.module}:${item.line}`;
        row.setAttribute("role", "listitem");

        const where = document.createElement("span");
        where.className = "search-line";
        where.textContent = String(item.line);
        row.appendChild(where);

        const preview = document.createElement("span");
        preview.className = "search-preview";
        this.renderPreviewLine(
          preview,
          item.preview,
          item.column,
          item.length,
          item.replacementText,
        );
        row.appendChild(preview);

        row.addEventListener("click", item.onActivate);
        row.addEventListener("contextmenu", (event) => {
          event.preventDefault();
          showContextMenu(event.clientX, event.clientY, [
            {
              label: uiT("ui.vbide.common.copyLine"),
              run: () => {
                void navigator.clipboard?.writeText(item.preview.trim()).catch(() => {});
              },
            },
            {
              label: uiT("ui.vbide.search.copyModuleLine"),
              run: () => {
                void navigator.clipboard?.writeText(`${item.module}:${item.line}`).catch(() => {});
              },
            },
            {},
            {
              label: uiT("ui.vbide.search.copyAllMatches"),
              run: () => {
                const all = copyAllLines
                  ? copyAllLines()
                  : items.map((m) => `${m.module} (${m.line}): ${m.preview.trim()}`).join("\n");
                void navigator.clipboard?.writeText(all).catch(() => {});
              },
            },
          ]);
        });

        fragment.appendChild(row);
      }
    }
  }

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
    input.addEventListener("input", () => {
      this.fitInput(input);
      if (!this.applyingHistory) {
        if (input === this.findInput) {
          this.findHistoryIndex = -1;
        } else if (input === this.replaceInput) {
          this.replaceHistoryIndex = -1;
        }
      }
    });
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
    button.dataset.sf = "@toggle";
    button.textContent = text;
    button.title = title;
    button.setAttribute("aria-pressed", "false");
    return button;
  }

  private makeIconButton(icon: string, title: string): HTMLButtonElement {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "search-widget-icon";
    button.dataset.sf = "@icon";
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
    button.dataset.sf = "@run";
    button.textContent = text;
    return button;
  }

  private scope(): SearchScope {
    return this.scopeSelect.value as SearchScope;
  }

  private isLocalScope(scope: string = this.scope()): boolean {
    return scope === "selection" || scope === "procedure" || scope === "module";
  }

  private options(): {
    matchCase: boolean;
    wholeWord: boolean;
    regex: boolean;
    codeOnly: boolean;
    preserveCase: boolean;
  } {
    return {
      matchCase: this.caseButton.getAttribute("aria-pressed") === "true",
      wholeWord: this.wordButton.getAttribute("aria-pressed") === "true",
      regex: this.regexButton.getAttribute("aria-pressed") === "true",
      codeOnly: this.codeOnlyButton.getAttribute("aria-pressed") === "true",
      preserveCase: this.preserveCaseButton.getAttribute("aria-pressed") === "true",
    };
  }

  private recordHistory(list: string[], value: string): void {
    if (value.length === 0) {
      return;
    }
    const existing = list.indexOf(value);
    if (existing >= 0) {
      list.splice(existing, 1);
    }
    list.unshift(value);
    if (list.length > SearchWidget.MAX_HISTORY) {
      list.length = SearchWidget.MAX_HISTORY;
    }
  }

  private recordActiveInputsToHistory(includeReplace = false): void {
    this.recordHistory(this.findHistory, this.findInput.value);
    this.findHistoryIndex = -1;
    if (includeReplace && !this.replaceRow.hidden) {
      this.recordHistory(this.replaceHistory, this.replaceInput.value);
      this.replaceHistoryIndex = -1;
    }
  }

  private cycleHistory(target: HTMLTextAreaElement, older: boolean): boolean {
    const isFind = target === this.findInput;
    const list = isFind ? this.findHistory : this.replaceHistory;
    if (list.length === 0) {
      return false;
    }

    let idx = isFind ? this.findHistoryIndex : this.replaceHistoryIndex;
    if (older) {
      if (idx === -1) {
        if (isFind) {
          this.findHistoryDraft = target.value;
        } else {
          this.replaceHistoryDraft = target.value;
        }
      }
      const nextIdx = Math.min(list.length - 1, idx + 1);
      if (nextIdx === idx) {
        return true;
      }
      idx = nextIdx;
    } else {
      if (idx === -1) {
        return false;
      }
      idx -= 1;
    }

    if (isFind) {
      this.findHistoryIndex = idx;
    } else {
      this.replaceHistoryIndex = idx;
    }

    const nextValue =
      idx === -1 ? (isFind ? this.findHistoryDraft : this.replaceHistoryDraft) : (list[idx] ?? "");
    this.applyingHistory = true;
    try {
      target.value = nextValue;
      target.dispatchEvent(new Event("input", { bubbles: true }));
      target.setSelectionRange(nextValue.length, nextValue.length);
    } finally {
      this.applyingHistory = false;
    }
    return true;
  }

  /** Toggles between a sub-module scope ("selection" or "procedure") and "module". */
  toggleSubScope(target: "selection" | "procedure"): void {
    if (this.covered) {
      return;
    }
    if (!this.isOpen) {
      this.open({ scope: target });
      return;
    }
    const next: SearchScope = this.scope() === target ? "module" : target;
    if (next === "selection") {
      this.captureSelectionScopeFromEditor(false);
    } else if (next === "procedure") {
      this.procedureAnchorPosition = this.editor.getPosition();
    }
    this.scopeSelect.value = next;
    this.scopeSelect.dispatchEvent(new Event("change", { bubbles: true }));
  }

  /** Places multi-cursors on every current local match, closes the find box, and focuses the editor (Alt+Enter). */
  selectAllMatches(): boolean {
    if (!this.isLocalScope()) {
      return false;
    }
    this.flushPendingRefind();
    if (this.verdictPending || this.matches.length === 0) {
      return false;
    }
    this.recordActiveInputsToHistory(false);
    const activeRange = this.matches[Math.max(0, this.current)]?.range ?? this.matches[0]?.range;
    const selections = this.matches.map(
      (m) =>
        new monaco.Selection(
          m.range.startLineNumber,
          m.range.startColumn,
          m.range.endLineNumber,
          m.range.endColumn,
        ),
    );
    this.close();
    this.applyingSearchSelection = true;
    try {
      this.editor.setSelections(selections);
      if (activeRange) {
        this.editor.revealRangeInCenterIfOutsideViewport(activeRange);
      }
    } finally {
      this.applyingSearchSelection = false;
    }
    this.editor.focus();
    return true;
  }

  private refreshOpenResultsPreview(): void {
    if (this.isLocalScope()) {
      if (this.moduleResultsOpen) {
        this.showModuleResults();
      }
    } else if (this.lastScopedPayload && !this.results.hidden) {
      this.renderScopedPayload(this.lastScopedPayload);
    }
  }

  private wire(): void {
    const retoggleQuery = (button: HTMLButtonElement) => {
      button.addEventListener("click", () => {
        button.setAttribute("aria-pressed", String(button.getAttribute("aria-pressed") !== "true"));
        this.queryChanged();
      });
    };
    retoggleQuery(this.caseButton);
    retoggleQuery(this.wordButton);
    retoggleQuery(this.regexButton);
    retoggleQuery(this.codeOnlyButton);

    this.preserveCaseButton.addEventListener("click", () => {
      this.preserveCaseButton.setAttribute(
        "aria-pressed",
        String(this.preserveCaseButton.getAttribute("aria-pressed") !== "true"),
      );
      this.refreshOpenResultsPreview();
    });

    this.findInput.addEventListener("input", () => this.queryChanged());
    this.replaceInput.addEventListener("input", () => this.refreshOpenResultsPreview());
    this.scopeSelect.addEventListener("change", () => {
      if (this.scope() === "selection") {
        this.captureSelectionScopeFromEditor(false);
      } else if (this.scope() === "procedure") {
        this.procedureAnchorPosition = this.editor.getPosition();
      }
      this.scopeChanged();
    });
    this.scopeWidenButton.addEventListener("click", () => {
      this.scopeSelect.value = "module";
      this.scopeSelect.dispatchEvent(new Event("change", { bubbles: true }));
    });
    this.syncScopeControls();

    this.previousButton.addEventListener("click", () => this.previous());
    this.nextButton.addEventListener("click", () => this.next());
    this.replaceButton.addEventListener("click", () => this.replaceCurrent());
    this.replaceAllButton.addEventListener("click", () => this.replaceAllRun());
    this.findAllButton.addEventListener("click", () => {
      this.recordActiveInputsToHistory(false);
      if (this.isLocalScope()) {
        this.moduleResultsOpen = true;
        this.showModuleResults();
      } else {
        this.runScoped(false);
      }
    });

    this.expandButton.addEventListener("click", () => {
      this.setReplaceShown(this.replaceRow.hidden !== false);
      this.refreshOpenResultsPreview();
    });

    this.root.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        this.close();
        return;
      }

      if (event.key === "F3") {
        event.preventDefault();
        if (event.shiftKey) {
          this.previous();
        } else {
          this.next();
        }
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
        if (lower === "k") {
          event.preventDefault();
          this.codeOnlyButton.click();
          return;
        }
        if (lower === "p") {
          event.preventDefault();
          if (this.replaceRow.hidden) {
            this.setReplaceShown(true);
          }
          this.preserveCaseButton.click();
          return;
        }
        if (lower === "l") {
          event.preventDefault();
          this.toggleSubScope("selection");
          return;
        }
        if (lower === "u") {
          event.preventDefault();
          this.toggleSubScope("procedure");
          return;
        }
        if (event.key === "Enter" && event.target === this.findInput) {
          event.preventDefault();
          this.selectAllMatches();
          return;
        }
        if (
          (event.key === "ArrowUp" || event.key === "ArrowDown") &&
          (event.target === this.findInput || event.target === this.replaceInput)
        ) {
          if (this.cycleHistory(event.target as HTMLTextAreaElement, event.key === "ArrowUp")) {
            event.preventDefault();
            return;
          }
        }
      }

      if (event.key === "Enter" && event.ctrlKey && event.altKey && !this.replaceRow.hidden) {
        event.preventDefault();
        this.replaceAllButton.click();
        return;
      }

      if (
        (event.key === "ArrowDown" ||
          event.key === "ArrowUp" ||
          event.key === "Home" ||
          event.key === "End") &&
        !event.altKey &&
        event.target instanceof HTMLElement &&
        this.results.contains(event.target)
      ) {
        const rows = [
          ...this.results.querySelectorAll<HTMLElement>(".search-group, .search-row:not([hidden])"),
        ];
        const hit = event.target.closest<HTMLElement>(".search-group, .search-row");
        const idx = hit ? rows.indexOf(hit) : -1;
        if (idx >= 0 && rows.length > 0) {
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
          return;
        }
      }

      if (
        (event.ctrlKey || event.metaKey) &&
        event.key.toLowerCase() === "c" &&
        event.target instanceof HTMLElement &&
        this.results.contains(event.target)
      ) {
        const hit = event.target.closest<HTMLElement>(".search-row");
        if (hit?.dataset.copyLine) {
          event.preventDefault();
          void navigator.clipboard?.writeText(hit.dataset.copyLine).catch(() => {});
          return;
        }
      }

      if (
        event.key === "ArrowDown" &&
        !event.altKey &&
        event.target === this.findInput &&
        !this.findInput.value.includes("\n")
      ) {
        const first = this.results.querySelector<HTMLElement>(
          ".search-group, .search-row:not([hidden])",
        );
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
          this.open(event.shiftKey ? { scope: "project" } : { autoScope: true });
          return;
        }
        if (k === "h" && !event.shiftKey) {
          event.preventDefault();
          event.stopPropagation();
          this.open({ autoScope: true, withReplace: true });
          return;
        }
      }

      // Ctrl+Enter is a new line in either box, the way VS Code's find box takes one.
      if (
        event.key === "Enter" &&
        event.ctrlKey &&
        (event.target === this.findInput || event.target === this.replaceInput)
      ) {
        event.preventDefault();
        this.breakLine(event.target as HTMLTextAreaElement);
        return;
      }

      if (event.key === "Enter" && event.target === this.findInput) {
        event.preventDefault();
        this.recordActiveInputsToHistory(false);
        if (this.isLocalScope()) {
          if (event.shiftKey) {
            this.previous();
          } else {
            this.next();
          }
        } else {
          this.runScoped(false);
        }
        return;
      }

      if (event.key === "Enter" && event.target === this.replaceInput) {
        event.preventDefault();
        this.recordActiveInputsToHistory(true);
        if (this.isLocalScope()) {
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
        label: uiT("ui.vbide.search.action.find"),
        keybindings: [KeyMod.CtrlCmd | KeyCode.KeyF],
        run: () => this.open({ autoScope: true }),
      }),
      editor.addAction({
        id: "xlide.search.replace",
        label: uiT("ui.vbide.search.action.replace"),
        keybindings: [KeyMod.CtrlCmd | KeyCode.KeyH],
        run: () => this.open({ autoScope: true, withReplace: true }),
      }),
      editor.addAction({
        id: "xlide.search.inSelection",
        label: uiT("ui.vbide.search.action.findInSelection"),
        keybindings: [KeyMod.Alt | KeyCode.KeyL],
        run: () => this.toggleSubScope("selection"),
      }),
      editor.addAction({
        id: "xlide.search.inProcedure",
        label: uiT("ui.vbide.search.action.findInProcedure"),
        keybindings: [KeyMod.Alt | KeyCode.KeyU],
        run: () => this.toggleSubScope("procedure"),
      }),
      editor.addAction({
        id: "xlide.search.project",
        label: uiT("ui.vbide.search.action.searchProject"),
        keybindings: [KeyMod.CtrlCmd | KeyMod.Shift | KeyCode.KeyF],
        run: () => this.open({ scope: "project" }),
      }),
      editor.addAction({
        id: "xlide.search.next",
        label: uiT("ui.vbide.search.action.findNext"),
        keybindings: [KeyCode.F3],
        run: () => {
          if (this.ensureOpenForCycle()) {
            this.next();
          }
        },
      }),
      editor.addAction({
        id: "xlide.search.previous",
        label: uiT("ui.vbide.search.action.findPrevious"),
        keybindings: [KeyMod.Shift | KeyCode.F3],
        run: () => {
          if (this.ensureOpenForCycle()) {
            this.previous();
          }
        },
      }),
      // Registered as an action so its IDisposable cleans up the Escape binding when a split
      // editor disposes; editor.addCommand leaks its rule in the global keybinding registry.
      editor.addAction({
        id: "xlide.search.close",
        label: uiT("ui.vbide.search.action.closeFind"),
        keybindings: [KeyCode.Escape],
        precondition: "xlideSearchOpen",
        run: () => this.close(),
      }),
    ];

    // Local-scope matches ride the text: an edit re-finds after a beat, a model switch
    // re-finds against the new model, and user-driven selection/caret moves keep Selection
    // and Procedure scopes aligned with where the developer is working.
    disposables.push(
      editor.onDidChangeModelContent(() => {
        if (editor !== this.editor || this.root.hidden || !this.isLocalScope()) {
          return;
        }

        window.clearTimeout(this.refindTimer);
        this.refindTimer = window.setTimeout(() => {
          this.refindTimer = undefined;
          this.findInLocalScope(true);
        }, 150);
      }),
      editor.onDidChangeModel(() => {
        if (editor === this.editor && this.isOpen && !this.root.hidden && this.isLocalScope()) {
          this.cancelPendingModuleWork();
          this.lastNavigatedRange = null;
          this.procedureAnchorPosition = editor.getPosition();
          this.clearAllDecorations(true);
          if (this.scope() === "selection") {
            this.captureSelectionScopeFromEditor(true);
          }
          this.lastLocalEditor = editor;
          this.lastLocalModel = editor.getModel();
          this.findInLocalScope(false);
        }
      }),
      editor.onDidChangeCursorSelection(() => {
        if (
          !this.isOpen ||
          this.root.hidden ||
          this.applyingSearchSelection ||
          editor !== this.editor
        ) {
          return;
        }
        this.lastNavigatedRange = null;
        this.procedureAnchorPosition = editor.getPosition();

        if (this.scope() === "selection") {
          const nonEmpty = (editor.getSelections() ?? []).filter((s) => !s.isEmpty());
          if (nonEmpty.length > 0) {
            this.installSelectionRanges(nonEmpty);
            this.findInLocalScope(false);
          }
        } else if (this.scope() === "procedure") {
          const model = editor.getModel();
          if (model) {
            const nextProc = this.resolveProcedureScope(model);
            const currentRange = this.scopeDecorations.getRange(0);
            if (
              !currentRange ||
              currentRange.startLineNumber !== nextProc.range.startLineNumber ||
              currentRange.endLineNumber !== nextProc.range.endLineNumber ||
              this.activeScopeLabel !== this.describeProcedureBounds(nextProc)
            ) {
              this.findInLocalScope(false);
            }
          }
        }
      }),
    );

    const onDispose = editor.onDidDispose(() => {
      if (this.lastLocalEditor === editor) {
        this.lastLocalEditor = null;
        this.lastLocalModel = null;
      }
      this.openKeys.delete(editor);
      this.decorationsBy.get(editor)?.clear();
      this.decorationsBy.delete(editor);
      this.currentDecorationsBy.get(editor)?.clear();
      this.currentDecorationsBy.delete(editor);
      this.scopeDecorationsBy.get(editor)?.clear();
      this.scopeDecorationsBy.delete(editor);
      this.selectionTrackersBy.get(editor)?.clear();
      this.selectionTrackersBy.delete(editor);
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
      this.open({ scope: this.isLocalScope() ? this.scope() : "module" });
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
    scopeLabel: string | null;
    matchCase: boolean;
    wholeWord: boolean;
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
  } {
    const opts = this.options();
    return {
      open: this.isOpen,
      query: this.findInput.value,
      replacement: this.replaceInput.value,
      scope: this.scopeSelect.value,
      scopeLabel: this.activeScopeLabel,
      matchCase: opts.matchCase,
      wholeWord: opts.wholeWord,
      regex: opts.regex,
      codeOnly: opts.codeOnly,
      preserveCase: opts.preserveCase,
      invalid: this.isLocalScope()
        ? this.invalidPattern || this.runawayPattern
        : (this.scopedResult?.invalid ?? false),
      // LOCAL SCOPES ONLY ("selection", "procedure", "module"). These two come from the live
      // decorations in the current model; for "project" and "all" they stay 0 and -1.
      matches: this.matches.length,
      current: this.current,
      replaceShown: !this.replaceRow.hidden,
      // Host-scoped answer ("project", "all"). -1 for "nothing has been asked yet".
      scopedMatches: this.scopedResult?.matches ?? -1,
      scopedTruncated: this.scopedResult?.truncated ?? false,
      scopedReplaced: this.scopedResult?.replaced ?? 0,
    };
  }

  private suppressScopeAutoRun = false;

  /** Types a query and runs the search, the way the find box does when a developer types in it. */
  find(
    query: string,
    options?: {
      scope?: string;
      matchCase?: boolean;
      wholeWord?: boolean;
      regex?: boolean;
      codeOnly?: boolean;
      preserveCase?: boolean;
    },
  ): void {
    if (this.covered) {
      return;
    }

    this.suppressScopeAutoRun = true;
    try {
      if (!this.isOpen) {
        this.open(options?.scope ? { scope: options.scope } : undefined);
      }

      if (options?.scope && this.scopeSelect.value !== options.scope) {
        this.scopeSelect.value = options.scope;
        this.scopeSelect.dispatchEvent(new Event("change", { bubbles: true }));
      } else if (options?.scope === "selection") {
        this.captureSelectionScopeFromEditor(false);
      } else if (options?.scope === "procedure") {
        this.procedureAnchorPosition = this.editor.getPosition();
      }
    } finally {
      this.suppressScopeAutoRun = false;
    }

    for (const [wanted, button] of [
      [options?.matchCase, this.caseButton],
      [options?.wholeWord, this.wordButton],
      [options?.regex, this.regexButton],
      [options?.codeOnly, this.codeOnlyButton],
      [options?.preserveCase, this.preserveCaseButton],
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
   */
  runFindAll(): void {
    this.recordActiveInputsToHistory(false);
    if (this.isLocalScope()) {
      this.moduleResultsOpen = true;
      this.showModuleResults();
      return;
    }

    this.runScoped(false);
  }

  /**
   * Types into the replace box and reveals it, which is what a developer does before replacing.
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
   */
  setCovered(covered: boolean): void {
    this.covered = covered;
    if (covered) {
      this.lastLocalEditor = null;
      this.lastLocalModel = null;
    }
    this.root.hidden = covered || !this.isOpen;
  }

  private covered = false;

  open(options?: { scope?: string; withReplace?: boolean; autoScope?: boolean }): void {
    if (this.covered) {
      return;
    }

    const wasOpen = this.isOpen;
    const model = this.editor.getModel();
    const selections = (this.editor.getSelections() ?? []).filter((s) => !s.isEmpty());
    const hasMultiLineOrMultiSelection =
      selections.length > 1 ||
      (selections.length === 1 && selections[0]!.startLineNumber !== selections[0]!.endLineNumber);

    let targetScope = options?.scope;
    if (!targetScope && options?.autoScope) {
      if (hasMultiLineOrMultiSelection) {
        targetScope = "selection";
      } else if (!wasOpen || !this.isLocalScope() || this.scope() === "selection") {
        targetScope = "module";
      } else {
        targetScope = this.scope();
      }
    }

    const scopeSwitched = Boolean(targetScope && this.scopeSelect.value !== targetScope);
    if (targetScope && scopeSwitched) {
      this.scopeSelect.value = targetScope;
    }

    const effectiveScope = this.scope();
    if (effectiveScope === "selection") {
      this.captureSelectionScopeFromEditor(false);
    } else if (effectiveScope === "procedure") {
      this.procedureAnchorPosition = this.editor.getPosition();
    }

    const prevQuery = this.findInput.value;
    // A selected single-line run of text seeds the Find box unless the developer explicitly
    // asked to search inside that selection range itself.
    const primarySelection = selections[0];
    if (
      effectiveScope !== "selection" &&
      model &&
      selections.length === 1 &&
      primarySelection &&
      primarySelection.startLineNumber === primarySelection.endLineNumber
    ) {
      this.findInput.value = model.getValueInRange(primarySelection);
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
    } else if (this.isLocalScope()) {
      this.lastLocalEditor = this.editor;
      this.lastLocalModel = model;
      this.findInLocalScope(false);
    } else if (queryChanged) {
      this.runScoped(false);
    }
    const focused =
      options?.withReplace && this.findInput.value.length > 0 ? this.replaceInput : this.findInput;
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
      this.findInLocalScope(true);
    }
  }

  close(): void {
    this.cancelPendingModuleWork();
    this.askedScope = null;
    this.lastScopedPayload = null;
    this.lastNavigatedRange = null;
    this.lastLocalEditor = null;
    this.lastLocalModel = null;
    this.activeScopeLabel = null;
    this.emptySelectionScope = false;
    this.scopeBar.hidden = true;
    this.root.hidden = true;
    this.isOpen = false;
    for (const key of this.openKeys.values()) {
      key.set(false);
    }
    this.clearAllDecorations(true);
    this.matches = [];
    this.current = -1;
    this.moduleResultsOpen = false;
    this.editor.focus();
  }

  private queryChanged(): void {
    this.cancelPendingModuleWork();
    if (this.isLocalScope()) {
      this.findInLocalScope(false);
    }
  }

  private syncScopeControls(): void {
    const localOnlyDisabled = !this.isLocalScope();
    this.previousButton.disabled = localOnlyDisabled;
    this.nextButton.disabled = localOnlyDisabled;
    this.replaceButton.disabled = localOnlyDisabled;
  }

  private scopeChanged(): void {
    this.cancelPendingModuleWork();
    this.syncScopeControls();
    this.scopedResult = null;
    this.lastScopedPayload = null;

    if (this.scope() !== "selection") {
      this.selectionTrackers.clear();
    }

    if (this.isLocalScope()) {
      this.moduleResultsOpen = false;
      this.results.hidden = true;
      this.results.replaceChildren();
      this.lastLocalEditor = this.editor;
      this.lastLocalModel = this.editor.getModel();
      this.findInLocalScope(false);
    } else {
      this.lastLocalEditor = null;
      this.lastLocalModel = null;
      this.decorations.clear();
      this.currentDecorations.clear();
      this.scopeDecorations.clear();
      this.activeScopeLabel = null;
      this.emptySelectionScope = false;
      this.scopeBar.hidden = true;
      this.matches = [];
      this.current = -1;
      this.counter.textContent = "";
      this.moduleResultsOpen = false;
      this.results.replaceChildren();
      this.results.hidden = true;
      this.askedScope = null;
      if (!this.suppressScopeAutoRun && this.findInput.value.length > 0) {
        this.runScoped(false);
      }
      return;
    }

    this.askedScope = null;
  }

  private runScoped(replace: boolean): void {
    const query = this.findInput.value;
    if (query.length === 0) {
      return;
    }

    this.recordActiveInputsToHistory(replace);
    const { matchCase, wholeWord, regex, codeOnly, preserveCase } = this.options();
    this.results.hidden = false;

    if (regex && !isValidPattern(query)) {
      this.askedScope = null;
      this.scopedResult = { matches: 0, truncated: false, replaced: 0, invalid: true };
      this.lastScopedPayload = null;
      this.results.replaceChildren(this.note(uiT("ui.vbide.search.invalidRegexNote")));
      return;
    }

    this.results.replaceChildren(this.note("Searching..."));
    this.scopedResult = null;
    this.lastScopedPayload = null;

    this.askedScope = this.scope();
    this.pendingSearchId = replace
      ? this.handlers.replaceAll(
          query,
          matchCase,
          wholeWord,
          regex,
          codeOnly,
          preserveCase,
          this.scope(),
          this.replaceInput.value,
        )
      : this.handlers.search(query, matchCase, wholeWord, regex, codeOnly, this.scope());
  }

  private note(text: string): HTMLElement {
    const note = document.createElement("div");
    note.className = "search-note";
    const span = document.createElement("span");
    span.textContent = text;
    note.appendChild(span);
    return note;
  }

  // ---- Selection & Procedure Scope Resolution ----

  private isLastNavigatedSelection(selections: readonly monaco.Selection[]): boolean {
    return (
      selections.length === 1 &&
      this.lastNavigatedRange !== null &&
      monaco.Range.equalsRange(selections[0]!, this.lastNavigatedRange)
    );
  }

  private normalizeSelectionRanges(
    model: monaco.editor.ITextModel,
    ranges: readonly monaco.IRange[],
  ): monaco.Range[] {
    const normalized: monaco.Range[] = [];
    for (const raw of ranges) {
      const r = monaco.Range.lift(raw);
      if (r.isEmpty()) {
        continue;
      }
      // A multi-line drag ending at column 1 of line N+1 visually covers lines start..N, with zero
      // characters selected on line N+1. Trim to the end of line N so line counts, visual scope
      // tint, and edge-growth stickiness match what the developer actually highlighted.
      if (r.endLineNumber > r.startLineNumber && r.endColumn === 1) {
        const endLine = r.endLineNumber - 1;
        normalized.push(
          new monaco.Range(
            r.startLineNumber,
            r.startColumn,
            endLine,
            model.getLineMaxColumn(endLine),
          ),
        );
      } else {
        normalized.push(r);
      }
    }
    return normalized;
  }

  private installSelectionRanges(ranges: readonly monaco.IRange[]): void {
    const model = this.editor.getModel();
    if (!model) {
      this.selectionTrackers.clear();
      return;
    }
    const normalized = this.normalizeSelectionRanges(model, ranges);
    this.selectionTrackers.set(
      normalized.map((range) => ({
        range,
        options: {
          stickiness: monaco.editor.TrackedRangeStickiness.AlwaysGrowsWhenTypingAtEdges,
        },
      })),
    );
  }

  private captureSelectionScopeFromEditor(forceResetWhenEmpty: boolean): void {
    const nonEmpty = (this.editor.getSelections() ?? []).filter((s) => !s.isEmpty());
    if (nonEmpty.length > 0 && !this.isLastNavigatedSelection(nonEmpty)) {
      this.installSelectionRanges(nonEmpty);
      return;
    }
    if (forceResetWhenEmpty) {
      this.selectionTrackers.clear();
    }
  }

  private getTrackedSelectionRanges(): monaco.Range[] {
    return this.selectionTrackers.getRanges().filter((r) => !r.isEmpty());
  }

  private proceduresFor(model: monaco.editor.ITextModel): ProcedureRange[] {
    const uri = model.uri.toString();
    const versionId = model.getVersionId();
    if (
      this.cachedProcedures &&
      this.cachedProcedures.uri === uri &&
      this.cachedProcedures.versionId === versionId
    ) {
      return this.cachedProcedures.procedures;
    }
    const procedures = scanProceduresLines(model.getLineCount(), (ln) => model.getLineContent(ln));
    this.cachedProcedures = { uri, versionId, procedures };
    return procedures;
  }

  private nonCodeSpansFor(model: monaco.editor.ITextModel): NonCodeSpan[] {
    const uri = model.uri.toString();
    const versionId = model.getVersionId();
    const languageId = model.getLanguageId();
    if (
      this.cachedNonCode &&
      this.cachedNonCode.uri === uri &&
      this.cachedNonCode.versionId === versionId &&
      this.cachedNonCode.languageId === languageId
    ) {
      return this.cachedNonCode.spans;
    }
    const spans = buildNonCodeSpans(model.getValue(), languageId);
    this.cachedNonCode = { uri, versionId, languageId, spans };
    return spans;
  }

  private resolveProcedureScope(model: monaco.editor.ITextModel): ResolvedProcedureScope {
    const lineCount = Math.max(1, model.getLineCount());
    const rawPos =
      this.procedureAnchorPosition ?? this.editor.getPosition() ?? new monaco.Position(1, 1);
    const clampedLine = Math.min(Math.max(1, rawPos.lineNumber), lineCount);
    const clampedPos = new monaco.Position(
      clampedLine,
      Math.min(Math.max(1, rawPos.column), model.getLineMaxColumn(clampedLine)),
    );

    if (model.getLanguageId() === "powerquery") {
      const analysis = getModelMParse(model);
      const offset = model.getOffsetAt(clampedPos);
      // Pick the innermost let-step / shared binding containing the caret if one exists.
      let chosen = analysis.topBindings.find(
        (b) => offset >= b.startOffset && offset <= b.endOffset,
      );
      for (const b of analysis.allBindings) {
        if (
          (b.kind === "step" || b.kind === "shared") &&
          offset >= b.startOffset &&
          offset <= b.endOffset
        ) {
          if (!chosen || b.endOffset - b.startOffset < chosen.endOffset - chosen.startOffset) {
            chosen = b;
          }
        }
      }
      if (chosen) {
        const startPos = model.getPositionAt(chosen.startOffset);
        const endPos = model.getPositionAt(chosen.endOffset);
        return {
          range: new monaco.Range(
            startPos.lineNumber,
            1,
            endPos.lineNumber,
            model.getLineMaxColumn(endPos.lineNumber),
          ),
          label: `Step ${chosen.name}`,
          isDeclarations: false,
        };
      }
      return {
        range: model.getFullModelRange(),
        label: "(Query)",
        isDeclarations: true,
      };
    }

    const procedures = this.proceduresFor(model);
    const proc = procedureAt(procedures, clampedLine);
    if (proc) {
      return {
        range: new monaco.Range(proc.start, 1, proc.end, model.getLineMaxColumn(proc.end)),
        label: describeProcedure(proc),
        isDeclarations: false,
      };
    }

    const firstProc = procedures[0];
    const declEnd = firstProc ? Math.max(1, firstProc.start - 1) : lineCount;
    return {
      range: new monaco.Range(1, 1, declEnd, model.getLineMaxColumn(declEnd)),
      label: "(Declarations)",
      isDeclarations: true,
    };
  }

  private paintScopeBounds(
    model: monaco.editor.ITextModel,
    ranges: readonly monaco.Range[],
    icon: "selection" | "symbol-method",
    label: string,
  ): void {
    this.activeScopeLabel = label;
    this.scopeBar.hidden = false;
    this.scopeBarIcon.className = `search-scope-icon codicon codicon-${icon}`;
    this.scopeBarLabel.textContent = label;

    this.scopeDecorations.set(
      ranges.map((range) => {
        const isPartialSingleLine =
          range.startLineNumber === range.endLineNumber &&
          (range.startColumn > 1 || range.endColumn < model.getLineMaxColumn(range.endLineNumber));
        return isPartialSingleLine
          ? {
              range,
              options: {
                className: "search-scope-inline",
                stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
              },
            }
          : {
              range,
              options: {
                isWholeLine: true,
                className: "search-scope-range",
                linesDecorationsClassName: "search-scope-gutter",
                stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
                overviewRuler: {
                  color: { id: "editorOverviewRuler.selectionHighlightForeground" },
                  position: monaco.editor.OverviewRulerLane.Left,
                },
              },
            };
      }),
    );
  }

  private describeSelectionRanges(ranges: readonly monaco.Range[]): string {
    if (ranges.length === 0) {
      return uiT("ui.vbide.search.scopeNoSelectionHint");
    }
    if (ranges.length > 1) {
      return uiT("ui.vbide.search.scopeInSelections", { count: ranges.length });
    }
    const r = ranges[0]!;
    if (r.startLineNumber === r.endLineNumber) {
      return uiT("ui.vbide.search.scopeInSelectionSingleLine", {
        line: r.startLineNumber,
        startCol: r.startColumn,
        endCol: r.endColumn,
      });
    }
    const count = r.endLineNumber - r.startLineNumber + 1;
    return uiT("ui.vbide.search.scopeInSelectionLines", {
      count,
      start: r.startLineNumber,
      end: r.endLineNumber,
    });
  }

  private describeProcedureBounds(proc: ResolvedProcedureScope): string {
    const start = proc.range.startLineNumber;
    const end = proc.range.endLineNumber;
    if (start === end) {
      return uiT("ui.vbide.search.scopeInProcedureSingleLine", { label: proc.label, line: start });
    }
    return uiT("ui.vbide.search.scopeInProcedureLines", { label: proc.label, start, end });
  }

  // ---- The local-scope engine: live matches in the current model. ----

  private findInLocalScope(preserveCurrent: boolean): void {
    const model = this.editor.getModel();
    const query = this.findInput.value;
    const scope = this.scope();
    this.invalidPattern = false;
    this.runawayPattern = false;
    this.verdictPending = false;
    this.emptySelectionScope = false;

    let searchScope: monaco.IRange | monaco.IRange[] | null = null;
    if (model) {
      if (scope === "selection") {
        const selRanges = this.getTrackedSelectionRanges();
        this.paintScopeBounds(
          model,
          selRanges,
          "selection",
          this.describeSelectionRanges(selRanges),
        );
        if (selRanges.length === 0) {
          this.emptySelectionScope = true;
        } else {
          searchScope = selRanges;
        }
      } else if (scope === "procedure") {
        const procScope = this.resolveProcedureScope(model);
        this.paintScopeBounds(
          model,
          [procScope.range],
          "symbol-method",
          this.describeProcedureBounds(procScope),
        );
        searchScope = procScope.range;
      } else {
        this.scopeDecorations.clear();
        this.activeScopeLabel = null;
        this.scopeBar.hidden = true;
      }
    } else {
      this.scopeDecorations.clear();
      this.activeScopeLabel = null;
      this.scopeBar.hidden = true;
    }

    if (!model || query.length === 0 || this.emptySelectionScope) {
      this.afterVerdict = null;
      this.decorations.clear();
      this.currentDecorations.clear();
      this.matches = [];
      this.current = -1;
      this.updateCounter();

      if (this.moduleResultsOpen) {
        if (query.length === 0) {
          this.moduleResultsOpen = false;
          this.results.hidden = true;
          this.results.replaceChildren();
        } else {
          this.showModuleResults();
        }
      }

      return;
    }

    const { matchCase, wholeWord, regex, codeOnly } = this.options();
    const separators = wholeWord
      ? this.editor.getOption(monaco.editor.EditorOption.wordSeparators)
      : null;
    const previous =
      preserveCurrent && this.current >= 0 ? this.matches[this.current]?.range : null;

    this.invalidPattern = regex && !isValidPattern(query);
    this.runawayPattern = false;

    if (regex && !this.invalidPattern) {
      const verdict = this.guard.verdict(
        query,
        this.patternFlags(),
        model.getValue(),
        this.textKey(model),
        () => {
          if (this.isOpen && this.isLocalScope()) {
            this.findInLocalScope(preserveCurrent);
          }
        },
      );
      if (verdict === "pending") {
        this.verdictPending = true;
        return;
      }

      this.runawayPattern = verdict === "runaway";
    }

    let found: monaco.editor.FindMatch[] = [];
    if (!this.invalidPattern && !this.runawayPattern) {
      found = searchScope
        ? model.findMatches(query, searchScope, regex, matchCase, separators, regex, 10000)
        : model.findMatches(query, false, regex, matchCase, separators, regex, 10000);
      if (codeOnly && found.length > 0) {
        const spans = this.nonCodeSpansFor(model);
        if (spans.length > 0) {
          found = found.filter(
            (m) =>
              !overlapsNonCodeSpan(
                spans,
                model.getOffsetAt(m.range.getStartPosition()),
                model.getOffsetAt(m.range.getEndPosition()),
              ),
          );
        }
      }
    }
    this.matches = found;

    if (this.matches.length === 0) {
      this.current = -1;
    } else if (previous) {
      this.current = this.nearestMatch(previous.getStartPosition());
    } else {
      const anchor =
        scope === "procedure" && this.procedureAnchorPosition
          ? this.procedureAnchorPosition
          : (this.editor.getPosition() ?? new monaco.Position(1, 1));
      this.current = this.nearestMatch(anchor);
    }

    this.decorate();
    this.updateCounter();

    if (this.moduleResultsOpen) {
      this.showModuleResults();
    }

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

  private vouchForPattern(): void {
    const model = this.editor.getModel();
    if (model && this.options().regex) {
      this.guard.vouch(this.findInput.value, this.patternFlags(), this.textKey(model));
    }
  }

  // ---- Inline Match Highlight & Live Replace Diff Preview ----

  private extractHitSlice(rawLine: string, col1Based: number, length: number): string {
    const start = Math.max(0, col1Based - 1);
    const end = Math.min(rawLine.length, start + Math.max(0, length));
    return rawLine.slice(start, end);
  }

  private buildPreviewMatcher(): RegExp | null {
    const { regex, matchCase } = this.options();
    if (!regex || !isValidPattern(this.findInput.value)) {
      return null;
    }
    try {
      return new RegExp(this.findInput.value, matchCase ? "gmu" : "gimu");
    } catch {
      return null;
    }
  }

  private previewReplacementForMatch(
    rawLine: string,
    col1Based: number,
    length: number,
    regexMatcher: RegExp | null,
  ): string {
    const { regex, preserveCase } = this.options();
    const hitSlice = this.extractHitSlice(rawLine, col1Based, length);
    if (!regex) {
      return expandReplacement(this.replaceInput.value, [hitSlice], false, preserveCase);
    }
    const startOffset = Math.max(0, col1Based - 1);
    let groups: string[] = [hitSlice];
    let namedGroups: Readonly<Record<string, string | undefined>> | undefined;
    if (regexMatcher) {
      regexMatcher.lastIndex = startOffset;
      const execResult = regexMatcher.exec(rawLine);
      if (execResult && execResult.index === startOffset) {
        groups = [...execResult].map((g) => g ?? "");
        namedGroups = execResult.groups;
      }
    }
    return expandReplacement(this.replaceInput.value, groups, true, preserveCase, namedGroups);
  }

  private renderPreviewLine(
    container: HTMLElement,
    rawLine: string,
    col1Based: number,
    length: number,
    replacementText: string | null,
  ): void {
    const leadingTrimmed = rawLine.length - rawLine.trimStart().length;
    const trimmed = rawLine.trim();
    const rawStart = Math.max(0, col1Based - 1);
    const rawEnd = Math.min(rawLine.length, rawStart + Math.max(0, length));
    const start = Math.max(0, Math.min(trimmed.length, rawStart - leadingTrimmed));
    const end = Math.max(start, Math.min(trimmed.length, rawEnd - leadingTrimmed));

    const hitVisibleInPreview =
      length === 0 ? rawStart <= rawLine.length : rawStart < rawLine.length;

    container.replaceChildren();
    if (start > 0) {
      container.appendChild(document.createTextNode(trimmed.slice(0, start)));
    }

    if (replacementText !== null && hitVisibleInPreview) {
      if (end > start) {
        const del = document.createElement("span");
        del.className = "search-hit search-hit-del";
        del.textContent = trimmed.slice(start, end);
        container.appendChild(del);
      }
      if (replacementText.length > 0) {
        const ins = document.createElement("span");
        ins.className = "search-hit-ins";
        ins.textContent = replacementText.replace(/\r?\n/g, "\u21b5");
        container.appendChild(ins);
      }
    } else if (end > start) {
      const mark = document.createElement("mark");
      mark.className = "search-hit";
      mark.textContent = trimmed.slice(start, end);
      container.appendChild(mark);
    }

    if (end < trimmed.length) {
      container.appendChild(document.createTextNode(trimmed.slice(end)));
    }

    if (container.childNodes.length === 0) {
      container.textContent = trimmed;
    }
  }

  private activeModuleLabel(model: monaco.editor.ITextModel | null): string {
    const explicit = this.handlers.activeModuleName?.().trim();
    if (explicit) {
      return explicit;
    }
    const rawSeg = decodeURIComponent(model?.uri.path.split("/").pop() ?? "");
    const cleaned = rawSeg.replace(/\.(?:vba|pq|bas|cls|frm)$/i, "").trim();
    return cleaned || uiT("ui.vbide.search.scopeModule");
  }

  /**
   * The local-scope match table: every match as a clickable line-and-preview row under the
   * inputs, refreshed by every re-find and replace-box edit while open.
   */
  private showModuleResults(): void {
    if (this.findInput.value.length === 0) {
      this.moduleResultsOpen = false;
      return;
    }

    const scrollTop = this.results.scrollTop;
    this.results.hidden = false;

    if (this.emptySelectionScope) {
      this.results.replaceChildren(
        this.note("Select text in the editor to search within a selection."),
      );
      return;
    }

    if (this.invalidPattern) {
      this.results.replaceChildren(this.note(uiT("ui.vbide.search.invalidRegexNote")));
      return;
    }

    if (this.runawayPattern) {
      this.results.replaceChildren(this.note(uiT("ui.vbide.search.runawayNote")));
      return;
    }

    if (this.matches.length === 0) {
      this.results.replaceChildren(this.note(uiT("ui.vbide.search.noMatches")));
      return;
    }

    const fragment = document.createDocumentFragment();
    const shown = Math.min(this.matches.length, 500);
    const summaryText =
      `${this.matches.length} match${this.matches.length === 1 ? "" : "es"}` +
      (shown < this.matches.length ? ` (showing the first ${shown})` : "");

    const model = this.editor.getModel();
    const moduleName = this.activeModuleLabel(model);
    const previewReplace = !this.replaceRow.hidden;
    const namedMatcher =
      previewReplace && this.options().regex && this.findInput.value.includes("(?<")
        ? this.buildPreviewMatcher()
        : null;

    const items: RenderedMatchItem[] = [];
    for (let i = 0; i < shown; i++) {
      const match = this.matches[i];
      if (!match) {
        continue;
      }
      const range = match.range;
      const line = model?.getLineContent(range.startLineNumber) ?? "";
      const sameLineEndCol =
        range.endLineNumber === range.startLineNumber ? range.endColumn : line.length + 1;
      const hitLen = Math.max(0, sameLineEndCol - range.startColumn);
      const index = i;
      items.push({
        module: moduleName,
        line: range.startLineNumber,
        column: range.startColumn,
        length: hitLen,
        preview: line,
        replacementText: previewReplace ? this.replacementFor(match, namedMatcher) : null,
        onActivate: () => {
          if (this.isLocalScope() && index < this.matches.length) {
            this.current = index;
            this.step(0);
          }
        },
      });
    }

    this.appendGroupedMatchResults(fragment, items, summaryText, () => {
      const m = this.editor.getModel();
      const mod = this.activeModuleLabel(m);
      return this.matches
        .map(
          (hit) =>
            `${mod} (${hit.range.startLineNumber}): ${(m?.getLineContent(hit.range.startLineNumber) ?? "").trim()}`,
        )
        .join("\n");
    });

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
    this.decorations.set(
      this.matches.map((match) => ({
        range: match.range,
        options: {
          className: "findMatch",
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
          overviewRuler: {
            color: { id: "editorOverviewRuler.findMatchForeground" },
            position: monaco.editor.OverviewRulerLane.Center,
          },
        },
      })),
    );
    this.decorateCurrent();
  }

  private decorateCurrent(): void {
    const active = this.current >= 0 ? this.matches[this.current] : undefined;
    this.currentDecorations.set(
      active
        ? [
            {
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
            },
          ]
        : [],
    );
  }

  private updateCounter(): void {
    if (!this.isLocalScope()) {
      this.counter.textContent = "";
      return;
    }
    if (this.emptySelectionScope) {
      this.counter.textContent = uiT("ui.vbide.search.noSelection");
    } else if (this.findInput.value.length === 0) {
      this.counter.textContent = "";
    } else if (this.invalidPattern) {
      this.counter.textContent = uiT("ui.vbide.search.invalidPattern");
    } else if (this.runawayPattern) {
      this.counter.textContent = uiT("ui.vbide.search.patternTooSlow");
    } else if (this.matches.length === 0) {
      this.counter.textContent = uiT("ui.vbide.search.noResults");
    } else {
      this.counter.textContent = uiT("ui.vbide.search.countOfTotal", {
        current: this.current + 1,
        total: this.matches.length,
      });
    }
  }

  refreshLocalization(): void {
    this.findInput.placeholder = uiT("ui.webviews.moduleSearch.findPlaceholder");
    const findAria = uiT("ui.vbide.search.findAria");
    this.findInput.title = findAria;
    this.findInput.setAttribute("aria-label", findAria);

    this.caseButton.title = uiT("ui.vbide.search.matchCase");
    this.wordButton.title = uiT("ui.vbide.search.wholeWord");
    this.regexButton.title = uiT("ui.vbide.search.useRegex");
    this.codeOnlyButton.title = uiT("ui.vbide.search.codeOnly");

    this.scopeSelect.setAttribute("aria-label", uiT("ui.vbide.search.scopeAria"));
    this.scopeSelect.title = uiT("ui.vbide.search.scopeTitle");
    const scopeKeys: Record<string, string> = {
      selection: "ui.vbide.search.scopeSelection",
      procedure: "ui.vbide.search.scopeProcedure",
      module: "ui.vbide.search.scopeModule",
      project: "ui.vbide.search.scopeProject",
      all: "ui.vbide.search.scopeAll",
    };
    for (const option of this.scopeSelect.options) {
      const key = scopeKeys[option.value];
      if (key) {
        option.textContent = uiT(key);
      }
    }

    this.findAllButton.textContent = uiT("ui.vbide.search.findAll");
    const prevLabel = uiT("ui.vbide.search.previousMatch");
    this.previousButton.title = prevLabel;
    this.previousButton.setAttribute("aria-label", prevLabel);
    const nextLabel = uiT("ui.vbide.search.nextMatch");
    this.nextButton.title = nextLabel;
    this.nextButton.setAttribute("aria-label", nextLabel);
    const closeLabel = uiT("ui.vbide.search.closeEscape");
    this.closeButton.title = closeLabel;
    this.closeButton.setAttribute("aria-label", closeLabel);

    this.replaceInput.placeholder = uiT("ui.vbide.search.replacePlaceholder");
    const replaceAria = uiT("ui.vbide.search.replaceAria");
    this.replaceInput.title = replaceAria;
    this.replaceInput.setAttribute("aria-label", replaceAria);
    this.preserveCaseButton.title = uiT("ui.vbide.search.preserveCase");
    this.replaceButton.textContent = uiT("ui.webviews.moduleSearch.replaceOne");
    this.replaceAllButton.textContent = uiT("ui.webviews.moduleSearch.replaceAll");

    this.scopeWidenButton.textContent = uiT("ui.vbide.search.widenToModule");
    this.scopeWidenButton.title = uiT("ui.vbide.search.widenToModuleTitle");

    const toggleReplace = uiT("ui.vbide.search.toggleReplace");
    this.expandButton.title = toggleReplace;
    this.expandButton.setAttribute("aria-label", toggleReplace);
    this.results.setAttribute("aria-label", uiT("ui.vbide.search.resultsAria"));

    if (this.isOpen && this.isLocalScope()) {
      this.findInLocalScope(true);
    } else {
      this.updateCounter();
    }
    this.refreshOpenResultsPreview();
  }

  private next(): void {
    if (this.isLocalScope()) {
      this.recordActiveInputsToHistory(false);
      this.flushPendingRefind();
      if (!this.verdictPending && this.matches.length > 0) {
        const currentRange = this.matches[this.current]?.range;
        const sel = this.editor.getSelection();
        if (
          currentRange &&
          (!sel ||
            sel.startLineNumber !== currentRange.startLineNumber ||
            sel.startColumn !== currentRange.startColumn ||
            sel.endLineNumber !== currentRange.endLineNumber ||
            sel.endColumn !== currentRange.endColumn)
        ) {
          this.step(0);
          return;
        }
      }
    }
    this.step(1);
  }

  private previous(): void {
    if (this.isLocalScope()) {
      this.recordActiveInputsToHistory(false);
    }
    this.step(-1);
  }

  private step(direction: number): void {
    if (!this.isLocalScope()) {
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
    this.applyingSearchSelection = true;
    try {
      this.editor.setSelection(range);
      this.lastNavigatedRange = range;
      this.editor.revealRangeInCenterIfOutsideViewport(range);
    } finally {
      this.applyingSearchSelection = false;
    }
    this.decorateCurrent();
    this.updateCounter();
  }

  private replaceCurrent(): void {
    if (!this.isLocalScope()) {
      return;
    }

    this.recordActiveInputsToHistory(true);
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
    const wasZeroLength = range.isEmpty();
    const start = range.getStartPosition();
    const replacement = this.replacementFor(this.matches[this.current]);
    const end = positionAfterReplacement(start.lineNumber, start.column, replacement);
    const afterEnd = new monaco.Position(end.lineNumber, end.column);

    if (this.scope() === "procedure") {
      this.procedureAnchorPosition = start;
    }

    this.applyingSearchSelection = true;
    let applied: boolean;
    try {
      this.editor.pushUndoStop();
      applied = this.editor.executeEdits("xlide-search", [{ range, text: replacement }]);
      this.editor.pushUndoStop();
    } finally {
      this.applyingSearchSelection = false;
    }
    if (!applied) {
      return;
    }
    window.clearTimeout(this.refindTimer);
    this.refindTimer = undefined;
    this.vouchForPattern();
    this.findInLocalScope(false);
    if (this.matches.length > 0) {
      let anchor = afterEnd;
      if (wasZeroLength) {
        const model = this.editor.getModel();
        if (model) {
          const maxLine = model.getLineCount();
          if (
            afterEnd.lineNumber <= maxLine &&
            afterEnd.column < model.getLineMaxColumn(afterEnd.lineNumber)
          ) {
            anchor = new monaco.Position(afterEnd.lineNumber, afterEnd.column + 1);
          } else if (afterEnd.lineNumber < maxLine) {
            anchor = new monaco.Position(afterEnd.lineNumber + 1, 1);
          } else {
            anchor = new monaco.Position(1, 1);
          }
        }
      }
      this.current = this.nearestMatch(anchor);
      this.step(0);
    }
  }

  private replaceAllRun(): void {
    if (!this.isLocalScope()) {
      this.runScoped(true);
      return;
    }

    this.recordActiveInputsToHistory(true);
    this.flushPendingRefind();

    if (this.verdictPending) {
      this.afterVerdict = () => this.replaceAllRun();
      return;
    }

    if (this.matches.length === 0) {
      return;
    }

    if (this.scope() === "procedure") {
      const firstStart = this.matches[0]?.range.getStartPosition();
      if (firstStart) {
        this.procedureAnchorPosition = firstStart;
      }
    }

    // One executeEdits, so the whole replace is one undo step and flows the same
    // didChange path as typing; the host and engine learn of it the ordinary way.
    const count = this.matches.length;
    const namedMatcher =
      this.options().regex && this.findInput.value.includes("(?<")
        ? this.buildPreviewMatcher()
        : null;
    this.applyingSearchSelection = true;
    let applied: boolean;
    try {
      this.editor.pushUndoStop();
      applied = this.editor.executeEdits(
        "xlide-search",
        this.matches.map((match) => ({
          range: match.range,
          text: this.replacementFor(match, namedMatcher),
        })),
      );
      this.editor.pushUndoStop();
    } finally {
      this.applyingSearchSelection = false;
    }
    if (!applied) {
      return;
    }
    window.clearTimeout(this.refindTimer);
    this.refindTimer = undefined;
    this.vouchForPattern();
    this.findInLocalScope(false);
    this.counter.textContent = uiT("ui.vbide.search.replacedCount", { count });
  }

  /**
   * What a match becomes: the replace box as written for a plain query, and for a pattern the
   * same with `$1`, `$&`, `$$`, `\n` and `\t` worked out from what this match captured, plus
   * optional Preserve Case adaptation.
   */
  private replacementFor(
    match: monaco.editor.FindMatch | undefined,
    prebuiltMatcher?: RegExp | null,
  ): string {
    const { regex, preserveCase } = this.options();
    const model = this.editor.getModel();
    const groups =
      match?.matches ??
      (match && model
        ? [model.getValueInRange(match.range, monaco.editor.EndOfLinePreference.LF)]
        : []);
    let namedGroups: Readonly<Record<string, string | undefined>> | undefined;
    if (regex && match && model && this.findInput.value.includes("(?<")) {
      const matcher = prebuiltMatcher ?? this.buildPreviewMatcher();
      if (matcher) {
        const startLine = match.range.startLineNumber;
        const endLine = match.range.endLineNumber;
        const windowRange = new monaco.Range(
          startLine,
          1,
          endLine,
          model.getLineMaxColumn(endLine),
        );
        const windowText = model.getValueInRange(windowRange, monaco.editor.EndOfLinePreference.LF);
        const startOffset = Math.max(0, match.range.startColumn - 1);
        matcher.lastIndex = startOffset;
        const execResult = matcher.exec(windowText);
        if (execResult && execResult.index === startOffset) {
          namedGroups = execResult.groups;
        }
      }
    }
    return expandReplacement(this.replaceInput.value, groups, regex, preserveCase, namedGroups);
  }
}
