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
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { PatternGuard } from "./patternguard.js";
import { SearchDecorations } from "./search/decorations.js";
import {
  createSearchNote,
  createSearchWidgetDom,
  fitSearchInput,
  readSearchOptions,
  refreshSearchDomLocalization,
  setReplaceRowShown,
  syncLocalScopeControls,
  wireSearchWidgetControls,
  type SearchWidgetElements,
} from "./search/dom.js";
import { SearchInputHistory } from "./search/history.js";
import { handleSearchWidgetKeyDown, registerSearchEditor } from "./search/keyboard.js";
import {
  anchorAfterReplacement,
  applyMultiCursorSelections,
  applySearchEdits,
  computeReplacementForMatch,
  findModelMatches,
  formatLocalCounterText,
  nearestMatchIndex,
} from "./search/replace.js";
import {
  applyEmptyReplaceDeletePreview,
  buildPreviewMatcher,
  previewReplacementForMatch,
  renderLocalResultsToContainer,
  renderScopedPayloadToContainer,
  resolveActiveModuleLabel,
  syncActiveResultRow,
} from "./search/results.js";
import { SearchScopeResolver } from "./search/scopes.js";
import type {
  DeletePreviewTarget,
  ScopedPayload,
  SearchMatch,
  SearchOptions,
  SearchReplaceTarget,
  SearchScope,
  SearchWidgetHandlers,
  SearchWidgetState,
} from "./search/types.js";
import { isValidPattern } from "./searchreplace.js";

export class SearchWidget {
  /** The active group's editor - the widget searches wherever the developer is. */
  private readonly editorOf: () => monaco.editor.IStandaloneCodeEditor;
  private readonly handlers: SearchWidgetHandlers;
  private readonly ui: SearchWidgetElements;
  private readonly history = new SearchInputHistory();
  private readonly scopes = new SearchScopeResolver();
  private readonly decorations = new SearchDecorations();

  private get editor(): monaco.editor.IStandaloneCodeEditor {
    return this.editorOf();
  }

  /** Whether the local-scope match table is showing; it rides every re-find while true. */
  private moduleResultsOpen = false;

  /** Whether the widget is showing; mirrored into a context key PER EDITOR so Escape can be
   * claimed inside whichever editor has it, only while it matters. */
  private readonly openKeys = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IContextKey<boolean>
  >();
  private isOpen = false;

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

  /** Tracks last `(editor, model)` scanned by local tab/editor transitions to avoid double re-finds. */
  private lastLocalEditor: monaco.editor.IStandaloneCodeEditor | null = null;
  private lastLocalModel: monaco.editor.ITextModel | null = null;

  /** The scoped search whose answer is awaited; older answers are ignored. */
  private pendingSearchId = 0;

  /** Generation floor for active scoped query; in-flight per-row/per-group replaces above this stay valid. */
  private activeScopedGenerationId = 0;

  /** In-flight single-match / single-group replace IDs mapped to deferred dismissed-coordinate shift callbacks. */
  private readonly pendingSingleReplaces = new Map<
    number,
    { stepNext: boolean; applyShift?: () => void }
  >();

  /** The scope the search in flight was asked in; null once the scope has changed under it. */
  private askedScope: string | null = null;

  /** The last answer to a host-scoped search (Project / All), as the host reported it. */
  private scopedResult: {
    matches: number;
    truncated: boolean;
    replaced: number;
    invalid: boolean;
  } | null = null;
  private lastScopedPayload: ScopedPayload | null = null;
  private currentScoped = -1;
  private scopedQuerySig: string | null = null;
  private dismissedScoped: { project: string; module: string; line: number; column: number }[] = [];
  private dismissedTrackerEntries: {
    token: number;
    target: {
      project: string;
      module: string;
      line: number;
      column: number;
    };
  }[] = [];
  private dismissedTrackerModelUri: string | null = null;
  private hasDismissedScoped = false;
  private stepAfterSingleReplace = false;
  private savedScopedCycle: { sig: string | null; index: number } | null = null;
  private pendingScopedCycleDirection: number | null = null;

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

  private suppressScopeAutoRun = false;
  private covered = false;

  constructor(editorOf: () => monaco.editor.IStandaloneCodeEditor, handlers: SearchWidgetHandlers) {
    this.editorOf = editorOf;
    this.handlers = handlers;

    this.ui = createSearchWidgetDom(
      (input) => {
        if (input === this.ui.findInput) {
          this.history.onUserInput("find");
        } else if (input === this.ui.replaceInput) {
          this.history.onUserInput("replace");
        }
      },
      () => this.close(),
    );

    this.wire();
    onDidChangeUiLanguage(() => this.refreshLocalization());
  }

  /**
   * Puts the widget over a group's editor area. Called for the active group at boot and
   * whenever the active group changes, so the widget floats where the developer works.
   */
  attachTo(container: HTMLElement): void {
    if (this.ui.root.parentElement !== container) {
      container.appendChild(this.ui.root);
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
      this.decorations.clearAll(true);
      if (this.scope() === "selection") {
        this.captureSelectionScopeFromEditor(true);
      }
      this.lastLocalEditor = currentEditor;
      this.lastLocalModel = currentModel;
      this.findInLocalScope(false);
    } else {
      this.lastLocalEditor = null;
      this.lastLocalModel = null;
      if (this.isOpen && !this.isLocalScope()) {
        this.paintScopedDecorations();
      }
    }
  }

  private currentScopedQuerySignature(): string {
    const opts = this.options();
    return JSON.stringify([
      this.scope(),
      this.ui.findInput.value,
      opts.matchCase,
      opts.wholeWord,
      opts.regex,
      opts.codeOnly,
    ]);
  }

  private hasScopedMatches(): boolean {
    return (
      !this.isLocalScope() &&
      this.lastScopedPayload !== null &&
      !this.lastScopedPayload.invalid &&
      this.lastScopedPayload.matches.length > 0
    );
  }

  private hasLoadedScopedMatches(): boolean {
    return this.hasScopedMatches() && this.scopedQuerySig === this.currentScopedQuerySignature();
  }

  private isDismissedScopedMatch(match: SearchMatch): boolean {
    const proj = (match.project ?? "").toLowerCase();
    const mod = match.module.toLowerCase();
    return this.dismissedScoped.some(
      (d) =>
        d.module === mod &&
        (d.project === "" || proj === "" || d.project === proj) &&
        (d.line <= 0 || (d.line === match.line && d.column === match.column)),
    );
  }

  private updateEmptyReplaceDeletePreview(target: DeletePreviewTarget | null): void {
    if (this.ui.replaceRow.hidden || this.ui.replaceInput.value.length > 0) {
      applyEmptyReplaceDeletePreview(this.ui.results, null, -1);
      return;
    }
    const activeIdx = this.isLocalScope() ? this.current : this.currentScoped;
    applyEmptyReplaceDeletePreview(this.ui.results, target, activeIdx);
  }

  private syncControlsAndCounter(): void {
    syncLocalScopeControls(this.ui, this.isLocalScope(), this.hasScopedMatches());
    this.updateCounter();
  }

  private paintScopedDecorations(): void {
    if (!this.isOpen || this.isLocalScope()) {
      return;
    }
    const editor = this.editor;
    const model = editor.getModel();
    const payload = this.lastScopedPayload;
    if (!model || !payload || payload.invalid || payload.matches.length === 0) {
      this.decorations.clearMatches(editor);
      return;
    }

    const activeDoc = this.handlers.activeDocument?.() ?? null;
    if (activeDoc?.face) {
      this.decorations.clearMatches(editor);
      return;
    }
    const activeModule = (
      activeDoc?.module ?? resolveActiveModuleLabel(model, this.handlers.activeModuleName)
    ).toLowerCase();
    const activeProject = (activeDoc?.project ?? "").toLowerCase();
    if (!activeModule) {
      this.decorations.clearMatches(editor);
      return;
    }

    const lineCount = model.getLineCount();
    const editorMatches: { readonly range: monaco.Range }[] = [];
    let currentInEditor = -1;

    payload.matches.forEach((m, idx) => {
      if (m.module.toLowerCase() !== activeModule) {
        return;
      }
      const matchProj = (m.project ?? "").toLowerCase();
      if (activeProject !== "" && matchProj !== "" && matchProj !== activeProject) {
        return;
      }
      if (m.line < 1 || m.line > lineCount) {
        return;
      }
      const maxCol = model.getLineMaxColumn(m.line);
      const startCol = Math.min(Math.max(1, m.column), maxCol);
      const endCol = Math.min(Math.max(startCol, m.column + Math.max(0, m.length)), maxCol);
      const range = new monaco.Range(m.line, startCol, m.line, endCol);
      if (idx === this.currentScoped) {
        currentInEditor = editorMatches.length;
      }
      editorMatches.push({ range });
    });

    this.decorations.setMatches(editor, editorMatches, currentInEditor);
  }

  /** Routes the answer to a scoped search; the bridge calls this on searchResult. */
  showSearchResults(
    id: number,
    matches: SearchMatch[],
    truncated: boolean,
    replaced: number,
    invalid = false,
    singleModule?: string | null,
    singleProject?: string | null,
  ): void {
    const singleMeta = this.pendingSingleReplaces.get(id);
    if (singleMeta) {
      this.pendingSingleReplaces.delete(id);
    }
    const isStale = singleModule ? id < this.activeScopedGenerationId : id < this.pendingSearchId;
    if (!this.isOpen || isStale || this.isLocalScope() || this.scope() !== this.askedScope) {
      return;
    }

    const hadFocusInResults =
      document.activeElement instanceof HTMLElement &&
      this.ui.results.contains(document.activeElement);

    if (!singleModule) {
      this.pendingSearchId = id;
      this.activeScopedGenerationId = id;
      this.pendingSingleReplaces.clear();
    } else if (id > this.pendingSearchId) {
      this.pendingSearchId = id;
    }
    const wantStepAfterSingle = singleMeta ? singleMeta.stepNext : this.stepAfterSingleReplace;
    this.stepAfterSingleReplace = false;

    if (singleModule && this.lastScopedPayload) {
      if (replaced > 0 && singleMeta?.applyShift) {
        singleMeta.applyShift();
      }
      const targetMod = singleModule.toLowerCase();
      const targetProj = (singleProject ?? "").toLowerCase();
      const matchesTargetModule = (m: SearchMatch): boolean => {
        if (m.module.toLowerCase() !== targetMod) {
          return false;
        }
        const mp = (m.project ?? "").toLowerCase();
        return targetProj === "" || mp === "" || mp === targetProj;
      };

      const filteredModuleMatches = matches.filter((m) => !this.isDismissedScopedMatch(m));
      const nextMatches: SearchMatch[] = [];
      let inserted = false;
      for (const existing of this.lastScopedPayload.matches) {
        if (matchesTargetModule(existing)) {
          if (!inserted) {
            nextMatches.push(...filteredModuleMatches);
            inserted = true;
          }
        } else {
          nextMatches.push(existing);
        }
      }
      if (!inserted && filteredModuleMatches.length > 0) {
        nextMatches.push(...filteredModuleMatches);
      }

      const totalReplaced = (this.lastScopedPayload.replaced ?? 0) + replaced;
      if (nextMatches.length === 0) {
        this.currentScoped = -1;
      } else if (this.currentScoped >= nextMatches.length) {
        this.currentScoped = 0;
      } else if (this.currentScoped < 0) {
        this.currentScoped = 0;
      }

      this.scopedResult = {
        matches: nextMatches.length,
        truncated: this.lastScopedPayload.truncated,
        replaced: totalReplaced,
        invalid,
      };
      this.lastScopedPayload = {
        id,
        matches: nextMatches,
        truncated: this.lastScopedPayload.truncated,
        replaced: totalReplaced,
        invalid,
      };
      this.renderScopedPayload(this.lastScopedPayload);
      this.paintScopedDecorations();
      this.syncControlsAndCounter();
      if (wantStepAfterSingle && this.currentScoped >= 0 && nextMatches[this.currentScoped]) {
        this.activateScopedMatch(this.currentScoped, true);
      } else if (
        hadFocusInResults &&
        !(
          document.activeElement instanceof HTMLElement &&
          this.ui.results.contains(document.activeElement)
        )
      ) {
        if (nextMatches.length > 0) {
          const focusIdx = Math.max(0, Math.min(this.currentScoped, nextMatches.length - 1));
          (
            this.ui.results.querySelector<HTMLElement>(
              `.search-row[data-match-index="${focusIdx}"]`,
            ) ?? this.ui.findInput
          ).focus();
        } else {
          this.ui.findInput.focus();
        }
      }
      return;
    }

    this.dismissedScoped = [];
    this.dismissedTrackerEntries = [];
    this.dismissedTrackerModelUri = null;
    this.decorations.clearDismissed(this.editor);
    this.hasDismissedScoped = false;
    const nextSig = invalid || replaced > 0 ? null : this.currentScopedQuerySignature();
    this.scopedQuerySig = nextSig;

    const cycleDir = this.pendingScopedCycleDirection;
    this.pendingScopedCycleDirection = null;
    let initialScopedIndex = !invalid && matches.length > 0 ? 0 : -1;
    let navigateOnCycle = false;
    if (cycleDir !== null && !invalid && matches.length > 0) {
      navigateOnCycle = true;
      if (this.savedScopedCycle && nextSig !== null && this.savedScopedCycle.sig === nextSig) {
        const base = this.savedScopedCycle.index;
        initialScopedIndex =
          base < 0
            ? cycleDir < 0
              ? matches.length - 1
              : 0
            : (base + cycleDir + matches.length) % matches.length;
      } else {
        initialScopedIndex = cycleDir < 0 ? matches.length - 1 : 0;
      }
    }
    this.savedScopedCycle = null;

    this.currentScoped = initialScopedIndex;
    this.scopedResult = { matches: matches.length, truncated, replaced, invalid };
    this.lastScopedPayload = { id, matches, truncated, replaced, invalid };
    this.renderScopedPayload(this.lastScopedPayload);
    this.paintScopedDecorations();
    this.syncControlsAndCounter();
    if (navigateOnCycle && initialScopedIndex >= 0) {
      this.activateScopedMatch(initialScopedIndex, true);
    } else if (
      hadFocusInResults &&
      !(
        document.activeElement instanceof HTMLElement &&
        this.ui.results.contains(document.activeElement)
      )
    ) {
      this.ui.findInput.focus();
    }
  }

  private shouldPreviewReplace(): boolean {
    return !this.ui.replaceRow.hidden && this.ui.replaceInput.value.length > 0;
  }

  private activateScopedMatch(index: number, scrollRow = false): void {
    const payload = this.lastScopedPayload;
    if (!payload || index < 0 || index >= payload.matches.length) {
      return;
    }
    const match = payload.matches[index]!;
    this.currentScoped = index;
    syncActiveResultRow(this.ui.results, index, scrollRow);
    const endColumn = match.length > 0 ? match.column + match.length : undefined;
    this.handlers.navigate(
      match.module,
      match.line,
      match.column,
      false,
      match.project ?? undefined,
      endColumn,
    );
    this.paintScopedDecorations();
    this.updateCounter();
  }

  private dismissScopedMatch(index: number): void {
    const payload = this.lastScopedPayload;
    if (!payload || index < 0 || index >= payload.matches.length) {
      return;
    }
    const hadFocusInResults =
      document.activeElement instanceof HTMLElement &&
      this.ui.results.contains(document.activeElement);
    const removed = payload.matches[index]!;
    this.hasDismissedScoped = true;
    const entry = {
      project: (removed.project ?? "").toLowerCase(),
      module: removed.module.toLowerCase(),
      line: removed.line,
      column: removed.column,
    };
    this.dismissedScoped.push(entry);
    this.trackScopedDismissedInActiveEditor(removed, entry);
    const nextMatches = payload.matches.filter((_, i) => i !== index);
    if (nextMatches.length === 0) {
      this.currentScoped = -1;
    } else if (this.currentScoped > index) {
      this.currentScoped--;
    } else if (this.currentScoped >= nextMatches.length) {
      this.currentScoped = nextMatches.length - 1;
    }

    this.scopedResult = {
      matches: nextMatches.length,
      truncated: payload.truncated,
      replaced: payload.replaced,
      invalid: payload.invalid,
    };
    this.lastScopedPayload = {
      ...payload,
      matches: nextMatches,
    };
    this.renderScopedPayload(this.lastScopedPayload);
    this.paintScopedDecorations();
    this.syncControlsAndCounter();

    if (hadFocusInResults) {
      if (nextMatches.length > 0) {
        const focusIdx = Math.min(index, nextMatches.length - 1);
        (
          this.ui.results.querySelector<HTMLElement>(
            `.search-row[data-match-index="${focusIdx}"]`,
          ) ?? this.ui.findInput
        ).focus();
      } else {
        this.ui.findInput.focus();
      }
    }
  }

  private replaceScopedMatchAt(index: number, navigateNext: boolean): void {
    const payload = this.lastScopedPayload;
    if (!payload || index < 0 || index >= payload.matches.length) {
      return;
    }
    if (!this.handlers.replaceMatch) {
      return;
    }
    const target = payload.matches[index]!;
    this.recordActiveInputsToHistory(true);
    const { matchCase, wholeWord, regex, codeOnly, preserveCase } = this.options();
    const query = this.ui.findInput.value;
    const replacement = this.ui.replaceInput.value;

    // Defer shifting already-dismissed coordinates in the same module until `replaced > 0` confirms
    // the write actually ran (so refused Break/Run-Mode replaces never shift dismissed rows, #644).
    const singleMatcher = buildPreviewMatcher(query, regex, matchCase);
    const approxExpanded = previewReplacementForMatch(
      target.preview,
      target.column,
      target.length,
      replacement,
      regex,
      preserveCase,
      singleMatcher,
    );
    const repLines = approxExpanded.split(/\r?\n/);
    const deltaLines = repLines.length - 1;
    const tProj = (target.project ?? "").toLowerCase();
    const tMod = target.module.toLowerCase();
    const applyShift = (): void => {
      for (const d of this.dismissedScoped) {
        if (d.module !== tMod || (d.project !== "" && tProj !== "" && d.project !== tProj)) {
          continue;
        }
        if (d.line === target.line && d.column > target.column) {
          d.line += deltaLines;
          d.column =
            deltaLines === 0
              ? d.column - target.length + (repLines[0]?.length ?? 0)
              : (repLines[repLines.length - 1]?.length ?? 0) +
                1 +
                (d.column - (target.column + target.length));
        } else if (d.line > target.line) {
          d.line += deltaLines;
        }
      }
    };

    this.currentScoped = index;
    this.askedScope = this.scope();
    const reqId = this.handlers.replaceMatch(
      query,
      matchCase,
      wholeWord,
      regex,
      codeOnly,
      preserveCase,
      this.scope(),
      replacement,
      {
        ...(target.project ? { project: target.project } : {}),
        module: target.module,
        line: target.line,
        column: target.column,
      },
    );
    this.pendingSingleReplaces.set(reqId, { stepNext: navigateNext, applyShift });
    if (reqId > this.pendingSearchId) {
      this.pendingSearchId = reqId;
    }
  }

  private trackScopedDismissedInActiveEditor(
    removed: SearchMatch,
    entry: { project: string; module: string; line: number; column: number },
  ): void {
    const model = this.editor.getModel();
    const activeDoc = this.handlers.activeDocument?.() ?? null;
    if (!model || activeDoc?.face) {
      return;
    }
    const activeMod = (
      activeDoc?.module ?? resolveActiveModuleLabel(model, this.handlers.activeModuleName)
    ).toLowerCase();
    const activeProj = (activeDoc?.project ?? "").toLowerCase();
    if (
      entry.module !== activeMod ||
      (activeProj !== "" && entry.project !== "" && activeProj !== entry.project)
    ) {
      return;
    }
    const uri = model.uri.toString();
    if (this.dismissedTrackerModelUri !== uri) {
      this.decorations.clearDismissed(this.editor);
      this.dismissedTrackerEntries = [];
      this.dismissedTrackerModelUri = uri;
    }
    if (removed.line >= 1 && removed.line <= model.getLineCount()) {
      const maxCol = model.getLineMaxColumn(removed.line);
      const startCol = Math.min(Math.max(1, removed.column), maxCol);
      const endCol =
        removed.length <= 0
          ? startCol
          : Math.min(Math.max(startCol + 1, removed.column + removed.length), maxCol);
      const token = this.decorations.addDismissedRange(
        this.editor,
        new monaco.Range(removed.line, startCol, removed.line, endCol),
      );
      if (token > 0) {
        this.dismissedTrackerEntries.push({ token, target: entry });
      }
    }
  }

  private dismissScopedGroup(project: string | null | undefined, module: string): void {
    const payload = this.lastScopedPayload;
    if (!payload) {
      return;
    }
    const hadFocusInResults =
      document.activeElement instanceof HTMLElement &&
      this.ui.results.contains(document.activeElement);
    const modLower = module.toLowerCase();
    const projLower = (project ?? "").toLowerCase();
    this.hasDismissedScoped = true;
    this.dismissedScoped.push({
      project: projLower,
      module: modLower,
      line: 0,
      column: 0,
    });

    const matchesGroup = (m: SearchMatch): boolean => {
      if (m.module.toLowerCase() !== modLower) {
        return false;
      }
      const mp = (m.project ?? "").toLowerCase();
      return projLower === "" || mp === "" || mp === projLower;
    };

    let removedBeforeCurrent = 0;
    let currentWasInGroup = false;
    const nextMatches: SearchMatch[] = [];
    payload.matches.forEach((m, idx) => {
      if (matchesGroup(m)) {
        if (idx < this.currentScoped) {
          removedBeforeCurrent++;
        } else if (idx === this.currentScoped) {
          currentWasInGroup = true;
        }
      } else {
        nextMatches.push(m);
      }
    });

    if (nextMatches.length === 0) {
      this.currentScoped = -1;
    } else if (currentWasInGroup) {
      this.currentScoped = Math.min(
        Math.max(0, this.currentScoped - removedBeforeCurrent),
        nextMatches.length - 1,
      );
    } else if (this.currentScoped > 0) {
      this.currentScoped = Math.max(0, this.currentScoped - removedBeforeCurrent);
    }

    this.scopedResult = {
      matches: nextMatches.length,
      truncated: payload.truncated,
      replaced: payload.replaced,
      invalid: payload.invalid,
    };
    this.lastScopedPayload = {
      ...payload,
      matches: nextMatches,
    };
    this.renderScopedPayload(this.lastScopedPayload);
    this.paintScopedDecorations();
    this.syncControlsAndCounter();

    if (hadFocusInResults) {
      if (nextMatches.length > 0) {
        (this.ui.results.querySelector<HTMLElement>(".search-group") ?? this.ui.findInput).focus();
      } else {
        this.ui.findInput.focus();
      }
    }
  }

  private replaceScopedGroup(project: string | null | undefined, module: string): void {
    if (!this.lastScopedPayload) {
      return;
    }
    this.recordActiveInputsToHistory(true);
    const { matchCase, wholeWord, regex, codeOnly, preserveCase } = this.options();
    const exclude = this.hasDismissedScoped ? this.serializeDismissedTargets() : undefined;
    this.askedScope = this.scope();
    const reqId = this.handlers.replaceAll(
      this.ui.findInput.value,
      matchCase,
      wholeWord,
      regex,
      codeOnly,
      preserveCase,
      this.scope(),
      this.ui.replaceInput.value,
      [{ ...(project ? { project } : {}), module, line: 0, column: 0 }],
      exclude,
    );
    this.pendingSingleReplaces.set(reqId, { stepNext: false });
    if (reqId > this.pendingSearchId) {
      this.pendingSearchId = reqId;
    }
  }

  private serializeDismissedTargets(): SearchReplaceTarget[] {
    return this.dismissedScoped.map((d) => ({
      ...(d.project ? { project: d.project } : {}),
      module: d.module,
      line: d.line,
      column: d.column,
    }));
  }

  private syncActiveModuleScopedMatches(): void {
    if (
      !this.isOpen ||
      this.ui.root.hidden ||
      this.isLocalScope() ||
      !this.hasLoadedScopedMatches() ||
      !this.lastScopedPayload ||
      this.lastScopedPayload.invalid
    ) {
      return;
    }
    const model = this.editor.getModel();
    const activeDoc = this.handlers.activeDocument?.() ?? null;
    if (!model || activeDoc?.face) {
      return;
    }
    const query = this.ui.findInput.value;
    if (query.length === 0) {
      return;
    }
    const { matchCase, wholeWord, regex, codeOnly } = this.options();
    if (regex) {
      if (!isValidPattern(query)) {
        return;
      }
      const verdict = this.guard.verdict(
        query,
        this.patternFlags(),
        model.getValue(),
        this.textKey(model),
        () => this.syncActiveModuleScopedMatches(),
      );
      if (verdict !== "safe") {
        return;
      }
    }

    const activeModName =
      activeDoc?.module ?? resolveActiveModuleLabel(model, this.handlers.activeModuleName);
    const activeModLower = activeModName.toLowerCase();
    const activeProjLower = (activeDoc?.project ?? "").toLowerCase();
    if (!activeModLower) {
      return;
    }

    if (
      this.dismissedTrackerModelUri === model.uri.toString() &&
      this.dismissedTrackerEntries.length > 0
    ) {
      const byToken = this.decorations.getDismissedRangesByToken(this.editor);
      for (const tracked of this.dismissedTrackerEntries) {
        const r = byToken.get(tracked.token);
        if (r) {
          tracked.target.line = r.startLineNumber;
          tracked.target.column = r.startColumn;
        }
      }
    }

    const matchesActiveModule = (m: SearchMatch): boolean => {
      if (m.module.toLowerCase() !== activeModLower) {
        return false;
      }
      const mp = (m.project ?? "").toLowerCase();
      return activeProjLower === "" || mp === "" || mp === activeProjLower;
    };

    const existingSample = this.lastScopedPayload.matches.find(matchesActiveModule);
    const displayProj = existingSample?.project ?? activeDoc?.project ?? undefined;
    const displayMod = existingSample?.module ?? activeModName;

    const separators = wholeWord
      ? this.editor.getOption(monaco.editor.EditorOption.wordSeparators)
      : null;
    const rawFound = findModelMatches(
      model,
      query,
      null,
      { matchCase, regex, codeOnly },
      separators,
      (m) => this.scopes.nonCodeSpansFor(m),
    );
    const updatedModuleMatches: SearchMatch[] = [];
    for (const hit of rawFound) {
      const r = hit.range;
      const lineText = model.getLineContent(r.startLineNumber);
      const sameLineEnd = r.endLineNumber === r.startLineNumber ? r.endColumn : lineText.length + 1;
      const candidate: SearchMatch = {
        ...(displayProj ? { project: displayProj } : {}),
        module: displayMod,
        line: r.startLineNumber,
        column: r.startColumn,
        length: Math.max(0, sameLineEnd - r.startColumn),
        preview: lineText.length > 200 ? lineText.slice(0, 200) : lineText,
      };
      if (!this.isDismissedScopedMatch(candidate)) {
        updatedModuleMatches.push(candidate);
      }
    }

    const otherCount = this.lastScopedPayload.matches.filter((m) => !matchesActiveModule(m)).length;
    const cap = Math.max(0, 500 - otherCount);
    const boundedModuleMatches = updatedModuleMatches.slice(0, cap);

    const nextMatches: SearchMatch[] = [];
    let inserted = false;
    for (const existing of this.lastScopedPayload.matches) {
      if (matchesActiveModule(existing)) {
        if (!inserted) {
          nextMatches.push(...boundedModuleMatches);
          inserted = true;
        }
      } else {
        nextMatches.push(existing);
      }
    }
    if (!inserted && boundedModuleMatches.length > 0) {
      nextMatches.push(...boundedModuleMatches);
    }

    if (nextMatches.length === 0) {
      this.currentScoped = -1;
    } else if (this.currentScoped >= nextMatches.length) {
      this.currentScoped = nextMatches.length - 1;
    } else if (this.currentScoped < 0) {
      this.currentScoped = 0;
    }

    this.scopedResult = {
      matches: nextMatches.length,
      truncated: this.lastScopedPayload.truncated || updatedModuleMatches.length > cap,
      replaced: this.lastScopedPayload.replaced,
      invalid: false,
    };
    this.lastScopedPayload = {
      ...this.lastScopedPayload,
      matches: nextMatches,
      truncated: this.scopedResult.truncated,
    };
    this.renderScopedPayload(this.lastScopedPayload);
    this.paintScopedDecorations();
    this.syncControlsAndCounter();
  }

  private renderScopedPayload(payload: ScopedPayload): void {
    const { regex, matchCase, preserveCase } = this.options();
    renderScopedPayloadToContainer(this.ui.results, payload, {
      previewReplace: this.shouldPreviewReplace(),
      showReplaceAction: !this.ui.replaceRow.hidden && Boolean(this.handlers.replaceMatch),
      currentIndex: this.currentScoped,
      query: this.ui.findInput.value,
      replacement: this.ui.replaceInput.value,
      regex,
      matchCase,
      preserveCase,
      navigate: (module, line, column, selectLine, project, endColumn) =>
        this.handlers.navigate(module, line, column, selectLine, project, endColumn),
      onActivateIndex: (index) => this.activateScopedMatch(index, false),
      onReplaceIndex: (index) => this.replaceScopedMatchAt(index, false),
      onDismissIndex: (index) => this.dismissScopedMatch(index),
      onReplaceGroup: (project, module) => this.replaceScopedGroup(project, module),
      onDismissGroup: (project, module) => this.dismissScopedGroup(project, module),
      onPreviewDelete: (target) => this.updateEmptyReplaceDeletePreview(target),
    });
  }

  private scope(): SearchScope {
    return this.ui.scopeSelect.value as SearchScope;
  }

  private isLocalScope(scope: string = this.scope()): boolean {
    return scope === "selection" || scope === "procedure" || scope === "module";
  }

  private options(): SearchOptions {
    return readSearchOptions(this.ui);
  }

  private recordActiveInputsToHistory(includeReplace = false): void {
    this.history.record("find", this.ui.findInput.value);
    if (includeReplace && !this.ui.replaceRow.hidden) {
      this.history.record("replace", this.ui.replaceInput.value);
    }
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
    this.ui.scopeSelect.value = next;
    this.ui.scopeSelect.dispatchEvent(new Event("change", { bubbles: true }));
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
    const snapshotMatches = this.matches;
    const snapshotCurrent = this.current;
    this.close();
    this.applyingSearchSelection = true;
    try {
      applyMultiCursorSelections(this.editor, snapshotMatches, snapshotCurrent);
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
    } else if (this.lastScopedPayload && !this.ui.results.hidden) {
      this.renderScopedPayload(this.lastScopedPayload);
    }
  }

  private wire(): void {
    syncLocalScopeControls(this.ui, this.isLocalScope());
    wireSearchWidgetControls(this.ui, {
      onQueryChanged: () => this.queryChanged(),
      onReplacePreviewChanged: () => this.refreshOpenResultsPreview(),
      onScopeChanged: () => {
        if (this.scope() === "selection") {
          this.captureSelectionScopeFromEditor(false);
        } else if (this.scope() === "procedure") {
          this.procedureAnchorPosition = this.editor.getPosition();
        }
        this.scopeChanged();
      },
      onPrevious: () => this.previous(),
      onNext: () => this.next(),
      onReplaceCurrent: () => {
        this.updateEmptyReplaceDeletePreview(null);
        this.replaceCurrent();
      },
      onReplaceAll: () => {
        this.updateEmptyReplaceDeletePreview(null);
        this.replaceAllRun();
      },
      onFindAll: () => {
        this.recordActiveInputsToHistory(false);
        if (this.isLocalScope()) {
          this.decorations.clearDismissed(this.editor);
          this.findInLocalScope(true);
          this.moduleResultsOpen = true;
          this.showModuleResults();
        } else {
          this.runScoped(false);
        }
      },
      onKeyDown: (event) =>
        handleSearchWidgetKeyDown(event, this.ui, this.history, {
          close: () => this.close(),
          next: () => this.next(),
          previous: () => this.previous(),
          toggleSubScope: (target) => this.toggleSubScope(target),
          selectAllMatches: () => this.selectAllMatches(),
          open: (options) => this.open(options),
          recordActiveInputsToHistory: (includeReplace) =>
            this.recordActiveInputsToHistory(includeReplace),
          isLocalScope: () => this.isLocalScope(),
          hasLoadedScopedMatches: () => this.hasLoadedScopedMatches(),
          hasScopedMatches: () => this.hasScopedMatches(),
          runScoped: (replace) => this.runScoped(replace),
          replaceCurrent: () => this.replaceCurrent(),
        }),
    });

    const wireButtonDeletePreview = (
      button: HTMLButtonElement,
      target: DeletePreviewTarget,
    ): void => {
      button.addEventListener("pointerenter", () => this.updateEmptyReplaceDeletePreview(target));
      button.addEventListener("focusin", () => this.updateEmptyReplaceDeletePreview(target));
      button.addEventListener("pointerleave", () => this.updateEmptyReplaceDeletePreview(null));
      button.addEventListener("focusout", () => this.updateEmptyReplaceDeletePreview(null));
    };
    wireButtonDeletePreview(this.ui.replaceButton, { kind: "current" });
    wireButtonDeletePreview(this.ui.replaceAllButton, { kind: "all" });
  }

  /**
   * Wires one editor into the widget: the search actions and keys, the Escape claim, and the
   * re-find listeners. Called once per editor as the workspace creates groups.
   */
  registerOn(editor: monaco.editor.IStandaloneCodeEditor): void {
    registerSearchEditor(editor, this.openKeys, {
      isOpen: () => this.isOpen,
      open: (options) => this.open(options),
      toggleSubScope: (target) => this.toggleSubScope(target),
      ensureOpenForCycle: () => this.ensureOpenForCycle(),
      next: () => this.next(),
      previous: () => this.previous(),
      close: () => this.close(),
      onModelContentChanged: (changedEditor) => {
        if (
          changedEditor !== this.editor ||
          this.ui.root.hidden ||
          (!this.isLocalScope() && !this.hasLoadedScopedMatches())
        ) {
          return;
        }
        window.clearTimeout(this.refindTimer);
        this.refindTimer = window.setTimeout(() => {
          this.refindTimer = undefined;
          if (this.isLocalScope()) {
            this.findInLocalScope(true);
          } else {
            this.syncActiveModuleScopedMatches();
          }
        }, 150);
      },
      onModelChanged: (changedEditor) => {
        if (changedEditor === this.editor && this.isOpen && !this.ui.root.hidden) {
          if (this.isLocalScope()) {
            this.cancelPendingModuleWork();
            this.lastNavigatedRange = null;
            this.procedureAnchorPosition = changedEditor.getPosition();
            this.decorations.clearAll(true);
            if (this.scope() === "selection") {
              this.captureSelectionScopeFromEditor(true);
            }
            this.lastLocalEditor = changedEditor;
            this.lastLocalModel = changedEditor.getModel();
            this.findInLocalScope(false);
          } else {
            this.paintScopedDecorations();
          }
        }
      },
      onCursorSelectionChanged: (changedEditor) => {
        if (
          !this.isOpen ||
          this.ui.root.hidden ||
          this.applyingSearchSelection ||
          changedEditor !== this.editor
        ) {
          return;
        }
        this.lastNavigatedRange = null;
        this.procedureAnchorPosition = changedEditor.getPosition();

        if (this.scope() === "selection") {
          const nonEmpty = (changedEditor.getSelections() ?? []).filter((s) => !s.isEmpty());
          if (nonEmpty.length > 0) {
            this.installSelectionRanges(nonEmpty);
            this.findInLocalScope(false);
          }
        } else if (this.scope() === "procedure") {
          const model = changedEditor.getModel();
          if (model) {
            const anchor =
              this.procedureAnchorPosition ??
              this.editor.getPosition() ??
              new monaco.Position(1, 1);
            const nextProc = this.scopes.resolveProcedureScope(model, anchor);
            const currentRange = this.decorations.getScopeRange(this.editor, 0);
            if (
              !currentRange ||
              currentRange.startLineNumber !== nextProc.range.startLineNumber ||
              currentRange.endLineNumber !== nextProc.range.endLineNumber ||
              this.activeScopeLabel !== this.scopes.describeProcedureBounds(nextProc)
            ) {
              this.findInLocalScope(false);
            }
          }
        }
      },
      onEditorDisposed: (disposedEditor) => {
        if (this.lastLocalEditor === disposedEditor) {
          this.lastLocalEditor = null;
          this.lastLocalModel = null;
        }
        this.decorations.disposeEditor(disposedEditor);
      },
    });
  }

  /** F3 with the widget closed reopens the last search (preserving its scope and query) rather than doing nothing. */
  private ensureOpenForCycle(): boolean {
    if (this.covered) {
      return false;
    }

    if (this.ui.root.hidden) {
      this.open({
        scope: this.scope(),
        preserveQuery: this.ui.findInput.value.length > 0,
        focusWidget: false,
      });
    }

    return !this.ui.root.hidden && this.ui.findInput.value.length > 0;
  }

  /** What the widget is showing, for the xlide api's `ui` route. */
  state(): SearchWidgetState {
    const opts = this.options();
    return {
      open: this.isOpen,
      query: this.ui.findInput.value,
      replacement: this.ui.replaceInput.value,
      scope: this.ui.scopeSelect.value,
      scopeLabel: this.activeScopeLabel,
      matchCase: opts.matchCase,
      wholeWord: opts.wholeWord,
      regex: opts.regex,
      codeOnly: opts.codeOnly,
      preserveCase: opts.preserveCase,
      invalid: this.isLocalScope()
        ? this.invalidPattern || this.runawayPattern
        : (this.scopedResult?.invalid ?? false),
      matches: this.matches.length,
      current: this.current,
      replaceShown: !this.ui.replaceRow.hidden,
      scopedMatches: this.scopedResult?.matches ?? -1,
      scopedCurrent: this.currentScoped,
      scopedTruncated: this.scopedResult?.truncated ?? false,
      scopedReplaced: this.scopedResult?.replaced ?? 0,
    };
  }

  /** Types a query and runs the search, the way the find box does when a developer types in it. */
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
  ): void {
    if (this.covered) {
      return;
    }

    let replaceVisibilityChanged = false;
    this.suppressScopeAutoRun = true;
    try {
      if (!this.isOpen) {
        this.open({
          ...(options?.scope ? { scope: options.scope } : {}),
          ...(options?.withReplace !== undefined ? { withReplace: options.withReplace } : {}),
        });
      } else if (options?.withReplace !== undefined) {
        const wantReplace = Boolean(options.withReplace);
        if (this.ui.replaceRow.hidden === wantReplace) {
          setReplaceRowShown(this.ui, wantReplace);
          replaceVisibilityChanged = true;
        }
      }

      if (options?.scope && this.ui.scopeSelect.value !== options.scope) {
        this.ui.scopeSelect.value = options.scope;
        this.ui.scopeSelect.dispatchEvent(new Event("change", { bubbles: true }));
      } else if (options?.scope === "selection") {
        this.captureSelectionScopeFromEditor(false);
      } else if (options?.scope === "procedure") {
        this.procedureAnchorPosition = this.editor.getPosition();
      }
    } finally {
      this.suppressScopeAutoRun = false;
    }

    for (const [wanted, button] of [
      [options?.matchCase, this.ui.caseButton],
      [options?.wholeWord, this.ui.wordButton],
      [options?.regex, this.ui.regexButton],
      [options?.codeOnly, this.ui.codeOnlyButton],
      [options?.preserveCase, this.ui.preserveCaseButton],
    ] as const) {
      if (wanted !== undefined && (button.getAttribute("aria-pressed") === "true") !== wanted) {
        button.click();
      }
    }

    this.ui.findInput.value = query;
    this.ui.findInput.dispatchEvent(new Event("input", { bubbles: true }));
    if (replaceVisibilityChanged && !this.isLocalScope()) {
      this.refreshOpenResultsPreview();
    }
  }

  /** The buttons, as methods, for a driver that has no pointer. */
  runFindAll(): void {
    this.recordActiveInputsToHistory(false);
    if (this.isLocalScope()) {
      this.decorations.clearDismissed(this.editor);
      this.findInLocalScope(true);
      this.moduleResultsOpen = true;
      this.showModuleResults();
      return;
    }

    this.runScoped(false);
  }

  /** Types into the replace box and reveals it, which is what a developer does before replacing. */
  setReplacement(text: string): void {
    if (this.ui.replaceRow.hidden) {
      setReplaceRowShown(this.ui, true);
    }

    this.ui.replaceInput.value = text;
    this.ui.replaceInput.dispatchEvent(new Event("input", { bubbles: true }));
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

  /** Stands the widget down while the active tab is not code and brings it back with the code. */
  setCovered(covered: boolean): void {
    this.covered = covered;
    if (covered) {
      this.lastLocalEditor = null;
      this.lastLocalModel = null;
    }
    this.ui.root.hidden = covered || !this.isOpen;
  }

  open(options?: {
    scope?: string;
    withReplace?: boolean;
    autoScope?: boolean;
    preserveQuery?: boolean;
    focusWidget?: boolean;
  }): void {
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

    const scopeSwitched = Boolean(targetScope && this.ui.scopeSelect.value !== targetScope);
    if (targetScope && scopeSwitched) {
      this.ui.scopeSelect.value = targetScope;
    }

    const effectiveScope = this.scope();
    if (effectiveScope === "selection") {
      this.captureSelectionScopeFromEditor(false);
    } else if (effectiveScope === "procedure") {
      this.procedureAnchorPosition = this.editor.getPosition();
    }

    const prevQuery = this.ui.findInput.value;
    const primarySelection = selections[0];
    if (
      !options?.preserveQuery &&
      effectiveScope !== "selection" &&
      model &&
      selections.length === 1 &&
      primarySelection &&
      primarySelection.startLineNumber === primarySelection.endLineNumber
    ) {
      this.ui.findInput.value = model.getValueInRange(primarySelection);
      fitSearchInput(this.ui.findInput);
    }
    const queryChanged = this.ui.findInput.value !== prevQuery;

    let replaceVisibilityChanged = false;
    if (options?.withReplace !== undefined) {
      const wantReplace = Boolean(options.withReplace);
      if (this.ui.replaceRow.hidden === wantReplace) {
        setReplaceRowShown(this.ui, wantReplace);
        replaceVisibilityChanged = true;
      }
    }

    this.ui.root.hidden = false;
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
    } else if (replaceVisibilityChanged) {
      this.refreshOpenResultsPreview();
    }
    if (options?.focusWidget !== false) {
      const focused =
        options?.withReplace && this.ui.findInput.value.length > 0
          ? this.ui.replaceInput
          : this.ui.findInput;
      focused.focus();
      focused.select();
    }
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
    this.savedScopedCycle =
      !this.isLocalScope() && this.scopedQuerySig
        ? { sig: this.scopedQuerySig, index: this.currentScoped }
        : null;
    this.pendingScopedCycleDirection = null;
    this.askedScope = null;
    this.lastScopedPayload = null;
    this.currentScoped = -1;
    this.scopedQuerySig = null;
    this.dismissedScoped = [];
    this.dismissedTrackerEntries = [];
    this.dismissedTrackerModelUri = null;
    this.hasDismissedScoped = false;
    this.stepAfterSingleReplace = false;
    this.lastNavigatedRange = null;
    this.lastLocalEditor = null;
    this.lastLocalModel = null;
    this.activeScopeLabel = null;
    this.emptySelectionScope = false;
    this.ui.scopeBar.hidden = true;
    this.ui.root.hidden = true;
    this.isOpen = false;
    for (const key of this.openKeys.values()) {
      key.set(false);
    }
    this.decorations.clearAll(true);
    this.matches = [];
    this.current = -1;
    this.moduleResultsOpen = false;
    this.editor.focus();
  }

  private clearStaleScopedResults(): void {
    this.askedScope = null;
    this.scopedResult = null;
    this.lastScopedPayload = null;
    this.currentScoped = -1;
    this.scopedQuerySig = null;
    this.dismissedScoped = [];
    this.dismissedTrackerEntries = [];
    this.dismissedTrackerModelUri = null;
    this.pendingScopedCycleDirection = null;
    this.hasDismissedScoped = false;
    this.stepAfterSingleReplace = false;
    this.decorations.clearDismissed(this.editor);
    this.decorations.clearMatches(this.editor);
    this.ui.results.hidden = true;
    this.ui.results.replaceChildren();
    this.syncControlsAndCounter();
  }

  private queryChanged(): void {
    this.cancelPendingModuleWork();
    if (this.isLocalScope()) {
      this.decorations.clearDismissed(this.editor);
      this.findInLocalScope(false);
      return;
    }
    if (
      this.scopedQuerySig !== null &&
      this.currentScopedQuerySignature() === this.scopedQuerySig
    ) {
      return;
    }
    if (this.lastScopedPayload !== null || this.scopedResult !== null) {
      this.clearStaleScopedResults();
    }
  }

  private scopeChanged(): void {
    this.cancelPendingModuleWork();
    this.scopedResult = null;
    this.lastScopedPayload = null;
    this.currentScoped = -1;
    this.scopedQuerySig = null;
    this.dismissedScoped = [];
    this.dismissedTrackerEntries = [];
    this.dismissedTrackerModelUri = null;
    this.pendingScopedCycleDirection = null;
    this.hasDismissedScoped = false;
    this.stepAfterSingleReplace = false;
    this.decorations.clearDismissed(this.editor);
    syncLocalScopeControls(this.ui, this.isLocalScope(), false);

    if (this.scope() !== "selection") {
      this.decorations.clearSelectionTrackers(this.editor);
    }

    if (this.isLocalScope()) {
      this.moduleResultsOpen = false;
      this.ui.results.hidden = true;
      this.ui.results.replaceChildren();
      this.lastLocalEditor = this.editor;
      this.lastLocalModel = this.editor.getModel();
      this.findInLocalScope(false);
    } else {
      this.lastLocalEditor = null;
      this.lastLocalModel = null;
      this.decorations.clearMatches(this.editor);
      this.decorations.clearScope(this.editor);
      this.activeScopeLabel = null;
      this.emptySelectionScope = false;
      this.ui.scopeBar.hidden = true;
      this.matches = [];
      this.current = -1;
      this.ui.counter.textContent = "";
      this.moduleResultsOpen = false;
      this.ui.results.replaceChildren();
      this.ui.results.hidden = true;
      this.askedScope = null;
      if (!this.suppressScopeAutoRun && this.ui.findInput.value.length > 0) {
        this.runScoped(false);
      }
      return;
    }

    this.askedScope = null;
  }

  private runScoped(
    replace: boolean,
    targets?: readonly SearchReplaceTarget[],
    excludeTargets?: readonly SearchReplaceTarget[],
  ): void {
    const query = this.ui.findInput.value;
    if (query.length === 0) {
      return;
    }

    this.recordActiveInputsToHistory(replace);
    const { matchCase, wholeWord, regex, codeOnly, preserveCase } = this.options();
    this.ui.results.hidden = false;

    if (regex && !isValidPattern(query)) {
      this.askedScope = null;
      this.scopedResult = { matches: 0, truncated: false, replaced: 0, invalid: true };
      this.lastScopedPayload = null;
      this.currentScoped = -1;
      this.scopedQuerySig = null;
      this.decorations.clearMatches(this.editor);
      this.syncControlsAndCounter();
      this.ui.results.replaceChildren(createSearchNote(uiT("ui.vbide.search.invalidRegexNote")));
      return;
    }

    this.ui.results.replaceChildren(createSearchNote(uiT("ui.vbide.monaco.loading")));
    this.scopedResult = null;
    this.lastScopedPayload = null;
    this.currentScoped = -1;
    this.scopedQuerySig = null;
    this.dismissedScoped = [];
    this.dismissedTrackerEntries = [];
    this.dismissedTrackerModelUri = null;
    this.pendingScopedCycleDirection = null;
    this.decorations.clearDismissed(this.editor);
    this.hasDismissedScoped = false;
    this.stepAfterSingleReplace = false;
    this.decorations.clearMatches(this.editor);
    syncLocalScopeControls(this.ui, false, false);
    this.ui.counter.textContent = "";

    this.askedScope = this.scope();
    this.pendingSingleReplaces.clear();
    const nextReqId = replace
      ? this.handlers.replaceAll(
          query,
          matchCase,
          wholeWord,
          regex,
          codeOnly,
          preserveCase,
          this.scope(),
          this.ui.replaceInput.value,
          targets,
          excludeTargets,
        )
      : this.handlers.search(query, matchCase, wholeWord, regex, codeOnly, this.scope());
    this.pendingSearchId = nextReqId;
    this.activeScopedGenerationId = nextReqId;
  }

  // ---- Selection & Procedure Scope Helpers ----

  private isLastNavigatedSelection(selections: readonly monaco.Selection[]): boolean {
    return (
      selections.length === 1 &&
      this.lastNavigatedRange !== null &&
      monaco.Range.equalsRange(selections[0]!, this.lastNavigatedRange)
    );
  }

  private installSelectionRanges(ranges: readonly monaco.IRange[]): void {
    const model = this.editor.getModel();
    if (!model) {
      this.decorations.clearSelectionTrackers(this.editor);
      return;
    }
    const normalized = this.scopes.normalizeSelectionRanges(model, ranges);
    this.decorations.setSelectionTrackers(this.editor, normalized);
  }

  private captureSelectionScopeFromEditor(forceResetWhenEmpty: boolean): void {
    const nonEmpty = (this.editor.getSelections() ?? []).filter((s) => !s.isEmpty());
    if (nonEmpty.length > 0 && !this.isLastNavigatedSelection(nonEmpty)) {
      this.installSelectionRanges(nonEmpty);
      return;
    }
    if (forceResetWhenEmpty) {
      this.decorations.clearSelectionTrackers(this.editor);
    }
  }

  private paintScopeBounds(
    model: monaco.editor.ITextModel,
    ranges: readonly monaco.Range[],
    icon: "selection" | "symbol-method",
    label: string,
  ): void {
    this.activeScopeLabel = label;
    this.ui.scopeBar.hidden = false;
    this.ui.scopeBarIcon.className = `search-scope-icon codicon codicon-${icon}`;
    this.ui.scopeBarLabel.textContent = label;
    this.decorations.setScopeDecorations(
      this.editor,
      this.scopes.buildScopeDecorations(model, ranges),
    );
  }

  // ---- The local-scope engine: live matches in the current model. ----

  private findInLocalScope(preserveCurrent: boolean): void {
    const model = this.editor.getModel();
    const query = this.ui.findInput.value;
    const scope = this.scope();
    this.invalidPattern = false;
    this.runawayPattern = false;
    this.verdictPending = false;
    this.emptySelectionScope = false;

    const resolved = this.scopes.resolveLocalScopeTarget(
      scope,
      model,
      this.editor,
      this.decorations,
      this.procedureAnchorPosition,
    );
    this.emptySelectionScope = resolved.emptySelectionScope;
    const searchScope = resolved.searchScope;
    if (model && resolved.badge) {
      this.paintScopeBounds(
        model,
        resolved.badge.ranges,
        resolved.badge.icon,
        resolved.badge.label,
      );
    } else {
      this.decorations.clearScope(this.editor);
      this.activeScopeLabel = null;
      this.ui.scopeBar.hidden = true;
    }

    if (!model || query.length === 0 || this.emptySelectionScope) {
      this.afterVerdict = null;
      this.decorations.clearMatches(this.editor);
      this.matches = [];
      this.current = -1;
      this.updateCounter();

      if (this.moduleResultsOpen) {
        if (query.length === 0) {
          this.moduleResultsOpen = false;
          this.ui.results.hidden = true;
          this.ui.results.replaceChildren();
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

    const rawFound =
      !this.invalidPattern && !this.runawayPattern
        ? findModelMatches(
            model,
            query,
            searchScope,
            { matchCase, regex, codeOnly },
            separators,
            (m) => this.scopes.nonCodeSpansFor(m),
          )
        : [];
    const dismissedRanges = this.decorations.getDismissedRanges(this.editor);
    const found =
      dismissedRanges.length > 0
        ? rawFound.filter(
            (hit) => !dismissedRanges.some((d) => monaco.Range.equalsRange(hit.range, d)),
          )
        : rawFound;
    this.matches = found;

    if (this.matches.length === 0) {
      this.current = -1;
    } else if (previous) {
      this.current = nearestMatchIndex(this.matches, previous.getStartPosition());
    } else {
      const anchor =
        scope === "procedure" && this.procedureAnchorPosition
          ? this.procedureAnchorPosition
          : (this.editor.getPosition() ?? new monaco.Position(1, 1));
      this.current = nearestMatchIndex(this.matches, anchor);
    }

    this.decorations.setMatches(this.editor, this.matches, this.current);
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
      this.guard.vouch(this.ui.findInput.value, this.patternFlags(), this.textKey(model));
    }
  }

  private dismissLocalMatch(index: number): void {
    if (!this.isLocalScope() || index < 0 || index >= this.matches.length) {
      return;
    }
    const hadFocusInResults =
      document.activeElement instanceof HTMLElement &&
      this.ui.results.contains(document.activeElement);
    const hit = this.matches[index];
    if (!hit) {
      return;
    }
    this.decorations.addDismissedRange(this.editor, hit.range);
    this.findInLocalScope(true);
    if (hadFocusInResults) {
      if (this.matches.length > 0) {
        const focusIdx = Math.min(index, this.matches.length - 1);
        (
          this.ui.results.querySelector<HTMLElement>(
            `.search-row[data-match-index="${focusIdx}"]`,
          ) ?? this.ui.findInput
        ).focus();
      } else {
        this.ui.findInput.focus();
      }
    }
  }

  private dismissAllLocalMatches(): void {
    if (!this.isLocalScope() || this.matches.length === 0) {
      return;
    }
    const hadFocusInResults =
      document.activeElement instanceof HTMLElement &&
      this.ui.results.contains(document.activeElement);
    for (const hit of this.matches) {
      this.decorations.addDismissedRange(this.editor, hit.range);
    }
    this.findInLocalScope(false);
    if (hadFocusInResults) {
      this.ui.findInput.focus();
    }
  }

  private replaceLocalMatchAt(index: number): void {
    if (!this.isLocalScope() || index < 0 || index >= this.matches.length) {
      return;
    }
    this.current = index;
    this.replaceCurrent();
  }

  private showModuleResults(): void {
    if (this.ui.findInput.value.length === 0) {
      this.moduleResultsOpen = false;
      return;
    }

    const model = this.editor.getModel();
    const { regex, matchCase } = this.options();
    renderLocalResultsToContainer(this.ui.results, {
      model,
      moduleName: resolveActiveModuleLabel(model, this.handlers.activeModuleName),
      matches: this.matches,
      currentIndex: this.current,
      emptySelectionScope: this.emptySelectionScope,
      invalidPattern: this.invalidPattern,
      runawayPattern: this.runawayPattern,
      previewReplace: this.shouldPreviewReplace(),
      showReplaceAction: !this.ui.replaceRow.hidden,
      query: this.ui.findInput.value,
      regex,
      matchCase,
      replacementFor: (match, prebuiltMatcher) => this.replacementFor(match, prebuiltMatcher),
      onActivateIndex: (index) => {
        if (this.isLocalScope() && index < this.matches.length) {
          this.current = index;
          this.step(0);
        }
      },
      onReplaceIndex: (index) => this.replaceLocalMatchAt(index),
      onDismissIndex: (index) => this.dismissLocalMatch(index),
      onReplaceGroup: () => this.replaceAllRun(),
      onDismissGroup: () => this.dismissAllLocalMatches(),
      onPreviewDelete: (target) => this.updateEmptyReplaceDeletePreview(target),
      copyAllLines: () => {
        const m = this.editor.getModel();
        const mod = resolveActiveModuleLabel(m, this.handlers.activeModuleName);
        return this.matches
          .map(
            (hit) =>
              `${mod} (${hit.range.startLineNumber}): ${(m?.getLineContent(hit.range.startLineNumber) ?? "").trim()}`,
          )
          .join("\n");
      },
    });
  }

  private updateCounter(): void {
    if (!this.isLocalScope()) {
      const total = this.lastScopedPayload?.matches.length ?? 0;
      if (this.lastScopedPayload?.invalid) {
        this.ui.counter.textContent = uiT("ui.vbide.search.invalidPattern");
      } else if (total > 0 && this.currentScoped >= 0) {
        this.ui.counter.textContent = uiT("ui.vbide.search.countOfTotal", {
          current: this.currentScoped + 1,
          total,
        });
      } else {
        this.ui.counter.textContent = "";
      }
      return;
    }
    this.ui.counter.textContent = formatLocalCounterText({
      isLocalScope: true,
      emptySelectionScope: this.emptySelectionScope,
      hasQuery: this.ui.findInput.value.length > 0,
      invalidPattern: this.invalidPattern,
      runawayPattern: this.runawayPattern,
      matchCount: this.matches.length,
      currentIndex: this.current,
    });
  }

  refreshLocalization(): void {
    refreshSearchDomLocalization(this.ui);

    if (this.isOpen && this.isLocalScope()) {
      this.findInLocalScope(true);
    } else {
      this.updateCounter();
    }
    this.refreshOpenResultsPreview();
  }

  /**
   * Updates standing scoped search results and dismissed coordinates when an open workbook
   * changes display name on `Save As` (#658, #644).
   */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }

    for (const d of this.dismissedScoped) {
      if (d.project === oldLow) {
        d.project = nextLow;
      }
    }

    if (
      this.lastScopedPayload &&
      this.lastScopedPayload.matches.some((m) => (m.project ?? "").toLowerCase() === oldLow)
    ) {
      this.lastScopedPayload = {
        ...this.lastScopedPayload,
        matches: this.lastScopedPayload.matches.map((m) =>
          (m.project ?? "").toLowerCase() === oldLow ? { ...m, project: nextTrimmed } : m,
        ),
      };
      if (!this.ui.results.hidden && !this.isLocalScope()) {
        this.renderScopedPayload(this.lastScopedPayload);
        this.paintScopedDecorations();
      }
    }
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
      const payload = this.lastScopedPayload;
      if (!payload) {
        if (this.askedScope === this.scope()) {
          this.pendingScopedCycleDirection = direction;
        }
        return;
      }
      if (payload.invalid || payload.matches.length === 0) {
        return;
      }
      const len = payload.matches.length;
      const nextIdx =
        this.currentScoped < 0
          ? direction < 0
            ? len - 1
            : 0
          : (this.currentScoped + direction + len) % len;
      this.activateScopedMatch(nextIdx, true);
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
    this.decorations.setCurrentMatch(this.editor, this.matches[this.current]);
    if (this.moduleResultsOpen) {
      syncActiveResultRow(this.ui.results, this.current, true);
    }
    this.updateCounter();
  }

  private replaceCurrent(): void {
    if (!this.isLocalScope()) {
      if (!this.hasScopedMatches()) {
        return;
      }
      const idx = this.currentScoped >= 0 ? this.currentScoped : 0;
      this.replaceScopedMatchAt(idx, true);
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

    if (this.scope() === "procedure") {
      this.procedureAnchorPosition = start;
    }

    this.applyingSearchSelection = true;
    let applied: boolean;
    try {
      applied = applySearchEdits(this.editor, [{ range, text: replacement }]);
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
      const anchor = anchorAfterReplacement(
        this.editor.getModel(),
        start,
        replacement,
        wasZeroLength,
      );
      this.current = nearestMatchIndex(this.matches, anchor);
      this.step(0);
    }
  }

  private replaceAllRun(): void {
    if (!this.isLocalScope()) {
      if (this.hasDismissedScoped) {
        if (
          !this.lastScopedPayload?.truncated &&
          (this.lastScopedPayload?.matches.length ?? 0) === 0
        ) {
          return;
        }
        this.runScoped(true, undefined, this.serializeDismissedTargets());
        return;
      }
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

    const count = this.matches.length;
    const { regex, matchCase } = this.options();
    const namedMatcher =
      regex && this.ui.findInput.value.includes("(?<")
        ? buildPreviewMatcher(this.ui.findInput.value, regex, matchCase)
        : null;
    this.applyingSearchSelection = true;
    let applied: boolean;
    try {
      applied = applySearchEdits(
        this.editor,
        this.matches.map((match) => ({
          range: match.range,
          text: this.replacementFor(match, namedMatcher),
        })),
      );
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
    this.ui.counter.textContent = uiT("ui.vbide.search.replacedCount", { count });
  }

  private replacementFor(
    match: monaco.editor.FindMatch | undefined,
    prebuiltMatcher?: RegExp | null,
  ): string {
    return computeReplacementForMatch(
      this.editor.getModel(),
      match,
      this.ui.findInput.value,
      this.ui.replaceInput.value,
      this.options(),
      prebuiltMatcher,
    );
  }
}
