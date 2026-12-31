import * as monaco from "monaco-editor/editor/editor.api.js";
import { isAltGraphEvent } from "../hotkeys.js";
import { isImeComposing, uiT } from "../i18n.js";
import "../i18nCatalog.js";
import { breakSearchInputLine, setReplaceRowShown, type SearchWidgetElements } from "./dom.js";
import type { SearchInputHistory } from "./history.js";

export interface SearchKeyboardActions {
  close(): void;
  next(): void;
  previous(): void;
  toggleSubScope(target: "selection" | "procedure"): void;
  selectAllMatches(): boolean;
  open(options?: { scope?: string; withReplace?: boolean; autoScope?: boolean }): void;
  recordActiveInputsToHistory(includeReplace: boolean): void;
  isLocalScope(): boolean;
  hasLoadedScopedMatches(): boolean;
  hasScopedMatches(): boolean;
  runScoped(replace: boolean): void;
  replaceCurrent(): void;
}

export function handleSearchWidgetKeyDown(
  event: KeyboardEvent,
  ui: SearchWidgetElements,
  history: SearchInputHistory,
  actions: SearchKeyboardActions,
): void {
  if (isImeComposing(event)) {
    return;
  }
  if (event.key === "Escape") {
    event.preventDefault();
    actions.close();
    return;
  }

  if (event.key === "F3") {
    event.preventDefault();
    if (event.shiftKey) {
      actions.previous();
    } else {
      actions.next();
    }
    return;
  }

  if (event.altKey && !event.ctrlKey && !event.metaKey) {
    const lower = event.key.toLowerCase();
    if (lower === "c") {
      event.preventDefault();
      ui.caseButton.click();
      return;
    }
    if (lower === "w") {
      event.preventDefault();
      ui.wordButton.click();
      return;
    }
    if (lower === "r") {
      event.preventDefault();
      ui.regexButton.click();
      return;
    }
    if (lower === "k") {
      event.preventDefault();
      ui.codeOnlyButton.click();
      return;
    }
    if (lower === "p") {
      event.preventDefault();
      if (ui.replaceRow.hidden) {
        setReplaceRowShown(ui, true);
      }
      ui.preserveCaseButton.click();
      return;
    }
    if (lower === "l") {
      event.preventDefault();
      actions.toggleSubScope("selection");
      return;
    }
    if (lower === "u") {
      event.preventDefault();
      actions.toggleSubScope("procedure");
      return;
    }
    if (event.key === "Enter" && event.target === ui.findInput) {
      event.preventDefault();
      actions.selectAllMatches();
      return;
    }
    if (
      (event.key === "ArrowUp" || event.key === "ArrowDown") &&
      (event.target === ui.findInput || event.target === ui.replaceInput)
    ) {
      const kind = event.target === ui.findInput ? "find" : "replace";
      if (history.cycle(kind, event.target as HTMLTextAreaElement, event.key === "ArrowUp")) {
        event.preventDefault();
        return;
      }
    }
  }

  if (
    event.key === "Enter" &&
    event.ctrlKey &&
    event.altKey &&
    !isAltGraphEvent(event) &&
    !ui.replaceRow.hidden
  ) {
    event.preventDefault();
    ui.replaceAllButton.click();
    return;
  }

  if (
    (event.key === "ArrowDown" ||
      event.key === "ArrowUp" ||
      event.key === "Home" ||
      event.key === "End") &&
    !event.altKey &&
    event.target instanceof HTMLElement &&
    ui.results.contains(event.target)
  ) {
    const rows = [
      ...ui.results.querySelectorAll<HTMLElement>(".search-group, .search-row:not([hidden])"),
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
    event.key === "Delete" &&
    !event.altKey &&
    !event.ctrlKey &&
    !event.metaKey &&
    event.target instanceof HTMLElement &&
    ui.results.contains(event.target)
  ) {
    const dismissSelector = event.target.classList.contains("search-row")
      ? '[data-search-act="dismiss"]'
      : event.target.classList.contains("search-group")
        ? '[data-search-group-act="dismiss"]'
        : null;
    const dismissBtn = dismissSelector
      ? event.target.querySelector<HTMLButtonElement>(dismissSelector)
      : null;
    if (dismissBtn) {
      event.preventDefault();
      dismissBtn.click();
      return;
    }
  }

  if (
    (event.ctrlKey || event.metaKey) &&
    event.key.toLowerCase() === "c" &&
    event.target instanceof HTMLElement &&
    ui.results.contains(event.target)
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
    event.target === ui.findInput &&
    !ui.findInput.value.includes("\n")
  ) {
    const first = ui.results.querySelector<HTMLElement>(".search-group, .search-row:not([hidden])");
    if (first) {
      event.preventDefault();
      first.focus();
      return;
    }
  }

  // Handle Ctrl+F / Ctrl+H / Ctrl+Shift+F / Ctrl+Shift+H while focus is inside the search widget itself.
  if ((event.ctrlKey || event.metaKey) && !event.altKey) {
    const k = event.key.toLowerCase();
    if (k === "f") {
      event.preventDefault();
      event.stopPropagation();
      actions.open(
        event.shiftKey
          ? { scope: "project", withReplace: false }
          : { autoScope: true, withReplace: false },
      );
      return;
    }
    if (k === "h") {
      event.preventDefault();
      event.stopPropagation();
      actions.open(
        event.shiftKey
          ? { scope: "project", withReplace: true }
          : { autoScope: true, withReplace: true },
      );
      return;
    }
  }

  // Ctrl+Enter is a new line in either box, the way VS Code's find box takes one.
  if (
    event.key === "Enter" &&
    event.ctrlKey &&
    (event.target === ui.findInput || event.target === ui.replaceInput)
  ) {
    event.preventDefault();
    breakSearchInputLine(event.target as HTMLTextAreaElement);
    return;
  }

  if (event.key === "Enter" && event.target === ui.findInput) {
    event.preventDefault();
    actions.recordActiveInputsToHistory(false);
    if (actions.isLocalScope() || actions.hasLoadedScopedMatches()) {
      if (event.shiftKey) {
        actions.previous();
      } else {
        actions.next();
      }
    } else {
      actions.runScoped(false);
    }
    return;
  }

  if (event.key === "Enter" && event.target === ui.replaceInput) {
    event.preventDefault();
    actions.recordActiveInputsToHistory(true);
    if (actions.isLocalScope() || actions.hasScopedMatches()) {
      actions.replaceCurrent();
    } else {
      actions.runScoped(false);
    }
  }
}

export interface SearchEditorRegistrationHost {
  isOpen(): boolean;
  open(options?: { scope?: string; withReplace?: boolean; autoScope?: boolean }): void;
  toggleSubScope(target: "selection" | "procedure"): void;
  ensureOpenForCycle(): boolean;
  next(): void;
  previous(): void;
  close(): void;
  onModelContentChanged(editor: monaco.editor.IStandaloneCodeEditor): void;
  onModelChanged(editor: monaco.editor.IStandaloneCodeEditor): void;
  onCursorSelectionChanged(editor: monaco.editor.IStandaloneCodeEditor): void;
  onEditorDisposed(editor: monaco.editor.IStandaloneCodeEditor): void;
}

export function registerSearchEditor(
  editor: monaco.editor.IStandaloneCodeEditor,
  openKeys: Map<monaco.editor.IStandaloneCodeEditor, monaco.editor.IContextKey<boolean>>,
  host: SearchEditorRegistrationHost,
): void {
  const KeyMod = monaco.KeyMod;
  const KeyCode = monaco.KeyCode;

  const openKey = editor.createContextKey<boolean>("xlideSearchOpen", host.isOpen());
  openKeys.set(editor, openKey);

  const disposables: monaco.IDisposable[] = [
    editor.addAction({
      id: "xlide.search.open",
      label: uiT("ui.vbide.search.action.find"),
      keybindings: [KeyMod.CtrlCmd | KeyCode.KeyF],
      run: () => host.open({ autoScope: true, withReplace: false }),
    }),
    editor.addAction({
      id: "xlide.search.replace",
      label: uiT("ui.vbide.search.action.replace"),
      keybindings: [KeyMod.CtrlCmd | KeyCode.KeyH],
      run: () => host.open({ autoScope: true, withReplace: true }),
    }),
    editor.addAction({
      id: "xlide.search.inSelection",
      label: uiT("ui.vbide.search.action.findInSelection"),
      keybindings: [KeyMod.Alt | KeyCode.KeyL],
      run: () => host.toggleSubScope("selection"),
    }),
    editor.addAction({
      id: "xlide.search.inProcedure",
      label: uiT("ui.vbide.search.action.findInProcedure"),
      keybindings: [KeyMod.Alt | KeyCode.KeyU],
      run: () => host.toggleSubScope("procedure"),
    }),
    editor.addAction({
      id: "xlide.search.project",
      label: uiT("ui.vbide.search.action.searchProject"),
      keybindings: [KeyMod.CtrlCmd | KeyMod.Shift | KeyCode.KeyF],
      run: () => host.open({ scope: "project", withReplace: false }),
    }),
    editor.addAction({
      id: "xlide.search.next",
      label: uiT("ui.vbide.search.action.findNext"),
      keybindings: [KeyCode.F3],
      run: () => {
        if (host.ensureOpenForCycle()) {
          host.next();
        }
      },
    }),
    editor.addAction({
      id: "xlide.search.previous",
      label: uiT("ui.vbide.search.action.findPrevious"),
      keybindings: [KeyMod.Shift | KeyCode.F3],
      run: () => {
        if (host.ensureOpenForCycle()) {
          host.previous();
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
      run: () => host.close(),
    }),
    editor.onDidChangeModelContent(() => host.onModelContentChanged(editor)),
    editor.onDidChangeModel(() => host.onModelChanged(editor)),
    editor.onDidChangeCursorSelection(() => host.onCursorSelectionChanged(editor)),
  ];

  const onDispose = editor.onDidDispose(() => {
    openKeys.delete(editor);
    host.onEditorDisposed(editor);
    for (const disposable of disposables) {
      disposable.dispose();
    }
    onDispose.dispose();
  });
}
