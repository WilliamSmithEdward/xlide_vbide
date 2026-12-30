/*
 * Runtime NLS bridge for bundled Monaco Editor built-in UI chrome.
 *
 * `ui/editor/build.mjs` redirects Monaco's `esm/vs/nls.js` imports here so runtime calls to
 * `localize(...)` and `localize2(...)` resolve through XLIDE's active UI language catalog
 * across all 24 languages without reloading the page.
 *
 * Kept DOM-free and dependency-free so `editor.worker.js` can bundle this safely too.
 */

export type MonacoNlsTranslator = (key: string, params?: Record<string, string>) => string;

let activeTranslator: MonacoNlsTranslator | null = null;

/** Installs XLIDE's live `uiT` translator on the main page thread. */
export function setMonacoNlsTranslator(translator: MonacoNlsTranslator | null): void {
  activeTranslator = translator;
}

/**
 * Maps canonical English Monaco UI strings (with `&&` mnemonic markers stripped) to XLIDE
 * `ui.vbide.monaco.*` catalog keys. Positional `{0}`, `{1}`, `{2}` placeholders are converted
 * to named `{a0}`, `{a1}`, `{a2}` parameters so all catalogs share one placeholder validator.
 */
export const MONACO_ENGLISH_TO_KEY: Readonly<Record<string, string>> = {
  // Clipboard, context menu, and Command Palette core
  Cut: "ui.vbide.monaco.cut",
  Copy: "ui.vbide.monaco.copy",
  Paste: "ui.vbide.monaco.paste",
  "Copy As": "ui.vbide.monaco.copyAs",
  Share: "ui.vbide.monaco.share",
  "Copy with Syntax Highlighting": "ui.vbide.monaco.copyWithSyntaxHighlighting",
  "Show Editor Context Menu": "ui.vbide.monaco.showContextMenu",
  "Command Palette": "ui.vbide.monaco.commandPalette",
  "Show And Run Commands": "ui.vbide.monaco.showAndRunCommands",
  "Developer: Inspect Tokens": "ui.vbide.monaco.inspectTokens",
  "Toggle High Contrast Theme": "ui.vbide.monaco.toggleHighContrast",

  // Minimap context menu
  Minimap: "ui.vbide.monaco.minimap",
  "Render Characters": "ui.vbide.monaco.renderCharacters",
  "Vertical size": "ui.vbide.monaco.verticalSize",
  Proportional: "ui.vbide.monaco.proportional",
  Fill: "ui.vbide.monaco.fill",
  Fit: "ui.vbide.monaco.fit",
  Slider: "ui.vbide.monaco.slider",
  "Mouse Over": "ui.vbide.monaco.mouseOver",
  Always: "ui.vbide.monaco.always",
  Side: "ui.vbide.monaco.side",
  Right: "ui.vbide.monaco.right",
  Left: "ui.vbide.monaco.left",

  // Navigation, Go to, and Peek View
  Peek: "ui.vbide.monaco.peek",
  Definitions: "ui.vbide.monaco.definitions",
  Declarations: "ui.vbide.monaco.declarations",
  "Type Definitions": "ui.vbide.monaco.typeDefinitions",
  Implementations: "ui.vbide.monaco.implementations",
  References: "ui.vbide.monaco.references",
  Locations: "ui.vbide.monaco.locations",
  "Go to Definition": "ui.vbide.monaco.goToDefinition",
  "Open Definition to the Side": "ui.vbide.monaco.openDefinitionToSide",
  "Peek Definition": "ui.vbide.monaco.peekDefinition",
  "Go to Declaration": "ui.vbide.monaco.goToDeclaration",
  "Peek Declaration": "ui.vbide.monaco.peekDeclaration",
  "Go to Type Definition": "ui.vbide.monaco.goToTypeDefinition",
  "Peek Type Definition": "ui.vbide.monaco.peekTypeDefinition",
  "Go to Implementations": "ui.vbide.monaco.goToImplementations",
  "Peek Implementations": "ui.vbide.monaco.peekImplementations",
  "Go to References": "ui.vbide.monaco.goToReferences",
  "Peek References": "ui.vbide.monaco.peekReferences",
  "No definition found": "ui.vbide.monaco.noDefinitionFound",
  "No definition found for '{0}'": "ui.vbide.monaco.noDefinitionFoundFor",
  "No declaration found": "ui.vbide.monaco.noDeclarationFound",
  "No declaration found for '{0}'": "ui.vbide.monaco.noDeclarationFoundFor",
  "No references found": "ui.vbide.monaco.noReferencesFound",
  "No references found for '{0}'": "ui.vbide.monaco.noReferencesFoundFor",
  "No results for '{0}'": "ui.vbide.monaco.noResultsFor",
  "No results found": "ui.vbide.monaco.noResultsFound",
  "No results": "ui.vbide.monaco.noResults",
  "no preview available": "ui.vbide.monaco.noPreviewAvailable",
  "{0} references": "ui.vbide.monaco.referencesCountMany",
  "{0} reference": "ui.vbide.monaco.referencesCountOne",
  "Click to show {0} definitions.": "ui.vbide.monaco.clickToShowDefinitions",
  "Found 1 symbol in {0}": "ui.vbide.monaco.foundOneSymbol",
  "Found {0} symbols in {1}": "ui.vbide.monaco.foundSymbolsInOne",
  "Found {0} symbols in {1} files": "ui.vbide.monaco.foundSymbolsInFiles",
  "Go to Line/Column...": "ui.vbide.monaco.goToLineColumn",
  "Go to Symbol...": "ui.vbide.monaco.goToSymbol",
  "Go to Symbol by Category...": "ui.vbide.monaco.goToSymbolByCategory",
  "Go to Bracket": "ui.vbide.monaco.goToBracket",
  "Cursor Undo": "ui.vbide.monaco.cursorUndo",
  "Cursor Redo": "ui.vbide.monaco.cursorRedo",

  // Rename
  "Rename Symbol": "ui.vbide.monaco.renameSymbol",
  "Renaming '{0}' to '{1}'": "ui.vbide.monaco.renamingTo",
  "Rename failed to apply edits": "ui.vbide.monaco.renameFailedApply",
  "Rename failed to compute edits": "ui.vbide.monaco.renameFailedCompute",
  "{0} to Rename, {1} to Preview": "ui.vbide.monaco.renameHint",
  "Rename input. Type new name and press Enter to commit.": "ui.vbide.monaco.renameInputAria",
  "No result.": "ui.vbide.monaco.noResult",
  Cancel: "ui.vbide.monaco.cancel",
  "An unknown error occurred while resolving rename location": "ui.vbide.monaco.renameUnknownError",

  // Quick Fix, Code Actions, and Lightbulb
  "Quick Fix...": "ui.vbide.monaco.quickFixEllipsis",
  "Quick Fix": "ui.vbide.monaco.quickFix",
  "Refactor...": "ui.vbide.monaco.refactorEllipsis",
  "Source Action...": "ui.vbide.monaco.sourceActionEllipsis",
  "More Actions...": "ui.vbide.monaco.moreActions",
  "Auto Fix...": "ui.vbide.monaco.autoFixEllipsis",
  "Fix All": "ui.vbide.monaco.fixAll",
  "No code actions available": "ui.vbide.monaco.noCodeActions",
  "No refactorings available": "ui.vbide.monaco.noRefactorings",
  "No quick fixes available": "ui.vbide.monaco.noQuickFixes",
  "Checking for quick fixes...": "ui.vbide.monaco.checkingQuickFixes",
  "Show Code Actions": "ui.vbide.monaco.showCodeActions",
  "Show Code Actions ({0})": "ui.vbide.monaco.showCodeActionsWithKey",
  "Show Code Actions. Preferred Quick Fix Available ({0})":
    "ui.vbide.monaco.showCodeActionsPreferred",
  Extract: "ui.vbide.monaco.extract",
  Inline: "ui.vbide.monaco.inline",
  Rewrite: "ui.vbide.monaco.rewrite",
  Move: "ui.vbide.monaco.move",
  "Surround With": "ui.vbide.monaco.surroundWith",
  "Source Action": "ui.vbide.monaco.sourceAction",
  "Hide Disabled": "ui.vbide.monaco.hideDisabled",
  "Show Disabled": "ui.vbide.monaco.showDisabled",

  // Format, Comments, Folding, Multi-cursor, and Line Operations
  "Format Document": "ui.vbide.monaco.formatDocument",
  "Format Selection": "ui.vbide.monaco.formatSelection",
  "Toggle Line Comment": "ui.vbide.monaco.toggleLineComment",
  "Add Line Comment": "ui.vbide.monaco.addLineComment",
  "Remove Line Comment": "ui.vbide.monaco.removeLineComment",
  "Toggle Block Comment": "ui.vbide.monaco.toggleBlockComment",
  Fold: "ui.vbide.monaco.fold",
  Unfold: "ui.vbide.monaco.unfold",
  "Toggle Fold": "ui.vbide.monaco.toggleFold",
  "Fold Recursively": "ui.vbide.monaco.foldRecursively",
  "Unfold Recursively": "ui.vbide.monaco.unfoldRecursively",
  "Fold All": "ui.vbide.monaco.foldAll",
  "Unfold All": "ui.vbide.monaco.unfoldAll",
  "Fold All Regions": "ui.vbide.monaco.foldAllRegions",
  "Unfold All Regions": "ui.vbide.monaco.unfoldAllRegions",
  "Fold Level {0}": "ui.vbide.monaco.foldLevel",
  "Change All Occurrences": "ui.vbide.monaco.changeAllOccurrences",
  "Add Cursor Above": "ui.vbide.monaco.addCursorAbove",
  "Add Cursor Below": "ui.vbide.monaco.addCursorBelow",
  "Add Cursors to Line Ends": "ui.vbide.monaco.addCursorsToLineEnds",
  "Add Selection to Next Find Match": "ui.vbide.monaco.addSelectionNextMatch",
  "Add Selection to Previous Find Match": "ui.vbide.monaco.addSelectionPrevMatch",
  "Select All Occurrences of Find Match": "ui.vbide.monaco.selectAllOccurrences",
  "Copy Line Up": "ui.vbide.monaco.copyLineUp",
  "Copy Line Down": "ui.vbide.monaco.copyLineDown",
  "Move Line Up": "ui.vbide.monaco.moveLineUp",
  "Move Line Down": "ui.vbide.monaco.moveLineDown",
  "Duplicate Selection": "ui.vbide.monaco.duplicateSelection",
  "Delete Line": "ui.vbide.monaco.deleteLine",
  "Indent Line": "ui.vbide.monaco.indentLine",
  "Outdent Line": "ui.vbide.monaco.outdentLine",
  "Insert Line Above": "ui.vbide.monaco.insertLineAbove",
  "Insert Line Below": "ui.vbide.monaco.insertLineBelow",
  "Sort Lines Ascending": "ui.vbide.monaco.sortLinesAsc",
  "Sort Lines Descending": "ui.vbide.monaco.sortLinesDesc",
  "Delete Duplicate Lines": "ui.vbide.monaco.deleteDuplicateLines",
  "Trim Trailing Whitespace": "ui.vbide.monaco.trimTrailingWhitespace",
  "Join Lines": "ui.vbide.monaco.joinLines",
  "Transform to Uppercase": "ui.vbide.monaco.transformUppercase",
  "Transform to Lowercase": "ui.vbide.monaco.transformLowercase",
  "Transform to Title Case": "ui.vbide.monaco.transformTitleCase",

  // Find, Suggest, Hover, Parameter Hints, and Goto Error
  "Find / Replace": "ui.vbide.monaco.findReplace",
  Find: "ui.vbide.monaco.find",
  Replace: "ui.vbide.monaco.replace",
  "Replace All": "ui.vbide.monaco.replaceAll",
  "Previous Match": "ui.vbide.monaco.previousMatch",
  "Next Match": "ui.vbide.monaco.nextMatch",
  "Find in Selection": "ui.vbide.monaco.findInSelection",
  Close: "ui.vbide.monaco.close",
  "Toggle Replace": "ui.vbide.monaco.toggleReplace",
  "Find Next": "ui.vbide.monaco.findNext",
  "Find Previous": "ui.vbide.monaco.findPrevious",
  "{0} of {1}": "ui.vbide.monaco.countOfTotal",
  "No suggestions.": "ui.vbide.monaco.noSuggestions",
  "Loading...": "ui.vbide.monaco.loading",
  Suggest: "ui.vbide.monaco.suggest",
  "Trigger Suggest": "ui.vbide.monaco.triggerSuggest",
  "Trigger Parameter Hints": "ui.vbide.monaco.triggerParameterHints",
  "Show More": "ui.vbide.monaco.showMore",
  "Show Less": "ui.vbide.monaco.showLess",
  "View Problem": "ui.vbide.monaco.viewProblem",
  Error: "ui.vbide.monaco.error",
  Warning: "ui.vbide.monaco.warning",
  Info: "ui.vbide.monaco.info",
  Hint: "ui.vbide.monaco.hint",
  "{0} of {1} problems": "ui.vbide.monaco.problemsCountMany",
  "{0} of {1} problem": "ui.vbide.monaco.problemsCountOne",
  "Go to Next Problem (Error, Warning, Info)": "ui.vbide.monaco.goToNextProblem",
  "Go to Previous Problem (Error, Warning, Info)": "ui.vbide.monaco.goToPrevProblem",
  "Next Problem": "ui.vbide.monaco.nextProblem",
  "Previous Problem": "ui.vbide.monaco.previousProblem",

  // Command Palette, Quick Input, and Go to Line
  "recently used": "ui.vbide.monaco.recentlyUsed",
  "similar commands": "ui.vbide.monaco.similarCommands",
  "commonly used": "ui.vbide.monaco.commonlyUsed",
  "other commands": "ui.vbide.monaco.otherCommands",
  "Remove from Recently Used": "ui.vbide.monaco.removeFromRecentlyUsed",
  "Command '{0}' resulted in an error": "ui.vbide.monaco.commandErrored",
  "Type to narrow down results.": "ui.vbide.monaco.typeToNarrow",
  "Press 'Enter' to confirm your input or 'Escape' to cancel": "ui.vbide.monaco.pressEnterOrEscape",
  OK: "ui.vbide.monaco.ok",
  Back: "ui.vbide.monaco.back",
  "Back ({0})": "ui.vbide.monaco.backWithKey",
  "Quick Input": "ui.vbide.monaco.quickInput",
  "{0} Results": "ui.vbide.monaco.resultsCount",
  "{0} Selected": "ui.vbide.monaco.selectedCount",
  "Go to line. Type a line number, optionally followed by colon and column number.":
    "ui.vbide.monaco.goToLineAria",
  "Type a line number to go to (from 1 to {0}).": "ui.vbide.monaco.goToLinePrompt",
  "Press 'Enter' to go to line {0} at column {1}.": "ui.vbide.monaco.goToLineAtCol",
  "Press 'Enter' to go to line {0} or enter colon : to add a column number.":
    "ui.vbide.monaco.goToLineOrColon",
  "Press 'Enter' to go to line {0} or enter a column number (from 1 to {1}).":
    "ui.vbide.monaco.goToLineOrColRange",
  "Go to line {0}, column {1}. Press Enter to navigate.": "ui.vbide.monaco.goToLineColConfirm",
  "No matching editor symbols": "ui.vbide.monaco.noMatchingSymbols",
  "No editor symbols": "ui.vbide.monaco.noEditorSymbols",
  "Made {0} edits in {1} files": "ui.vbide.monaco.madeEditsInFiles",
  " ({0} for history)": "ui.vbide.monaco.forHistoryParen",
  " or {0} for history": "ui.vbide.monaco.orForHistory",
  "Change the space size equivalent of the tab.": "ui.vbide.monaco.changeTabDisplaySizeDesc",
  "Configure Keybinding": "ui.vbide.monaco.configureKeybinding",
  "Convert the spaces indentation to tabs.": "ui.vbide.monaco.convertSpacesToTabsDesc",
  "Convert the tab indentation to spaces.": "ui.vbide.monaco.convertTabsToSpacesDesc",
  Custom: "ui.vbide.monaco.custom",
  "Delete the word at the cursor": "ui.vbide.monaco.deleteWordDesc",
  "Detect the indentation from content.": "ui.vbide.monaco.detectIndentationDesc",
  Developer: "ui.vbide.monaco.developer",
  "Hide '{0}'": "ui.vbide.monaco.hideItem",
  "Quick Tree": "ui.vbide.monaco.quickTree",
  "Reindent the lines of the editor.": "ui.vbide.monaco.reindentLinesDesc",
  "Reindent the selected lines of the editor.": "ui.vbide.monaco.reindentSelectedLinesDesc",
  "Select the text inside and including the brackets or curly braces":
    "ui.vbide.monaco.selectToBracketDesc",
  "Show or focus the editor hover which shows documentation, references, and other content for a symbol at the current cursor position.":
    "ui.vbide.monaco.showHoverDesc",
  "Show the definition preview hover in the editor.": "ui.vbide.monaco.showDefPreviewHoverDesc",
  "Toggle all checkboxes": "ui.vbide.monaco.toggleAllCheckboxes",
  "Use indentation with spaces.": "ui.vbide.monaco.indentUsingSpacesDesc",
  "Use indentation with tabs.": "ui.vbide.monaco.indentUsingTabsDesc",
  editor: "ui.vbide.monaco.editor",
  "Editor content": "ui.vbide.monaco.editorContent",
  Progress: "ui.vbide.monaco.progress",
};

function stripMnemonic(raw: string): string {
  return raw.includes("&&") ? raw.replace(/&&/g, "") : raw;
}

/** True when `message` (ignoring `&&` mnemonics) has a mapped XLIDE Monaco NLS key. */
export function hasMonacoNlsMapping(message: string): boolean {
  if (typeof message !== "string" || message.length === 0) {
    return false;
  }
  const normalized = stripMnemonic(message);
  return Object.prototype.hasOwnProperty.call(MONACO_ENGLISH_TO_KEY, normalized);
}

function formatPositional(message: string, args: readonly unknown[]): string {
  if (args.length === 0) {
    return message;
  }
  return message.replace(/\{(\d+)\}/g, (match, rest: string) => {
    const index = Number.parseInt(rest, 10);
    const arg = args[index];
    if (typeof arg === "string") {
      return arg;
    }
    if (typeof arg === "number" || typeof arg === "boolean" || arg === undefined || arg === null) {
      return String(arg);
    }
    return match;
  });
}

/**
 * Translates a canonical English Monaco message string through XLIDE's active UI catalog when
 * mapped, preserving positional `{0}`/`{1}`/`{2}` substitutions.
 */
export function translateMonacoString(message: string, args: readonly unknown[] = []): string {
  if (!activeTranslator || typeof message !== "string" || message.length === 0) {
    return formatPositional(message, args);
  }
  const normalized = stripMnemonic(message);
  const key = Object.prototype.hasOwnProperty.call(MONACO_ENGLISH_TO_KEY, normalized)
    ? MONACO_ENGLISH_TO_KEY[normalized]
    : undefined;
  if (!key) {
    const tracker = (
      globalThis as { __xlideI18nMisses?: { enabled?: boolean; monaco?: Set<string> } }
    ).__xlideI18nMisses;
    if (tracker?.enabled && tracker.monaco && /[A-Za-z]/.test(normalized)) {
      tracker.monaco.add(normalized);
    }
    return formatPositional(message, args);
  }
  if (args.length === 0) {
    return activeTranslator(key);
  }
  const params: Record<string, string> = {};
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (typeof arg === "string") {
      params[`a${i}`] = arg;
    } else if (
      typeof arg === "number" ||
      typeof arg === "boolean" ||
      arg === undefined ||
      arg === null
    ) {
      params[`a${i}`] = String(arg);
    }
  }
  return activeTranslator(key, params);
}

export function getNLSMessages(): string[] | undefined {
  return (globalThis as { _VSCODE_NLS_MESSAGES?: string[] })._VSCODE_NLS_MESSAGES;
}

export function getNLSLanguage(): string | undefined {
  return (globalThis as { _VSCODE_NLS_LANGUAGE?: string })._VSCODE_NLS_LANGUAGE;
}

function lookupMessage(index: number, fallback: string | null): string {
  const messages = getNLSMessages();
  const message = messages?.[index];
  if (typeof message === "string") {
    return message;
  }
  if (typeof fallback === "string") {
    return fallback;
  }
  return `!!! NLS MISSING: ${index} !!!`;
}

export function localize(data: unknown, message: string | null, ...args: unknown[]): string {
  const base = typeof data === "number" ? lookupMessage(data, message) : (message ?? "");
  return translateMonacoString(base, args);
}

export function localize2(
  data: unknown,
  originalMessage: string,
  ...args: unknown[]
): { value: string; original: string } {
  const base = typeof data === "number" ? lookupMessage(data, originalMessage) : originalMessage;
  const original = formatPositional(originalMessage, args);
  return {
    get value(): string {
      return translateMonacoString(base, args);
    },
    original,
  };
}

export interface ActionWidgetItemLike {
  readonly kind?: string;
  readonly label?: string;
  readonly group?: {
    readonly title?: string;
    readonly [key: string]: unknown;
  };
  readonly [key: string]: unknown;
}

/**
 * Re-translates Monaco Action Widget menu items (Code Action group headers such as "Quick Fix",
 * "Extract", "Inline", "Rewrite", "Move", "Surround With", "Source Action", and "More Actions...")
 * at menu-open time without mutating Monaco's frozen group descriptors (#606).
 */
export function localizeActionWidgetItems<T extends ActionWidgetItemLike>(
  items: readonly T[],
): T[] {
  return items.map((item) => {
    const groupTitle = item.group?.title;
    const translateGroup = typeof groupTitle === "string" && hasMonacoNlsMapping(groupTitle);
    const translateHeaderLabel =
      (item.kind === "header" || item.kind === "separator") &&
      typeof item.label === "string" &&
      hasMonacoNlsMapping(item.label);
    if (!translateGroup && !translateHeaderLabel) {
      return item;
    }
    const next: Record<string, unknown> = { ...item };
    if (translateGroup && item.group) {
      next.group = { ...item.group, title: translateMonacoString(groupTitle) };
    }
    if (translateHeaderLabel && typeof item.label === "string") {
      next.label = translateMonacoString(item.label);
    }
    return next as T;
  });
}
