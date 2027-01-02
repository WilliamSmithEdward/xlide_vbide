import * as monaco from "monaco-editor/editor/editor.api.js";

// monaco-editor 0.56 ships contributions as opt-in feature registrations; editor.api.js alone
// is a bare widget. Only the ones this surface actually uses are pulled in, which is what
// keeps the bundle from growing to the full editor.main.js size.
import "monaco-editor/features/bracketMatching/register.js";
import "monaco-editor/features/clipboard/register.js";
// The lightbulb and its menu. A code-action provider without this registered answers into a void,
// the same way a completion provider does without suggest.
import "monaco-editor/features/codeAction/register.js";
// CodeLens: this register module does import the controller, which is the whole feature (read
// 2026-11-27), unlike the four below whose names promise more than they import.
import "monaco-editor/features/codelens/register.js";
import "monaco-editor/features/codicon/register.js";
import "monaco-editor/features/comment/register.js";
import "monaco-editor/features/contextmenu/register.js";
import "monaco-editor/features/cursorUndo/register.js";
import "monaco-editor/features/find/register.js";
import "monaco-editor/features/folding/register.js";
import "monaco-editor/features/format/register.js";
import "monaco-editor/features/gotoError/register.js";
import "monaco-editor/features/gotoLine/register.js";
// Ctrl+click on a symbol. The commands the same feature is named for - F12, Shift+F12, the peek
// windows, and their right-click entries - live in a module its register never imports, so they
// come in by their own path. That is the third feature here whose register module covers less
// than its name does; the pattern is worth expecting rather than rediscovering.
import "monaco-editor/features/gotoSymbol/register.js";
import "monaco-editor/editor/contrib/gotoSymbol/browser/goToCommands.js";
// And the window those commands open. goToCommands asks ReferencesController for the peek, and
// the STANDALONE editor registers that controller in a module of its own that nothing else
// imports - so Find All References ran, resolved, and showed nothing. Fourth feature here whose
// pieces arrive separately.
import "monaco-editor/editor/standalone/browser/referenceSearch/standaloneReferenceSearch.js";
import "monaco-editor/features/hover/register.js";
import "monaco-editor/features/indentation/register.js";
import "monaco-editor/features/lineSelection/register.js";
import "monaco-editor/features/linesOperations/register.js";
import "monaco-editor/features/multicursor/register.js";
import "monaco-editor/features/parameterHints/register.js";
import "monaco-editor/features/quickCommand/register.js";
// The rename input box and its F2 binding.
import "monaco-editor/features/rename/register.js";
// What asks a semantic-tokens provider for tokens and paints the answer. The feature's register
// module imports only the VIEWPORT contribution, which serves registerDocumentRangeSemanticTokens
// providers; the whole-document feature is a separate module it never touches, so registering the
// feature alone leaves a document provider registered and never called. Found the same way the
// suggest controller below was: by watching a running editor ask for nothing.
import "monaco-editor/features/semanticTokens/register.js";
import "monaco-editor/editor/contrib/semanticTokens/browser/documentSemanticTokens.js";
import "monaco-editor/features/smartSelect/register.js";
// Suggest is the completion widget itself; snippet expands the placeholders completions insert.
// A completion provider without these registered answers into a void.
//
// The suggest controller is imported by its own path, deliberately. The feature's register
// module imports ONLY the inline-completions adapter and never the controller, so registering
// the feature grows the bundle and changes nothing on screen; this was found by asking a
// running editor for editor.action.triggerSuggest and being told there is no such action.
import "monaco-editor/features/snippet/register.js";
import "monaco-editor/features/suggest/register.js";
import "monaco-editor/editor/contrib/suggest/browser/suggestController.js";
import "monaco-editor/features/tokenization/register.js";
import "monaco-editor/features/wordHighlighter/register.js";
import "monaco-editor/features/wordOperations/register.js";
import "monaco-editor/features/wordPartOperations/register.js";

import "virtual:starfall.css";
import "./monaco-bridge.css";
import { highestProblemBadgeType } from "./badges.js";
import { Blame } from "./blame.js";
import { Bookmarks } from "./bookmarks.js";
import { EditorBridge, demoTransport, webView2Transport } from "./bridge.js";
import { CodeBar } from "./codebar.js";
import {
  DocumentStore,
  POWER_QUERY_FACE,
  docKeyOf,
  isDesignFace,
  isHistoryFace,
  isPowerQueryFace,
  namesTheSameProject,
} from "./documents.js";
import { addZoomActions, installEditorZoom } from "./editorzoom.js";
import {
  CODE_STYLE_SLIDES,
  KNOWN_RULE_CODES,
  RULES_BY_CODE,
  activeSaveRulesOf,
  ensureCodeStyleNamesLoaded,
  formatVbaCodeStyle,
} from "./codestyle/index.js";
import { markNotTyped, registerFormatting, syncModelEolToOutput } from "./format.js";
import {
  clearAllModelOccurrenceHighlights,
  highlightOccurrencesOptions,
  syncHighlightOccurrences,
} from "./highlightOccurrences.js";
import { editorHoverOptions } from "./hoverPopup.js";
import { createWordNavigationController } from "./wordNavigation.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import {
  isPseudolocaleEnabled,
  loadAndApplyUiLanguage,
  onDidChangeUiLanguage,
  setPseudolocaleEnabled,
  uiT,
  uiTPlural,
} from "./i18n.js";
import "./i18nCatalog.js";
import { installMonacoChromeLocalization } from "./monacoChromeI18n.js";
import { hasOpenModal, onAllModalsClosed } from "./modal.js";
import { createStartupWelcomeQueue, type StartupWelcomeStep } from "./welcomequeue.js";
import { Lenses } from "./lenses.js";
import {
  installMarginMenu,
  registerHostActions,
  withdrawBlockCommentActions,
} from "./mainEditorActions.js";
import {
  SUPPRESSION_DIRECTIVE_CODE,
  formatRuleLabelForCode,
  getTurnOffableCodes,
  showReferencesAt,
} from "./mainRefactorings.js";
import { bootObjectBrowserPage } from "./objectbrowser.js";
import { installOverflowTips } from "./overflowtips.js";
import { registerPowerQueryLanguage } from "./powerquery/mLanguage.js";
import { PqCodeBar } from "./powerquery/pqbar.js";
import { readLocalCache, writeLocalCache } from "./preferences.js";
import { SearchWidget } from "./searchwidget.js";
import {
  currentSettings,
  editorFontFamilyCss,
  editorFontPixels,
  onSettingsApplied,
  toolPaneFontPixels,
  type EditorSettings,
} from "./settings.js";
import { Shell } from "./shell.js";
import { translateStaticShellDom } from "./staticDomI18n.js";
import { defineThemes, preferredTheme, watchPreferredTheme } from "./theme.js";
import { installTypingAutomation, type TypingAutomationHandle } from "./typing.js";
import { installUpdateHandlers } from "./updatedialog.js";
import { VBA_LANGUAGE_ID, registerVba } from "./vba.js";
import { VimModeController } from "./vimmode.js";
import { Workspace } from "./workspace.js";
import {
  installContextMenuBackstop,
  installGlobalHotkeys,
  installMonacoKeybindingRules,
} from "./main/inputAndHotkeys.js";
import { createCodeStyleProblemsController } from "./main/codeStyleProblems.js";
import { createModalsAndDialogs, installErrorForwarding } from "./main/modalsAndDialogs.js";
import { createPowerQueryMenus } from "./main/powerQueryMenus.js";
import { createPowerQueryRuntime } from "./main/powerQueryRuntime.js";
import {
  createOutlineController,
  installTreeDragHandlers,
  wireDevSurface,
  wireToolPanes,
  type OutlineController,
  type PanesBundle,
} from "./main/shellWiring.js";
import { registerVbaCodeActions } from "./main/vbaCodeActions.js";
import { registerVbaLanguageProviders } from "./main/vbaLanguageProviders.js";
import { createViewsAndChanges } from "./main/viewsAndChanges.js";

// Stamped by the build; reported to the host so the log names the running bundle.
declare const __XLIDE_BUILD__: string;

// Read out of Directory.Build.props at build time, so the surface and the add-in cannot disagree
// about which release this is.
declare const __XLIDE_VERSION__: string;

// The worker is a sibling of index.html in dist, addressed relative to the document base so a
// virtual host mapping, a static server and a subdirectory deployment all resolve the same.
globalThis.MonacoEnvironment = {
  getWorker: () => new Worker(new URL("./editor.worker.js", document.baseURI), { type: "module" }),
};

// Taken at the top of the module body, which esbuild places after every import has been evaluated.
// So this is the cost of fetching, parsing and running the whole bundle, and it is the number that
// decides whether the surface is worth putting over a pane at all.
const scriptMs = performance.now();

function boot(): void {
  translateStaticShellDom();
  const editorArea = document.getElementById("editor-area");
  const emptyView = document.getElementById("empty-view");
  if (!editorArea || !emptyView) {
    throw new Error("missing #editor-area or #empty-view");
  }

  // The wordmark's version, filled in here rather than baked into the skeleton, so the number
  // lives in exactly one place in the bundle.
  const brandVersion = document.getElementById("brand-version");
  if (brandVersion) {
    brandVersion.textContent = __XLIDE_VERSION__;
  }

  /* eslint-disable prefer-const */
  let bridge: EditorBridge | undefined;
  let searchWidget: SearchWidget;
  let workspace: Workspace;
  let shell: Shell | undefined;
  let panes: PanesBundle | undefined;
  let outline: OutlineController | undefined;
  /* eslint-enable prefer-const */

  installErrorForwarding(() => bridge);

  registerVba();
  registerPowerQueryLanguage();
  withdrawBlockCommentActions();
  installMonacoChromeLocalization();
  defineThemes();
  const idleWindow = window as Window & {
    requestIdleCallback?: (cb: () => void, opts?: { timeout: number }) => number;
  };
  if (typeof idleWindow.requestIdleCallback === "function") {
    idleWindow.requestIdleCallback(() => void ensureCodeStyleNamesLoaded(), { timeout: 1500 });
  } else {
    window.setTimeout(() => void ensureCodeStyleNamesLoaded(), 1500);
  }

  // The formatter reads the developer's choices at each run, so a change in the settings
  // dialog is the very next Format Module's behaviour.
  registerFormatting(() => {
    const settings = currentSettings();
    return {
      indentSize: settings.formatIndentSize,
      /*
       * ALWAYS ON, and no longer a setting.
       *
       * Two paths canonicalise keywords before the formatter is ever asked and neither consults a
       * setting: the HOST respells them as it takes a module, and the page runs its own recase per
       * touched line. Typing `public sub go()` with the switch OFF still produced `Public Sub go()`
       * (2026-08-09). So the switch promised something it could not deliver, on a row in a dialog
       * that was already too tall.
       *
       * The respell stays because it still covers a real window: paste, then Format Module inside
       * the 200ms before the recase timer fires.
       */
      canonicalKeywords: true,
    };
  });

  // What every group's editor is created with. The companion editor's minimap, its settings
  // included: blocks rather than characters, the slider always visible (the developer's
  // request: it is the indicator, not a control to be discovered). The find widget floats
  // over the text instead of reserving a band above it (2026-08-04).
  const editorOptions: monaco.editor.IStandaloneEditorConstructionOptions = {
    value: "",
    language: VBA_LANGUAGE_ID,
    theme: preferredTheme(),
    automaticLayout: true,
    glyphMargin: true,
    lineNumbersMinChars: 4,
    // On unless the developer hid it (#283), the one switch for every group; kept below.
    minimap: {
      enabled: currentSettings().minimap,
      renderCharacters: false,
      showMarkSectionHeaders: false,
      showRegionSectionHeaders: false,
      showSlider: "always",
    },
    scrollBeyondLastLine: false,
    // Room above the first line and below the last. Line one sat hard against the tab strip, so
    // the top of a module read as clipped rather than as the start of something (the developer,
    // 2026-08-07). Below matters too: the last line otherwise sits on the status bar, which
    // scrollBeyondLastLine: false is what leaves it doing.
    padding: {
      top: 8,
      bottom: 8,
    },
    find: {
      addExtraSpaceOnTop: false,
    },
    renderLineHighlight: "line",
    renderWhitespace: "selection",
    fontFamily: editorFontFamilyCss(currentSettings()),
    fontSize: editorFontPixels(currentSettings()),
    // The width is the DEVELOPER'S choice, not a constant; the character is not a choice at all.
    //
    // Spaces, always: VBA's code store will not hold a tab, and expands any it is handed, so a
    // module indented with tabs read back as spaces and the page disagreed with the project for
    // as long as it stayed open. The "indent with tabs" setting was removed the day that was
    // measured (2026-08-07).
    //
    // `useTabStops` is what makes that bearable, and is load-bearing rather than incidental:
    // Backspace in a line's leading whitespace takes back a whole indent level rather than one
    // space, so spaces behave like tabs where a developer actually feels the difference.
    // detectIndentation stays off, or monaco would guess from the file and overrule the width.
    tabSize: currentSettings().codeStyle.indentWidth || currentSettings().formatIndentSize,
    insertSpaces: true,
    useTabStops: true,
    detectIndentation: false,
    autoIndent: "full",
    // A BLANK LINE KEEPS THE INDENT IT WAS GIVEN, which is what the editor underneath does.
    //
    // On by default, this removes indentation the editor inserted as soon as the caret leaves
    // the line without typing anything - so pressing Enter twice left the first of the two
    // lines at column 1, and arrowing back up landed there instead of at the indent the code
    // around it sits on (the owner, 2026-08-21). The native VBE keeps that whitespace and so
    // does the module it writes, so trimming it was this editor disagreeing with the thing it
    // covers.
    trimAutoWhitespace: false,
    wordWrap: readLocalCache("xlide.wordWrap") === "on" ? "on" : "off",
    smoothScrolling: false,
    fixedOverflowWidgets: true,
    // Semantic providers (analyzer engine + snippets) own VBA and Power Query completions; keep
    // Monaco's plain-text word scraper off so empty slots (comments, invalid dots, or manual
    // Ctrl+Space on `& _`) never fall back to raw comment/string words (#650).
    wordBasedSuggestions: "off",
    // Snappier hover popup (Monaco defaults to 300ms); mouse hover honors `editor.hoverPopup` (#675).
    hover: editorHoverOptions(currentSettings().hoverPopup, "design"),
    // Asked for outright. The default defers to the theme, and a standalone theme has no way to
    // say yes: the flag is hardcoded off on every one of them, so a provider would be registered,
    // asked nothing, and paint nothing.
    "semanticHighlighting.enabled": true,
    // The developer's switch (Settings). The lenses' own provider answers nothing when it is off,
    // and this takes the feature's line of space away with them.
    codeLens: currentSettings().codeLens,
    ...highlightOccurrencesOptions(currentSettings().highlightOccurrences),
    guides: {
      indentation: currentSettings().indentGuideStyle !== "off",
      highlightActiveIndentation: currentSettings().indentGuideStyle !== "off",
    },
  };

  const transport = webView2Transport();
  const documents = new DocumentStore();
  const bookmarks = new Bookmarks();

  // Indentation follows the setting for the WHOLE session, not only for editors made after the
  // change. A developer who switches to spaces mid-session and finds the open module still
  // inserting tabs has been given a switch that half works.
  const applyCodeFontCssVars = (fontCss: string): void => {
    document.documentElement.style.setProperty("--vscode-editor-font-family", fontCss);
    document.documentElement.style.setProperty("--xl-code-font", fontCss);
  };
  const applyIndentGuideStyle = (style: EditorSettings["indentGuideStyle"]): void => {
    document.documentElement.dataset.indentGuides = style;
  };
  const applyExplorerBadgeVisibility = (hide: boolean): void => {
    document.documentElement.dataset.explorerHideProblemBadges = hide ? "true" : "false";
  };
  const applyTabBadgeVisibility = (hide: boolean): void => {
    document.documentElement.dataset.editorHideTabProblemBadges = hide ? "true" : "false";
  };
  const applyHiddenPaneBadges = (hidden: readonly string[]): void => {
    if (hidden.length > 0) {
      document.documentElement.dataset.hiddenPaneBadges = hidden.join(" ");
    } else {
      delete document.documentElement.dataset.hiddenPaneBadges;
    }
    shell?.syncHiddenPaneBadges();
  };
  let appliedFontCss = editorFontFamilyCss(currentSettings());
  applyCodeFontCssVars(appliedFontCss);
  applyIndentGuideStyle(currentSettings().indentGuideStyle);
  const wordNavigation = createWordNavigationController(
    {
      CtrlCmd: monaco.KeyMod.CtrlCmd,
      Shift: monaco.KeyMod.Shift,
      RightArrow: monaco.KeyCode.RightArrow,
      LeftArrow: monaco.KeyCode.LeftArrow,
    },
    (rules) => monaco.editor.addKeybindingRules(rules),
  );
  wordNavigation.apply(currentSettings().wordNavigation);
  applyExplorerBadgeVisibility(currentSettings().explorerHideProblemBadges);
  applyTabBadgeVisibility(currentSettings().editorHideTabProblemBadges);
  applyHiddenPaneBadges(currentSettings().hiddenPaneBadges);

  // Bridge, workspace, and shell reference each other, so they are built in dependency
  // order and stitched by assignment: the bridge first (it only needs the transport), the
  // workspace next (its editor factory wires each new editor into everything), the search
  // widget on the workspace's active editor, and the shell last - its toolbar keeps only
  // the commands that resolve as actions at build time, so every per-editor action must be
  // registered before it looks. Nothing host-driven runs before bridge.start().
  const activeBridge = new EditorBridge(transport ?? demoTransport(), documents);
  bridge = activeBridge;

  // The lenses: Run test and Debug test above a test, a count of uses above every procedure.
  // Built here, ahead of the panes and providers, because three of them tell it when to look
  // again: the runner's list, the analysis, and the developer's switch.
  const lenses = new Lenses({
    enabled: () => currentSettings().codeLens,
    idOf: (model) => documents.idOf(model),
    procedures: (model) => activeBridge.proceduresIn(model),
    tests: () => activeBridge.tests(),
    countReferences: (model, offset) => activeBridge.requestReferenceCount(model, offset),
    runTest: (id, file) => activeBridge.testsAction("runOne", id, file),
    debugTest: (id, file) => activeBridge.testsAction("debug", id, file),
    showReferences: (model, position) =>
      void showReferencesAt(activeBridge, model, position, documents.idOf(model), {
        includeDeclaration: false,
        excludeReturnAssignments: true,
      }),
  });

  // The blame layer asks the source control brain through the same channel the pane does, and
  // paints only documents the store owns - a history tab's model is nobody's document.
  const blame = new Blame(
    (args) => activeBridge.requestScm(args),
    (model) => documents.idOf(model),
  );

  // Vim mode (#173), on the group editors and only on them: the Immediate line, a designer's
  // markup and a past version's tab keep the plain keys. The developer's switch, read as the
  // host's settings arrive and on every change after.
  const typingOf = new WeakMap<monaco.editor.IStandaloneCodeEditor, TypingAutomationHandle>();
  const pqContextRefreshers = new Set<() => void>();

  const pqRuntime = createPowerQueryRuntime({
    bridge: activeBridge,
    documents,
    pqContextRefreshers,
    getWorkspace: () => workspace,
    getShell: () => shell,
    refreshOutlineNow: (force) => outline?.refreshNow(force),
    scheduleOutlineRefresh: () => outline?.scheduleRefresh(),
  });

  const pqMenus = createPowerQueryMenus({
    documents,
    pqRuntime,
    pqContextRefreshers,
    getWorkspace: () => workspace,
    getShell: () => shell,
  });

  const views = createViewsAndChanges({
    bridge: activeBridge,
    editorOptions,
    getWorkspace: () => workspace,
    getShell: () => shell,
    hasAnyDirtyPqDrafts: () => pqRuntime.store.hasAnyDirtyDrafts(),
  });

  const modals = createModalsAndDialogs({
    bridge: activeBridge,
    getWorkspace: () => workspace,
    getShell: () => shell,
    pqRuntime,
    saveDirtyDesigners: views.saveDirtyDesigners,
  });

  const applyHoverPopup = (mode: EditorSettings["hoverPopup"], debugMode: string): void => {
    const hover = editorHoverOptions(mode, debugMode);
    editorOptions.hover = hover;
    for (const editor of workspace.editors()) {
      editor.updateOptions({ hover });
    }
    views.updateHistoryEditorOptions({ hover });
    shell?.immediateInput.editor.updateOptions({ hover });
  };

  onSettingsApplied((next) => {
    // The shared options too: an editor made after the change is built from them.
    const nextFontCss = editorFontFamilyCss(next);
    const fontChanged = nextFontCss !== appliedFontCss;
    appliedFontCss = nextFontCss;
    applyCodeFontCssVars(nextFontCss);
    applyIndentGuideStyle(next.indentGuideStyle);
    wordNavigation.apply(next.wordNavigation);
    applyExplorerBadgeVisibility(next.explorerHideProblemBadges);
    applyTabBadgeVisibility(next.editorHideTabProblemBadges);
    applyHiddenPaneBadges(next.hiddenPaneBadges);

    const guidesOption = {
      indentation: next.indentGuideStyle !== "off",
      highlightActiveIndentation: next.indentGuideStyle !== "off",
    };

    const highlightOptions = highlightOccurrencesOptions(next.highlightOccurrences);
    const hoverOption = editorHoverOptions(next.hoverPopup, shell?.getDebugMode() ?? "design");
    const effectiveTabSize = next.codeStyle.indentWidth || next.formatIndentSize;
    editorOptions.tabSize = effectiveTabSize;
    editorOptions.fontFamily = nextFontCss;
    editorOptions.fontSize = editorFontPixels(next);
    editorOptions.guides = guidesOption;
    editorOptions.hover = hoverOption;
    editorOptions.occurrencesHighlight = highlightOptions.occurrencesHighlight;
    editorOptions.selectionHighlight = highlightOptions.selectionHighlight;
    // The minimap the same way (#283): hidden in one group is hidden in every group, and in each
    // one split off afterwards, because they are all built from these options.
    editorOptions.minimap = { ...editorOptions.minimap, enabled: next.minimap };
    for (const editor of workspace.editors()) {
      editor.updateOptions({
        tabSize: effectiveTabSize,
        fontFamily: nextFontCss,
        fontSize: editorFontPixels(next),
        minimap: { enabled: next.minimap },
        guides: guidesOption,
        hover: hoverOption,
        ...highlightOptions,
      });
      syncHighlightOccurrences(editor, next.highlightOccurrences);
    }
    views.updateHistoryEditorOptions({
      fontFamily: nextFontCss,
      fontSize: editorFontPixels(next),
      minimap: { enabled: next.minimap },
      guides: guidesOption,
      hover: hoverOption,
      ...highlightOptions,
    });
    shell?.immediateInput.editor.updateOptions({ hover: hoverOption });
    if (!next.highlightOccurrences) {
      clearAllModelOccurrenceHighlights(monaco.editor.getModels());
    }
    if (fontChanged) {
      monaco.editor.remeasureFonts();
    }
  });

  onSettingsApplied((next) => {
    editorOptions.codeLens = next.codeLens;
    for (const editor of workspace.editors()) {
      editor.updateOptions({ codeLens: next.codeLens });
    }
    lenses.switched();
  });

  const vimMode = new VimModeController(document.getElementById("status-vim") as HTMLElement, {
    save: () => {
      activeBridge.runCommand({ id: "save", target: "host" });
    },
    closeTab: (save) => workspace.closeActive(save ? "save" : undefined),
    undo: (editor) => activeBridge.undoOnSurface(editor),
    automated: (editor) =>
      activeBridge.isApplyingHostEdit ||
      pqRuntime.isSuppressingCodeEcho() ||
      typingOf.get(editor)?.isApplying() === true,
    activeEditor: () => workspace.activeEditor(),
  });
  onSettingsApplied((next) => vimMode.setEnabled(next.vimMode));

  let lastToolbarTraySignature = "";
  onSettingsApplied((next) => {
    const sig = JSON.stringify([next.toolbarPinnedCommands, next.editorKeybindings]);
    if (sig !== lastToolbarTraySignature) {
      lastToolbarTraySignature = sig;
      shell?.rebuildToolbar(true);
    }
  });

  /** Everything a new group's editor gets, the moment the workspace creates it. */
  const wireEditor = (editor: monaco.editor.IStandaloneCodeEditor): void => {
    activeBridge.attachEditor(editor);
    searchWidget.registerOn(editor);
    typingOf.set(editor, installTypingAutomation(editor, activeBridge));
    bookmarks.attach(editor);
    blame.attach(editor);
    registerHostActions(
      editor,
      activeBridge,
      pqMenus.editorActionHandlers(modals.openLanguagePicker, modals.openCodeStyle),
    );
    addZoomActions(editor);
    // The setting, flipped from the editor. Posted like the dialog's switch: every group follows
    // when the host's echo lands, and the settings file keeps it for the next session.
    const minimapAction = editor.addAction({
      id: "xlide.toggleMinimap",
      label: uiT("ui.vbide.action.toggleMinimap"),
      run: () => activeBridge.changeSetting("minimap", !currentSettings().minimap),
    });
    const wordWrapAction = editor.addAction({
      id: "xlide.toggleWordWrap",
      label: uiT("ui.vbide.hotkeys.cmd.toggleWordWrap"),
      keybindings: [monaco.KeyMod.Alt | monaco.KeyCode.KeyZ],
      run: () => {
        const next = editorOptions.wordWrap === "on" ? "off" : "on";
        editorOptions.wordWrap = next;
        writeLocalCache("xlide.wordWrap", next);
        workspace.forEachEditor((ed) => ed.updateOptions({ wordWrap: next }));
      },
    });
    const quickOpenAction = editor.addAction({
      id: "xlide.quickOpen",
      label: uiT("ui.vbide.action.goToModuleOrPq"),
      run: () => modals.openQuickOpen(),
    });
    const copyLineRefAction = editor.addAction({
      id: "xlide.copyLineReference",
      label: uiT("ui.vbide.margin.copyLineReference"),
      run: (ed) => {
        const model = ed.getModel();
        const pos = ed.getPosition();
        if (!model || !pos) {
          return;
        }
        const id = documents.idOf(model);
        if (!id) {
          return;
        }
        const multi = (shell?.allProjects().length ?? 0) > 1;
        const suffix = isPowerQueryFace(id) ? " [PQ]" : "";
        const ref =
          multi && id.project
            ? `${id.project}!${id.module}${suffix}:${pos.lineNumber}`
            : `${id.module}${suffix}:${pos.lineNumber}`;
        void navigator.clipboard?.writeText(ref).catch(() => {});
      },
    });
    const hiddenAreasSub = editor.onDidChangeHiddenAreas(() => {
      panes?.regionsPane.schedule(40);
    });
    editor.onDidDispose(() => {
      hiddenAreasSub.dispose();
      minimapAction.dispose();
      wordWrapAction.dispose();
      quickOpenAction.dispose();
      copyLineRefAction.dispose();
    });
    installMarginMenu(
      editor,
      activeBridge,
      documents,
      () => (shell?.allProjects().length ?? 0) > 1,
    );
    vimMode.attach(editor);
  };

  installEditorZoom({
    status: document.getElementById("status-zoom") as HTMLElement,
    editorArea,
    post: (zoom) => activeBridge.changeSetting("editorZoom", zoom),
    focusBack: () => workspace.activeEditor().focus(),
  });

  searchWidget = new SearchWidget(() => workspace.activeEditor(), {
    search: (query, matchCase, wholeWord, regex, codeOnly, scope) =>
      activeBridge.requestSearch(query, matchCase, wholeWord, regex, codeOnly, scope),
    replaceAll: (
      query,
      matchCase,
      wholeWord,
      regex,
      codeOnly,
      preserveCase,
      scope,
      replacement,
      targets,
      excludeTargets,
    ) =>
      activeBridge.requestReplaceAll(
        query,
        matchCase,
        wholeWord,
        regex,
        codeOnly,
        preserveCase,
        scope,
        replacement,
        targets,
        excludeTargets,
      ),
    replaceMatch: (
      query,
      matchCase,
      wholeWord,
      regex,
      codeOnly,
      preserveCase,
      scope,
      replacement,
      target,
    ) =>
      activeBridge.requestReplaceMatch(
        query,
        matchCase,
        wholeWord,
        regex,
        codeOnly,
        preserveCase,
        scope,
        replacement,
        target,
      ),
    navigate: (module, line, column, selectLine, project, endColumn) => {
      activeBridge.navigate(module, line, column, selectLine, project, endColumn);
    },
    activeModuleName: () => workspace.activeDocument()?.module ?? "",
    activeDocument: () => workspace.activeDocument(),
  });
  activeBridge.searchWidget = searchWidget;

  workspace = new Workspace(editorArea, emptyView, documents, {
    createEditor: (groupBody) => {
      const editor = monaco.editor.create(groupBody, editorOptions);
      wireEditor(editor);
      return editor;
    },
    activate: (id, fallback) =>
      activeBridge.activateModule(id.module, id.project ?? undefined, id.face, fallback),
    hideTabProblemBadges: () => activeBridge.changeSetting("editorHideTabProblemBadges", true),
    showTabProblemBadges: () => activeBridge.changeSetting("editorHideTabProblemBadges", false),
    // The native code window's Object and Procedure lists over each editor (#101).
    codeBar: (editor) =>
      new CodeBar(editor, {
        objects: (id, text) =>
          activeBridge.requestCodeObjects(id.module, id.project ?? undefined, text),
        eventHandler: (id, object, event) =>
          activeBridge.goToEventHandler(id.module, id.project ?? null, object, event),
      }),
    pqBar: (editor) =>
      new PqCodeBar(editor, pqRuntime.store, {
        applyQuery: (project, queryName) =>
          pqRuntime.applyTabDraft(project, queryName, false).then(() => undefined),
        discardQuery: (project, queryName) => pqRuntime.discardDraft(project, queryName),
        refreshQuery: (project, queryName) => pqRuntime.refreshWithNotice(project, queryName),
        openModal: (project, queryName, tab) =>
          pqRuntime.modal.open({ project, queryName, inspectorTab: tab }),
        onStatus: (text) => shell?.notify(text),
        previewQuery: pqRuntime.previewQuery,
      }),
    ensurePowerQueryModel: pqRuntime.ensureModel,
    powerQueryProblemCount: (id) => {
      if (!id.project) return 0;
      return pqRuntime.store.getDiagnostics(id.project, id.module).length;
    },
    powerQueryProblemBadge: (id) => {
      if (!id.project) return null;
      const diags = pqRuntime.store.getDiagnostics(id.project, id.module);
      if (diags.length === 0) return { count: 0, badgeType: "info" };
      return { count: diags.length, badgeType: highestProblemBadgeType(diags) };
    },
    isFaceDirty: (id) => {
      if (isPowerQueryFace(id) && id.project) {
        return pqRuntime.store.isDirty(id.project, id.module);
      }
      if (isDesignFace(id)) {
        return (
          views.designerViews.get(docKeyOf(id.module, id.project, id.face))?.isDirty() ?? false
        );
      }
      return false;
    },
    canReopenTab: (id) => {
      if (isPowerQueryFace(id)) {
        return pqRuntime.store.findQuery(id.project, id.module) !== undefined;
      }
      const projects = shell?.allProjects() ?? [];
      if (projects.length === 0) return true;
      return projects.some(
        (p) =>
          (!id.project || namesTheSameProject(p.name, id.project)) &&
          (p.locked === true ||
            p.components.some((c) => c.name.toLowerCase() === id.module.toLowerCase())),
      );
    },
    /*
     * A DESIGNER TAB'S UNAPPLIED EDITS GET THE SAME QUESTION a module's unsaved text gets.
     *
     * Closing one used to be unconditional, and the host's own comment said the page asked its
     * own question - which it did not (found in the 2026-08-16 hunt). So a developer who moved
     * three controls and pressed Ctrl+W lost the three moves with nothing said. The question is
     * the page's because the state is: unapplied markup lives in the view, and nothing host-side
     * can know to hold the close.
     *
     * Save means what Ctrl+S means on this tab - apply the document to the form, then save the
     * project - which is `applyNow`, the same path the key takes. The close follows the apply
     * rather than racing it.
     */
    close: (id, action) => {
      const view = isDesignFace(id)
        ? views.designerViews.get(docKeyOf(id.module, id.project, id.face))
        : undefined;
      if (view && view.isDirty()) {
        if (action === "save") {
          void view.saveNow().then((outcome) => {
            if (outcome === null || outcome.ok) {
              activeBridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
            }
          });
          return;
        }
        if (!action) {
          shell?.confirmClose(
            id.module,
            id.project ?? null,
            async (chosen) => {
              if (chosen === "save") {
                const outcome = await view.saveNow();
                if (outcome !== null && !outcome.ok) {
                  return;
                }
              }

              activeBridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
            },
            id.face,
          );
          return;
        }
      }

      if (pqRuntime.handleTabClose(id, action)) {
        return;
      }

      closeCodeModule(id.module, id.project ?? undefined, action, id.face);
    },
    activeChanged: (id, editor) => {
      // The search widget floats over the active group and searches its editor.
      searchWidget.attachTo(editor.getContainerDomNode());
      searchWidget.onActiveEditorChanged();
      searchWidget.setCovered(
        id !== null && id !== undefined && (isDesignFace(id) || isHistoryFace(id)),
      );
      const isPq = Boolean(id && isPowerQueryFace(id));
      shell?.setActiveModule(id?.module ?? null, id?.project ?? null, id?.face ?? null);
      if (isPq && id) {
        pqRuntime.applyPendingJumpIfActive(id, editor);
      }
      // The procedure readout follows the editor that now has the caret, and so does the host.
      activeBridge.announceCaret(true);
    },
    layoutChanged: () => views.layoutAllViews(),
    designerBody: (id) => (isDesignFace(id) ? views.designerViewFor(id).root : null),
    designerShown: views.showViewBody,
    designerRetain: views.retainViews,
    designerCommand: views.runDesignerCommand,
    historyBody: (id) => (isHistoryFace(id) ? views.historyViewFor(id).root : null),
  });
  activeBridge.workspace = workspace;

  const createMs = performance.now();

  const codeActions = registerVbaCodeActions({
    bridge: activeBridge,
    getWorkspace: () => workspace,
    getShell: () => shell,
    pqRuntime,
  });

  const dragHandlers = installTreeDragHandlers({
    bridge: activeBridge,
    workspace,
    getShell: () => shell,
    pqRuntime,
  });

  let quickFixAtSeq = 0;
  let quickFixAtTimer: number | undefined;

  const codeStyleTitleKeyByCode = new Map<string, string>(
    CODE_STYLE_SLIDES.map((s) => [s.ruleCode, s.titleKey]),
  );
  const codeStyleProblems = createCodeStyleProblemsController({
    documents,
    getBridge: () => activeBridge,
    getWorkspace: () => workspace,
    getShell: () => shell,
  });

  shell = new Shell(document.body, {
    activateModule: (name, project) => activeBridge.activateModule(name, project),
    // The layout is a setting: the same one-field post the dialog makes, echoed back.
    changeView: (view) => activeBridge.changeSetting("explorerView", view),
    changeSort: (sort) => activeBridge.changeSetting("explorerSort", sort),
    hideExplorerProblemBadges: () => activeBridge.changeSetting("explorerHideProblemBadges", true),
    showExplorerProblemBadges: () => activeBridge.changeSetting("explorerHideProblemBadges", false),
    togglePaneBadgeHidden: (pane) => {
      const current = currentSettings().hiddenPaneBadges;
      const next = current.includes(pane)
        ? current.filter((entry) => entry !== pane)
        : [...current, pane];
      activeBridge.changeSetting("hiddenPaneBadges", next);
    },
    toggleImmediateFreeEdit: (enabled) =>
      activeBridge.changeSetting("immediateFreeEditMode", enabled),
    openDesigner: (name, project) => activeBridge.activateModule(name, project, "design"),
    navigate: (module, line, column, selectLine, project, face) => {
      if (face === POWER_QUERY_FACE) {
        const pqMatch = pqRuntime.store.findQuery(
          project ?? workspace.activeDocument()?.project,
          module,
        );
        if (pqMatch) {
          pqRuntime.openCodeTab(pqMatch.workbook.display, pqMatch.query.name, line, column);
          return;
        }
        return;
      }
      activeBridge.navigate(module, line, column, selectLine, project);
    },
    // The drop ends in the same state the row's own click ends in - the module's activate, or
    // the procedure's navigate with its line - with only the PLACEMENT added: the workspace
    // remembers the group and index the drop chose and the arriving tab lands there.
    openReferenceMap: (project) => modals.openReferenceMap(project),
    dragProjectFromTree: dragHandlers.dragProjectFromTree,
    dragFromTree: dragHandlers.dragFromTree,
    layoutChanged: () => views.layoutAllViews(),
    suppressFinding: (module, project, line, code) =>
      activeBridge.suppressFinding(module, project, line, code),
    quickFixesFor: codeActions.problemQuickFixes,
    quickFixAt: (module, project, line, column, face) => {
      const seq = ++quickFixAtSeq;
      if (quickFixAtTimer !== undefined) {
        window.clearTimeout(quickFixAtTimer);
        quickFixAtTimer = undefined;
      }
      // Go there, and once the editor is showing that line, open its own quick-fix menu.
      let resolveWanted: () => monaco.editor.ITextModel | null;
      if (face === POWER_QUERY_FACE) {
        const pqMatch = pqRuntime.store.findQuery(
          project ?? workspace.activeDocument()?.project,
          module,
        );
        if (!pqMatch) return;
        const canonProj = pqMatch.workbook.display;
        const queryName = pqMatch.query.name;
        pqRuntime.openCodeTab(canonProj, queryName, line, column);
        resolveWanted = () => documents.get(queryName, canonProj, POWER_QUERY_FACE);
      } else {
        activeBridge.navigate(module, line, column, false, project ?? undefined);
        resolveWanted = () =>
          activeBridge.modelForLocation({ module, project, line, column, length: 0 });
      }
      const until = Date.now() + 3000;
      const tick = (): void => {
        quickFixAtTimer = undefined;
        if (seq !== quickFixAtSeq) return;
        const editor = workspace.activeEditor();
        const model = editor.getModel();
        const wanted = resolveWanted();
        if (model && wanted && model === wanted && editor.getPosition()?.lineNumber === line) {
          if (!editor.hasTextFocus()) {
            editor.focus();
          }
          editor.trigger("xlide", "editor.action.quickFix", null);
          return;
        }
        if (Date.now() < until) {
          quickFixAtTimer = window.setTimeout(tick, 50);
        }
      };
      quickFixAtTimer = window.setTimeout(tick, 50);
    },
    turnOffRule: (code) => activeBridge.setRuleSeverity(code, "off"),
    canTurnOffRule: (code) => getTurnOffableCodes()?.has(code) ?? false,
    canSuppressRule: (code) => code !== SUPPRESSION_DIRECTIVE_CODE,
    formatRuleLabel: (code) => {
      if (KNOWN_RULE_CODES.has(code)) {
        const key = codeStyleTitleKeyByCode.get(code);
        const title = key ? uiT(key) : "";
        return title ? `${title} (${code})` : code;
      }
      return formatRuleLabelForCode(code);
    },
    openAnalysisRules: modals.openAnalysisRules,
    isCodeStyleRule: (code) => KNOWN_RULE_CODES.has(code),
    canFixCodeStyleRule: (code) => RULES_BY_CODE.get(code)?.fixable === true,
    fixCodeStyleRule: (module, project, code) =>
      codeStyleProblems.fixRuleInModule(module, project, code),
    suppressCodeStyleFinding: (module, project, line, code) =>
      codeStyleProblems.suppressFindingInline(module, project, line, code),
    hideCodeStyleRuleFromProblems: (code) => codeStyleProblems.hideRuleFromProblems(code),
    openCodeStyle: (focusRuleCode) =>
      modals.openCodeStyle(focusRuleCode ? { focusRuleCode } : undefined),
    command: modals.runShellCommand,
    commandAvailable: modals.isShellCommandAvailable,
    pinnedCommandsChanged: (next) => activeBridge.changeSetting("toolbarPinnedCommands", next),
    evaluate: (text) => activeBridge.evaluate(text),
    toggleLocal: (index, expression, depth, context) =>
      activeBridge.hostAction("toggleLocal", [String(index), expression, String(depth), context]),
    toggleWatch: (index, expression, depth, context, rootOrdinal) =>
      activeBridge.hostAction("toggleWatch", [
        String(index),
        expression,
        String(depth),
        context ?? null,
        rootOrdinal !== undefined ? String(rootOrdinal) : null,
      ]),
    editWatch: (index, expression, context) =>
      activeBridge.hostAction("editWatchRow", [String(index), expression, context]),
    deleteWatch: (index, expression, context) =>
      activeBridge.hostAction("deleteWatchRow", [String(index), expression, context]),
    setLocalValue: (expression, value) => activeBridge.setLocalValue(expression, value),
    reviewBreakEdit: () => activeBridge.reviewBreakEdit(),
    panelChanged: (name, open) => activeBridge.panelChanged(name, open),
    menuRequest: (path) => activeBridge.requestMenu(path),
    menuExecute: (path) => activeBridge.executeMenu(path),
    menuClosed: () => workspace.activeEditor().focus(),
    /*
     * A ROW ON A FORM'S OWN TAB EDITS THE DOCUMENT; everything else still writes the component.
     *
     * The designer tab is a transaction - drag, resize, delete and the rest all edit the text and
     * wait for Ctrl+S - and the panel was the one surface writing past it, straight to the form
     * over COM. That left its edits off the undo stack entirely and left the form holding values
     * the document had given back, which is both of the owner's reports on 2026-08-17 ("ctrl+z is
     * not undoing it", "ctrl+z updates the markdown editor, but not the designer"). See task #68.
     *
     * DESIGNATED DEVIATION, and docs/userform-designer.md says so: the native Properties window
     * changes the form the moment you leave the row, and this does not while a designer tab is
     * open. It changes the document, and Ctrl+S is the apply - the same bargain every other
     * gesture on the tab already makes.
     *
     * A module's (Name), a worksheet, a form with no designer tab open: no document exists to
     * write, so those go where they always went. So does anything the document cannot spell.
     */
    editProperty: (component, name, value) => {
      const active = workspace.activeDocument();
      const view =
        active && isDesignFace(active)
          ? views.designerViews.get(docKeyOf(active.module, active.project, active.face))
          : undefined;
      if (view && view.spells(component, name) && view.writeProperty(component, name, value)) {
        return;
      }

      activeBridge.editProperty(component, name, value);
    },
    pickPicture: (component, name) => activeBridge.pickPicture(component, name),
    selectComponent: (name, project) => activeBridge.selectComponent(name, project),
    renameModule: (name, project, newName) => {
      void activeBridge.requestModuleRename(name, project, newName).then((answer) => {
        const mentions = uiTPlural(
          "ui.vbide.refactor.mentionCountOne",
          "ui.vbide.refactor.mentionCountMany",
          answer.replaced,
        );
        const modules = uiTPlural(
          "ui.vbide.changes.moduleCountOne",
          "ui.vbide.changes.moduleCountMany",
          answer.modules.length,
        );
        activeBridge.shell?.notify(
          answer.refused
            ? localizeHostMessage(answer.refused, uiT)
            : uiT("ui.vbide.refactor.renamedModuleNotice", {
                oldName: name,
                newName,
                mentions,
                modules,
              }),
        );
      });
    },
    closeModule: (name, project, action) => closeCodeModule(name, project, action),
    insertComponent: (kind, project) => activeBridge.insertComponent(kind, project),
    removeComponent: (name, project, exportFirst) =>
      activeBridge.removeComponent(name, project, exportFirst),
    exportComponent: (name, project) => activeBridge.exportComponent(name, project),
    requestOutline: (module, project) => activeBridge.requestOutline(module, project),
    trace: (text) => activeBridge.trace(text),
    testsShown: () => {
      if (panes) {
        panes.testsPane.shown();
      } else {
        activeBridge.testsAction("show");
      }
    },
    changesShown: () => panes?.changesPane.shown(),
    scmShown: () => panes?.scmPane.shown(),
    tagsShown: () => panes?.tagsPane.shown(),
    regionsShown: () => panes?.regionsPane.render(),
    outlineShown: () => outline?.refreshNow(true),
    focusEditor: () => workspace.activeEditor().focus(),
    goToLine: () => {
      const ed = workspace.activeEditor();
      ed.focus();
      ed.trigger("statusBar", "editor.action.gotoLine", null);
    },
  });
  activeBridge.shell = shell;
  shell.onDebugModeChange((mode) => {
    applyHoverPopup(currentSettings().hoverPopup, mode);
  });
  applyHoverPopup(currentSettings().hoverPopup, shell.getDebugMode());

  outline = createOutlineController({
    bridge: activeBridge,
    documents,
    getWorkspace: () => workspace,
    getShell: () => shell,
    pqRuntime,
  });

  panes = wireToolPanes({
    bridge: activeBridge,
    workspace,
    shell,
    bookmarks,
    blame,
    lenses,
    views,
    pqRuntime,
    outline,
    searchWidget,
    codeStyleProblems,
  });

  pqRuntime.wireBridgeAndFocusHandlers();
  pqMenus.registerExplorerMenus(shell);

  activeBridge.onDocumentTextChanged = (module, project) => {
    outline?.handleDocumentTextChanged(module, project);
    shell?.refreshExplorerOutline(module, project);
    panes?.regionsPane.schedule();
    codeStyleProblems.handleDocumentTextChanged(module, project);
  };
  activeBridge.onDocumentClosed = (id, model) => {
    codeStyleProblems.handleDocumentClosed(id, model);
  };
  activeBridge.onDocumentsCleared = () => {
    codeStyleProblems.handleClearAll();
  };
  codeStyleProblems.scheduleAll(0);

  let formatBeforeSaveInFlight: Promise<void> | null = null;

  onSettingsApplied((next) => {
    if (activeSaveRulesOf(next.codeStyle).size > 0) {
      void ensureCodeStyleNamesLoaded();
    }
  });

  const applyFormatVbaModelForSave = (moduleName: string, project: string | null): void => {
    const cs = currentSettings().codeStyle;
    const saveRules = activeSaveRulesOf(cs);
    // Resolve strictly by requested module/project (never fall back to a different active tab).
    const model = documents.get(moduleName, project) ?? documents.get(moduleName, null);
    if (
      saveRules.size === 0 ||
      !model ||
      model.isDisposed() ||
      model.getLanguageId() !== VBA_LANGUAGE_ID
    ) {
      return;
    }
    const text = model.getValue();
    const result = formatVbaCodeStyle(text, cs, {
      forceSpaces: true,
      onlyRules: saveRules,
      collectViolations: false,
    });
    if (result.safetyRefused) {
      shell?.notify(
        uiT("ui.vbide.codestyle.safetyRefusedNotice", { reason: result.safetyRefused }),
      );
      return;
    }
    if (!result.changed) {
      return;
    }
    const activeEd = workspace.activeEditor();
    const isActiveModel = activeEd.getModel() === model;
    const beforeSelections = isActiveModel ? (activeEd.getSelections() ?? []) : [];
    const outLines = result.output.split(/\r?\n/);
    const clampedSelections = beforeSelections.map((sel) => {
      const sLine = Math.min(Math.max(1, sel.selectionStartLineNumber), outLines.length);
      const eLine = Math.min(Math.max(1, sel.positionLineNumber), outLines.length);
      const sCol = Math.min(
        Math.max(1, sel.selectionStartColumn),
        (outLines[sLine - 1]?.length ?? 0) + 1,
      );
      const eCol = Math.min(
        Math.max(1, sel.positionColumn),
        (outLines[eLine - 1]?.length ?? 0) + 1,
      );
      return new monaco.Selection(sLine, sCol, eLine, eCol);
    });
    syncModelEolToOutput(model, result.output);
    if (model.getValue() !== result.output) {
      markNotTyped(model);
      model.pushEditOperations(
        beforeSelections,
        [{ range: model.getFullModelRange(), text: result.output }],
        () => clampedSelections,
      );
    }
  };

  /**
   * Formats a VBA code module synchronously ahead of Confirm-Close "Save" or Vim `:wq` when
   * `formatOnSave` is enabled (outside Break Mode, so closing never escalates into a Reset prompt).
   * Running synchronously preserves strict WebView2 FIFO ordering for sibling tabs queued by
   * Close All (#670, #673).
   */
  const closeCodeModule = (
    name: string,
    project?: string,
    action?: string,
    face?: string,
  ): void => {
    const cs = currentSettings().codeStyle;
    if (
      action === "save" &&
      !face &&
      activeSaveRulesOf(cs).size > 0 &&
      !activeBridge.isInBreakMode()
    ) {
      applyFormatVbaModelForSave(name, project ?? null);
    }
    activeBridge.closeModule(name, project, action, face);
  };

  activeBridge.formatBeforeSaveRequested = (moduleName, project) => {
    // Coalesce rapid double Ctrl+S presses so overlapping format-on-save tasks never race on
    // pushEditOperations or emit redundant saveOnly commands.
    if (formatBeforeSaveInFlight) {
      return;
    }
    const run = (async () => {
      try {
        await ensureCodeStyleNamesLoaded();
        applyFormatVbaModelForSave(moduleName, project);
      } finally {
        formatBeforeSaveInFlight = null;
        activeBridge.runCommand({ id: "saveOnly", target: "host" });
      }
    })();
    formatBeforeSaveInFlight = run;
    void run;
  };

  installContextMenuBackstop((message) => shell?.notify(message));
  installGlobalHotkeys({
    bridge: activeBridge,
    workspace,
    getShell: () => shell,
    openSettings: modals.openSettings,
    openCodeStyle: modals.openCodeStyle,
    openHotkeys: modals.openHotkeys,
    toggleQuickReference: modals.toggleQuickReference,
    openThemes: modals.openThemes,
    openReferenceMap: modals.openReferenceMap,
    openLanguagePicker: modals.openLanguagePicker,
    openAnalysisRules: modals.openAnalysisRules,
    openQuickOpen: modals.openQuickOpen,
  });

  // Reachable from a devtools console, which is how the page half of a host defect gets isolated
  // from the transport half.
  (globalThis as { xlideBridge?: EditorBridge }).xlideBridge = activeBridge;

  // Back from Excel: a sheet tab renamed there shows in the explorer now (#98). Once per return.
  window.addEventListener("focus", () => activeBridge.surfaceFocused());

  // Tools > Options routes here from the host: the native Options dialog is superseded, and
  // the product's settings are where the choices that matter live.
  activeBridge.openSettings = () => modals.openSettings();

  // The update dialog's one way out: its buttons post to the host through here.
  installUpdateHandlers({
    act: (action) => activeBridge.update(action),
    openExternal: (url) => activeBridge.openExternal(url),
  });

  const providers = registerVbaLanguageProviders({
    bridge: activeBridge,
    lenses,
    scheduleOutlineRefresh: () => outline?.scheduleRefresh(),
    refreshExplorerOutline: () => shell?.refreshExplorerOutline(undefined, undefined, true),
  });

  wireDevSurface({
    workspace,
    shell,
    bridge: activeBridge,
    codeActions,
    views,
    searchWidget,
    bookmarks,
    panes,
    pqRuntime,
    blame,
    lenses,
    vimMode,
    providers,
    openLanguagePicker: modals.openLanguagePicker,
    openCodeStyle: modals.openCodeStyle,
    openCodeStyleWelcome: modals.openCodeStyleWelcome,
  });

  installMonacoKeybindingRules();

  // The theme follows the Theme setting, and under "system" Windows' app mode as it changes
  // (#114). Applied once now, from the settings the page holds before the host's arrive.
  let settingsArrived = false;
  let welcomeChecked = false;
  const applyToolPaneFontSize = (settings: EditorSettings): void => {
    document.documentElement.style.setProperty(
      "--tool-pane-font-size",
      `${toolPaneFontPixels(settings)}px`,
    );
  };
  applyToolPaneFontSize(currentSettings());
  activeBridge.applyTheme(currentSettings().theme, { report: false });
  onSettingsApplied((next) => {
    settingsArrived = true;
    applyToolPaneFontSize(next);
    activeBridge.applyTheme(next.theme);
    const langReady = loadAndApplyUiLanguage(next.language || "en");
    if (!welcomeChecked) {
      welcomeChecked = true;
      if (!next.suppressLanguageWelcome) {
        const steps: StartupWelcomeStep[] = [];
        if (!next.languageWelcomeDismissed) {
          steps.push({
            id: "language",
            open: (ctx) => {
              modals.openLanguagePicker(true, {
                step: ctx.step,
                closed: (appliedLanguage) => {
                  ctx.done({
                    waitBeforeNext: appliedLanguage
                      ? loadAndApplyUiLanguage(appliedLanguage)
                      : null,
                  });
                },
              });
            },
          });
        }
        if (!next.codeStyleWelcomeDismissed) {
          steps.push({
            id: "codeStyle",
            open: (ctx) => {
              modals.openCodeStyleWelcome(true, {
                step: ctx.step,
                closed: () => ctx.done(),
              });
            },
          });
        }
        if (steps.length > 0) {
          createStartupWelcomeQueue(steps, {
            waitBeforeFirst: langReady,
            hasBlockingModal: hasOpenModal,
            waitForModalsClosed: onAllModalsClosed,
            onComplete: () => workspace.activeEditor().focus(),
          }).start();
        }
      }
    }
  });
  onDidChangeUiLanguage(() => {
    shell?.refreshLocalization();
    workspace.refreshLocalization();
    lenses.switched();
    pqRuntime.reanalyzeOnLanguageChange();
  });
  watchPreferredTheme(() =>
    activeBridge.applyTheme(currentSettings().theme, { report: settingsArrived }),
  );

  if (!transport) {
    console.log("[xlide demo] window.chrome.webview absent, running the loopback demo");
  }

  // The bundle's own resource entry splits the two costs that scriptMs lumps together:
  // everything before responseEnd is fetching, everything after is compiling and running.
  // A transfer size of zero is the browser's cache answering - the number that says whether
  // a second boot is allowed to be cheaper than the first.
  const bundleEntry = performance
    .getEntriesByType("resource")
    .find((entry) => entry.name.endsWith("/editor.js")) as PerformanceResourceTiming | undefined;
  const navigationEntry = performance.getEntriesByType("navigation")[0] as
    PerformanceNavigationTiming | undefined;

  activeBridge.start({
    scriptMs: Math.round(scriptMs),
    createMs: Math.round(createMs - scriptMs),
    totalMs: Math.round(performance.now()),
    build: __XLIDE_BUILD__,
    ...(bundleEntry
      ? {
          fetchMs: Math.round(bundleEntry.responseEnd),
          transferBytes: Math.round(bundleEntry.transferSize),
          requestStartMs: Math.round(bundleEntry.requestStart),
        }
      : {}),
    ...(navigationEntry ? { htmlMs: Math.round(navigationEntry.responseEnd) } : {}),
  });

  const previousOnEngineReady = activeBridge.onEngineReady;
  activeBridge.onEngineReady = () => {
    previousOnEngineReady?.();
    void codeActions.offRules();
  };

  // After ready, so the reply cannot arrive before the host considers the page up. The bar needs
  // its top-level items before anything is clicked: they carry the Alt accelerators.
  shell.requestMenus();
  void codeActions.offRules();
}

// One bundle, two documents: the editor surface, and the Object Browser palette the host
// opens in its own floating window. The palette wants none of the editor's machinery -
// no Monaco boot, no shell, no bridge - so it takes its own door before any of that starts.
//
// Both documents get the one thing every surface owes: whatever ends in an ellipsis says the
// rest on hover (#193). A listener on the document, so it needs nothing either boot builds.
installOverflowTips();

// Opt-in i18n completeness audit hook for headless Edge and live Excel harnesses (zero cost when unused).
{
  type I18nMissBucket = { enabled: boolean; monaco: Set<string>; host: Set<string> };
  const hostGlobal = globalThis as {
    __xlideI18nMisses?: I18nMissBucket;
    xlideI18nDebug?: {
      setPseudolocale(enabled: boolean): void;
      isPseudolocale(): boolean;
      enableMissTracking(enabled: boolean): void;
      getMisses(): { monaco: string[]; host: string[] };
      clearMisses(): void;
    };
  };
  const bucket = (): I18nMissBucket => {
    if (!hostGlobal.__xlideI18nMisses) {
      hostGlobal.__xlideI18nMisses = {
        enabled: false,
        monaco: new Set<string>(),
        host: new Set<string>(),
      };
    }
    return hostGlobal.__xlideI18nMisses;
  };
  hostGlobal.xlideI18nDebug = {
    setPseudolocale: (enabled) => setPseudolocaleEnabled(enabled),
    isPseudolocale: () => isPseudolocaleEnabled(),
    enableMissTracking: (enabled) => {
      bucket().enabled = enabled;
    },
    getMisses: () => {
      const b = hostGlobal.__xlideI18nMisses;
      return {
        monaco: b ? [...b.monaco].sort() : [],
        host: b ? [...b.host].sort() : [],
      };
    },
    clearMisses: () => {
      const b = hostGlobal.__xlideI18nMisses;
      if (b) {
        b.monaco.clear();
        b.host.clear();
      }
    },
  };
}

const entry =
  new URLSearchParams(window.location.search).get("view") === "objbrowser"
    ? bootObjectBrowserPage
    : boot;

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", entry, { once: true });
} else {
  entry();
}
