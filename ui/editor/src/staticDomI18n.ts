// Translates static DOM nodes declared in `ui/editor/index.html` in place without
// replacing event-wired elements. Safe to call at boot and on every `onDidChangeUiLanguage`.

import "./i18nCatalog.js";
import { uiT } from "./i18n.js";

function setText(selector: string, key: string): void {
  const el = document.querySelector<HTMLElement>(selector);
  if (el) {
    el.textContent = uiT(key);
  }
}

function setAttr(selector: string, attr: string, key: string): void {
  const el = document.querySelector<HTMLElement>(selector);
  if (el) {
    el.setAttribute(attr, uiT(key));
  }
}

function setTitleAndAria(selector: string, titleKey: string, ariaKey = titleKey): void {
  const el = document.querySelector<HTMLElement>(selector);
  if (el) {
    el.title = uiT(titleKey);
    el.setAttribute("aria-label", uiT(ariaKey));
  }
}

function setButtonLabelKeepIcon(
  selector: string,
  labelSelector: string | null,
  labelKey: string,
  titleKey?: string,
): void {
  const btn = document.querySelector<HTMLElement>(selector);
  if (!btn) {
    return;
  }
  if (titleKey) {
    btn.title = uiT(titleKey);
  }
  if (labelSelector) {
    const span = btn.querySelector<HTMLElement>(labelSelector);
    if (span) {
      span.textContent = uiT(labelKey);
    }
    return;
  }
  // Button contains `<span class="codicon ..."></span>Text` (skip leading indentation whitespace).
  for (const child of Array.from(btn.childNodes)) {
    if (child.nodeType === Node.TEXT_NODE && (child.textContent ?? "").trim().length > 0) {
      child.textContent = uiT(labelKey);
      return;
    }
  }
}

export function translateStaticShellDom(): void {
  if (typeof document === "undefined") {
    return;
  }

  document.title = uiT("ui.vbide.shell.pageTitle");
  setAttr("#toolbar", "aria-label", "ui.vbide.shell.editorCommandsAria");
  setAttr("#menubar", "aria-label", "ui.vbide.shell.menusAria");
  setAttr("#dock-left-splitter", "aria-label", "ui.vbide.shell.resizeLeftPanes");
  setAttr("#dock-top-splitter", "aria-label", "ui.vbide.shell.resizeTopPanes");
  setAttr("#dock-bottom-splitter", "aria-label", "ui.vbide.shell.resizeBottomPanes");
  setAttr("#dock-right-splitter", "aria-label", "ui.vbide.shell.resizeRightPanes");

  const emptyParagraphs = document.querySelectorAll<HTMLElement>("#empty-view-message > p");
  if (emptyParagraphs[0]) {
    emptyParagraphs[0].textContent = uiT("ui.vbide.shell.emptyTitle");
  }
  if (emptyParagraphs[1]) {
    emptyParagraphs[1].textContent = uiT("ui.vbide.shell.emptyHint");
  }

  setAttr("#sidebar-tree", "aria-label", "ui.vbide.shell.projectExplorerAria");
  setAttr("#properties-object", "aria-label", "ui.vbide.shell.selectedObjectAria");
  setAttr("#properties-filter", "aria-label", "ui.vbide.shell.filterPropertiesAria");
  setAttr("#properties-filter", "placeholder", "ui.vbide.shell.filterPropertiesPlaceholder");
  setAttr("#properties-list", "aria-label", "ui.vbide.shell.propertiesListAria");
  setAttr("#outline-actions", "aria-label", "ui.vbide.shell.outlineControlsAria");
  setAttr("#outline-list", "aria-label", "ui.vbide.shell.moduleOutlineAria");
  setAttr("#problems-filters", "aria-label", "ui.vbide.shell.filterProblemsAria");

  setAttr("#immediate-log", "aria-label", "ui.vbide.shell.immediateOutputAria");
  setAttr("#immediate-buffer", "aria-label", "ui.vbide.shell.immediateBufferAria");
  setTitleAndAria(
    "#immediate-clear",
    "ui.vbide.shell.clearImmediateTitle",
    "ui.vbide.shell.clearImmediateAria",
  );
  setTitleAndAria("#immediate-copy", "ui.vbide.immediate.copyAll");
  setTitleAndAria("#immediate-popout", "ui.vbide.toolbar.cmd.toggleNativeImmediate");
  setTitleAndAria("#immediate-mode-toggle", "ui.vbide.immediate.freeEditToggle");
  setText("#immediate-free-hint", "ui.vbide.immediate.freeEditHint");
  setText("#immediate-native-banner-text", "ui.vbide.immediate.nativeOpenBanner");
  setText("#immediate-native-close", "ui.vbide.immediate.closeNative");

  setAttr("#locals-table", "aria-label", "ui.vbide.shell.localVariablesAria");
  setAttr("#watch-actions", "aria-label", "ui.vbide.shell.watchExpressionsAria");
  setAttr("#watch-table", "aria-label", "ui.vbide.shell.watchExpressionsAria");
  setButtonLabelKeepIcon(
    "#watch-add",
    "span:last-child",
    "ui.vbide.shell.watchAdd",
    "ui.vbide.shell.watchAddTitle",
  );
  setButtonLabelKeepIcon(
    "#watch-edit",
    "span:last-child",
    "ui.vbide.shell.watchEdit",
    "ui.vbide.shell.watchEditTitle",
  );
  setButtonLabelKeepIcon(
    "#watch-delete",
    "span:last-child",
    "ui.vbide.shell.watchDelete",
    "ui.vbide.shell.watchDeleteTitle",
  );
  setButtonLabelKeepIcon(
    "#watch-quick",
    "span:last-child",
    "ui.vbide.shell.watchQuick",
    "ui.vbide.shell.watchQuickTitle",
  );

  setAttr("#tests-actions", "aria-label", "ui.vbide.shell.testRunnerAria");
  setButtonLabelKeepIcon(
    "#tests-run",
    ".tests-label",
    "ui.vbide.shell.runAllTests",
    "ui.vbide.shell.runAllTestsTitle",
  );
  setButtonLabelKeepIcon(
    "#tests-run-failed",
    ".tests-label",
    "ui.vbide.shell.runFailedTests",
    "ui.vbide.shell.runFailedTestsTitle",
  );
  setButtonLabelKeepIcon(
    "#tests-run-displayed",
    ".tests-label",
    "ui.vbide.shell.runDisplayedTests",
    "ui.vbide.shell.runDisplayedTestsTitle",
  );
  setTitleAndAria("#tests-refresh", "ui.vbide.shell.rediscoverTests");
  setAttr("#tests-filters", "aria-label", "ui.vbide.shell.filterTestsOutcomeAria");
  setAttr("#tests-list", "aria-label", "ui.vbide.pane.tests");

  setAttr("#changes-actions", "aria-label", "ui.vbide.shell.changeLogAria");
  setButtonLabelKeepIcon(
    "#changes-snapshot",
    ".changes-label-text",
    "ui.vbide.shell.changesSnapshot",
    "ui.vbide.shell.changesSnapshotTitle",
  );
  setButtonLabelKeepIcon(
    "#changes-accept",
    ".changes-label-text",
    "ui.vbide.shell.changesAccept",
    "ui.vbide.shell.changesAcceptTitle",
  );
  setButtonLabelKeepIcon(
    "#changes-reject",
    ".changes-label-text",
    "ui.vbide.shell.changesReject",
    "ui.vbide.shell.changesRejectTitle",
  );
  const changesSummary = document.getElementById("changes-summary");
  if (changesSummary) {
    changesSummary.title = uiT("ui.vbide.shell.changesSummaryTitle");
  }
  setAttr("#changes-file", "aria-label", "ui.vbide.shell.showChangesFromAria");
  setAttr("#changes-list", "aria-label", "ui.vbide.shell.roundsAria");
  setAttr("#changes-diff", "aria-label", "ui.vbide.shell.whatChangedAria");

  setAttr("#scm-actions", "aria-label", "ui.vbide.pane.scm");
  setTitleAndAria("#scm-refresh", "ui.vbide.shell.scmRefreshTitle");
  setButtonLabelKeepIcon(
    "#scm-commit",
    ".scm-label-text",
    "ui.vbide.shell.scmCommit",
    "ui.vbide.shell.scmCommitTitle",
  );
  setButtonLabelKeepIcon(
    "#scm-export",
    ".scm-label-text",
    "ui.vbide.shell.scmExport",
    "ui.vbide.shell.scmExportTitle",
  );
  setButtonLabelKeepIcon(
    "#scm-import",
    ".scm-label-text",
    "ui.vbide.shell.scmImport",
    "ui.vbide.shell.scmImportTitle",
  );
  setButtonLabelKeepIcon("#scm-fetch", ".scm-label-text", "ui.vbide.shell.scmFetch");
  setButtonLabelKeepIcon(
    "#scm-pull",
    ".scm-label-text",
    "ui.vbide.shell.scmPull",
    "ui.vbide.shell.scmPullTitle",
  );
  setButtonLabelKeepIcon("#scm-push", ".scm-label-text", "ui.vbide.shell.scmPush");
  setButtonLabelKeepIcon(
    "#scm-blame",
    ".scm-label-text",
    "ui.vbide.shell.scmBlame",
    "ui.vbide.shell.scmBlameTitle",
  );
  setAttr("#scm-branch", "aria-label", "ui.vbide.shell.scmBranchAria");
  setAttr("#scm-file", "aria-label", "ui.vbide.shell.scmShowRepoAria");
  setAttr("#scm-list", "aria-label", "ui.vbide.shell.scmListAria");
  setTitleAndAria(
    "#scm-splitter",
    "ui.vbide.shell.scmSplitterTitle",
    "ui.vbide.shell.scmSplitterAria",
  );
  setAttr("#scm-message", "aria-label", "ui.vbide.shell.scmCommitMessageAria");
  setAttr("#scm-message", "placeholder", "ui.vbide.shell.scmCommitMessagePlaceholder");
  setAttr("#scm-diff", "aria-label", "ui.vbide.shell.scmComparisonAria");

  setAttr("#tags-actions", "aria-label", "ui.vbide.pane.tags");
  setAttr("#tags-group", "aria-label", "ui.vbide.shell.tagsGroupAria");
  const tagOptTag = document.querySelector<HTMLOptionElement>('#tags-group option[value="tag"]');
  if (tagOptTag) tagOptTag.textContent = uiT("ui.vbide.shell.tagsByTag");
  const tagOptMod = document.querySelector<HTMLOptionElement>('#tags-group option[value="module"]');
  if (tagOptMod) tagOptMod.textContent = uiT("ui.vbide.shell.tagsByModule");
  const tagOptFlat = document.querySelector<HTMLOptionElement>('#tags-group option[value="flat"]');
  if (tagOptFlat) tagOptFlat.textContent = uiT("ui.vbide.shell.tagsFlatList");
  setAttr("#tags-kind", "aria-label", "ui.vbide.shell.tagsFilterByTagAria");
  setAttr("#tags-search", "aria-label", "ui.vbide.shell.tagsFilterAria");
  setAttr("#tags-search", "placeholder", "ui.vbide.shell.tagsFilterPlaceholder");
  setTitleAndAria("#tags-refresh", "ui.vbide.shell.tagsRefreshTitle");
  setTitleAndAria("#tags-help", "ui.vbide.shell.tagsHelpTitle");
  setAttr("#tags-list", "aria-label", "ui.vbide.pane.tags");

  setAttr("#bookmarks-actions", "aria-label", "ui.vbide.pane.bookmarks");
  setAttr("#bookmarks-clear", "title", "ui.vbide.shell.bookmarksClearAllTitle");
  setText("#bookmarks-clear > span:last-child", "ui.vbide.shell.bookmarksClearAll");
  setAttr("#bookmarks-list", "aria-label", "ui.vbide.pane.bookmarks");
  setAttr("#regions-actions", "aria-label", "ui.vbide.pane.regions");
  setAttr("#regions-fold-all", "title", "ui.vbide.regions.foldAllTitle");
  setText("#regions-fold-all > span:last-child", "ui.vbide.regions.foldAll");
  setAttr("#regions-unfold-all", "title", "ui.vbide.regions.unfoldAllTitle");
  setText("#regions-unfold-all > span:last-child", "ui.vbide.regions.unfoldAll");
  setAttr("#regions-filter", "aria-label", "ui.vbide.regions.filterAria");
  setAttr("#regions-filter", "placeholder", "ui.vbide.regions.filterPlaceholder");
  setAttr("#regions-list", "aria-label", "ui.vbide.pane.regions");
  setAttr("#breakpoints-actions", "aria-label", "ui.vbide.pane.breakpoints");
  setAttr("#breakpoints-toggle-all", "title", "ui.vbide.breakpoints.disableAllTitle");
  setText("#breakpoints-toggle-all > span:last-child", "ui.vbide.breakpoints.disableAll");
  setAttr("#breakpoints-clear", "title", "ui.vbide.margin.clearAllBreakpoints");
  setText("#breakpoints-clear > span:last-child", "ui.vbide.shell.bookmarksClearAll");
  setAttr("#breakpoints-filter", "aria-label", "ui.vbide.breakpoints.filterAria");
  setAttr("#breakpoints-filter", "placeholder", "ui.vbide.breakpoints.filterPlaceholder");
  setAttr("#breakpoints-list", "aria-label", "ui.vbide.pane.breakpoints");
  setAttr("#callstack-actions", "aria-label", "ui.vbide.pane.callstack");
  setAttr("#callstack-mode", "aria-label", "ui.vbide.settings.callStackMode.label");
  setAttr("#callstack-mode", "title", "ui.vbide.settings.callStackMode.description");
  setAttr("#callstack-native", "title", "ui.vbide.callstack.openNativeTitle");
  setText("#callstack-native > span:last-child", "ui.vbide.callstack.openNative");
  setAttr("#callstack-list", "aria-label", "ui.vbide.pane.callstack");
  setAttr("#callhierarchy-actions", "aria-label", "ui.vbide.pane.callhierarchy");
  setAttr("#callhierarchy-incoming", "title", "ui.vbide.callhierarchy.incomingTitle");
  setText("#callhierarchy-incoming > span:last-child", "ui.vbide.callhierarchy.incoming");
  setAttr("#callhierarchy-outgoing", "title", "ui.vbide.callhierarchy.outgoingTitle");
  setText("#callhierarchy-outgoing > span:last-child", "ui.vbide.callhierarchy.outgoing");
  setAttr("#callhierarchy-refresh", "title", "ui.vbide.callhierarchy.refresh");
  setAttr("#callhierarchy-refresh", "aria-label", "ui.vbide.callhierarchy.refresh");
  setAttr("#callhierarchy-depgraph", "title", "ui.vbide.depgraph.showProcInGraph");
  setAttr("#callhierarchy-depgraph", "aria-label", "ui.vbide.depgraph.showProcInGraph");
  setAttr("#callhierarchy-list", "aria-label", "ui.vbide.pane.callhierarchy");
  setAttr("#profiler-actions", "aria-label", "ui.vbide.pane.profiler");
  setAttr("#profiler-run", "title", "ui.vbide.profiler.runTitle");
  setText("#profiler-run > span:last-child", "ui.vbide.profiler.run");
  setAttr("#profiler-stop", "title", "ui.vbide.profiler.stopTitle");
  setText("#profiler-stop > span:last-child", "ui.vbide.profiler.stop");
  setAttr("#profiler-copy", "title", "ui.vbide.profiler.copyTitle");
  setText("#profiler-copy > span:last-child", "ui.vbide.profiler.copy");
  setAttr("#profiler-clear", "title", "ui.vbide.profiler.clearTitle");
  setText("#profiler-clear > span:last-child", "ui.vbide.profiler.clear");
  setText("#profiler-timeout-label", "ui.vbide.profiler.timeoutLabel");
  setAttr("#profiler-timeout", "aria-label", "ui.vbide.profiler.timeoutAria");
  setAttr("#profiler-timeout", "title", "ui.vbide.profiler.timeoutTitle");
  const profOpt10 = document.querySelector<HTMLOptionElement>(
    '#profiler-timeout option[value="10000"]',
  );
  if (profOpt10) profOpt10.textContent = uiT("ui.vbide.profiler.timeout.10s");
  const profOpt30 = document.querySelector<HTMLOptionElement>(
    '#profiler-timeout option[value="30000"]',
  );
  if (profOpt30) profOpt30.textContent = uiT("ui.vbide.profiler.timeout.30s");
  const profOpt60 = document.querySelector<HTMLOptionElement>(
    '#profiler-timeout option[value="60000"]',
  );
  if (profOpt60) profOpt60.textContent = uiT("ui.vbide.profiler.timeout.1m");
  const profOpt300 = document.querySelector<HTMLOptionElement>(
    '#profiler-timeout option[value="300000"]',
  );
  if (profOpt300) profOpt300.textContent = uiT("ui.vbide.profiler.timeout.5m");
  const profOptNone = document.querySelector<HTMLOptionElement>(
    '#profiler-timeout option[value="0"]',
  );
  if (profOptNone) profOptNone.textContent = uiT("ui.vbide.profiler.timeout.none");
  setAttr("#profiler-list", "aria-label", "ui.vbide.pane.profiler");
  setAttr("#status-zoom", "aria-label", "ui.vbide.shell.codeZoomAria");
}
