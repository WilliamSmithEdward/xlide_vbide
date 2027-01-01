import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const settings = await importTsModule("src/settings.ts");

assert.equal(settings.normalizeEditorFontFamily(""), "");
assert.equal(settings.normalizeEditorFontFamily("  BIZ UDGothic  "), "BIZ UDGothic");
assert.equal(
  settings.normalizeEditorFontFamily('Consolas"; color: red; /*'),
  "Consolas color: red /*",
);
assert.equal(settings.normalizeEditorFontFamily("A".repeat(200)).length, 128);
assert.equal(settings.normalizeEditorFontFamily(42), "");
console.log("ok   normalizeEditorFontFamily trims, clamps, and strips CSS delimiters");

assert.equal(
  settings.editorFontFamilyCss({ editorFontFamily: "" }),
  settings.DEFAULT_EDITOR_FONT_FAMILY,
);
assert.equal(
  settings.editorFontFamilyCss({ editorFontFamily: "BIZ UDGothic" }),
  `"BIZ UDGothic", ${settings.DEFAULT_EDITOR_FONT_FAMILY}`,
);
assert.equal(
  settings.editorFontFamilyCss({ editorFontFamily: "ＭＳ ゴシック" }),
  `"ＭＳ ゴシック", ${settings.DEFAULT_EDITOR_FONT_FAMILY}`,
);
console.log("ok   editorFontFamilyCss quotes custom fonts ahead of the default fallback stack");

let observed = null;
const stop = settings.onSettingsApplied((next) => {
  observed = next;
});
settings.applySettings({
  editorFontFamily: "JetBrains Mono",
  installedMonospaceFonts: ["BIZ UDGothic", "Consolas", "Consolas", "  ", "JetBrains Mono"],
});
stop();
assert.equal(observed.editorFontFamily, "JetBrains Mono");
assert.deepEqual(observed.installedMonospaceFonts, ["BIZ UDGothic", "Consolas", "JetBrains Mono"]);
console.log(
  "ok   applySettings normalizes editorFontFamily and deduplicates installedMonospaceFonts",
);

assert.deepEqual(settings.normalizePinnedCommands(["  save ", "compile", "save", "", "bad id"]), [
  "save",
  "compile",
]);
assert.deepEqual(
  settings.normalizeKeybindings({
    "  compile ": "Ctrl+Shift+B\n",
    save: "",
    "bad key": "Ctrl+X",
  }),
  { compile: "Ctrl+Shift+B", save: "" },
);
console.log(
  "ok   normalizePinnedCommands and normalizeKeybindings preserve order and sanitize inputs",
);

settings.applySettings({ indentGuideStyle: "dashed" });
assert.equal(settings.currentSettings().indentGuideStyle, "dashed");
settings.applySettings({ indentGuideStyle: "dotted" });
assert.equal(settings.currentSettings().indentGuideStyle, "dotted");
settings.applySettings({ indentGuideStyle: "off" });
assert.equal(settings.currentSettings().indentGuideStyle, "off");
settings.applySettings({ indentGuideStyle: "unknown" });
assert.equal(settings.currentSettings().indentGuideStyle, "solid");
console.log("ok   applySettings normalizes indentGuideStyle across solid/dashed/dotted/off");

assert.equal(settings.DEFAULT_SETTINGS.wordNavigation, "wordStart");
settings.applySettings({ wordNavigation: "wordEnd" });
assert.equal(settings.currentSettings().wordNavigation, "wordEnd");
settings.applySettings({ wordNavigation: "WORDEND" });
assert.equal(settings.currentSettings().wordNavigation, "wordEnd");
settings.applySettings({ wordNavigation: "vscode" });
assert.equal(settings.currentSettings().wordNavigation, "wordEnd");
settings.applySettings({ wordNavigation: "vbe" });
assert.equal(settings.currentSettings().wordNavigation, "wordStart");
settings.applySettings({ wordNavigation: "windows" });
assert.equal(settings.currentSettings().wordNavigation, "wordStart");
settings.applySettings({ wordNavigation: "unknown" });
assert.equal(settings.currentSettings().wordNavigation, "wordStart");
console.log("ok   applySettings normalizes wordNavigation across wordStart/wordEnd (#634)");

assert.equal(settings.DEFAULT_SETTINGS.hoverPopup, "always");
settings.applySettings({ hoverPopup: "breakOnly" });
assert.equal(settings.currentSettings().hoverPopup, "breakOnly");
settings.applySettings({ minimap: false });
assert.equal(settings.currentSettings().hoverPopup, "breakOnly");
settings.applySettings({ hoverPopup: "BREAKONLY" });
assert.equal(settings.currentSettings().hoverPopup, "breakOnly");
settings.applySettings({ hoverPopup: "vbe" });
assert.equal(settings.currentSettings().hoverPopup, "breakOnly");
settings.applySettings({ hoverPopup: "never" });
assert.equal(settings.currentSettings().hoverPopup, "never");
settings.applySettings({ hoverPopup: "off" });
assert.equal(settings.currentSettings().hoverPopup, "never");
settings.applySettings({ hoverPopup: "ctrl+i" });
assert.equal(settings.currentSettings().hoverPopup, "never");
settings.applySettings({ hoverPopup: "unknown" });
assert.equal(settings.currentSettings().hoverPopup, "always");
console.log(
  "ok   applySettings normalizes and preserves hoverPopup across always/breakOnly/never (#675)",
);

settings.applySettings({
  explorerHideProblemBadges: true,
  editorHideTabProblemBadges: true,
  explorerPinPersonalToBottom: true,
});
assert.equal(settings.currentSettings().explorerHideProblemBadges, true);
assert.equal(settings.currentSettings().editorHideTabProblemBadges, true);
assert.equal(settings.currentSettings().explorerPinPersonalToBottom, true);
settings.applySettings({
  explorerHideProblemBadges: false,
  editorHideTabProblemBadges: false,
  explorerPinPersonalToBottom: false,
});
assert.equal(settings.currentSettings().explorerHideProblemBadges, false);
assert.equal(settings.currentSettings().editorHideTabProblemBadges, false);
assert.equal(settings.currentSettings().explorerPinPersonalToBottom, false);
console.log(
  "ok   applySettings toggles explorerHideProblemBadges, editorHideTabProblemBadges, and explorerPinPersonalToBottom (#470)",
);

settings.applySettings({
  hiddenPaneBadges: [" Regions ", "bookmarks", "REGIONS", "", "bad pane!", "callstack"],
});
assert.deepEqual(settings.currentSettings().hiddenPaneBadges, [
  "bookmarks",
  "callstack",
  "regions",
]);
settings.applySettings({ hiddenPaneBadges: [] });
assert.deepEqual(settings.currentSettings().hiddenPaneBadges, []);
console.log("ok   applySettings normalizes hiddenPaneBadges");

settings.applySettings({ uiFontSize: 12, toolPaneFontSize: 0 });
assert.equal(settings.currentSettings().toolPaneFontSize, 0);
assert.equal(settings.effectiveToolPaneFontSize(settings.currentSettings()), 12);
assert.equal(settings.toolPaneFontPixels(settings.currentSettings()), 12);

settings.applySettings({ uiFontSize: 16, toolPaneFontSize: 0 });
assert.equal(settings.effectiveToolPaneFontSize(settings.currentSettings()), 16);
assert.equal(settings.toolPaneFontPixels(settings.currentSettings()), 12);

settings.applySettings({ uiFontSize: 12, toolPaneFontSize: 18 });
assert.equal(settings.currentSettings().toolPaneFontSize, 18);
assert.equal(settings.effectiveToolPaneFontSize(settings.currentSettings()), 18);
assert.equal(settings.toolPaneFontPixels(settings.currentSettings()), 18);

settings.applySettings({ uiFontSize: 16, toolPaneFontSize: 12 });
assert.equal(settings.toolPaneFontPixels(settings.currentSettings()), 9);

settings.applySettings({ toolPaneFontSize: 4 });
assert.equal(settings.currentSettings().toolPaneFontSize, 9);
settings.applySettings({ toolPaneFontSize: 99 });
assert.equal(settings.currentSettings().toolPaneFontSize, 24);
settings.applySettings({ toolPaneFontSize: -2 });
assert.equal(settings.currentSettings().toolPaneFontSize, 0);
console.log(
  "ok   applySettings normalizes toolPaneFontSize and toolPaneFontPixels adjusts for interfaceScale (#506)",
);
settings.applySettings({ explorerPersonalWorkbookMode: "hidden" });
assert.equal(settings.currentSettings().explorerPersonalWorkbookMode, "hidden");
assert.equal(settings.currentSettings().explorerPinPersonalToBottom, false);
settings.applySettings({ explorerPersonalWorkbookMode: "noChange" });
assert.equal(settings.currentSettings().explorerPersonalWorkbookMode, "noChange");
assert.equal(settings.currentSettings().explorerPinPersonalToBottom, false);
settings.applySettings({ explorerPersonalWorkbookMode: "pinToBottom" });
assert.equal(settings.currentSettings().explorerPersonalWorkbookMode, "pinToBottom");
assert.equal(settings.currentSettings().explorerPinPersonalToBottom, true);
console.log(
  "ok   applySettings normalizes explorerPersonalWorkbookMode (noChange/pinToBottom/hidden) and keeps legacy pin flag synced (#514)",
);

assert.equal(settings.DEFAULT_SETTINGS.declareVariablePosition, "top");
settings.applySettings({ declareVariablePosition: "aboveUsage" });
assert.equal(settings.currentSettings().declareVariablePosition, "aboveUsage");
settings.applySettings({ declareVariablePosition: "ABOVEUSAGE" });
assert.equal(settings.currentSettings().declareVariablePosition, "aboveUsage");
settings.applySettings({ declareVariablePosition: "unknown" });
assert.equal(settings.currentSettings().declareVariablePosition, "top");
console.log("ok   applySettings normalizes declareVariablePosition (top/aboveUsage) (#540)");

assert.equal(settings.DEFAULT_SETTINGS.explorerFolderAutoCollapse, "keepOpen");
settings.applySettings({ explorerFolderAutoCollapse: "onEditorFollow" });
assert.equal(settings.currentSettings().explorerFolderAutoCollapse, "onEditorFollow");
settings.applySettings({ explorerFolderAutoCollapse: "ALWAYS" });
assert.equal(settings.currentSettings().explorerFolderAutoCollapse, "always");
settings.applySettings({ explorerFolderAutoCollapse: "invalid" });
assert.equal(settings.currentSettings().explorerFolderAutoCollapse, "keepOpen");
console.log(
  "ok   applySettings normalizes explorerFolderAutoCollapse (keepOpen/onEditorFollow/always) (#562)",
);

assert.equal(settings.DEFAULT_SETTINGS.explorerModuleAutoCollapse, "always");
settings.applySettings({ explorerModuleAutoCollapse: "onEditorFollow" });
assert.equal(settings.currentSettings().explorerModuleAutoCollapse, "onEditorFollow");
settings.applySettings({ explorerModuleAutoCollapse: "KEEPOPEN" });
assert.equal(settings.currentSettings().explorerModuleAutoCollapse, "keepOpen");
settings.applySettings({ explorerModuleAutoCollapse: "invalid" });
assert.equal(settings.currentSettings().explorerModuleAutoCollapse, "always");
console.log(
  "ok   applySettings normalizes explorerModuleAutoCollapse (always/onEditorFollow/keepOpen) (#579)",
);

assert.equal(settings.DEFAULT_SETTINGS.explorerView, "tree");
settings.applySettings({ explorerView: "type" });
assert.equal(settings.currentSettings().explorerView, "type");
// Unrelated partial update must preserve explorerView rather than resetting to "tree" (#631).
settings.applySettings({ minimap: false });
assert.equal(settings.currentSettings().explorerView, "type");
settings.applySettings({ explorerView: "TYPE" });
assert.equal(settings.currentSettings().explorerView, "type");
settings.applySettings({ explorerView: "folders" });
assert.equal(settings.currentSettings().explorerView, "folders");
settings.applySettings({ explorerView: "invalid" });
assert.equal(settings.currentSettings().explorerView, "tree");
console.log("ok   applySettings normalizes and preserves explorerView (tree/type/folders) (#631)");

assert.equal(settings.DEFAULT_SETTINGS.callStackMode, "current");
settings.applySettings({ callStackMode: "fullChain" });
assert.equal(settings.currentSettings().callStackMode, "fullChain");
settings.applySettings({ callStackMode: "FULLCHAIN" });
assert.equal(settings.currentSettings().callStackMode, "fullChain");
settings.applySettings({ callStackMode: "other" });
assert.equal(settings.currentSettings().callStackMode, "current");
console.log("ok   applySettings normalizes callStackMode (current/fullChain) (#560)");

assert.equal(settings.DEFAULT_SETTINGS.codeStyle.preset, "default");
assert.equal(settings.DEFAULT_SETTINGS.codeStyle.enabled, true);
assert.equal(settings.DEFAULT_SETTINGS.codeStyle.indentWidth, 4);
settings.applySettings({
  codeStyle: {
    enabled: true,
    preset: "custom:team-vba",
    indentWidth: 2,
    autoStyle: {
      formatOnSave: true,
      onLineCommit: true,
      onQuickFix: true,
      lineCommitRules: ["spacing", "align-declarations"],
    },
    customPresets: {
      "team-vba": {
        name: "Team VBA",
        base: "author",
        indentWidth: 2,
        indentStyle: "space",
        tabWidth: 2,
        lineEnding: "crlf",
        hosts: ["excel"],
        rules: {},
        autoStyle: {
          formatOnSave: true,
          onLineCommit: true,
          onQuickFix: true,
          lineCommitRules: ["spacing"],
        },
      },
    },
  },
});
assert.equal(settings.currentSettings().codeStyle.preset, "custom:team-vba");
assert.equal(settings.currentSettings().codeStyle.customPresets["team-vba"]?.name, "Team VBA");
assert.equal(settings.currentSettings().codeStyle.indentWidth, 2);
assert.equal(settings.currentSettings().formatIndentSize, 2);
assert.equal(settings.currentSettings().codeStyle.autoStyle.formatOnSave, true);
assert.deepEqual(settings.currentSettings().codeStyle.autoStyle.lineCommitRules, [
  "align-declarations",
  "spacing",
]);
// Unrelated partial update preserves codeStyle and customPresets intact.
settings.applySettings({ minimap: false });
assert.equal(settings.currentSettings().codeStyle.preset, "custom:team-vba");
assert.equal(settings.currentSettings().codeStyle.customPresets["team-vba"]?.name, "Team VBA");
// Legacy "none" preset normalizes to "default" with master enabled=false.
settings.applySettings({ codeStyle: { preset: "none" } });
assert.equal(settings.currentSettings().codeStyle.preset, "default");
assert.equal(settings.currentSettings().codeStyle.enabled, false);
// Legacy autoAlignAsKeywords migration when codeStyle is omitted or explicitly null (from host).
settings.applySettings({
  codeStyle: null,
  autoAlignAsKeywords: true,
  formatIndentSize: 2,
});
assert.equal(settings.currentSettings().codeStyle.indentWidth, 2);
assert.equal(settings.currentSettings().codeStyle.tabWidth, 2);
assert.equal(settings.currentSettings().codeStyle.rules["align-declarations"]?.enabled, true);
assert.equal(
  settings.currentSettings().codeStyle.rules["align-declarations"]?.options?.style,
  "column",
);
assert.equal(settings.currentSettings().codeStyle.autoStyle.onQuickFix, true);
assert.ok(
  settings.currentSettings().codeStyle.autoStyle.lineCommitRules.includes("align-declarations"),
);
// Disabling legacy autoAlignAsKeywords disables align-declarations cleanly too.
settings.applySettings({
  autoAlignAsKeywords: false,
});
assert.equal(settings.currentSettings().codeStyle.autoStyle.onQuickFix, false);
assert.equal(settings.currentSettings().codeStyle.rules["align-declarations"]?.enabled, false);
assert.ok(
  !settings.currentSettings().codeStyle.autoStyle.lineCommitRules.includes("align-declarations"),
);
console.log(
  "ok   applySettings normalizes codeStyle, customPresets, master toggle, and legacy migrations (#570)",
);

assert.equal(settings.DEFAULT_SETTINGS.highlightOccurrences, true);
assert.equal(settings.currentSettings().highlightOccurrences, true);
settings.applySettings({ highlightOccurrences: false });
assert.equal(settings.currentSettings().highlightOccurrences, false);
// Unrelated partial update preserves highlightOccurrences.
settings.applySettings({ minimap: true });
assert.equal(settings.currentSettings().highlightOccurrences, false);
settings.applySettings({ highlightOccurrences: true });
assert.equal(settings.currentSettings().highlightOccurrences, true);
console.log("ok   applySettings toggles and preserves highlightOccurrences (#609)");

const highlightMod = await importTsModule("src/highlightOccurrences.ts");
assert.deepEqual(highlightMod.highlightOccurrencesOptions(true), {
  occurrencesHighlight: "singleFile",
  selectionHighlight: true,
});
assert.deepEqual(highlightMod.highlightOccurrencesOptions(false), {
  occurrencesHighlight: "off",
  selectionHighlight: false,
});

{
  class FakeWordHighlighter {
    static query = { modelInfo: { modelURI: "inmemory://module1" } };
    static storedDecorationIDs = new Map([["inmemory://helper", ["d1"]]]);
    delayerCancels = 0;
    runDelayer = {
      cancel: () => {
        this.delayerCancels++;
      },
    };
    stopAllCalls = 0;
    restoreCalls = [];
    _stopAll() {
      this.stopAllCalls++;
    }
    restore(delay) {
      this.restoreCalls.push(delay);
    }
  }
  const fakeWord = new FakeWordHighlighter();
  let selectionUpdates = 0;
  let focused = true;
  const fakeEditor = {
    hasTextFocus: () => focused,
    getContribution: (id) => {
      if (id === "editor.contrib.selectionHighlighter") {
        return { _update: () => selectionUpdates++ };
      }
      if (id === "editor.contrib.wordHighlighter") {
        return { wordHighlighter: fakeWord };
      }
      return null;
    },
  };

  // Disabling cancels pending runDelayer, clears Monaco's static WordHighlighter.query and
  // storedDecorationIDs (preventing stale highlights on tab switch or split editor creation),
  // stops word highlights, and refreshes SelectionHighlighter.
  highlightMod.syncHighlightOccurrences(fakeEditor, false);
  assert.equal(fakeWord.delayerCancels, 1);
  assert.equal(FakeWordHighlighter.query, null);
  assert.equal(FakeWordHighlighter.storedDecorationIDs.size, 0);
  assert.equal(fakeWord.stopAllCalls, 1);
  assert.equal(selectionUpdates, 1);
  assert.deepEqual(fakeWord.restoreCalls, []);

  // clearAllModelOccurrenceHighlights strips stale word/selection decorations from background
  // models while preserving Find match and unrelated decorations.
  const removed = [];
  const fakeBackgroundModel = {
    getAllDecorations: () => [
      { id: "w1", options: { className: "wordHighlight" } },
      { id: "w2", options: { className: "wordHighlightStrong" } },
      { id: "w3", options: { className: "wordHighlightText" } },
      { id: "s1", options: { className: "selectionHighlight" } },
      { id: "f1", options: { className: "findMatch" } },
      { id: "b1", options: { className: "xlide-bookmark" } },
    ],
    deltaDecorations: (oldIds) => {
      removed.push(...oldIds);
      return [];
    },
  };
  highlightMod.clearAllModelOccurrenceHighlights([fakeBackgroundModel]);
  assert.deepEqual(removed, ["w1", "w2", "w3", "s1"]);

  // Re-enabling in a focused editor nudges both SelectionHighlighter and WordHighlighter.
  highlightMod.syncHighlightOccurrences(fakeEditor, true);
  assert.equal(selectionUpdates, 2);
  assert.deepEqual(fakeWord.restoreCalls, [0]);

  // Re-enabling in an unfocused editor skips immediate WordHighlighter restore.
  focused = false;
  highlightMod.syncHighlightOccurrences(fakeEditor, true);
  assert.equal(selectionUpdates, 3);
  assert.deepEqual(fakeWord.restoreCalls, [0]);
}
console.log(
  "ok   syncHighlightOccurrences and clearAllModelOccurrenceHighlights clear stale Monaco highlights across active and background tabs (#609)",
);
