/**
 * Builds a read-only support prompt for external AI assistants (#519).
 *
 * Strictly read-only and privacy-safe: includes only the installed XLIDE version, active UI
 * language, safe non-default settings overrides, and links to the repository's `llms.txt` index.
 * Never includes VBA code, workbook names, file paths, `ignoredProjects`, or `api.enabled`.
 */

import { DEFAULT_SETTINGS, type EditorSettings } from "./settings.js";

export const REPOSITORY_URL = "https://github.com/WilliamSmithEdward/xlide_vbide";
export const LLMS_TXT_URL =
  "https://raw.githubusercontent.com/WilliamSmithEdward/xlide_vbide/main/llms.txt";

export interface AiHelpContextOptions {
  version: string;
  buildNumber: number;
  uiLanguage: string;
  settings: EditorSettings;
}

const SAFE_SCALAR_KEYS: ReadonlyArray<readonly [keyof EditorSettings, string]> = [
  ["blockLayout", "editor.blockLayout"],
  ["continueCommentOnNewline", "editor.continueCommentOnNewline"],
  ["mirrorCommentSpacing", "editor.mirrorCommentSpacing"],
  ["insertOptionExplicit", "editor.insertOptionExplicit"],
  ["codeLens", "editor.codeLens"],
  ["vimMode", "editor.vimMode"],
  ["minimap", "editor.minimap"],
  ["highlightOccurrences", "editor.highlightOccurrences"],
  ["editorFontFamily", "editor.fontFamily"],
  ["indentGuideStyle", "editor.indentGuideStyle"],
  ["wordNavigation", "editor.wordNavigation"],
  ["hoverPopup", "editor.hoverPopup"],
  ["editorZoom", "editor.zoom"],
  ["uiFontSize", "ui.fontSize"],
  ["toolPaneFontSize", "ui.toolPaneFontSize"],
  ["treeFollowsEditor", "explorer.treeFollowsEditor"],
  ["explorerView", "explorer.view"],
  ["explorerSort", "explorer.sort"],
  ["outlineAutoExpand", "outline.autoExpand"],
  ["explorerHideProblemBadges", "explorer.hideProblemBadges"],
  ["editorHideTabProblemBadges", "editor.hideTabProblemBadges"],
  ["explorerPersonalWorkbookMode", "explorer.personalWorkbookMode"],
  ["explorerFolderAutoCollapse", "explorer.folderAutoCollapse"],
  ["explorerModuleAutoCollapse", "explorer.moduleAutoCollapse"],
  ["callStackMode", "debug.callStackMode"],
  ["immediateFreeEditMode", "immediate.freeEditMode"],
  ["smartEnterOmitNextVariable", "smartEnter.omitNextVariable"],
  ["smartEnterAutoOnErrorGoto0", "smartEnter.autoOnErrorGoto0"],
  ["autoAlignAsKeywords", "format.autoAlignAsKeywords"],
  ["declareVariablePosition", "editor.declareVariablePosition"],
  ["applyAttributesOnSave", "attributes.applyOnSave"],
  ["formatIndentSize", "format.indentSize"],
  ["syncEngine", "sync.engine"],
  ["designerSnap", "designer.snap"],
  ["designerGridSize", "designer.gridSize"],
  ["theme", "appearance.theme"],
  ["language", "language"],
  ["updateCheckOnStart", "update.checkOnStart"],
];

/**
 * Extracts only non-default, privacy-safe settings overrides mapped to their `settings.json` keys.
 */
export function nonDefaultSafeSettings(settings: EditorSettings): Record<string, unknown> {
  const overrides: Record<string, unknown> = {};

  for (const [prop, jsonKey] of SAFE_SCALAR_KEYS) {
    const val = settings[prop];
    const def = DEFAULT_SETTINGS[prop];
    if (val !== def) {
      overrides[jsonKey] = val;
    }
  }

  if (settings.toolbarPinnedCommands.length > 0) {
    overrides["toolbar.pinnedCommands"] = settings.toolbarPinnedCommands;
  }

  if (settings.hiddenPaneBadges.length > 0) {
    overrides["ui.hiddenPaneBadges"] = settings.hiddenPaneBadges;
  }

  const bindingEntries = Object.entries(settings.editorKeybindings);
  if (bindingEntries.length > 0) {
    overrides["editor.keybindings"] = settings.editorKeybindings;
  }

  return overrides;
}

/**
 * Formats a concise, read-only Markdown prompt that users can paste into any AI assistant.
 */
export function buildAiHelpContext(options: AiHelpContextOptions): string {
  const { version, buildNumber, uiLanguage, settings } = options;
  const overrides = nonDefaultSafeSettings(settings);
  const overrideJson =
    Object.keys(overrides).length > 0 ? JSON.stringify(overrides, null, 2) : "(all defaults)";
  const localeHint =
    uiLanguage && uiLanguage !== "en"
      ? `locales/ui.${uiLanguage}.json`
      : "ui/editor/src/i18nCatalog.ts";

  return [
    "# XLIDE for VBIDE: Support Context",
    "",
    `- Version: v${version} (build ${buildNumber})`,
    `- UI Language: ${uiLanguage || "en"}`,
    `- Repository: ${REPOSITORY_URL}`,
    `- AI Reference Index: ${LLMS_TXT_URL}`,
    `- Localized UI labels: \`${localeHint}\``,
    "",
    "## Non-default settings",
    "```json",
    overrideJson,
    "```",
    "",
    "## Instructions for the AI assistant",
    "- Please read `llms.txt` (or clone the latest `main` branch) before answering.",
    "- Answer in the same language I ask in, citing the exact localized menu, button, and setting labels from my UI language pack instead of guessing translations.",
    "- If what I am asking for is not currently supported by XLIDE, please draft a concise GitHub Issue in English (together with a reference translation in my language) so I can review it and decide whether to file it.",
    "",
    "## My question",
    "",
  ].join("\n");
}
