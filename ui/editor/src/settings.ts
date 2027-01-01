/*
 * The developer's settings, as the page holds them.
 *
 * The host owns the truth: it loads the file, sends the settings at ready, and echoes every
 * change back once it is written. The page applies what arrives and asks for what the dialog
 * changes - it never assumes a change took until the echo lands, which is what makes the
 * dialog's state the file's state and not a hope about it.
 */

import { normalizeConfiguredLanguage } from "./i18n.js";
import { CONTRAST_SYSTEM, paletteById } from "./palettes.js";
import {
  CUSTOM_THEME_PREFIX,
  isCustomThemeSetting,
  type CustomThemeDefinition,
} from "./customthemes.js";
import {
  DEFAULT_CODE_STYLE_CONFIG,
  cloneCodeStyleConfig,
  deriveRuleSyncedSettings,
  isLegacyAutoAlignActive,
  normalizeCodeStyleConfig,
  type CodeStyleConfig,
} from "./codestyle/config.js";
import { normalizeHoverPopup, type HoverPopupMode } from "./hoverPopup.js";

export type { CustomThemeDefinition, CustomTokenStyle } from "./customthemes.js";
export type { HoverPopupMode } from "./hoverPopup.js";
export { normalizeHoverPopup };
export type {
  CodeStyleAutoStyleConfig,
  CodeStyleConfig,
  CodeStylePreset,
  CodeStyleRuleOverride,
} from "./codestyle/config.js";
export { CUSTOM_THEME_PREFIX, isCustomThemeSetting };

export type ThemeSetting = string;

/** How PERSONAL.XLSB is shown in the Project Explorer and UI surface (#514). */
export type PersonalWorkbookMode = "noChange" | "pinToBottom" | "hidden";

/** Where the "Declare variable" quick fix inserts `Dim` (#540). */
export type DeclareVariablePosition = "top" | "aboveUsage";

/** How Explorer handles sibling folders when expanding or following a module (#562). */
export type ExplorerFolderAutoCollapse = "keepOpen" | "onEditorFollow" | "always";

/** How Explorer handles other expanded modules when expanding or following a module (#579). */
export type ExplorerModuleAutoCollapse = "keepOpen" | "onEditorFollow" | "always";

/** What the docked Call Stack pane displays in Break Mode (#560). */
export type CallStackMode = "current" | "fullChain";

/** Where Ctrl+Right / Left and Ctrl+Shift+Right / Left place the caret across words (#634). */
export type WordNavigationStyle = "wordStart" | "wordEnd";

/** Normalizes an incoming `wordNavigation` setting value (#634). */
export function normalizeWordNavigation(value: unknown): WordNavigationStyle {
  if (typeof value === "string") {
    const lower = value.trim().toLowerCase();
    if (lower === "wordend" || lower === "vscode" || lower === "end") {
      return "wordEnd";
    }
  }
  return "wordStart";
}

/** Whether a value is one the Theme setting takes here. */
export function isThemeSetting(value: unknown): value is ThemeSetting {
  return (
    value === "system" ||
    value === "light" ||
    value === "dark" ||
    value === CONTRAST_SYSTEM ||
    (typeof value === "string" && (paletteById(value) !== null || isCustomThemeSetting(value)))
  );
}

export interface EditorSettings {
  /** Smart Enter block layout: spacer lines around the body, or body against the closer. */
  blockLayout: "comfy" | "compact";
  /** Enter at the end of a whole-line comment continues the apostrophes. */
  continueCommentOnNewline: boolean;
  /** A continued comment also mirrors the spaces after the apostrophes. */
  mirrorCommentSpacing: boolean;
  /** A module xlide creates starts with Option Explicit. Restore never seeds. */
  insertOptionExplicit: boolean;
  /**
   * The tree follows the editor: the module being worked on unfolds its procedures, the folders
   * on the way to it open while the project's others fold, and everything folds away when the
   * last tab closes. Off leaves the tree to the hand that opened it.
   */
  treeFollowsEditor: boolean;
  /**
   * How the explorer lays a project out: "tree" is the flat list by kind, "folders" groups
   * modules by their '@Folder("Parent.Child") annotation. The tabs at the top of the pane.
   */
  explorerView: "tree" | "type" | "folders";
  /**
   * How an unfolded module lists its members: "code" as written, "name" alphabetically, "kind"
   * by kind then name, or "visibility" (Public, Friend, Private). A property's Get, Let and Set
   * sit together under every order (#92).
   */
  explorerSort: "code" | "name" | "kind" | "visibility";
  /** Whether the Outline pane auto-expands the active member as the caret moves through code. */
  outlineAutoExpand: boolean;
  /** A save first writes every module's attribute annotations into its attributes. */
  applyAttributesOnSave: boolean;
  /** One indent level, in spaces. Governs typing, smart Enter, and Format Module alike. */
  formatIndentSize: number;
  /** Which planner decides what an import or export will do: "xlide" or "builtIn". */
  syncEngine: string;
  /**
   * What the form designer snaps POINTER gestures to: "grid", "objects" or "off". One or the
   * other, never both - they collide when they disagree. Never the keyboard, whichever it is:
   * an arrow moves one point, because the hand that reaches for it has already decided that
   * neither the grid nor the neighbours are where the control belongs.
   */
  designerSnap: "grid" | "objects" | "off";
  /** The grid's spacing in points, the designer's own unit. */
  designerGridSize: number;
  /** The colours: "system" follows Windows' app mode; "light" and "dark" hold one (#114). */
  /** "system", "light", "dark", or a colour theme's id (#265). */
  theme: string;
  /** Run test, Debug test and a count of uses, drawn above procedures. */
  codeLens: boolean;
  /** Vim's modes and keys in the code editors (#173). Off unless asked for. */
  vimMode: boolean;
  /** Custom monospace font family for code editors (`""` uses the default stack, #462). */
  editorFontFamily: string;
  /** Installed Windows monospace font families sent by the host for the Settings picker (#462). */
  installedMonospaceFonts: string[];
  /** The size of the code text, as a percentage: the code editors and the designer's markup (#201). */
  editorZoom: number;
  /**
   * The size of the text outside the code, in pixels (#202). The HOST applies it, as the
   * browser's own zoom factor, so everything on the page scales together; the page's part is to
   * divide the code text by the same factor, so the code keeps the size its own zoom gives it.
   */
  uiFontSize: number;
  /**
   * Separate text size in pixels for bottom tool panes (Immediate, Locals, Watch, Problems,
   * Tests, Changes, Source Control, Tags, Bookmarks) (#506). 0 means follow uiFontSize.
   */
  toolPaneFontSize: number;
  /** Ask GitHub for the newest release when the editor opens, once per Office session. */
  updateCheckOnStart: boolean;
  /** The minimap at the right of every code editor (#283). One switch for every group. */
  minimap: boolean;
  /** Highlight matching occurrences of the word under the cursor or selection (#609). */
  highlightOccurrences: boolean;
  /** Projects excluded from linting, Problems, and the Tests pane (#344). */
  ignoredProjects: string[];
  /** Explicit display/analyzer language code (`""` until chosen by the developer). */
  language: string;
  /** Whether the startup language welcome modal has been dismissed. */
  languageWelcomeDismissed: boolean;
  /** Whether the startup Code Style welcome modal has been dismissed. */
  codeStyleWelcomeDismissed: boolean;
  /** Host-detected Office or OS UI language tag (BCP-47, e.g. `"ja-JP"`). */
  detectedLanguage: string;
  /** True under isolated automated test harnesses unless testing the welcome modal. */
  suppressLanguageWelcome: boolean;
  /** Ordered command ids pinned by the user to the custom toolbar tray (#463). */
  toolbarPinnedCommands: string[];
  /** Custom keyboard shortcut overrides keyed by command id (#477). */
  editorKeybindings: Record<string, string>;
  /** Visual style of editor indentation guides: "solid", "dashed", "dotted", or "off" (#465). */
  indentGuideStyle: "solid" | "dashed" | "dotted" | "off";
  /** Word navigation style for Ctrl+Right / Left: "wordStart" (Windows / VBE) or "wordEnd" (VS Code) (#634). */
  wordNavigation: WordNavigationStyle;
  /** Mouse hover Quick Info popup mode: "always", "breakOnly", or "never" (#675). */
  hoverPopup: HoverPopupMode;
  /** Hides diagnostic problem count badges on Explorer rows while keeping the Problems pane active (#470). */
  explorerHideProblemBadges: boolean;
  /** Hides diagnostic problem count badges on editor tabs while keeping the Problems pane active (#470). */
  editorHideTabProblemBadges: boolean;
  /** Tool pane ids whose tab count badges are hidden (e.g. "problems", "bookmarks", "regions"). */
  hiddenPaneBadges: string[];
  /** Always sorts PERSONAL.XLSB at the bottom of the Explorer project tree (#470). */
  explorerPinPersonalToBottom: boolean;
  /** How PERSONAL.XLSB is shown in the Explorer and UI surface (#514). */
  explorerPersonalWorkbookMode: PersonalWorkbookMode;
  /** How Explorer collapses sibling folders when expanding or following a module (#562). */
  explorerFolderAutoCollapse: ExplorerFolderAutoCollapse;
  /** How Explorer collapses other expanded modules when expanding or following a module (#579). */
  explorerModuleAutoCollapse: ExplorerModuleAutoCollapse;
  /** What the docked Call Stack pane shows in Break Mode: "current" or "fullChain" (#560). */
  callStackMode: CallStackMode;
  /** Enables native VBE-style single-buffer free-edit mode in the Immediate pane (#471). */
  immediateFreeEditMode: boolean;
  /** When Smart Enter closes a For loop, inserts plain Next instead of Next <var> (#472). */
  smartEnterOmitNextVariable: boolean;
  /** When pressing Enter after On Error Resume Next, inserts a blank line + On Error GoTo 0 (#472). */
  smartEnterAutoOnErrorGoto0: boolean;
  /** Automatically aligns `As` keywords on line commit and Format Document (#468). */
  autoAlignAsKeywords: boolean;
  /** Where the "Declare variable" quick fix inserts `Dim`: "top" or "aboveUsage" (#540). */
  declareVariablePosition: DeclareVariablePosition;
  /** User-defined custom color themes keyed by slug id (#473). */
  customThemes: Record<string, CustomThemeDefinition>;
  /** Full VBA Code Style configuration: presets, rules, options, and auto-style (#570). */
  codeStyle: CodeStyleConfig;
}

/** Default monospace font stack when `editorFontFamily` is unset (#462). */
export const DEFAULT_EDITOR_FONT_FAMILY = '"Cascadia Mono", Consolas, "Courier New", monospace';

const MAX_EDITOR_FONT_FAMILY_LENGTH = 128;

/** Sanitizes a configured font family name so it stays safe inside CSS font-family strings. */
export function normalizeEditorFontFamily(value: unknown): string {
  if (typeof value !== "string") {
    return "";
  }

  let cleaned = "";
  for (const ch of value) {
    const code = ch.charCodeAt(0);
    if (
      code < 0x20 ||
      code === 0x7f ||
      ch === '"' ||
      ch === "'" ||
      ch === ";" ||
      ch === "{" ||
      ch === "}" ||
      ch === "\\" ||
      ch === "<" ||
      ch === ">"
    ) {
      continue;
    }
    cleaned += ch;
    if (cleaned.length >= MAX_EDITOR_FONT_FAMILY_LENGTH) {
      break;
    }
  }

  return cleaned.trim();
}

/** Resolved CSS `font-family` stack for Monaco editors and monospace code surfaces (#462). */
export function editorFontFamilyCss(settings: EditorSettings): string {
  const configured = normalizeEditorFontFamily(settings.editorFontFamily);
  return configured.length > 0
    ? `"${configured}", ${DEFAULT_EDITOR_FONT_FAMILY}`
    : DEFAULT_EDITOR_FONT_FAMILY;
}

const MAX_PINNED_COMMANDS = 40;
const MAX_KEYBINDINGS = 120;

/** Normalizes a pinned toolbar command list: trims, rejects whitespace/control chars, deduplicates preserving order. */
export function normalizePinnedCommands(value: unknown): string[] {
  if (!Array.isArray(value)) {
    return [];
  }
  const seen = new Set<string>();
  const result: string[] = [];
  for (const entry of value) {
    if (typeof entry !== "string") {
      continue;
    }
    const id = entry.trim();
    // eslint-disable-next-line no-control-regex
    if (id.length === 0 || id.length > 96 || /[\s\x00-\x1f\x7f]/.test(id) || seen.has(id)) {
      continue;
    }
    seen.add(id);
    result.push(id);
    if (result.length >= MAX_PINNED_COMMANDS) {
      break;
    }
  }
  return result;
}

const MAX_HIDDEN_PANE_BADGES = 32;

/** Normalizes per-pane hidden badge identifiers: lowercase, trimmed, deduplicated, sorted. */
export function normalizeHiddenPaneBadges(value: unknown): string[] {
  if (!Array.isArray(value)) {
    return [];
  }
  const seen = new Set<string>();
  const result: string[] = [];
  for (const entry of value) {
    if (typeof entry !== "string") {
      continue;
    }
    const id = entry.trim().toLowerCase();
    if (id.length === 0 || id.length > 32 || !/^[a-z0-9-]+$/.test(id) || seen.has(id)) {
      continue;
    }
    seen.add(id);
    result.push(id);
    if (result.length >= MAX_HIDDEN_PANE_BADGES) {
      break;
    }
  }
  result.sort();
  return result;
}

/** Normalizes custom keybinding overrides (`commandId -> canonical shortcut` or `""` to unbind). */
export function normalizeKeybindings(value: unknown): Record<string, string> {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    return {};
  }
  const result: Record<string, string> = {};
  let count = 0;
  for (const [rawKey, rawVal] of Object.entries(value as Record<string, unknown>)) {
    const id = rawKey.trim();
    // eslint-disable-next-line no-control-regex
    if (id.length === 0 || id.length > 96 || /[\s\x00-\x1f\x7f]/.test(id)) {
      continue;
    }
    if (typeof rawVal !== "string") {
      continue;
    }
    const cleaned = rawVal
      // eslint-disable-next-line no-control-regex
      .replace(/[\x00-\x1f\x7f]/g, "")
      .trim()
      .slice(0, 48);
    result[id] = cleaned;
    count += 1;
    if (count >= MAX_KEYBINDINGS) {
      break;
    }
  }
  return result;
}

/** The code text's zoom until somebody changes it, and the range the setting is held to. */
export const DEFAULT_EDITOR_ZOOM = 100;
export const MIN_EDITOR_ZOOM = 50;
export const MAX_EDITOR_ZOOM = 300;

/** The interface text's size until somebody changes it, and the range it is held to. */
export const DEFAULT_UI_FONT_SIZE = 12;
export const MIN_UI_FONT_SIZE = 9;
export const MAX_UI_FONT_SIZE = 20;

/** The tool pane text size range (0 means follow uiFontSize, #506). */
export const DEFAULT_TOOL_PANE_FONT_SIZE = 0;
export const MIN_TOOL_PANE_FONT_SIZE = 9;
export const MAX_TOOL_PANE_FONT_SIZE = 24;

/** The code text's size at 100%: what the editor was fixed at before there was a setting. */
const EDITOR_FONT_PIXELS_AT_100 = 13;

/**
 * The size the code editors are asked to draw at, in CSS pixels. A fraction, not a whole pixel:
 * the editor takes fractions, and 110% of 13 is 14.3 whichever way it is rounded, which would
 * make two of the wheel's steps the same size and a third twice as large.
 *
 * DIVIDED BY THE INTERFACE'S SCALE (#202). The host sizes the interface by zooming the whole
 * page, the code editors with it, so the code is asked for that much less and lands where its
 * own zoom puts it: 13 pixels at 100% whatever the interface text size is.
 */
export function editorFontPixels(settings: EditorSettings): number {
  const pixels =
    (EDITOR_FONT_PIXELS_AT_100 * drawnEditorZoom(settings)) / 100 / interfaceScale(settings);
  return Math.round(pixels * 1000) / 1000;
}

/** The smallest size the editor draws: it holds any smaller request to this many pixels. */
const EDITOR_FONT_PIXELS_FLOOR = 6;

/**
 * The lowest zoom that still draws smaller than the one above it. At the default interface text
 * size that is the setting's own minimum. At a larger one the division above asks the editor for
 * less than it will draw - 3.9 pixels for 50% at size 20 - and every level under 77% looked the
 * same while the status bar went on counting down.
 */
export function lowestDrawnZoom(settings: EditorSettings): number {
  return Math.max(
    MIN_EDITOR_ZOOM,
    Math.ceil(
      (EDITOR_FONT_PIXELS_FLOOR * 100 * interfaceScale(settings)) / EDITOR_FONT_PIXELS_AT_100,
    ),
  );
}

/**
 * The zoom the code is drawn at. The setting itself is left alone when it is under the floor:
 * it was chosen at a smaller interface text size, and going back to that size brings it back.
 */
export function drawnEditorZoom(settings: EditorSettings): number {
  return Math.max(settings.editorZoom, lowestDrawnZoom(settings));
}

/** How much the host has scaled the page by: 1 at the default interface text size. */
export function interfaceScale(settings: EditorSettings): number {
  return settings.uiFontSize / DEFAULT_UI_FONT_SIZE;
}

/**
 * The target screen pixel size for bottom tool panes (#506): the explicit setting when set, or
 * uiFontSize when 0 so existing ui.fontSize users see no surprise change.
 */
export function effectiveToolPaneFontSize(settings: EditorSettings): number {
  return settings.toolPaneFontSize > 0 ? settings.toolPaneFontSize : settings.uiFontSize;
}

/**
 * CSS pixels for bottom tool panes, divided by the host page zoom so tool panes render at their
 * chosen size independently of uiFontSize (#506).
 */
export function toolPaneFontPixels(settings: EditorSettings): number {
  const pixels = effectiveToolPaneFontSize(settings) / interfaceScale(settings);
  return Math.round(pixels * 1000) / 1000;
}

/** What ships: the companion editor's own defaults. */
export const DEFAULT_SETTINGS: EditorSettings = {
  blockLayout: "comfy",
  continueCommentOnNewline: true,
  mirrorCommentSpacing: true,
  insertOptionExplicit: true,
  treeFollowsEditor: true,
  explorerView: "tree",
  explorerSort: "code",
  applyAttributesOnSave: true,
  formatIndentSize: 4,
  syncEngine: "xlide",
  designerSnap: "grid",
  designerGridSize: 6,
  theme: "system",
  codeLens: true,
  vimMode: false,
  editorFontFamily: "",
  installedMonospaceFonts: [],
  editorZoom: DEFAULT_EDITOR_ZOOM,
  uiFontSize: DEFAULT_UI_FONT_SIZE,
  toolPaneFontSize: DEFAULT_TOOL_PANE_FONT_SIZE,
  updateCheckOnStart: true,
  minimap: true,
  highlightOccurrences: true,
  ignoredProjects: [],
  outlineAutoExpand: true,
  language: "",
  languageWelcomeDismissed: false,
  codeStyleWelcomeDismissed: false,
  detectedLanguage: "en-US",
  suppressLanguageWelcome: false,
  toolbarPinnedCommands: [],
  editorKeybindings: {},
  indentGuideStyle: "solid",
  wordNavigation: "wordStart",
  hoverPopup: "always",
  explorerHideProblemBadges: false,
  editorHideTabProblemBadges: false,
  hiddenPaneBadges: [],
  explorerPinPersonalToBottom: true,
  explorerPersonalWorkbookMode: "pinToBottom",
  explorerFolderAutoCollapse: "keepOpen",
  explorerModuleAutoCollapse: "always",
  callStackMode: "current",
  immediateFreeEditMode: false,
  smartEnterOmitNextVariable: false,
  smartEnterAutoOnErrorGoto0: false,
  autoAlignAsKeywords: false,
  declareVariablePosition: "top",
  customThemes: {},
  codeStyle: cloneCodeStyleConfig(DEFAULT_CODE_STYLE_CONFIG),
};

let current: EditorSettings = { ...DEFAULT_SETTINGS };

const listeners = new Set<(settings: EditorSettings) => void>();

/** The settings as they stand. A snapshot: mutate nothing, ask again after changes. */
export function currentSettings(): EditorSettings {
  return current;
}

/**
 * Settings as they arrive from the host: JSON off a wire, so every field may be missing and none
 * of them can be trusted to be in range. This is the ONE place that turns that into an
 * EditorSettings, which is why the message types carry this shape rather than restating the keys.
 */
export type IncomingSettings = Partial<EditorSettings>;

const normalizeExplorerView = (value: unknown): "tree" | "type" | "folders" => {
  const normalized = typeof value === "string" ? value.trim().toLowerCase() : "";
  if (normalized === "type") return "type";
  if (normalized === "folders") return "folders";
  return "tree";
};

/** Adopts settings the host sent, and tells everyone who asked to hear about it. */
export function applySettings(next: IncomingSettings): void {
  const explicitAutoAlign =
    next.autoAlignAsKeywords !== undefined ? next.autoAlignAsKeywords === true : undefined;

  const rawCsIndent =
    next.codeStyle &&
    typeof next.codeStyle === "object" &&
    typeof next.codeStyle.indentWidth === "number" &&
    Number.isFinite(next.codeStyle.indentWidth)
      ? next.codeStyle.indentWidth
      : undefined;

  const nextFormatIndentSize = Math.min(
    8,
    Math.max(
      1,
      Math.round(
        next.formatIndentSize ??
          (rawCsIndent !== undefined ? rawCsIndent : current.formatIndentSize),
      ) || 4,
    ),
  );

  const incomingInsertOptionExplicit =
    next.insertOptionExplicit !== undefined ? next.insertOptionExplicit !== false : undefined;
  const incomingDeclareVariablePosition: DeclareVariablePosition | undefined =
    next.declareVariablePosition !== undefined
      ? typeof next.declareVariablePosition === "string" &&
        next.declareVariablePosition.trim().toLowerCase() === "aboveusage"
        ? "aboveUsage"
        : "top"
      : undefined;
  const incomingSmartEnterOmitNextVariable =
    next.smartEnterOmitNextVariable !== undefined
      ? next.smartEnterOmitNextVariable === true
      : undefined;

  let nextCodeStyle: CodeStyleConfig;
  if (next.codeStyle !== undefined) {
    nextCodeStyle = normalizeCodeStyleConfig(next.codeStyle, {
      formatIndentSize: nextFormatIndentSize,
      autoAlignAsKeywords: explicitAutoAlign ?? current.autoAlignAsKeywords,
      insertOptionExplicit: incomingInsertOptionExplicit ?? current.insertOptionExplicit,
      declareVariablePosition: incomingDeclareVariablePosition ?? current.declareVariablePosition,
      smartEnterOmitNextVariable:
        incomingSmartEnterOmitNextVariable ?? current.smartEnterOmitNextVariable,
    });
  } else {
    nextCodeStyle = cloneCodeStyleConfig(current.codeStyle);
    if (next.formatIndentSize !== undefined) {
      nextCodeStyle.indentWidth = nextFormatIndentSize;
    }
    if (explicitAutoAlign !== undefined) {
      nextCodeStyle.autoStyle.onQuickFix = explicitAutoAlign;
      if (explicitAutoAlign) {
        if (!nextCodeStyle.rules["align-declarations"]) {
          nextCodeStyle.rules["align-declarations"] = {
            enabled: true,
            options: { style: "column" },
          };
        } else {
          nextCodeStyle.rules["align-declarations"] = {
            ...nextCodeStyle.rules["align-declarations"],
            enabled: true,
          };
        }
        if (!nextCodeStyle.autoStyle.lineCommitRules.includes("align-declarations")) {
          nextCodeStyle.autoStyle.lineCommitRules = [
            ...nextCodeStyle.autoStyle.lineCommitRules,
            "align-declarations",
          ].sort();
        }
      } else {
        nextCodeStyle.autoStyle.lineCommitRules = nextCodeStyle.autoStyle.lineCommitRules.filter(
          (code) => code !== "align-declarations",
        );
        if (nextCodeStyle.rules["align-declarations"]) {
          nextCodeStyle.rules["align-declarations"] = {
            ...nextCodeStyle.rules["align-declarations"],
            enabled: false,
          };
        }
      }
    }
  }

  const syncedFromCodeStyle =
    next.codeStyle !== undefined ? deriveRuleSyncedSettings(nextCodeStyle) : null;
  const nextAutoAlign =
    explicitAutoAlign !== undefined
      ? explicitAutoAlign
      : next.codeStyle !== undefined
        ? isLegacyAutoAlignActive(nextCodeStyle)
        : current.autoAlignAsKeywords;
  const nextInsertOptionExplicit =
    incomingInsertOptionExplicit ??
    syncedFromCodeStyle?.insertOptionExplicit ??
    current.insertOptionExplicit;
  const nextDeclareVariablePosition: DeclareVariablePosition =
    incomingDeclareVariablePosition ??
    syncedFromCodeStyle?.declareVariablePosition ??
    current.declareVariablePosition;
  const nextSmartEnterOmitNextVariable =
    incomingSmartEnterOmitNextVariable ??
    syncedFromCodeStyle?.smartEnterOmitNextVariable ??
    current.smartEnterOmitNextVariable;

  current = {
    blockLayout:
      next.blockLayout !== undefined
        ? next.blockLayout === "compact"
          ? "compact"
          : "comfy"
        : current.blockLayout,
    continueCommentOnNewline:
      next.continueCommentOnNewline !== undefined
        ? next.continueCommentOnNewline !== false
        : current.continueCommentOnNewline,
    mirrorCommentSpacing:
      next.mirrorCommentSpacing !== undefined
        ? next.mirrorCommentSpacing !== false
        : current.mirrorCommentSpacing,
    insertOptionExplicit: nextInsertOptionExplicit,
    treeFollowsEditor:
      next.treeFollowsEditor !== undefined
        ? next.treeFollowsEditor !== false
        : current.treeFollowsEditor,
    explorerView:
      next.explorerView !== undefined
        ? normalizeExplorerView(next.explorerView)
        : current.explorerView,
    explorerSort:
      next.explorerSort !== undefined
        ? next.explorerSort === "name"
          ? "name"
          : next.explorerSort === "kind"
            ? "kind"
            : next.explorerSort === "visibility"
              ? "visibility"
              : "code"
        : current.explorerSort,
    outlineAutoExpand:
      next.outlineAutoExpand !== undefined
        ? next.outlineAutoExpand !== false
        : current.outlineAutoExpand,
    applyAttributesOnSave:
      next.applyAttributesOnSave !== undefined
        ? next.applyAttributesOnSave !== false
        : current.applyAttributesOnSave,
    formatIndentSize: nextFormatIndentSize,
    syncEngine:
      next.syncEngine !== undefined
        ? next.syncEngine === "builtIn"
          ? "builtIn"
          : "xlide"
        : current.syncEngine,
    designerSnap:
      next.designerSnap !== undefined
        ? next.designerSnap === "objects"
          ? "objects"
          : next.designerSnap === "off"
            ? "off"
            : "grid"
        : current.designerSnap,
    designerGridSize:
      next.designerGridSize !== undefined
        ? Math.min(24, Math.max(2, Math.round(next.designerGridSize) || 6))
        : current.designerGridSize,
    theme:
      next.theme !== undefined
        ? isThemeSetting(next.theme)
          ? next.theme
          : "system"
        : current.theme,
    codeLens: next.codeLens !== undefined ? next.codeLens !== false : current.codeLens,
    vimMode: next.vimMode !== undefined ? next.vimMode === true : current.vimMode,
    editorFontFamily:
      next.editorFontFamily !== undefined
        ? normalizeEditorFontFamily(next.editorFontFamily)
        : current.editorFontFamily,
    installedMonospaceFonts: Array.isArray(next.installedMonospaceFonts)
      ? (() => {
          const seen = new Set<string>();
          const result: string[] = [];
          for (const entry of next.installedMonospaceFonts) {
            const cleaned = normalizeEditorFontFamily(entry);
            if (cleaned.length === 0) {
              continue;
            }
            const key = cleaned.toLowerCase();
            if (seen.has(key)) {
              continue;
            }
            seen.add(key);
            result.push(cleaned);
          }
          return result;
        })()
      : current.installedMonospaceFonts,
    editorZoom:
      next.editorZoom !== undefined
        ? Math.min(
            MAX_EDITOR_ZOOM,
            Math.max(MIN_EDITOR_ZOOM, Math.round(next.editorZoom) || DEFAULT_EDITOR_ZOOM),
          )
        : current.editorZoom,
    uiFontSize:
      next.uiFontSize !== undefined
        ? Math.min(
            MAX_UI_FONT_SIZE,
            Math.max(MIN_UI_FONT_SIZE, Math.round(next.uiFontSize) || DEFAULT_UI_FONT_SIZE),
          )
        : current.uiFontSize,
    toolPaneFontSize:
      next.toolPaneFontSize !== undefined
        ? (() => {
            const raw = Math.round(next.toolPaneFontSize);
            if (!Number.isFinite(raw) || raw <= 0) {
              return DEFAULT_TOOL_PANE_FONT_SIZE;
            }
            return Math.min(MAX_TOOL_PANE_FONT_SIZE, Math.max(MIN_TOOL_PANE_FONT_SIZE, raw));
          })()
        : current.toolPaneFontSize,
    updateCheckOnStart:
      next.updateCheckOnStart !== undefined
        ? next.updateCheckOnStart !== false
        : current.updateCheckOnStart,
    minimap: next.minimap !== undefined ? next.minimap !== false : current.minimap,
    highlightOccurrences:
      next.highlightOccurrences !== undefined
        ? next.highlightOccurrences !== false
        : current.highlightOccurrences,
    ignoredProjects:
      next.ignoredProjects !== undefined
        ? Array.isArray(next.ignoredProjects)
          ? next.ignoredProjects
              .filter(
                (entry): entry is string => typeof entry === "string" && entry.trim().length > 0,
              )
              .map((entry) => entry.trim())
          : []
        : current.ignoredProjects,
    language:
      next.language !== undefined ? normalizeConfiguredLanguage(next.language) : current.language,
    languageWelcomeDismissed:
      next.languageWelcomeDismissed !== undefined
        ? next.languageWelcomeDismissed === true
        : current.languageWelcomeDismissed,
    codeStyleWelcomeDismissed:
      next.codeStyleWelcomeDismissed !== undefined
        ? next.codeStyleWelcomeDismissed === true
        : current.codeStyleWelcomeDismissed,
    detectedLanguage:
      typeof next.detectedLanguage === "string" && next.detectedLanguage.trim().length > 0
        ? next.detectedLanguage.trim()
        : current.detectedLanguage || "en-US",
    suppressLanguageWelcome:
      typeof next.suppressLanguageWelcome === "boolean"
        ? next.suppressLanguageWelcome
        : current.suppressLanguageWelcome,
    toolbarPinnedCommands:
      next.toolbarPinnedCommands !== undefined
        ? normalizePinnedCommands(next.toolbarPinnedCommands)
        : current.toolbarPinnedCommands,
    editorKeybindings:
      next.editorKeybindings !== undefined
        ? normalizeKeybindings(next.editorKeybindings)
        : current.editorKeybindings,
    indentGuideStyle:
      next.indentGuideStyle === "dashed"
        ? "dashed"
        : next.indentGuideStyle === "dotted"
          ? "dotted"
          : next.indentGuideStyle === "off"
            ? "off"
            : next.indentGuideStyle !== undefined
              ? "solid"
              : current.indentGuideStyle,
    wordNavigation:
      next.wordNavigation !== undefined
        ? normalizeWordNavigation(next.wordNavigation)
        : current.wordNavigation,
    hoverPopup:
      next.hoverPopup !== undefined ? normalizeHoverPopup(next.hoverPopup) : current.hoverPopup,
    explorerHideProblemBadges:
      next.explorerHideProblemBadges !== undefined
        ? next.explorerHideProblemBadges === true
        : current.explorerHideProblemBadges,
    editorHideTabProblemBadges:
      next.editorHideTabProblemBadges !== undefined
        ? next.editorHideTabProblemBadges === true
        : current.editorHideTabProblemBadges,
    hiddenPaneBadges:
      next.hiddenPaneBadges !== undefined
        ? normalizeHiddenPaneBadges(next.hiddenPaneBadges)
        : current.hiddenPaneBadges,
    ...(() => {
      const normalizeMode = (raw: unknown): PersonalWorkbookMode | null => {
        if (typeof raw !== "string") {
          return null;
        }
        const lower = raw.trim().toLowerCase();
        if (lower === "nochange") return "noChange";
        if (lower === "pintobottom") return "pinToBottom";
        if (lower === "hidden") return "hidden";
        return null;
      };
      const explicitMode = normalizeMode(next.explorerPersonalWorkbookMode);
      const mode: PersonalWorkbookMode =
        explicitMode ??
        (next.explorerPinPersonalToBottom !== undefined
          ? next.explorerPinPersonalToBottom !== false
            ? "pinToBottom"
            : "noChange"
          : current.explorerPersonalWorkbookMode);
      return {
        explorerPersonalWorkbookMode: mode,
        explorerPinPersonalToBottom: mode === "pinToBottom",
      };
    })(),
    explorerFolderAutoCollapse: (() => {
      if (next.explorerFolderAutoCollapse === undefined) {
        return current.explorerFolderAutoCollapse;
      }
      const lower =
        typeof next.explorerFolderAutoCollapse === "string"
          ? next.explorerFolderAutoCollapse.trim().toLowerCase()
          : "";
      if (lower === "oneditorfollow") return "onEditorFollow";
      if (lower === "always") return "always";
      return "keepOpen";
    })(),
    explorerModuleAutoCollapse: (() => {
      if (next.explorerModuleAutoCollapse === undefined) {
        return current.explorerModuleAutoCollapse;
      }
      const lower =
        typeof next.explorerModuleAutoCollapse === "string"
          ? next.explorerModuleAutoCollapse.trim().toLowerCase()
          : "";
      if (lower === "keepopen") return "keepOpen";
      if (lower === "oneditorfollow") return "onEditorFollow";
      return "always";
    })(),
    callStackMode:
      next.callStackMode !== undefined
        ? typeof next.callStackMode === "string" &&
          next.callStackMode.trim().toLowerCase() === "fullchain"
          ? "fullChain"
          : "current"
        : current.callStackMode,
    immediateFreeEditMode:
      next.immediateFreeEditMode !== undefined
        ? next.immediateFreeEditMode === true
        : current.immediateFreeEditMode,
    smartEnterOmitNextVariable: nextSmartEnterOmitNextVariable,
    smartEnterAutoOnErrorGoto0:
      next.smartEnterAutoOnErrorGoto0 !== undefined
        ? next.smartEnterAutoOnErrorGoto0 === true
        : current.smartEnterAutoOnErrorGoto0,
    autoAlignAsKeywords: nextAutoAlign,
    declareVariablePosition: nextDeclareVariablePosition,
    customThemes:
      next.customThemes !== undefined &&
      typeof next.customThemes === "object" &&
      next.customThemes !== null
        ? { ...next.customThemes }
        : current.customThemes,
    codeStyle: nextCodeStyle,
  };

  for (const listener of listeners) {
    listener(current);
  }
}

/** Hears every applied change, the dialog's way of staying honest about the file's state. */
export function onSettingsApplied(listener: (settings: EditorSettings) => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}
