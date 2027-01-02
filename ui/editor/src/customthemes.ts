/**
 * Pure data model, resolution, and Monaco/CSS synthesis for user-defined custom themes (#473).
 * Imports only palettes.ts so unit tests can run in Node without Monaco or a browser DOM.
 */

import {
  paletteById,
  paletteEditorColours,
  paletteRoles,
  paletteVariables,
  type Palette,
} from "./palettes.js";

export const CUSTOM_THEME_PREFIX = "custom:";

export interface CustomTokenStyle {
  color: string;
  bold?: boolean;
  italic?: boolean;
}

export interface CustomThemeDefinition {
  name: string;
  base: "dark" | "light";
  highContrast?: boolean;
  accent: string;
  tokens: Record<string, CustomTokenStyle>;
  colors: Record<string, string>;
}

/** The 10 granular syntax token roles exposed in the Theme Editor (#473). */
export const CUSTOM_TOKEN_KEYS = [
  "keyword",
  "function",
  "identifier",
  "type",
  "hostName",
  "constant",
  "string",
  "number",
  "comment",
  "operator",
] as const;

export type CustomTokenKey = (typeof CUSTOM_TOKEN_KEYS)[number];

/** The 29 granular editor/debug/indent/badge/status/git/tag color roles exposed in the Theme Editor (#473, #509). */
export const CUSTOM_COLOR_KEYS = [
  "background",
  "foreground",
  "lineNumber",
  "codeLens",
  "cursor",
  "selection",
  "lineHighlight",
  "executionLine",
  "breakpoint",
  "indentGuide",
  "indentGuideActive",
  "badgeError",
  "badgeWarn",
  "badgeInfo",
  "badgeDebug",
  "badgeSuccess",
  "error",
  "warning",
  "info",
  "success",
  "gitAdded",
  "gitModified",
  "gitDeleted",
  "gitConflict",
  "tagTodo",
  "tagBug",
  "tagFixme",
  "tagHack",
  "tagNote",
] as const;

export type CustomColorKey = (typeof CUSTOM_COLOR_KEYS)[number];

export interface ResolvedThemeDraft {
  name: string;
  base: "dark" | "light";
  highContrast: boolean;
  accent: string;
  tokens: Record<CustomTokenKey, { color: string; bold: boolean; italic: boolean }>;
  colors: Record<CustomColorKey, string>;
}

const DEFAULT_DARK_DRAFT: ResolvedThemeDraft = {
  name: "Dark",
  base: "dark",
  highContrast: false,
  accent: "#007acc",
  tokens: {
    keyword: { color: "#c586c0", bold: false, italic: false },
    function: { color: "#dcdcaa", bold: false, italic: false },
    identifier: { color: "#9cdcfe", bold: false, italic: false },
    type: { color: "#4ec9b8", bold: false, italic: false },
    hostName: { color: "#4fc1ff", bold: false, italic: false },
    constant: { color: "#569cd6", bold: false, italic: false },
    string: { color: "#ce9178", bold: false, italic: false },
    number: { color: "#b5cea8", bold: false, italic: false },
    comment: { color: "#6a9955", bold: false, italic: true },
    operator: { color: "#d4d4d4", bold: false, italic: false },
  },
  colors: {
    background: "#1e1e1e",
    foreground: "#d4d4d4",
    lineNumber: "#6e7681",
    codeLens: "#9d9d9d",
    cursor: "#d4d4d4",
    selection: "#264f78",
    lineHighlight: "#242424",
    executionLine: "#ffd24a",
    breakpoint: "#e51400",
    indentGuide: "#2f2f2f",
    indentGuideActive: "#707070",
    badgeError: "#be1100",
    badgeWarn: "#e5c028",
    badgeInfo: "#007acc",
    badgeDebug: "#a84718",
    badgeSuccess: "#2e7d32",
    error: "#f14c4c",
    warning: "#cca700",
    info: "#3794ff",
    success: "#73c991",
    gitAdded: "#81b88b",
    gitModified: "#e2c08d",
    gitDeleted: "#ee9383",
    gitConflict: "#e4676b",
    tagTodo: "#f0a030",
    tagBug: "#ff8282",
    tagFixme: "#f3965e",
    tagHack: "#d69ad1",
    tagNote: "#4fc1ff",
  },
};

const DEFAULT_LIGHT_DRAFT: ResolvedThemeDraft = {
  name: "Light",
  base: "light",
  highContrast: false,
  accent: "#005fb8",
  tokens: {
    keyword: { color: "#af00db", bold: false, italic: false },
    function: { color: "#795e26", bold: false, italic: false },
    identifier: { color: "#001080", bold: false, italic: false },
    type: { color: "#267f99", bold: false, italic: false },
    hostName: { color: "#0070c1", bold: false, italic: false },
    constant: { color: "#0000ff", bold: false, italic: false },
    string: { color: "#a31515", bold: false, italic: false },
    number: { color: "#098658", bold: false, italic: false },
    comment: { color: "#008000", bold: false, italic: true },
    operator: { color: "#1b1b1f", bold: false, italic: false },
  },
  colors: {
    background: "#ffffff",
    foreground: "#1b1b1f",
    lineNumber: "#6b6b75",
    codeLens: "#5c5c66",
    cursor: "#1b1b1f",
    selection: "#add6ff",
    lineHighlight: "#f3f3f5",
    executionLine: "#ffd24a",
    breakpoint: "#e51400",
    indentGuide: "#e4e4e8",
    indentGuideActive: "#9393a0",
    badgeError: "#b3121a",
    badgeWarn: "#d9b000",
    badgeInfo: "#005fb8",
    badgeDebug: "#9e3f10",
    badgeSuccess: "#1f6b26",
    error: "#b3121a",
    warning: "#7a4f00",
    info: "#005fb8",
    success: "#1f6b26",
    gitAdded: "#1f6b26",
    gitModified: "#7a4f00",
    gitDeleted: "#b3121a",
    gitConflict: "#b3121a",
    tagTodo: "#8f3e00",
    tagBug: "#b3121a",
    tagFixme: "#9c3100",
    tagHack: "#6b21a8",
    tagNote: "#0054a6",
  },
};

export function normalizeHexColor(raw: unknown, fallback: string): string {
  if (typeof raw !== "string") {
    return fallback;
  }
  const trimmed = raw.trim().toLowerCase();
  if (/^#[0-9a-f]{6}$/.test(trimmed)) {
    return trimmed;
  }
  if (/^#[0-9a-f]{8}$/.test(trimmed)) {
    return trimmed.slice(0, 7);
  }
  return fallback;
}

/** WCAG relative luminance (0 = black, 1 = white) for a #rrggbb color. */
export function hexLuminance(raw: string): number {
  const clean = normalizeHexColor(raw, "#1e1e1e").slice(1);
  const channels = [
    Number.parseInt(clean.slice(0, 2), 16),
    Number.parseInt(clean.slice(2, 4), 16),
    Number.parseInt(clean.slice(4, 6), 16),
  ].map((c) => {
    const u = c / 255;
    return u <= 0.03928 ? u / 12.92 : ((u + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * channels[0]! + 0.7152 * channels[1]! + 0.0722 * channels[2]!;
}

/** Whether a #rrggbb background should use light-surface chrome text (dark text on light ground). */
export function isLightBackground(raw: string): boolean {
  return hexLuminance(raw) > 0.35;
}

/**
 * Picks whichever of `#ffffff` or `#1b1b1f` yields the higher WCAG contrast ratio against `bgHex`,
 * guaranteeing readable badge counts for any custom badge background color.
 */
export function readableBadgeForeground(bgHex: string): "#ffffff" | "#1b1b1f" {
  const bgLum = hexLuminance(bgHex);
  const whiteRatio = (1 + 0.05) / (bgLum + 0.05);
  const darkLum = hexLuminance("#1b1b1f");
  const darkRatio = (bgLum + 0.05) / (darkLum + 0.05);
  return darkRatio > whiteRatio ? "#1b1b1f" : "#ffffff";
}

/**
 * Updates surface/chrome defaults when switching Base mode between dark and light so text never
 * ends up black-on-black or white-on-white.
 */
export function adaptDraftToBaseMode(
  draft: ResolvedThemeDraft,
  nextBase: "dark" | "light",
  nextHighContrast: boolean,
): void {
  const prevBase = draft.base;
  draft.base = nextBase;
  draft.highContrast = nextHighContrast;
  if (prevBase === nextBase) {
    return;
  }

  const targetSetting = nextHighContrast
    ? nextBase === "light"
      ? "high-contrast-light"
      : "high-contrast-dark"
    : nextBase;
  const defaults = resolveThemeDraft(targetSetting, {});
  const bgIsLight = isLightBackground(draft.colors.background);
  if ((nextBase === "light" && !bgIsLight) || (nextBase === "dark" && bgIsLight)) {
    draft.colors = { ...defaults.colors };
    draft.accent = defaults.accent;
  }
}

export function isCustomThemeSetting(value: string | null | undefined): boolean {
  return (
    typeof value === "string" &&
    value.startsWith(CUSTOM_THEME_PREFIX) &&
    value.length > CUSTOM_THEME_PREFIX.length
  );
}

export function customThemeSlugOf(setting: string): string | null {
  return isCustomThemeSetting(setting) ? setting.slice(CUSTOM_THEME_PREFIX.length) : null;
}

/** Generates a unique lowercase slug for a new custom theme display name. */
export function slugifyThemeName(
  name: string,
  existing: Readonly<Record<string, CustomThemeDefinition>>,
): string {
  const base =
    name
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "-")
      .replace(/^-+|-+$/g, "")
      .slice(0, 32) || "custom-theme";
  if (!Object.prototype.hasOwnProperty.call(existing, base)) {
    return base;
  }
  for (let i = 2; i < 1000; i++) {
    const candidate = `${base.slice(0, 35)}-${i}`;
    if (!Object.prototype.hasOwnProperty.call(existing, candidate)) {
      return candidate;
    }
  }
  return `${base.slice(0, 30)}-${Date.now().toString(36).slice(-6)}`;
}

/** Resolves any theme setting (system/light/dark/palette/custom) into a full editable draft. */
export function resolveThemeDraft(
  setting: string,
  customThemes: Readonly<Record<string, CustomThemeDefinition>>,
  systemPrefersLight = false,
): ResolvedThemeDraft {
  const slug = customThemeSlugOf(setting);
  if (slug && Object.prototype.hasOwnProperty.call(customThemes, slug)) {
    const def = customThemes[slug]!;
    const fallback = def.base === "light" ? DEFAULT_LIGHT_DRAFT : DEFAULT_DARK_DRAFT;
    const tokens = {} as ResolvedThemeDraft["tokens"];
    for (const key of CUSTOM_TOKEN_KEYS) {
      const src = def.tokens?.[key];
      tokens[key] = {
        color: normalizeHexColor(src?.color, fallback.tokens[key].color),
        bold: src?.bold === true,
        italic: src?.italic === true,
      };
    }
    const colors = {} as ResolvedThemeDraft["colors"];
    for (const key of CUSTOM_COLOR_KEYS) {
      colors[key] = normalizeHexColor(def.colors?.[key], fallback.colors[key]);
    }
    return {
      name: def.name || slug,
      base: def.base === "light" ? "light" : "dark",
      highContrast: def.highContrast === true,
      accent: normalizeHexColor(def.accent, fallback.accent),
      tokens,
      colors,
    };
  }

  const effectiveId =
    setting === "high-contrast"
      ? systemPrefersLight
        ? "high-contrast-light"
        : "high-contrast-dark"
      : setting;
  const palette = paletteById(effectiveId);
  if (palette) {
    const editor = paletteEditorColours(palette);
    const roles = paletteRoles(palette);
    const fallback = palette.light ? DEFAULT_LIGHT_DRAFT : DEFAULT_DARK_DRAFT;
    const ruleColor = (token: string, fb: string): string => {
      const found = editor.rules.find((r) => r.token === token);
      return found ? `#${found.foreground.toLowerCase()}` : fb;
    };
    return {
      name: palette.label,
      base: palette.light ? "light" : "dark",
      highContrast: palette.group === "contrast",
      accent: palette.accent.toLowerCase(),
      tokens: {
        keyword: {
          color: ruleColor("keyword", fallback.tokens.keyword.color),
          bold: false,
          italic: false,
        },
        function: {
          color: ruleColor("function", fallback.tokens.function.color),
          bold: false,
          italic: false,
        },
        identifier: {
          color: ruleColor("identifier", fallback.tokens.identifier.color),
          bold: false,
          italic: false,
        },
        type: { color: ruleColor("type", fallback.tokens.type.color), bold: false, italic: false },
        hostName: {
          color: ruleColor("variable.defaultLibrary", fallback.tokens.hostName.color),
          bold: false,
          italic: false,
        },
        constant: {
          color: ruleColor("constant", fallback.tokens.constant.color),
          bold: false,
          italic: false,
        },
        string: {
          color: ruleColor("string", fallback.tokens.string.color),
          bold: false,
          italic: false,
        },
        number: {
          color: ruleColor("number", fallback.tokens.number.color),
          bold: false,
          italic: false,
        },
        comment: {
          color: ruleColor("comment", fallback.tokens.comment.color),
          bold: false,
          italic: true,
        },
        operator: {
          color: ruleColor("operator", fallback.tokens.operator.color),
          bold: false,
          italic: false,
        },
      },
      colors: {
        background: normalizeHexColor(
          editor.colors["editor.background"],
          fallback.colors.background,
        ),
        foreground: normalizeHexColor(
          editor.colors["editor.foreground"],
          fallback.colors.foreground,
        ),
        lineNumber: normalizeHexColor(
          editor.colors["editorLineNumber.foreground"],
          fallback.colors.lineNumber,
        ),
        codeLens: normalizeHexColor(
          editor.colors["editorCodeLens.foreground"],
          fallback.colors.codeLens,
        ),
        cursor: normalizeHexColor(editor.colors["editorCursor.foreground"], fallback.colors.cursor),
        selection: normalizeHexColor(
          editor.colors["editor.selectionBackground"],
          fallback.colors.selection,
        ),
        lineHighlight: normalizeHexColor(
          editor.colors["editor.lineHighlightBackground"],
          fallback.colors.lineHighlight,
        ),
        executionLine: fallback.colors.executionLine,
        breakpoint: fallback.colors.breakpoint,
        indentGuide: normalizeHexColor(
          editor.colors["editorIndentGuide.background1"],
          fallback.colors.indentGuide,
        ),
        indentGuideActive: normalizeHexColor(palette.accent, fallback.colors.indentGuideActive),
        badgeError: roles.badgeError,
        badgeWarn: roles.badgeWarn,
        badgeInfo: roles.badgeInfo,
        badgeDebug: roles.badgeDebug,
        badgeSuccess: roles.badgeSuccess,
        error: roles.error,
        warning: roles.warning,
        info: roles.info,
        success: roles.passed,
        gitAdded: roles.added,
        gitModified: roles.modified,
        gitDeleted: roles.deleted,
        gitConflict: roles.deleted,
        tagTodo: roles.tagTodo,
        tagBug: roles.tagBug,
        tagFixme: roles.tagFixme,
        tagHack: roles.tagHack,
        tagNote: roles.tagNote,
      },
    };
  }

  const useLight = setting === "light" || (setting === "system" && systemPrefersLight);
  const src = useLight ? DEFAULT_LIGHT_DRAFT : DEFAULT_DARK_DRAFT;
  return {
    name: src.name,
    base: src.base,
    highContrast: false,
    accent: src.accent,
    tokens: {
      keyword: { ...src.tokens.keyword },
      function: { ...src.tokens.function },
      identifier: { ...src.tokens.identifier },
      type: { ...src.tokens.type },
      hostName: { ...src.tokens.hostName },
      constant: { ...src.tokens.constant },
      string: { ...src.tokens.string },
      number: { ...src.tokens.number },
      comment: { ...src.tokens.comment },
      operator: { ...src.tokens.operator },
    },
    colors: { ...src.colors },
  };
}

/** Converts an editable draft into the compact persisted CustomThemeDefinition shape. */
export function draftToCustomThemeDefinition(draft: ResolvedThemeDraft): CustomThemeDefinition {
  const tokens: Record<string, CustomTokenStyle> = {};
  for (const key of CUSTOM_TOKEN_KEYS) {
    const t = draft.tokens[key];
    tokens[key] = {
      color: normalizeHexColor(t.color, "#d4d4d4"),
      bold: t.bold,
      italic: t.italic,
    };
  }
  const colors: Record<string, string> = {};
  for (const key of CUSTOM_COLOR_KEYS) {
    colors[key] = normalizeHexColor(draft.colors[key], "#1e1e1e");
  }
  return {
    name: draft.name.trim().slice(0, 60) || "Custom theme",
    base: draft.base === "light" ? "light" : "dark",
    highContrast: draft.highContrast === true,
    accent: normalizeHexColor(draft.accent, "#007acc"),
    tokens,
    colors,
  };
}

function fontStyleOf(style: { bold: boolean; italic: boolean }): string {
  if (style.bold && style.italic) return "bold italic";
  if (style.bold) return "bold";
  if (style.italic) return "italic";
  return "";
}

export function hexToRgba(hex: string, alpha: number): string {
  const clean = normalizeHexColor(hex, "#ffd24a").slice(1);
  const r = Number.parseInt(clean.slice(0, 2), 16);
  const g = Number.parseInt(clean.slice(2, 4), 16);
  const b = Number.parseInt(clean.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

/** Builds Monaco `defineTheme` payload for a custom theme draft. */
export function customThemeEditorData(draft: ResolvedThemeDraft): {
  base: "vs" | "vs-dark";
  inherit: true;
  rules: { token: string; foreground: string; fontStyle?: string }[];
  colors: Record<string, string>;
} {
  const bgIsLight = isLightBackground(draft.colors.background);
  const defaultBg = bgIsLight ? "#ffffff" : "#1e1e1e";
  const usesStandardChrome = !draft.highContrast && draft.colors.background === defaultBg;
  const synthetic: Palette = {
    id: "custom-synthetic",
    label: draft.name,
    group: draft.highContrast ? "contrast" : "color",
    ground: draft.colors.background,
    accent: draft.accent,
    second: draft.accent,
    third: draft.accent,
    ...(bgIsLight ? { light: true } : {}),
  };
  const baseEditorColors: Record<string, string> = usesStandardChrome
    ? bgIsLight
      ? {
          "editorCodeLens.foreground": "#5c5c66",
          "editor.placeholder.foreground": "#6b6b75",
          "editor.inactiveSelectionBackground": "#e5ebf1",
          "editorWidget.background": "#f5f5f7",
          "editorWidget.border": "#d9d9de",
          "editorHoverWidget.background": "#f5f5f7",
          "menu.background": "#ffffff",
          "menu.foreground": "#1b1b1f",
          "menu.border": "#d9d9de",
          "menu.selectionBackground": "#cce8ff",
          "menu.selectionForeground": "#1b1b1f",
          "menu.selectionBorder": "#3178b8",
          "editorActionList.focusBackground": "#cce8ff",
          "editorActionList.focusForeground": "#1b1b1f",
          "list.focusBackground": "#cce8ff",
          "list.focusForeground": "#1b1b1f",
          "scrollbarSlider.background": "#64646466",
          "scrollbarSlider.hoverBackground": "#64646499",
        }
      : {
          "editorCodeLens.foreground": "#9d9d9d",
          "editor.inactiveSelectionBackground": "#3a3d41",
          "editorWidget.background": "#252526",
          "editorWidget.border": "#3c3c3c",
          "editorHoverWidget.background": "#252526",
          "menu.background": "#252526",
          "menu.foreground": "#f0f0f0",
          "menu.border": "#3c3c3c",
          "menu.selectionBackground": "#094771",
          "menu.selectionForeground": "#ffffff",
          "menu.selectionBorder": "#8ac8f5",
          "editorActionList.focusBackground": "#094771",
          "editorActionList.focusForeground": "#ffffff",
          "list.focusBackground": "#094771",
          "list.focusForeground": "#ffffff",
          "scrollbarSlider.background": "#4e4e4e66",
          "scrollbarSlider.hoverBackground": "#5a5a5a99",
        }
    : paletteEditorColours(synthetic).colors;
  const bare = (hex: string): string => normalizeHexColor(hex, "#d4d4d4").slice(1);

  const kwStyle = fontStyleOf(draft.tokens.keyword);
  const fnStyle = fontStyleOf(draft.tokens.function);
  const idStyle = fontStyleOf(draft.tokens.identifier);
  const typeStyle = fontStyleOf(draft.tokens.type);
  const hostStyle = fontStyleOf(draft.tokens.hostName);
  const constStyle = fontStyleOf(draft.tokens.constant);
  const strStyle = fontStyleOf(draft.tokens.string);
  const numStyle = fontStyleOf(draft.tokens.number);
  const cmtStyle = fontStyleOf(draft.tokens.comment);
  const opStyle = fontStyleOf(draft.tokens.operator);

  const rule = (token: string, hex: string, fontStyle: string) =>
    fontStyle.length > 0
      ? { token, foreground: bare(hex), fontStyle }
      : { token, foreground: bare(hex), fontStyle: "" };

  return {
    base: draft.base === "light" ? "vs" : "vs-dark",
    inherit: true,
    rules: [
      rule("comment", draft.tokens.comment.color, cmtStyle),
      rule("comment.annotation", draft.tokens.type.color, cmtStyle || "italic"),
      {
        token: "comment.tag",
        foreground: bare(draft.colors.tagTodo),
        fontStyle: "bold",
      },
      {
        token: "comment.tag.bug",
        foreground: bare(draft.colors.tagBug),
        fontStyle: "bold",
      },
      {
        token: "comment.tag.fixme",
        foreground: bare(draft.colors.tagFixme),
        fontStyle: "bold",
      },
      {
        token: "comment.tag.hack",
        foreground: bare(draft.colors.tagHack),
        fontStyle: "bold",
      },
      {
        token: "comment.tag.note",
        foreground: bare(draft.colors.tagNote),
        fontStyle: "bold",
      },
      rule("keyword", draft.tokens.keyword.color, kwStyle),
      rule("keyword.option", draft.tokens.string.color, ""),
      rule("keyword.continuation", "#808080", ""),
      rule("constant", draft.tokens.constant.color, constStyle),
      rule("type", draft.tokens.type.color, typeStyle),
      rule("class", draft.tokens.type.color, typeStyle),
      rule("enum", draft.tokens.type.color, typeStyle),
      rule("struct", draft.tokens.type.color, typeStyle),
      rule("function", draft.tokens.function.color, fnStyle),
      rule("identifier", draft.tokens.identifier.color, idStyle),
      rule("attribute.name", draft.tokens.identifier.color, idStyle),
      rule("variable.defaultLibrary", draft.tokens.hostName.color, hostStyle),
      rule("enumMember", draft.tokens.hostName.color, hostStyle),
      rule("string", draft.tokens.string.color, strStyle),
      rule("string.escape", draft.tokens.string.color, strStyle),
      rule("number", draft.tokens.number.color, numStyle),
      rule("number.date", draft.tokens.number.color, numStyle),
      rule("operator", draft.tokens.operator.color, opStyle),
      rule("delimiter", draft.tokens.operator.color, opStyle),
      rule("delimiter.angle", draft.tokens.operator.color, opStyle),
    ],
    colors: {
      ...baseEditorColors,
      "editor.background": draft.colors.background,
      "editor.foreground": draft.colors.foreground,
      "editorGutter.background": draft.colors.background,
      "editorLineNumber.foreground": draft.colors.lineNumber,
      "editorLineNumber.activeForeground": draft.colors.foreground,
      "editorCodeLens.foreground": draft.colors.codeLens,
      "editorCursor.foreground": draft.colors.cursor,
      "editor.selectionBackground": draft.colors.selection,
      "editor.lineHighlightBackground": draft.colors.lineHighlight,
      "editor.lineHighlightBorder": "#00000000",
      "editorIndentGuide.background1": draft.colors.indentGuide,
      "editorIndentGuide.activeBackground1": draft.colors.indentGuideActive,
      "editorWhitespace.foreground": draft.colors.indentGuide,
      "editorError.foreground": draft.colors.error,
      "editorWarning.foreground": draft.colors.warning,
      "editorInfo.foreground": draft.colors.info,
    },
  };
}

/** Builds root CSS variables for a custom theme draft so chrome, debug, and editor harmonize. */
export function customThemeCssVariables(draft: ResolvedThemeDraft): Record<string, string> {
  const bgIsLight = isLightBackground(draft.colors.background);
  const defaultBg = bgIsLight ? "#ffffff" : "#1e1e1e";
  const defaultAccent = bgIsLight ? "#005fb8" : "#007acc";
  const usesStandardChrome = !draft.highContrast && draft.colors.background === defaultBg;
  const editorAndDebugVars: Record<string, string> = {
    "--vscode-editor-background": draft.colors.background,
    "--vscode-editor-foreground": draft.colors.foreground,
    "--vscode-editorLineNumber-foreground": draft.colors.lineNumber,
    "--vscode-editorCodeLens-foreground": draft.colors.codeLens,
    "--xl-editor-bg": draft.colors.background,
    "--xl-execution-line-bg": hexToRgba(draft.colors.executionLine, bgIsLight ? 0.28 : 0.2),
    "--xl-execution-line-color": draft.colors.executionLine,
    "--xl-breakpoint-color": draft.colors.breakpoint,
    "--xl-badge-bg": draft.colors.badgeError,
    "--xl-badge-error-bg": draft.colors.badgeError,
    "--xl-badge-error-fg": readableBadgeForeground(draft.colors.badgeError),
    "--xl-badge-warn-bg": draft.colors.badgeWarn,
    "--xl-badge-warn-fg": readableBadgeForeground(draft.colors.badgeWarn),
    "--xl-badge-info-bg": draft.colors.badgeInfo,
    "--xl-badge-info-fg": readableBadgeForeground(draft.colors.badgeInfo),
    "--xl-badge-debug-bg": draft.colors.badgeDebug,
    "--xl-badge-debug-fg": readableBadgeForeground(draft.colors.badgeDebug),
    "--xl-badge-success-bg": draft.colors.badgeSuccess,
    "--xl-badge-success-fg": readableBadgeForeground(draft.colors.badgeSuccess),
    "--vscode-statusBar-debuggingBackground": draft.colors.badgeDebug,
    "--vscode-statusBar-debuggingForeground": readableBadgeForeground(draft.colors.badgeDebug),
    "--vscode-editorError-foreground": draft.colors.error,
    "--vscode-problemsErrorIcon-foreground": draft.colors.error,
    "--vscode-errorForeground": draft.colors.error,
    "--vscode-testing-iconFailed": draft.colors.error,
    "--vscode-testing-message-error-decorationForeground": draft.colors.error,
    "--vscode-editorWarning-foreground": draft.colors.warning,
    "--vscode-problemsWarningIcon-foreground": draft.colors.warning,
    "--vscode-editorInfo-foreground": draft.colors.info,
    "--vscode-problemsInfoIcon-foreground": draft.colors.info,
    "--vscode-charts-blue": draft.colors.info,
    "--vscode-testing-iconPassed": draft.colors.success,
    "--vscode-charts-green": draft.colors.success,
    "--vscode-charts-purple": draft.colors.tagHack,
    "--vscode-gitDecoration-addedResourceForeground": draft.colors.gitAdded,
    "--vscode-gitDecoration-modifiedResourceForeground": draft.colors.gitModified,
    "--vscode-gitDecoration-deletedResourceForeground": draft.colors.gitDeleted,
    "--vscode-gitDecoration-conflictingResourceForeground": draft.colors.gitConflict,
    "--xl-tag-todo": draft.colors.tagTodo,
    "--xl-tag-bug": draft.colors.tagBug,
    "--xl-tag-fixme": draft.colors.tagFixme,
    "--xl-tag-hack": draft.colors.tagHack,
    "--xl-tag-note": draft.colors.tagNote,
  };
  if (usesStandardChrome) {
    // Keep the built-in Dark or Light workbench chrome intact so tweaking a syntax token
    // never shifts sidebars, tabs, or selection backgrounds. Only apply accent overrides
    // if the user explicitly changed UI accent away from the default.
    if (draft.accent !== defaultAccent) {
      const accentVars = paletteVariables({
        id: "custom-accent",
        label: draft.name,
        group: "color",
        ground: defaultBg,
        accent: draft.accent,
        second: draft.accent,
        third: draft.accent,
        ...(bgIsLight ? { light: true } : {}),
      });
      return {
        ...editorAndDebugVars,
        "--vscode-focusBorder": accentVars["--vscode-focusBorder"]!,
        "--vscode-inputOption-activeBorder": accentVars["--vscode-inputOption-activeBorder"]!,
        "--vscode-textLink-foreground": accentVars["--vscode-textLink-foreground"]!,
        "--vscode-button-background": accentVars["--vscode-button-background"]!,
        "--vscode-button-hoverBackground": accentVars["--vscode-button-hoverBackground"]!,
        "--vscode-button-foreground": accentVars["--vscode-button-foreground"]!,
      };
    }
    return editorAndDebugVars;
  }

  const synthetic: Palette = {
    id: "custom-synthetic",
    label: draft.name,
    group: draft.highContrast ? "contrast" : "color",
    ground: draft.colors.background,
    accent: draft.accent,
    second: draft.accent,
    third: draft.accent,
    ...(bgIsLight ? { light: true } : {}),
  };
  return {
    ...paletteVariables(synthetic),
    ...editorAndDebugVars,
  };
}
