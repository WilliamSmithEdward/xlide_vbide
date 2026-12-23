import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  CONTRAST_SYSTEM,
  PALETTES,
  contrastPalette,
  paletteById,
  paletteEditorColours,
  paletteEditorTheme,
  paletteVariables,
} from "./palettes.js";
import {
  customThemeCssVariables,
  customThemeEditorData,
  customThemeSlugOf,
  isLightBackground,
  resolveThemeDraft,
  type CustomThemeDefinition,
  type ResolvedThemeDraft,
} from "./customthemes.js";
import { currentSettings, isThemeSetting, type ThemeSetting } from "./settings.js";

export { isThemeSetting, type ThemeSetting };

export const THEME_DARK = "xlide-dark";
export const THEME_LIGHT = "xlide-light";
const THEME_PREVIEW = "xlide-theme-preview";

/** A code editor theme's name: light, dark, or a colour theme's (`xlide-<id>`, #265). */
export type XlideTheme = string;

// Token rules are keyed on the scopes emitted by the VBA Monarch tokenizer. The `.vba`
// postfix is dropped so the same rule covers any future language that reuses the scope.
//
// The colours are the ones the companion editor's grammar renders as: keywords in one voice,
// declared and called names in another, types a third, the language's own values a fourth,
// ordinary identifiers a fifth. A module should read identically in the two products.
const darkRules: monaco.editor.ITokenThemeRule[] = [
  { token: "comment", foreground: "6a9955", fontStyle: "italic" },
  { token: "comment.annotation", foreground: "4ec9b8", fontStyle: "italic" },
  { token: "comment.tag", foreground: "f0a030", fontStyle: "bold" },
  { token: "comment.tag.bug", foreground: "f46b6b", fontStyle: "bold" },
  { token: "comment.tag.fixme", foreground: "e8834a", fontStyle: "bold" },
  { token: "comment.tag.hack", foreground: "c586c0", fontStyle: "bold" },
  { token: "comment.tag.note", foreground: "4fc1ff", fontStyle: "bold" },
  { token: "keyword", foreground: "c586c0" },
  { token: "keyword.option", foreground: "ce9178" },
  { token: "keyword.continuation", foreground: "808080" },
  { token: "constant", foreground: "569cd6" },
  { token: "type", foreground: "4ec9b8" },
  { token: "function", foreground: "dcdcaa" },
  { token: "identifier", foreground: "9cdcfe" },
  { token: "string", foreground: "ce9178" },
  { token: "string.escape", foreground: "d7ba7d" },
  { token: "number", foreground: "b5cea8" },
  { token: "number.date", foreground: "b5cea8" },
  { token: "operator", foreground: "d4d4d4" },
  { token: "delimiter", foreground: "d4d4d4" },
  // Semantic tokens land in the same table, matched as type-then-modifiers joined by dots. The
  // three type kinds share the grammar's type colour, which is deliberate: the distinction the
  // analysis adds is that these ARE types, and a module that reads differently in the two
  // products would be the drift this file exists to prevent.
  { token: "class", foreground: "4ec9b8" },
  { token: "enum", foreground: "4ec9b8" },
  { token: "struct", foreground: "4ec9b8" },
  // A host global, tinted away from an ordinary identifier rather than shouted about.
  { token: "variable.defaultLibrary", foreground: "4fc1ff" },
  // A resolved host constant (xlide_vscode#35), in the same host-known voice: the companion
  // renders semantic enumMember this colour too, so xlUp and xlLandscape read as ONE family
  // in both products - and the language's own vb* constants keep their separate blue.
  { token: "enumMember", foreground: "4fc1ff" },
  // The form markup's attributes. The table had no rule for these at all, so every attribute
  // name in a tagged document painted as plain foreground however the tokenizer labelled it.
  { token: "attribute.name", foreground: "9cdcfe" },
  { token: "delimiter.angle", foreground: "808080" },
];

const lightRules: monaco.editor.ITokenThemeRule[] = [
  { token: "comment", foreground: "008000", fontStyle: "italic" },
  { token: "comment.annotation", foreground: "267f99", fontStyle: "italic" },
  { token: "comment.tag", foreground: "a14700", fontStyle: "bold" },
  { token: "comment.tag.bug", foreground: "c62828", fontStyle: "bold" },
  { token: "comment.tag.fixme", foreground: "b83b00", fontStyle: "bold" },
  { token: "comment.tag.hack", foreground: "7e22ce", fontStyle: "bold" },
  { token: "comment.tag.note", foreground: "005fb8", fontStyle: "bold" },
  { token: "keyword", foreground: "af00db" },
  { token: "keyword.option", foreground: "a31515" },
  { token: "keyword.continuation", foreground: "808080" },
  { token: "constant", foreground: "0000ff" },
  { token: "type", foreground: "267f99" },
  { token: "function", foreground: "795e26" },
  { token: "identifier", foreground: "001080" },
  { token: "string", foreground: "a31515" },
  { token: "string.escape", foreground: "b06000" },
  { token: "number", foreground: "098658" },
  { token: "number.date", foreground: "098658" },
  { token: "operator", foreground: "1b1b1f" },
  { token: "delimiter", foreground: "1b1b1f" },
  { token: "class", foreground: "267f99" },
  { token: "enum", foreground: "267f99" },
  { token: "struct", foreground: "267f99" },
  { token: "variable.defaultLibrary", foreground: "0070c1" },
  { token: "enumMember", foreground: "0070c1" },
  { token: "attribute.name", foreground: "001080" },
  { token: "delimiter.angle", foreground: "808080" },
];

const darkTheme: monaco.editor.IStandaloneThemeData = {
  base: "vs-dark",
  inherit: true,
  rules: darkRules,
  colors: {
    "editor.background": "#1e1e1e",
    "editor.foreground": "#d4d4d4",
    "editorLineNumber.foreground": "#6e7681",
    "editorLineNumber.activeForeground": "#c6c6c6",
    // The lenses above procedures: quieter than code, and still text. 6.2:1 on the ground.
    "editorCodeLens.foreground": "#9d9d9d",
    "editorCursor.foreground": "#d4d4d4",
    "editor.selectionBackground": "#264f78",
    "editor.inactiveSelectionBackground": "#3a3d41",
    "editor.lineHighlightBackground": "#242424",
    "editor.lineHighlightBorder": "#00000000",
    "editorGutter.background": "#1e1e1e",
    "editorIndentGuide.background1": "#2f2f2f",
    "editorWhitespace.foreground": "#3b3b3b",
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
  },
};

const lightTheme: monaco.editor.IStandaloneThemeData = {
  base: "vs",
  inherit: true,
  rules: lightRules,
  colors: {
    "editor.background": "#ffffff",
    "editor.foreground": "#1b1b1f",
    // 5.2:1 on white. The first light value (#9a9aa6) was 2.7:1, below what text needs (#114).
    "editorLineNumber.foreground": "#6b6b75",
    "editorLineNumber.activeForeground": "#3b3b42",
    // The lenses above procedures. Monaco's light default is #919191, 3.2:1 on white; this is
    // the description grey the rest of the light surface uses, 6.6:1.
    "editorCodeLens.foreground": "#5c5c66",
    "editorCursor.foreground": "#1b1b1f",
    // The Immediate entry line's hint. Monaco's light default is rgba(0,0,0,0.47), 3.6:1 (#114).
    "editor.placeholder.foreground": "#6b6b75",
    "editor.selectionBackground": "#add6ff",
    "editor.inactiveSelectionBackground": "#e5ebf1",
    "editor.lineHighlightBackground": "#f3f3f5",
    "editor.lineHighlightBorder": "#00000000",
    "editorGutter.background": "#ffffff",
    "editorIndentGuide.background1": "#e4e4e8",
    "editorWhitespace.foreground": "#d6d6dc",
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
  },
};

export function defineThemes(): void {
  monaco.editor.defineTheme(THEME_DARK, darkTheme);
  monaco.editor.defineTheme(THEME_LIGHT, lightTheme);
  for (const palette of PALETTES) {
    monaco.editor.defineTheme(paletteEditorTheme(palette), paletteEditorColours(palette));
  }
}

/** Registers (or refreshes) every user-defined custom theme with Monaco (#473). */
export function defineCustomThemes(
  customThemes: Readonly<Record<string, CustomThemeDefinition>> = currentSettings().customThemes,
): void {
  for (const slug of Object.keys(customThemes)) {
    const draft = resolveThemeDraft(`custom:${slug}`, customThemes);
    monaco.editor.defineTheme(`xlide-custom-${slug}`, customThemeEditorData(draft));
  }
}

/**
 * Applies a live preview of an unsaved custom theme draft to both Monaco and the root CSS
 * variables while editing in the Theme Editor modal (#473).
 */
export function applyPreviewTheme(draft: ResolvedThemeDraft): void {
  lastCustomSignature = null;
  monaco.editor.defineTheme(THEME_PREVIEW, customThemeEditorData(draft));
  monaco.editor.setTheme(THEME_PREVIEW);
  applyRootVariables(
    isLightBackground(draft.colors.background) ? "light" : "dark",
    "custom-preview",
    customThemeCssVariables(draft),
  );
}

// Dark is the default: only an explicit light preference flips it, so a browser or host that
// reports no preference lands on xlide-dark.
export function preferredTheme(): XlideTheme {
  const light = globalThis.matchMedia?.("(prefers-color-scheme: light)").matches === true;
  return light ? THEME_LIGHT : THEME_DARK;
}

export function watchPreferredTheme(onChange: (theme: XlideTheme) => void): void {
  const query = globalThis.matchMedia?.("(prefers-color-scheme: light)");
  query?.addEventListener("change", (event) => {
    onChange(event.matches ? THEME_LIGHT : THEME_DARK);
  });
}

/**
 * The theme a setting comes to: "system" and "high-contrast" ask Windows, through the page's
 * colour scheme.
 */
export function effectiveTheme(
  setting: ThemeSetting,
  customThemes: Readonly<Record<string, CustomThemeDefinition>> = currentSettings().customThemes,
): XlideTheme {
  const customSlug = customThemeSlugOf(setting);
  if (customSlug && Object.prototype.hasOwnProperty.call(customThemes, customSlug)) {
    return `xlide-custom-${customSlug}`;
  }

  const palette =
    setting === CONTRAST_SYSTEM
      ? contrastPalette(preferredTheme() === THEME_LIGHT)
      : paletteById(setting);
  if (palette) {
    return paletteEditorTheme(palette);
  }

  return setting === "light" ? THEME_LIGHT : setting === "dark" ? THEME_DARK : preferredTheme();
}

/**
 * What a theme is called outside the code editor: "light", "dark", a colour theme's id, or
 * `"custom:<slug>"`. It is what the host is told and what the Object Browser's page is told in turn.
 */
export function themeName(theme: XlideTheme): string {
  if (theme.startsWith("xlide-custom-")) {
    return `custom:${theme.slice("xlide-custom-".length)}`;
  }
  return theme === THEME_LIGHT
    ? "light"
    : theme === THEME_DARK
      ? "dark"
      : theme.replace(/^xlide-/, "");
}

/** Whether a theme is a light one: Light, a light colour theme, or a light-base custom theme. */
export function themeIsLight(
  theme: XlideTheme,
  customThemes: Readonly<Record<string, CustomThemeDefinition>> = currentSettings().customThemes,
): boolean {
  const name = themeName(theme);
  const customSlug = customThemeSlugOf(name);
  if (customSlug && Object.prototype.hasOwnProperty.call(customThemes, customSlug)) {
    return customThemes[customSlug]!.base === "light";
  }
  return theme === THEME_LIGHT || paletteById(name)?.light === true;
}

/** A colour or custom theme's ground, for the title bar the host dresses; null for light and dark. */
export function themeGround(
  theme: XlideTheme,
  customThemes: Readonly<Record<string, CustomThemeDefinition>> = currentSettings().customThemes,
): string | null {
  const name = themeName(theme);
  const customSlug = customThemeSlugOf(name);
  if (customSlug && Object.prototype.hasOwnProperty.call(customThemes, customSlug)) {
    return resolveThemeDraft(name, customThemes).colors.background;
  }
  return paletteById(name)?.ground ?? null;
}

/** The variables the last colour or custom theme put on the root, so the next one can take them off. */
let paletteVariablesShown: string[] = [];
let lastCustomSignature: string | null = null;

function applyRootVariables(
  mode: "light" | "dark",
  paletteTag: string | null,
  variables: Record<string, string> | null,
): void {
  const root = document.documentElement;
  root.dataset.theme = mode;
  for (const variable of paletteVariablesShown) {
    root.style.removeProperty(variable);
  }
  paletteVariablesShown = [];
  if (paletteTag && variables) {
    root.dataset.palette = paletteTag;
    for (const [variable, value] of Object.entries(variables)) {
      root.style.setProperty(variable, value);
      paletteVariablesShown.push(variable);
    }
  } else {
    delete root.dataset.palette;
  }
}

/**
 * Puts a theme on the whole document, not only the code editor: `data-theme` on the root is what
 * the stylesheet's light surface keys on, so the frame, panes and dialogs change with the text.
 * A colour or custom theme applies its CSS variables on the root and sets `data-palette`.
 * Answers whether that changed anything.
 */
export function showTheme(
  theme: XlideTheme,
  customThemes: Readonly<Record<string, CustomThemeDefinition>> = currentSettings().customThemes,
): boolean {
  const id = themeName(theme);
  const customSlug = customThemeSlugOf(id);
  const root = document.documentElement;

  if (customSlug && Object.prototype.hasOwnProperty.call(customThemes, customSlug)) {
    const draft = resolveThemeDraft(id, customThemes);
    const sig = JSON.stringify(draft);
    const mode = isLightBackground(draft.colors.background) ? "light" : "dark";
    if (root.dataset.theme === mode && root.dataset.palette === id && lastCustomSignature === sig) {
      return false;
    }
    lastCustomSignature = sig;
    applyRootVariables(mode, id, customThemeCssVariables(draft));
    return true;
  }

  const palette = paletteById(id);
  const name = themeIsLight(theme, customThemes) ? "light" : "dark";
  if (
    root.dataset.theme === name &&
    (root.dataset.palette ?? null) === (palette?.id ?? null) &&
    lastCustomSignature === null
  ) {
    return false;
  }

  lastCustomSignature = null;
  applyRootVariables(name, palette?.id ?? null, palette ? paletteVariables(palette) : null);
  return true;
}
