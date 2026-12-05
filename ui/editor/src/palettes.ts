/*
 * The colour themes (#265): each one a ground and three colours, and everything else worked
 * out from those.
 *
 * Light and dark are written out by hand, value by value, in theme.ts and the stylesheet. A
 * dozen more written that way would be a dozen tables nobody could keep readable, so a theme
 * here is four colours and this file derives the rest: the panes' grounds, the edges, the
 * selection, the buttons, and the code's colours. Every one of them is dark. The stylesheet
 * reads each colour through a variable whose fallback is the dark value, so a theme here is a
 * set of those variables on the root, over the dark surface's rules.
 *
 * NOTHING HERE IS TRUSTED TO BE READABLE; IT IS MADE READABLE. A colour that is to be read is
 * passed through `readable`, which lightens it until it holds its ratio against the lightest
 * ground it can land on: a picked row, not only the pane. Text holds 4.5:1 and an edge that is
 * the control holds 3:1 (WCAG 2.x AA). test/palettes.mjs holds every theme to that, so a new
 * one cannot be added unreadable, and it measures the pairs itself, without this function.
 *
 * This file imports nothing, so the test can load it without a browser or the editor.
 */

/** A theme as it is written down: where it sits in the list, and its four colours. */
export interface Palette {
  /** The Theme setting's value. Lower case, letters and hyphens. */
  readonly id: string;
  /** The name in the Theme list. */
  readonly label: string;
  /** Which section of the Theme list it is offered in. */
  readonly group: "color" | "pair";
  /** The code editor's ground. Dark: everything else is lightened from here. */
  readonly ground: string;
  /** Keywords, the focus ring, links, the picked row, the primary button. */
  readonly accent: string;
  /** Procedure names. */
  readonly second: string;
  /** Types and the host's own names. */
  readonly third: string;
}

export const PALETTES: readonly Palette[] = [
  { id: "midnight", label: "Midnight", group: "color", ground: "#0f1626", accent: "#7aa2f7", second: "#e0af68", third: "#7dcfb6" },
  { id: "forest", label: "Forest", group: "color", ground: "#121a14", accent: "#8fce7e", second: "#e6c36a", third: "#6fc3c9" },
  { id: "ember", label: "Ember", group: "color", ground: "#1c1512", accent: "#f0915c", second: "#f2cc7a", third: "#7fb8d8" },
  { id: "orchid", label: "Orchid", group: "color", ground: "#1a1420", accent: "#c79bf2", second: "#f29bc0", third: "#7fd1c1" },
  { id: "harbor", label: "Harbor", group: "color", ground: "#0e1b1e", accent: "#5fd0d6", second: "#f2a97e", third: "#b8a6f0" },

  { id: "navy-silver", label: "Navy and Silver", group: "pair", ground: "#0b1a2e", accent: "#b8c4d0", second: "#6fa8e8", third: "#8fd0e0" },
  { id: "green-gold", label: "Green and Gold", group: "pair", ground: "#10221a", accent: "#f2c230", second: "#6fbf8a", third: "#b5d99c" },
  { id: "red-gold", label: "Red and Gold", group: "pair", ground: "#24100f", accent: "#f0605a", second: "#f5c542", third: "#f0a878" },
  { id: "black-gold", label: "Black and Gold", group: "pair", ground: "#121212", accent: "#f5b81c", second: "#d8d8d8", third: "#e8d08a" },
  { id: "teal-silver", label: "Teal and Silver", group: "pair", ground: "#0a2226", accent: "#4fb8b0", second: "#b4c2c8", third: "#8fd6c8" },
  { id: "purple-gold", label: "Purple and Gold", group: "pair", ground: "#1d1230", accent: "#b48cf0", second: "#f2c14e", third: "#d9b8f5" },
  { id: "aqua-orange", label: "Aqua and Orange", group: "pair", ground: "#0b2327", accent: "#2ec4c6", second: "#f58a3c", third: "#9fe0d8" },
  { id: "navy-lime", label: "Navy and Lime", group: "pair", ground: "#0c1c30", accent: "#7edc3c", second: "#9fb4c8", third: "#6fb8f0" },
  { id: "blue-red", label: "Blue and Red", group: "pair", ground: "#0d1b33", accent: "#5b9bf0", second: "#f0605a", third: "#c8d4e4" },
  { id: "royal-blue", label: "Royal Blue", group: "pair", ground: "#0b1f3d", accent: "#5aa9ff", second: "#eef3fa", third: "#f08a84" },
];

export function paletteById(id: string | null | undefined): Palette | null {
  return PALETTES.find((palette) => palette.id === id) ?? null;
}

type Rgb = readonly [number, number, number];

const WHITE: Rgb = [255, 255, 255];

function parse(hex: string): Rgb {
  const value = Number.parseInt(hex.slice(1), 16);
  return [(value >> 16) & 255, (value >> 8) & 255, value & 255];
}

function hex(colour: Rgb): string {
  return `#${colour.map((channel) => Math.round(channel).toString(16).padStart(2, "0")).join("")}`;
}

/** `amount` of `b` into `a`: 0 is a, 1 is b. */
function mix(a: Rgb, b: Rgb, amount: number): Rgb {
  return [0, 1, 2].map((i) => a[i]! + (b[i]! - a[i]!) * amount) as unknown as Rgb;
}

function luminance(colour: Rgb): number {
  const [r, g, b] = colour.map((channel) => {
    const unit = channel / 255;
    return unit <= 0.03928 ? unit / 12.92 : ((unit + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
}

function ratio(a: Rgb, b: Rgb): number {
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (light! + 0.05) / (dark! + 0.05);
}

/** The colour, lightened only as far as it takes to hold `least` against `ground`. */
function readable(colour: Rgb, ground: Rgb, least: number): Rgb {
  let shown = colour;
  for (let step = 0; step < 50 && ratio(shown, ground) < least; step++) {
    shown = mix(shown, WHITE, 0.04);
  }

  return shown;
}

/** Every colour a theme comes to, by the part it plays. */
export interface PaletteRoles {
  ground: string;
  panel: string;
  tabs: string;
  widget: string;
  hover: string;
  selection: string;
  selectionText: string;
  editorSelection: string;
  editorInactiveSelection: string;
  lineHighlight: string;
  guide: string;
  border: string;
  edge: string;
  text: string;
  muted: string;
  lineNumber: string;
  link: string;
  focus: string;
  button: string;
  buttonHover: string;
  buttonText: string;
  secondaryButton: string;
  secondaryButtonHover: string;
  error: string;
  warning: string;
  info: string;
  passed: string;
  added: string;
  modified: string;
  deleted: string;
  purple: string;
  keyword: string;
  procedure: string;
  type: string;
  constant: string;
  hostName: string;
  identifier: string;
  string: string;
  escape: string;
  number: string;
  comment: string;
  quiet: string;
}

export function paletteRoles(palette: Palette): PaletteRoles {
  const ground = parse(palette.ground);
  const accent = parse(palette.accent);
  const second = parse(palette.second);
  const third = parse(palette.third);

  const panel = mix(ground, WHITE, 0.035);
  const tabs = mix(ground, WHITE, 0.06);
  const widget = mix(ground, WHITE, 0.075);
  const hover = mix(ground, accent, 0.12);

  // The picked row: the accent laid into the ground, and held dark enough that the quiet text
  // on it does not have to turn white to be read.
  let selection = mix(ground, accent, 0.34);
  for (let amount = 0.32; luminance(selection) > 0.05 && amount > 0.08; amount -= 0.02) {
    selection = mix(ground, accent, amount);
  }

  // What text has to be read against: the lightest ground it lands on.
  const grounds = [ground, panel, tabs, widget, hover, selection];
  const lightest = grounds.reduce((a, b) => (luminance(b) > luminance(a) ? b : a));
  const read = (colour: Rgb, least = 4.5): Rgb => readable(colour, lightest, least);

  const text = read(mix(WHITE, accent, 0.08), 10);
  const button = (() => {
    // White on the button, so the accent is darkened until white holds on it.
    let shown = mix(accent, ground, 0.35);
    for (let step = 0; step < 40 && ratio(WHITE, shown) < 4.6; step++) {
      shown = mix(shown, ground, 0.06);
    }

    return shown;
  })();

  return {
    ground: hex(ground),
    panel: hex(panel),
    tabs: hex(tabs),
    widget: hex(widget),
    hover: hex(hover),
    selection: hex(selection),
    selectionText: hex(readable(WHITE, selection, 7)),
    editorSelection: hex(mix(ground, accent, 0.3)),
    editorInactiveSelection: hex(mix(ground, accent, 0.16)),
    lineHighlight: hex(mix(ground, WHITE, 0.035)),
    guide: hex(mix(ground, WHITE, 0.1)),
    border: hex(mix(ground, WHITE, 0.2)),
    // An input's edge is the control: 3:1 on the grounds it is drawn on.
    edge: hex(readable(mix(ground, accent, 0.3), widget, 3)),
    text: hex(text),
    muted: hex(read(mix(text, ground, 0.38))),
    lineNumber: hex(readable(mix(text, ground, 0.55), mix(ground, WHITE, 0.035), 4.5)),
    link: hex(read(accent)),
    focus: hex(readable(accent, widget, 3)),
    button: hex(button),
    buttonHover: hex(mix(button, ground, 0.14)),
    buttonText: "#ffffff",
    secondaryButton: hex(mix(ground, WHITE, 0.16)),
    secondaryButtonHover: hex(mix(ground, WHITE, 0.22)),
    // The dark surface's status colours, each held to the ratio on this ground.
    error: hex(read(parse("#f14c4c"))),
    warning: hex(read(parse("#cca700"))),
    info: hex(read(parse("#3794ff"))),
    passed: hex(read(parse("#73c991"))),
    added: hex(read(parse("#81b88b"))),
    modified: hex(read(parse("#e2c08d"))),
    deleted: hex(read(parse("#ee9383"))),
    purple: hex(read(parse("#b180d7"))),
    // The code. Read against the editor's ground and its current-line band, where it is drawn.
    keyword: hex(read(accent, 5)),
    procedure: hex(read(second, 5)),
    type: hex(read(third, 5)),
    constant: hex(read(mix(accent, third, 0.5), 5)),
    hostName: hex(read(mix(third, WHITE, 0.3), 5)),
    identifier: hex(read(mix(text, accent, 0.2), 7)),
    string: hex(read(parse("#d9a37c"), 5)),
    escape: hex(read(parse("#d7ba7d"), 5)),
    number: hex(read(parse("#b5cea8"), 5)),
    comment: hex(read(mix(text, ground, 0.5))),
    quiet: hex(read(mix(text, ground, 0.5))),
  };
}

/**
 * The variables a theme puts on the root. The names are the ones the stylesheet reads; a name
 * left out keeps the dark surface's fallback, which is a translucent grey that sits on any dark
 * ground.
 */
export function paletteVariables(palette: Palette): Record<string, string> {
  const role = paletteRoles(palette);
  return {
    "--vscode-foreground": role.text,
    "--vscode-editor-foreground": role.text,
    "--vscode-editor-background": role.ground,
    "--vscode-descriptionForeground": role.muted,
    "--vscode-errorForeground": role.error,
    "--vscode-textLink-foreground": role.link,
    "--vscode-focusBorder": role.focus,
    "--vscode-editorLineNumber-foreground": role.lineNumber,
    "--vscode-editorGhostText-foreground": role.quiet,

    "--vscode-sideBar-background": role.panel,
    "--vscode-panel-background": role.panel,
    "--vscode-panel-border": role.border,
    "--vscode-editorGroup-border": role.border,
    "--vscode-editorGroupHeader-tabsBackground": role.tabs,

    "--vscode-list-hoverBackground": role.hover,
    "--vscode-list-activeSelectionBackground": role.selection,
    "--vscode-list-activeSelectionForeground": role.selectionText,
    "--vscode-list-inactiveSelectionBackground": role.hover,

    "--vscode-input-background": role.widget,
    "--vscode-input-foreground": role.text,
    "--vscode-input-border": role.edge,
    "--vscode-inputOption-activeBackground": role.hover,
    "--vscode-inputOption-activeBorder": role.focus,
    "--vscode-dropdown-background": role.widget,
    "--vscode-dropdown-foreground": role.text,
    "--vscode-dropdown-border": role.edge,

    "--vscode-button-background": role.button,
    "--vscode-button-foreground": role.buttonText,
    "--vscode-button-hoverBackground": role.buttonHover,
    "--vscode-button-secondaryBackground": role.secondaryButton,
    "--vscode-button-secondaryForeground": role.text,
    "--vscode-button-secondaryHoverBackground": role.secondaryButtonHover,
    "--vscode-progressBar-background": role.focus,

    "--vscode-editorWidget-background": role.widget,
    "--vscode-editorWidget-border": role.border,
    "--vscode-editorHoverWidget-background": role.widget,

    "--xl-editor-bg": role.ground,
    "--xl-border": role.edge,
    "--xl-accent": role.button,

    "--vscode-menu-background": role.widget,
    "--vscode-menu-foreground": role.text,
    "--vscode-menu-border": role.border,
    "--vscode-menu-separatorBackground": role.border,
    "--vscode-menu-selectionBackground": role.selection,
    "--vscode-menu-selectionForeground": role.selectionText,
    // The same again under names of the theme's own. The stylesheet's menu rules set the
    // --vscode-menu-* names on the menu elements, where a value on the root does not reach.
    "--xl-menu-ground": role.widget,
    "--xl-menu-text": role.text,
    "--xl-menu-edge": role.border,
    "--xl-menu-selection": role.selection,
    "--xl-menu-selection-text": role.selectionText,
    "--xl-menu-ring": role.focus,

    "--vscode-editorError-foreground": role.error,
    "--vscode-editorWarning-foreground": role.warning,
    "--vscode-editorInfo-foreground": role.info,
    "--vscode-problemsErrorIcon-foreground": role.error,
    "--vscode-problemsWarningIcon-foreground": role.warning,
    "--vscode-problemsInfoIcon-foreground": role.info,
    "--vscode-testing-iconPassed": role.passed,
    "--vscode-testing-iconFailed": role.error,
    "--vscode-testing-message-error-decorationForeground": role.error,
    "--vscode-gitDecoration-addedResourceForeground": role.added,
    "--vscode-gitDecoration-modifiedResourceForeground": role.modified,
    "--vscode-gitDecoration-deletedResourceForeground": role.deleted,
    "--vscode-gitDecoration-renamedResourceForeground": role.passed,
    "--vscode-gitDecoration-conflictingResourceForeground": role.deleted,
    "--vscode-charts-blue": role.info,
    "--vscode-charts-green": role.passed,
    "--vscode-charts-purple": role.purple,
  };
}

/** The code editor's name for a theme here. */
export function paletteEditorTheme(palette: Palette): string {
  return `xlide-${palette.id}`;
}

/**
 * The code editor's side of a theme, as the data `defineTheme` takes. The token names are the
 * ones theme.ts colours for light and dark, so a module is coloured by the same distinctions
 * in every theme.
 */
export function paletteEditorColours(palette: Palette): {
  base: "vs-dark";
  inherit: true;
  rules: { token: string; foreground: string; fontStyle?: string }[];
  colors: Record<string, string>;
} {
  const role = paletteRoles(palette);
  const bare = (colour: string): string => colour.slice(1);
  return {
    base: "vs-dark",
    inherit: true,
    rules: [
      { token: "comment", foreground: bare(role.comment), fontStyle: "italic" },
      { token: "keyword", foreground: bare(role.keyword) },
      { token: "keyword.option", foreground: bare(role.string) },
      { token: "keyword.continuation", foreground: bare(role.quiet) },
      { token: "constant", foreground: bare(role.constant) },
      { token: "type", foreground: bare(role.type) },
      { token: "function", foreground: bare(role.procedure) },
      { token: "identifier", foreground: bare(role.identifier) },
      { token: "string", foreground: bare(role.string) },
      { token: "string.escape", foreground: bare(role.escape) },
      { token: "number", foreground: bare(role.number) },
      { token: "number.date", foreground: bare(role.number) },
      { token: "operator", foreground: bare(role.text) },
      { token: "delimiter", foreground: bare(role.text) },
      { token: "class", foreground: bare(role.type) },
      { token: "enum", foreground: bare(role.type) },
      { token: "struct", foreground: bare(role.type) },
      { token: "variable.defaultLibrary", foreground: bare(role.hostName) },
      { token: "enumMember", foreground: bare(role.hostName) },
      { token: "attribute.name", foreground: bare(role.identifier) },
      { token: "delimiter.angle", foreground: bare(role.quiet) },
    ],
    colors: {
      "editor.background": role.ground,
      "editor.foreground": role.text,
      "editorLineNumber.foreground": role.lineNumber,
      "editorLineNumber.activeForeground": role.text,
      "editorCodeLens.foreground": role.muted,
      "editorCursor.foreground": role.link,
      "editor.placeholder.foreground": role.muted,
      "editor.selectionBackground": role.editorSelection,
      "editor.inactiveSelectionBackground": role.editorInactiveSelection,
      "editor.lineHighlightBackground": role.lineHighlight,
      "editor.lineHighlightBorder": "#00000000",
      "editorGutter.background": role.ground,
      "editorIndentGuide.background1": role.guide,
      "editorWhitespace.foreground": role.guide,
      "editorWidget.background": role.widget,
      "editorWidget.border": role.border,
      "editorHoverWidget.background": role.widget,
      "editorSuggestWidget.background": role.widget,
      "editorSuggestWidget.selectedBackground": role.selection,
      "editorSuggestWidget.selectedForeground": role.selectionText,
      "list.hoverBackground": role.hover,
      "focusBorder": role.focus,
      "input.background": role.widget,
      "menu.background": role.widget,
      "menu.foreground": role.text,
      "menu.border": role.border,
      "menu.selectionBackground": role.selection,
      "menu.selectionForeground": role.selectionText,
      "scrollbarSlider.background": "#80808059",
      "scrollbarSlider.hoverBackground": "#a0a0a080",
    },
  };
}
