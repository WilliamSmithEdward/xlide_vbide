/*
 * The colour themes (#265): each one a ground and three colours, and everything else worked
 * out from those.
 *
 * Light and dark are written out by hand, value by value, in theme.ts and the stylesheet. A
 * dozen more written that way would be a dozen tables nobody could keep readable, so a theme
 * here is four colours and this file derives the rest: the panes' grounds, the edges, the
 * selection, the buttons, and the code's colours. All but one are dark. The stylesheet
 * reads each colour through a variable whose fallback is the dark value, so a theme here is a
 * set of those variables on the root, over the dark surface's rules, or over the light
 * surface's for the one that is light.
 *
 * NOTHING HERE IS TRUSTED TO BE READABLE; IT IS MADE READABLE. A colour that is to be read is
 * passed through `readable`, which moves it away from the ground until it holds its ratio
 * against the nearest ground it can land on: a picked row, not only the pane. Text holds
 * 4.5:1 and an edge that is the control holds 3:1 (WCAG 2.x AA); the two high contrast themes
 * hold 7:1 and 4.5:1, and draw every edge at 3:1. test/palettes.mjs holds every theme to
 * that, so a new one cannot be added unreadable, and it measures the pairs itself, without
 * this function.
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
  readonly group: "color" | "community" | "pair" | "contrast";
  /** The code editor's ground. Everything else is moved away from it to be read. */
  readonly ground: string;
  /** Keywords, the focus ring, links, the picked row, the primary button. */
  readonly accent: string;
  /** Procedure names. */
  readonly second: string;
  /** Types and the host's own names. */
  readonly third: string;
  /** Set on a theme whose ground is light: it stands on the light surface's rules. */
  readonly light?: boolean;
}

/**
 * The Theme setting's value for the high contrast theme that follows Windows' app mode. It is
 * no theme of its own: it comes to one of the two high contrast themes below.
 */
export const CONTRAST_SYSTEM = "high-contrast";

export const PALETTES: readonly Palette[] = [
  {
    id: "dracula",
    label: "Dracula",
    group: "color",
    ground: "#181a24",
    accent: "#bd93f9",
    second: "#50fa7b",
    third: "#8be9fd",
  },
  {
    id: "ember",
    label: "Ember",
    group: "color",
    ground: "#1c1512",
    accent: "#f0915c",
    second: "#f2cc7a",
    third: "#7fb8d8",
  },
  {
    id: "forest",
    label: "Forest",
    group: "color",
    ground: "#121a14",
    accent: "#8fce7e",
    second: "#e6c36a",
    third: "#6fc3c9",
  },
  {
    id: "harbor",
    label: "Harbor",
    group: "color",
    ground: "#0e1b1e",
    accent: "#5fd0d6",
    second: "#f2a97e",
    third: "#b8a6f0",
  },
  {
    id: "midnight",
    label: "Midnight",
    group: "color",
    ground: "#0f1626",
    accent: "#7aa2f7",
    second: "#e0af68",
    third: "#7dcfb6",
  },
  {
    id: "monokai",
    label: "Monokai",
    group: "color",
    ground: "#1b1c19",
    accent: "#f92672",
    second: "#a6e22e",
    third: "#66d9ef",
  },
  {
    id: "nord",
    label: "Nord",
    group: "color",
    ground: "#1c212b",
    accent: "#88c0d0",
    second: "#ebcb8b",
    third: "#81a1c1",
  },
  {
    id: "one-dark",
    label: "One Dark",
    group: "color",
    ground: "#151920",
    accent: "#61afef",
    second: "#e5c07b",
    third: "#56b6c2",
  },
  {
    id: "orchid",
    label: "Orchid",
    group: "color",
    ground: "#1a1420",
    accent: "#c79bf2",
    second: "#f29bc0",
    third: "#7fd1c1",
  },
  {
    id: "royal-blue",
    label: "Royal Blue",
    group: "color",
    ground: "#0b1f3d",
    accent: "#5aa9ff",
    second: "#eef3fa",
    third: "#f08a84",
  },
  {
    id: "solarized-dark",
    label: "Solarized Dark",
    group: "color",
    ground: "#001d26",
    accent: "#268bd2",
    second: "#b58900",
    third: "#2aa198",
  },

  // Popular MIT-licensed open-source community theme presets (#510).
  // Synthesized through XLIDE's own WCAG AA contrast engine (no third-party JSON copied).
  {
    id: "ayu-dark",
    label: "Ayu Dark",
    group: "community",
    ground: "#0d1017",
    accent: "#ff8f40",
    second: "#ffb454",
    third: "#39bae6",
  },
  {
    id: "ayu-light",
    label: "Ayu Light",
    group: "community",
    ground: "#fcfcfc",
    accent: "#fa8d3e",
    second: "#eba400",
    third: "#399ee6",
    light: true,
  },
  {
    id: "ayu-mirage",
    label: "Ayu Mirage",
    group: "community",
    ground: "#1f2430",
    accent: "#ffa759",
    second: "#ffd580",
    third: "#73d0ff",
  },
  {
    id: "catppuccin-latte",
    label: "Catppuccin Latte",
    group: "community",
    ground: "#f4f6fa",
    accent: "#8839ef",
    second: "#1e66f5",
    third: "#df8e1d",
    light: true,
  },
  {
    id: "catppuccin-macchiato",
    label: "Catppuccin Macchiato",
    group: "community",
    ground: "#24273a",
    accent: "#c6a0f6",
    second: "#8aadf4",
    third: "#eed49f",
  },
  {
    id: "catppuccin-mocha",
    label: "Catppuccin Mocha",
    group: "community",
    ground: "#1e1e2e",
    accent: "#cba6f7",
    second: "#89b4fa",
    third: "#f9e2af",
  },
  {
    id: "cobalt-blue",
    label: "Cobalt Blue",
    group: "community",
    ground: "#152e42",
    accent: "#ff9d00",
    second: "#ffc600",
    third: "#ff68b8",
  },
  {
    id: "everforest-dark",
    label: "Everforest Dark",
    group: "community",
    ground: "#272e33",
    accent: "#e67e80",
    second: "#a7c080",
    third: "#dbbc7f",
  },
  {
    id: "everforest-light",
    label: "Everforest Light",
    group: "community",
    ground: "#fdf6e3",
    accent: "#f85552",
    second: "#8da101",
    third: "#dfa000",
    light: true,
  },
  {
    id: "gruvbox-dark",
    label: "Gruvbox Dark",
    group: "community",
    ground: "#282828",
    accent: "#fb4934",
    second: "#b8bb26",
    third: "#fabd2f",
  },
  {
    id: "gruvbox-light",
    label: "Gruvbox Light",
    group: "community",
    ground: "#fbf5e4",
    accent: "#9d0006",
    second: "#79740e",
    third: "#b57614",
    light: true,
  },
  {
    id: "horizon-dark",
    label: "Horizon Dark",
    group: "community",
    ground: "#1c1e26",
    accent: "#e95678",
    second: "#25b2bc",
    third: "#fab795",
  },
  {
    id: "kanagawa-lotus",
    label: "Kanagawa Lotus",
    group: "community",
    ground: "#f8f4e8",
    accent: "#624c83",
    second: "#4d699b",
    third: "#597b75",
    light: true,
  },
  {
    id: "kanagawa-wave",
    label: "Kanagawa Wave",
    group: "community",
    ground: "#1f1f28",
    accent: "#957fb8",
    second: "#7e9cd8",
    third: "#7aa89f",
  },
  {
    id: "material-palenight",
    label: "Material Palenight",
    group: "community",
    ground: "#292d3e",
    accent: "#c792ea",
    second: "#82aaff",
    third: "#ffcb6b",
  },
  {
    id: "night-owl",
    label: "Night Owl",
    group: "community",
    ground: "#011627",
    accent: "#c792ea",
    second: "#82aaff",
    third: "#7fdbca",
  },
  {
    id: "night-owl-light",
    label: "Night Owl Light",
    group: "community",
    ground: "#fbfbfb",
    accent: "#994cc3",
    second: "#4876d6",
    third: "#0c969b",
    light: true,
  },
  {
    id: "one-dark-classic",
    label: "One Dark Classic",
    group: "community",
    ground: "#1d2026",
    accent: "#c678dd",
    second: "#61afef",
    third: "#98c379",
  },
  {
    id: "one-dark-pro",
    label: "One Dark Pro",
    group: "community",
    ground: "#282c34",
    accent: "#c678dd",
    second: "#61afef",
    third: "#e5c07b",
  },
  {
    id: "one-light",
    label: "One Light",
    group: "community",
    ground: "#fafafa",
    accent: "#a626a4",
    second: "#4078f2",
    third: "#c18401",
    light: true,
  },
  {
    id: "poimandres",
    label: "Poimandres",
    group: "community",
    ground: "#1b1e28",
    accent: "#5de4c7",
    second: "#add7ff",
    third: "#e4f0fb",
  },
  {
    id: "primer-dark",
    label: "Primer Dark",
    group: "community",
    ground: "#0d1117",
    accent: "#ff7b72",
    second: "#d2a8ff",
    third: "#79c0ff",
  },
  {
    id: "primer-light",
    label: "Primer Light",
    group: "community",
    ground: "#ffffff",
    accent: "#d62839",
    second: "#8250df",
    third: "#953800",
    light: true,
  },
  {
    id: "rose-pine",
    label: "Rose Pine",
    group: "community",
    ground: "#191724",
    accent: "#eb6f92",
    second: "#ebbcba",
    third: "#9ccfd8",
  },
  {
    id: "rose-pine-dawn",
    label: "Rose Pine Dawn",
    group: "community",
    ground: "#faf4ed",
    accent: "#b4637a",
    second: "#907aa9",
    third: "#286983",
    light: true,
  },
  {
    id: "shades-of-purple",
    label: "Shades of Purple",
    group: "community",
    ground: "#211f40",
    accent: "#ff9d00",
    second: "#fad000",
    third: "#9effff",
  },
  {
    id: "solarized-light",
    label: "Solarized Light",
    group: "community",
    ground: "#fdf6e3",
    accent: "#859900",
    second: "#268bd2",
    third: "#cb4b16",
    light: true,
  },
  {
    id: "synthwave-neon",
    label: "SynthWave Neon",
    group: "community",
    ground: "#262335",
    accent: "#ff7edb",
    second: "#36f9f6",
    third: "#fede5d",
  },
  {
    id: "tokyo-night",
    label: "Tokyo Night",
    group: "community",
    ground: "#1a1b26",
    accent: "#bb9af7",
    second: "#7aa2f7",
    third: "#7dcfff",
  },
  {
    id: "tokyo-night-light",
    label: "Tokyo Night Light",
    group: "community",
    ground: "#f5f6fa",
    accent: "#5a3e8e",
    second: "#2959aa",
    third: "#0f4b6e",
    light: true,
  },
  {
    id: "vesper",
    label: "Vesper",
    group: "community",
    ground: "#101010",
    accent: "#ffc799",
    second: "#99ffe4",
    third: "#a0a0a0",
  },
  {
    id: "winter-blue",
    label: "Winter Blue",
    group: "community",
    ground: "#011627",
    accent: "#c792ea",
    second: "#82aaff",
    third: "#ffcb6b",
  },
  {
    id: "winter-light",
    label: "Winter Light",
    group: "community",
    ground: "#ffffff",
    accent: "#03648a",
    second: "#7e57c2",
    third: "#1b7f79",
    light: true,
  },

  {
    id: "aqua-orange",
    label: "Aqua and Orange",
    group: "pair",
    ground: "#0b2327",
    accent: "#2ec4c6",
    second: "#f58a3c",
    third: "#9fe0d8",
  },
  {
    id: "black-gold",
    label: "Black and Gold",
    group: "pair",
    ground: "#121212",
    accent: "#f5b81c",
    second: "#d8d8d8",
    third: "#e8d08a",
  },
  {
    id: "black-orange",
    label: "Black and Orange",
    group: "pair",
    ground: "#141210",
    accent: "#fb6b1c",
    second: "#f2c17e",
    third: "#d6d6d6",
  },
  {
    id: "black-red",
    label: "Black and Red",
    group: "pair",
    ground: "#141012",
    accent: "#f04852",
    second: "#d8dce2",
    third: "#f0a47a",
  },
  {
    id: "black-silver",
    label: "Black and Silver",
    group: "pair",
    ground: "#111214",
    accent: "#c8d0d8",
    second: "#7fb8e6",
    third: "#e2c779",
  },
  {
    id: "blue-gold",
    label: "Blue and Gold",
    group: "pair",
    ground: "#0c1b36",
    accent: "#4da3ff",
    second: "#ffd13b",
    third: "#8fd8e8",
  },
  {
    id: "blue-red",
    label: "Blue and Red",
    group: "pair",
    ground: "#0d1b33",
    accent: "#5b9bf0",
    second: "#f0605a",
    third: "#c8d4e4",
  },
  {
    id: "blue-silver",
    label: "Blue and Silver",
    group: "pair",
    ground: "#0c1c2e",
    accent: "#3ca4f2",
    second: "#cdd6e0",
    third: "#7dd4f5",
  },
  {
    id: "blue-white",
    label: "Blue and White",
    group: "pair",
    ground: "#0c1933",
    accent: "#4c8ff5",
    second: "#e8eef5",
    third: "#8cc4fa",
  },
  {
    id: "brown-gold",
    label: "Brown and Gold",
    group: "pair",
    ground: "#1e1610",
    accent: "#f5c531",
    second: "#d4a679",
    third: "#8cc4b8",
  },
  {
    id: "brown-orange",
    label: "Brown and Orange",
    group: "pair",
    ground: "#1d1410",
    accent: "#ff6a2b",
    second: "#e8b47c",
    third: "#92c4d4",
  },
  {
    id: "burgundy-gold",
    label: "Burgundy and Gold",
    group: "pair",
    ground: "#240e14",
    accent: "#f5c23b",
    second: "#e87a8c",
    third: "#d8c4a8",
  },
  {
    id: "crimson-silver",
    label: "Crimson and Silver",
    group: "pair",
    ground: "#221012",
    accent: "#f05a65",
    second: "#cdd5de",
    third: "#f0b478",
  },
  {
    id: "forest-white",
    label: "Forest and White",
    group: "pair",
    ground: "#0e2017",
    accent: "#4cd68a",
    second: "#e4eee8",
    third: "#9cd4c8",
  },
  {
    id: "green-gold",
    label: "Green and Gold",
    group: "pair",
    ground: "#10221a",
    accent: "#f2c230",
    second: "#6fbf8a",
    third: "#b5d99c",
  },
  {
    id: "navy-cyan",
    label: "Navy and Cyan",
    group: "pair",
    ground: "#0b1a2e",
    accent: "#52b8f5",
    second: "#f05a60",
    third: "#b8d8f0",
  },
  {
    id: "navy-lime",
    label: "Navy and Lime",
    group: "pair",
    ground: "#0c1c30",
    accent: "#7edc3c",
    second: "#9fb4c8",
    third: "#6fb8f0",
  },
  {
    id: "navy-orange",
    label: "Navy and Orange",
    group: "pair",
    ground: "#0b182b",
    accent: "#ff7a2e",
    second: "#6da8f0",
    third: "#e8c488",
  },
  {
    id: "navy-red",
    label: "Navy and Red",
    group: "pair",
    ground: "#0c172b",
    accent: "#f25c66",
    second: "#6ea8f5",
    third: "#cfd8e6",
  },
  {
    id: "navy-silver",
    label: "Navy and Silver",
    group: "pair",
    ground: "#0b1a2e",
    accent: "#b8c4d0",
    second: "#6fa8e8",
    third: "#8fd0e0",
  },
  {
    id: "pewter-red",
    label: "Pewter and Red",
    group: "pair",
    ground: "#1d1a19",
    accent: "#f24e52",
    second: "#d4c4b2",
    third: "#f59e56",
  },
  {
    id: "powder-blue-gold",
    label: "Powder Blue and Gold",
    group: "pair",
    ground: "#0b1f33",
    accent: "#42b6f5",
    second: "#ffd230",
    third: "#e8f2fa",
  },
  {
    id: "purple-black",
    label: "Purple and Black",
    group: "pair",
    ground: "#181024",
    accent: "#a97af5",
    second: "#d2d8e2",
    third: "#e6b85c",
  },
  {
    id: "purple-gold",
    label: "Purple and Gold",
    group: "pair",
    ground: "#1d1230",
    accent: "#b48cf0",
    second: "#f2c14e",
    third: "#d9b8f5",
  },
  {
    id: "red-gold",
    label: "Red and Gold",
    group: "pair",
    ground: "#24100f",
    accent: "#f0605a",
    second: "#f5c542",
    third: "#f0a878",
  },
  {
    id: "red-white",
    label: "Red and White",
    group: "pair",
    ground: "#241012",
    accent: "#f55058",
    second: "#eef2f6",
    third: "#f5b878",
  },
  {
    id: "sky-blue-black",
    label: "Sky Blue and Black",
    group: "pair",
    ground: "#101417",
    accent: "#2cbce6",
    second: "#d4dce2",
    third: "#78e0d8",
  },
  {
    id: "teal-gold",
    label: "Teal and Gold",
    group: "pair",
    ground: "#0a2024",
    accent: "#2ec4c6",
    second: "#e6b84c",
    third: "#c4d8dc",
  },
  {
    id: "teal-silver",
    label: "Teal and Silver",
    group: "pair",
    ground: "#0a2226",
    accent: "#4fb8b0",
    second: "#b4c2c8",
    third: "#8fd6c8",
  },

  {
    id: "high-contrast-dark",
    label: "High contrast dark",
    group: "contrast",
    ground: "#000000",
    accent: "#6fc3df",
    second: "#ffe066",
    third: "#7ff0b0",
  },
  {
    id: "high-contrast-light",
    label: "High contrast light",
    group: "contrast",
    ground: "#ffffff",
    accent: "#0f4a85",
    second: "#5e2cbc",
    third: "#185e73",
    light: true,
  },
];

/** The high contrast theme for a light Windows, or for a dark one. */
export function contrastPalette(light: boolean): Palette {
  return PALETTES.find(
    (palette) => palette.group === "contrast" && (palette.light === true) === light,
  )!;
}

export function paletteById(id: string | null | undefined): Palette | null {
  return PALETTES.find((palette) => palette.id === id) ?? null;
}

type Rgb = readonly [number, number, number];

const WHITE: Rgb = [255, 255, 255];
const BLACK: Rgb = [0, 0, 0];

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

/**
 * The colour, moved toward `far` only as far as it takes to hold `least` against `ground`:
 * lightened on a dark ground, darkened on a light one.
 */
function readable(colour: Rgb, ground: Rgb, least: number, far: Rgb = WHITE): Rgb {
  const quantizedGround = parse(hex(ground));
  let shown = colour;
  for (let step = 0; step < 80 && ratio(parse(hex(shown)), quantizedGround) < least; step++) {
    shown = mix(shown, far, 0.04);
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
  dangerButton: string;
  warning: string;
  info: string;
  passed: string;
  badgeError: string;
  badgeErrorFg: string;
  badgeWarn: string;
  badgeWarnFg: string;
  badgeInfo: string;
  badgeInfoFg: string;
  badgeDebug: string;
  badgeDebugFg: string;
  badgeSuccess: string;
  badgeSuccessFg: string;
  added: string;
  modified: string;
  deleted: string;
  purple: string;
  tagTodo: string;
  tagBug: string;
  tagFixme: string;
  tagHack: string;
  tagNote: string;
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
  const light = palette.light === true;
  const stark = palette.group === "contrast";
  // The way a colour moves to be read: away from the ground.
  const far = light ? BLACK : WHITE;
  // What a high contrast theme holds text and code to (WCAG 2.x AAA), and its edges.
  const most = (least: number): number => (stark ? Math.max(least, 7) : least);
  const edgeLeast = stark ? 4.5 : 3;

  const ground = parse(palette.ground);
  const accent = parse(palette.accent);
  const second = parse(palette.second);
  const third = parse(palette.third);

  const panel = mix(ground, far, 0.035);
  const tabs = mix(ground, far, 0.06);
  const widget = mix(ground, far, 0.075);
  const hover = mix(ground, accent, 0.12);

  // The picked row: the accent laid into the ground, and held close enough to the ground that
  // the quiet text on it does not have to turn all the way to be read.
  let selection = mix(ground, accent, light ? 0.2 : 0.34);
  for (let amount = 0.32; !light && luminance(selection) > 0.05 && amount > 0.08; amount -= 0.02) {
    selection = mix(ground, accent, amount);
  }

  // What text has to be read against: the ground nearest to it of those it lands on.
  const grounds = [ground, panel, tabs, widget, hover, selection];
  const nearest = grounds.reduce((a, b) =>
    (light ? luminance(b) < luminance(a) : luminance(b) > luminance(a)) ? b : a,
  );
  const read = (colour: Rgb, least = 4.5): Rgb => readable(colour, nearest, most(least), far);

  const text = read(mix(far, accent, stark ? 0 : 0.08), 10);
  const lineHighlight = mix(ground, far, 0.035);
  // White on the button, so the accent is darkened until white holds on it.
  const deep = light ? BLACK : ground;
  const button = (() => {
    let shown = light ? accent : mix(accent, ground, 0.35);
    for (let step = 0; step < 40 && ratio(WHITE, shown) < most(4.6); step++) {
      shown = mix(shown, deep, 0.06);
    }

    return shown;
  })();
  // The status colours and the code's fixed voices start from the surface's own, light or dark.
  const from = (dark: string, onLight: string): Rgb => parse(light ? onLight : dark);

  const dangerButton = (() => {
    let shown = parse(light ? "#b3121a" : "#be1100");
    for (let step = 0; step < 40 && ratio(WHITE, shown) < most(4.6); step++) {
      shown = mix(shown, BLACK, 0.06);
    }
    return shown;
  })();

  const solidBadge = (seedHex: string, preferDarkText = false): { bg: string; fg: string } => {
    const fgRgb = preferDarkText ? parse("#1b1b1f") : WHITE;
    const toward = preferDarkText ? WHITE : BLACK;
    let shown = parse(seedHex);
    for (let step = 0; step < 48 && ratio(fgRgb, shown) < most(4.6); step++) {
      shown = mix(shown, toward, 0.06);
    }
    return { bg: hex(shown), fg: preferDarkText ? "#1b1b1f" : "#ffffff" };
  };

  const warnBadge = solidBadge(light ? "#d9b000" : "#e5c028", true);
  const debugBadge = solidBadge(light ? "#9e3f10" : "#a84718", false);
  const successBadge = solidBadge(light ? "#1f6b26" : "#2e7d32", false);

  return {
    ground: hex(ground),
    panel: hex(panel),
    tabs: hex(tabs),
    widget: hex(widget),
    hover: hex(hover),
    selection: hex(selection),
    selectionText: hex(readable(far, selection, 7, far)),
    editorSelection: hex(mix(ground, accent, 0.3)),
    editorInactiveSelection: hex(mix(ground, accent, 0.16)),
    lineHighlight: hex(lineHighlight),
    guide: hex(mix(ground, far, 0.1)),
    // A high contrast theme draws its edges to be seen: 3:1 where the others only hint.
    border: hex(stark ? readable(mix(ground, far, 0.5), widget, 3, far) : mix(ground, far, 0.2)),
    // An input's edge is the control: 3:1 on the grounds it is drawn on.
    edge: hex(readable(mix(ground, accent, 0.3), widget, edgeLeast, far)),
    text: hex(text),
    muted: hex(read(mix(text, ground, 0.38))),
    lineNumber: hex(readable(mix(text, ground, 0.55), lineHighlight, most(4.5), far)),
    link: hex(read(accent)),
    focus: hex(readable(accent, widget, edgeLeast, far)),
    button: hex(button),
    buttonHover: hex(mix(button, deep, 0.14)),
    buttonText: "#ffffff",
    secondaryButton: hex(mix(ground, far, 0.16)),
    secondaryButtonHover: hex(mix(ground, far, 0.22)),
    // The surface's status colours, each held to the ratio on this ground.
    error: hex(read(from("#f14c4c", "#b3121a"))),
    dangerButton: hex(dangerButton),
    warning: hex(read(from("#cca700", "#7a4f00"))),
    info: hex(read(from("#3794ff", "#005fb8"))),
    passed: hex(read(from("#73c991", "#1f6b26"))),
    badgeError: hex(dangerButton),
    badgeErrorFg: "#ffffff",
    badgeWarn: warnBadge.bg,
    badgeWarnFg: warnBadge.fg,
    badgeInfo: hex(button),
    badgeInfoFg: "#ffffff",
    badgeDebug: debugBadge.bg,
    badgeDebugFg: debugBadge.fg,
    badgeSuccess: successBadge.bg,
    badgeSuccessFg: successBadge.fg,
    added: hex(read(from("#81b88b", "#1f6b26"))),
    modified: hex(read(from("#e2c08d", "#7a4f00"))),
    deleted: hex(read(from("#ee9383", "#b3121a"))),
    purple: hex(read(from("#b180d7", "#6f42c1"))),
    // Comment tag pills sit on a 12% self-tinted wash over the panel ground, so lift to 5.5:1
    // (or 7:1 in high contrast) to keep WCAG AA contrast inside the tinted pill across all themes.
    tagTodo: hex(read(from("#f0a030", "#8f3e00"), 5.5)),
    tagBug: hex(read(from("#ff8282", "#b3121a"), 5.5)),
    tagFixme: hex(read(from("#f3965e", "#9c3100"), 5.5)),
    tagHack: hex(read(from("#d69ad1", "#6b21a8"), 5.5)),
    tagNote: hex(read(from("#4fc1ff", "#0054a6"), 5.5)),
    // The code. Read against the editor's ground and its current-line band, where it is drawn.
    keyword: hex(read(accent, 5)),
    procedure: hex(read(second, 5)),
    type: hex(read(third, 5)),
    constant: hex(read(mix(accent, third, 0.5), 5)),
    hostName: hex(read(mix(third, far, 0.3), 5)),
    identifier: hex(read(mix(text, accent, 0.2), 7)),
    string: hex(read(from("#d9a37c", "#a31515"), 5)),
    escape: hex(read(from("#d7ba7d", "#b06000"), 5)),
    number: hex(read(from("#b5cea8", "#098658"), 5)),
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
    "--vscode-inputValidation-errorBorder": role.dangerButton,
    "--xl-badge-bg": role.dangerButton,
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
    "--vscode-inputOption-activeForeground": role.text,
    "--vscode-inputOption-activeBorder": role.focus,
    "--vscode-dropdown-background": role.widget,
    "--vscode-dropdown-foreground": role.text,
    "--vscode-dropdown-border": role.edge,

    "--vscode-button-background": role.button,
    "--vscode-button-foreground": role.buttonText,
    "--vscode-button-hoverBackground": role.buttonHover,
    "--vscode-badge-background": role.badgeInfo,
    "--vscode-badge-foreground": role.badgeInfoFg,
    "--vscode-statusBar-debuggingBackground": role.badgeDebug,
    "--vscode-statusBar-debuggingForeground": role.badgeDebugFg,
    "--xl-badge-error-bg": role.badgeError,
    "--xl-badge-error-fg": role.badgeErrorFg,
    "--xl-badge-warn-bg": role.badgeWarn,
    "--xl-badge-warn-fg": role.badgeWarnFg,
    "--xl-badge-info-bg": role.badgeInfo,
    "--xl-badge-info-fg": role.badgeInfoFg,
    "--xl-badge-debug-bg": role.badgeDebug,
    "--xl-badge-debug-fg": role.badgeDebugFg,
    "--xl-badge-success-bg": role.badgeSuccess,
    "--xl-badge-success-fg": role.badgeSuccessFg,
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
    "--xl-handler-mark": role.procedure,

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
    // A button on a high contrast ground is told from it by its edge.
    // And its quiet text is dimmed less than the stylesheet's floor for the others.
    ...(palette.group === "contrast"
      ? { "--vscode-button-border": role.focus, "--xl-quiet-opacity": "0.88" }
      : {}),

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
    "--xl-tag-todo": role.tagTodo,
    "--xl-tag-bug": role.tagBug,
    "--xl-tag-fixme": role.tagFixme,
    "--xl-tag-hack": role.tagHack,
    "--xl-tag-note": role.tagNote,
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
  base: "vs" | "vs-dark";
  inherit: true;
  rules: { token: string; foreground: string; fontStyle?: string }[];
  colors: Record<string, string>;
} {
  const role = paletteRoles(palette);
  const bare = (colour: string): string => colour.slice(1);
  return {
    base: palette.light === true ? "vs" : "vs-dark",
    inherit: true,
    rules: [
      { token: "comment", foreground: bare(role.comment), fontStyle: "italic" },
      { token: "comment.annotation", foreground: bare(role.type), fontStyle: "italic" },
      { token: "comment.tag", foreground: bare(role.warning), fontStyle: "bold" },
      { token: "comment.tag.bug", foreground: bare(role.error), fontStyle: "bold" },
      { token: "comment.tag.fixme", foreground: bare(role.warning), fontStyle: "bold" },
      { token: "comment.tag.hack", foreground: bare(role.purple), fontStyle: "bold" },
      { token: "comment.tag.note", foreground: bare(role.info), fontStyle: "bold" },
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
      "editorActionList.focusBackground": role.selection,
      "editorActionList.focusForeground": role.selectionText,
      "list.hoverBackground": role.hover,
      "list.hoverForeground": role.text,
      "list.focusBackground": role.selection,
      "list.focusForeground": role.selectionText,
      focusBorder: role.focus,
      "input.background": role.widget,
      "menu.background": role.widget,
      "menu.foreground": role.text,
      "menu.border": role.border,
      "menu.selectionBackground": role.selection,
      "menu.selectionForeground": role.selectionText,
      "menu.selectionBorder": role.focus,
      "scrollbarSlider.background": "#80808059",
      "scrollbarSlider.hoverBackground": "#a0a0a080",
    },
  };
}
