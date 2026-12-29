/*
 * Synthesizes Properties panel rows for draft (unapplied) UserForm controls directly from the
 * markup document, draft payload, MSForms vocabulary, and live host system colours (#591).
 *
 * Keeps the UserForm Designer's document-first transaction model (Ctrl+Z undoable, applied on
 * Ctrl+S) while letting newly placed, pasted, duplicated, or renamed controls appear and be
 * edited immediately in the Properties pane.
 */

import type { FormMarkupControl, FormMarkupKind, FormMarkupProperty } from "../bridge.js";
import type { SystemColour } from "../colourpicker.js";
import type { ShellProperty } from "../shellTypes.js";

/** MSForms control kinds that expose a user-visible Caption property. */
export const CAPTIONED_CONTROL_KINDS: ReadonlySet<string> = new Set([
  "label",
  "commandbutton",
  "checkbox",
  "optionbutton",
  "togglebutton",
  "frame",
  "page",
  "tab",
]);

/** Child kinds whose geometry is owned by their parent container rather than Left/Top/Width/Height. */
export const NON_GEOMETRY_KINDS: ReadonlySet<string> = new Set(["page", "tab"]);

/** Standard point size ramp matching AddInSession.Properties.cs FontSizes. */
export const DRAFT_FONT_SIZES: readonly string[] = [
  "8",
  "9",
  "10",
  "11",
  "12",
  "14",
  "16",
  "18",
  "20",
  "22",
  "24",
  "28",
  "36",
  "48",
  "72",
];

/**
 * Win32 COLOR_* indices to display names, mirroring Core.Forms.FormMarkup.SystemColourNames so
 * numeric OLE_COLOR defaults like -2147483633 (0x8000000F) resolve to "Button Face".
 */
const SYSTEM_COLOUR_BY_INDEX: Readonly<Record<number, string>> = {
  0: "Scroll Bars",
  1: "Desktop",
  2: "Active Title Bar",
  3: "Inactive Title Bar",
  4: "Menu Bar",
  5: "Window Background",
  6: "Window Frame",
  7: "Menu Text",
  8: "Window Text",
  9: "Active Title Bar Text",
  10: "Active Border",
  11: "Inactive Border",
  12: "Application Workspace",
  13: "Highlight",
  14: "Highlight Text",
  15: "Button Face",
  16: "Button Shadow",
  17: "Disabled Text",
  18: "Button Text",
  19: "Inactive Title Bar Text",
  20: "Button Highlight",
  21: "Button Dark Shadow",
  22: "Button Light Shadow",
  23: "Tooltip Text",
  24: "Tooltip",
  26: "Hot-Tracked Item",
  27: "Gradient Active Title Bar",
  28: "Gradient Inactive Title Bar",
  29: "Menu Highlight",
  30: "Menu Bar Background",
};

const HEADER_MANAGED_PROPS = new Set(["name", "left", "top", "width", "height", "caption"]);

/** Validates a VBA / MSForms control identifier before writing a draft rename. */
export function isValidDraftControlName(name: string): boolean {
  return /^[A-Za-z_][A-Za-z0-9_]{0,39}$/.test(name);
}

/** Formats a numeric geometry coordinate cleanly without trailing decimal zeros. */
function formatNumber(value: number | null | undefined): string {
  if (value === null || value === undefined || !Number.isFinite(value)) {
    return "0";
  }
  const rounded = Math.round(value * 100) / 100;
  return Number.isInteger(rounded) ? String(rounded) : String(rounded);
}

function compactColourKey(name: string): string {
  return name.replace(/[\s-]+/g, "").toLowerCase();
}

function bgrIntToCssHex(bgr: number): string {
  const r = bgr & 0xff;
  const g = (bgr >> 8) & 0xff;
  const b = (bgr >> 16) & 0xff;
  return `#${r.toString(16).padStart(2, "0")}${g.toString(16).padStart(2, "0")}${b.toString(16).padStart(2, "0")}`;
}

function findSystemColour(
  nameOrKey: string,
  systemColours: readonly SystemColour[],
): SystemColour | undefined {
  const wanted = compactColourKey(nameOrKey);
  return systemColours.find(
    (entry) => compactColourKey(entry.name) === wanted || compactColourKey(entry.value) === wanted,
  );
}

/**
 * Resolves any OLE_COLOR representation (`#rrggbb`, `#rgb`, `&H...&`, signed/unsigned decimal,
 * or system colour name with or without spaces) into the Properties panel's display spelling
 * and CSS colour swatch.
 */
export function resolveDraftColour(
  raw: string,
  systemColours: readonly SystemColour[],
): { value: string; swatch?: string } {
  const text = raw.trim();
  if (text.length === 0) {
    return { value: "" };
  }

  if (text.startsWith("#")) {
    const digits = text.slice(1);
    if (/^[0-9a-fA-F]{3}$/.test(digits)) {
      const hex =
        `#${digits[0]}${digits[0]}${digits[1]}${digits[1]}${digits[2]}${digits[2]}`.toLowerCase();
      return { value: hex, swatch: hex };
    }
    if (/^[0-9a-fA-F]{6}$/.test(digits)) {
      const hex = `#${digits.toLowerCase()}`;
      return { value: hex, swatch: hex };
    }
    return { value: text };
  }

  const byName = findSystemColour(text, systemColours);
  if (byName) {
    return { value: byName.name, swatch: byName.css };
  }

  let parsedInt: number | null = null;
  if (/^&[hH][0-9a-fA-F]{1,8}&?$/.test(text)) {
    const hex = text.slice(2).replace(/&$/, "");
    parsedInt = Number.parseInt(hex, 16) | 0;
  } else if (/^-?\d+$/.test(text)) {
    const num = Number(text);
    if (Number.isSafeInteger(num)) {
      parsedInt = num | 0;
    }
  }

  if (parsedInt !== null) {
    if ((parsedInt & 0x80000000) !== 0) {
      const index = parsedInt & 0xff;
      const sysName = SYSTEM_COLOUR_BY_INDEX[index];
      if (sysName) {
        const hostEntry = findSystemColour(sysName, systemColours);
        return hostEntry ? { value: hostEntry.name, swatch: hostEntry.css } : { value: sysName };
      }
      const hex = `&H${(parsedInt >>> 0).toString(16).toUpperCase().padStart(8, "0")}&`;
      return { value: hex };
    }

    const css = bgrIntToCssHex(parsedInt);
    return { value: css, swatch: css };
  }

  // Fallback for known system colour names even when host systemColours has not arrived yet.
  const wantedCompact = compactColourKey(text);
  for (const name of Object.values(SYSTEM_COLOUR_BY_INDEX)) {
    if (compactColourKey(name) === wantedCompact) {
      return { value: name };
    }
  }

  return { value: text };
}

function spellDraftProperty(
  prop: FormMarkupProperty,
  raw: string,
  systemColours: readonly SystemColour[],
): ShellProperty {
  if (prop.members && prop.members.length > 0) {
    const trimmed = raw.trim();
    const byName = prop.members.find((m) => m.name.toLowerCase() === trimmed.toLowerCase());
    let spelled = byName?.name ?? trimmed;
    if (!byName && /^-?\d+$/.test(trimmed)) {
      const numeric = Number(trimmed);
      const byValue = prop.members.find((m) => m.value === numeric);
      if (byValue) {
        spelled = byValue.name;
      }
    }
    return {
      name: prop.name,
      value: spelled,
      writable: true,
      boolean: false,
      options: prop.members.map((m) => m.name),
    };
  }

  if (prop.colour) {
    const resolved = resolveDraftColour(raw, systemColours);
    return {
      name: prop.name,
      value: resolved.value,
      writable: true,
      boolean: false,
      ...(resolved.swatch ? { swatch: resolved.swatch } : {}),
    };
  }

  if (prop.type?.toLowerCase() === "boolean") {
    const lower = raw.trim().toLowerCase();
    const normalized =
      lower === "true" || lower === "-1" || lower === "1"
        ? "True"
        : lower === "false" || lower === "0"
          ? "False"
          : raw;
    return {
      name: prop.name,
      value: normalized,
      writable: true,
      boolean: true,
    };
  }

  const options =
    prop.values && prop.values.length > 0
      ? [...prop.values]
      : prop.name.toLowerCase() === "fontsize"
        ? [...DRAFT_FONT_SIZES]
        : undefined;

  return {
    name: prop.name,
    value: raw,
    writable: true,
    boolean: false,
    ...(options ? { options } : {}),
  };
}

/**
 * Builds the sorted Properties panel rows for a draft (unapplied) control from its markup tag,
 * draft payload row, MSForms vocabulary entry, and host system colours.
 */
export function buildDraftControlProperties(opts: {
  name: string;
  kind: string;
  attributes: readonly { name: string; value: string }[];
  row: FormMarkupControl | null;
  vocabulary: readonly FormMarkupKind[];
  systemColours: readonly SystemColour[];
}): ShellProperty[] {
  const { name, kind, attributes, row, vocabulary, systemColours } = opts;
  const kindLower = kind.toLowerCase();

  const attrByLower = new Map<string, { name: string; value: string }>();
  for (const attr of attributes) {
    attrByLower.set(attr.name.toLowerCase(), attr);
  }

  const entries: ShellProperty[] = [
    { name: "(Name)", value: name, writable: true, boolean: false },
  ];
  const seen = new Set<string>(["(name)", "name"]);

  if (!NON_GEOMETRY_KINDS.has(kindLower)) {
    const geometry: readonly [string, number | null | undefined][] = [
      ["Left", row?.left],
      ["Top", row?.top],
      ["Width", row?.width],
      ["Height", row?.height],
    ];
    for (const [propName, fallback] of geometry) {
      const lower = propName.toLowerCase();
      const attrVal = attrByLower.get(lower)?.value;
      const num =
        attrVal !== undefined && /^-?\d+(?:\.\d+)?$/.test(attrVal.trim())
          ? Number.parseFloat(attrVal.trim())
          : fallback;
      entries.push({
        name: propName,
        value: attrVal !== undefined && num === undefined ? attrVal : formatNumber(num),
        writable: true,
        boolean: false,
      });
      seen.add(lower);
    }
  }

  if (CAPTIONED_CONTROL_KINDS.has(kindLower) || attrByLower.has("caption")) {
    const captionVal = attrByLower.get("caption")?.value ?? row?.caption ?? "";
    entries.push({
      name: "Caption",
      value: captionVal,
      writable: true,
      boolean: false,
    });
    seen.add("caption");
  }

  const vocabKind = vocabulary.find((one) => one.kind.toLowerCase() === kindLower);
  if (vocabKind) {
    for (const prop of vocabKind.properties) {
      const lower = prop.name.toLowerCase();
      if (HEADER_MANAGED_PROPS.has(lower) || seen.has(lower)) {
        continue;
      }
      seen.add(lower);
      const raw = attrByLower.get(lower)?.value ?? prop.default ?? "";
      entries.push(spellDraftProperty(prop, raw, systemColours));
    }
  }

  // Include any extra attributes explicitly written on the tag (e.g. third-party control properties).
  for (const attr of attributes) {
    const lower = attr.name.toLowerCase();
    if (seen.has(lower)) {
      continue;
    }
    seen.add(lower);
    entries.push({
      name: attr.name,
      value: attr.value,
      writable: true,
      boolean: false,
    });
  }

  entries.sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
  return entries;
}
