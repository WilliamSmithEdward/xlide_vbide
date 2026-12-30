/*
 * Canvas DOM rendering, draft payload dressing, zoom calculation, selection overlays,
 * bounds readout, and canvas snapshot inspection for the form designer.
 */

import type { FormMarkupControl, FormMarkupDraft, FormMarkupPayload } from "../bridge.js";
import {
  FRAME_CLIENT_TOP,
  FRAME_RULE_TOP,
  KNOWN_TYPES,
  PAGE_CLIENT_INSET,
  PAGE_STRIP_HEIGHT,
  PT,
  type Box,
} from "../designerTypes.js";
import {
  dressWithPicture,
  paintPictureSurface,
  pictureLayer,
  SURFACE_PICTURE_TYPES,
  type PictureLayer,
} from "../formpicture.js";
import { uiT } from "../i18n.js";
import { currentSettings, interfaceScale } from "../settings.js";
import { inPoints } from "./geometry.js";

/** Dresses a parsed draft with the last applied projection's display extras, matched by name. */
export function dressDraftPayload(
  draft: FormMarkupDraft,
  applied: FormMarkupPayload | null,
): FormMarkupPayload {
  const wardrobe = new Map((applied?.controls ?? []).map((row) => [row.name.toLowerCase(), row]));

  const controls = draft.controls.map((row) => {
    const worn = wardrobe.get(row.name.toLowerCase());
    return worn
      ? {
          ...row,
          fontName: row.fontName ?? worn.fontName ?? null,
          fontSize: row.fontSize ?? worn.fontSize ?? null,
          fontBold: row.fontBold ?? worn.fontBold ?? null,
          fontItalic: row.fontItalic ?? worn.fontItalic ?? null,
          backColor: row.backColor ?? worn.backColor ?? null,
          foreColor: row.foreColor ?? worn.foreColor ?? null,
          insideWidth: worn.insideWidth ?? null,
          insideHeight: worn.insideHeight ?? null,
          tabs: row.tabs ?? worn.tabs ?? null,
          tabIndex: row.tabIndex ?? worn.tabIndex ?? null,
          tabStop: row.tabStop ?? worn.tabStop ?? null,
          picture: row.picture ?? worn.picture ?? null,
        }
      : row;
  });

  const appliedForm = applied?.form ?? null;
  const sameSize =
    appliedForm !== null &&
    draft.form !== null &&
    appliedForm.width === draft.form.width &&
    appliedForm.height === draft.form.height;
  const form = draft.form
    ? {
        ...draft.form,
        backColor: draft.form.backColor ?? appliedForm?.backColor ?? null,
        foreColor: draft.form.foreColor ?? appliedForm?.foreColor ?? null,
        insideWidth: sameSize ? (appliedForm?.insideWidth ?? null) : null,
        insideHeight: sameSize ? (appliedForm?.insideHeight ?? null) : null,
        picture: appliedForm?.picture ?? null,
      }
    : appliedForm;

  return { markup: null, reason: null, form, controls };
}

/**
 * Renders the form and its control tree into `canvasScroll`.
 * Returns the form's background picture layer (if any) so the grid can compose over it.
 */
export function renderFormCanvas(opts: {
  canvasScroll: HTMLElement;
  moduleName: string;
  payload: FormMarkupPayload;
  openTabOf: (row: FormMarkupControl, pages: FormMarkupControl[], count: number) => number;
}): PictureLayer | null {
  const { canvasScroll, moduleName, payload, openTabOf } = opts;
  canvasScroll.replaceChildren();

  const form = document.createElement("div");
  form.className = "dc-form";
  form.style.width = `${Math.max(60, payload.form?.width ?? 240) * PT}px`;
  form.style.height = `${Math.max(40, payload.form?.height ?? 180) * PT}px`;
  if (payload.form?.backColor) {
    form.style.background = payload.form.backColor;
  }
  if (payload.form?.foreColor) {
    form.style.color = payload.form.foreColor;
  }

  const titlebar = document.createElement("div");
  titlebar.className = "dc-form-title";
  const titleText = document.createElement("span");
  titleText.className = "dc-form-title-text";
  titleText.textContent = payload.form?.caption ?? moduleName;
  const titleClose = document.createElement("span");
  titleClose.className = "dc-form-close";
  titleClose.textContent = "×";
  titlebar.append(titleText, titleClose);
  form.appendChild(titlebar);

  const client = document.createElement("div");
  client.className = "dc-form-client";
  const outer = payload.form;
  if (outer?.insideWidth && outer?.insideHeight && outer.width && outer.height) {
    const side = Math.max(0, (outer.width - outer.insideWidth) / 2) * PT;
    const top = Math.max(0, (outer.height - outer.insideHeight) * PT - side);
    client.style.left = `${side}px`;
    client.style.right = `${side}px`;
    client.style.bottom = `${side}px`;
    client.style.top = `${top}px`;
    titlebar.style.height = `${top}px`;
    form.classList.add("chromed");

    const ground = payload.form?.backColor;
    if (ground) {
      form.style.background = `color-mix(in srgb, ${ground} 78%, var(--sf-color-tint))`;
      client.style.background = ground;
    } else {
      form.classList.add("ringed");
    }
  }
  const formGround = payload.form?.picture ? pictureLayer(payload.form.picture) : null;

  form.appendChild(client);

  const rows = payload.controls ?? [];
  const byParent = new Map<string, FormMarkupControl[]>();
  const names = new Set(rows.map((row) => row.name.toLowerCase()));
  for (const row of rows) {
    const parent =
      row.parent && names.has(row.parent.toLowerCase()) ? row.parent.toLowerCase() : "";
    const kin = byParent.get(parent) ?? [];
    kin.push(row);
    byParent.set(parent, kin);
  }

  const renderInto = (host: HTMLElement, parentKey: string): void => {
    for (const row of byParent.get(parentKey) ?? []) {
      host.appendChild(renderFormControl(row, byParent, renderInto, openTabOf));
    }
  };
  renderInto(client, "");

  const stage = document.createElement("div");
  stage.className = "dc-stage";
  stage.appendChild(form);
  canvasScroll.appendChild(stage);

  return formGround;
}

/** Renders a single MSForms control and its nested children. */
export function renderFormControl(
  row: FormMarkupControl,
  byParent: Map<string, FormMarkupControl[]>,
  renderInto: (host: HTMLElement, parentKey: string) => void,
  openTabOf: (row: FormMarkupControl, pages: FormMarkupControl[], count: number) => number,
): HTMLElement {
  const box = document.createElement("div");
  box.className = `dc dc-${row.type}`;
  box.style.left = `${(row.left ?? 0) * PT}px`;
  box.style.top = `${(row.top ?? 0) * PT}px`;
  box.style.width = `${Math.max(4, row.width ?? 24) * PT}px`;
  box.style.height = `${Math.max(4, row.height ?? 12) * PT}px`;
  box.title = `${row.name} (${row.type})`;
  box.dataset.control = row.name;
  box.dataset.kind = row.type;

  if (row.fontName) {
    box.style.fontFamily = `"${row.fontName}", Tahoma, sans-serif`;
  }
  if (row.fontSize) {
    box.style.fontSize = `${row.fontSize * PT}px`;
  }
  if (row.fontBold) {
    box.classList.add("dc-font-bold");
  }
  if (row.fontItalic) {
    box.classList.add("dc-font-italic");
  }
  if (row.backColor && row.type !== "Label") {
    box.style.background = row.backColor;
  }
  if (row.foreColor) {
    box.style.color = row.foreColor;
  }

  const caption = row.caption ?? "";

  switch (row.type) {
    case "Frame": {
      const inner = document.createElement("div");
      inner.className = "dc-frame-client";
      if (row.insideWidth && row.insideHeight && row.width && row.height) {
        const side = Math.max(0, (row.width - row.insideWidth) / 2) * PT;
        inner.style.left = `${side}px`;
        inner.style.right = `${side}px`;
        inner.style.bottom = `${side}px`;
      }

      inner.style.top = `${FRAME_CLIENT_TOP}px`;

      const rule = document.createElement("div");
      rule.className = "dc-frame-rule";
      rule.style.top = `${FRAME_RULE_TOP}px`;
      box.appendChild(rule);

      const legend = document.createElement("div");
      legend.className = "dc-frame-caption";
      legend.textContent = caption;
      box.appendChild(legend);

      if (row.picture) {
        paintPictureSurface(inner, row.picture);
      }

      box.appendChild(inner);
      renderInto(inner, row.name.toLowerCase());
      break;
    }

    case "MultiPage":
    case "TabStrip": {
      const edge = document.createElement("div");
      edge.className = "dc-page-rule";
      box.appendChild(edge);

      const strip = document.createElement("div");
      strip.className = "dc-page-strip";
      strip.dataset.container = row.name;
      strip.dataset.kind = row.type;
      const kin = byParent.get(row.name.toLowerCase()) ?? [];
      const pages = kin.filter((one) => one.type !== "Tab");
      const headers = kin.length > 0 ? kin.map((one) => one.caption ?? one.name) : (row.tabs ?? []);

      const open = openTabOf(row, pages, headers.length);
      for (const [index, header] of headers.entries()) {
        const tab = document.createElement("span");
        tab.className = "dc-page-tab" + (index === open ? " current" : "");
        tab.textContent = header;
        tab.dataset.tab = String(index);
        const own = kin[index];
        if (own) {
          tab.dataset.name = own.name;
          if (row.type !== "TabStrip") {
            tab.dataset.page = own.name;
          }
        }
        strip.appendChild(tab);
      }
      box.appendChild(strip);

      const first = row.type === "TabStrip" ? undefined : pages[open];

      let strung = PAGE_STRIP_HEIGHT;
      let flank = 0;
      if (row.insideWidth && row.insideHeight && row.width && row.height) {
        flank = Math.max(0, (row.width - row.insideWidth) / 2) * PT;
        strung = Math.max(PAGE_STRIP_HEIGHT, (row.height - row.insideHeight) * PT - flank);
      }

      edge.style.top = `${Math.max(0, strung)}px`;

      if (first) {
        const body = document.createElement("div");
        body.className = "dc dc-page-body";
        body.dataset.control = first.name;
        body.dataset.kind = "Page";
        body.title = uiT("ui.vbide.designer.pageTitle", { name: first.name });
        body.style.top = `${strung}px`;
        body.style.borderTop = `${PAGE_CLIENT_INSET}px solid transparent`;
        if (flank > 0) {
          body.style.left = `${flank}px`;
          body.style.right = `${flank}px`;
          body.style.bottom = `${flank}px`;
        }

        if (first.picture) {
          paintPictureSurface(body, first.picture);
        }

        box.appendChild(body);
        renderInto(body, first.name.toLowerCase());
      }
      break;
    }

    case "CheckBox":
    case "OptionButton": {
      const glyph = document.createElement("span");
      glyph.className = row.type === "CheckBox" ? "dc-glyph-box" : "dc-glyph-dot";
      box.appendChild(glyph);
      box.appendChild(document.createTextNode(caption));
      break;
    }

    case "ComboBox": {
      const arrow = document.createElement("span");
      arrow.className = "dc-drop-arrow";
      box.appendChild(arrow);
      break;
    }

    case "ScrollBar":
    case "SpinButton": {
      const vertical = (row.height ?? 0) >= (row.width ?? 0);
      box.classList.add(vertical ? "dc-axis-v" : "dc-axis-h");
      const startCap = document.createElement("span");
      startCap.className = "dc-arrow dc-arrow-start";
      const endCap = document.createElement("span");
      endCap.className = "dc-arrow dc-arrow-end";
      box.append(startCap, endCap);
      break;
    }

    case "Image": {
      if (row.picture) {
        paintPictureSurface(box, row.picture);
      }

      break;
    }

    default:
      if (caption) {
        box.appendChild(document.createTextNode(caption));
      }
      break;
  }

  if (row.picture && !SURFACE_PICTURE_TYPES.has(row.type)) {
    dressWithPicture(box, row.picture);
  }

  if (!KNOWN_TYPES.has(row.type)) {
    box.classList.add("dc-foreign");
    if (!caption) {
      box.textContent = row.type;
    }
  }

  return box;
}

/** Paints the current zoom onto the form and its stage wrapper, and updates the zoom button. */
export function applyCanvasZoom(
  canvasScroll: HTMLElement,
  zoom: number,
  drawnZoom: number,
  zoomButton: HTMLButtonElement,
): void {
  const form = canvasScroll.querySelector<HTMLElement>(".dc-form");
  const stage = canvasScroll.querySelector<HTMLElement>(".dc-stage");
  if (!form || !stage) {
    return;
  }

  form.style.transform = drawnZoom === 1 ? "" : `scale(${drawnZoom})`;
  stage.style.width = `${form.offsetWidth * drawnZoom}px`;
  stage.style.height = `${form.offsetHeight * drawnZoom}px`;
  zoomButton.textContent = `${Math.round(zoom * 100)}%`;
}

/** Computes a zoom factor that fits the whole form inside `canvasScroll`. */
export function computeFitZoom(canvasScroll: HTMLElement, form: HTMLElement): number {
  const room = canvasScroll.getBoundingClientRect();
  const margin = 48 + 16;
  const wide = (room.width - margin) / Math.max(1, form.offsetWidth);
  const tall = (room.height - margin) / Math.max(1, form.offsetHeight);
  return Math.max(0.25, Math.min(2, Math.min(wide, tall) * interfaceScale(currentSettings())));
}

/** Formats the bounds readout text for the current selection or live drag box. */
export function formatBoundsReadout(
  name: string | null,
  extrasCount: number,
  box: Box | null,
): string {
  if (name === null) {
    return "";
  }

  if (extrasCount > 0) {
    return `${extrasCount + 1} selected`;
  }

  if (!box) {
    return "";
  }

  const label = name === "" ? "Form" : name;
  return name === ""
    ? `${label}: ${Math.round(box.width)} × ${Math.round(box.height)}`
    : `${label}: ${Math.round(box.left)}, ${Math.round(box.top)} · ${Math.round(box.width)} × ${Math.round(box.height)}`;
}

/** Draws selection outlines and resize handles for the primary selection and group extras. */
export function dressCanvasSelection(opts: {
  canvasScroll: HTMLElement;
  selectedName: string | null;
  extras: ReadonlySet<string>;
  boundsReadout: HTMLSpanElement;
  elementFor: (name: string) => HTMLElement | null;
  updateBoundsReadout: () => void;
}): void {
  const { canvasScroll, selectedName, extras, boundsReadout, elementFor, updateBoundsReadout } =
    opts;

  for (const dressed of canvasScroll.querySelectorAll(".dc-selection")) {
    dressed.remove();
  }
  for (const marked of canvasScroll.querySelectorAll(".dc-selected")) {
    marked.classList.remove("dc-selected");
  }

  for (const extra of extras) {
    const element = elementFor(extra);
    if (!element) {
      continue;
    }

    const mark = document.createElement("div");
    mark.className = "dc-selection dc-selection-extra";
    mark.style.left = element.style.left;
    mark.style.top = element.style.top;
    mark.style.width = element.style.width;
    mark.style.height = element.style.height;
    element.insertAdjacentElement("afterend", mark);
    element.classList.add("dc-selected");
  }

  if (selectedName === null) {
    boundsReadout.textContent = "";
    return;
  }

  updateBoundsReadout();

  const target =
    selectedName === ""
      ? canvasScroll.querySelector<HTMLElement>(".dc-form")
      : canvasScroll.querySelector<HTMLElement>(`.dc[data-control="${CSS.escape(selectedName)}"]`);
  if (!target) {
    return;
  }

  const overlay = document.createElement("div");
  overlay.className = "dc-selection";

  const page = target.dataset.kind === "Page";
  if (!page) {
    for (const spot of ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) {
      const handle = document.createElement("span");
      handle.className = `dc-handle dc-handle-${spot}`;
      handle.dataset.edge = spot;
      overlay.appendChild(handle);
    }
  }

  if (selectedName === "" || page) {
    overlay.classList.add(page ? "dc-selection-page" : "dc-selection-form");
    target.appendChild(overlay);
  } else {
    overlay.style.left = target.style.left;
    overlay.style.top = target.style.top;
    overlay.style.width = target.style.width;
    overlay.style.height = target.style.height;
    target.insertAdjacentElement("afterend", overlay);
    target.classList.add("dc-selected");
  }
}

/** Reads every picture currently rendered on the canvas for snapshot inspection. */
export function readPicturesDrawn(
  canvasScroll: HTMLElement,
): { name: string; bytes: number; where: string }[] {
  const drawn: { name: string; bytes: number; where: string }[] = [];

  const surfaces = canvasScroll.querySelectorAll<HTMLElement>(
    ".dc-form-client, .dc-frame-client, .dc-page-body, .dc",
  );
  for (const element of surfaces) {
    const source = element.style.backgroundImage;
    if (!source.startsWith("url(")) {
      continue;
    }

    drawn.push({
      name: element.classList.contains("dc-form-client")
        ? ""
        : (element.dataset.control ?? element.closest<HTMLElement>(".dc")?.dataset.control ?? ""),
      bytes: source.length,
      where: `${element.style.backgroundSize} ${element.style.backgroundPosition}`.trim(),
    });
  }

  for (const image of canvasScroll.querySelectorAll<HTMLImageElement>("img.dc-picture")) {
    const box = image.closest<HTMLElement>(".dc");
    drawn.push({
      name: box?.dataset.control ?? "",
      bytes: image.src.length,
      where: `${box?.style.flexDirection ?? ""} ${box?.style.alignItems ?? ""}`.trim(),
    });
  }

  return drawn;
}

/** Return type of `DesignerView.canvasSnapshot()`. */
export interface CanvasSnapshot {
  draft: boolean;
  dirty: boolean;
  undoable: boolean;
  selected: string | null;
  markupLine: number;
  markupColumn: number;
  markupBlock: { from: number; to: number } | null;
  group: string[];
  controls: { name: string; left: number; top: number; width: number; height: number }[];
  containers: { name: string; kind: string; tabs: string[]; open: number; page: string }[];
  pictures: { name: string; bytes: number; where: string }[];
}

/** Resolves the active tab index for a MultiPage or TabStrip from view state maps. */
export function resolveOpenTabIndex(
  row: FormMarkupControl,
  pages: FormMarkupControl[],
  count: number,
  shownPage: ReadonlyMap<string, string>,
  shownTab: ReadonlyMap<string, number>,
): number {
  const key = row.name.toLowerCase();
  if (row.type === "TabStrip") {
    return Math.min(Math.max(0, shownTab.get(key) ?? 0), Math.max(0, count - 1));
  }

  const wanted = (shownPage.get(key) ?? "").toLowerCase();
  return Math.max(
    0,
    pages.findIndex((page) => page.name.toLowerCase() === wanted),
  );
}

/** Opens ancestor MultiPage pages enclosing `name` in `shownPage`; returns whether any changed. */
export function openPagesForControl(
  payload: FormMarkupPayload | null,
  shownPage: Map<string, string>,
  name: string,
): boolean {
  const rows = payload?.controls ?? [];
  const byName = new Map(rows.map((row) => [row.name.toLowerCase(), row]));

  let changed = false;
  let row = byName.get(name.toLowerCase());
  for (let guard = 0; row && guard < 32; guard++) {
    const parent = row.parent ? byName.get(row.parent.toLowerCase()) : undefined;
    if (row.type === "Page" && parent) {
      const key = parent.name.toLowerCase();
      if ((shownPage.get(key) ?? "").toLowerCase() !== row.name.toLowerCase()) {
        shownPage.set(key, row.name);
        changed = true;
      }
    }

    row = parent;
  }

  return changed;
}

/** Reads the currently open Page/Tab name of a container off the rendered canvas DOM. */
export function readOpenChildName(canvasScroll: HTMLElement, container: string): string {
  const strip = [...canvasScroll.querySelectorAll<HTMLElement>(".dc-page-strip")].find(
    (one) => (one.dataset.container ?? "").toLowerCase() === container.toLowerCase(),
  );
  return strip?.querySelector<HTMLElement>(".dc-page-tab.current")?.dataset.name ?? "";
}

/** Builds the diagnostic canvas snapshot used by the harness and debug surface. */
export function buildCanvasSnapshot(opts: {
  canvasScroll: HTMLElement;
  draft: boolean;
  dirty: boolean;
  undoable: boolean;
  selected: string | null;
  markupLine: number;
  markupColumn?: number;
  markupBlock: { from: number; to: number } | null;
  group: string[];
}): CanvasSnapshot {
  const {
    canvasScroll,
    draft,
    dirty,
    undoable,
    selected,
    markupLine,
    markupColumn = 0,
    markupBlock,
    group,
  } = opts;
  return {
    containers: [...canvasScroll.querySelectorAll<HTMLElement>(".dc-page-strip")].map((strip) => {
      const tabs = [...strip.querySelectorAll<HTMLElement>(".dc-page-tab")];
      const open = tabs.findIndex((tab) => tab.classList.contains("current"));
      return {
        name: strip.dataset.container ?? "",
        kind: strip.dataset.kind ?? "",
        tabs: tabs.map((tab) => tab.textContent ?? ""),
        open,
        page: tabs[open]?.dataset.page ?? "",
      };
    }),
    draft,
    dirty,
    undoable,
    selected,
    markupLine,
    markupColumn,
    markupBlock,
    group,
    controls: [...canvasScroll.querySelectorAll<HTMLElement>(".dc")].map((el) => ({
      name: el.dataset.control ?? "",
      ...inPoints({
        left: Number.parseFloat(el.style.left || "0"),
        top: Number.parseFloat(el.style.top || "0"),
        width: el.offsetWidth,
        height: el.offsetHeight,
      }),
    })),
    pictures: readPicturesDrawn(canvasScroll),
  };
}
