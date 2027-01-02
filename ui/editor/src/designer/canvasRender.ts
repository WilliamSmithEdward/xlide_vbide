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

/** Scopes Page/Tab children by their owning container so sibling MultiPages never collide. */
function scopedControlKey(row: FormMarkupControl): string {
  const lower = row.name.toLowerCase();
  return row.type === "Page" || row.type === "Tab"
    ? `${(row.parent ?? "").toLowerCase()}\0${lower}`
    : lower;
}

/** Dresses a parsed draft with the last applied projection's display extras, matched by name. */
export function dressDraftPayload(
  draft: FormMarkupDraft,
  applied: FormMarkupPayload | null,
): FormMarkupPayload {
  const wardrobe = new Map((applied?.controls ?? []).map((row) => [scopedControlKey(row), row]));

  const controls = draft.controls.map((row) => {
    const worn = wardrobe.get(scopedControlKey(row));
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
          backStyle: row.backStyle ?? worn.backStyle ?? null,
          borderStyle: row.borderStyle ?? worn.borderStyle ?? null,
          borderColor: row.borderColor ?? worn.borderColor ?? null,
          specialEffect: row.specialEffect ?? worn.specialEffect ?? null,
          textAlign: row.textAlign ?? worn.textAlign ?? null,
          alignment: row.alignment ?? worn.alignment ?? null,
          checked: row.checked ?? worn.checked ?? null,
          enabled: row.enabled ?? worn.enabled ?? null,
          wordWrap: row.wordWrap ?? worn.wordWrap ?? null,
          text: row.text ?? worn.text ?? null,
          passwordChar: row.passwordChar ?? worn.passwordChar ?? null,
          multiLine: row.multiLine ?? worn.multiLine ?? null,
          tabStyle: row.tabStyle ?? worn.tabStyle ?? null,
          tabOrientation: row.tabOrientation ?? worn.tabOrientation ?? null,
          fontUnderline: row.fontUnderline ?? worn.fontUnderline ?? null,
          fontStrikethrough: row.fontStrikethrough ?? worn.fontStrikethrough ?? null,
          orientation: row.orientation ?? worn.orientation ?? null,
          showDropButtonWhen: row.showDropButtonWhen ?? worn.showDropButtonWhen ?? null,
          multiRow: row.multiRow ?? worn.multiRow ?? null,
          accelerator: row.accelerator ?? worn.accelerator ?? null,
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
        buttonFace: draft.form.buttonFace ?? appliedForm?.buttonFace ?? null,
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
  const buttonFace = payload.form?.buttonFace ?? "#f0f0f0";
  form.style.setProperty("--dc-btnface", buttonFace);
  form.style.setProperty("--dc-form-bg", payload.form?.backColor ?? buttonFace);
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
  const activeScopedByName = new Map<string, string>();
  for (const row of rows) {
    const lowerParent = row.parent?.toLowerCase() ?? "";
    let parentKey = "";
    if (lowerParent && names.has(lowerParent)) {
      parentKey =
        row.type !== "Page" && row.type !== "Tab" && activeScopedByName.has(lowerParent)
          ? activeScopedByName.get(lowerParent)!
          : lowerParent;
    }
    const kin = byParent.get(parentKey) ?? [];
    kin.push(row);
    byParent.set(parentKey, kin);
    if (row.type === "Page" || row.type === "Tab") {
      activeScopedByName.set(row.name.toLowerCase(), scopedControlKey(row));
    }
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
  if (row.fontUnderline) {
    box.classList.add("dc-font-underline");
  }
  if (row.fontStrikethrough) {
    box.classList.add("dc-font-strike");
  }
  const transparentBack = row.backStyle === 0;
  if (transparentBack) {
    box.classList.add("dc-transparent");
  } else if (row.backColor) {
    if (row.type === "Image" && !row.picture) {
      // Clear the default empty-Image diagonal X placeholder when a custom BackColor is set.
      box.style.background = row.backColor;
    } else {
      // Use backgroundColor rather than background shorthand so .dc-picture-tile's no-repeat
      // and center positioning are never overridden by inline shorthand resets.
      box.style.backgroundColor = row.backColor;
    }
    if (row.type === "Frame") {
      box.style.setProperty("--dc-frame-bg", row.backColor);
    }
  }
  if (row.enabled === false) {
    box.classList.add("dc-disabled");
  } else if (row.foreColor) {
    box.style.color = row.foreColor;
  }

  if (row.type !== "Frame") {
    applyBorderAndEffect(box, row);
  }
  if (row.wordWrap === true) {
    box.classList.add("dc-wrap");
  } else if (row.wordWrap === false) {
    box.classList.add("dc-clip");
  }
  if (row.textAlign === 1) {
    box.classList.add("dc-text-left");
  } else if (row.textAlign === 2) {
    box.classList.add("dc-text-center");
  } else if (row.textAlign === 3) {
    box.classList.add("dc-text-right");
  }
  if ((row.type === "CheckBox" || row.type === "OptionButton") && row.alignment === 0) {
    box.classList.add("dc-align-left");
  }
  if (
    (row.type === "CheckBox" || row.type === "OptionButton" || row.type === "ToggleButton") &&
    row.checked === true
  ) {
    box.classList.add("dc-checked");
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

      const rule = document.createElement("div");
      rule.className = "dc-frame-rule";
      applyBorderAndEffect(rule, row);

      if (caption.length === 0) {
        box.classList.add("dc-frame-notitle");
        box.appendChild(rule);
      } else {
        const fontScale = row.fontSize && row.fontSize > 8.5 ? row.fontSize / 8 : 1;
        inner.style.top = `${+(FRAME_CLIENT_TOP * fontScale).toFixed(2)}px`;
        rule.style.top = `${+(FRAME_RULE_TOP * fontScale).toFixed(2)}px`;
        box.appendChild(rule);

        const legend = document.createElement("div");
        legend.className = "dc-frame-caption";
        appendCaptionWithAccelerator(legend, caption, row.accelerator);
        box.appendChild(legend);
      }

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
        const own = kin[index];
        const tab = document.createElement("span");
        tab.className =
          "dc-page-tab" +
          (index === open ? " current" : "") +
          (own?.enabled === false ? " dc-disabled" : "");
        appendCaptionWithAccelerator(tab, header, own?.accelerator);
        tab.dataset.tab = String(index);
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
      const tabStyle = row.tabStyle ?? 0;
      const tabOrient = row.tabOrientation ?? 0;

      let strung = PAGE_STRIP_HEIGHT;
      let flank = 0;
      if (row.insideWidth && row.insideHeight && row.width && row.height) {
        flank = Math.max(0, (row.width - row.insideWidth) / 2) * PT;
        strung = Math.max(PAGE_STRIP_HEIGHT, (row.height - row.insideHeight) * PT - flank);
      }

      if (tabStyle === 2) {
        box.classList.add("dc-tabs-none");
      } else {
        if (tabStyle === 1) {
          box.classList.add("dc-tabs-buttons");
        }
        if (row.multiRow) {
          box.classList.add("dc-tabs-multirow");
        }
        if (tabOrient === 1) {
          box.classList.add("dc-tabs-bottom");
          if (!row.multiRow) {
            strip.style.height = `${Math.max(18, strung)}px`;
          }
          edge.style.bottom = `${Math.max(0, strung)}px`;
        } else if (tabOrient === 2 || tabOrient === 3) {
          box.classList.add(tabOrient === 2 ? "dc-tabs-left" : "dc-tabs-right");
          const sideW =
            row.insideWidth && row.width
              ? Math.max(40, Math.round((row.width - row.insideWidth) * PT))
              : 50;
          strip.style.width = `${sideW}px`;
          if (tabOrient === 2) {
            edge.style.left = `${sideW}px`;
          } else {
            edge.style.right = `${sideW}px`;
          }
        } else {
          if (!row.multiRow) {
            strip.style.height = `${Math.max(18, strung)}px`;
          }
          edge.style.top = `${Math.max(0, strung)}px`;
        }
      }

      if (first) {
        const body = document.createElement("div");
        body.className = "dc dc-page-body";
        body.dataset.control = first.name;
        body.dataset.kind = "Page";
        body.title = uiT("ui.vbide.designer.pageTitle", { name: first.name });
        if (tabStyle !== 2) {
          if (tabOrient === 1) {
            body.style.bottom = `${strung}px`;
            if (flank > 0) {
              body.style.left = `${flank}px`;
              body.style.right = `${flank}px`;
            }
          } else if (tabOrient === 2 || tabOrient === 3) {
            const sideW =
              row.insideWidth && row.width
                ? Math.max(40, Math.round((row.width - row.insideWidth) * PT))
                : 50;
            if (tabOrient === 2) {
              body.style.left = `${sideW}px`;
            } else {
              body.style.right = `${sideW}px`;
            }
          } else {
            body.style.top = `${strung}px`;
            body.style.borderTop = `${PAGE_CLIENT_INSET}px solid transparent`;
            if (flank > 0) {
              body.style.left = `${flank}px`;
              body.style.right = `${flank}px`;
              body.style.bottom = `${flank}px`;
            }
          }
        }

        if (first.picture) {
          paintPictureSurface(body, first.picture);
        }

        box.appendChild(body);
        renderInto(body, scopedControlKey(first));
      }
      break;
    }

    case "TextBox": {
      if (row.multiLine) {
        box.classList.add("dc-wrap");
      }
      const shown =
        row.passwordChar && row.text
          ? row.passwordChar.charAt(0).repeat(row.text.length)
          : (row.text ?? "");
      if (shown) {
        box.appendChild(document.createTextNode(shown));
      }
      break;
    }

    case "CheckBox":
    case "OptionButton": {
      const glyph = document.createElement("span");
      glyph.className = row.type === "CheckBox" ? "dc-glyph-box" : "dc-glyph-dot";
      box.appendChild(glyph);
      appendCaptionWithAccelerator(box, caption, row.accelerator, true);
      break;
    }

    case "ComboBox": {
      if (row.text) {
        box.appendChild(document.createTextNode(row.text));
      }
      if (row.showDropButtonWhen === 0) {
        box.classList.add("dc-combo-nodrop");
      } else {
        const arrow = document.createElement("span");
        arrow.className = "dc-drop-arrow";
        box.appendChild(arrow);
      }
      break;
    }

    case "ScrollBar":
    case "SpinButton": {
      // MSForms Orientation: 0 = Vertical, 1 = Horizontal, -1/unspecified = Auto (height >= width).
      const vertical =
        row.orientation === 0
          ? true
          : row.orientation === 1
            ? false
            : (row.height ?? 0) >= (row.width ?? 0);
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
        const isFlexButton = row.type === "CommandButton" || row.type === "ToggleButton";
        appendCaptionWithAccelerator(box, caption, row.accelerator, isFlexButton);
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

/**
 * Appends `caption` into `host`, underlining the first case-insensitive match of MSForms'
 * `Accelerator` key with a `<u>` element. When `wrapInSpan` is true (flex containers with gap
 * or direction), wraps the accelerated run in a single `<span>` so the word never splits into
 * multiple flex items.
 */
function appendCaptionWithAccelerator(
  host: HTMLElement,
  caption: string,
  accelerator?: string | null,
  wrapInSpan = false,
): void {
  const key = accelerator?.charAt(0) ?? "";
  if (!key || !caption) {
    host.appendChild(document.createTextNode(caption));
    return;
  }
  const idx = caption.toLowerCase().indexOf(key.toLowerCase());
  if (idx < 0) {
    host.appendChild(document.createTextNode(caption));
    return;
  }
  const target = wrapInSpan ? document.createElement("span") : host;
  if (idx > 0) {
    target.appendChild(document.createTextNode(caption.slice(0, idx)));
  }
  const u = document.createElement("u");
  u.textContent = caption.charAt(idx);
  target.appendChild(u);
  if (idx + 1 < caption.length) {
    target.appendChild(document.createTextNode(caption.slice(idx + 1)));
  }
  if (wrapInSpan) {
    host.appendChild(target);
  }
}

/** Applies MSForms BorderStyle / BorderColor / SpecialEffect surface parity classes. */
function applyBorderAndEffect(target: HTMLElement, row: FormMarkupControl): void {
  const fx = row.specialEffect;
  if (fx === 1) {
    target.classList.add("dc-fx-raised");
    return;
  }
  if (fx === 2) {
    target.classList.add("dc-fx-sunken");
    return;
  }
  if (fx === 3) {
    target.classList.add("dc-fx-etched");
    return;
  }
  if (fx === 6) {
    target.classList.add("dc-fx-bump");
    return;
  }
  if (row.borderStyle === 1) {
    target.classList.add("dc-border-single");
    if (row.borderColor) {
      target.style.borderColor = row.borderColor;
    }
    return;
  }
  if (fx === 0 && row.borderStyle === 0) {
    target.classList.add("dc-fx-none");
  }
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
  const parentIndex = new Map<number, number>();
  const lastByName = new Map<string, number>();
  let targetIdx = -1;
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i]!;
    if (targetIdx < 0 && row.name.toLowerCase() === name.toLowerCase()) {
      targetIdx = i;
    }
    if (row.parent) {
      const pIdx = lastByName.get(row.parent.toLowerCase());
      if (pIdx !== undefined) {
        parentIndex.set(i, pIdx);
      }
    }
    lastByName.set(row.name.toLowerCase(), i);
  }

  let changed = false;
  let idx: number | undefined = targetIdx >= 0 ? targetIdx : undefined;
  for (let guard = 0; idx !== undefined && guard < 32; guard++) {
    const row = rows[idx]!;
    const pIdx = parentIndex.get(idx);
    const parent = pIdx !== undefined ? rows[pIdx] : undefined;
    if (row.type === "Page" && parent) {
      const key = parent.name.toLowerCase();
      if ((shownPage.get(key) ?? "").toLowerCase() !== row.name.toLowerCase()) {
        shownPage.set(key, row.name);
        changed = true;
      }
    }
    idx = pIdx;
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
