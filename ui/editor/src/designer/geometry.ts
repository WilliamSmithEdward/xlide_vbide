/*
 * Canvas geometry, snapping, alignment guides, box painting, and grid rendering
 * for the form designer.
 */

import {
  ALIGN_REACH,
  MIN_CONTROL,
  MIN_FORM,
  PT,
  type Box,
  type CanvasDrag,
  type Guide,
  type HeaderLine,
} from "../designerTypes.js";
import type { PictureLayer } from "../formpicture.js";
import { currentSettings } from "../settings.js";

/** Converts a CSS-pixel box to points. */
export function inPoints(box: Box): Box {
  return {
    left: box.left / PT,
    top: box.top / PT,
    width: box.width / PT,
    height: box.height / PT,
  };
}

/**
 * Where a gesture starts from: the document's own numbers when the line spells them,
 * and the picture's only where it does not, so arithmetic stays right even when the
 * canvas is a parse behind.
 */
export function baseBox(header: HeaderLine, element: HTMLElement): Box {
  const painted = inPoints({
    left: Number.parseFloat(element.style.left || "0"),
    top: Number.parseFloat(element.style.top || "0"),
    width: element.offsetWidth,
    height: element.offsetHeight,
  });
  return {
    left: header.at?.left ?? painted.left,
    top: header.at?.top ?? painted.top,
    width: header.size?.width ?? painted.width,
    height: header.size?.height ?? painted.height,
  };
}

/**
 * The floor a gesture works on, in points: the inside of the box that holds this thing,
 * or null for the form itself, which is held by the canvas and may grow as it likes.
 */
export function roomForElement(element: HTMLElement): { width: number; height: number } | null {
  const host = element.classList.contains("dc-form") ? null : element.parentElement;
  return host ? { width: host.clientWidth / PT, height: host.clientHeight / PT } : null;
}

/**
 * The inside of a container, in points, for a drop that has no element to measure yet.
 * A Frame draws a `.dc-frame-client` within its own rectangle; a Page is its own client.
 */
export function roomOfContainer(
  canvasScroll: HTMLElement,
  parent: string,
  elementFor: (name: string) => HTMLElement | null,
): { width: number; height: number } | null {
  const element = parent === "" ? null : elementFor(parent);
  const client =
    parent === ""
      ? canvasScroll.querySelector<HTMLElement>(".dc-form-client")
      : element?.classList.contains("dc-page-body")
        ? element
        : element?.querySelector<HTMLElement>(".dc-frame-client");
  return client ? { width: client.clientWidth / PT, height: client.clientHeight / PT } : null;
}

/**
 * Keeps a gesture inside the box that holds it and above the floor size.
 * A control already bigger than its parent keeps a zero origin rather than
 * being yanked to a negative one.
 */
export function clampBox(
  box: Box,
  room: { width: number; height: number } | null,
  floor: number,
): Box {
  const width = Math.max(floor, room ? Math.min(box.width, room.width) : box.width);
  const height = Math.max(floor, room ? Math.min(box.height, room.height) : box.height);
  const maxLeft = room ? Math.max(0, room.width - width) : Number.POSITIVE_INFINITY;
  const maxTop = room ? Math.max(0, room.height - height) : Number.POSITIVE_INFINITY;
  return {
    left: Math.min(Math.max(0, box.left), maxLeft),
    top: Math.min(Math.max(0, box.top), maxTop),
    width,
    height,
  };
}

/**
 * A number on the grid, in points, when the grid is on, and a whole point when it is not.
 * Only pointer gestures come through here; arrow keys always move by one point.
 */
export function onGrid(value: number): number {
  const settings = currentSettings();
  if (settings.designerSnap !== "grid") {
    return Math.round(value);
  }

  const step = Math.max(2, settings.designerGridSize);
  return Math.round(value / step) * step;
}

/**
 * A gesture's box, snapped to the grid. A move takes its origin to the grid and keeps its
 * size; a resize takes the held edges and leaves the opposite ones where they were.
 * `band` is the chrome above a container's client so grid snapping lands on the visible edge.
 */
export function snappedBox(box: Box, edge: string | null, free = false, band = 0): Box {
  if (free) {
    return {
      left: Math.round(box.left),
      top: Math.round(box.top),
      width: Math.round(box.width),
      height: Math.round(box.height),
    };
  }

  if (edge === null) {
    return {
      ...box,
      left: onGrid(box.left),
      top: onGrid(box.top + band) - band,
    };
  }

  const out = { ...box };
  if (edge.includes("w")) {
    const right = box.left + box.width;
    out.left = onGrid(box.left);
    out.width = right - out.left;
  } else if (edge.includes("e")) {
    out.width = onGrid(box.left + box.width) - box.left;
  }

  if (edge.includes("n")) {
    const bottom = box.top + box.height;
    out.top = onGrid(box.top + band) - band;
    out.height = bottom - out.top;
  } else if (edge.includes("s")) {
    out.height = onGrid(box.top + box.height) - box.top;
  }

  return out;
}

/**
 * The edges and centres of everything the gesture could line up with: the siblings sharing
 * this control's container, plus the container's own inside edges and middle.
 */
export function collectNeighbours(element: HTMLElement | null): { x: number[]; y: number[] } {
  const host = element?.parentElement;
  if (!element || !host) {
    return { x: [], y: [] };
  }

  const x: number[] = [];
  const y: number[] = [];

  for (const other of host.children) {
    if (
      !(other instanceof HTMLElement) ||
      other === element ||
      !other.classList.contains("dc") ||
      !other.dataset.control
    ) {
      continue;
    }

    const round = (value: number): number => Math.round(value * 100) / 100;
    const left = round(Number.parseFloat(other.style.left || "0") / PT);
    const top = round(Number.parseFloat(other.style.top || "0") / PT);
    const width = round(other.offsetWidth / PT);
    const height = round(other.offsetHeight / PT);

    const rule = other.querySelector<HTMLElement>(
      ":scope > .dc-frame-rule, :scope > .dc-page-rule",
    );
    const band = rule ? round(Number.parseFloat(rule.style.top || "0") / PT) : 0;

    x.push(left, round(left + width / 2), left + width);
    y.push(round(top + band), round(top + band + (height - band) / 2), top + height);
  }

  const room = roomForElement(element);
  if (room) {
    const round = (value: number): number => Math.round(value * 100) / 100;
    x.push(0, round(room.width / 2), round(room.width));
    y.push(0, round(room.height / 2), round(room.height));
  }

  return { x, y };
}

/**
 * Aligns a gesture's box to the nearest neighbour edge within reach, returning the adjusted
 * box and the alignment guides to draw.
 */
export function alignBox(
  box: Box,
  name: string,
  edge: string | null,
  drag: CanvasDrag | undefined,
  getNeighbours: (controlName: string) => { x: number[]; y: number[] },
): { box: Box; guides: Guide[] } {
  let near: { x: number[]; y: number[] };
  if (drag) {
    if (!drag.neighbours || drag.neighbours.parent !== drag.parent) {
      const computed = getNeighbours(name);
      drag.neighbours = { parent: drag.parent, x: computed.x, y: computed.y };
    }
    near = drag.neighbours;
  } else {
    near = getNeighbours(name);
  }
  const guides: Guide[] = [];
  const out = { ...box };

  const pick = (mine: number[], theirs: number[]): { at: number; shift: number } | null => {
    let best: { at: number; shift: number } | null = null;
    for (const candidate of mine) {
      for (const line of theirs) {
        const shift = line - candidate;
        if (
          Math.abs(shift) <= ALIGN_REACH &&
          (best === null || Math.abs(shift) < Math.abs(best.shift))
        ) {
          best = { at: line, shift };
        }
      }
    }

    return best;
  };

  const holdsWest = edge?.includes("w") ?? false;
  const holdsEast = edge?.includes("e") ?? false;
  const holdsNorth = edge?.includes("n") ?? false;
  const holdsSouth = edge?.includes("s") ?? false;

  const mineX =
    edge === null
      ? [box.left, box.left + box.width / 2, box.left + box.width]
      : [...(holdsWest ? [box.left] : []), ...(holdsEast ? [box.left + box.width] : [])];
  const mineY =
    edge === null
      ? [box.top, box.top + box.height / 2, box.top + box.height]
      : [...(holdsNorth ? [box.top] : []), ...(holdsSouth ? [box.top + box.height] : [])];

  const onX = pick(mineX, near.x);
  if (onX) {
    if (edge === null) {
      out.left = box.left + onX.shift;
    } else if (holdsWest) {
      out.left = box.left + onX.shift;
      out.width = box.width - onX.shift;
    } else {
      out.width = box.width + onX.shift;
    }

    guides.push({ axis: "x", at: onX.at });
  }

  const onY = pick(mineY, near.y);
  if (onY) {
    if (edge === null) {
      out.top = box.top + onY.shift;
    } else if (holdsNorth) {
      out.top = box.top + onY.shift;
      out.height = box.height - onY.shift;
    } else {
      out.height = box.height + onY.shift;
    }

    guides.push({ axis: "y", at: onY.at });
  }

  return { box: out, guides };
}

/**
 * Computes the proposed box in points for a drag or resize gesture, applying alignment
 * guides or grid snapping and clamping to the parent container and minimum size.
 */
export function proposeBox(
  drag: CanvasDrag,
  dx: number,
  dy: number,
  free: boolean,
  showGuides: (guides: Guide[]) => void,
  getNeighbours: (controlName: string) => { x: number[]; y: number[] },
): Box {
  const origin = drag.origin;
  const room = roomForElement(drag.element);
  const floor = drag.name === "" ? MIN_FORM : MIN_CONTROL;

  const chrome = drag.element.querySelector<HTMLElement>(
    ":scope > .dc-frame-rule, :scope > .dc-page-rule",
  );
  const band = chrome ? Number.parseFloat(chrome.style.top || "0") / PT : 0;

  const settle = (box: Box, edge: string | null): Box => {
    const lining = currentSettings().designerSnap === "objects";
    if (free || !lining || drag.name === "") {
      showGuides([]);
      return snappedBox(box, edge, free, band);
    }

    const lined = alignBox(box, drag.name, edge, drag, getNeighbours);
    showGuides(lined.guides);
    return lined.guides.length > 0
      ? lined.box
      : {
          left: Math.round(box.left),
          top: Math.round(box.top),
          width: Math.round(box.width),
          height: Math.round(box.height),
        };
  };

  if (drag.edge === null) {
    return clampBox(
      settle({ ...origin, left: origin.left + dx, top: origin.top + dy }, null),
      room,
      floor,
    );
  }

  const box = { ...origin };
  if (drag.edge.includes("w")) {
    const travel = Math.min(dx, origin.width - floor);
    box.left = origin.left + travel;
    box.width = origin.width - travel;
  } else if (drag.edge.includes("e")) {
    box.width = Math.max(floor, origin.width + dx);
  }

  if (drag.edge.includes("n")) {
    const travel = Math.min(dy, origin.height - floor);
    box.top = origin.top + travel;
    box.height = origin.height - travel;
  } else if (drag.edge.includes("s")) {
    box.height = Math.max(floor, origin.height + dy);
  }

  return clampBox(settle(box, drag.edge), room, floor);
}

/**
 * Places an element (and its adjacent selection overlay, if any) at a box in points
 * without touching the document.
 */
export function paintBox(element: HTMLElement, box: Box): void {
  const form = element.classList.contains("dc-form");
  if (!form) {
    element.style.left = `${box.left * PT}px`;
    element.style.top = `${box.top * PT}px`;
  }

  element.style.width = `${box.width * PT}px`;
  element.style.height = `${box.height * PT}px`;

  const overlay = element.nextElementSibling;
  if (!form && overlay instanceof HTMLElement && overlay.classList.contains("dc-selection")) {
    overlay.style.left = element.style.left;
    overlay.style.top = element.style.top;
    overlay.style.width = element.style.width;
    overlay.style.height = element.style.height;
  }
}

/** Draws alignment guide lines inside the moving control's container. */
export function paintGuides(host: HTMLElement | null, guides: Guide[]): void {
  if (!host) {
    return;
  }

  const wanted = new Map(guides.map((guide) => [guide.axis, guide.at]));
  for (const axis of ["x", "y"] as const) {
    const found = host.querySelector<HTMLElement>(`.dc-guide-${axis}`);
    const at = wanted.get(axis);
    if (at === undefined) {
      found?.remove();
      continue;
    }

    const line = found ?? document.createElement("div");
    line.className = `dc-guide dc-guide-${axis}`;
    if (axis === "x") {
      line.style.left = `${at * PT}px`;
    } else {
      line.style.top = `${at * PT}px`;
    }

    if (!found) {
      host.appendChild(line);
    }
  }
}

/** Removes all alignment guide elements from the canvas. */
export function clearGuides(canvasScroll: HTMLElement): void {
  for (const line of canvasScroll.querySelectorAll(".dc-guide")) {
    line.remove();
  }
}

/**
 * Draws the grid on the form's ground and updates the snap/align toggle buttons
 * to reflect current settings.
 */
export function paintCanvasGrid(
  canvasScroll: HTMLElement,
  snapToggle: HTMLButtonElement,
  alignToggle: HTMLButtonElement,
  formGround: PictureLayer | null,
): void {
  const settings = currentSettings();
  const on = settings.designerSnap === "grid";
  const lining = settings.designerSnap === "objects";

  const dress = (control: HTMLButtonElement, pressed: boolean, title: string): void => {
    control.setAttribute("aria-pressed", pressed ? "true" : "false");
    control.classList.toggle("on", pressed);
    control.title = title;
    control.setAttribute("aria-label", title);
  };

  dress(
    snapToggle,
    on,
    on
      ? `Snapping to a ${settings.designerGridSize}-point grid. Alt overrides it; arrow keys ` +
          "always move by one point."
      : "Snap to grid: place controls on an even grid.",
  );
  dress(
    alignToggle,
    lining,
    lining
      ? "Lining up with the other controls - their edges and centers, with a guide where it " +
          "lands. Alt overrides it."
      : "Snap to the other controls: line up with a neighbor's edge or center.",
  );

  const client =
    canvasScroll.querySelector<HTMLElement>(".dc-form-client") ??
    canvasScroll.querySelector<HTMLElement>(".dc-form");
  if (!client) {
    return;
  }

  const step = Math.max(2, settings.designerGridSize) * PT;
  const half = -step / 2;

  const layers: PictureLayer[] = [];
  if (on) {
    layers.push({
      image:
        "radial-gradient(color-mix(in srgb, currentColor 18%, transparent) 0 1px, transparent 1.4px)",
      size: `${step}px ${step}px`,
      position: `${half}px ${half}px`,
      repeat: "repeat",
    });
  }

  if (formGround) {
    layers.push(formGround);
  }

  client.style.backgroundImage = layers.map((layer) => layer.image).join(", ");
  client.style.backgroundSize = layers.map((layer) => layer.size).join(", ");
  client.style.backgroundPosition = layers.map((layer) => layer.position).join(", ");
  client.style.backgroundRepeat = layers.map((layer) => layer.repeat).join(", ");
}
