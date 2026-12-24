/*
 * Synthetic debug-surface gesture drivers: drives real pointer and keyboard sequences
 * through the canvas's own event listeners for harness verification.
 */

import { DRAG_THRESHOLD, sendPointer } from "../designerTypes.js";

export interface DebugActsHost {
  readonly canvasScroll: HTMLElement;
  readonly toolbox: HTMLElement;
  getSelectedName(): string | null;
  selection(): string[];
  select(name: string, extend?: boolean, reveal?: boolean): void;
  elementFor(name: string): HTMLElement | null;
  headerLineOf(name: string): number;
  toPoints(pixels: number): number;
  toPixels(points: number): number;
  resetLastGuides(): void;
  guideNote(): string;
  clearLastDroppedToolName(): void;
  consumeLastDroppedToolName(): string | null;
}

/**
 * Brings a point of the form (in points from its client origin) inside the canvas's visible box.
 */
function scrollToPoint(host: DebugActsHost, left: number, top: number): void {
  const client = host.canvasScroll.querySelector<HTMLElement>(".dc-form-client");
  if (!client) {
    return;
  }

  const face = client.getBoundingClientRect();
  const box = host.canvasScroll.getBoundingClientRect();
  const margin = 20;
  const x = face.left + host.toPixels(left);
  const y = face.top + host.toPixels(top);

  if (y < box.top + margin) {
    host.canvasScroll.scrollTop -= box.top + margin - y;
  } else if (y > box.bottom - margin) {
    host.canvasScroll.scrollTop += y - (box.bottom - margin);
  }

  if (x < box.left + margin) {
    host.canvasScroll.scrollLeft -= box.left + margin - x;
  } else if (x > box.right - margin) {
    host.canvasScroll.scrollLeft += x - (box.right - margin);
  }
}

/** Sends the pointerdown -> threshold move -> final move -> pointerup gesture sequence. */
function sendGesture(
  host: DebugActsHost,
  target: EventTarget,
  from: { x: number; y: number },
  dx: number,
  dy: number,
  alt = false,
): void {
  const send = (to: EventTarget, type: string, x: number, y: number): void =>
    sendPointer(to, type, x, y, alt);

  send(target, "pointerdown", from.x, from.y);
  send(host.canvasScroll, "pointermove", from.x + DRAG_THRESHOLD + 1, from.y);
  send(host.canvasScroll, "pointermove", from.x + host.toPixels(dx), from.y + host.toPixels(dy));
  send(host.canvasScroll, "pointerup", from.x + host.toPixels(dx), from.y + host.toPixels(dy));
}

/** Drives a drag gesture on a named control by (dx, dy) points. */
export function dragControlAct(
  host: DebugActsHost,
  name: string,
  dx: number,
  dy: number,
  alt = false,
): string {
  const element = host.elementFor(name);
  if (!element) {
    return `no control named ${name} on the canvas`;
  }

  element.scrollIntoView({ block: "center", inline: "center" });

  const box = element.getBoundingClientRect();
  const centre = { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  const corner = { x: box.left + 2, y: box.top + 2 };
  const hits = (spot: { x: number; y: number }): HTMLElement | null =>
    document.elementFromPoint(spot.x, spot.y)?.closest<HTMLElement>(".dc") ?? null;
  const grabbed = [centre, corner].find((spot) => hits(spot)?.dataset.control === name);
  if (!grabbed) {
    const covering = document.elementFromPoint(centre.x, centre.y);
    return `${name} is not what a press at its own centre reaches - ${covering?.className || "nothing"} is`;
  }

  const landed = hits(grabbed) ?? element;
  host.resetLastGuides();
  sendGesture(host, landed, grabbed, dx, dy, alt);
  return `dragged ${name}${host.guideNote()}`;
}

/** Drives a handle resize gesture on a named control or the form (""). */
export function resizeControlAct(
  host: DebugActsHost,
  name: string,
  edge: string,
  dx: number,
  dy: number,
  alt = false,
): string {
  if (host.getSelectedName() !== name) {
    host.select(name);
  }

  const handle = host.canvasScroll.querySelector<HTMLElement>(`.dc-handle-${CSS.escape(edge)}`);
  if (!handle) {
    return `no ${edge} handle stands on ${name === "" ? "the form" : name}`;
  }

  handle.scrollIntoView({ block: "nearest", inline: "nearest" });
  const reach = handle.getBoundingClientRect();
  const face = host.canvasScroll
    .querySelector<HTMLElement>(".dc-form-client")
    ?.getBoundingClientRect();
  if (face) {
    scrollToPoint(
      host,
      host.toPoints(reach.left + reach.width / 2 - face.left),
      host.toPoints(reach.top + reach.height / 2 - face.top),
    );
  }

  const box = handle.getBoundingClientRect();
  const spot = { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  const reached = document.elementFromPoint(spot.x, spot.y)?.closest<HTMLElement>(".dc-handle");
  if (reached?.dataset.edge !== edge) {
    return `the ${edge} handle is not what a press on it reaches - ${reached?.className || "nothing"} is`;
  }

  host.resetLastGuides();
  sendGesture(host, reached, spot, dx, dy, alt);
  return `resized ${name === "" ? "the form" : name}${host.guideNote()}`;
}

/** Drives a toolbox drag-and-drop onto (left, top) points in the form's client area. */
export function addFromToolboxAct(
  host: DebugActsHost,
  kind: string,
  left: number,
  top: number,
): string {
  const button = host.toolbox.querySelector<HTMLElement>(
    `.designer-tool[data-kind="${CSS.escape(kind)}"]`,
  );
  if (!button) {
    return `no ${kind} in the toolbox`;
  }

  const client = host.canvasScroll.querySelector<HTMLElement>(".dc-form-client");
  if (!client) {
    return "the form's client area is not drawn";
  }

  scrollToPoint(host, left, top);

  const from = button.getBoundingClientRect();
  const face = client.getBoundingClientRect();
  const to = { x: face.left + host.toPixels(left), y: face.top + host.toPixels(top) };

  host.clearLastDroppedToolName();
  sendPointer(button, "pointerdown", from.left + from.width / 2, from.top + from.height / 2);
  sendPointer(window, "pointermove", to.x, to.y);
  sendPointer(window, "pointerup", to.x, to.y);

  const named = host.consumeLastDroppedToolName();
  if (named) {
    return `added ${named}`;
  }

  const under = document.elementFromPoint(Math.round(to.x), Math.round(to.y));
  const room = host.canvasScroll.getBoundingClientRect();
  return (
    `nothing landed at ${left},${top}: the pointer was at ` +
    `${Math.round(to.x)},${Math.round(to.y)} over ${under?.className || under?.tagName || "nothing"}` +
    `, and the canvas is ${Math.round(room.left)},${Math.round(room.top)}` +
    ` to ${Math.round(room.right)},${Math.round(room.bottom)}`
  );
}

/** Selects a control and dispatches a real Delete keydown on the canvas. */
export function deleteControlAct(host: DebugActsHost, name: string): string {
  if (host.getSelectedName() !== name) {
    host.select(name);
  }

  if (host.getSelectedName() !== name) {
    return `${name} is not on the canvas to select`;
  }

  host.canvasScroll.dispatchEvent(
    new KeyboardEvent("keydown", {
      key: "Delete",
      bubbles: true,
      cancelable: true,
    }),
  );
  return host.headerLineOf(name) === 0 ? `deleted ${name}` : `${name} is still in the document`;
}

/** Drives a rubber-band marquee over the form's client area (coordinates in points). */
export function marqueeOverAct(
  host: DebugActsHost,
  left: number,
  top: number,
  right: number,
  bottom: number,
): string {
  const client = host.canvasScroll.querySelector<HTMLElement>(".dc-form-client");
  if (!client) {
    return "the canvas is not showing a form";
  }

  const room = client.getBoundingClientRect();
  const from = {
    x: Math.round(room.left + host.toPixels(left)),
    y: Math.round(room.top + host.toPixels(top)),
  };
  const to = {
    x: Math.round(room.left + host.toPixels(right)),
    y: Math.round(room.top + host.toPixels(bottom)),
  };

  sendPointer(client, "pointerdown", from.x, from.y);
  sendPointer(
    host.canvasScroll,
    "pointermove",
    from.x + DRAG_THRESHOLD + 1,
    from.y + DRAG_THRESHOLD + 1,
  );
  sendPointer(host.canvasScroll, "pointermove", to.x, to.y);
  sendPointer(host.canvasScroll, "pointerup", to.x, to.y);
  return `banded ${left},${top} to ${right},${bottom}: ${host.selection().join(", ") || "nothing"}`;
}

/** Drives a pointer press on a tab of a MultiPage or TabStrip. */
export function openTabOnAct(host: DebugActsHost, container: string, which: string): string {
  const strip = [...host.canvasScroll.querySelectorAll<HTMLElement>(".dc-page-strip")].find(
    (one) => (one.dataset.container ?? "").toLowerCase() === container.toLowerCase(),
  );
  if (!strip) {
    return `the canvas draws no tabbed container called ${container}`;
  }

  const tabs = [...strip.querySelectorAll<HTMLElement>(".dc-page-tab")];
  const at = Number(which);
  const tab =
    Number.isInteger(at) && at >= 1
      ? tabs[at - 1]
      : (tabs.find((one) => (one.dataset.page ?? "").toLowerCase() === which.toLowerCase()) ??
        tabs.find((one) => (one.textContent ?? "").toLowerCase() === which.toLowerCase()));
  if (!tab) {
    return `${container} has no tab ${which} (it has ${tabs.length})`;
  }

  const box = tab.getBoundingClientRect();
  tab.dispatchEvent(
    new PointerEvent("pointerdown", {
      bubbles: true,
      cancelable: true,
      pointerId: 1,
      isPrimary: true,
      button: 0,
      buttons: 1,
      clientX: Math.round(box.left + box.width / 2),
      clientY: Math.round(box.top + box.height / 2),
    }),
  );
  return `opened ${which} on ${container}`;
}

/** Drives a right-click contextmenu event on a tab strip or specific tab. */
export function openTabMenuAct(host: DebugActsHost, container: string, which: string): string {
  const strip = [...host.canvasScroll.querySelectorAll<HTMLElement>(".dc-page-strip")].find(
    (one) => (one.dataset.container ?? "").toLowerCase() === container.toLowerCase(),
  );
  if (!strip) {
    return `the canvas draws no tabbed container called ${container}`;
  }

  const tabs = [...strip.querySelectorAll<HTMLElement>(".dc-page-tab")];
  const at = Number(which);
  const aim =
    which === ""
      ? strip
      : Number.isInteger(at) && at >= 1
        ? tabs[at - 1]
        : tabs.find((one) => (one.dataset.page ?? "").toLowerCase() === which.toLowerCase());
  if (!aim) {
    return `${container} has no tab ${which} (it has ${tabs.length})`;
  }

  const box = aim.getBoundingClientRect();
  const x = Math.round(box.left + box.width / 2);
  const y = Math.round(box.top + box.height / 2);

  aim.dispatchEvent(
    new PointerEvent("pointerdown", {
      bubbles: true,
      cancelable: true,
      pointerId: 1,
      isPrimary: true,
      button: 2,
      buttons: 2,
      clientX: x,
      clientY: y,
    }),
  );
  aim.dispatchEvent(
    new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: x, clientY: y }),
  );
  return `right-clicked ${which === "" ? `the strip of ${container}` : which}`;
}
