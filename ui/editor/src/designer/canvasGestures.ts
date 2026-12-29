/*
 * Live canvas and toolbox interaction: pointer drags, handle resizes, reparenting,
 * marquee selection bands, toolbox drag-and-drop, and canvas keyboard shortcuts.
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import {
  DRAG_THRESHOLD,
  EDGE_CURSOR,
  FRAME_RULE_TOP,
  MIN_CONTROL,
  MIN_FORM,
  NUDGE,
  PAGE_STRIP_HEIGHT,
  PT,
  type Box,
  type CanvasDrag,
  type DesignerViewDeps,
  type Guide,
} from "../designerTypes.js";
import { TOOLBOX } from "../formmarkuplang.js";
import { getActiveUiLanguage, uiT } from "../i18n.js";
import { currentSettings } from "../settings.js";
import {
  buildContainerAppendEdit,
  headerOf,
  reparentInModel,
  type HeaderLineIndex,
} from "./documentOps.js";
import { CAPTIONED_CONTROL_KINDS } from "./draftProperties.js";
import {
  baseBox,
  clampBox,
  clearGuides,
  collectNeighbours,
  paintBox,
  paintGuides,
  proposeBox,
  roomForElement,
  roomOfContainer,
  snappedBox,
} from "./geometry.js";

export interface CanvasGestureHost {
  readonly model: monaco.editor.ITextModel;
  readonly index: HeaderLineIndex;
  readonly canvasScroll: HTMLElement;
  readonly deps: DesignerViewDeps;
  getSelectedName(): string | null;
  getExtras(): Set<string>;
  selection(): string[];
  select(name: string, extend?: boolean, reveal?: boolean): void;
  syncSelection(): void;
  dressSelection(): void;
  redraw(): void;
  kindOf(name: string): string;
  elementOf(name: string): HTMLElement | null;
  elementFor(name: string): HTMLElement | null;
  drawnZoom(): number;
  getZoom(): number;
  setZoom(what: number | "fit"): string;
  toPoints(pixels: number): number;
  toPixels(points: number): number;
  openTab(tab: HTMLElement): string;
  writeBoxes(moves: { name: string; box: Box; sized: boolean }[]): boolean;
  updateBoundsReadout(live?: { name: string; box: Box }): void;
  lintNow(): void;
  copySelection(): string;
  cutSelection(): string;
  pasteClipboard(): string;
  duplicateSelection(): string;
  deleteSelection(): boolean;
}

/**
 * Owns pointer and keyboard interaction state for the visual form canvas and toolbox strip.
 */
export class CanvasGestureController {
  private band: {
    pointerId: number;
    host: HTMLElement;
    parent: string;
    startX: number;
    startY: number;
    element: HTMLElement | null;
  } | null = null;

  private drag: CanvasDrag | null = null;

  private carrying: { kind: string; width: number; height: number; ghost: HTMLElement } | null =
    null;
  private armedTool: {
    kind: string;
    width: number;
    height: number;
    button: HTMLElement;
  } | null = null;
  private placing: {
    pointerId: number;
    kind: string;
    width: number;
    height: number;
    host: HTMLElement;
    parent: string;
    startX: number;
    startY: number;
    startLeft: number;
    startTop: number;
    moved: boolean;
    element: HTMLElement | null;
  } | null = null;
  private stopArmedEscape: (() => void) | null = null;
  private lastDroppedToolName: string | null = null;
  private stopToolboxDrag: (() => void) | null = null;

  private lastGuides: Guide[] = [];
  private lastPress: { name: string; at: number; x: number; y: number; clicked: boolean } | null =
    null;

  constructor(private readonly host: CanvasGestureHost) {}

  clearLastDroppedToolName(): void {
    this.lastDroppedToolName = null;
  }

  consumeLastDroppedToolName(): string | null {
    const named = this.lastDroppedToolName;
    this.lastDroppedToolName = null;
    return named;
  }

  resetLastGuides(): void {
    this.lastGuides = [];
  }

  guideNote(): string {
    if (this.lastGuides.length === 0) {
      return "";
    }
    const items = this.lastGuides.map((one) => `${one.axis}=${one.at}`);
    let guides: string;
    try {
      const lang = getActiveUiLanguage() || "en";
      guides = new Intl.ListFormat(lang, { style: "long", type: "conjunction" }).format(items);
    } catch {
      guides = items.join(", ");
    }
    return uiT("ui.vbide.designer.linedUpWith", { guides });
  }

  /**
   * Aborts any in-flight drag or marquee before `renderCanvas` detaches DOM nodes,
   * without triggering a redraw.
   */
  abortForRender(): void {
    if (this.placing) {
      const placing = this.placing;
      this.placing = null;
      placing.element?.remove();
      try {
        this.host.canvasScroll.releasePointerCapture(placing.pointerId);
      } catch {
        // Already released.
      }
    }
    if (this.band) {
      const band = this.band;
      this.band = null;
      band.element?.remove();
      try {
        this.host.canvasScroll.releasePointerCapture(band.pointerId);
      } catch {
        // Already released.
      }
    }
    if (this.drag) {
      this.releaseDrag(this.drag);
      this.lastPress = null;
    }
  }

  cancelToolboxDrag(): void {
    this.stopToolboxDrag?.();
    this.stopToolboxDrag = null;
    if (this.carrying) {
      this.carrying.ghost.remove();
      this.carrying = null;
    }
    this.disarmTool();
  }

  private armTool(
    tool: { kind: string; width: number; height: number },
    button: HTMLElement,
  ): void {
    const already = this.armedTool?.kind === tool.kind;
    this.disarmTool();
    if (already) {
      return;
    }

    this.armedTool = { kind: tool.kind, width: tool.width, height: tool.height, button };
    button.classList.add("armed");
    button.setAttribute("aria-pressed", "true");
    this.host.canvasScroll.classList.add("placing");

    const onKey = (keyEvent: KeyboardEvent): void => {
      if (keyEvent.key === "Escape") {
        keyEvent.preventDefault();
        this.disarmTool();
      }
    };
    this.stopArmedEscape = () => {
      window.removeEventListener("keydown", onKey, true);
      this.stopArmedEscape = null;
    };
    window.addEventListener("keydown", onKey, true);
  }

  private disarmTool(): void {
    this.stopArmedEscape?.();
    if (this.placing) {
      const placing = this.placing;
      this.placing = null;
      placing.element?.remove();
      try {
        this.host.canvasScroll.releasePointerCapture(placing.pointerId);
      } catch {
        // Already released.
      }
      this.host.updateBoundsReadout();
    }
    if (this.armedTool) {
      this.armedTool.button.classList.remove("armed");
      this.armedTool.button.setAttribute("aria-pressed", "false");
      this.armedTool = null;
    }
    this.host.canvasScroll.classList.remove("placing");
  }

  onToolboxPress(event: PointerEvent): void {
    const button = (event.target as HTMLElement).closest<HTMLElement>(".designer-tool");
    const tool = TOOLBOX.find((one) => one.kind === button?.dataset.kind);
    if (!tool || !button || event.button !== 0) {
      return;
    }

    event.preventDefault();
    this.stopToolboxDrag?.();
    this.stopToolboxDrag = null;
    if (this.carrying) {
      this.carrying.ghost.remove();
      this.carrying = null;
    }

    const startX = event.clientX;
    const startY = event.clientY;
    let dragged = false;

    const beginDrag = (x: number, y: number): void => {
      if (dragged) {
        return;
      }
      dragged = true;
      this.disarmTool();
      const ghost = document.createElement("div");
      ghost.className = "designer-tool-ghost";
      ghost.style.width = `${this.host.toPixels(tool.width)}px`;
      ghost.style.height = `${this.host.toPixels(tool.height)}px`;
      ghost.textContent = tool.kind;
      document.body.appendChild(ghost);
      this.carrying = { kind: tool.kind, width: tool.width, height: tool.height, ghost };
      this.moveGhost(x, y);
    };

    const pointerId = event.pointerId;
    const onMove = (moved: PointerEvent): void => {
      if (moved.pointerId !== pointerId) {
        return;
      }
      if ((moved.buttons & 1) === 0) {
        this.cancelToolboxDrag();
        return;
      }
      if (
        !dragged &&
        Math.abs(moved.clientX - startX) < DRAG_THRESHOLD &&
        Math.abs(moved.clientY - startY) < DRAG_THRESHOLD
      ) {
        return;
      }
      beginDrag(moved.clientX, moved.clientY);
      this.moveGhost(moved.clientX, moved.clientY);
    };
    const cleanup = (): void => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onCancel);
      window.removeEventListener("blur", onBlur);
      window.removeEventListener("keydown", onKey, true);
      this.stopToolboxDrag = null;
    };
    const onUp = (dropped: PointerEvent): void => {
      if (dropped.pointerId !== pointerId) {
        return;
      }
      cleanup();
      if (dragged) {
        this.lastDroppedToolName = this.dropTool(dropped.clientX, dropped.clientY, dropped.altKey);
      } else {
        this.armTool(tool, button);
      }
    };
    const onCancel = (cancelled: PointerEvent): void => {
      if (cancelled.pointerId !== pointerId) {
        return;
      }
      this.cancelToolboxDrag();
    };
    const onBlur = (): void => {
      this.cancelToolboxDrag();
    };
    const onKey = (keyEvent: KeyboardEvent): void => {
      if (keyEvent.key === "Escape") {
        keyEvent.preventDefault();
        this.cancelToolboxDrag();
      }
    };

    this.stopToolboxDrag = cleanup;
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onCancel);
    window.addEventListener("blur", onBlur);
    window.addEventListener("keydown", onKey, true);
  }

  private moveGhost(x: number, y: number): void {
    if (!this.carrying) {
      return;
    }

    this.carrying.ghost.style.left = `${x}px`;
    this.carrying.ghost.style.top = `${y}px`;
    const over = this.containerAt(x, y);
    this.carrying.ghost.classList.toggle("over", over !== null);
  }

  private containerAt(x: number, y: number): { parent: string; left: number; top: number } | null {
    const hit = document.elementFromPoint(x, y);
    const client = hit?.closest<HTMLElement>(".dc-frame-client, .dc-page-body, .dc-form-client");
    if (!client || !this.host.canvasScroll.contains(client)) {
      return null;
    }

    const box = client.getBoundingClientRect();
    const parent = client.classList.contains("dc-page-body")
      ? (client.dataset.control ?? "")
      : (client.closest<HTMLElement>(".dc")?.dataset.control ?? "");
    return {
      parent,
      left: this.host.toPoints(x - box.left),
      top: this.host.toPoints(y - box.top),
    };
  }

  private clientOf(parent: string): HTMLElement | null {
    if (parent === "") {
      return this.host.canvasScroll.querySelector<HTMLElement>(".dc-form-client");
    }

    const element = this.host.elementFor(parent);
    if (!element) {
      return null;
    }

    return element.classList.contains("dc-page-body")
      ? element
      : element.querySelector<HTMLElement>(":scope > .dc-frame-client");
  }

  private hostNameOf(element: HTMLElement): string {
    const hostEl = element.parentElement;
    if (!hostEl) {
      return "";
    }

    if (hostEl.classList.contains("dc-page-body")) {
      return hostEl.dataset.control ?? "";
    }

    return hostEl.classList.contains("dc-frame-client")
      ? (hostEl.closest<HTMLElement>(".dc")?.dataset.control ?? "")
      : "";
  }

  onCanvasPress(event: PointerEvent): void {
    this.host.canvasScroll.focus();
    if (this.armedTool) {
      if (event.button !== 0) {
        this.disarmTool();
        return;
      }
      const where = this.containerAt(event.clientX, event.clientY);
      const hostEl = where ? this.clientOf(where.parent) : null;
      if (!where || !hostEl) {
        this.disarmTool();
        return;
      }
      event.preventDefault();
      this.placing = {
        pointerId: event.pointerId,
        kind: this.armedTool.kind,
        width: this.armedTool.width,
        height: this.armedTool.height,
        host: hostEl,
        parent: where.parent,
        startX: event.clientX,
        startY: event.clientY,
        startLeft: where.left,
        startTop: where.top,
        moved: false,
        element: null,
      };
      try {
        this.host.canvasScroll.setPointerCapture(event.pointerId);
      } catch {
        // Synthesised pointer events have no capture to take.
      }
      return;
    }

    if (event.button !== 0) {
      return;
    }

    const target = event.target as HTMLElement;

    const pressedName =
      target.closest<HTMLElement>(".dc")?.dataset.control ??
      (target.closest(".dc-form") ? "" : null);
    const now = Date.now();
    if (
      pressedName !== null &&
      this.lastPress !== null &&
      this.lastPress.clicked &&
      pressedName === this.lastPress.name &&
      now - this.lastPress.at < 450 &&
      Math.abs(event.clientX - this.lastPress.x) < 6 &&
      Math.abs(event.clientY - this.lastPress.y) < 6
    ) {
      this.lastPress = null;
      this.host.deps.eventStub(pressedName === "" ? null : pressedName);
      return;
    }
    this.lastPress =
      pressedName === null
        ? null
        : { name: pressedName, at: now, x: event.clientX, y: event.clientY, clicked: false };

    const selectedName = this.host.getSelectedName();
    const handle = target.closest<HTMLElement>(".dc-handle");
    if (handle?.dataset.edge && selectedName !== null) {
      this.arm(selectedName, handle.dataset.edge, event);
      return;
    }

    const tab = target.closest<HTMLElement>(".dc-page-tab");
    if (tab?.dataset.tab !== undefined) {
      this.host.openTab(tab);
      return;
    }

    const control = target.closest<HTMLElement>(".dc");
    const onPageGround = control?.dataset.kind === "Page" && target === control;
    const onSelectedFrameGround =
      control?.dataset.kind === "Frame" &&
      target.classList.contains("dc-frame-client") &&
      selectedName?.toLowerCase() === (control.dataset.control ?? "").toLowerCase();
    if (!control?.dataset.control || onPageGround || onSelectedFrameGround) {
      this.armBand(event);
      return;
    }

    const name = control.dataset.control;
    const extend = event.ctrlKey || event.metaKey;
    const alreadySelected = this.host
      .selection()
      .some((one) => one.toLowerCase() === name.toLowerCase());
    if (extend || !alreadySelected) {
      this.host.select(name, extend);
    } else {
      this.host.syncSelection();
    }

    if (extend) {
      return;
    }

    if (control.dataset.kind === "Page") {
      if (this.lastPress) {
        this.lastPress.clicked = true;
      }

      return;
    }

    this.arm(name, null, event);
  }

  private armBand(event: PointerEvent): void {
    const bandHost = (event.target as HTMLElement).closest<HTMLElement>(
      ".dc-frame-client, .dc-page-body, .dc-form-client",
    );
    if (!bandHost || !this.host.canvasScroll.contains(bandHost)) {
      this.host.select("");
      return;
    }

    this.band = {
      pointerId: event.pointerId,
      host: bandHost,
      parent: bandHost.classList.contains("dc-page-body")
        ? (bandHost.dataset.control ?? "")
        : (bandHost.closest<HTMLElement>(".dc")?.dataset.control ?? ""),
      startX: event.clientX,
      startY: event.clientY,
      element: null,
    };

    try {
      this.host.canvasScroll.setPointerCapture(event.pointerId);
    } catch {
      // A synthesised pointer has no capture to take; bubbling carries the rest.
    }
  }

  private trackBand(event: PointerEvent): void {
    const band = this.band;
    if (!band) {
      return;
    }

    const travelled =
      Math.abs(event.clientX - band.startX) >= DRAG_THRESHOLD ||
      Math.abs(event.clientY - band.startY) >= DRAG_THRESHOLD;
    if (!band.element && !travelled) {
      return;
    }

    if (!band.element) {
      band.element = document.createElement("div");
      band.element.className = "dc-marquee";
      band.host.appendChild(band.element);
    }

    const zoom = this.host.drawnZoom();
    const room = band.host.getBoundingClientRect();
    const left = (Math.min(band.startX, event.clientX) - room.left) / zoom;
    const top = (Math.min(band.startY, event.clientY) - room.top) / zoom;
    band.element.style.left = `${left}px`;
    band.element.style.top = `${top}px`;
    band.element.style.width = `${Math.abs(event.clientX - band.startX) / zoom}px`;
    band.element.style.height = `${Math.abs(event.clientY - band.startY) / zoom}px`;
    event.preventDefault();
  }

  private dropBand(event: PointerEvent): void {
    const band = this.band;
    this.band = null;
    if (!band) {
      return;
    }

    try {
      this.host.canvasScroll.releasePointerCapture(band.pointerId);
    } catch {
      // Nothing was captured; nothing to give back.
    }

    if (!band.element) {
      if (this.lastPress) {
        this.lastPress.clicked = true;
      }

      this.host.select(band.parent);
      return;
    }

    this.lastPress = null;

    const box = band.element.getBoundingClientRect();
    band.element.remove();

    const caught = [...band.host.children]
      .filter(
        (one): one is HTMLElement =>
          one instanceof HTMLElement &&
          one.classList.contains("dc") &&
          one.dataset.control !== undefined &&
          one.dataset.kind !== "Page",
      )
      .filter((one) => {
        const at = one.getBoundingClientRect();
        return (
          at.left < box.right && at.right > box.left && at.top < box.bottom && at.bottom > box.top
        );
      })
      .map((one) => one.dataset.control ?? "");

    if (caught.length === 0) {
      this.host.select(band.parent);
      return;
    }

    this.host.select(caught[0] ?? "");
    const extras = this.host.getExtras();
    for (const also of caught.slice(1)) {
      extras.add(also);
    }

    this.host.dressSelection();
    event.preventDefault();
  }

  private arm(name: string, edge: string | null, event: PointerEvent): void {
    const element = this.host.elementOf(name);
    const header = headerOf(this.host.model, this.host.index, name);
    if (!element || !header) {
      return;
    }

    const parent = this.hostNameOf(element);
    const grabbed = element.getBoundingClientRect();
    this.drag = {
      name,
      element,
      edge,
      pointerId: event.pointerId,
      startX: event.clientX,
      startY: event.clientY,
      origin: baseBox(header, element),
      moved: false,
      parent,
      where: parent,
      grabX: event.clientX - grabbed.left,
      grabY: event.clientY - grabbed.top,
    };

    try {
      this.host.canvasScroll.setPointerCapture(event.pointerId);
    } catch {
      // A synthesised pointer has no capture to take; bubbling carries the rest.
    }
  }

  onCanvasDragMove(event: PointerEvent): void {
    if (this.placing && event.pointerId === this.placing.pointerId) {
      this.trackPlacing(event);
      return;
    }

    if (this.band && event.pointerId === this.band.pointerId) {
      this.trackBand(event);
      return;
    }

    const drag = this.drag;
    if (!drag || event.pointerId !== drag.pointerId) {
      return;
    }

    const initialDx = event.clientX - drag.startX;
    const initialDy = event.clientY - drag.startY;
    if (!drag.moved) {
      if (Math.abs(initialDx) < DRAG_THRESHOLD && Math.abs(initialDy) < DRAG_THRESHOLD) {
        return;
      }

      drag.moved = true;
      drag.element.classList.add("dc-dragging");
      this.host.canvasScroll.classList.add("dragging");
      this.host.canvasScroll.style.cursor = drag.edge ? (EDGE_CURSOR[drag.edge] ?? "move") : "move";
    }

    this.carryInto(drag, event);

    const dx = event.clientX - drag.startX;
    const dy = event.clientY - drag.startY;
    const proposed = this.proposal(
      drag,
      this.host.toPoints(dx),
      this.host.toPoints(dy),
      event.altKey,
    );
    paintBox(drag.element, proposed);
    if (this.host.getExtras().size === 0) {
      this.host.updateBoundsReadout({ name: drag.name, box: proposed });
    }
    event.preventDefault();
  }

  private carryInto(drag: CanvasDrag, event: PointerEvent): void {
    if (drag.edge !== null || drag.name === "") {
      return;
    }

    const over = this.containerAt(event.clientX, event.clientY);
    if (over === null || over.parent.toLowerCase() === drag.parent.toLowerCase()) {
      return;
    }

    const targetHost = this.clientOf(over.parent);
    if (!targetHost || drag.element.contains(targetHost)) {
      return;
    }

    const zoom = this.host.drawnZoom();
    const room = targetHost.getBoundingClientRect();
    const left = event.clientX - drag.grabX - room.left;
    const top = event.clientY - drag.grabY - room.top;
    const nextSibling = drag.element.nextElementSibling;
    const overlay =
      nextSibling instanceof HTMLElement && nextSibling.classList.contains("dc-selection")
        ? nextSibling
        : null;

    drag.element.style.left = `${left / zoom}px`;
    drag.element.style.top = `${top / zoom}px`;
    targetHost.appendChild(drag.element);

    if (overlay) {
      drag.element.insertAdjacentElement("afterend", overlay);
    }

    drag.parent = over.parent;
    drag.neighbours = undefined;
    drag.origin = {
      ...drag.origin,
      left: this.host.toPoints(left),
      top: this.host.toPoints(top),
    };
    drag.startX = event.clientX;
    drag.startY = event.clientY;
  }

  onCanvasDrop(event: PointerEvent): void {
    if (this.placing && event.pointerId === this.placing.pointerId) {
      this.finishPlacing(event);
      return;
    }

    if (this.band && event.pointerId === this.band.pointerId) {
      this.dropBand(event);
      return;
    }

    const drag = this.drag;
    if (!drag || event.pointerId !== drag.pointerId) {
      return;
    }

    this.releaseDrag(drag);
    if (!drag.moved) {
      if (this.lastPress) {
        this.lastPress.clicked = true;
      }

      return;
    }

    this.lastPress = null;

    const box = this.proposal(
      drag,
      this.host.toPoints(event.clientX - drag.startX),
      this.host.toPoints(event.clientY - drag.startY),
      event.altKey,
    );

    if (drag.parent.toLowerCase() !== drag.where.toLowerCase()) {
      this.host.getExtras().clear();
      const reparented = reparentInModel({
        model: this.host.model,
        index: this.host.index,
        kindOf: (n) => this.host.kindOf(n),
        name: drag.name,
        parent: drag.parent,
        box,
        onEdited: () => this.host.lintNow(),
      });
      if (!reparented) {
        this.host.redraw();
      } else {
        this.host.dressSelection();
      }

      return;
    }

    const moves =
      this.host.getExtras().size > 0 && drag.edge === null
        ? this.groupMoves(drag.name, box, drag.origin)
        : [{ name: drag.name, box, sized: drag.edge !== null }];

    if (!this.host.writeBoxes(moves)) {
      paintBox(drag.element, drag.origin);
    }
  }

  private proposal(drag: CanvasDrag, dx: number, dy: number, free = false): Box {
    return proposeBox(
      drag,
      dx,
      dy,
      free,
      (guides) => this.showGuides(guides),
      (name) => collectNeighbours(this.host.elementOf(name)),
    );
  }

  private showGuides(guides: Guide[]): void {
    this.lastGuides = guides;
    const selectedName = this.host.getSelectedName();
    const guideHost =
      selectedName === null ? null : (this.host.elementOf(selectedName)?.parentElement ?? null);
    paintGuides(guideHost, guides);
  }

  cancelDrag(): void {
    if (this.placing) {
      this.disarmTool();
    }

    if (this.band) {
      const band = this.band;
      this.band = null;
      band.element?.remove();
      try {
        this.host.canvasScroll.releasePointerCapture(band.pointerId);
      } catch {
        // Nothing captured; nothing to release.
      }
    }

    const drag = this.drag;
    if (!drag) {
      return;
    }

    this.lastPress = null;
    this.releaseDrag(drag);
    if (drag.parent !== drag.where) {
      this.host.redraw();
    } else if (drag.moved) {
      paintBox(drag.element, drag.origin);
      this.host.updateBoundsReadout();
    }
  }

  private releaseDrag(drag: CanvasDrag): void {
    drag.element.classList.remove("dc-dragging");
    this.host.canvasScroll.classList.remove("dragging");
    clearGuides(this.host.canvasScroll);
    this.host.canvasScroll.style.removeProperty("cursor");
    try {
      this.host.canvasScroll.releasePointerCapture(drag.pointerId);
    } catch {
      // Never captured, or the pointer is already gone.
    }

    this.drag = null;
  }

  onCanvasKey(event: KeyboardEvent): void {
    const selectedName = this.host.getSelectedName();

    if (event.key === "Escape") {
      if (this.armedTool) {
        this.disarmTool();
        event.preventDefault();
      } else if (this.drag || this.band) {
        this.cancelDrag();
      } else if (selectedName !== null && selectedName !== "") {
        const element = this.host.elementOf(selectedName);
        const parent = element ? this.hostNameOf(element) : "";
        this.host.select(parent);
        event.preventDefault();
      }
      return;
    }

    if (event.key === "Tab" && !event.ctrlKey && !event.metaKey && !event.altKey) {
      const all = [...this.host.canvasScroll.querySelectorAll<HTMLElement>(".dc[data-control]")]
        .filter((el) => el.dataset.kind !== "Page" && el.offsetParent !== null)
        .map((el) => el.dataset.control ?? "")
        .filter((name) => name.length > 0);
      if (all.length > 0) {
        const currentIndex = selectedName
          ? all.findIndex((name) => name.toLowerCase() === selectedName.toLowerCase())
          : -1;
        if (!event.shiftKey && currentIndex === all.length - 1) {
          return;
        }
        if (event.shiftKey && currentIndex === 0) {
          return;
        }
        event.preventDefault();
        const delta = event.shiftKey ? -1 : 1;
        const nextIndex =
          currentIndex < 0 ? (event.shiftKey ? all.length - 1 : 0) : currentIndex + delta;
        const next = all[nextIndex];
        if (next) {
          this.host.select(next);
        }
      }
      return;
    }

    if ((event.ctrlKey || event.metaKey) && !event.altKey) {
      const key = event.key.toLowerCase();
      if (key === "a") {
        const selectedEl = selectedName ? this.host.elementOf(selectedName) : null;
        let container: HTMLElement | null;
        if (selectedEl?.classList.contains("dc-page-body")) {
          container = selectedEl;
        } else if (selectedEl?.dataset.kind === "Frame") {
          container = selectedEl.querySelector<HTMLElement>(":scope > .dc-frame-client");
        } else if (selectedEl?.dataset.kind === "MultiPage") {
          container = selectedEl.querySelector<HTMLElement>(":scope > .dc-page-body:not([hidden])");
        } else {
          container =
            selectedEl?.parentElement ??
            this.host.canvasScroll.querySelector<HTMLElement>(".dc-form-client");
        }
        if (container) {
          const siblings = [...container.children]
            .filter(
              (one): one is HTMLElement =>
                one instanceof HTMLElement &&
                one.classList.contains("dc") &&
                one.dataset.control !== undefined &&
                one.dataset.kind !== "Page",
            )
            .map((one) => one.dataset.control ?? "")
            .filter((name) => name.length > 0);
          if (siblings.length > 0) {
            event.preventDefault();
            this.host.select(siblings[0] ?? "");
            const extras = this.host.getExtras();
            for (const also of siblings.slice(1)) {
              extras.add(also);
            }
            this.host.dressSelection();
          }
        }
        return;
      }

      if (key === "=" || key === "+" || key === "-" || key === "0" || key === "9") {
        event.preventDefault();
        if (key === "0") {
          this.host.setZoom(1);
        } else if (key === "9") {
          this.host.setZoom("fit");
        } else {
          const stops = [0.5, 0.75, 1, 1.5, 2, 3, 4];
          const cur = this.host.getZoom();
          if (key === "=" || key === "+") {
            const next = stops.find((s) => s > cur + 0.01) ?? stops[stops.length - 1]!;
            this.host.setZoom(next);
          } else {
            const prev = [...stops].reverse().find((s) => s < cur - 0.01) ?? stops[0]!;
            this.host.setZoom(prev);
          }
        }
        return;
      }

      if (key === "z" || key === "y") {
        if (key === "y" || event.shiftKey) {
          this.host.model.redo();
        } else {
          this.host.model.undo();
        }

        event.preventDefault();
      }

      if (key === "c" || key === "x" || key === "v" || key === "d") {
        const said =
          key === "c"
            ? this.host.copySelection()
            : key === "x"
              ? this.host.cutSelection()
              : key === "v"
                ? this.host.pasteClipboard()
                : this.host.duplicateSelection();

        if (!/^(copied|cut|pasted)/.test(said)) {
          this.host.deps.notify(said);
        }

        event.preventDefault();
      }

      return;
    }

    if (event.key === "Delete" || event.key === "Backspace") {
      event.preventDefault();
      this.host.deleteSelection();
      return;
    }

    const step = NUDGE[event.key];
    if (!step || selectedName === null) {
      return;
    }

    if (selectedName === "" && !event.shiftKey) {
      return;
    }

    event.preventDefault();

    const mult = event.altKey ? Math.max(1, currentSettings().designerGridSize) : 1;
    const dx = step.dx * mult;
    const dy = step.dy * mult;

    const header = headerOf(this.host.model, this.host.index, selectedName);
    const element = this.host.elementOf(selectedName);
    if (!header || !element) {
      return;
    }

    const base = baseBox(header, element);
    const room = roomForElement(element);
    const floor = selectedName === "" ? MIN_FORM : MIN_CONTROL;
    const box = clampBox(
      event.shiftKey
        ? { ...base, width: base.width + dx, height: base.height + dy }
        : { ...base, left: base.left + dx, top: base.top + dy },
      room,
      floor,
    );

    this.host.writeBoxes(
      this.host.getExtras().size > 0 && !event.shiftKey
        ? this.groupMoves(selectedName, box, base)
        : [{ name: selectedName, box, sized: event.shiftKey }],
    );
  }

  private groupMoves(
    anchor: string,
    box: Box,
    from: Box,
  ): { name: string; box: Box; sized: boolean }[] {
    const dLeft = box.left - from.left;
    const dTop = box.top - from.top;
    const moves = [{ name: anchor, box, sized: false }];

    for (const name of this.host.getExtras()) {
      const header = headerOf(this.host.model, this.host.index, name);
      const element = this.host.elementFor(name);
      if (!header || !element) {
        continue;
      }

      const base = baseBox(header, element);
      moves.push({
        name,
        box: clampBox(
          { ...base, left: base.left + dLeft, top: base.top + dTop },
          roomForElement(element),
          MIN_CONTROL,
        ),
        sized: false,
      });
    }

    return moves;
  }

  private trackPlacing(event: PointerEvent): void {
    const placing = this.placing;
    if (!placing) {
      return;
    }

    const travelled =
      Math.abs(event.clientX - placing.startX) >= DRAG_THRESHOLD ||
      Math.abs(event.clientY - placing.startY) >= DRAG_THRESHOLD;
    if (!placing.moved && !travelled) {
      return;
    }

    placing.moved = true;
    if (!placing.element) {
      placing.element = document.createElement("div");
      placing.element.className = "dc-marquee";
      placing.element.dataset.placing = placing.kind;
      placing.host.appendChild(placing.element);
    }

    const zoom = this.host.drawnZoom();
    const room = placing.host.getBoundingClientRect();
    const leftPx = (Math.min(placing.startX, event.clientX) - room.left) / zoom;
    const topPx = (Math.min(placing.startY, event.clientY) - room.top) / zoom;
    const widthPx = Math.abs(event.clientX - placing.startX) / zoom;
    const heightPx = Math.abs(event.clientY - placing.startY) / zoom;
    placing.element.style.left = `${leftPx}px`;
    placing.element.style.top = `${topPx}px`;
    placing.element.style.width = `${widthPx}px`;
    placing.element.style.height = `${heightPx}px`;

    const curLeft = this.host.toPoints(event.clientX - room.left);
    const curTop = this.host.toPoints(event.clientY - room.top);
    this.host.updateBoundsReadout({
      name: placing.kind,
      box: {
        left: Math.min(placing.startLeft, curLeft),
        top: Math.min(placing.startTop, curTop),
        width: Math.max(MIN_CONTROL, Math.abs(curLeft - placing.startLeft)),
        height: Math.max(MIN_CONTROL, Math.abs(curTop - placing.startTop)),
      },
    });
    event.preventDefault();
  }

  private finishPlacing(event: PointerEvent): void {
    const placing = this.placing;
    this.placing = null;
    if (!placing) {
      return;
    }

    try {
      this.host.canvasScroll.releasePointerCapture(placing.pointerId);
    } catch {
      // Nothing was captured.
    }
    placing.element?.remove();

    const roomRect = placing.host.getBoundingClientRect();
    const curLeft = this.host.toPoints(event.clientX - roomRect.left);
    const curTop = this.host.toPoints(event.clientY - roomRect.top);
    const rawBox: Box = placing.moved
      ? {
          left: Math.min(placing.startLeft, curLeft),
          top: Math.min(placing.startTop, curTop),
          width: Math.max(MIN_CONTROL, Math.abs(curLeft - placing.startLeft)),
          height: Math.max(MIN_CONTROL, Math.abs(curTop - placing.startTop)),
        }
      : {
          left: placing.startLeft,
          top: placing.startTop,
          width: placing.width,
          height: placing.height,
        };

    this.disarmTool();
    this.insertControlInContainer(placing.kind, placing.parent, rawBox, event.altKey);
    event.preventDefault();
  }

  private insertControlInContainer(
    kind: string,
    parent: string,
    rawBox: Box,
    free = false,
  ): string | null {
    const room = roomOfContainer(this.host.canvasScroll, parent, (n) => this.host.elementFor(n));
    const dropBand =
      kind === "Frame" || kind === "MultiPage" || kind === "TabStrip"
        ? (kind === "Frame" ? FRAME_RULE_TOP : PAGE_STRIP_HEIGHT) / PT
        : 0;
    const box = clampBox(snappedBox(rawBox, null, free, dropBand), room, MIN_CONTROL);
    const name = this.host.index.freeName(kind);
    const captionAttr = CAPTIONED_CONTROL_KINDS.has(kind.toLowerCase()) ? ` Caption="${name}"` : "";
    const lines = this.host.model.getLinesContent();
    const edit = buildContainerAppendEdit(
      this.host.model,
      this.host.index,
      (n) => this.host.kindOf(n),
      lines,
      parent,
      (childIndent) => [
        `${" ".repeat(childIndent)}<${kind} Name="${name}"${captionAttr}` +
          ` Left="${Math.round(box.left)}" Top="${Math.round(box.top)}"` +
          ` Width="${Math.round(box.width)}" Height="${Math.round(box.height)}" />`,
      ],
    );
    if (!edit) {
      return null;
    }

    this.host.model.pushStackElement();
    this.host.model.pushEditOperations([], [edit], () => null);

    this.host.select(name);
    this.host.lintNow();
    return name;
  }

  private dropTool(x: number, y: number, free = false): string | null {
    const carrying = this.carrying;
    this.carrying = null;
    carrying?.ghost.remove();
    if (!carrying) {
      return null;
    }

    const where = this.containerAt(x, y);
    if (!where) {
      return null;
    }

    return this.insertControlInContainer(
      carrying.kind,
      where.parent,
      { left: where.left, top: where.top, width: carrying.width, height: carrying.height },
      free,
    );
  }
}
