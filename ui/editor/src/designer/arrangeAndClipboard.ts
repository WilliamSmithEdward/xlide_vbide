/*
 * Canvas context menus, arrangement/alignment, formatting (center/fit/grid),
 * z-order, tab-order dialog, container child insertion, and designer clipboard.
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { FormMarkupPayload } from "../bridge.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { MIN_CONTROL, type Box, type DesignerViewDeps } from "../designerTypes.js";
import { uiT } from "../i18n.js";
import { currentSettings } from "../settings.js";
import { showTabOrder, type OpenTabOrder } from "../taborderdialog.js";
import {
  blockOf,
  buildContainerAppendEdit,
  headerOf,
  readTopControlName,
  rewritePastedBlock,
  type HeaderLineIndex,
} from "./documentOps.js";
import { baseBox, clampBox, roomForElement } from "./geometry.js";

export interface ArrangeClipboardHost {
  readonly model: monaco.editor.ITextModel;
  readonly index: HeaderLineIndex;
  readonly canvasScroll: HTMLElement;
  readonly deps: DesignerViewDeps;
  getShownPayload(): FormMarkupPayload | null;
  getSelectedName(): string | null;
  selection(): string[];
  select(name: string, extend?: boolean, reveal?: boolean): void;
  dressSelection(): void;
  kindOf(name: string): string;
  parentOf(name: string): string;
  isContainer(name: string): boolean;
  elementFor(name: string): HTMLElement | null;
  openChildOf(container: string): string;
  openTab(tab: HTMLElement): string;
  setShownPage(containerKey: string, pageName: string): void;
  setShownTab(containerKey: string, tabIndex: number): void;
  writeBoxes(moves: { name: string; box: Box; sized: boolean }[]): boolean;
  lintNow(): void;
  deleteSelection(): boolean;
  deleteFromDocument(name: string): boolean;
}

/**
 * Owns context menus, arrangement, formatting, z-order, tab order dialog,
 * container child addition, and the in-app control clipboard.
 */
export class ArrangeClipboardController {
  private tabOrderDialog: OpenTabOrder | null = null;
  private clipboard: string[] | null = null;

  constructor(private readonly host: ArrangeClipboardHost) {}

  onCanvasMenu(event: MouseEvent): void {
    const target = event.target as HTMLElement;
    const strip = target.closest<HTMLElement>(".dc-page-strip");
    if (!strip?.dataset.container) {
      this.showArrangeMenu(event);
      return;
    }

    event.preventDefault();
    const container = strip.dataset.container;

    const tab = target.closest<HTMLElement>(".dc-page-tab");
    if (tab?.dataset.tab !== undefined) {
      this.host.openTab(tab);
    }

    const isTab = strip.dataset.kind === "TabStrip";
    const what = isTab ? "Tab" : "Page";
    const open = this.host.openChildOf(container);
    showContextMenu(event.clientX, event.clientY, [
      {
        label: uiT(isTab ? "ui.vbide.designer.menu.newTab" : "ui.vbide.designer.menu.newPage"),
        run: () => {
          this.addChild(container, what);
        },
      },
      {
        label: uiT(
          isTab ? "ui.vbide.designer.menu.deleteTab" : "ui.vbide.designer.menu.deletePage",
        ),
        enabled: open !== "",
        run: () => {
          this.host.deleteFromDocument(open);
        },
      },
    ]);
  }

  private showArrangeMenu(event: MouseEvent): void {
    const target = event.target as HTMLElement;
    const control = target.closest<HTMLElement>(".dc")?.dataset.control;
    if (
      control !== undefined &&
      !this.host.selection().some((one) => one.toLowerCase() === control.toLowerCase())
    ) {
      this.host.select(control);
    }

    const chosen = this.host.selection().filter((one) => one !== "");
    if (chosen.length === 0) {
      return;
    }

    event.preventDefault();
    const item = (label: string, how: string): ContextMenuItem => ({
      label,
      run: () => {
        this.arrange(how);
      },
    });

    const depth: ContextMenuItem[] = [
      {
        label: uiT("ui.vbide.designer.menu.bringToFront"),
        run: () => {
          this.zorder(chosen, true);
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.sendToBack"),
        run: () => {
          this.zorder(chosen, false);
        },
      },
    ];

    const clipboard: ContextMenuItem[] = [
      {},
      {
        label: uiT("ui.vbide.designer.menu.cut"),
        run: () => {
          this.say(this.cutSelection());
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.copy"),
        run: () => {
          this.say(this.copySelection());
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.paste"),
        enabled: this.clipboard !== null,
        run: () => {
          this.say(this.pasteClipboard());
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.duplicate"),
        run: () => {
          this.say(this.duplicateSelection());
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.delete"),
        run: () => {
          this.host.deleteSelection();
        },
      },
    ];

    const shaping: ContextMenuItem[] = [
      {},
      {
        label: uiT("ui.vbide.designer.menu.centerAcross"),
        run: () => {
          void this.sayLater(this.format("centreX"));
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.centerDown"),
        run: () => {
          void this.sayLater(this.format("centreY"));
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.sizeToFit"),
        run: () => {
          void this.sayLater(this.format("fit"));
        },
      },
      {
        label: uiT("ui.vbide.designer.menu.sizeToGrid"),
        run: () => {
          void this.sayLater(this.format("grid"));
        },
      },
    ];

    const order: ContextMenuItem[] = [
      {},
      {
        label: uiT("ui.vbide.designer.menu.tabOrder"),
        run: () => {
          this.showTabOrder();
        },
      },
    ];

    if (chosen.length < 2) {
      showContextMenu(event.clientX, event.clientY, [...depth, ...clipboard, ...shaping, ...order]);
      return;
    }

    showContextMenu(event.clientX, event.clientY, [
      ...depth,
      ...clipboard,
      ...shaping,
      ...order,
      {},
      item(uiT("ui.vbide.designer.menu.alignLeft"), "left"),
      item(uiT("ui.vbide.designer.menu.alignCenter"), "centreX"),
      item(uiT("ui.vbide.designer.menu.alignRight"), "right"),
      item(uiT("ui.vbide.designer.menu.alignTop"), "top"),
      item(uiT("ui.vbide.designer.menu.alignMiddle"), "centreY"),
      item(uiT("ui.vbide.designer.menu.alignBottom"), "bottom"),
      {},
      item(uiT("ui.vbide.designer.menu.sameWidth"), "width"),
      item(uiT("ui.vbide.designer.menu.sameHeight"), "height"),
      {},
      item(uiT("ui.vbide.designer.menu.spaceAcross"), "across"),
      item(uiT("ui.vbide.designer.menu.spaceDown"), "down"),
    ]);
  }

  showTabOrder(): string {
    const anchor = this.host.getSelectedName();
    const container =
      anchor === null || anchor === ""
        ? ""
        : this.host.kindOf(anchor) === "MultiPage"
          ? this.host.openChildOf(anchor) || anchor
          : this.host.kindOf(anchor) === "Page" || this.host.isContainer(anchor)
            ? anchor
            : this.host.parentOf(anchor);

    const controls = (this.host.getShownPayload()?.controls ?? [])
      .filter(
        (row) =>
          (row.parent ?? "").toLowerCase() === container.toLowerCase() &&
          row.type !== "Page" &&
          typeof row.tabIndex === "number",
      )
      .map((row) => ({
        name: row.name,
        type: row.type,
        tabIndex: row.tabIndex ?? 0,
        stops: row.tabStop !== false,
      }));

    if (controls.length === 0) {
      return uiT("ui.vbide.designer.status.nothingToOrder", {
        container: container === "" ? uiT("ui.vbide.designer.status.theForm") : container,
      });
    }

    const from =
      anchor === null || anchor === ""
        ? "the form is selected"
        : `${anchor} is a ${this.host.kindOf(anchor) || "control the canvas does not know"}`;

    this.tabOrderDialog = showTabOrder({
      container,
      controls,
      setIndex: (control, index) => {
        this.host.deps.setProperty(control, "TabIndex", String(index));
      },
      closed: () => {
        this.tabOrderDialog = null;
      },
    });
    return (
      `tab order for ${container === "" ? "the form" : container}: ${controls.length} control(s)` +
      ` (${from})`
    );
  }

  zorder(names: string[], front: boolean): string {
    if (names.length === 0) {
      return uiT("ui.vbide.designer.status.selectControlFirst");
    }

    for (const name of front ? names : [...names].reverse()) {
      this.host.deps.zorder(name, front);
    }

    return `${names.join(", ")} to the ${front ? "front" : "back"}`;
  }

  async format(how: string): Promise<string> {
    const names = this.host.selection().filter((one) => one !== "");
    if (names.length === 0) {
      return uiT("ui.vbide.designer.status.selectControlFirst");
    }

    const step = Math.max(1, currentSettings().designerGridSize);
    const startVersion = this.host.model.getAlternativeVersionId();
    const moves: { name: string; box: Box; sized: boolean }[] = [];

    for (const name of names) {
      const header = headerOf(this.host.model, this.host.index, name);
      const element = this.host.elementFor(name);
      if (!header || !element) {
        return uiT("ui.vbide.designer.status.cannotChangeSelected");
      }

      const box = baseBox(header, element);
      const wanted = { ...box };

      if (how === "centreX" || how === "centreY") {
        const room = roomForElement(element);
        if (!room) {
          return uiT("ui.vbide.designer.status.noContainerToCenter", { name });
        }

        if (how === "centreX") {
          wanted.left = Math.max(0, (room.width - box.width) / 2);
        } else {
          wanted.top = Math.max(0, (room.height - box.height) / 2);
        }
      } else if (how === "fit") {
        const natural = await this.host.deps.autoSize(name);
        if (this.host.model.isDisposed()) {
          return uiT("ui.vbide.designer.status.tabClosed");
        }
        if (this.host.model.getAlternativeVersionId() !== startVersion) {
          return uiT("ui.vbide.designer.status.docChangedMeasuring");
        }
        if (!natural) {
          return uiT("ui.vbide.designer.status.noContentsToSize", { name });
        }

        wanted.width = Math.max(MIN_CONTROL, natural.width);
        wanted.height = Math.max(MIN_CONTROL, natural.height);
      } else if (how === "grid") {
        wanted.left = Math.floor(box.left / step) * step;
        wanted.top = Math.floor(box.top / step) * step;
        wanted.width = Math.max(
          step,
          Math.ceil((box.left + box.width) / step) * step - wanted.left,
        );
        wanted.height = Math.max(
          step,
          Math.ceil((box.top + box.height) / step) * step - wanted.top,
        );
      } else {
        return uiT("ui.vbide.designer.status.unknownFormat", { how });
      }

      moves.push({
        name,
        box: how === "fit" ? wanted : clampBox(wanted, roomForElement(element), MIN_CONTROL),
        sized: how !== "centreX" && how !== "centreY",
      });
    }

    if (!this.host.writeBoxes(moves)) {
      return uiT("ui.vbide.designer.status.couldNotApplyChange");
    }

    this.host.lintNow();
    return `${how} on ${names.join(", ")}`;
  }

  arrange(how: string): string {
    const names = this.host.selection().filter((one) => one !== "");
    if (names.length < 2) {
      return uiT("ui.vbide.designer.status.needTwoControls");
    }

    const placed = names.map((name) => {
      const header = headerOf(this.host.model, this.host.index, name);
      const element = this.host.elementFor(name);
      return header && element ? { name, box: baseBox(header, element), element } : null;
    });
    if (placed.some((one) => one === null)) {
      return uiT("ui.vbide.designer.status.cannotChangeSelected");
    }

    const all = placed as { name: string; box: Box; element: HTMLElement }[];
    const anchor = all[0]?.box;
    if (!anchor) {
      return uiT("ui.vbide.designer.status.needTwoControls");
    }

    const sized = how === "width" || how === "height";

    const moves = all.map(({ name, box, element }) => {
      const wanted = { ...box };
      switch (how) {
        case "left":
          wanted.left = anchor.left;
          break;
        case "right":
          wanted.left = anchor.left + anchor.width - box.width;
          break;
        case "centreX":
          wanted.left = anchor.left + (anchor.width - box.width) / 2;
          break;
        case "top":
          wanted.top = anchor.top;
          break;
        case "bottom":
          wanted.top = anchor.top + anchor.height - box.height;
          break;
        case "centreY":
          wanted.top = anchor.top + (anchor.height - box.height) / 2;
          break;
        case "width":
          wanted.width = anchor.width;
          break;
        case "height":
          wanted.height = anchor.height;
          break;
        default:
          break;
      }

      return {
        name,
        box: clampBox(wanted, roomForElement(element), MIN_CONTROL),
        sized,
      };
    });

    if (how === "across" || how === "down") {
      const across = how === "across";
      const order = [...all].sort((a, b) =>
        across ? a.box.left - b.box.left : a.box.top - b.box.top,
      );
      const first = order[0]?.box ?? anchor;
      const last = order[order.length - 1]?.box ?? anchor;
      const span = across
        ? last.left + last.width - first.left
        : last.top + last.height - first.top;
      const filled = order.reduce((sum, one) => sum + (across ? one.box.width : one.box.height), 0);
      const gap = (span - filled) / Math.max(1, order.length - 1);

      let run = across ? first.left : first.top;
      for (const one of order) {
        const move = moves.find((each) => each.name === one.name);
        if (move) {
          move.box = across ? { ...one.box, left: run } : { ...one.box, top: run };
        }

        run += (across ? one.box.width : one.box.height) + gap;
      }
    }

    if (!this.host.writeBoxes(moves)) {
      return uiT("ui.vbide.designer.status.documentRefusedMove");
    }

    this.host.dressSelection();
    return `${how} across ${names.length} control(s)`;
  }

  addChild(container: string, what: "Page" | "Tab"): string {
    const kind = this.host.kindOf(container);
    if (what === "Page" ? kind !== "MultiPage" : kind !== "TabStrip") {
      return uiT("ui.vbide.designer.status.notContainerKind", {
        container,
        kind: what === "Page" ? "MultiPage" : "TabStrip",
      });
    }

    const lines = this.host.model.getLinesContent();
    const name = this.host.index.freeName(what);
    const edit = buildContainerAppendEdit(
      this.host.model,
      this.host.index,
      (n) => this.host.kindOf(n),
      lines,
      container,
      (childIndent) => [`${" ".repeat(childIndent)}<${what} Name="${name}" Caption="${name}" />`],
    );
    if (!edit) {
      return uiT("ui.vbide.designer.status.cannotAddToLine", { container });
    }

    this.host.model.pushStackElement();
    this.host.model.pushEditOperations([], [edit], () => null);

    if (what === "Page") {
      this.host.setShownPage(container.toLowerCase(), name);
    } else {
      this.host.setShownTab(container.toLowerCase(), Number.MAX_SAFE_INTEGER);
    }
    this.host.select(name);
    this.host.lintNow();
    return `added ${name}`;
  }

  private async sayLater(said: Promise<string>): Promise<void> {
    try {
      this.say(await said);
    } catch {
      this.host.deps.notify(uiT("ui.vbide.designer.status.operationFailed"));
    }
  }

  private say(said: string): void {
    if (!/^(copied|cut|pasted|centreX|centreY|fit|grid)/.test(said)) {
      this.host.deps.notify(said);
    }
  }

  private selectionBlocks(): string[] | null {
    const names = this.host.selection().filter((one) => one !== "");
    if (names.length === 0) {
      return null;
    }

    const lines = this.host.model.getLinesContent();
    const blocks: string[] = [];
    for (const name of names) {
      const span = blockOf(this.host.model, this.host.index, name);
      if (!span) {
        return null;
      }

      blocks.push(lines.slice(span.from - 1, span.to).join("\n"));
    }

    return blocks;
  }

  copySelection(): string {
    const blocks = this.selectionBlocks();
    if (!blocks) {
      return uiT("ui.vbide.designer.status.selectToCopy");
    }

    this.clipboard = blocks;
    const names = this.host.selection().filter((one) => one !== "");
    return `copied ${names.join(", ")}`;
  }

  cutSelection(): string {
    const copied = this.copySelection();
    if (!copied.startsWith("copied")) {
      return copied;
    }

    return this.host.deleteSelection()
      ? copied.replace("copied", "cut")
      : uiT("ui.vbide.designer.status.couldNotRemoveSelected");
  }

  duplicateSelection(): string {
    const blocks = this.selectionBlocks();
    if (!blocks) {
      return uiT("ui.vbide.designer.status.selectToDuplicate");
    }

    return this.pasteBlocks(blocks);
  }

  pasteClipboard(): string {
    return this.clipboard === null
      ? uiT("ui.vbide.designer.status.nothingToPaste")
      : this.pasteBlocks(this.clipboard);
  }

  private pasteBlocks(blocks: string[]): string {
    const anchor = this.host.getSelectedName();

    const copyingItself =
      anchor !== null &&
      anchor !== "" &&
      blocks.some((block) => readTopControlName(block).toLowerCase() === anchor.toLowerCase());

    const hostContainer =
      anchor === null || anchor === ""
        ? ""
        : copyingItself
          ? this.host.parentOf(anchor)
          : this.host.kindOf(anchor) === "Page" || this.host.isContainer(anchor)
            ? anchor
            : this.host.parentOf(anchor);

    const hostKind = hostContainer === "" ? "Form" : this.host.kindOf(hostContainer);
    for (const block of blocks) {
      const kind = /^\s*<([A-Za-z][\w.]*)/.exec(block)?.[1] ?? "";
      const wants = kind === "Page" ? "MultiPage" : kind === "Tab" ? "TabStrip" : null;
      if (wants !== null && hostKind !== wants) {
        return uiT("ui.vbide.designer.status.pasteOnlyInto", { kind, wants });
      }

      if (wants === null && (hostKind === "MultiPage" || hostKind === "TabStrip")) {
        return uiT("ui.vbide.designer.status.containerOnlyHolds", {
          hostKind,
          allowed: hostKind === "MultiPage" ? "Pages" : "Tabs",
        });
      }
    }

    const lines = this.host.model.getLinesContent();
    const taken = this.host.index.takenNames();
    const landed: string[] = [];

    const edit = buildContainerAppendEdit(
      this.host.model,
      this.host.index,
      (n) => this.host.kindOf(n),
      lines,
      hostContainer,
      (childIndent) => {
        const written: string[] = [];
        for (const block of blocks) {
          const rewritten = rewritePastedBlock(this.host.index, block, childIndent, taken);
          if (rewritten.topName !== null) {
            landed.push(rewritten.topName);
          }
          written.push(rewritten.text);
        }
        return written;
      },
    );
    if (!edit) {
      return hostContainer === ""
        ? uiT("ui.vbide.designer.status.cannotPasteIntoForm")
        : uiT("ui.vbide.designer.status.cannotPasteIntoContainer", { container: hostContainer });
    }

    this.host.model.pushStackElement();
    this.host.model.pushEditOperations([], [edit], () => null);

    for (const [at, name] of landed.entries()) {
      this.host.select(name, at > 0);
    }

    this.host.lintNow();
    return `pasted ${landed.join(", ")}`;
  }

  dispose(): void {
    this.tabOrderDialog?.dismiss();
    this.tabOrderDialog = null;
  }
}
