/*
 * Designer view chrome construction, splitter interaction, markup handler annotations,
 * markup context menu, rename-control dialog, and block selection highlighting.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { SHORT_KIND, TOOL_ICON, type DesignerViewDeps } from "../designerTypes.js";
import type { DocumentId } from "../documents.js";
import { installEdgeScroll, type EdgeScroll } from "../edgescroll.js";
import { TOOLBOX } from "../formmarkuplang.js";
import { isImeComposing, uiT } from "../i18n.js";
import { installSplitterDrag } from "../livedrag.js";
import type { ControlHeaderLocation } from "../markupblock.js";
import { openModal } from "../modal.js";
import { currentSettings } from "../settings.js";
import { blockOf, type HeaderLineIndex } from "./documentOps.js";
import { sf, sfSlot } from "../sf.js";

export interface DesignerChrome {
  root: HTMLElement;
  markupHost: HTMLElement;
  markupHalf: HTMLElement;
  splitter: HTMLElement;
  canvasScroll: HTMLElement;
  hideMarkupButton: HTMLElement;
  hideCanvasButton: HTMLElement;
  notice: HTMLElement;
  errorStrip: HTMLElement;
  toolbox: HTMLElement;
  toolboxEdges: EdgeScroll;
  snapToggle: HTMLButtonElement;
  alignToggle: HTMLButtonElement;
  boundsReadout: HTMLSpanElement;
  zoomButton: HTMLButtonElement;
  retranslate(): void;
}

/** Builds the designer tab's DOM chrome: markup pane, splitter, toolbox strip, and canvas scroll. */
export function buildDesignerChrome(opts: {
  id: DocumentId;
  deps: DesignerViewDeps;
  onToggleCollapse: (which: "markup" | "canvas") => void;
  onToolboxPress: (event: PointerEvent) => void;
  onShowTabOrder: () => void;
  onSetZoom: (what: number | "fit") => void;
}): DesignerChrome {
  const { id, deps, onToggleCollapse, onToolboxPress, onShowTabOrder, onSetZoom } = opts;

  const root = document.createElement("div");
  root.className = "designer-view";
  root.dataset.sf = sf("xl-designer-view");
  root.dataset.module = id.module;
  root.dataset.project = id.project ?? "";

  const markupHost = document.createElement("div");
  markupHost.className = "designer-markup";
  markupHost.dataset.sf = sfSlot("xl-designer-view", "@markup");

  const splitter = document.createElement("div");
  splitter.className = "designer-splitter";
  splitter.setAttribute("role", "separator");
  splitter.setAttribute("aria-label", uiT("ui.vbide.designer.splitterAria"));
  splitter.title = uiT("ui.vbide.designer.splitterTitle");
  splitter.tabIndex = 0;

  const grip = document.createElement("div");
  grip.className = "designer-splitter-grip";
  splitter.appendChild(grip);

  const chevron =
    '<svg viewBox="0 0 10 10" aria-hidden="true"><path d="M2 6.5 L5 3.5 L8 6.5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>';

  const hideMarkupButton = document.createElement("button");
  hideMarkupButton.type = "button";
  hideMarkupButton.className = "designer-collapse designer-collapse-markup";
  hideMarkupButton.innerHTML = chevron;
  hideMarkupButton.addEventListener("click", (event) => {
    event.stopPropagation();
    onToggleCollapse("markup");
  });
  hideMarkupButton.addEventListener("dblclick", (event) => event.stopPropagation());
  hideMarkupButton.addEventListener("pointerdown", (event) => event.stopPropagation());

  const hideCanvasButton = document.createElement("button");
  hideCanvasButton.type = "button";
  hideCanvasButton.className = "designer-collapse designer-collapse-canvas";
  hideCanvasButton.innerHTML = chevron;
  hideCanvasButton.addEventListener("click", (event) => {
    event.stopPropagation();
    onToggleCollapse("canvas");
  });
  hideCanvasButton.addEventListener("dblclick", (event) => event.stopPropagation());
  hideCanvasButton.addEventListener("pointerdown", (event) => event.stopPropagation());

  splitter.append(hideMarkupButton, hideCanvasButton);

  const canvasHalf = document.createElement("div");
  canvasHalf.className = "designer-canvas-half";
  canvasHalf.dataset.sf = sfSlot("xl-designer-view", "@canvas-half");

  const toolboxRow = document.createElement("div");
  toolboxRow.className = "designer-toolbox";
  const toolbox = document.createElement("div");
  toolbox.className = "designer-toolbox-strip";
  toolbox.setAttribute("role", "toolbar");
  toolbox.setAttribute("aria-label", uiT("ui.vbide.designer.toolboxAria"));
  toolboxRow.appendChild(toolbox);
  for (const tool of TOOLBOX) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "designer-tool";
    button.dataset.kind = tool.kind;
    button.title = uiT("ui.vbide.designer.dragControlTitle", { kind: tool.kind });
    const glyph = document.createElement("span");
    glyph.className = "designer-tool-glyph";
    glyph.innerHTML =
      '<svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true" ' +
      'fill="none" stroke="currentColor" stroke-width="1.1" stroke-linecap="round" ' +
      `stroke-linejoin="round">${TOOL_ICON[tool.kind] ?? ""}</svg>`;
    button.append(glyph, document.createTextNode(SHORT_KIND[tool.kind] ?? tool.kind));
    toolbox.appendChild(button);
  }

  toolbox.addEventListener("pointerdown", onToolboxPress);

  const switchFor = (mode: "grid" | "objects", glyph: string): HTMLButtonElement => {
    const control = document.createElement("button");
    control.type = "button";
    control.className = "designer-snap";
    control.dataset.mode = mode;
    control.innerHTML =
      '<svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true" ' +
      `fill="none" stroke="currentColor" stroke-width="1.2" stroke-linecap="round">${glyph}</svg>`;
    control.addEventListener("click", () => {
      deps.changeSetting("designerSnap", currentSettings().designerSnap === mode ? "off" : mode);
    });
    toolboxRow.appendChild(control);
    return control;
  };

  const snapToggle = switchFor(
    "grid",
    '<g fill="currentColor" stroke="none">' +
      '<circle cx="4" cy="4" r="1"/><circle cx="8" cy="4" r="1"/><circle cx="12" cy="4" r="1"/>' +
      '<circle cx="4" cy="8" r="1"/><circle cx="8" cy="8" r="1"/><circle cx="12" cy="8" r="1"/>' +
      '<circle cx="4" cy="12" r="1"/><circle cx="8" cy="12" r="1"/><circle cx="12" cy="12" r="1"/>' +
      "</g>",
  );
  const alignToggle = switchFor(
    "objects",
    '<path d="M3 1.5v13"/><path d="M13 1.5v13"/><rect x="5.5" y="5" width="5" height="6" rx="1"/>',
  );

  const tabOrder = document.createElement("button");
  tabOrder.type = "button";
  tabOrder.className = "designer-taborder";
  tabOrder.title = uiT("ui.vbide.designer.tabOrderTitle");
  tabOrder.setAttribute("aria-label", uiT("ui.vbide.designer.tabOrderAria"));
  tabOrder.innerHTML =
    '<svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true" ' +
    'fill="none" stroke="currentColor" stroke-width="1.2" stroke-linecap="round" ' +
    'stroke-linejoin="round">' +
    '<path d="M2.5 4h6"/><path d="M2.5 8h6"/><path d="M2.5 12h6"/>' +
    '<path d="M11 3.5v9"/><path d="M8.75 10.25 11 12.5l2.25-2.25"/>' +
    "</svg>";
  tabOrder.addEventListener("click", onShowTabOrder);
  toolboxRow.appendChild(tabOrder);

  const boundsReadout = document.createElement("span");
  boundsReadout.className = "designer-bounds";
  boundsReadout.setAttribute("aria-live", "polite");
  toolboxRow.appendChild(boundsReadout);

  const zoomButton = document.createElement("button");
  zoomButton.type = "button";
  zoomButton.className = "designer-zoom";
  zoomButton.title = uiT("ui.vbide.designer.zoomTitle");
  zoomButton.textContent = "100%";
  zoomButton.addEventListener("click", (event) => {
    const box = zoomButton.getBoundingClientRect();
    showContextMenu(Math.round(box.left), Math.round(box.bottom + 2), [
      ...[0.5, 0.75, 1, 1.5, 2].map((factor) => ({
        label: `${Math.round(factor * 100)}%`,
        run: () => {
          onSetZoom(factor);
        },
      })),
      {},
      {
        label: uiT("ui.vbide.designer.zoomFit"),
        run: () => {
          onSetZoom("fit");
        },
      },
    ]);
    event.preventDefault();
  });
  toolboxRow.appendChild(zoomButton);

  canvasHalf.appendChild(toolboxRow);
  const toolboxEdges = installEdgeScroll(toolbox, "toolbar-edge");

  const canvasScroll = document.createElement("div");
  canvasScroll.className = "designer-canvas-scroll";
  canvasScroll.dataset.sf = sfSlot("xl-designer-view", "@canvas-scroll");
  canvasScroll.tabIndex = -1;
  canvasHalf.appendChild(canvasScroll);

  const notice = document.createElement("div");
  notice.className = "designer-notice";
  notice.dataset.sf = sf("xl-designer-notice");
  notice.hidden = true;
  canvasHalf.appendChild(notice);

  const errorStrip = document.createElement("div");
  errorStrip.className = "designer-error";
  errorStrip.dataset.sf = sfSlot("xl-designer-view", "@error");
  errorStrip.setAttribute("role", "alert");
  errorStrip.hidden = true;

  const markupHalf = document.createElement("div");
  markupHalf.className = "designer-markup-half";
  markupHalf.dataset.sf = sfSlot("xl-designer-view", "@markup-half");
  markupHalf.append(markupHost, errorStrip);

  root.append(markupHalf, splitter, canvasHalf);

  const retranslate = (): void => {
    splitter.setAttribute("aria-label", uiT("ui.vbide.designer.splitterAria"));
    splitter.title = uiT("ui.vbide.designer.splitterTitle");
    toolbox.setAttribute("aria-label", uiT("ui.vbide.designer.toolboxAria"));
    for (const btn of toolbox.querySelectorAll<HTMLButtonElement>(".designer-tool")) {
      const kind = btn.dataset.kind;
      if (kind) {
        btn.title = uiT("ui.vbide.designer.dragControlTitle", { kind });
      }
    }
    tabOrder.title = uiT("ui.vbide.designer.tabOrderTitle");
    tabOrder.setAttribute("aria-label", uiT("ui.vbide.designer.tabOrderAria"));
    zoomButton.title = uiT("ui.vbide.designer.zoomTitle");
  };

  return {
    root,
    markupHost,
    markupHalf,
    splitter,
    canvasScroll,
    hideMarkupButton,
    hideCanvasButton,
    notice,
    errorStrip,
    toolbox,
    toolboxEdges,
    snapToggle,
    alignToggle,
    boundsReadout,
    zoomButton,
    retranslate,
  };
}

/** Wires splitter dragging, double-click orientation flip, and keyboard resize. */
export function installDesignerSplitter(opts: {
  splitter: HTMLElement;
  markupHalf: HTMLElement;
  getOrientation: () => "stacked" | "beside";
  setOrientation: (orientation: "stacked" | "beside") => void;
  layout: () => void;
}): () => void {
  const { splitter, markupHalf, getOrientation, setOrientation, layout } = opts;
  let startSize = 0;
  let totalDelta = 0;
  const isHalfCollapsed = (): boolean => {
    const parent = splitter.parentElement;
    return (
      parent !== null &&
      (parent.classList.contains("hide-markup") || parent.classList.contains("hide-canvas"))
    );
  };
  const isRtlContainer = (): boolean =>
    getComputedStyle(splitter.parentElement ?? splitter).direction === "rtl";
  const endDrag = installSplitterDrag(splitter, {
    positionOf: (event) => (getOrientation() === "beside" ? event.clientX : event.clientY),
    canStart: () => !isHalfCollapsed(),
    onStart: () => {
      splitter.classList.add("dragging");
      const box = markupHalf.getBoundingClientRect();
      startSize = getOrientation() === "beside" ? box.width : box.height;
      totalDelta = 0;
    },
    apply: (delta) => {
      totalDelta += delta;
      const parentBox = markupHalf.parentElement?.getBoundingClientRect();
      if (getOrientation() === "beside") {
        const dirSign = isRtlContainer() ? -1 : 1;
        const max = parentBox ? Math.max(160, parentBox.width - 168) : Number.POSITIVE_INFINITY;
        const width = Math.min(max, Math.max(160, startSize + totalDelta * dirSign));
        markupHalf.style.setProperty("--designer-markup-size", `${width}px`);
      } else {
        const max = parentBox ? Math.max(80, parentBox.height - 120) : Number.POSITIVE_INFINITY;
        const height = Math.min(max, Math.max(80, startSize - totalDelta));
        markupHalf.style.setProperty("--designer-markup-size", `${height}px`);
      }
    },
    settle: () => {
      splitter.classList.remove("dragging");
      layout();
    },
  });

  splitter.addEventListener("dblclick", () => {
    if (isHalfCollapsed()) {
      return;
    }
    setOrientation(getOrientation() === "stacked" ? "beside" : "stacked");
  });

  splitter.addEventListener("keydown", (event) => {
    if (isImeComposing(event) || isHalfCollapsed()) {
      return;
    }
    const orientation = getOrientation();
    if (event.key === "Enter") {
      event.preventDefault();
      setOrientation(orientation === "stacked" ? "beside" : "stacked");
      return;
    }

    const rtlBeside = orientation === "beside" && isRtlContainer();
    const grow = orientation === "beside" ? (rtlBeside ? "ArrowLeft" : "ArrowRight") : "ArrowUp";
    const shrink =
      orientation === "beside" ? (rtlBeside ? "ArrowRight" : "ArrowLeft") : "ArrowDown";
    if (event.key !== grow && event.key !== shrink) {
      return;
    }
    event.preventDefault();
    const box = markupHalf.getBoundingClientRect();
    const parentBox = markupHalf.parentElement?.getBoundingClientRect();
    const min = orientation === "beside" ? 160 : 80;
    const total = parentBox ? (orientation === "beside" ? parentBox.width : parentBox.height) : 0;
    const max =
      total > 0
        ? Math.max(min, total - (orientation === "beside" ? 168 : 120))
        : Number.POSITIVE_INFINITY;
    const raw =
      (orientation === "beside" ? box.width : box.height) + (event.key === grow ? 24 : -24);
    const size = Math.min(max, Math.max(min, raw));
    markupHalf.style.setProperty("--designer-markup-size", `${size}px`);
    layout();
  });

  return endDrag;
}

/**
 * Manages markup-editor handler annotations, block selection highlights, click/menu
 * jumps to code-behind handlers, and the Rename Control modal dialog.
 */
export class MarkupAnnotationsController {
  private blockMarks: string[] = [];
  private handlerMarks: string[] = [];
  private handlerRead = 0;
  private readonly handlerLines = new Map<number, { name: string; line: number }[]>();
  private renameControlDialog: { dismiss: () => void } | null = null;

  constructor(
    private readonly editor: monaco.editor.IStandaloneCodeEditor,
    private readonly model: monaco.editor.ITextModel,
    private readonly index: HeaderLineIndex,
    private readonly deps: DesignerViewDeps,
  ) {}

  refreshHandlers(): void {
    void this.paintHandlers();
  }

  onMarkupClick(event: monaco.editor.IEditorMouseEvent): void {
    const at = event.target.position;
    if (!at || event.event.rightButton) {
      return;
    }

    if (at.column < this.model.getLineMaxColumn(at.lineNumber)) {
      return;
    }

    const found = this.handlerLines.get(at.lineNumber);
    if (found && found.length > 0) {
      this.deps.openHandler(found[0]!.line);
    }
  }

  onMarkupMenu(event: monaco.editor.IEditorMouseEvent): void {
    const line = event.target.position?.lineNumber;
    if (line === undefined) {
      return;
    }

    const clickCol = event.target.position?.column ?? 1;
    let chosen: ControlHeaderLocation | null = null;
    for (const loc of this.index.ensure().values()) {
      if (loc.line !== line) {
        continue;
      }
      if (!chosen || loc.openCol + 1 <= clickCol) {
        chosen = loc;
      }
    }
    if (!chosen) {
      return;
    }

    event.event.preventDefault();
    event.event.stopPropagation();

    const name = chosen.name;
    const lowerTag = chosen.tagName.toLowerCase();
    const isForm = lowerTag === "form";
    const isTab = lowerTag === "tab";
    const handlers = this.handlerLines.get(line) ?? [];
    const items: ContextMenuItem[] = handlers.map((handler) => ({
      label: uiT("ui.vbide.designer.menu.goToHandler", { name: handler.name }),
      run: () => this.deps.openHandler(handler.line),
    }));

    if (!isTab) {
      items.push({
        label: uiT("ui.vbide.designer.menu.addEvent"),
        run: () => this.deps.eventStub(isForm ? null : name),
      });
    }

    if (!isForm && !isTab) {
      items.push({
        label: uiT("ui.vbide.designer.menu.renameControl", { name }),
        run: () => this.openRenameControlDialog(name),
      });
    }

    if (items.length === 0) {
      return;
    }

    showContextMenu(event.event.posx, event.event.posy, items);
  }

  private openRenameControlDialog(name: string): void {
    this.renameControlDialog?.dismiss();
    const modal = openModal({
      backdropId: "designer-rename-backdrop",
      cardId: "designer-rename-card",
      label: uiT("ui.vbide.designer.renameControlTitle", { name }),
      role: "dialog",
      closed: () => {
        if (this.renameControlDialog === modal) {
          this.renameControlDialog = null;
        }
      },
    });
    this.renameControlDialog = modal;
    const { card, dismiss } = modal;

    const title = document.createElement("h2");
    title.className = "modal-title";
    title.textContent = uiT("ui.vbide.designer.renameControlTitle", { name });

    const field = document.createElement("label");
    field.className = "designer-rename-field";
    const fieldLabel = document.createElement("span");
    fieldLabel.textContent = uiT("ui.vbide.designer.newControlNameLabel");
    const input = document.createElement("input");
    input.type = "text";
    input.dataset.sf = sf("xl-field");
    input.value = name;
    input.autocomplete = "off";
    input.spellcheck = false;
    field.append(fieldLabel, input);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "modal-button";
    cancel.textContent = uiT("ui.vbide.common.cancel");
    cancel.addEventListener("click", () => dismiss());

    const submit = (): void => {
      const wanted = input.value.trim();
      dismiss();
      if (this.model.isDisposed()) {
        return;
      }
      if (wanted && wanted !== name) {
        this.deps.setProperty(name, "Name", wanted);
      }
    };

    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "modal-button primary";
    ok.textContent = uiT("ui.vbide.designer.renameButton");
    ok.addEventListener("click", submit);

    input.addEventListener("keydown", (e) => {
      if (isImeComposing(e)) {
        return;
      }
      if (e.key === "Enter") {
        e.preventDefault();
        submit();
      }
    });

    buttons.append(ok, cancel);
    card.append(title, field, buttons);
    input.focus();
    input.select();
  }

  async paintHandlers(): Promise<void> {
    const ticket = ++this.handlerRead;
    let procedures: Awaited<ReturnType<typeof this.deps.handlers>>;
    try {
      procedures = await this.deps.handlers();
    } catch {
      return;
    }
    if (ticket !== this.handlerRead) {
      return;
    }

    if (this.model.isDisposed()) {
      return;
    }

    if (procedures === null) {
      return;
    }

    const byControl = new Map<string, { name: string; line: number }[]>();
    for (const procedure of procedures) {
      if (procedure.kind === "Enum" || procedure.kind === "Type") {
        continue;
      }
      const at = procedure.name.lastIndexOf("_");
      if (at <= 0) {
        continue;
      }

      const control = procedure.name.slice(0, at).toLowerCase();
      byControl.set(control, [
        ...(byControl.get(control) ?? []),
        { name: procedure.name, line: procedure.line },
      ]);
    }

    this.handlerLines.clear();

    const byLine = new Map<number, { name: string; line: number }[]>();
    for (const loc of this.index.ensure().values()) {
      const isForm = loc.tagName.toLowerCase() === "form";
      const found = [
        ...(byControl.get(loc.name.toLowerCase()) ?? []),
        ...(isForm ? (byControl.get("userform") ?? []) : []),
      ];
      if (found.length === 0) {
        continue;
      }
      let existing = byLine.get(loc.line);
      if (!existing) {
        existing = [];
        byLine.set(loc.line, existing);
      }
      for (const h of found) {
        if (!existing.some((e) => e.name === h.name)) {
          existing.push(h);
        }
      }
    }

    const marks: monaco.editor.IModelDeltaDecoration[] = [];
    for (const [lineNum, found] of byLine) {
      if (lineNum < 1 || lineNum > this.model.getLineCount()) {
        continue;
      }
      this.handlerLines.set(lineNum, found);
      const column = this.model.getLineMaxColumn(lineNum);
      marks.push({
        range: new monaco.Range(lineNum, column, lineNum, column),
        options: {
          after: {
            content: uiT(
              found.length > 1
                ? "ui.vbide.designer.handlerEventMany"
                : "ui.vbide.designer.handlerEventOne",
              { names: found.map((one) => one.name).join(", ") },
            ),
            inlineClassName: "designer-handler-mark",
            cursorStops: monaco.editor.InjectedTextCursorStops.None,
          },
          showIfCollapsed: true,
        },
      });
    }

    this.handlerMarks = this.editor.deltaDecorations(this.handlerMarks, marks);
  }

  /** Highlights the selected control's block in the markup editor and optionally moves the caret. */
  revealInMarkup(name: string, moveCaret = true): void {
    const block = blockOf(this.model, this.index, name);
    if (!block) {
      return;
    }

    this.blockMarks = this.editor.deltaDecorations(
      this.blockMarks,
      name === ""
        ? []
        : [
            {
              range: new monaco.Range(
                block.from,
                1,
                block.to,
                this.model.getLineMaxColumn(block.to),
              ),
              options: {
                isWholeLine: true,
                className: "designer-block-mark",
                overviewRuler: {
                  color: "rgba(100, 160, 255, 0.5)",
                  position: monaco.editor.OverviewRulerLane.Left,
                },
              },
            },
          ],
    );

    if (!moveCaret) {
      return;
    }

    this.editor.setPosition({
      lineNumber: block.from,
      column: this.model.getLineMaxColumn(block.from),
    });
    this.editor.revealLineInCenterIfOutsideViewport(block.from);
  }

  dispose(): void {
    this.renameControlDialog?.dismiss();
    this.renameControlDialog = null;
  }
}
