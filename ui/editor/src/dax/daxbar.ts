/*
 * The bar above a measure's or a DAX query's tab - or a PivotTable set's or an MDX query's - and
 * the results drawer under it: Run (F5) and the rows it gives, in the Power Query preview's grid,
 * which sorts, filters, profiles columns and exports, as DAX Studio's results grid does.
 *
 * A query's tab runs its text, or the part of it that is selected. An item's tab (a measure, a
 * set) runs the item as typed inside a query of its own, so a draft is tried before it reaches Excel.
 * One class serves both languages; a CodeBarFace says which, and what its items are called.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { DAX_FACE, type DocumentId } from "../documents.js";
import { PqPreviewPane } from "../powerquery/pqpreview.js";
import type { PowerQueryPreviewReply } from "../powerquery/pqStore.js";
import { isMeasureTab, measureNameOf } from "./daxStore.js";

/** What the bar says about an item's tab: a line of facts, and whether it has something to apply. */
export interface CodeBarItemInfo {
  readonly meta: string;
  readonly dirty: boolean;
}

/** Which language a bar serves, and what it calls things. */
export interface CodeBarFace {
  readonly face: string;
  readonly language: string;
  readonly languageId: string;
  /** The Monaco action F5 and Ctrl+Enter run; the host's F5 asks for it by this id. */
  readonly actionId: string;
  readonly isItem: (fullName: string) => boolean;
  readonly itemTitle: (fullName: string) => string;
  /** The word for running an item ("Evaluate"), its tooltip, and the Apply and Discard tooltips. */
  readonly evaluateTitle: string;
  readonly applyTitle: string;
  readonly discardTitle: string;
  readonly itemIcon: string;
}

export const DAX_BAR_FACE: CodeBarFace = {
  face: DAX_FACE,
  language: "DAX",
  languageId: "dax",
  actionId: "xlide.dax.run",
  isItem: isMeasureTab,
  itemTitle: (fullName) => `[${measureNameOf(fullName)}]`,
  evaluateTitle: "Evaluate the measure as typed, before applying it (F5)",
  applyTitle: "Apply the measure to Excel's Data Model (Ctrl+S)",
  discardTitle: "Discard what was typed and show Excel's formula again",
  itemIcon: "codicon-symbol-method",
};

export interface DaxBarActions {
  readonly run: (project: string, text: string, maxRows: number) => Promise<PowerQueryPreviewReply>;
  /** The query an item's text runs as. */
  readonly itemQuery: (project: string, fullName: string, text: string) => string;
  readonly itemInfo: (project: string, fullName: string) => CodeBarItemInfo | null;
  readonly apply: (project: string) => Promise<boolean>;
  readonly discard: (project: string, fullName: string) => void;
  readonly format: (project: string, fullName: string) => void;
  readonly newQuery: (project: string) => void;
  readonly onStatus?: (text: string, isError?: boolean) => void;
  /** Called with a callback that redraws the bar when the store changes; answers the unsubscribe. */
  readonly onChanged: (listener: () => void) => () => void;
}

export class DaxCodeBar {
  readonly root: HTMLElement;
  readonly previewDrawer: HTMLElement;
  private readonly iconEl: HTMLElement;
  private readonly titleEl: HTMLElement;
  private readonly metaEl: HTMLElement;
  private readonly runBtn: HTMLButtonElement;
  private readonly applyBtn: HTMLButtonElement;
  private readonly discardBtn: HTMLButtonElement;
  private readonly formatBtn: HTMLButtonElement;
  private readonly newQueryBtn: HTMLButtonElement;
  private readonly pane: PqPreviewPane;
  private readonly splitter: HTMLElement;
  private activeId: DocumentId | null = null;
  /** The last rows each tab ran to, so switching tabs shows each its own. */
  private readonly results = new Map<string, PowerQueryPreviewReply>();
  private savedHeight = "";
  private abortDrag: (() => void) | null = null;
  private readonly disposables: monaco.IDisposable[] = [];
  private readonly unsubscribe: () => void;

  constructor(
    private readonly editor: monaco.editor.IStandaloneCodeEditor,
    private readonly actions: DaxBarActions,
    private readonly face: CodeBarFace = DAX_BAR_FACE,
  ) {
    this.root = document.createElement("div");
    this.root.className = `pq-codebar dax-codebar ${face.face}-codebar`;
    this.root.hidden = true;

    this.previewDrawer = document.createElement("div");
    this.previewDrawer.className = "pq-code-preview-drawer dax-results-drawer";
    this.previewDrawer.hidden = true;

    const left = document.createElement("div");
    left.className = "pq-codebar-left";
    this.iconEl = document.createElement("span");
    this.iconEl.className = "codicon codicon-symbol-method dax-codebar-icon";
    this.titleEl = document.createElement("span");
    this.titleEl.className = "pq-codebar-title";
    this.metaEl = document.createElement("span");
    this.metaEl.className = "pq-codebar-badge dax-codebar-meta";
    left.append(this.iconEl, this.titleEl, this.metaEl);

    const right = document.createElement("div");
    right.className = "pq-codebar-actions";
    this.runBtn = this.makeBtn("Run", "codicon-play", "Run the query, or the selected part of it (F5)", () => { void this.runActive(); });
    this.applyBtn = this.makeBtn("Apply", "codicon-check", face.applyTitle, () => {
      if (this.activeId?.project) void this.actions.apply(this.activeId.project);
    });
    this.discardBtn = this.makeBtn("Discard", "codicon-discard", face.discardTitle, () => {
      if (this.activeId?.project) this.actions.discard(this.activeId.project, this.activeId.module);
    });
    this.formatBtn = this.makeBtn("Format", "codicon-list-flat", `Format the ${face.language} (Shift+Alt+F)`, () => {
      if (this.activeId?.project) this.actions.format(this.activeId.project, this.activeId.module);
    });
    this.newQueryBtn = this.makeBtn("New Query", "codicon-add", `Open a new ${face.language} query on this workbook's model`, () => {
      if (this.activeId?.project) this.actions.newQuery(this.activeId.project);
    });
    right.append(this.runBtn, this.applyBtn, this.discardBtn, this.formatBtn, this.newQueryBtn);
    this.root.append(left, right);

    this.pane = new PqPreviewPane({
      runPreview: async (opts) => {
        const id = this.activeId;
        if (!id?.project) {
          return { ok: false, source: "dax", kind: "none", elapsedMs: 0, draft: false, truncated: false, refusal: `No ${face.language} tab is active.` };
        }
        const reply = await this.actions.run(id.project, this.textToRun(id), opts.maxRows);
        this.results.set(this.keyOf(id), reply);
        return reply;
      },
      onStatus: (text, isError) => this.actions.onStatus?.(text, isError),
      onCollapsedChange: () => this.editor.layout(),
      variant: { title: "Results", runLabel: "Run", runTitle: "Run the query again (F5)" },
    });

    this.splitter = document.createElement("div");
    this.splitter.className = "pq-preview-splitter";
    this.splitter.setAttribute("role", "separator");
    this.splitter.setAttribute("aria-orientation", "horizontal");
    this.splitter.title = "Drag to resize the results (double-click to reset)";
    this.splitter.addEventListener("dblclick", () => {
      this.savedHeight = "";
      this.previewDrawer.style.height = "";
      this.previewDrawer.style.maxHeight = "";
      this.editor.layout();
    });
    this.splitter.addEventListener("pointerdown", (ev) => this.startDrag(ev));
    this.previewDrawer.append(this.splitter, this.pane.root);

    // F5 is claimed by the host and comes back as this action; Ctrl+Enter reaches the page itself.
    this.disposables.push(this.editor.addAction({
      id: face.actionId,
      label: `Run ${face.language}`,
      precondition: `editorLangId == ${face.languageId}`,
      keybindings: [monaco.KeyCode.F5, monaco.KeyMod.CtrlCmd | monaco.KeyCode.Enter],
      run: () => { void this.runActive(); },
    }));

    this.unsubscribe = this.actions.onChanged(() => this.render());
  }

  private keyOf(id: DocumentId): string {
    return `${(id.project ?? "").toLowerCase()}\0${id.module.toLowerCase()}`;
  }

  /** What Run sends: a measure as its query; a query's selection when one is made, else all of it. */
  private textToRun(id: DocumentId): string {
    const model = this.editor.getModel();
    const text = model?.getValue() ?? "";
    if (this.face.isItem(id.module)) return this.actions.itemQuery(id.project ?? "", id.module, text);
    const selection = this.editor.getSelection();
    if (model && selection && !selection.isEmpty()) {
      const picked = model.getValueInRange(selection);
      if (picked.trim().length > 0) return picked;
    }
    return text;
  }

  /** Runs the active tab and shows the results drawer. */
  async runActive(): Promise<void> {
    if (!this.activeId?.project || this.root.hidden) return;
    if (this.previewDrawer.hidden) {
      this.previewDrawer.hidden = false;
      this.pane.setTargetQuery(this.activeId.module, null, null);
      this.editor.layout();
    }
    const reply = await this.pane.triggerPreview();
    if (reply && (!reply.ok || reply.kind === "error")) {
      this.actions.onStatus?.(reply.evaluationError?.message ?? reply.refusal ?? "The query did not run.", true);
    }
  }

  show(id: DocumentId | null): void {
    if (!id || id.face !== this.face.face) {
      this.activeId = null;
      this.root.hidden = true;
      this.previewDrawer.hidden = true;
      this.pane.cancelInFlight();
      return;
    }
    const changed = !this.activeId || this.keyOf(this.activeId) !== this.keyOf(id);
    this.activeId = id;
    this.root.hidden = false;
    if (changed) {
      const cached = this.results.get(this.keyOf(id)) ?? null;
      this.previewDrawer.hidden = cached === null;
      if (cached) this.pane.setTargetQuery(id.module, cached, null);
    }
    this.render();
  }

  private render(): void {
    const id = this.activeId;
    if (!id || this.root.hidden) return;
    const project = id.project ?? "";
    if (this.face.isItem(id.module)) {
      const info = this.actions.itemInfo(project, id.module);
      this.iconEl.className = `codicon ${this.face.itemIcon} dax-codebar-icon dax-measure`;
      this.titleEl.textContent = this.face.itemTitle(id.module);
      this.metaEl.textContent = info?.meta ?? "";
      this.metaEl.hidden = this.metaEl.textContent.length === 0;
      this.runBtn.title = this.face.evaluateTitle;
      this.runBtn.querySelector(".pq-codebar-btn-label")!.textContent = "Evaluate";
      this.applyBtn.hidden = false;
      this.discardBtn.hidden = false;
      this.applyBtn.disabled = !info?.dirty;
      this.discardBtn.disabled = !info?.dirty;
    } else {
      this.iconEl.className = "codicon codicon-symbol-event dax-codebar-icon dax-query";
      this.titleEl.textContent = id.module;
      this.metaEl.textContent = `${this.face.language} query on ${project}`;
      this.metaEl.hidden = false;
      this.runBtn.title = "Run the query, or the selected part of it (F5)";
      this.runBtn.querySelector(".pq-codebar-btn-label")!.textContent = "Run";
      this.applyBtn.hidden = true;
      this.discardBtn.hidden = true;
    }
  }

  private startDrag(ev: PointerEvent): void {
    if (ev.button !== 0) return;
    ev.preventDefault();
    try {
      this.splitter.setPointerCapture(ev.pointerId);
    } catch {
      /* still tracked on the window */
    }
    const startY = ev.clientY;
    const startH = this.previewDrawer.getBoundingClientRect().height;
    const parentH = this.previewDrawer.parentElement?.getBoundingClientRect().height ?? 600;
    const maxH = Math.max(180, Math.round(parentH * 0.8));
    const onMove = (move: PointerEvent): void => {
      const next = Math.max(100, Math.min(maxH, Math.round(startH - (move.clientY - startY))));
      this.savedHeight = `${next}px`;
      this.previewDrawer.style.height = this.savedHeight;
      this.previewDrawer.style.maxHeight = "none";
      this.editor.layout();
    };
    const onUp = (): void => {
      if (this.abortDrag === onUp) this.abortDrag = null;
      try {
        this.splitter.releasePointerCapture(ev.pointerId);
      } catch {
        /* released already */
      }
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onUp);
    };
    this.abortDrag?.();
    this.abortDrag = onUp;
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onUp);
  }

  private makeBtn(label: string, codicon: string, title: string, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "pq-codebar-btn";
    btn.title = title;
    const icon = document.createElement("span");
    icon.className = `codicon ${codicon}`;
    const text = document.createElement("span");
    text.className = "pq-codebar-btn-label";
    text.textContent = label;
    btn.append(icon, text);
    btn.addEventListener("click", onClick);
    return btn;
  }

  dispose(): void {
    this.abortDrag?.();
    this.unsubscribe();
    this.pane.dispose();
    for (const one of this.disposables) one.dispose();
    this.root.remove();
    this.previewDrawer.remove();
  }
}
