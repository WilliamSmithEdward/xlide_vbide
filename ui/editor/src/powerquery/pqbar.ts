import * as monaco from "monaco-editor/editor/editor.api.js";
import type { DocumentId } from "../documents.js";
import { isPowerQueryFace } from "../documents.js";
import { pqQueryGlyphClass } from "../membericons.js";
import { currentSettings } from "../settings.js";
import { formatMDocument } from "./mFormat.js";
import { getModelMParse } from "./mLanguage.js";
import { insertStepIntoMFormulaDetailed } from "./pqmodal.js";
import { PqPreviewPane, type PreviewRequestOptions } from "./pqpreview.js";
import { loadTargetLabel, type PowerQueryPreviewReply, type PowerQueryStore } from "./pqStore.js";

export interface PqCodeBarActions {
  readonly applyQuery: (project: string, queryName: string) => void | Promise<void>;
  readonly discardQuery?: (project: string, queryName: string) => void;
  readonly refreshQuery: (project: string, queryName: string) => void | Promise<void>;
  readonly openModal: (project: string, queryName: string, tab?: "steps" | "lineage") => void;
  readonly onStatus?: (text: string, isError?: boolean) => void;
  readonly previewQuery?: (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ) => Promise<PowerQueryPreviewReply>;
}

/**
 * Compact header bar (+ resizable Live Data Preview drawer) shown above a Power Query M
 * Code View tab inside an EditorGroup.
 */
export class PqCodeBar {
  readonly root: HTMLElement;
  readonly previewDrawer: HTMLElement;
  private readonly iconEl: HTMLElement;
  private readonly titleEl: HTMLElement;
  private readonly stepSelect: HTMLSelectElement;
  private readonly loadBadge: HTMLButtonElement;
  private readonly applyBtn: HTMLButtonElement;
  private readonly discardBtn: HTMLButtonElement;
  private readonly formatBtn: HTMLButtonElement;
  private readonly previewBtn: HTMLButtonElement;
  private readonly refreshBtn: HTMLButtonElement;
  private readonly modalBtn: HTMLButtonElement;
  private readonly previewPane: PqPreviewPane | null;
  private readonly drawerSplitter: HTMLElement | null;

  private activeId: DocumentId | null = null;
  private stepLines: { key: string; name: string; line: number; endLine: number }[] = [];
  private lastStepsSig: string | null = null;
  private busy = false;
  private previewMaximized = false;
  private savedDrawerHeight = "";
  private abortSplitterDrag: (() => void) | null = null;
  private parseTimer: ReturnType<typeof setTimeout> | undefined;
  private readonly disposables: monaco.IDisposable[] = [];
  private readonly unsubscribeStore: () => void;
  private readonly unsubscribePreview: () => void;

  constructor(
    private readonly editor: monaco.editor.IStandaloneCodeEditor,
    private readonly store: PowerQueryStore,
    private readonly actions: PqCodeBarActions,
  ) {
    this.root = document.createElement("div");
    this.root.className = "pq-codebar";
    this.root.hidden = true;

    this.previewDrawer = document.createElement("div");
    this.previewDrawer.className = "pq-code-preview-drawer";
    this.previewDrawer.hidden = true;

    const left = document.createElement("div");
    left.className = "pq-codebar-left";

    this.iconEl = document.createElement("span");
    this.iconEl.className = "codicon codicon-table member-tone-struct pq-codebar-icon";
    left.appendChild(this.iconEl);

    this.titleEl = document.createElement("span");
    this.titleEl.className = "pq-codebar-title";
    left.appendChild(this.titleEl);

    this.stepSelect = document.createElement("select");
    this.stepSelect.className = "pq-codebar-steps";
    this.stepSelect.setAttribute("aria-label", "Applied step");
    this.stepSelect.addEventListener("change", () => {
      const hit = this.stepLines.find((s) => s.key === this.stepSelect.value);
      if (hit && hit.line > 0) {
        this.editor.revealLineInCenter(hit.line);
        this.editor.setPosition({ lineNumber: hit.line, column: 1 });
        this.editor.focus();
      }
    });
    this.stepSelect.addEventListener("keydown", (ev) => {
      if (ev.key === "Escape") {
        ev.preventDefault();
        this.editor.focus();
      }
    });
    left.appendChild(this.stepSelect);

    this.loadBadge = document.createElement("button");
    this.loadBadge.type = "button";
    this.loadBadge.className = "pq-codebar-badge";
    this.loadBadge.title = "Open Load Destination and Lineage in Power Query Workbench";
    this.loadBadge.addEventListener("click", () => {
      if (this.activeId?.project) {
        this.actions.openModal(this.activeId.project, this.activeId.module, "lineage");
      }
    });
    left.appendChild(this.loadBadge);

    const right = document.createElement("div");
    right.className = "pq-codebar-actions";

    const runAction = (fn: () => void | Promise<void>): void => {
      if (this.busy) return;
      this.busy = true;
      this.syncDirtyState();
      Promise.resolve()
        .then(fn)
        .catch((err) => {
          this.actions.onStatus?.(err instanceof Error ? err.message : String(err), true);
        })
        .finally(() => {
          this.busy = false;
          this.syncDirtyState();
        });
    };

    this.applyBtn = this.makeBtn("Apply", "codicon-save", "Apply M formula to workbook (Ctrl+S)", () => {
      if (this.activeId?.project && this.store.isDirty(this.activeId.project, this.activeId.module)) {
        const proj = this.activeId.project;
        const mod = this.activeId.module;
        runAction(() => this.actions.applyQuery(proj, mod));
      }
    });
    this.applyBtn.classList.add("primary");

    this.discardBtn = this.makeBtn("Discard", "codicon-discard", "Discard unsaved Power Query edits", () => {
      if (this.activeId?.project && this.store.isDirty(this.activeId.project, this.activeId.module)) {
        this.actions.discardQuery?.(this.activeId.project, this.activeId.module);
      }
    });
    this.discardBtn.hidden = true;

    this.formatBtn = this.makeBtn("Format", "codicon-list-flat", "Format Power Query M formula", () => {
      const model = this.editor.getModel();
      if (!model) return;
      const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
      const original = model.getValue();
      const formatted = formatMDocument(original, indent, model.getEOL());
      if (formatted !== original) {
        this.editor.pushUndoStop();
        this.editor.executeEdits("pq-format", [{ range: model.getFullModelRange(), text: formatted }]);
        this.editor.pushUndoStop();
      }
      this.editor.focus();
    });

    this.previewBtn = this.makeBtn("Preview", "codicon-preview", "Toggle live Power Query data preview (Ctrl+Enter)", () => {
      this.togglePreviewDrawer();
    });
    this.previewBtn.setAttribute("aria-pressed", "false");

    this.refreshBtn = this.makeBtn("Refresh", "codicon-refresh", "Refresh this query in Excel", () => {
      if (this.activeId?.project) {
        const proj = this.activeId.project;
        const mod = this.activeId.module;
        runAction(async () => {
          await this.actions.refreshQuery(proj, mod);
          this.store.invalidatePreview(proj, mod);
        });
      }
    });

    this.modalBtn = this.makeBtn("Workbench", "codicon-window", "Open in full Power Query Explorer & Editor modal", () => {
      if (this.activeId?.project) {
        this.actions.openModal(this.activeId.project, this.activeId.module);
      }
    });

    right.append(this.applyBtn, this.discardBtn, this.formatBtn, this.previewBtn, this.refreshBtn, this.modalBtn);
    this.root.append(left, right);

    if (this.actions.previewQuery) {
      const splitter = document.createElement("div");
      splitter.className = "pq-preview-splitter";
      splitter.tabIndex = 0;
      splitter.setAttribute("role", "separator");
      splitter.setAttribute("aria-orientation", "horizontal");
      splitter.setAttribute("aria-label", "Resize preview drawer");
      splitter.title = "Drag or use Up/Down arrows to resize preview drawer (double-click to reset)";
      this.drawerSplitter = splitter;

      this.previewPane = new PqPreviewPane({
        runPreview: async (reqOpts) => {
          if (!this.activeId?.project || !this.actions.previewQuery) {
            return {
              ok: false,
              source: reqOpts.mode,
              kind: "none",
              elapsedMs: 0,
              draft: false,
              truncated: false,
              refusal: "No active Power Query tab.",
            };
          }
          const proj = this.activeId.project;
          const qName = this.activeId.module;
          const formula = this.editor.getModel()?.getValue() ?? this.store.getEffectiveFormula(proj, qName);
          const isDirty = this.store.isDirty(proj, qName);
          const reply = await this.actions.previewQuery(proj, qName, {
            ...reqOpts,
            ...(isDirty ? { formula } : {}),
          });
          if (reply.ok && reqOpts.drillPath.length === 0) {
            this.store.setPreview(proj, qName, reqOpts.step, formula, reply);
          }
          return reply;
        },
        onInsertStep: (stepName, mExprTemplate) => {
          const model = this.editor.getModel();
          if (!model) return false;
          const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
          const inserted = insertStepIntoMFormulaDetailed(model.getValue(), stepName, mExprTemplate, indent);
          if (!inserted) {
            this.actions.onStatus?.("Step insertion requires a top-level 'let ... in <Step>' M query.", true);
            return false;
          }
          this.editor.pushUndoStop();
          this.editor.executeEdits("pq-preview-insert-step", [{ range: model.getFullModelRange(), text: inserted.formula }]);
          this.editor.pushUndoStop();
          this.editor.focus();
          this.actions.onStatus?.(`Inserted step '${inserted.stepName}'.`);
          return true;
        },
        onStatus: (text, isErr) => this.actions.onStatus?.(text, isErr),
        isStale: () =>
          Boolean(
            this.activeId?.project &&
              this.store.isPreviewStale(this.activeId.project, this.activeId.module, this.previewPane?.getActiveStep() ?? null),
          ),
        onCollapsedChange: (collapsed) => {
          if (collapsed && this.previewMaximized) {
            this.previewMaximized = false;
            this.previewDrawer.classList.remove("maximized");
            this.previewDrawer.style.height = this.savedDrawerHeight;
            this.previewDrawer.style.maxHeight = this.savedDrawerHeight ? "none" : "";
            this.previewPane?.syncMaximizedButton(false);
          }
          splitter.hidden = collapsed || this.previewMaximized;
          this.editor.layout();
        },
        onToggleMaximize: () => {
          this.previewMaximized = !this.previewMaximized;
          this.previewDrawer.classList.toggle("maximized", this.previewMaximized);
          if (this.previewMaximized) {
            // Use relative height so resizing the window never traps the drawer at a stale pixel height.
            this.previewDrawer.style.height = "72%";
            this.previewDrawer.style.maxHeight = "72%";
          } else {
            this.previewDrawer.style.height = this.savedDrawerHeight;
            this.previewDrawer.style.maxHeight = this.savedDrawerHeight ? "none" : "";
          }
          splitter.hidden = this.previewMaximized;
          this.editor.layout();
          return this.previewMaximized;
        },
      });

      splitter.addEventListener("dblclick", () => {
        this.savedDrawerHeight = "";
        this.previewDrawer.style.height = "";
        this.previewDrawer.style.maxHeight = "";
        this.editor.layout();
      });
      splitter.addEventListener("keydown", (ev) => {
        if (!this.previewPane || this.previewPane.isCollapsed()) return;
        if (ev.key === "ArrowUp" || ev.key === "ArrowDown") {
          ev.preventDefault();
          const step = ev.shiftKey ? 48 : 16;
          const curH = this.previewDrawer.getBoundingClientRect().height;
          const parentH = this.previewDrawer.parentElement?.getBoundingClientRect().height ?? 600;
          const maxH = Math.max(180, Math.round(parentH * 0.78));
          const nextH = Math.max(120, Math.min(maxH, Math.round(curH + (ev.key === "ArrowUp" ? step : -step))));
          this.savedDrawerHeight = `${nextH}px`;
          this.previewDrawer.style.height = this.savedDrawerHeight;
          this.previewDrawer.style.maxHeight = "none";
          this.editor.layout();
        } else if (ev.key === "Home") {
          ev.preventDefault();
          this.savedDrawerHeight = "";
          this.previewDrawer.style.height = "";
          this.previewDrawer.style.maxHeight = "";
          this.editor.layout();
        }
      });
      splitter.addEventListener("pointerdown", (ev) => {
        if (ev.button !== 0 || !this.previewPane || this.previewPane.isCollapsed()) return;
        ev.preventDefault();
        try {
          splitter.setPointerCapture(ev.pointerId);
        } catch {
          /* still tracked on splitter/window */
        }
        const startY = ev.clientY;
        const startH = this.previewDrawer.getBoundingClientRect().height;
        const parentH = this.previewDrawer.parentElement?.getBoundingClientRect().height ?? 600;
        const maxH = Math.max(180, Math.round(parentH * 0.78));
        let layoutRaf = 0;
        const onMove = (moveEv: PointerEvent): void => {
          const nextH = Math.max(120, Math.min(maxH, Math.round(startH - (moveEv.clientY - startY))));
          this.savedDrawerHeight = `${nextH}px`;
          this.previewDrawer.style.height = this.savedDrawerHeight;
          this.previewDrawer.style.maxHeight = "none";
          if (!layoutRaf) {
            layoutRaf = window.requestAnimationFrame(() => {
              layoutRaf = 0;
              this.editor.layout();
            });
          }
        };
        const onUp = (): void => {
          if (layoutRaf) {
            window.cancelAnimationFrame(layoutRaf);
            layoutRaf = 0;
            this.editor.layout();
          }
          if (this.abortSplitterDrag === onUp) {
            this.abortSplitterDrag = null;
          }
          try {
            splitter.releasePointerCapture(ev.pointerId);
          } catch {
            /* already released */
          }
          window.removeEventListener("pointermove", onMove);
          window.removeEventListener("pointerup", onUp);
          window.removeEventListener("pointercancel", onUp);
          splitter.removeEventListener("lostpointercapture", onUp);
        };
        this.abortSplitterDrag?.();
        this.abortSplitterDrag = onUp;
        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
        window.addEventListener("pointercancel", onUp);
        splitter.addEventListener("lostpointercapture", onUp);
      });

      this.previewDrawer.append(splitter, this.previewPane.root);
    } else {
      this.previewPane = null;
      this.drawerSplitter = null;
      this.previewBtn.hidden = true;
    }

    this.disposables.push(
      this.editor.onDidChangeCursorPosition(() => this.syncCaretStep()),
      this.editor.onKeyDown((ev) => {
        if (this.root.hidden || !this.previewPane) return;
        if ((ev.ctrlKey || ev.metaKey) && !ev.shiftKey && !ev.altKey && ev.keyCode === monaco.KeyCode.Enter) {
          ev.preventDefault();
          ev.stopPropagation();
          this.runOrOpenPreview();
        }
      }),
      this.editor.onDidChangeModelContent(() => {
        if (this.root.hidden) return;
        this.syncDirtyState();
        this.previewPane?.refreshStaleIndicator(true);
        if (this.parseTimer !== undefined) clearTimeout(this.parseTimer);
        this.parseTimer = setTimeout(() => {
          this.parseTimer = undefined;
          if (!this.root.hidden) this.refreshStepsFromModel();
        }, 120);
      }),
    );

    this.unsubscribeStore = this.store.onChanged(() => {
      if (!this.root.hidden) {
        this.renderMeta();
        this.previewPane?.refreshStaleIndicator();
      }
    });
    this.unsubscribePreview = this.store.onPreviewChanged(() => {
      if (!this.root.hidden) {
        this.previewPane?.refreshStaleIndicator();
      }
    });
  }

  runOrOpenPreview(): void {
    if (!this.previewPane || !this.activeId?.project) return;
    if (this.previewDrawer.hidden) {
      this.previewDrawer.hidden = false;
      this.previewBtn.classList.add("active");
      this.previewBtn.setAttribute("aria-pressed", "true");
      const cached = this.store.getPreview(this.activeId.project, this.activeId.module, null)?.reply ?? null;
      this.previewPane.setTargetQuery(this.activeId.module, cached, null);
      this.previewPane.setCollapsed(false);
      this.editor.layout();
    }
    void this.previewPane.triggerPreview();
  }

  togglePreviewDrawer(): void {
    if (!this.previewPane || !this.activeId?.project) return;
    const nextVisible = Boolean(this.previewDrawer.hidden);
    this.previewDrawer.hidden = !nextVisible;
    this.previewBtn.classList.toggle("active", nextVisible);
    this.previewBtn.setAttribute("aria-pressed", String(nextVisible));
    if (nextVisible) {
      const cached = this.store.getPreview(this.activeId.project, this.activeId.module, null)?.reply ?? null;
      this.previewPane.setTargetQuery(this.activeId.module, cached, null);
      this.previewPane.setCollapsed(false);
      if (!cached) {
        void this.previewPane.triggerPreview(undefined, null);
      }
    } else {
      this.previewPane.cancelInFlight();
      if (this.previewMaximized) {
        this.previewMaximized = false;
        this.previewDrawer.classList.remove("maximized");
        this.previewDrawer.style.height = this.savedDrawerHeight;
        this.previewDrawer.style.maxHeight = this.savedDrawerHeight ? "none" : "";
        this.previewPane.syncMaximizedButton(false);
        if (this.drawerSplitter) this.drawerSplitter.hidden = false;
      }
    }
    this.editor.layout();
  }

  private makeBtn(label: string, codicon: string, title: string, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "pq-codebar-btn";
    btn.title = title;
    const ic = document.createElement("span");
    ic.className = `codicon ${codicon}`;
    const tx = document.createElement("span");
    tx.className = "pq-codebar-btn-label";
    tx.textContent = label;
    btn.append(ic, tx);
    btn.addEventListener("click", onClick);
    return btn;
  }

  show(id: DocumentId | null): void {
    if (!id || !isPowerQueryFace(id)) {
      this.activeId = null;
      this.root.hidden = true;
      this.previewDrawer.hidden = true;
      this.previewBtn.classList.remove("active");
      this.previewBtn.setAttribute("aria-pressed", "false");
      this.previewPane?.cancelInFlight();
      if (this.previewMaximized) {
        this.previewMaximized = false;
        this.previewDrawer.classList.remove("maximized");
        this.previewDrawer.style.height = this.savedDrawerHeight;
        this.previewDrawer.style.maxHeight = this.savedDrawerHeight ? "none" : "";
        this.previewPane?.syncMaximizedButton(false);
        if (this.drawerSplitter) this.drawerSplitter.hidden = false;
      }
      return;
    }
    const changedQuery =
      !this.activeId ||
      this.activeId.project !== id.project ||
      this.activeId.module !== id.module;
    this.activeId = id;
    this.root.hidden = false;
    this.renderMeta();
    this.refreshStepsFromModel();
    if (changedQuery && !this.previewDrawer.hidden && this.previewPane && id.project) {
      const cached = this.store.getPreview(id.project, id.module, null)?.reply ?? null;
      this.previewPane.setTargetQuery(id.module, cached, null);
    }
  }

  private renderMeta(): void {
    const id = this.activeId;
    if (!id) return;
    const found = this.store.findQuery(id.project, id.module);
    const analysis = id.project ? this.store.getAnalysis(id.project, id.module) : null;
    this.iconEl.className = `codicon ${pqQueryGlyphClass(found?.query.isParameterQuery === true, analysis?.queryKind ?? "table")} pq-codebar-icon`;
    const groupName = found?.query.groupId
      ? found.workbook.groups.find((g) => g.id === found.query.groupId)?.name
      : undefined;

    this.titleEl.textContent = groupName ? `${groupName} / ${id.module}` : id.module;
    this.loadBadge.textContent = loadTargetLabel(found?.query.connection);
    this.syncDirtyState();
  }

  private syncDirtyState(): void {
    const id = this.activeId;
    if (!id) return;
    const proj = id.project ?? this.store.getSnapshot().workbooks[0]?.display;
    if (!proj) return;
    const dirty = this.store.isDirty(proj, id.module);
    this.applyBtn.classList.toggle("dirty", dirty);
    this.applyBtn.disabled = this.busy || !dirty;
    this.discardBtn.hidden = !dirty || !this.actions.discardQuery;
    this.discardBtn.disabled = this.busy || !dirty;
    this.formatBtn.disabled = this.busy;
    this.refreshBtn.disabled = this.busy;
    const label = this.applyBtn.querySelector(".pq-codebar-btn-label");
    if (label) {
      label.textContent = dirty ? "Apply *" : "Apply";
    }
  }

  private refreshStepsFromModel(): void {
    const model = this.editor.getModel();
    if (!model) {
      this.stepLines = [];
      this.lastStepsSig = null;
      this.stepSelect.replaceChildren();
      return;
    }
    const analysis = getModelMParse(model);
    const nextSteps = analysis.outline.map((item, idx) => ({
      key: `${idx}:${item.line}:${item.name}`,
      name: item.name,
      line: item.line,
      endLine: item.endLine,
    }));
    const sig = nextSteps.length === 0 ? "__EMPTY__" : nextSteps.map((s) => s.key).join("|");
    this.stepLines = nextSteps;

    if (sig !== this.lastStepsSig) {
      this.lastStepsSig = sig;
      const frag = document.createDocumentFragment();
      if (nextSteps.length === 0) {
        const opt = document.createElement("option");
        opt.value = "";
        opt.textContent = "(Expression)";
        frag.appendChild(opt);
      } else {
        for (const step of nextSteps) {
          const opt = document.createElement("option");
          opt.value = step.key;
          opt.textContent = step.name;
          frag.appendChild(opt);
        }
      }
      this.stepSelect.replaceChildren(frag);
    }
    this.syncCaretStep();
  }

  private syncCaretStep(): void {
    if (this.root.hidden || this.stepLines.length === 0) return;
    const line = this.editor.getPosition()?.lineNumber ?? 1;
    let active = this.stepLines[0]!;
    for (const step of this.stepLines) {
      if (line >= step.line && line <= step.endLine) {
        active = step;
        break;
      }
      if (step.line <= line) {
        active = step;
      }
    }
    this.stepSelect.value = active.key;
  }

  /** Toggles the live data preview drawer open/collapsed (used by Command Palette). */
  togglePreview(): void {
    if (!this.root.hidden && !this.previewBtn.hidden) {
      this.previewBtn.click();
    }
  }

  dispose(): void {
    this.abortSplitterDrag?.();
    if (this.parseTimer !== undefined) {
      clearTimeout(this.parseTimer);
      this.parseTimer = undefined;
    }
    this.unsubscribeStore();
    this.unsubscribePreview();
    this.previewPane?.dispose();
    for (const d of this.disposables) {
      d.dispose();
    }
    this.previewDrawer.remove();
    this.root.remove();
  }
}
