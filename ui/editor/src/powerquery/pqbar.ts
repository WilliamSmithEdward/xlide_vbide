import * as monaco from "monaco-editor/editor/editor.api.js";
import type { DocumentId } from "../documents.js";
import { isPowerQueryFace } from "../documents.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { onDidChangeUiLanguage, uiT } from "../i18n.js";
import { installSplitterDrag } from "../livedrag.js";
import { pqQueryGlyphClass } from "../membericons.js";
import { currentSettings } from "../settings.js";
import { formatMDocument } from "./mFormat.js";
import { getModelMParse } from "./mLanguage.js";
import {
  PqPreviewPane,
  insertStepIntoMFormulaDetailed,
  type PreviewRequestOptions,
} from "./pqpreview.js";
import { loadTargetLabel, type PowerQueryPreviewReply, type PowerQueryStore } from "./pqStore.js";
import { sf, sfSlot } from "../sf.js";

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
  private readonly unsubscribeLanguage: () => void;

  constructor(
    private readonly editor: monaco.editor.IStandaloneCodeEditor,
    private readonly store: PowerQueryStore,
    private readonly actions: PqCodeBarActions,
  ) {
    this.root = document.createElement("div");
    this.root.className = "pq-codebar";
    this.root.dataset.sf = sf("xl-pq-codebar");
    this.root.hidden = true;

    this.previewDrawer = document.createElement("div");
    this.previewDrawer.className = "pq-code-preview-drawer";
    this.previewDrawer.hidden = true;

    const left = document.createElement("div");
    left.className = "pq-codebar-left";
    left.dataset.sf = sfSlot("xl-pq-codebar", "@left");

    this.iconEl = document.createElement("span");
    this.iconEl.className = "codicon codicon-table member-tone-struct pq-codebar-icon";
    left.appendChild(this.iconEl);

    this.titleEl = document.createElement("span");
    this.titleEl.className = "pq-codebar-title";
    this.titleEl.dataset.sf = sfSlot("xl-pq-codebar", "@title");
    left.appendChild(this.titleEl);

    this.stepSelect = document.createElement("select");
    this.stepSelect.dataset.sf = sf("xl-select", "compact");
    this.stepSelect.className = "pq-codebar-steps";
    this.stepSelect.setAttribute("aria-label", uiT("ui.vbide.pq.bar.appliedStepAria"));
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
    this.loadBadge.title = uiT("ui.vbide.pq.bar.loadBadgeTitle");
    this.loadBadge.addEventListener("click", () => {
      if (this.activeId?.project) {
        this.actions.openModal(this.activeId.project, this.activeId.module, "lineage");
      }
    });
    left.appendChild(this.loadBadge);

    const right = document.createElement("div");
    right.className = "pq-codebar-actions";
    right.dataset.sf = sfSlot("xl-pq-codebar", "@actions");

    const runAction = (fn: () => void | Promise<void>): void => {
      if (this.busy) return;
      this.busy = true;
      this.syncDirtyState();
      Promise.resolve()
        .then(fn)
        .catch((err) => {
          const msg = err instanceof Error ? err.message : String(err);
          this.actions.onStatus?.(localizeHostMessage(msg, uiT), true);
        })
        .finally(() => {
          this.busy = false;
          this.syncDirtyState();
        });
    };

    this.applyBtn = this.makeBtn(
      uiT("ui.vbide.pq.apply"),
      "codicon-save",
      uiT("ui.vbide.pq.bar.applyTitle"),
      () => {
        if (
          this.activeId?.project &&
          this.store.isDirty(this.activeId.project, this.activeId.module)
        ) {
          const proj = this.activeId.project;
          const mod = this.activeId.module;
          runAction(() => this.actions.applyQuery(proj, mod));
        }
      },
    );
    this.applyBtn.classList.add("primary");

    this.discardBtn = this.makeBtn(
      uiT("ui.vbide.pq.bar.discard"),
      "codicon-discard",
      uiT("ui.vbide.pq.bar.discardTitle"),
      () => {
        if (
          this.activeId?.project &&
          this.store.isDirty(this.activeId.project, this.activeId.module)
        ) {
          this.actions.discardQuery?.(this.activeId.project, this.activeId.module);
        }
      },
    );
    this.discardBtn.hidden = true;

    this.formatBtn = this.makeBtn(
      uiT("ui.vbide.pq.bar.format"),
      "codicon-list-flat",
      uiT("ui.vbide.pq.bar.formatTitle"),
      () => {
        const model = this.editor.getModel();
        if (!model) return;
        const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
        const original = model.getValue();
        const formatted = formatMDocument(original, indent, model.getEOL());
        if (formatted !== original) {
          this.editor.pushUndoStop();
          this.editor.executeEdits("pq-format", [
            { range: model.getFullModelRange(), text: formatted },
          ]);
          this.editor.pushUndoStop();
        }
        this.editor.focus();
      },
    );

    this.previewBtn = this.makeBtn(
      uiT("ui.vbide.pq.bar.preview"),
      "codicon-preview",
      uiT("ui.vbide.pq.bar.previewTitle"),
      () => {
        this.togglePreviewDrawer();
      },
    );
    this.previewBtn.setAttribute("aria-pressed", "false");

    this.refreshBtn = this.makeBtn(
      uiT("ui.vbide.pq.bar.refresh"),
      "codicon-refresh",
      uiT("ui.vbide.pq.bar.refreshTitle"),
      () => {
        if (this.activeId?.project) {
          const proj = this.activeId.project;
          const mod = this.activeId.module;
          runAction(async () => {
            await this.actions.refreshQuery(proj, mod);
            this.store.invalidatePreview(proj, mod);
          });
        }
      },
    );

    this.modalBtn = this.makeBtn(
      uiT("ui.vbide.pq.bar.workbench"),
      "codicon-window",
      uiT("ui.vbide.pq.bar.workbenchTitle"),
      () => {
        if (this.activeId?.project) {
          this.actions.openModal(this.activeId.project, this.activeId.module);
        }
      },
    );

    right.append(
      this.applyBtn,
      this.discardBtn,
      this.formatBtn,
      this.previewBtn,
      this.refreshBtn,
      this.modalBtn,
    );
    this.root.append(left, right);

    if (this.actions.previewQuery) {
      const splitter = document.createElement("div");
      splitter.className = "pq-preview-splitter";
      splitter.tabIndex = 0;
      splitter.setAttribute("role", "separator");
      splitter.setAttribute("aria-orientation", "horizontal");
      splitter.setAttribute("aria-label", uiT("ui.vbide.pq.bar.resizeDrawerAria"));
      splitter.title = uiT("ui.vbide.pq.bar.resizeDrawerTitle");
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
              refusal: uiT("ui.vbide.host.pq.noActiveTab"),
            };
          }
          const proj = this.activeId.project;
          const qName = this.activeId.module;
          const formula =
            this.editor.getModel()?.getValue() ?? this.store.getEffectiveFormula(proj, qName);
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
          const inserted = insertStepIntoMFormulaDetailed(
            model.getValue(),
            stepName,
            mExprTemplate,
            indent,
          );
          if (!inserted) {
            this.actions.onStatus?.(
              "Step insertion requires a top-level 'let ... in <Step>' M query.",
              true,
            );
            return false;
          }
          this.editor.pushUndoStop();
          this.editor.executeEdits("pq-preview-insert-step", [
            { range: model.getFullModelRange(), text: inserted.formula },
          ]);
          this.editor.pushUndoStop();
          this.editor.focus();
          this.actions.onStatus?.(`Inserted step '${inserted.stepName}'.`);
          return true;
        },
        onStatus: (text, isErr) => this.actions.onStatus?.(text, isErr),
        isStale: () =>
          Boolean(
            this.activeId?.project &&
            this.store.isPreviewStale(
              this.activeId.project,
              this.activeId.module,
              this.previewPane?.getActiveStep() ?? null,
            ),
          ),
        onCollapsedChange: (collapsed) => {
          if (collapsed && this.previewMaximized) {
            this.previewMaximized = false;
            this.previewDrawer.classList.remove("maximized");
            this.applySavedDrawerHeight();
            this.previewPane?.syncMaximizedButton(false);
          }
          splitter.hidden = collapsed || this.previewMaximized;
          this.editor.layout();
        },
        onToggleMaximize: () => {
          this.previewMaximized = !this.previewMaximized;
          this.previewDrawer.classList.toggle("maximized", this.previewMaximized);
          if (!this.previewMaximized) {
            this.applySavedDrawerHeight();
          }
          splitter.hidden = this.previewMaximized;
          this.editor.layout();
          return this.previewMaximized;
        },
      });

      splitter.addEventListener("dblclick", () => {
        this.savedDrawerHeight = "";
        this.applySavedDrawerHeight();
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
          const nextH = Math.max(
            120,
            Math.min(maxH, Math.round(curH + (ev.key === "ArrowUp" ? step : -step))),
          );
          this.savedDrawerHeight = `${nextH}px`;
          this.applySavedDrawerHeight();
          this.editor.layout();
        } else if (ev.key === "Home") {
          ev.preventDefault();
          this.savedDrawerHeight = "";
          this.applySavedDrawerHeight();
          this.editor.layout();
        }
      });
      let dragHeight = 0;
      let dragMaxH = 180;
      this.abortSplitterDrag = installSplitterDrag(splitter, {
        positionOf: (ev) => ev.clientY,
        canStart: () => Boolean(this.previewPane && !this.previewPane.isCollapsed()),
        onStart: () => {
          dragHeight = this.previewDrawer.getBoundingClientRect().height;
          const parentH = this.previewDrawer.parentElement?.getBoundingClientRect().height ?? 600;
          dragMaxH = Math.max(180, Math.round(parentH * 0.78));
        },
        apply: (delta) => {
          dragHeight -= delta;
          const nextH = Math.max(120, Math.min(dragMaxH, Math.round(dragHeight)));
          this.savedDrawerHeight = `${nextH}px`;
          this.applySavedDrawerHeight();
        },
        settle: () => this.editor.layout(),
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
        if (
          (ev.ctrlKey || ev.metaKey) &&
          !ev.shiftKey &&
          !ev.altKey &&
          ev.keyCode === monaco.KeyCode.Enter
        ) {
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
    this.unsubscribeLanguage = onDidChangeUiLanguage(() => {
      this.refreshLocalization();
    });
  }

  runOrOpenPreview(): void {
    if (!this.previewPane || !this.activeId?.project) return;
    if (this.previewDrawer.hidden) {
      this.previewDrawer.hidden = false;
      this.previewBtn.classList.add("active");
      this.previewBtn.setAttribute("aria-pressed", "true");
      const cached =
        this.store.getPreview(this.activeId.project, this.activeId.module, null)?.reply ?? null;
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
      const cached =
        this.store.getPreview(this.activeId.project, this.activeId.module, null)?.reply ?? null;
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
        this.applySavedDrawerHeight();
        this.previewPane.syncMaximizedButton(false);
        if (this.drawerSplitter) this.drawerSplitter.hidden = false;
      }
    }
    this.editor.layout();
  }

  private setBtnText(btn: HTMLButtonElement, label: string, title: string): void {
    btn.title = title;
    const span = btn.querySelector(".pq-codebar-btn-label");
    if (span) {
      span.textContent = label;
    }
  }

  refreshLocalization(): void {
    this.stepSelect.setAttribute("aria-label", uiT("ui.vbide.pq.bar.appliedStepAria"));
    this.loadBadge.title = uiT("ui.vbide.pq.bar.loadBadgeTitle");
    if (this.drawerSplitter) {
      this.drawerSplitter.setAttribute("aria-label", uiT("ui.vbide.pq.bar.resizeDrawerAria"));
      this.drawerSplitter.title = uiT("ui.vbide.pq.bar.resizeDrawerTitle");
    }
    this.applyBtn.title = uiT("ui.vbide.pq.bar.applyTitle");
    this.setBtnText(
      this.discardBtn,
      uiT("ui.vbide.pq.bar.discard"),
      uiT("ui.vbide.pq.bar.discardTitle"),
    );
    this.setBtnText(
      this.formatBtn,
      uiT("ui.vbide.pq.bar.format"),
      uiT("ui.vbide.pq.bar.formatTitle"),
    );
    this.setBtnText(
      this.previewBtn,
      uiT("ui.vbide.pq.bar.preview"),
      uiT("ui.vbide.pq.bar.previewTitle"),
    );
    this.setBtnText(
      this.refreshBtn,
      uiT("ui.vbide.pq.bar.refresh"),
      uiT("ui.vbide.pq.bar.refreshTitle"),
    );
    this.setBtnText(
      this.modalBtn,
      uiT("ui.vbide.pq.bar.workbench"),
      uiT("ui.vbide.pq.bar.workbenchTitle"),
    );
    this.lastStepsSig = null;
    this.renderMeta();
    this.refreshStepsFromModel();
  }

  private applySavedDrawerHeight(): void {
    if (this.savedDrawerHeight) {
      this.previewDrawer.style.setProperty("--pq-drawer-height", this.savedDrawerHeight);
      this.previewDrawer.classList.add("pq-drawer-unbounded");
    } else {
      this.previewDrawer.style.removeProperty("--pq-drawer-height");
      this.previewDrawer.classList.remove("pq-drawer-unbounded");
    }
  }

  private makeBtn(
    label: string,
    codicon: string,
    title: string,
    onClick: () => void,
  ): HTMLButtonElement {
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
        this.applySavedDrawerHeight();
        this.previewPane?.syncMaximizedButton(false);
        if (this.drawerSplitter) this.drawerSplitter.hidden = false;
      }
      return;
    }
    const changedQuery =
      !this.activeId || this.activeId.project !== id.project || this.activeId.module !== id.module;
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
      label.textContent = dirty ? uiT("ui.vbide.pq.applyDirty") : uiT("ui.vbide.pq.apply");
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
        opt.textContent = uiT("ui.vbide.pq.bar.expression");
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
    this.unsubscribeLanguage();
    this.previewPane?.dispose();
    for (const d of this.disposables) {
      d.dispose();
    }
    this.previewDrawer.remove();
    this.root.remove();
  }
}
