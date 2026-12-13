import * as monaco from "monaco-editor/editor/editor.api.js";
import type { DocumentId } from "../documents.js";
import { isPowerQueryFace } from "../documents.js";
import { currentSettings } from "../settings.js";
import { formatMDocument } from "./mFormat.js";
import { getModelMAnalysis } from "./mLanguage.js";
import { insertStepIntoMFormula } from "./pqmodal.js";
import { PqPreviewPane, type PreviewRequestOptions } from "./pqpreview.js";
import { loadTargetLabel, type PowerQueryPreviewReply, type PowerQueryStore } from "./pqStore.js";

export interface PqCodeBarActions {
  readonly applyQuery: (project: string, queryName: string) => void;
  readonly refreshQuery: (project: string, queryName: string) => void;
  readonly openModal: (project: string, queryName: string) => void;
  readonly previewQuery?: (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ) => Promise<PowerQueryPreviewReply>;
}

/**
 * Compact header bar (+ collapsible Live Data Preview drawer) shown above a Power Query M
 * Code View tab inside an EditorGroup.
 */
export class PqCodeBar {
  readonly root: HTMLElement;
  readonly previewDrawer: HTMLElement;
  private readonly titleEl: HTMLElement;
  private readonly stepSelect: HTMLSelectElement;
  private readonly loadBadge: HTMLElement;
  private readonly applyBtn: HTMLButtonElement;
  private readonly formatBtn: HTMLButtonElement;
  private readonly previewBtn: HTMLButtonElement;
  private readonly refreshBtn: HTMLButtonElement;
  private readonly modalBtn: HTMLButtonElement;
  private readonly previewPane: PqPreviewPane | null;

  private activeId: DocumentId | null = null;
  private stepLines: { key: string; name: string; line: number; endLine: number }[] = [];
  private parseTimer: ReturnType<typeof setTimeout> | undefined;
  private readonly disposables: monaco.IDisposable[] = [];
  private readonly unsubscribeStore: () => void;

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

    const icon = document.createElement("span");
    icon.className = "codicon codicon-table pq-codebar-icon";
    left.appendChild(icon);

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

    this.loadBadge = document.createElement("span");
    this.loadBadge.className = "pq-codebar-badge";
    left.appendChild(this.loadBadge);

    const right = document.createElement("div");
    right.className = "pq-codebar-actions";

    this.applyBtn = this.makeBtn("Apply", "codicon-save", "Apply M formula to workbook (Ctrl+S)", () => {
      if (this.activeId?.project) {
        this.actions.applyQuery(this.activeId.project, this.activeId.module);
      }
    });
    this.applyBtn.classList.add("primary");

    this.formatBtn = this.makeBtn("Format", "codicon-list-flat", "Format Power Query M formula", () => {
      const model = this.editor.getModel();
      if (!model) return;
      const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
      const original = model.getValue();
      const formatted = formatMDocument(original, indent);
      if (formatted !== original) {
        this.editor.pushUndoStop();
        this.editor.executeEdits("pq-format", [{ range: model.getFullModelRange(), text: formatted }]);
        this.editor.pushUndoStop();
      }
      this.editor.focus();
    });

    this.previewBtn = this.makeBtn("Preview", "codicon-preview", "Toggle live Power Query data preview", () => {
      this.togglePreviewDrawer();
    });

    this.refreshBtn = this.makeBtn("Refresh", "codicon-refresh", "Refresh this query in Excel", () => {
      if (this.activeId?.project) {
        this.actions.refreshQuery(this.activeId.project, this.activeId.module);
      }
    });

    this.modalBtn = this.makeBtn("Workbench", "codicon-window", "Open in full Power Query Explorer & Editor modal", () => {
      if (this.activeId?.project) {
        this.actions.openModal(this.activeId.project, this.activeId.module);
      }
    });

    right.append(this.applyBtn, this.formatBtn, this.previewBtn, this.refreshBtn, this.modalBtn);
    this.root.append(left, right);

    if (this.actions.previewQuery) {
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
          if (!model) return;
          const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
          const nextText = insertStepIntoMFormula(model.getValue(), stepName, mExprTemplate, indent);
          if (!nextText) return;
          this.editor.pushUndoStop();
          this.editor.executeEdits("pq-preview-insert-step", [{ range: model.getFullModelRange(), text: nextText }]);
          this.editor.pushUndoStop();
          this.editor.focus();
        },
        isStale: () =>
          Boolean(
            this.activeId?.project &&
              this.store.isPreviewStale(this.activeId.project, this.activeId.module, this.previewPane?.getActiveStep() ?? null),
          ),
      });
      this.previewDrawer.appendChild(this.previewPane.root);
    } else {
      this.previewPane = null;
      this.previewBtn.hidden = true;
    }

    this.disposables.push(
      this.editor.onDidChangeCursorPosition(() => this.syncCaretStep()),
      this.editor.onDidChangeModelContent(() => {
        if (this.root.hidden) return;
        this.syncDirtyState();
        this.previewPane?.refreshStaleIndicator();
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
      }
    });
  }

  private togglePreviewDrawer(): void {
    if (!this.previewPane || !this.activeId?.project) return;
    const nextVisible = Boolean(this.previewDrawer.hidden);
    this.previewDrawer.hidden = !nextVisible;
    this.previewBtn.classList.toggle("active", nextVisible);
    if (nextVisible) {
      const cached = this.store.getPreview(this.activeId.project, this.activeId.module, null)?.reply ?? null;
      this.previewPane.setTargetQuery(this.activeId.module, cached, null);
      this.previewPane.setCollapsed(false);
      if (!cached) {
        void this.previewPane.triggerPreview("auto", null);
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
    const groupName = found?.query.groupId
      ? found.workbook.groups.find((g) => g.id === found.query.groupId)?.name
      : undefined;

    this.titleEl.textContent = groupName ? `${groupName} / ${id.module}` : id.module;
    this.loadBadge.textContent = loadTargetLabel(found?.query.connection);
    this.syncDirtyState();
  }

  private syncDirtyState(): void {
    const id = this.activeId;
    if (!id?.project) return;
    const dirty = this.store.isDirty(id.project, id.module);
    this.applyBtn.classList.toggle("dirty", dirty);
    const label = this.applyBtn.querySelector(".pq-codebar-btn-label");
    if (label) {
      label.textContent = dirty ? "Apply *" : "Apply";
    }
  }

  private refreshStepsFromModel(): void {
    const model = this.editor.getModel();
    if (!model) {
      this.stepLines = [];
      this.stepSelect.replaceChildren();
      return;
    }
    const { analysis } = getModelMAnalysis(model);
    const nextSteps = analysis.outline.map((item, idx) => ({
      key: `${idx}:${item.line}:${item.name}`,
      name: item.name,
      line: item.line,
      endLine: item.endLine,
    }));
    const sig = nextSteps.map((s) => s.key).join("|");
    const prevSig = this.stepLines.map((s) => s.key).join("|");
    this.stepLines = nextSteps;

    if (sig !== prevSig) {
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

  dispose(): void {
    if (this.parseTimer !== undefined) {
      clearTimeout(this.parseTimer);
      this.parseTimer = undefined;
    }
    this.unsubscribeStore();
    this.previewPane?.dispose();
    for (const d of this.disposables) {
      d.dispose();
    }
    this.previewDrawer.remove();
    this.root.remove();
  }
}
