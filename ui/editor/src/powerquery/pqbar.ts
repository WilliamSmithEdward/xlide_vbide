import * as monaco from "monaco-editor/editor/editor.api.js";
import type { DocumentId } from "../documents.js";
import { isPowerQueryFace } from "../documents.js";
import { formatMDocument } from "./mFormat.js";
import { getModelMAnalysis } from "./mLanguage.js";
import { loadTargetLabel, type PowerQueryStore } from "./pqStore.js";

export interface PqCodeBarActions {
  readonly applyQuery: (project: string, queryName: string) => void;
  readonly refreshQuery: (project: string, queryName: string) => void;
  readonly openModal: (project: string, queryName: string) => void;
}

/**
 * Compact header bar shown above a Power Query M Code View tab inside an EditorGroup.
 * Mirrors the VBA CodeBar slot: shows Query + Group breadcrumb, an Applied Steps jump
 * dropdown that tracks the caret, load-target pill, and quick Apply / Format / Refresh / Modal buttons.
 */
export class PqCodeBar {
  readonly root: HTMLElement;
  private readonly titleEl: HTMLElement;
  private readonly stepSelect: HTMLSelectElement;
  private readonly loadBadge: HTMLElement;
  private readonly applyBtn: HTMLButtonElement;
  private readonly formatBtn: HTMLButtonElement;
  private readonly refreshBtn: HTMLButtonElement;
  private readonly modalBtn: HTMLButtonElement;

  private activeId: DocumentId | null = null;
  private stepLines: { name: string; line: number; endLine: number }[] = [];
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
      const line = Number(this.stepSelect.value);
      if (Number.isFinite(line) && line > 0) {
        this.editor.revealLineInCenter(line);
        this.editor.setPosition({ lineNumber: line, column: 1 });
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
      const original = model.getValue();
      const formatted = formatMDocument(original);
      if (formatted !== original) {
        this.editor.pushUndoStop();
        this.editor.executeEdits("pq-format", [{ range: model.getFullModelRange(), text: formatted }]);
        this.editor.pushUndoStop();
      }
      this.editor.focus();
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

    right.append(this.applyBtn, this.formatBtn, this.refreshBtn, this.modalBtn);
    this.root.append(left, right);

    this.disposables.push(
      this.editor.onDidChangeCursorPosition(() => this.syncCaretStep()),
      this.editor.onDidChangeModelContent(() => {
        if (!this.root.hidden) {
          this.refreshStepsFromModel();
          this.syncDirtyState();
        }
      }),
    );

    this.unsubscribeStore = this.store.onChanged(() => {
      if (!this.root.hidden) {
        this.renderMeta();
      }
    });
  }

  private makeBtn(label: string, codicon: string, title: string, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "pq-codebar-btn";
    btn.title = title;
    const ic = document.createElement("span");
    ic.className = `codicon ${codicon}`;
    const tx = document.createElement("span");
    tx.textContent = label;
    btn.append(ic, tx);
    btn.addEventListener("click", onClick);
    return btn;
  }

  show(id: DocumentId | null): void {
    if (!id || !isPowerQueryFace(id)) {
      this.activeId = null;
      this.root.hidden = true;
      return;
    }
    this.activeId = id;
    this.root.hidden = false;
    this.renderMeta();
    this.refreshStepsFromModel();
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
    const label = this.applyBtn.querySelector("span:last-child");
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
    const nextSteps = analysis.outline.map((item) => ({
      name: item.name,
      line: item.line,
      endLine: item.endLine,
    }));
    const sig = nextSteps.map((s) => `${s.name}:${s.line}`).join("|");
    const prevSig = this.stepLines.map((s) => `${s.name}:${s.line}`).join("|");
    this.stepLines = nextSteps;

    if (sig !== prevSig) {
      const frag = document.createDocumentFragment();
      if (nextSteps.length === 0) {
        const opt = document.createElement("option");
        opt.value = "1";
        opt.textContent = "(Expression)";
        frag.appendChild(opt);
      } else {
        for (const step of nextSteps) {
          const opt = document.createElement("option");
          opt.value = String(step.line);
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
    this.stepSelect.value = String(active.line);
  }

  dispose(): void {
    this.unsubscribeStore();
    for (const d of this.disposables) {
      d.dispose();
    }
    this.root.remove();
  }
}
