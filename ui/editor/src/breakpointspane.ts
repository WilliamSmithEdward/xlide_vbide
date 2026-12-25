/*
 * Project-wide Breakpoints pane: lists every active breakpoint tracked across open modules with
 * click-to-jump, per-row removal, keyboard navigation, and Clear All.
 */

import type { BreakpointEntry, BreakpointStore } from "./breakpoints.js";
import { showContextMenu } from "./contextmenu.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import { openModal } from "./modal.js";

export interface BreakpointsPaneHost {
  navigate(module: string, line: number, project: string | null): void;
  remove(module: string, line: number, project: string | null): void;
  clearAll(): void;
  badge(count: number): void;
  focusEditor?: () => void;
}

export class BreakpointsPane {
  private readonly list: HTMLElement;
  private readonly clear: HTMLButtonElement;
  private readonly summary: HTMLElement;
  private entries: BreakpointEntry[] = [];

  constructor(
    root: HTMLElement,
    private readonly store: BreakpointStore,
    private readonly host: BreakpointsPaneHost,
  ) {
    this.list = root.querySelector("#breakpoints-list") as HTMLElement;
    this.clear = root.querySelector("#breakpoints-clear") as HTMLButtonElement;
    this.summary = root.querySelector("#breakpoints-summary") as HTMLElement;

    this.clear.addEventListener("click", () => {
      if (this.entries.length > 0) {
        this.host.clearAll();
      }
    });

    store.onDidChange(() => this.render());
    onDidChangeUiLanguage(() => this.render());

    this.list.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const editBtn = target.closest<HTMLButtonElement>("[data-bp-edit]");
      if (editBtn) {
        event.stopPropagation();
        this.editRuleAt(Number(editBtn.dataset.bpEdit));
        return;
      }
      const removeBtn = target.closest<HTMLButtonElement>("[data-bp-remove]");
      if (removeBtn) {
        event.stopPropagation();
        this.removeAt(Number(removeBtn.dataset.bpRemove));
        return;
      }
      const row = target.closest<HTMLElement>("[data-bp-i]");
      if (row) {
        this.goTo(Number(row.dataset.bpI));
      }
    });

    this.list.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-bp-i]");
      if (!row) {
        return;
      }
      event.preventDefault();
      const index = Number(row.dataset.bpI);
      showContextMenu(event.clientX, event.clientY, [
        {
          label: uiT("ui.vbide.breakpoints.goToLine"),
          run: () => this.goTo(index),
        },
        {
          label: uiT("ui.vbide.breakpoints.editCondition"),
          run: () => this.editRuleAt(index),
        },
        {
          label: uiT("ui.vbide.breakpoints.remove"),
          run: () => this.removeAt(index),
        },
        {
          label: uiT("ui.vbide.margin.clearAllBreakpoints"),
          run: () => this.host.clearAll(),
        },
      ]);
    });

    this.list.addEventListener("keydown", (event) => {
      if (event.target instanceof HTMLElement && event.target.closest("button")) {
        return;
      }
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-bp-i]");
      if (!row) {
        return;
      }
      const index = Number(row.dataset.bpI);
      if (event.key === "Escape") {
        this.host.focusEditor?.();
      } else if (event.key === "Enter" || event.key === " ") {
        this.goTo(index);
      } else if (event.key === "Delete") {
        this.removeAt(index);
      } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        this.focusRow(index + (event.key === "ArrowDown" ? 1 : -1));
      } else if (event.key === "Home") {
        this.focusRow(0);
      } else if (event.key === "End") {
        this.focusRow(this.entries.length - 1);
      } else {
        return;
      }
      event.preventDefault();
    });

    this.render();
  }

  private goTo(index: number): void {
    const entry = this.entries[index];
    if (entry) {
      this.host.navigate(entry.module, entry.line, entry.project);
    }
  }

  private removeAt(index: number): void {
    const entry = this.entries[index];
    if (entry) {
      this.host.remove(entry.module, entry.line, entry.project);
    }
  }

  private editRuleAt(index: number): void {
    const entry = this.entries[index];
    if (!entry) return;
    const { card, dismiss } = openModal({
      backdropId: "bp-rule-backdrop",
      cardId: "bp-rule-card",
      label: uiT("ui.vbide.breakpoints.editCondition"),
    });

    const head = document.createElement("div");
    head.className = "modal-head";
    const title = document.createElement("h2");
    title.className = "health-title";
    title.textContent = uiT("ui.vbide.breakpoints.ruleTitle", {
      location: `${entry.module}:${entry.line}`,
    });
    const close = document.createElement("button");
    close.type = "button";
    close.id = "bp-rule-close";
    close.className = "toolbar-button";
    close.dataset.sf = "xl-toolbar-btn";
    close.setAttribute("aria-label", uiT("ui.vbide.tabs.menuClose"));
    close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
    close.addEventListener("click", () => dismiss());
    head.append(title, close);

    const makeField = (
      id: string,
      labelKey: string,
      placeholderKey: string,
      value: string,
      type = "text",
    ): HTMLInputElement => {
      const wrap = document.createElement("div");
      wrap.className = "bp-rule-field";
      const lbl = document.createElement("label");
      lbl.htmlFor = id;
      lbl.textContent = uiT(labelKey);
      const input = document.createElement("input");
      input.type = type;
      input.id = id;
      input.dataset.sf = "xl-field";
      input.placeholder = uiT(placeholderKey);
      input.value = value;
      wrap.append(lbl, input);
      card.appendChild(wrap);
      return input;
    };

    card.appendChild(head);
    const condInput = makeField(
      "bp-rule-condition",
      "ui.vbide.breakpoints.conditionLabel",
      "ui.vbide.breakpoints.conditionPlaceholder",
      entry.condition ?? "",
    );
    const hitInput = makeField(
      "bp-rule-hitcount",
      "ui.vbide.breakpoints.hitCountLabel",
      "ui.vbide.breakpoints.hitCountPlaceholder",
      entry.hitCount ? String(entry.hitCount) : "",
      "number",
    );
    hitInput.min = "1";
    const logInput = makeField(
      "bp-rule-log",
      "ui.vbide.breakpoints.logpointLabel",
      "ui.vbide.breakpoints.logpointPlaceholder",
      entry.logMessage ?? "",
    );

    const footer = document.createElement("div");
    footer.className = "modal-buttons";
    const clearBtn = document.createElement("button");
    clearBtn.type = "button";
    clearBtn.className = "modal-button";
    clearBtn.textContent = uiT("ui.vbide.breakpoints.clearRule");
    clearBtn.addEventListener("click", () => {
      this.store.setRule(entry.project, entry.module, entry.line, {});
      dismiss();
    });

    const saveBtn = document.createElement("button");
    saveBtn.type = "button";
    saveBtn.id = "bp-rule-save";
    saveBtn.className = "modal-button primary";
    saveBtn.textContent = uiT("ui.vbide.themes.save");
    saveBtn.addEventListener("click", () => {
      const parsedHits = Number.parseInt(hitInput.value.trim(), 10);
      this.store.setRule(entry.project, entry.module, entry.line, {
        condition: condInput.value,
        ...(Number.isInteger(parsedHits) && parsedHits >= 1 ? { hitCount: parsedHits } : {}),
        logMessage: logInput.value,
      });
      dismiss();
    });

    footer.append(clearBtn, saveBtn);
    card.appendChild(footer);
    condInput.focus();
  }

  private focusRow(index: number): void {
    if (this.entries.length === 0) {
      return;
    }
    const clamped = Math.max(0, Math.min(index, this.entries.length - 1));
    const el = this.list.querySelector<HTMLElement>(`[data-bp-i="${clamped}"]`);
    el?.focus();
  }

  render(): void {
    this.entries = this.store.all();
    const count = this.entries.length;
    this.host.badge(count);
    this.clear.disabled = count === 0;
    this.summary.textContent =
      count === 0 ? "" : uiT("ui.vbide.breakpoints.summary", { count: String(count) });

    if (count === 0) {
      const empty = document.createElement("div");
      empty.className = "bookmarks-empty";
      empty.textContent = uiT("ui.vbide.breakpoints.empty");
      this.list.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    const showProject =
      new Set(this.entries.map((entry) => (entry.project ?? "").toLowerCase())).size > 1;

    this.entries.forEach((entry, index) => {
      const row = document.createElement("div");
      row.className = "bookmark-row";
      row.setAttribute("role", "listitem");
      row.tabIndex = 0;
      row.dataset.bpI = String(index);

      const icon = document.createElement("span");
      const hasRule = Boolean(entry.condition || entry.hitCount || entry.logMessage);
      icon.className = entry.logMessage
        ? "codicon codicon-debug-breakpoint-log"
        : hasRule
          ? "codicon codicon-debug-breakpoint-conditional"
          : "codicon codicon-debug-breakpoint";
      icon.setAttribute("aria-hidden", "true");
      icon.style.color = "var(--vscode-debugIcon-breakpointForeground, #e51400)";

      const where = document.createElement("span");
      where.className = "bookmark-where";
      where.textContent =
        showProject && entry.project
          ? `${entry.project} / ${entry.module}:${entry.line}`
          : `${entry.module}:${entry.line}`;

      const text = document.createElement("span");
      text.className = "bookmark-text";
      text.textContent = entry.text;

      const ruleBadges: HTMLElement[] = [];
      if (entry.condition) {
        const pill = document.createElement("span");
        pill.className = "bp-rule-pill";
        pill.textContent = uiT("ui.vbide.breakpoints.pillCondition", { expr: entry.condition });
        ruleBadges.push(pill);
      }
      if (entry.hitCount) {
        const pill = document.createElement("span");
        pill.className = "bp-rule-pill";
        pill.textContent = uiT("ui.vbide.breakpoints.pillHitCount", {
          count: String(entry.hitCount),
        });
        ruleBadges.push(pill);
      }
      if (entry.logMessage) {
        const pill = document.createElement("span");
        pill.className = "bp-rule-pill bp-rule-pill-log";
        pill.textContent = uiT("ui.vbide.breakpoints.pillLogpoint", { expr: entry.logMessage });
        ruleBadges.push(pill);
      }

      const edit = document.createElement("button");
      edit.type = "button";
      edit.className = "bookmark-remove";
      edit.dataset.bpEdit = String(index);
      edit.title = uiT("ui.vbide.breakpoints.editCondition");
      edit.setAttribute("aria-label", uiT("ui.vbide.breakpoints.editCondition"));
      edit.innerHTML = '<span class="codicon codicon-edit" aria-hidden="true"></span>';

      const remove = document.createElement("button");
      remove.type = "button";
      remove.className = "bookmark-remove";
      remove.dataset.bpRemove = String(index);
      remove.title = uiT("ui.vbide.breakpoints.remove");
      remove.setAttribute("aria-label", uiT("ui.vbide.breakpoints.remove"));
      remove.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';

      row.append(icon, where, text, ...ruleBadges, edit, remove);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
  }
}
