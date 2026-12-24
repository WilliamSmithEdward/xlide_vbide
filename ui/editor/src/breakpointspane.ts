/*
 * Project-wide Breakpoints pane: lists every active breakpoint tracked across open modules with
 * click-to-jump, per-row removal, keyboard navigation, and Clear All.
 */

import type { BreakpointEntry, BreakpointStore } from "./breakpoints.js";
import { showContextMenu } from "./contextmenu.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";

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
      icon.className = "codicon codicon-debug-breakpoint";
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

      const remove = document.createElement("button");
      remove.type = "button";
      remove.className = "bookmark-remove";
      remove.dataset.bpRemove = String(index);
      remove.title = uiT("ui.vbide.breakpoints.remove");
      remove.setAttribute("aria-label", uiT("ui.vbide.breakpoints.remove"));
      remove.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';

      row.append(icon, where, text, remove);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
  }
}
