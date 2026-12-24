/*
 * Docked Call Stack pane: displays active Break-Mode stack frames with click-to-jump,
 * keyboard navigation, live tab badge count, and a button to open the native VBE Call Stack
 * dialog when deeper host-only frames are needed.
 */

import type { CallStackFrame, CallStackStore } from "./callstack.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";

export interface CallStackPaneHost {
  navigate(module: string, line: number, project: string | null): void;
  openNativeCallStack(): void;
  badge(count: number): void;
  focusEditor?: () => void;
}

export class CallStackPane {
  private readonly list: HTMLElement;
  private readonly nativeBtn: HTMLButtonElement;
  private readonly summary: HTMLElement;
  private frames: readonly CallStackFrame[] = [];

  constructor(
    root: HTMLElement,
    private readonly store: CallStackStore,
    private readonly host: CallStackPaneHost,
  ) {
    this.list = root.querySelector("#callstack-list") as HTMLElement;
    this.nativeBtn = root.querySelector("#callstack-native") as HTMLButtonElement;
    this.summary = root.querySelector("#callstack-summary") as HTMLElement;

    this.nativeBtn.addEventListener("click", () => {
      this.host.openNativeCallStack();
    });

    store.onDidChange(() => this.render());
    onDidChangeUiLanguage(() => this.render());

    this.list.addEventListener("click", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-cs-i]");
      if (row) {
        this.goTo(Number(row.dataset.csI));
      }
    });

    this.list.addEventListener("keydown", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-cs-i]");
      if (!row) {
        return;
      }
      const index = Number(row.dataset.csI);
      if (event.key === "Escape") {
        this.host.focusEditor?.();
      } else if (event.key === "Enter" || event.key === " ") {
        this.goTo(index);
      } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        this.focusRow(index + (event.key === "ArrowDown" ? 1 : -1));
      } else if (event.key === "Home") {
        this.focusRow(0);
      } else if (event.key === "End") {
        this.focusRow(this.frames.length - 1);
      } else {
        return;
      }
      event.preventDefault();
    });

    this.render();
  }

  private goTo(index: number): void {
    const frame = this.frames[index];
    if (frame) {
      this.host.navigate(frame.module, frame.line ?? 1, frame.project);
    }
  }

  private focusRow(index: number): void {
    if (this.frames.length === 0) {
      return;
    }
    const clamped = Math.max(0, Math.min(index, this.frames.length - 1));
    const el = this.list.querySelector<HTMLElement>(`[data-cs-i="${clamped}"]`);
    el?.focus();
  }

  render(): void {
    const stopped = this.store.isStopped();
    this.frames = this.store.all();
    const count = this.frames.length;
    this.host.badge(count);
    this.nativeBtn.disabled = !stopped;
    this.summary.textContent =
      count === 0 ? "" : uiT("ui.vbide.callstack.summary", { count: String(count) });

    if (count === 0) {
      const empty = document.createElement("div");
      empty.className = "bookmarks-empty";
      empty.textContent = stopped
        ? uiT("ui.vbide.callstack.emptyStopped")
        : uiT("ui.vbide.callstack.emptyIdle");
      this.list.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    this.frames.forEach((frame, index) => {
      const row = document.createElement("div");
      row.className = "bookmark-row";
      row.setAttribute("role", "listitem");
      row.tabIndex = 0;
      row.dataset.csI = String(index);

      const icon = document.createElement("span");
      icon.className =
        index === 0
          ? "codicon codicon-debug-stackframe-active"
          : "codicon codicon-debug-stackframe";
      icon.setAttribute("aria-hidden", "true");

      const where = document.createElement("span");
      where.className = "bookmark-where";
      const loc = frame.line !== null ? `${frame.module}:${frame.line}` : frame.module;
      where.textContent = frame.project ? `${frame.project} / ${loc}` : loc;

      const text = document.createElement("span");
      text.className = "bookmark-text";
      text.textContent = frame.procedure || frame.raw;

      row.append(icon, where, text);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
  }
}
