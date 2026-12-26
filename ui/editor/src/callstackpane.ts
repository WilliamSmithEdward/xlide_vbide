/*
 * Docked Call Stack pane: displays active Break-Mode stack frames with click-to-jump,
 * keyboard navigation, live tab badge count, and a button to open the native VBE Call Stack
 * dialog when deeper host-only frames are needed.
 */

import type { CallStackFrame, CallStackStore } from "./callstack.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT, uiTPlural } from "./i18n.js";
import { wireListKeyboardNav } from "./listnav.js";
import { createPanelEmpty } from "./panelempty.js";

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

    wireListKeyboardNav(this.list, {
      indexAttr: "data-cs-i",
      getCount: () => this.frames.length,
      onActivate: (index) => this.goTo(index),
      onEscape: () => this.host.focusEditor?.(),
    });

    this.render();
  }

  private goTo(index: number): void {
    const frame = this.frames[index];
    if (frame) {
      this.host.navigate(frame.module, frame.line ?? 1, frame.project);
    }
  }

  render(): void {
    const stopped = this.store.isStopped();
    this.frames = this.store.all();
    const count = this.frames.length;
    this.host.badge(count);
    this.nativeBtn.disabled = !stopped;
    this.summary.textContent =
      count === 0
        ? ""
        : uiTPlural("ui.vbide.callstack.summaryOne", "ui.vbide.callstack.summary", count);

    if (count === 0) {
      this.list.replaceChildren(
        createPanelEmpty(
          stopped ? uiT("ui.vbide.callstack.emptyStopped") : uiT("ui.vbide.callstack.emptyIdle"),
        ),
      );
      return;
    }

    const fragment = document.createDocumentFragment();
    this.frames.forEach((frame, index) => {
      const row = document.createElement("div");
      row.className = "row bookmark-row";
      row.setAttribute("role", "listitem");
      row.tabIndex = 0;
      row.dataset.csI = String(index);

      const icon = document.createElement("span");
      icon.className =
        index === 0
          ? "mark codicon codicon-debug-stackframe-active"
          : "mark codicon codicon-debug-stackframe";
      icon.setAttribute("aria-hidden", "true");

      const body = document.createElement("div");
      body.className = "body";

      const text = document.createElement("div");
      text.className = "message";
      text.textContent = frame.procedure || frame.raw;

      const where = document.createElement("div");
      where.className = "where";
      const loc = frame.line !== null ? `${frame.module}:${frame.line}` : frame.module;
      where.textContent = frame.project ? `${frame.project} / ${loc}` : loc;

      body.append(text, where);
      row.append(icon, body);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
  }
}
