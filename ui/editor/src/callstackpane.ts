/*
 * Docked Call Stack pane: displays active Break-Mode stack frames with click-to-jump,
 * keyboard navigation, live tab badge count, a display-style picker (current procedure vs.
 * full native VBE call chain, #560), and a button to open the native VBE Call Stack dialog.
 */

import type { CallStackFrame, CallStackStore } from "./callstack.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT, uiTPlural } from "./i18n.js";
import { wireListKeyboardNav } from "./listnav.js";
import { createPanelEmpty } from "./panelempty.js";
import { currentSettings, onSettingsApplied, type CallStackMode } from "./settings.js";

export interface CallStackPaneHost {
  navigate(module: string, line: number, project: string | null): void;
  selectFrame?: (index: number) => void;
  changeMode?: (mode: CallStackMode) => void;
  openNativeCallStack(): void;
  badge(count: number): void;
  focusEditor?: () => void;
}

export class CallStackPane {
  private readonly list: HTMLElement;
  private readonly modeSelect: HTMLSelectElement | null;
  private readonly nativeBtn: HTMLButtonElement;
  private readonly summary: HTMLElement;
  private frames: readonly CallStackFrame[] = [];

  constructor(
    root: HTMLElement,
    private readonly store: CallStackStore,
    private readonly host: CallStackPaneHost,
  ) {
    this.list = root.querySelector("#callstack-list") as HTMLElement;
    this.modeSelect = root.querySelector("#callstack-mode") as HTMLSelectElement | null;
    this.nativeBtn = root.querySelector("#callstack-native") as HTMLButtonElement;
    this.summary = root.querySelector("#callstack-summary") as HTMLElement;

    if (this.modeSelect) {
      this.populateModeSelect();
      this.modeSelect.value = currentSettings().callStackMode;
      this.modeSelect.addEventListener("change", () => {
        const next: CallStackMode =
          this.modeSelect?.value === "fullChain" ? "fullChain" : "current";
        if (currentSettings().callStackMode !== next) {
          this.host.changeMode?.(next);
        }
      });
    }

    this.nativeBtn.addEventListener("click", () => {
      this.host.openNativeCallStack();
    });

    store.onDidChange(() => this.render());
    onSettingsApplied((settings) => {
      if (this.modeSelect && this.modeSelect.value !== settings.callStackMode) {
        this.modeSelect.value = settings.callStackMode;
      }
    });
    onDidChangeUiLanguage(() => {
      this.populateModeSelect();
      this.render();
    });

    this.list.addEventListener("click", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-cs-i]");
      if (row) {
        this.goTo(Number(row.dataset.csI));
      }
    });

    wireListKeyboardNav(this.list, {
      indexAttr: "data-cs-i",
      getCount: () => this.frames.length,
      isFocusable: (index) => this.frames[index]?.navigable !== false,
      onActivate: (index) => this.goTo(index),
      onEscape: () => this.host.focusEditor?.(),
    });

    this.render();
  }

  private populateModeSelect(): void {
    const select = this.modeSelect;
    if (!select) {
      return;
    }
    const selected = currentSettings().callStackMode;
    select.setAttribute("aria-label", uiT("ui.vbide.settings.callStackMode.label"));
    select.title = uiT("ui.vbide.settings.callStackMode.description");
    const opts: readonly [CallStackMode, string][] = [
      ["current", uiT("ui.vbide.settings.callStackMode.current")],
      ["fullChain", uiT("ui.vbide.settings.callStackMode.fullChain")],
    ];
    select.replaceChildren(
      ...opts.map(([value, label]) => {
        const option = document.createElement("option");
        option.value = value;
        option.textContent = label;
        return option;
      }),
    );
    select.value = selected;
  }

  private goTo(index: number): void {
    const frame = this.frames[index];
    if (!frame || frame.navigable === false) {
      return;
    }
    if (this.store.isFullChain() && frame.index !== undefined && this.host.selectFrame) {
      this.host.selectFrame(frame.index);
      return;
    }
    if (frame.module) {
      this.host.navigate(frame.module, frame.line ?? 1, frame.project);
    }
  }

  render(): void {
    const stopped = this.store.isStopped();
    this.frames = this.store.all();
    const activeIndex = this.store.activeFrameIndex();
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
      const navigable = frame.navigable !== false;
      const isSelected = index === activeIndex;
      const row = document.createElement("div");
      row.className =
        "row bookmark-row" +
        (isSelected ? " current" : "") +
        (navigable ? "" : " callstack-nonbasic");
      row.setAttribute("role", "listitem");
      row.tabIndex = navigable ? 0 : -1;
      row.dataset.csI = String(index);
      if (isSelected) {
        row.setAttribute("aria-current", "location");
      }
      if (!navigable) {
        row.setAttribute("aria-disabled", "true");
        row.title = uiT("ui.vbide.callstack.nonBasicTitle");
      }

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

      body.append(text);
      if (navigable) {
        const where = document.createElement("div");
        where.className = "where";
        const loc = frame.line !== null ? `${frame.module}:${frame.line}` : frame.module;
        where.textContent = frame.project ? `${frame.project} / ${loc}` : loc;
        body.append(where);
      }

      row.append(icon, body);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
  }
}
