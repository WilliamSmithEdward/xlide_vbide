import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import {
  isImmediateResultPlaceholder,
  localizeHostMessage,
  localizeImmediateResult,
} from "../hostmessagei18n.js";
import { isAltGraphEvent, shortcutKeyFromEvent } from "../hotkeys.js";
import { isImeComposing, uiT } from "../i18n.js";
import {
  appendBufferCommand,
  insertBufferResult,
  insertPlainNewline,
  prepareLineExecution,
} from "../immediatebuffer.js";
import { ImmediateEntry } from "../immediateentry.js";
import { currentSettings, onSettingsApplied } from "../settings.js";

function setImmediateLineClasses(el: HTMLElement, kind: "echo" | "result" | "failed"): void {
  el.classList.add("immediate-line");
  if (kind === "echo") {
    el.classList.add("echo");
  } else if (kind === "failed") {
    el.classList.add("failed");
  } else {
    el.classList.add("result");
  }
}

export interface ImmediatePanelHandlers {
  clearImmediate?: () => void;
  evaluate(text: string): void;
  focusEditor?: () => void;
  toggleImmediateFreeEdit?: (enabled: boolean) => void;
  toggleImmediateFocus(): void;
  toggleNativeImmediate(): void;
}

export class ImmediatePanel {
  /** Maximum lines retained in the Immediate log so heavy Debug.Print loops stay bounded. */
  private static readonly MAX_IMMEDIATE_LINES = 2000;

  readonly bodyElement: HTMLElement;
  /** The entry line: a one-line code editor, with the code window's completions (#97). */
  readonly input: ImmediateEntry;

  private readonly handlers: ImmediatePanelHandlers;
  private readonly log: HTMLElement;
  private readonly buffer: HTMLTextAreaElement;
  private readonly modeToggle: HTMLButtonElement | null;
  private readonly prompt: HTMLElement | null;
  private readonly inputHost: HTMLElement | null;
  private readonly freeHint: HTMLElement | null;
  private freeEdit = false;
  private bufferPendingOffset: number | null = null;
  /** True between submitting a line and its first answer, when focus belongs back at the prompt. */
  private awaitingResult = false;
  private scrollQueued = false;

  constructor(root: HTMLElement, handlers: ImmediatePanelHandlers) {
    this.handlers = handlers;
    this.bodyElement = root.querySelector("#immediate") as HTMLElement;
    this.log = root.querySelector("#immediate-log") as HTMLElement;
    this.buffer = root.querySelector("#immediate-buffer") as HTMLTextAreaElement;
    this.modeToggle = root.querySelector("#immediate-mode-toggle") as HTMLButtonElement | null;
    this.prompt = root.querySelector("#immediate-prompt") as HTMLElement | null;
    this.inputHost = root.querySelector("#immediate-input") as HTMLElement | null;
    this.freeHint = root.querySelector("#immediate-free-hint") as HTMLElement | null;

    this.input = new ImmediateEntry(
      root.querySelector("#immediate-input") as HTMLElement,
      (text) => this.submit(text),
      () => this.clear(),
      () => handlers.focusEditor?.(),
      () => handlers.toggleImmediateFocus(),
    );

    this.buffer.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      const key = shortcutKeyFromEvent(event);
      if (
        event.ctrlKey &&
        !event.altKey &&
        !event.shiftKey &&
        !isAltGraphEvent(event) &&
        key === "G"
      ) {
        event.preventDefault();
        event.stopPropagation();
        handlers.toggleImmediateFocus();
        return;
      }
      if (
        event.ctrlKey &&
        !event.altKey &&
        !event.shiftKey &&
        !isAltGraphEvent(event) &&
        key === "K"
      ) {
        event.preventDefault();
        event.stopPropagation();
        this.clear();
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        handlers.focusEditor?.();
        return;
      }
      if (event.key === "Enter") {
        if (event.ctrlKey) {
          event.preventDefault();
          const res = insertPlainNewline(
            this.buffer.value,
            this.buffer.selectionStart,
            this.buffer.selectionEnd,
          );
          this.buffer.value = res.nextValue;
          this.buffer.setSelectionRange(res.nextCaret, res.nextCaret);
          return;
        }
        if (!event.shiftKey && !event.altKey) {
          const prep = prepareLineExecution(this.buffer.value, this.buffer.selectionStart);
          if (prep !== null) {
            event.preventDefault();
            this.buffer.value = prep.nextValue;
            this.buffer.setSelectionRange(prep.resultOffset, prep.resultOffset);
            this.bufferPendingOffset = prep.resultOffset;
            this.awaitingResult = true;
            this.handlers.evaluate(prep.command);
          }
        }
      }
    });

    this.modeToggle?.addEventListener("click", () => {
      const next = !this.freeEdit;
      this.applyFreeEditMode(next);
      this.handlers.toggleImmediateFreeEdit?.(next);
      this.focus();
    });
    this.applyFreeEditMode(currentSettings().immediateFreeEditMode);
    onSettingsApplied((next) => {
      if (next.immediateFreeEditMode !== this.freeEdit) {
        this.applyFreeEditMode(next.immediateFreeEditMode);
      }
    });

    // Ctrl+A inside the Immediate log selects only the Immediate output instead of the whole page (#491).
    const selectAllImmediateLog = (event: KeyboardEvent): void => {
      if (
        isImeComposing(event) ||
        !event.ctrlKey ||
        event.altKey ||
        event.shiftKey ||
        isAltGraphEvent(event) ||
        shortcutKeyFromEvent(event) !== "A"
      ) {
        return;
      }
      if (this.freeEdit) {
        return;
      }
      const target = event.target as HTMLElement | null;
      if (target?.closest("#immediate-input") || target === this.buffer) {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      const range = document.createRange();
      range.selectNodeContents(this.log);
      const sel = window.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(range);
    };
    this.bodyElement.addEventListener("keydown", selectAllImmediateLog);

    // Contain mouse drag-selection started inside #immediate-log so dragging past the edges
    // cannot select panel tabs, Explorer, or the code editor (#491).
    const endImmediateDragSelect = (): void => {
      document.documentElement.classList.remove("selecting-immediate");
    };
    this.log.addEventListener("mousedown", (event) => {
      if (event.button !== 0) {
        return;
      }
      document.documentElement.classList.add("selecting-immediate");
      window.addEventListener("mouseup", endImmediateDragSelect, { once: true });
      window.addEventListener("blur", endImmediateDragSelect, { once: true });
    });

    this.log.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      const lineEl = (event.target as HTMLElement).closest<HTMLElement>(".immediate-line");
      const lineText = lineEl?.textContent?.trim() ?? "";
      const allText = [...this.log.querySelectorAll<HTMLElement>(".immediate-line")]
        .map((el) => el.textContent ?? "")
        .join("\r\n");
      const selected = window.getSelection()?.toString() ?? "";
      const items: ContextMenuItem[] = [];
      if (selected.length > 0 && this.log.contains(window.getSelection()?.anchorNode ?? null)) {
        items.push({
          label: uiT("ui.vbide.common.copySelection"),
          run: () => {
            void navigator.clipboard?.writeText(selected).catch(() => {});
          },
        });
      }
      if (lineText) {
        items.push({
          label: uiT("ui.vbide.common.copyLine"),
          run: () => {
            void navigator.clipboard?.writeText(lineText).catch(() => {});
          },
        });
      }
      if (allText) {
        items.push({
          label: uiT("ui.vbide.common.copyAll"),
          run: () => {
            void navigator.clipboard?.writeText(allText).catch(() => {});
          },
        });
      }
      if (items.length > 0) {
        items.push({});
      }
      items.push({
        label: uiT("ui.vbide.common.clear"),
        run: () => this.clear(),
      });
      showContextMenu(event.clientX, event.clientY, items);
    });

    this.log.addEventListener("dblclick", (event) => {
      const echo = (event.target as HTMLElement).closest<HTMLElement>(".immediate-line.echo");
      if (!echo) {
        return;
      }
      const raw = (echo.textContent ?? "").replace(/^>\s*/, "").trim();
      if (raw) {
        this.input.setValue(raw);
        this.input.focus();
      }
    });

    // The visible twin of the context menu's Clear, sitting in the entry row. It clears
    // this panel's output and asks the host to clear the hidden native Immediate window when
    // not popped out so VBE7's 200-line ring buffer never saturates with repeating lines.
    (root.querySelector("#immediate-clear") as HTMLButtonElement).addEventListener("click", () => {
      this.clear();
      this.focus();
    });
    const copyImmediateBtn = root.querySelector("#immediate-copy") as HTMLButtonElement | null;
    if (copyImmediateBtn) {
      let copyResetTimer: ReturnType<typeof setTimeout> | null = null;
      copyImmediateBtn.addEventListener("click", () => {
        const text = this.freeEdit
          ? this.buffer.value
          : [...this.log.querySelectorAll<HTMLElement>(".immediate-line")]
              .map((el) => el.textContent ?? "")
              .join("\r\n");
        void navigator.clipboard
          ?.writeText(text)
          .then(() => {
            const icon = copyImmediateBtn.querySelector(".codicon");
            if (icon) {
              icon.classList.remove("codicon-copy");
              icon.classList.add("codicon-check");
              if (copyResetTimer !== null) clearTimeout(copyResetTimer);
              copyResetTimer = setTimeout(() => {
                icon.classList.remove("codicon-check");
                icon.classList.add("codicon-copy");
                copyResetTimer = null;
              }, 1200);
            }
          })
          .catch(() => {});
      });
    }
    (root.querySelector("#immediate-popout") as HTMLButtonElement | null)?.addEventListener(
      "click",
      () => handlers.toggleNativeImmediate(),
    );
    (root.querySelector("#immediate-native-close") as HTMLButtonElement | null)?.addEventListener(
      "click",
      () => handlers.toggleNativeImmediate(),
    );
  }

  onPaneShown(): void {
    this.focus();
    if (this.freeEdit) {
      this.buffer.scrollTop = this.buffer.scrollHeight;
    } else {
      this.log.scrollTop = this.log.scrollHeight;
    }
  }

  /** Populates the active Immediate entry (prompt or Free-Edit buffer) with a ready-to-run line (#636). */
  seedExpression(command: string): void {
    const trimmed = command.trim();
    if (!trimmed) {
      return;
    }
    if (this.freeEdit) {
      const updated = appendBufferCommand(this.buffer.value, trimmed);
      this.buffer.value = updated.nextValue;
      this.buffer.setSelectionRange(updated.nextCaret, updated.nextCaret);
      this.buffer.scrollTop = this.buffer.scrollHeight;
      this.buffer.focus();
      return;
    }
    this.input.setValue(trimmed);
    this.input.focus();
  }

  setPlaceholder(text: string): void {
    this.input.setPlaceholder(text);
  }

  private formatOutput(rawText: string, kind: "echo" | "result" | "failed"): string {
    if (kind === "failed") {
      return localizeHostMessage(rawText, uiT);
    }
    if (kind === "result") {
      return localizeImmediateResult(rawText, uiT);
    }
    return rawText;
  }

  /** Appends a line to the Immediate panel's output. */
  append(text: string, kind: "echo" | "result" | "failed" = "result"): void {
    const shown = this.formatOutput(text, kind);
    if (this.freeEdit) {
      if (kind === "echo") {
        return;
      }
      const nearBottom =
        this.buffer.scrollHeight - this.buffer.scrollTop - this.buffer.clientHeight <= 24;
      const offset = this.awaitingResult ? this.bufferPendingOffset : null;
      this.bufferPendingOffset = null;
      const inserted = insertBufferResult(this.buffer.value, shown, offset);
      this.buffer.value = inserted.nextValue;
      if (this.awaitingResult) {
        this.awaitingResult = false;
        this.buffer.setSelectionRange(inserted.nextCaret, inserted.nextCaret);
        const at = document.activeElement;
        if (!at || at === document.body || document.getElementById("immediate")?.contains(at)) {
          this.buffer.focus();
        }
      } else if (nearBottom) {
        this.buffer.scrollTop = this.buffer.scrollHeight;
      }
      return;
    }

    const lines = shown.split(/\r\n|\r|\n/);
    const trackKind =
      kind === "failed"
        ? "failed"
        : kind === "result" && isImmediateResultPlaceholder(text)
          ? "result"
          : null;

    // Keep pinned to the bottom only when already near the bottom (or when echoing a command),
    // coalesced to one layout per frame so Debug.Print bursts do not force O(N^2) synchronous reflows.
    const wasAtBottom =
      kind === "echo" ||
      this.scrollQueued ||
      this.log.scrollHeight - this.log.scrollTop - this.log.clientHeight <= 24;
    for (let i = 0; i < lines.length; i++) {
      const line = document.createElement("div");
      setImmediateLineClasses(line, kind);
      line.textContent = lines[i]!;
      if (trackKind !== null) {
        if (i === 0) {
          line.dataset.rawHostText = text;
          line.dataset.rawHostKind = trackKind;
        } else {
          line.dataset.rawHostCont = "1";
        }
      }
      this.log.appendChild(line);
    }
    while (this.log.childElementCount > ImmediatePanel.MAX_IMMEDIATE_LINES) {
      this.log.firstElementChild?.remove();
    }

    if (wasAtBottom && !this.scrollQueued) {
      this.scrollQueued = true;
      requestAnimationFrame(() => {
        this.scrollQueued = false;
        this.log.scrollTop = this.log.scrollHeight;
      });
    }

    // The answer to a submitted line puts focus back at the prompt, and only that: output that
    // arrives on its own must not yank focus away from wherever the developer is typing.
    //
    // A statement that prints nothing gets no answer, so the wait it started was still standing
    // when some later Debug.Print arrived, and that took the focus out of the code editor in the
    // middle of a word. The prompt takes it back only from where a submit leaves it: on the
    // prompt, in this pane, or nowhere.
    if (kind !== "echo" && this.awaitingResult) {
      this.awaitingResult = false;
      const at = document.activeElement;
      if (!at || at === document.body || document.getElementById("immediate")?.contains(at)) {
        this.input.focus();
      }
    }
  }

  /** Re-translates dynamic Immediate pane hints, button tooltips, and logged host output on UI language change. */
  refreshLocalization(): void {
    if (this.freeHint) {
      this.freeHint.textContent = uiT("ui.vbide.immediate.freeEditHint");
    }
    if (this.modeToggle) {
      const tip = uiT("ui.vbide.immediate.freeEditToggle");
      this.modeToggle.title = tip;
      this.modeToggle.setAttribute("aria-label", tip);
    }
    const children = [...this.log.children] as HTMLElement[];
    for (let i = 0; i < children.length; i++) {
      const el = children[i]!;
      const rawText = el.dataset.rawHostText;
      const rawKind = el.dataset.rawHostKind;
      if (rawText === undefined || (rawKind !== "failed" && rawKind !== "result")) {
        continue;
      }
      const conts: HTMLElement[] = [];
      let j = i + 1;
      while (j < children.length && children[j]!.dataset.rawHostCont === "1") {
        conts.push(children[j]!);
        j++;
      }
      const parts = this.formatOutput(rawText, rawKind).split(/\r\n|\r|\n/);
      el.textContent = parts[0] ?? "";
      let anchor: HTMLElement = el;
      for (let k = 1; k < parts.length; k++) {
        let nextEl = conts[k - 1];
        if (!nextEl) {
          nextEl = document.createElement("div");
          setImmediateLineClasses(nextEl, rawKind);
          nextEl.dataset.rawHostCont = "1";
          anchor.after(nextEl);
        }
        nextEl.textContent = parts[k]!;
        anchor = nextEl;
      }
      for (let k = Math.max(0, parts.length - 1); k < conts.length; k++) {
        conts[k]!.remove();
      }
      i = j - 1;
    }
  }

  /** Shows or hides the Immediate pane's "Native Immediate window is open" banner (#464). */
  setNativeOpen(open: boolean): void {
    const banner = document.getElementById("immediate-native-banner");
    if (banner) {
      banner.hidden = !open;
    }
    const popout = document.getElementById("immediate-popout");
    if (popout) {
      popout.classList.toggle("active", open);
      popout.setAttribute("aria-pressed", String(open));
    }
  }

  focus(): void {
    if (this.freeEdit) {
      this.buffer.focus();
    } else {
      this.input.focus();
    }
  }

  /** True while keyboard focus is inside the Immediate pane (#471). */
  isFocused(): boolean {
    if (this.input.hasFocus() || document.activeElement === this.buffer) {
      return true;
    }
    const at = document.activeElement;
    return at instanceof Node && this.bodyElement.contains(at);
  }

  private clear(): void {
    if (this.freeEdit) {
      this.buffer.value = "";
      this.bufferPendingOffset = null;
    } else {
      this.log.replaceChildren();
    }
    this.handlers.clearImmediate?.();
  }

  /** A line the entry ran: Enter, history and the one-line rule live in ImmediateEntry. */
  private submit(text: string): void {
    this.append(text, "echo");
    this.awaitingResult = true;
    this.handlers.evaluate(text);
  }

  private applyFreeEditMode(enabled: boolean): void {
    this.freeEdit = enabled;
    this.bufferPendingOffset = null;
    this.log.hidden = enabled;
    this.buffer.hidden = !enabled;
    if (this.prompt) {
      this.prompt.hidden = enabled;
    }
    if (this.inputHost) {
      this.inputHost.hidden = enabled;
    }
    if (this.freeHint) {
      this.freeHint.hidden = !enabled;
      this.freeHint.textContent = uiT("ui.vbide.immediate.freeEditHint");
    }
    if (this.modeToggle) {
      const tip = uiT("ui.vbide.immediate.freeEditToggle");
      this.modeToggle.title = tip;
      this.modeToggle.setAttribute("aria-label", tip);
      this.modeToggle.setAttribute("aria-pressed", String(enabled));
      this.modeToggle.classList.toggle("active", enabled);
    }
    if (enabled && this.buffer.value.length === 0) {
      const seed = [...this.log.querySelectorAll<HTMLElement>(".immediate-line")]
        .map((el) => el.textContent ?? "")
        .join("\n");
      if (seed.length > 0) {
        this.buffer.value = `${seed}\n`;
      }
    }
  }
}
