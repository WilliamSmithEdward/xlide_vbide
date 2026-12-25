/*
 * Shared clipboard helpers: safe Clipboard API write (with optional input selection fallback)
 * and automatic temporary button-label feedback ("Copied").
 * Tracks per-button reset timers in a WeakMap and checks `button.isConnected` before
 * restoring so dialogs never need boilerplate `copyTimer` state or cleanup hooks.
 */

const resetTimers = new WeakMap<HTMLElement, ReturnType<typeof setTimeout>>();

export interface WriteClipboardOptions {
  /** Optional input/textarea to select + `execCommand("copy")` if Clipboard API fails. */
  fallbackInput?: HTMLInputElement | HTMLTextAreaElement;
  /** Value to restore on `fallbackInput.disabled` after the fallback copy attempt. */
  restoreDisabled?: boolean;
}

/** Writes `text` to the clipboard, falling back to `execCommand("copy")` when provided. */
export async function writeClipboardText(
  text: string,
  options?: WriteClipboardOptions,
): Promise<boolean> {
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // Fall through when a host withholds clipboard permission.
  }
  const input = options?.fallbackInput;
  if (!input) return false;
  const restoreDisabled = options?.restoreDisabled ?? input.disabled;
  try {
    input.disabled = false;
    input.select();
    return document.execCommand("copy");
  } catch {
    return false;
  } finally {
    input.disabled = restoreDisabled;
  }
}

export interface CopyFeedbackOptions {
  copiedLabel: string;
  idleLabel: string | (() => string);
  failedLabel?: string;
  durationMs?: number;
  /** Update the button immediately without waiting for `clipboard.writeText` to resolve. */
  optimistic?: boolean;
}

export function copyWithButtonFeedback(
  button: HTMLElement,
  text: string,
  options: CopyFeedbackOptions,
): void {
  const duration = options.durationMs ?? 1200;
  const resolveIdle = (): string =>
    typeof options.idleLabel === "function" ? options.idleLabel() : options.idleLabel;

  const flashCopied = (): void => {
    if (!button.isConnected) return;
    button.textContent = options.copiedLabel;
    const prev = resetTimers.get(button);
    if (prev !== undefined) clearTimeout(prev);
    const timer = setTimeout(() => {
      resetTimers.delete(button);
      if (button.isConnected) {
        button.textContent = resolveIdle();
      }
    }, duration);
    resetTimers.set(button, timer);
  };

  if (options.optimistic) {
    void writeClipboardText(text);
    flashCopied();
    return;
  }

  void writeClipboardText(text).then((ok) => {
    if (ok) {
      flashCopied();
    } else if (options.failedLabel && button.isConnected) {
      button.textContent = options.failedLabel;
    }
  });
}
