/*
 * Shared keyboard navigation for workbench list panes (Bookmarks, Breakpoints,
 * Call Stack, Call Hierarchy, Profiler): ArrowUp/ArrowDown, Home/End, Enter/Space,
 * Escape, optional Delete, and optional tree key hooks.
 */

export interface ListKeyboardNavOptions {
  /** Attribute holding the 0-based row index (for example `"data-i"` or `"data-bp-i"`). */
  indexAttr: string;
  getCount: () => number;
  onActivate: (index: number) => void;
  /** Optional handler for Space on a row (defaults to `onActivate` when omitted). */
  onSpace?: (index: number) => void;
  onEscape?: () => void;
  onDelete?: (index: number) => void;
  /** Optional handler for extra keys (such as ArrowLeft/ArrowRight in trees); return true if handled. */
  onKey?: (event: KeyboardEvent, index: number) => boolean;
  /** Optional predicate to skip non-navigable/disabled rows during roving keyboard focus (#560). */
  isFocusable?: (index: number) => boolean;
  /** Ignore keystrokes from nested buttons inside a row (default: true). */
  ignoreButtons?: boolean;
}

/** Focuses row `index` (clamped to `[0, count - 1]`) inside `list`. */
export function focusIndexedRow(
  list: HTMLElement,
  indexAttr: string,
  count: number,
  index: number,
): void {
  if (count <= 0) return;
  const clamped = Math.max(0, Math.min(index, count - 1));
  list.querySelector<HTMLElement>(`[${indexAttr}="${clamped}"]`)?.focus();
}

/** Wires standard roving keyboard navigation onto a workbench list container. */
export function wireListKeyboardNav(
  list: HTMLElement,
  options: ListKeyboardNavOptions,
): (index: number) => void {
  const selector = `[${options.indexAttr}]`;
  const ignoreButtons = options.ignoreButtons ?? true;
  const canFocus = (index: number): boolean => options.isFocusable?.(index) ?? true;
  const focusRow = (index: number): void => {
    focusIndexedRow(list, options.indexAttr, options.getCount(), index);
  };
  const findFocusable = (start: number, step: 1 | -1): number => {
    const count = options.getCount();
    for (let i = start; i >= 0 && i < count; i += step) {
      if (canFocus(i)) return i;
    }
    return -1;
  };

  list.addEventListener("keydown", (event) => {
    if (ignoreButtons && event.target instanceof HTMLElement && event.target.closest("button")) {
      return;
    }
    if (
      event.key === " " &&
      (event.target as { tagName?: string } | null)?.tagName?.toUpperCase() === "INPUT"
    ) {
      return;
    }
    const row = (event.target as HTMLElement | null)?.closest<HTMLElement>(selector);
    if (!row) return;
    const raw = row.getAttribute(options.indexAttr);
    if (raw === null) return;
    const index = Number(raw);
    if (!Number.isFinite(index)) return;

    if (event.key === "Escape") {
      options.onEscape?.();
    } else if (event.key === "Enter") {
      options.onActivate(index);
    } else if (event.key === " ") {
      (options.onSpace ?? options.onActivate)(index);
    } else if (event.key === "Delete" && options.onDelete) {
      options.onDelete(index);
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      const step = event.key === "ArrowDown" ? 1 : -1;
      const target = findFocusable(index + step, step);
      if (target >= 0) focusRow(target);
    } else if (event.key === "Home") {
      const target = findFocusable(0, 1);
      if (target >= 0) focusRow(target);
    } else if (event.key === "End") {
      const target = findFocusable(options.getCount() - 1, -1);
      if (target >= 0) focusRow(target);
    } else if (options.onKey?.(event, index)) {
      // Handled by caller (for example ArrowLeft/ArrowRight tree expand/collapse).
    } else {
      return;
    }
    event.preventDefault();
  });

  return focusRow;
}
