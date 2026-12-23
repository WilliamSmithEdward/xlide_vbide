/*
 * Text that is cut short says the rest on hover (#193).
 *
 * The rule for this surface is that a row, a label or a button keeps to one line and ends in an
 * ellipsis when it runs out of room, rather than wrapping and pushing its neighbours about. An
 * ellipsis is a promise that there is more, so the whole text has to be one hover away, and it
 * has to be so everywhere: a pane that clips without saying the rest is a pane that hides things.
 *
 * ONE LISTENER, not a title set by every renderer. Ninety-odd places on this page write text
 * into rows, and whether any of it is clipped depends on a width nobody knows when the row is
 * built: a dock is dragged, a window is resized, a name is long in one project and short in the
 * next. So the question is asked at the only moment it has an answer, when the pointer arrives:
 * is this element, or one just above it, styled to end in an ellipsis, and is it actually cut?
 *
 * The browser's own tooltip carries it. It waits before it shows, it follows the system's
 * settings, it never takes focus and it cannot be left standing, which is what a rollover over
 * every row in the product has to be.
 */

/** Set on an element whose title this module wrote, so it can take it back. */
const OURS = "overflowTip";

/** How far up from the pointer's target an ellipsis is looked for: the text, its cell, its row. */
const REACH = 4;

/**
 * The element at or above `start` that is styled to end in an ellipsis, or null. Nothing inside
 * a code editor: its lines scroll, and Monaco's own widgets say what they mean to.
 */
function ellipsisHolder(start: Element | null): HTMLElement | null {
  if (start === null || start.closest(".monaco-editor") !== null) {
    return null;
  }

  let at: Element | null = start;
  for (let depth = 0; at !== null && depth < REACH; depth++) {
    if (at instanceof HTMLElement && getComputedStyle(at).textOverflow === "ellipsis") {
      return at;
    }

    at = at.parentElement;
  }

  return null;
}

/** What a clipped element would say in full: its text on one line, or a list's chosen entry. */
export function fullText(holder: HTMLElement): string {
  if (holder instanceof HTMLSelectElement) {
    return (holder.selectedOptions[0]?.textContent ?? "").replace(/\s+/g, " ").trim();
  }

  if (holder instanceof HTMLInputElement || holder instanceof HTMLTextAreaElement) {
    // What somebody is typing is theirs to read by moving the caret, and may be a secret.
    return "";
  }

  return (holder.textContent ?? "").replace(/\s+/g, " ").trim();
}

/**
 * Gives a clipped element its whole text as a tooltip, and takes it back once it fits.
 *
 * A title somebody else wrote is left alone, on the element or anywhere above it: a row that
 * already explains itself on hover says something more useful than its own text repeated.
 * Answers the title now standing because of this module, or null.
 */
function refreshOverflowTip(holder: HTMLElement): string | null {
  const ours = holder.dataset[OURS] !== undefined;

  // One pixel of grace: scrollWidth is rounded and a fractional layout width is not.
  const clipped = holder.scrollWidth > holder.clientWidth + 1;
  const text = clipped ? fullText(holder) : "";

  if (text === "") {
    if (ours) {
      holder.removeAttribute("title");
      delete holder.dataset[OURS];
    }

    return null;
  }

  if (!ours && holder.closest("[title]") !== null) {
    return null;
  }

  if (holder.title !== text) {
    holder.title = text;
  }

  if (!ours) {
    holder.dataset[OURS] = "";
  }
  return text;
}

/** Starts answering hovers. Once per page. */
export function installOverflowTips(root: Document = document): void {
  root.addEventListener(
    "pointerover",
    (event) => {
      const holder = ellipsisHolder(event.target instanceof Element ? event.target : null);
      if (holder === null) {
        return;
      }
      // Moving between descendants inside the same holder cannot change whether it is clipped.
      // Synthetic pointerover events without relatedTarget still refresh synchronously.
      if (event.relatedTarget instanceof Node && holder.contains(event.relatedTarget)) {
        return;
      }
      refreshOverflowTip(holder);
    },
    { capture: true, passive: true },
  );
}
