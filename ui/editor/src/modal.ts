/*
 * The one modal scaffold: backdrop, card, captured Escape, backdrop dismissal, a Tab trap,
 * and focus restore.
 *
 * Six dialogs hand-rolled this - help, sponsor, settings, references, sync, and the shell's
 * remove confirm - and the thing a modal SHOULD do was therefore written zero times: every
 * card said aria-modal="true" while Tab walked straight out of it into the editor behind.
 * The trap lives here once now, and so do the pieces the six copies each spelled out. The
 * shared .modal-backdrop and .modal-card rules carry the geometry; a dialog's own ids stay
 * on the elements so its width, padding and probes keep working.
 */

import { closeContextMenu, dismissPopups, hasOpenContextMenu } from "./contextmenu.js";

export interface ModalOptions {
  /** The backdrop element's id, kept per dialog so its CSS overrides and probes still bind. */
  backdropId: string;

  /** The card element's id, kept for the same reason. */
  cardId: string;

  /** The card's accessible name. */
  label: string;

  /** "alertdialog" for a question that interrupts; "dialog" (the default) otherwise. */
  role?: "dialog" | "alertdialog";

  /**
   * Optional predicate checked before Escape dismisses the modal. Return false to let an
   * inner widget (such as a Monaco completion popup, hover, find bar, or selection) handle Escape.
   */
  shouldDismissOnEscape?: ((event: KeyboardEvent) => boolean) | undefined;

  /**
   * Optional guard checked before dismissing via Escape, backdrop click, or dismiss().
   * Return false to veto dismissal (for example to show an unsaved-changes confirmation).
   */
  beforeDismiss?: (() => boolean) | undefined;

  /** Runs once after the modal is gone and focus is back where it was. */
  closed?: (() => void) | undefined;
}

export interface OpenModal {
  backdrop: HTMLDivElement;
  card: HTMLDivElement;

  /** Takes the modal down (respecting beforeDismiss). Idempotent. */
  dismiss: () => void;

  /** Forces the modal down, bypassing beforeDismiss (used after user confirms discard). */
  forceDismiss: () => void;
}

/** The cards standing, in the order they opened: the last is the one on top. */
const standingCards: HTMLElement[] = [];

/** True while any modal dialog is open on top of the page. */
export function hasOpenModal(): boolean {
  return standingCards.length > 0;
}

/**
 * Everything in the card the keyboard can land on, in DOM order. Queried live on every Tab
 * rather than snapshotted at open, because dialog content changes while it stands - the sync
 * dialog rebuilds its whole plan table on refresh.
 */
function focusRing(card: HTMLElement): HTMLElement[] {
  return [
    ...card.querySelectorAll<HTMLElement>(
      'button, [href], input, select, textarea, [tabindex]:not([tabindex="-1"])',
    ),
  ].filter((one) => {
    if (one.tabIndex < 0 || one.matches(":disabled")) {
      return false;
    }
    const style = getComputedStyle(one);
    return (
      (one.offsetParent !== null || style.position === "fixed") && style.visibility !== "hidden"
    );
  });
}

let beforeOpenCallbacks: (() => void)[] | undefined;

/** Registers a hook invoked whenever a modal opens (for example, to dismiss an open menubar). */
export function registerModalBeforeOpen(callback: () => void): void {
  (beforeOpenCallbacks ??= []).push(callback);
}

/**
 * Opens an empty modal and hands back its card for the caller to fill. The caller focuses its
 * own first control once the content is in; the trap keeps the cycle inside from then on.
 */
export function openModal(options: ModalOptions): OpenModal {
  dismissPopups();
  if (beforeOpenCallbacks) {
    for (const callback of beforeOpenCallbacks) {
      callback();
    }
  }
  const backdrop = document.createElement("div");
  backdrop.id = options.backdropId;
  backdrop.className = "modal-backdrop";
  backdrop.dataset.sf = "xl-modal-backdrop";

  const card = document.createElement("div");
  card.id = options.cardId;
  card.className = "modal-card";
  card.dataset.sf = "xl-modal-card";
  card.setAttribute("role", options.role ?? "dialog");
  card.setAttribute("aria-modal", "true");
  card.setAttribute("aria-label", options.label);

  // Where focus came from, to give it back. aria-modal promises the page behind is inert
  // while the card stands; restoring focus on the way out is that promise kept in reverse.
  const wasFocused = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  let standing = true;

  const forceDismiss = (): void => {
    if (!standing) {
      return;
    }

    standing = false;
    closeContextMenu();
    const at = standingCards.lastIndexOf(card);
    const wasTop = at === standingCards.length - 1;
    if (at >= 0) {
      standingCards.splice(at, 1);
    }
    document.removeEventListener("keydown", onKey, true);
    backdrop.remove();

    if (wasTop && wasFocused?.isConnected) {
      wasFocused.focus();
    }

    // After the restore, so a closed() that chooses its own focus target wins.
    options.closed?.();
  };

  const dismiss = (): void => {
    if (!standing) {
      return;
    }
    if (options.beforeDismiss && !options.beforeDismiss()) {
      return;
    }
    forceDismiss();
  };

  const onKey = (event: KeyboardEvent): void => {
    // Only the card on top answers. Every standing modal listens on the document, and a
    // listener there is not stopped by another's stopPropagation: Escape on a confirm opened
    // from inside a card closed the confirm and the card under it.
    if (standingCards[standingCards.length - 1] !== card) {
      return;
    }

    // Captured, because Monaco answers Escape too and would otherwise swallow it first.
    if (event.key === "Escape") {
      // A context menu opened on top of the modal consumes Escape first.
      if (hasOpenContextMenu()) {
        return;
      }

      // A control inside the card that has something of its own open, and says so, takes
      // Escape first: a tooltip closes before the dialog behind it does. This listener is
      // captured on the document, so it runs BEFORE the control's own, and without standing
      // down here the control never saw the key - Escape on a Settings "i" closed Settings.
      const opened =
        event.target instanceof Element
          ? event.target.closest('[data-escape-first][aria-expanded="true"]')
          : null;
      if (opened && card.contains(opened)) {
        return;
      }

      // A search/filter input with non-empty text clears itself on the first Escape before a
      // second Escape dismisses the modal.
      if (
        event.target instanceof HTMLInputElement &&
        event.target.dataset.escapeClear !== undefined &&
        event.target.value.length > 0 &&
        card.contains(event.target)
      ) {
        return;
      }

      if (options.shouldDismissOnEscape && !options.shouldDismissOnEscape(event)) {
        return;
      }

      event.preventDefault();
      event.stopPropagation();
      dismiss();
      return;
    }

    // The trap aria-modal claims: Tab cycles inside the card, and a focus that escaped by
    // some other route is pulled back in on the next Tab rather than left wandering.
    if (event.key === "Tab") {
      const ring = focusRing(card);
      const first = ring[0];
      const last = ring[ring.length - 1];
      if (!first || !last) {
        event.preventDefault();
        return;
      }

      const active = document.activeElement;
      const inside = active instanceof Node && card.contains(active);
      if (event.shiftKey && (!inside || active === first)) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && (!inside || active === last)) {
        event.preventDefault();
        first.focus();
      }
    }
  };

  // Mousedown, not click: a drag that starts on the card and releases over the backdrop is a
  // missed text selection, not a request to close.
  backdrop.addEventListener("mousedown", (event) => {
    if (event.target === backdrop && !hasOpenContextMenu()) {
      dismiss();
    }
  });
  standingCards.push(card);
  document.addEventListener("keydown", onKey, true);

  backdrop.appendChild(card);
  document.body.appendChild(backdrop);

  return { backdrop, card, dismiss, forceDismiss };
}
