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
import "./i18nCatalog.js";
import { isImeComposing, uiT } from "./i18n.js";
import {
  mergeJsonPreference,
  readJsonObjectPreference,
  watchUiPreference,
  type PreferenceKey,
} from "./preferences.js";
import { sf } from "./sf.js";

/** Configuration for making any `openModal` card resizable with persisted viewport-clamped geometry. */
export interface ModalResizeConfig {
  /** Shared preference key where `{ width, height }` are persisted across sessions. */
  preferenceKey: PreferenceKey;
  /** Minimum card width in px. */
  minWidth: number;
  /** Minimum card height in px. */
  minHeight: number;
  /** Optional DOM id for the corner resize handle element. */
  handleId?: string;
  /** Inset margin kept clear from viewport edges (defaults to 32px). */
  viewportMargin?: number;
}

const PERSISTED_MODAL_KEYS: readonly PreferenceKey[] = [
  "referencesDialog",
  "depGraphDialog",
  "projectReplaceDialog",
  "workbookHealthDialog",
  "moduleTemplateDialog",
  "refMapDialog",
  "codeStyleDialog",
];
for (const key of PERSISTED_MODAL_KEYS) {
  watchUiPreference(key, () => {
    // Hydrated into preferences cache on boot; consumed lazily whenever each modal opens.
  });
}

function loadPersistedModalSize(key: PreferenceKey): { width?: number; height?: number } {
  const parsed = readJsonObjectPreference(key);
  const out: { width?: number; height?: number } = {};
  if (typeof parsed.width === "number" && Number.isFinite(parsed.width) && parsed.width > 0) {
    out.width = parsed.width;
  }
  if (typeof parsed.height === "number" && Number.isFinite(parsed.height) && parsed.height > 0) {
    out.height = parsed.height;
  }
  return out;
}

function savePersistedModalSize(
  key: PreferenceKey,
  size: { width?: number; height?: number },
): void {
  // Merge into existing JSON so modals that persist extra state (e.g. References `scale`) keep it.
  if (size.width !== undefined && size.height !== undefined) {
    mergeJsonPreference(key, { width: size.width, height: size.height });
  } else {
    mergeJsonPreference(key, { width: undefined, height: undefined });
  }
}

export interface ModalOptions {
  /** The backdrop element's id, kept per dialog so its CSS overrides and probes still bind. */
  backdropId: string;

  /** The card element's id, kept for the same reason. */
  cardId: string;

  /** The card's accessible name. */
  label: string;

  /** "alertdialog" for a question that interrupts; "dialog" (the default) otherwise. */
  role?: "dialog" | "alertdialog";

  /** Optional StarfallCSS card variant (for example "tool" for padded flex tool dialogs). */
  variant?: "tool";

  /** Makes the modal card resizable from its bottom-right corner with persisted geometry. */
  resizable?: ModalResizeConfig;

  /**
   * Enables maximize/restore viewport fill on this modal card (opt-in; other modals stay untouched).
   * When paired with `resizable`, maximizing temporarily hides the corner grip and preserves the
   * user's saved normal dimensions for restore.
   */
  maximizable?: boolean | { onChange?: (maximized: boolean) => void };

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

  /** True while the modal is maximized (always false unless `maximizable` was enabled). */
  isMaximized: () => boolean;

  /** Sets the maximized state (no-op unless `maximizable` was enabled). */
  setMaximized: (next: boolean) => void;

  /** Toggles maximized state and returns the resulting state (false unless `maximizable`). */
  toggleMaximized: () => boolean;

  /** Subscribes to maximize/restore transitions on this modal; returns an unsubscribe callback. */
  onMaximizedChange: (listener: (maximized: boolean) => void) => () => void;
}

/** The cards standing, in the order they opened: the last is the one on top. */
const standingCards: HTMLElement[] = [];

/** True while any modal dialog is open on top of the page. */
export function hasOpenModal(): boolean {
  return standingCards.length > 0;
}

let modalIdleCallbacks: Set<() => void> | undefined;
let modalIdleScheduled = false;

/**
 * Registers a listener invoked on a microtask after the last standing modal closes
 * (`standingCards.length === 0`). Deferring by one microtask ensures synchronous modal
 * handoffs (`dismiss(); openNextModal();`) never fire a spurious idle notification.
 */
export function onAllModalsClosed(callback: () => void): () => void {
  const listeners = (modalIdleCallbacks ??= new Set());
  listeners.add(callback);
  return () => {
    listeners.delete(callback);
  };
}

function scheduleModalIdleCheck(): void {
  if (modalIdleScheduled || !modalIdleCallbacks || modalIdleCallbacks.size === 0) {
    return;
  }
  modalIdleScheduled = true;
  queueMicrotask(() => {
    modalIdleScheduled = false;
    if (standingCards.length > 0 || !modalIdleCallbacks || modalIdleCallbacks.size === 0) {
      return;
    }
    for (const callback of [...modalIdleCallbacks]) {
      if (standingCards.length > 0) {
        break;
      }
      callback();
    }
  });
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

/** Closes any open Monaco shadow-root context menu so it never floats above an XLIDE modal. */
function dismissMonacoContextMenu(): void {
  for (const host of document.querySelectorAll(".shadow-root-host")) {
    const menu = host.shadowRoot?.querySelector<HTMLElement>(".monaco-menu");
    if (!menu) continue;
    menu.dispatchEvent(
      new KeyboardEvent("keydown", {
        key: "Escape",
        code: "Escape",
        keyCode: 27,
        bubbles: true,
        cancelable: true,
      }),
    );
    if (host.shadowRoot?.querySelector(".monaco-menu")) {
      document.body.dispatchEvent(
        new PointerEvent("pointerdown", { bubbles: true, cancelable: true }),
      );
      document.body.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, cancelable: true }));
    }
  }
}

/**
 * Opens an empty modal and hands back its card for the caller to fill. The caller focuses its
 * own first control once the content is in; the trap keeps the cycle inside from then on.
 */
export function openModal(options: ModalOptions): OpenModal {
  dismissPopups();
  dismissMonacoContextMenu();
  if (beforeOpenCallbacks) {
    for (const callback of beforeOpenCallbacks) {
      callback();
    }
  }
  const backdrop = document.createElement("div");
  backdrop.id = options.backdropId;
  backdrop.className = "modal-backdrop";
  backdrop.dataset.sf =
    options.role === "alertdialog" ? sf("xl-modal-backdrop", "confirm") : sf("xl-modal-backdrop");

  const card = document.createElement("div");
  card.id = options.cardId;
  card.className = "modal-card";
  if (options.variant === "tool") {
    card.dataset.sf = options.resizable
      ? sf("xl-modal-card", "tool", "resizable")
      : sf("xl-modal-card", "tool");
  } else {
    card.dataset.sf = options.resizable ? sf("xl-modal-card", "resizable") : sf("xl-modal-card");
  }
  card.setAttribute("role", options.role ?? "dialog");
  card.setAttribute("aria-modal", "true");
  card.setAttribute("aria-label", options.label);

  // Where focus came from, to give it back. aria-modal promises the page behind is inert
  // while the card stands; restoring focus on the way out is that promise kept in reverse.
  const wasFocused = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  let standing = true;
  let maximized = false;
  const maxEnabled = Boolean(options.maximizable);
  const maxOnChange =
    typeof options.maximizable === "object" ? options.maximizable.onChange : undefined;
  const maxListeners = new Set<(next: boolean) => void>();
  let disposeResize: (() => void) | null = null;
  let syncResizeForMaximize: (() => void) | null = null;

  const setMaximized = (next: boolean): void => {
    if (!maxEnabled || !standing || maximized === next) {
      return;
    }
    maximized = next;
    card.classList.toggle("modal-maximized", maximized);
    backdrop.classList.toggle("modal-backdrop-maximized", maximized);
    syncResizeForMaximize?.();
    for (const listener of [...maxListeners]) {
      listener(maximized);
    }
    maxOnChange?.(maximized);
  };

  const toggleMaximized = (): boolean => {
    setMaximized(!maximized);
    return maximized;
  };

  const onMaximizedChange = (listener: (next: boolean) => void): (() => void) => {
    maxListeners.add(listener);
    return () => {
      maxListeners.delete(listener);
    };
  };

  const forceDismiss = (): void => {
    if (!standing) {
      return;
    }

    standing = false;
    maxListeners.clear();
    disposeResize?.();
    disposeResize = null;
    syncResizeForMaximize = null;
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

    if (standingCards.length === 0) {
      scheduleModalIdleCheck();
    }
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
    if (!card.isConnected) {
      forceDismiss();
      return;
    }

    // Only the card on top answers. Every standing modal listens on the document, and a
    // listener there is not stopped by another's stopPropagation: Escape on a confirm opened
    // from inside a card closed the confirm and the card under it.
    if (standingCards[standingCards.length - 1] !== card) {
      return;
    }
    if (isImeComposing(event)) {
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

  if (options.resizable) {
    const cfg = options.resizable;
    const saved = loadPersistedModalSize(cfg.preferenceKey);
    const resize = attachModalResizeHandle({
      card,
      handleId: cfg.handleId ?? `${options.cardId}-resize-handle`,
      minWidth: cfg.minWidth,
      minHeight: cfg.minHeight,
      viewportMargin: cfg.viewportMargin ?? 32,
      isMaximized: () => maximized,
      getSize: () => saved,
      onResize: (width, height) => {
        saved.width = width;
        saved.height = height;
      },
      onCommit: () => savePersistedModalSize(cfg.preferenceKey, saved),
      onReset: () => {
        delete saved.width;
        delete saved.height;
        savePersistedModalSize(cfg.preferenceKey, saved);
      },
    });
    disposeResize = resize.dispose;
    syncResizeForMaximize = () => {
      resize.handle.hidden = maximized;
      resize.applySize();
    };
    card.appendChild(resize.handle);
    resize.applySize();
  }

  backdrop.appendChild(card);
  document.body.appendChild(backdrop);

  return {
    backdrop,
    card,
    dismiss,
    forceDismiss,
    isMaximized: () => maximized,
    setMaximized,
    toggleMaximized,
    onMaximizedChange,
  };
}

/**
 * If a modal element with `elementId` is already mounted, focuses the control matching
 * `focusSelector` (within that element, falling back to document-wide lookup) and returns the
 * existing element so singleton dialogs can bail out in one line.
 */
export function focusExistingModal(elementId: string, focusSelector?: string): HTMLElement | null {
  const existing = document.getElementById(elementId);
  if (!existing) {
    return null;
  }
  if (focusSelector) {
    const target =
      existing.querySelector<HTMLElement>(focusSelector) ??
      document.querySelector<HTMLElement>(focusSelector);
    target?.focus();
  }
  return existing;
}

export interface ConfirmModalAction<T> {
  label: string;
  value: T;
  id?: string;
  variant?: "primary" | "danger";
  extraClass?: string;
  autoFocus?: boolean;
}

export interface ConfirmModalOptions<T> {
  backdropId: string;
  cardId: string;
  label: string;
  title: string;
  detail: string;
  titleId?: string;
  detailId?: string;
  buttonsId?: string;
  defaultValue: T;
  actions: readonly ConfirmModalAction<T>[];
  onClosed: (chosen: T) => void;
}

/**
 * Opens a standard `role="alertdialog"` confirmation modal with title, detail prose, and action
 * buttons, preserving exact DOM IDs, classes, and focus semantics. Returns `null` when a modal
 * with `backdropId` is already mounted.
 */
export function openConfirmModal<T>(options: ConfirmModalOptions<T>): OpenModal | null {
  if (document.getElementById(options.backdropId)) {
    return null;
  }

  let chosen: T = options.defaultValue;
  const modal = openModal({
    backdropId: options.backdropId,
    cardId: options.cardId,
    label: options.label,
    role: "alertdialog",
    closed: () => options.onClosed(chosen),
  });

  const title = document.createElement("div");
  if (options.titleId) title.id = options.titleId;
  title.className = "modal-title";
  title.textContent = options.title;

  const detail = document.createElement("div");
  if (options.detailId) detail.id = options.detailId;
  detail.className = "modal-detail";
  detail.textContent = options.detail;

  const buttons = document.createElement("div");
  if (options.buttonsId) buttons.id = options.buttonsId;
  buttons.className = "modal-buttons";

  let focusTarget: HTMLButtonElement | null = null;
  for (const action of options.actions) {
    const button = document.createElement("button");
    button.type = "button";
    if (action.id) button.id = action.id;
    button.className = [action.extraClass, "modal-button", action.variant]
      .filter(Boolean)
      .join(" ");
    button.textContent = action.label;
    button.addEventListener("click", () => {
      chosen = action.value;
      modal.dismiss();
    });
    buttons.appendChild(button);
    if (action.autoFocus) {
      focusTarget = button;
    }
  }

  modal.card.append(title, detail, buttons);
  focusTarget?.focus();
  return modal;
}

/**
 * Shared 24x24 modal close button using StarfallCSS `xl-modal-close` (plus `.modal-close` hook).
 * Keeps Escape tooltip, accessible label, and codicon rendering uniform across all dialogs.
 */
export function createModalCloseButton(options: {
  id?: string;
  onClose: () => void;
  title?: string;
  ariaLabel?: string;
}): HTMLButtonElement {
  const close = document.createElement("button");
  close.type = "button";
  if (options.id) {
    close.id = options.id;
  }
  close.className = "modal-close";
  close.dataset.sf = sf("xl-modal-close");
  close.title = options.title ?? uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", options.ariaLabel ?? uiT("ui.vbide.tabs.menuClose"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", options.onClose);
  return close;
}

/**
 * Shared 24x24 modal maximize/restore button using StarfallCSS `xl-modal-close`, staying
 * visually and semantically aligned with the Power Query modal maximize/restore control.
 */
export function createModalMaximizeButton(options: {
  id?: string | undefined;
  modal: OpenModal;
}): HTMLButtonElement {
  const button = document.createElement("button");
  button.type = "button";
  if (options.id) {
    button.id = options.id;
  }
  button.className = "modal-maximize";
  button.dataset.sf = sf("xl-modal-close");

  const icon = document.createElement("span");
  icon.setAttribute("aria-hidden", "true");
  button.appendChild(icon);

  const sync = (isMax: boolean): void => {
    icon.className = isMax ? "codicon codicon-screen-normal" : "codicon codicon-screen-full";
    const label = uiT(
      isMax ? "ui.vbide.pq.modal.restoreWindow" : "ui.vbide.pq.modal.maximizeWindow",
    );
    button.title = label;
    button.setAttribute("aria-label", label);
    button.setAttribute("aria-pressed", String(isMax));
  };
  sync(options.modal.isMaximized());
  options.modal.onMaximizedChange(sync);
  button.addEventListener("click", () => {
    options.modal.toggleMaximized();
  });
  return button;
}

/**
 * Shared header row for tool modals: a title heading paired with a 24x24 close button
 * (and optional inline subtitle + maximize/restore button when opted in).
 */
export function createModalHeader(options: {
  title: string;
  closeId: string;
  onClose: () => void;
  titleClass?: string;
  subtitle?: HTMLElement;
  maximize?: { id?: string; modal: OpenModal };
}): {
  head: HTMLDivElement;
  title: HTMLHeadingElement;
  close: HTMLButtonElement;
  maximize?: HTMLButtonElement;
} {
  const head = document.createElement("div");
  head.className = "modal-head";

  const title = document.createElement("h2");
  title.className = options.titleClass ?? "health-title";
  title.textContent = options.title;

  const close = createModalCloseButton({ id: options.closeId, onClose: options.onClose });

  let titleNode: HTMLElement = title;
  if (options.subtitle) {
    const main = document.createElement("div");
    main.className = "modal-head-main";
    main.append(title, options.subtitle);
    titleNode = main;
  }

  if (options.maximize) {
    const maxModal = options.maximize.modal;
    const maximize = createModalMaximizeButton({
      id: options.maximize.id,
      modal: maxModal,
    });
    const actions = document.createElement("div");
    actions.className = "modal-head-actions";
    actions.append(maximize, close);
    head.append(titleNode, actions);
    head.addEventListener("dblclick", (event) => {
      if ((event.target as Element | null)?.closest("button, input, select, a")) {
        return;
      }
      window.getSelection()?.removeAllRanges();
      maxModal.toggleMaximized();
    });
    return { head, title, close, maximize };
  }

  head.append(titleNode, close);
  return { head, title, close };
}

/** Clamps a resizable modal's width/height cleanly inside the current viewport. */
export function clampModalSize(
  width: number,
  height: number,
  viewportWidth: number,
  viewportHeight: number,
  minWidth: number,
  minHeight: number,
  viewportMargin = 32,
): { width: number; height: number } {
  const maxW = Math.max(200, viewportWidth - viewportMargin);
  const maxH = Math.max(180, viewportHeight - viewportMargin);
  const minW = Math.min(minWidth, maxW);
  const minH = Math.min(minHeight, maxH);
  return {
    width: Math.round(Math.max(minW, Math.min(width, maxW))),
    height: Math.round(Math.max(minH, Math.min(height, maxH))),
  };
}

export interface ModalResizeHandleOptions {
  card: HTMLElement;
  handleId: string;
  minWidth: number;
  minHeight: number;
  viewportMargin?: number;
  isMaximized?: () => boolean;
  getSize: () => { width?: number; height?: number };
  onResize: (width: number, height: number) => void;
  onCommit: () => void;
  onReset: () => void;
}

/**
 * Builds an RTL-aware bottom-right corner resize grip for a centered flex modal card
 * (2x delta keeps the corner glued to the pointer, double-click resets, window resize clamps).
 */
export function attachModalResizeHandle(options: ModalResizeHandleOptions): {
  handle: HTMLDivElement;
  applySize: () => void;
  dispose: () => void;
} {
  const { card, handleId, minWidth, minHeight, isMaximized, getSize, onResize, onCommit, onReset } =
    options;
  const margin = options.viewportMargin ?? 32;

  const applySize = (): void => {
    if (isMaximized?.()) {
      card.style.removeProperty("width");
      card.style.removeProperty("height");
      card.style.removeProperty("max-width");
      card.style.removeProperty("max-height");
      return;
    }
    const size = getSize();
    if (size.width !== undefined && size.height !== undefined) {
      const clamped = clampModalSize(
        size.width,
        size.height,
        window.innerWidth,
        window.innerHeight,
        minWidth,
        minHeight,
        margin,
      );
      card.style.width = `${clamped.width}px`;
      card.style.height = `${clamped.height}px`;
      card.style.maxWidth = `${Math.max(minWidth, window.innerWidth - margin)}px`;
      card.style.maxHeight = `${Math.max(minHeight, window.innerHeight - margin)}px`;
    } else {
      card.style.removeProperty("width");
      card.style.removeProperty("height");
      card.style.removeProperty("max-width");
      card.style.removeProperty("max-height");
    }
  };

  const handle = document.createElement("div");
  handle.id = handleId;
  handle.dataset.sf = sf("xl-resize-handle");
  handle.title = uiT("ui.vbide.references.resizeHandle");
  handle.setAttribute("aria-hidden", "true");

  handle.addEventListener("dblclick", () => {
    onReset();
    applySize();
  });

  let abortActiveResize: (() => void) | null = null;
  handle.addEventListener("pointerdown", (startEvent) => {
    if (startEvent.button !== 0 || isMaximized?.()) {
      return;
    }
    abortActiveResize?.();
    startEvent.preventDefault();
    startEvent.stopPropagation();
    const startRect = card.getBoundingClientRect();
    const startX = startEvent.clientX;
    const startY = startEvent.clientY;
    const isRtl = document.documentElement.dir === "rtl";
    const pointerId = startEvent.pointerId;
    try {
      handle.setPointerCapture(pointerId);
    } catch {
      // Fallback to window listeners below.
    }

    const onMove = (moveEvent: PointerEvent): void => {
      if (moveEvent.pointerId !== pointerId) {
        return;
      }
      const dx = (moveEvent.clientX - startX) * (isRtl ? -2 : 2);
      const dy = (moveEvent.clientY - startY) * 2;
      const clamped = clampModalSize(
        startRect.width + dx,
        startRect.height + dy,
        window.innerWidth,
        window.innerHeight,
        minWidth,
        minHeight,
        margin,
      );
      onResize(clamped.width, clamped.height);
      applySize();
    };

    const cleanupResize = (): void => {
      try {
        handle.releasePointerCapture(pointerId);
      } catch {
        // Ignore if capture was already released.
      }
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onEnd);
      window.removeEventListener("pointercancel", onEnd);
      if (abortActiveResize === cleanupResize) {
        abortActiveResize = null;
      }
    };

    const onEnd = (endEvent: PointerEvent): void => {
      if (endEvent.pointerId !== pointerId) {
        return;
      }
      cleanupResize();
      onCommit();
    };

    abortActiveResize = cleanupResize;
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onEnd);
    window.addEventListener("pointercancel", onEnd);
  });

  const onWindowResize = (): void => {
    applySize();
  };
  window.addEventListener("resize", onWindowResize);

  const dispose = (): void => {
    abortActiveResize?.();
    window.removeEventListener("resize", onWindowResize);
  };

  return { handle, applySize, dispose };
}
