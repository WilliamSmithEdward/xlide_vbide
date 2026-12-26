/*
 * One context menu at a time, drawn with the same dropdown styling as the menu bar so every menu
 * in the product is one thing.
 *
 * Items are curated per object class by the caller, which is the point: a context menu is a claim
 * about what makes sense for the thing that was clicked, and an option that does not apply to the
 * class is left out rather than shown disabled.
 */

import { positionPointerPopup } from "./popupPosition.js";
import { sf } from "./sf.js";

export interface ContextMenuItem {
  /** Absent on a separator. */
  label?: string;
  /** Defaults to true. Disabled items are shown when the action exists but cannot run now. */
  enabled?: boolean;
  /**
   * The one of several that is in force. A menu where any item says so, either way, gets the
   * menu bar's tick column, so the captions line up whichever is ticked.
   */
  checked?: boolean;
  run?: () => void;
}

let openMenu: HTMLElement | null = null;
let highlighted = -1;
let closeListeners: (() => void) | null = null;
let justClosedByPointer = false;

/** What to run when the menu goes, whichever way it goes. See showContextMenu. */
let dismissed: (() => void) | null = null;
let popupDisposers: Map<string, () => void> | undefined;

/** Registers a popup surface (such as the menubar or toolbar flyouts) so opening another menu or modal dismisses it. */
export function registerPopupDisposer(id: string, close: () => void): void {
  (popupDisposers ??= new Map()).set(id, close);
}

/** Dismisses open popup surfaces other than `except`. */
export function dismissPopups(except?: string): void {
  if (except !== "contextmenu") {
    closeContextMenu();
  }
  if (!popupDisposers) {
    return;
  }
  for (const [id, close] of popupDisposers) {
    if (id !== except) {
      close();
    }
  }
}

/** True while a shell context menu dropdown is open on top of the page, or was just dismissed
 * by the current pointer gesture (so a modal backdrop mousedown on the same click ignores it). */
export function hasOpenContextMenu(): boolean {
  return openMenu !== null || justClosedByPointer;
}

/** Closes the open context menu, if any. */
export function closeContextMenu(): void {
  openMenu?.remove();
  openMenu = null;
  highlighted = -1;
  closeListeners?.();
  closeListeners = null;

  // Last, and cleared before it runs: the callback may open another menu, and it must not be
  // this one's dismissal that the next one inherits.
  const wasDismissed = dismissed;
  dismissed = null;
  wasDismissed?.();
}

/**
 * Shows a context menu at a screen position, replacing any menu already open.
 *
 * `onClosed` runs however the menu goes: an item chosen, Escape, a click elsewhere, or another
 * menu replacing it. A caller that marked something to show WHICH thing the menu is about needs
 * that mark taken back, and there is exactly one place that knows the menu is gone.
 */
export function showContextMenu(
  x: number,
  y: number,
  items: ContextMenuItem[],
  onClosed?: () => void,
  /** "above" opens it upward from the point: for a control on the status bar. */
  placement: "below" | "above" = "below",
): void {
  closeContextMenu();
  dismissPopups("contextmenu");

  const rows = items.filter((item) => item.label !== undefined);
  if (rows.length === 0) {
    // Nothing to show, so nothing was ever marked: the caller's undo still has to run, or a
    // right-click that produced no menu would leave its highlight behind for good.
    onClosed?.();
    return;
  }

  dismissed = onClosed ?? null;

  const menu = document.createElement("div");
  menu.className = "menu-dropdown";
  menu.dataset.sf = sf("xl-menu-dropdown");
  menu.setAttribute("role", "menu");
  let pointerDownInMenu = false;
  menu.addEventListener("pointerdown", (event) => {
    if (event.button === 0) {
      pointerDownInMenu = true;
    }
  });
  menu.addEventListener("pointerleave", () => {
    setHighlight(menu, -1);
  });

  const ticked = rows.some((item) => item.checked !== undefined);

  let first = true;
  let pendingSep = false;
  for (const item of items) {
    if (item.label === undefined) {
      if (!first) pendingSep = true;
      continue;
    }

    if (pendingSep) {
      const divider = document.createElement("div");
      divider.className = "menu-separator";
      divider.setAttribute("role", "separator");
      menu.appendChild(divider);
      pendingSep = false;
    }

    first = false;
    const enabled = item.enabled !== false;

    const row = document.createElement("div");
    row.className = "menu-item" + (enabled ? "" : " disabled");
    row.dataset.i = String(rows.indexOf(item));
    row.setAttribute("role", "menuitem");
    if (!enabled) {
      row.setAttribute("aria-disabled", "true");
    }

    if (ticked) {
      const check = document.createElement("span");
      check.className = "menu-check codicon codicon-check" + (item.checked ? "" : " blank");
      check.setAttribute("aria-hidden", "true");
      row.appendChild(check);
      if (item.checked !== undefined) {
        row.setAttribute("role", "menuitemradio");
        row.setAttribute("aria-checked", String(item.checked === true));
      }
    }

    const caption = document.createElement("span");
    caption.className = "menu-caption";
    caption.textContent = item.label;
    row.appendChild(caption);

    row.addEventListener("pointerenter", () => {
      setHighlight(menu, enabled ? Number(row.dataset.i) : -1);
    });
    row.addEventListener("pointerup", (event) => {
      if (event.button !== 0 || !pointerDownInMenu) {
        return;
      }
      if (enabled) {
        closeContextMenu();
        item.run?.();
      }
    });

    menu.appendChild(row);
  }

  document.body.appendChild(menu);

  // Positioned with cursor clearance and flip-above/flip-left near viewport edges so the menu
  // never opens directly underneath the mouse pointer (#466).
  const pos = positionPointerPopup(
    x,
    y,
    { width: menu.offsetWidth, height: menu.offsetHeight },
    { width: window.innerWidth, height: window.innerHeight },
    {
      placement,
      rtl: document.documentElement.dir === "rtl",
      offsetX: 4,
      offsetY: 4,
      margin: 4,
    },
  );
  menu.style.left = `${pos.left}px`;
  menu.style.top = `${pos.top}px`;

  openMenu = menu;

  const onPointerDown = (event: PointerEvent) => {
    if (!(event.target instanceof Element) || !event.target.closest(".menu-dropdown")) {
      justClosedByPointer = true;
      setTimeout(() => {
        justClosedByPointer = false;
      }, 0);
      closeContextMenu();
    }
  };

  const moveHighlight = (startIdx: number, delta: 1 | -1): void => {
    if (!openMenu || rows.length === 0) return;
    for (let step = 0; step < rows.length; step++) {
      const idx = (startIdx + step * delta + rows.length) % rows.length;
      if (rows[idx]?.enabled !== false) {
        setHighlight(openMenu, idx);
        return;
      }
    }
  };

  const onKeyDown = (event: KeyboardEvent) => {
    if (!openMenu) {
      return;
    }

    if (event.key === "Escape" || event.key === "Tab") {
      closeContextMenu();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      const delta: 1 | -1 = event.key === "ArrowDown" ? 1 : -1;
      const start =
        highlighted < 0
          ? delta > 0
            ? 0
            : rows.length - 1
          : (highlighted + delta + rows.length) % rows.length;
      moveHighlight(start, delta);
    } else if (event.key === "Home") {
      moveHighlight(0, 1);
    } else if (event.key === "End") {
      moveHighlight(rows.length - 1, -1);
    } else if (event.key === "Enter" || event.key === " ") {
      const item = rows[highlighted];
      if (item && item.enabled !== false) {
        closeContextMenu();
        item.run?.();
      }
    } else {
      return;
    }

    event.preventDefault();
    event.stopPropagation();
    event.stopImmediatePropagation();
  };

  document.addEventListener("pointerdown", onPointerDown, true);
  document.addEventListener("keydown", onKeyDown, true);
  window.addEventListener("blur", closeContextMenu);
  window.addEventListener("resize", closeContextMenu);
  closeListeners = () => {
    document.removeEventListener("pointerdown", onPointerDown, true);
    document.removeEventListener("keydown", onKeyDown, true);
    window.removeEventListener("blur", closeContextMenu);
    window.removeEventListener("resize", closeContextMenu);
  };
}

function setHighlight(menu: HTMLElement, i: number): void {
  highlighted = i;
  for (const row of menu.querySelectorAll<HTMLElement>(".menu-item")) {
    const active = row.dataset.i === String(i);
    row.classList.toggle("highlight", active);
    if (active) {
      row.scrollIntoView({ block: "nearest" });
    }
  }
}
