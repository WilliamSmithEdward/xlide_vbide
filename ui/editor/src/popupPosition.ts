/*
 * Shared viewport-aware positioning for floating popups, dropdowns, tooltips, and context menus (#466).
 *
 * Two rules govern every floating surface in XLIDE:
 * 1. Pointer-triggered menus open with a small clearance offset from the pointer tip and FLIP
 *    to the opposite side (left / above) when near a viewport edge rather than sliding back
 *    underneath the mouse cursor.
 * 2. Anchor-triggered dropdowns and popovers open cleanly separated from their trigger control,
 *    flip above when space below is insufficient and space above is larger, and clamp within the
 *    viewport margin so they never clip off-screen or go negative.
 */

export interface ViewportSize {
  width: number;
  height: number;
}

export interface PopupSize {
  width: number;
  height: number;
}

export interface AnchorRect {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

export interface PopupCoords {
  left: number;
  top: number;
  placement: "below" | "above";
  maxHeight?: number;
}

export interface AnchoredPopupOptions {
  /** Preferred horizontal alignment relative to anchor (default "start": left in LTR, right in RTL). */
  align?: "start" | "end";
  /** Right-to-left layout flag. */
  rtl?: boolean;
  /** Gap in px between anchor edge and popup edge (default 4). */
  gap?: number;
  /** Minimum viewport edge inset in px (default 4). */
  margin?: number;
  /** Preferred vertical side (default "below"). */
  preferred?: "below" | "above";
  /** Optional minimum height in px when constraining maxHeight in short viewports. */
  minHeight?: number;
}

export interface PointerPopupOptions {
  /** Preferred vertical side relative to pointer (default "below"). */
  placement?: "below" | "above";
  /** Right-to-left layout flag. */
  rtl?: boolean;
  /** Horizontal clearance from cursor tip in px (default 4). */
  offsetX?: number;
  /** Vertical clearance from cursor tip in px (default 4). */
  offsetY?: number;
  /** Minimum viewport edge inset in px (default 4). */
  margin?: number;
}

function clamp(value: number, min: number, max: number): number {
  if (max < min) {
    return min;
  }
  return Math.max(min, Math.min(value, max));
}

/**
 * Computes clamped, flip-aware coordinates for a popup anchored to a button or control rect.
 */
export function positionAnchoredPopup(
  anchor: AnchorRect,
  popup: PopupSize,
  viewport: ViewportSize,
  options: AnchoredPopupOptions = {},
): PopupCoords {
  const align = options.align ?? "start";
  const rtl = options.rtl ?? false;
  const gap = options.gap ?? 4;
  const margin = options.margin ?? 4;
  const preferred = options.preferred ?? "below";
  const minHeight = options.minHeight ?? 80;

  // Horizontal: align start (left in LTR, right in RTL) or end (right in LTR, left in RTL).
  const alignRight = rtl ? align === "start" : align === "end";
  const rawLeft = alignRight ? anchor.right - popup.width : anchor.left;
  const left = Math.round(clamp(rawLeft, margin, viewport.width - popup.width - margin));

  const spaceBelow = viewport.height - anchor.bottom - gap - margin;
  const spaceAbove = anchor.top - gap - margin;

  let placement: "below" | "above" = preferred;
  if (preferred === "below") {
    if (popup.height > spaceBelow && spaceAbove > spaceBelow) {
      placement = "above";
    }
  } else {
    if (popup.height > spaceAbove && spaceBelow > spaceAbove) {
      placement = "below";
    }
  }

  const available = placement === "below" ? spaceBelow : spaceAbove;
  const effectiveHeight = available >= minHeight
    ? Math.min(popup.height, available)
    : popup.height;

  const rawTop = placement === "below"
    ? anchor.bottom + gap
    : anchor.top - gap - effectiveHeight;

  const top = Math.round(clamp(rawTop, margin, viewport.height - effectiveHeight - margin));

  const result: PopupCoords = { left, top, placement };
  if (popup.height > available && available >= minHeight) {
    result.maxHeight = Math.floor(available);
  }
  return result;
}

/**
 * Computes cursor-avoiding, flip-aware coordinates for a pointer-triggered context menu.
 *
 * Unlike plain clamping (which slides a menu directly underneath the mouse pointer near the
 * right or bottom viewport edge), this flips the menu to the opposite side of `(x, y)` whenever
 * it does not fit on the preferred side, keeping a `offsetX`/`offsetY` clearance from the cursor.
 */
export function positionPointerPopup(
  x: number,
  y: number,
  popup: PopupSize,
  viewport: ViewportSize,
  options: PointerPopupOptions = {},
): PopupCoords {
  const preferred = options.placement ?? "below";
  const rtl = options.rtl ?? false;
  const offsetX = options.offsetX ?? 4;
  const offsetY = options.offsetY ?? 4;
  const margin = options.margin ?? 4;

  // Horizontal: open away from cursor in reading direction; flip to opposite side if clipped.
  let rawLeft: number;
  if (!rtl) {
    const rightSide = x + offsetX;
    const leftSide = x - offsetX - popup.width;
    if (rightSide + popup.width <= viewport.width - margin) {
      rawLeft = rightSide;
    } else if (leftSide >= margin) {
      rawLeft = leftSide;
    } else {
      // Neither side fits cleanly; pick whichever side keeps the menu farther from covering the cursor.
      rawLeft = (viewport.width - x) >= x ? rightSide : leftSide;
    }
  } else {
    const leftSide = x - offsetX - popup.width;
    const rightSide = x + offsetX;
    if (leftSide >= margin) {
      rawLeft = leftSide;
    } else if (rightSide + popup.width <= viewport.width - margin) {
      rawLeft = rightSide;
    } else {
      rawLeft = x >= (viewport.width - x) ? leftSide : rightSide;
    }
  }
  const left = Math.round(clamp(rawLeft, margin, viewport.width - popup.width - margin));

  // Vertical: open below (or above) with cursor clearance; flip to opposite side when clipped.
  const belowTop = y + offsetY;
  const aboveTop = y - offsetY - popup.height;
  const fitsBelow = belowTop + popup.height <= viewport.height - margin;
  const fitsAbove = aboveTop >= margin;

  let placement: "below" | "above";
  let rawTop: number;
  if (preferred === "below") {
    if (fitsBelow) {
      placement = "below";
      rawTop = belowTop;
    } else if (fitsAbove || (y - margin) > (viewport.height - y - margin)) {
      placement = "above";
      rawTop = aboveTop;
    } else {
      placement = "below";
      rawTop = belowTop;
    }
  } else {
    if (fitsAbove) {
      placement = "above";
      rawTop = aboveTop;
    } else if (fitsBelow || (viewport.height - y - margin) > (y - margin)) {
      placement = "below";
      rawTop = belowTop;
    } else {
      placement = "above";
      rawTop = aboveTop;
    }
  }

  const top = Math.round(clamp(rawTop, margin, viewport.height - popup.height - margin));
  return { left, top, placement };
}
