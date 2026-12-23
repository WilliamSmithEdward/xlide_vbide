/*
 * A strip that scrolls sideways, with an edge at each end that has more past it.
 *
 * Built for the command strip and then wanted by the tab strip, which is the moment to share it
 * rather than write it twice: two strips that scroll almost the same way is how one of them ends
 * up with the wheel behaviour and the other without.
 *
 * The edges are deliberately not buttons in appearance. They run nothing - they reveal what is
 * already there - and something that looks like the commands beside it is something a person
 * presses expecting a command.
 */

import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";

/** How far one press travels: enough to feel like progress, short enough that nothing sails past. */
const STEP = 4 * 28;

/** While held, it keeps going. Crossing a strip a press at a time is a tax on using its far end. */
const REPEAT_MILLISECONDS = 140;

export interface EdgeScroll {
  /** Re-reads the strip's width and shows or hides each edge. Safe to call at any time. */
  update(): void;
  dispose(): void;
}

/**
 * Gives a scrolling strip its two edges. The buttons are inserted before and after the strip in
 * its own parent, so the parent decides where they sit; everything else is wired here.
 */
export function installEdgeScroll(strip: HTMLElement, className = "toolbar-edge"): EdgeScroll {
  const parent = strip.parentElement;
  if (!parent) {
    throw new Error("a strip must be in the document before its edges can be placed");
  }

  const back = edgeButton("chevron-left", uiT("ui.vbide.toolbar.scrollLeft"), "start", className);
  const forward = edgeButton(
    "chevron-right",
    uiT("ui.vbide.toolbar.scrollRight"),
    "end",
    className,
  );
  const stopLanguage = onDidChangeUiLanguage(() => {
    const left = uiT("ui.vbide.toolbar.scrollLeft");
    const right = uiT("ui.vbide.toolbar.scrollRight");
    back.title = left;
    back.setAttribute("aria-label", left);
    forward.title = right;
    forward.setAttribute("aria-label", right);
  });
  parent.insertBefore(back, strip);
  parent.insertBefore(forward, strip.nextSibling);

  /** Whether the strip was showing its far end at the last update; see the content watch below. */
  let atEnd = false;

  const update = (): void => {
    const furthest = strip.scrollWidth - strip.clientWidth;
    // Slack at both ends, because none of these numbers are whole. At fractional zoom the
    // scroll position is fractional while scrollWidth comes back ROUNDED, so a strip sitting at
    // its true end reads as a pixel or so short of it - and the forward edge stands there
    // pointing at nothing (the owner, 2026-08-15: "right arrow doesn't go away when fully
    // scrolled"). Rounding the position up a device pixel before comparing settles it, and
    // costs the last pixel of a strip that genuinely has more: it would show an edge for a
    // sliver nobody can read anyway.
    back.hidden = strip.scrollLeft <= 1;
    forward.hidden = Math.ceil(strip.scrollLeft) + 1 >= furthest;
    atEnd = furthest > 0 && forward.hidden;
  };

  const slide = (direction: -1 | 1): void => {
    strip.scrollBy({ left: direction * STEP, behavior: "smooth" });
  };

  const held = new Set<() => void>();

  for (const [button, direction] of [
    [back, -1],
    [forward, 1],
  ] as const) {
    let repeated = false;
    button.addEventListener("click", () => {
      if (repeated) {
        repeated = false;
        return;
      }
      slide(direction);
    });
    button.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) return;
      repeated = false;
      let active = true;
      const stop = (): void => {
        if (!active) return;
        active = false;
        window.clearInterval(timer);
        window.removeEventListener("pointerup", stop);
        window.removeEventListener("pointercancel", stop);
        window.removeEventListener("blur", stop);
        held.delete(stop);
      };
      const timer = window.setInterval(() => {
        if (button.hidden) {
          stop();
          return;
        }
        repeated = true;
        slide(direction);
      }, REPEAT_MILLISECONDS);
      window.addEventListener("pointerup", stop);
      window.addEventListener("pointercancel", stop);
      window.addEventListener("blur", stop);
      held.add(stop);
    });
  }

  // A vertical wheel over a horizontal strip should move it: that is the wheel most mice have,
  // and the strip is the only thing under the pointer.
  const onWheel = (event: WheelEvent): void => {
    if (event.deltaX !== 0 || event.deltaY === 0) return;
    if (strip.scrollWidth <= strip.clientWidth) return;
    event.preventDefault();
    strip.scrollLeft += event.deltaY;
  };

  strip.addEventListener("wheel", onWheel, { passive: false });
  strip.addEventListener("scroll", update, { passive: true });

  // A pane is resized by dragging a splitter, not only by resizing the window, so the element
  // itself is what has to be watched.
  //
  // A FRAME LATER, not inside the observer's own delivery: update() shows or hides an edge
  // beside the strip, which resizes the strip being observed, and resizing it from inside the
  // callback is what the browser reports as "ResizeObserver loop completed with undelivered
  // notifications" - the page logged it as uncaught (2026-09-10). One frame is invisible, and
  // the scroll listener and the direct calls still update at once.
  let pendingFrame = 0;
  let pendingPinEnd = false;
  const scheduleUpdate = (pinEnd = false): void => {
    if (pinEnd) {
      pendingPinEnd = true;
    }
    if (pendingFrame === 0) {
      pendingFrame = requestAnimationFrame(() => {
        pendingFrame = 0;
        if (pendingPinEnd) {
          pendingPinEnd = false;
          if (atEnd) {
            strip.scrollLeft = strip.scrollWidth;
          }
        }
        update();
      });
    }
  };
  const observer = new ResizeObserver(() => scheduleUpdate());
  observer.observe(strip);

  // WHAT IS IN THE STRIP CHANGES TOO, and the strip's own box does not: a count appearing on a
  // tab widens the tab, not the strip, so neither the size watch nor a scroll event fires. A
  // strip scrolled to its end then had its last tab grow past the edge, the new count cut off
  // with no edge to say more was there (the owner, 2026-10-16: the Bookmarks tab's first count).
  // A strip that was at its end stays at its end; any other just has its edges re-read.
  const contents = new MutationObserver(() => scheduleUpdate(true));
  contents.observe(strip, { childList: true, subtree: true, characterData: true });

  update();

  return {
    update,
    dispose(): void {
      observer.disconnect();
      contents.disconnect();
      if (pendingFrame !== 0) {
        cancelAnimationFrame(pendingFrame);
        pendingFrame = 0;
      }
      strip.removeEventListener("wheel", onWheel);
      strip.removeEventListener("scroll", update);
      for (const stop of [...held]) stop();
      stopLanguage();
      back.remove();
      forward.remove();
    },
  };
}

function edgeButton(
  icon: string,
  label: string,
  edge: "start" | "end",
  className: string,
): HTMLButtonElement {
  const button = document.createElement("button");
  button.type = "button";
  button.className = `${className} ${className}-${edge}`;
  button.title = label;
  button.setAttribute("aria-label", label);
  // Nothing here is reachable only this way: every tab and command is also on a menu or a key,
  // and a keyboard user tabs through the strip rather than paging it.
  button.tabIndex = -1;
  button.hidden = true;
  button.innerHTML = `<span class="codicon codicon-${icon}" aria-hidden="true"></span>`;
  return button;
}
