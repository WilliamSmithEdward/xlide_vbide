import { installSplitterDrag } from "../livedrag.js";
import { readUiPreference, watchUiPreference, writeUiPreference } from "../preferences.js";
import { LIST_FLOOR, LIST_KEEP, LIST_STEP, NEW_BRANCH } from "./model.js";

/**
 * Wires the branch select control.
 *
 * Picking a branch IS the checkout. The select is redrawn from the status that comes back,
 * so a refused checkout (a dirty project) leaves it showing the branch that is still current.
 * The last entry is not a branch: the select goes back to the one that is, and a card asks
 * for the new one's name.
 *
 * NOT ON EVERY ARROW KEY. A closed select fires change for each arrow press and each typed
 * letter, and each would have been a checkout and an import (a review, 2026-09-09). So a
 * change the keyboard walked to waits until Enter, or the select losing focus, says the walk
 * is over, and Escape puts the select back; a pick with the mouse, or from the opened list,
 * acts at once.
 */
export function installBranchSelect(
  branch: HTMLSelectElement,
  opts: {
    getCurrentBranch: () => string;
    onNewBranch: () => void;
    onCheckout: (ref: string) => void;
  },
): void {
  let walking = false;
  let pending = false;

  const act = (): void => {
    pending = false;
    const ref = branch.value;
    if (ref === NEW_BRANCH) {
      branch.value = opts.getCurrentBranch();
      opts.onNewBranch();
      return;
    }

    if (ref && ref !== opts.getCurrentBranch()) {
      opts.onCheckout(ref);
    }
  };

  branch.addEventListener("mousedown", () => {
    walking = false;
  });
  branch.addEventListener("keydown", (event) => {
    if (
      event.key === "Enter" ||
      event.key === " " ||
      (event.altKey && (event.key === "ArrowDown" || event.key === "ArrowUp"))
    ) {
      // Enter settles a walk; Space and Alt+Arrow open the list, whose pick is deliberate.
      walking = false;
      if (event.key === "Enter" && pending) {
        event.preventDefault();
        act();
      }
    } else if (event.key === "Escape") {
      walking = false;
      if (pending) {
        pending = false;
        branch.value = opts.getCurrentBranch();
      }
    } else if (
      event.key.startsWith("Arrow") ||
      event.key === "Home" ||
      event.key === "End" ||
      event.key === "PageUp" ||
      event.key === "PageDown" ||
      (event.key.length === 1 && !event.ctrlKey && !event.metaKey)
    ) {
      walking = true;
    }
  });
  branch.addEventListener("change", () => {
    if (walking) {
      pending = true;
      return;
    }

    act();
  });
  branch.addEventListener("blur", () => {
    walking = false;
    if (pending) {
      act();
    }
  });
}

/**
 * The divider between the rows and the comparison: a drag, or the arrow keys, to say how much
 * of the pane the rows and the history are worth.
 *
 * A THIRD until it is dragged, whatever the pane's width: the pane docks anywhere, and a pixel
 * default that suits the bottom dock is most of a left one. Once dragged it is a width in
 * pixels, kept across reloads the way the dock splitters' sizes are, between a floor a row can
 * still be read at and a ceiling that leaves the message box and the comparison their room.
 */
export class ScmListSplitter {
  /** The rows' width once the divider has been dragged; null is the stylesheet's third. */
  private listWidth: number | null = null;
  private warnedAboutStorage = false;

  constructor(
    private readonly body: HTMLElement,
    private readonly list: HTMLElement,
    private readonly splitter: HTMLElement,
  ) {}

  install(): void {
    this.splitter.setAttribute("aria-valuemin", String(LIST_FLOOR));
    this.loadListWidth();
    watchUiPreference("sourceControl", (raw) => {
      writeUiPreference("sourceControl", raw);
      this.loadListWidth();
    });

    // The width the drag is asking for, accumulated from the press rather than read back off the
    // list on each move: a list pinned at its ceiling would otherwise start shrinking the moment
    // the pointer turned back, however far past the ceiling it had gone. Listeners run in the
    // order they were added, so this one, added before the drag's own, sees the press first.
    let wanted = 0;
    this.splitter.addEventListener("pointerdown", () => {
      wanted = this.list.getBoundingClientRect().width;
    });
    installSplitterDrag(this.splitter, {
      positionOf: (event) => event.clientX,
      onStart: () => {
        this.splitter.classList.add("dragging");
      },
      apply: (delta) => {
        wanted += delta;
        this.placeList(wanted);
      },
      settle: () => {
        this.splitter.classList.remove("dragging");
      },
      persist: () => this.rememberListWidth(),
    });

    this.splitter.addEventListener("keydown", (event) => {
      const step =
        event.key === "ArrowLeft" ? -LIST_STEP : event.key === "ArrowRight" ? LIST_STEP : 0;
      if (step === 0) {
        return;
      }

      event.preventDefault();
      this.placeList(this.list.getBoundingClientRect().width + step);
      this.rememberListWidth();
    });
  }

  resize(width: number): void {
    this.placeList(width);
    this.rememberListWidth();
  }

  /** The most the rows may take: what leaves the other half its room, and never under the floor. */
  private listCeiling(): number {
    return Math.max(LIST_FLOOR, this.body.clientWidth - LIST_KEEP);
  }

  private placeList(width: number): void {
    // Rounded AFTER the clamp: the ceiling is measured, and a pinned width would otherwise be
    // read out by a screen reader as 596.8000000000001 - the Changes pane's rail found this.
    this.listWidth = Math.round(Math.min(Math.max(LIST_FLOOR, width), this.listCeiling()));
    this.body.style.setProperty("--scm-list-width", `${this.listWidth}px`);
    this.splitter.setAttribute("aria-valuenow", String(this.listWidth));
    this.splitter.setAttribute("aria-valuemax", String(this.listCeiling()));
  }

  private loadListWidth(): void {
    try {
      const raw = readUiPreference("sourceControl");
      const stored = raw ? (JSON.parse(raw) as { listWidth?: unknown }).listWidth : undefined;
      if (typeof stored !== "number" || !Number.isFinite(stored)) {
        return;
      }

      // Not clamped against the ceiling: the pane may be hidden while the page loads, and a body
      // 0px wide would pin the width to the floor. The stylesheet caps the list on a pane
      // narrower than the width was left in, and the next drag clamps against the width that
      // then exists.
      this.listWidth = Math.max(LIST_FLOOR, Math.round(stored));
      this.body.style.setProperty("--scm-list-width", `${this.listWidth}px`);
      this.splitter.setAttribute("aria-valuenow", String(this.listWidth));
    } catch {
      // Storage off, or holding something that is not ours: the stylesheet's third, as on a
      // first run.
    }
  }

  private rememberListWidth(): void {
    if (this.listWidth === null) {
      return;
    }

    try {
      writeUiPreference("sourceControl", JSON.stringify({ listWidth: this.listWidth }));
    } catch (error) {
      // Storage can be full or off. The width will not survive the reload, which is survivable -
      // but silently, "the divider keeps resetting" is a mystery with nothing behind it. Said
      // once: this runs on every drag, and a broken store would otherwise fill the console.
      if (!this.warnedAboutStorage) {
        this.warnedAboutStorage = true;
        console.warn(
          "[xlide] the Source Control pane's divider could not be saved; it will not survive a reload",
          error,
        );
      }
    }
  }
}
