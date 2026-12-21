// The quiet a live splitter drag keeps, shared by every splitter on the page.
//
// Each splitter used to call layoutChanged - a forced synchronous Monaco layout of every open
// editor - once per pointermove, on top of automaticLayout's ResizeObserver already tracking
// the same resize. That is the exact doubling the window-resize path diagnosed and fixed on
// 2026-08-05 ("running it per event doubled every layout of a drag, which read as latency and
// churn"), and the fix was applied only there: no splitter drag got it, so the most common
// layout gesture on the page still paid N editors x several pointermoves per frame (the
// audit's C10, 2026-08-12).
//
// So a drag does what the window resize does: the observer tracks the live geometry, the
// live-resize class keeps the minimap from flickering a frame behind, and ONE settling layout
// runs at the end for the final frame the observer may have missed. Keyboard steps are
// discrete and keep their immediate layout - one step, one layout is right there.

/** A live drag began: fade the minimap's churn out, exactly as the window resize does. */
function beginLiveDrag(): void {
    document.body.classList.add("live-resize");
}

/** The drag ended, however it ended: quiet off, and the one settling layout. */
function endLiveDrag(settle: () => void): void {
    document.body.classList.remove("live-resize");
    settle();
}

export interface SplitterDrag {
    positionOf: (event: PointerEvent) => number;
    canStart?: (event: PointerEvent) => boolean;
    onStart?: (event: PointerEvent) => void;
    apply: (delta: number, event: PointerEvent) => void;
    settle: () => void;
    persist?: () => void;
}

/**
 * A splitter's whole pointer lifecycle: capture on the press, apply the delta on each move,
 * and let go on release OR cancel - releasing the capture and taking all listeners off
 * again. Returns an abort handle so owning panes/dialogs can cancel an active drag on dispose.
 */
export function installSplitterDrag(splitter: HTMLElement, drag: SplitterDrag): () => void {
    let activeFinish: (() => void) | null = null;
    splitter.addEventListener("pointerdown", (event) => {
        if (event.button !== 0 || (drag.canStart && !drag.canStart(event))) {
            return;
        }

        event.preventDefault();
        activeFinish?.();
        drag.onStart?.(event);

        // Capture keeps the drag alive when the pointer outruns a few pixels of divider, but it
        // is a nicety: it throws for a pointer that is not down - a synthetic press from the dev
        // surface, or one the browser has already let go of - and taking the listeners with it
        // would turn a lost capture into a dead splitter. The Changes pane's rail found this
        // first; the release below throws for the same pointers.
        try {
            splitter.setPointerCapture(event.pointerId);
        } catch {
            /* the drag still tracks through the listeners below */
        }
        beginLiveDrag();
        const pointerId = event.pointerId;
        let last = drag.positionOf(event);
        let finished = false;

        const move = (moved: PointerEvent): void => {
            if (moved.pointerId !== pointerId) {
                return;
            }
            if ((moved.buttons & 1) === 0) {
                finish();
                return;
            }
            const position = drag.positionOf(moved);
            drag.apply(position - last, moved);
            last = position;
        };

        const finish = (): void => {
            if (finished) {
                return;
            }
            finished = true;
            if (activeFinish === finish) {
                activeFinish = null;
            }
            try {
                splitter.releasePointerCapture(pointerId);
            } catch {
                /* never captured; nothing to let go of */
            }
            window.removeEventListener("pointermove", move);
            window.removeEventListener("pointerup", onPointerEnd);
            window.removeEventListener("pointercancel", onPointerEnd);
            window.removeEventListener("blur", finish);
            splitter.removeEventListener("lostpointercapture", finish);
            endLiveDrag(drag.settle);
            drag.persist?.();
        };

        const onPointerEnd = (ended: PointerEvent): void => {
            if (ended.pointerId !== pointerId) {
                return;
            }
            finish();
        };

        activeFinish = finish;
        window.addEventListener("pointermove", move);
        window.addEventListener("pointerup", onPointerEnd);
        window.addEventListener("pointercancel", onPointerEnd);
        window.addEventListener("blur", finish);
        splitter.addEventListener("lostpointercapture", finish);
    });
    return () => {
        activeFinish?.();
    };
}
