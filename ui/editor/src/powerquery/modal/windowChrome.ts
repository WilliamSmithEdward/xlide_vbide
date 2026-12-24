import type * as monaco from "monaco-editor/editor/editor.api.js";
import { installSplitterDrag } from "../../livedrag.js";
import type { PqPreviewPane } from "../pqpreview.js";

function isElementVisiblyShown(el: Element | null): boolean {
  if (!(el instanceof HTMLElement)) return false;
  const style = getComputedStyle(el);
  if (style.display === "none" || style.visibility === "hidden" || style.opacity === "0") {
    return false;
  }
  const rect = el.getBoundingClientRect();
  return rect.width > 0 && rect.height > 0;
}

export function hasOpenMonacoPopup(
  container: HTMLElement | null,
  editor: monaco.editor.IStandaloneCodeEditor | null,
): boolean {
  if (editor && editor.hasTextFocus()) {
    const sel = editor.getSelection();
    if (sel && !sel.isEmpty()) return true;
  }
  if (!container) return false;
  // Monaco widgets can mount inside container, in document.body (fixedOverflowWidgets: true, where
  // offsetParent is always null for position:fixed), or inside .shadow-root-host (context menu).
  const selectors = [
    ".suggest-widget.visible",
    ".parameter-hints-widget.visible",
    ".monaco-hover.visible",
    ".find-widget.visible",
    ".rename-box.visible",
    ".action-widget.visible",
    ".context-view .action-widget",
    ".context-view .monaco-menu-container",
  ];
  for (const sel of selectors) {
    const el =
      container.querySelector(sel) ??
      (editor?.hasWidgetFocus()
        ? document.querySelector(`.overflowingContentWidgets ${sel}`)
        : null);
    if (isElementVisiblyShown(el)) {
      return true;
    }
  }
  for (const hostEl of document.querySelectorAll(".shadow-root-host")) {
    const menu = hostEl.shadowRoot?.querySelector(".monaco-menu-container");
    if (isElementVisiblyShown(menu ?? null)) {
      return true;
    }
  }
  return false;
}

export function installPreviewSplitter(opts: {
  readonly previewSplitter: HTMLElement;
  readonly main: HTMLElement;
  readonly getPreviewPane: () => PqPreviewPane | null;
  readonly layoutEditor: () => void;
}): () => void {
  const { previewSplitter, main, getPreviewPane, layoutEditor } = opts;
  previewSplitter.addEventListener("dblclick", () => {
    const pane = getPreviewPane();
    if (!pane) return;
    pane.root.style.removeProperty("--pq-preview-flex");
    pane.root.style.removeProperty("--pq-preview-max-height");
    layoutEditor();
  });
  previewSplitter.addEventListener("keydown", (ev) => {
    const pane = getPreviewPane();
    if (!pane || pane.isCollapsed()) return;
    if (ev.key === "ArrowUp" || ev.key === "ArrowDown") {
      ev.preventDefault();
      const step = ev.shiftKey ? 48 : 16;
      const curH = pane.root.getBoundingClientRect().height;
      const maxH = Math.max(180, Math.round(main.getBoundingClientRect().height * 0.75));
      const nextH = Math.max(
        110,
        Math.min(maxH, Math.round(curH + (ev.key === "ArrowUp" ? step : -step))),
      );
      pane.root.style.setProperty("--pq-preview-flex", `0 0 ${nextH}px`);
      pane.root.style.setProperty("--pq-preview-max-height", "none");
      layoutEditor();
    } else if (ev.key === "Home") {
      ev.preventDefault();
      pane.root.style.removeProperty("--pq-preview-flex");
      pane.root.style.removeProperty("--pq-preview-max-height");
      layoutEditor();
    }
  });

  let dragHeight = 0;
  let dragMaxH = 180;
  return installSplitterDrag(previewSplitter, {
    positionOf: (ev) => ev.clientY,
    canStart: () => {
      const pane = getPreviewPane();
      return Boolean(pane && !pane.isCollapsed());
    },
    onStart: () => {
      dragHeight = getPreviewPane()?.root.getBoundingClientRect().height ?? 0;
      dragMaxH = Math.max(180, Math.round(main.getBoundingClientRect().height * 0.75));
    },
    apply: (delta) => {
      const pane = getPreviewPane();
      if (!pane) return;
      dragHeight -= delta;
      const nextH = Math.max(110, Math.min(dragMaxH, Math.round(dragHeight)));
      pane.root.style.setProperty("--pq-preview-flex", `0 0 ${nextH}px`);
      pane.root.style.setProperty("--pq-preview-max-height", "none");
    },
    settle: () => layoutEditor(),
  });
}

export function installModalResizeHandles(opts: {
  readonly card: HTMLElement;
  readonly head: HTMLElement;
  readonly isMaximized: () => boolean;
  readonly isOpen: () => boolean;
  readonly onSavedSize: (size: { width: number; height: number }) => void;
  readonly onSyncLayout: () => void;
  readonly layoutEditor: () => void;
}): { readonly dispose: () => void } {
  const { card, head, isMaximized, isOpen, onSavedSize, onSyncLayout, layoutEditor } = opts;
  let abortWindowResize: (() => void) | null = null;
  let modalResizeObserver: ResizeObserver | null = null;

  const resizeDirs = ["n", "s", "e", "w", "ne", "nw", "se", "sw"] as const;
  for (const dir of resizeDirs) {
    const handle = document.createElement("div");
    handle.className = `pq-resize-handle pq-resize-${dir}`;
    handle.setAttribute("aria-hidden", "true");
    handle.addEventListener("pointerdown", (downEvent) => {
      if (downEvent.button !== 0 || isMaximized()) return;
      downEvent.preventDefault();
      downEvent.stopPropagation();
      const startX = downEvent.clientX;
      const startY = downEvent.clientY;
      const rect = card.getBoundingClientRect();
      const startW = rect.width;
      const startH = rect.height;
      const hasE = dir.includes("e");
      const hasW = dir.includes("w");
      const hasS = dir.includes("s");
      const hasN = dir.includes("n");
      let rafId = 0;

      try {
        handle.setPointerCapture(downEvent.pointerId);
      } catch {
        // Synthetic pointer events in tests may not have an active pointerId.
      }

      const onMove = (moveEvent: PointerEvent): void => {
        const dx = moveEvent.clientX - startX;
        const dy = moveEvent.clientY - startY;
        const maxW = Math.max(640, window.innerWidth - 16);
        const maxH = Math.max(420, window.innerHeight - 16);
        // Modal is flex-centered in backdrop, so doubling delta keeps the dragged edge under the cursor.
        let nextW = startW;
        let nextH = startH;
        if (hasE) nextW = startW + dx * 2;
        else if (hasW) nextW = startW - dx * 2;
        if (hasS) nextH = startH + dy * 2;
        else if (hasN) nextH = startH - dy * 2;

        nextW = Math.round(Math.max(640, Math.min(maxW, nextW)));
        nextH = Math.round(Math.max(420, Math.min(maxH, nextH)));
        card.style.width = `${nextW}px`;
        card.style.height = `${nextH}px`;
        onSavedSize({ width: nextW, height: nextH });

        if (!rafId) {
          rafId = requestAnimationFrame(() => {
            rafId = 0;
            if (!isOpen()) return;
            head.classList.toggle(
              "pq-head-stacked",
              card.clientWidth > 0 && card.clientWidth < 1040,
            );
            onSyncLayout();
          });
        }
      };

      const cleanup = (): void => {
        if (rafId) {
          cancelAnimationFrame(rafId);
          rafId = 0;
        }
        handle.removeEventListener("pointermove", onMove);
        handle.removeEventListener("pointerup", onUp);
        handle.removeEventListener("pointercancel", onUp);
        handle.removeEventListener("lostpointercapture", onUp);
        try {
          if (handle.hasPointerCapture(downEvent.pointerId)) {
            handle.releasePointerCapture(downEvent.pointerId);
          }
        } catch {
          // ignore
        }
        if (abortWindowResize === cleanup) {
          abortWindowResize = null;
        }
      };

      const onUp = (): void => {
        cleanup();
        layoutEditor();
      };

      abortWindowResize?.();
      abortWindowResize = cleanup;
      handle.addEventListener("pointermove", onMove);
      handle.addEventListener("pointerup", onUp);
      handle.addEventListener("pointercancel", onUp);
      handle.addEventListener("lostpointercapture", onUp);
    });
    card.appendChild(handle);
  }

  if (typeof ResizeObserver !== "undefined") {
    modalResizeObserver = new ResizeObserver(() => {
      if (!isOpen()) return;
      head.classList.toggle("pq-head-stacked", card.clientWidth > 0 && card.clientWidth < 1040);
      onSyncLayout();
    });
    modalResizeObserver.observe(card);
  }

  return {
    dispose: () => {
      abortWindowResize?.();
      abortWindowResize = null;
      modalResizeObserver?.disconnect();
      modalResizeObserver = null;
    },
  };
}
