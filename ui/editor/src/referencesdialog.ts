/*
 * Where a symbol is used, as a list xlide draws itself.
 *
 * The editor has a references window of its own, and it cannot be used here: it renders each
 * result by resolving its address to an editor MODEL, and this surface only holds models for
 * modules with a tab open. So the one reference a developer most needs to be shown - the use in
 * a module they have never opened, the one that breaks when they change something - is the one
 * that window structurally cannot draw.
 *
 * This renders text instead. The host sends the line with each location, so a module with no tab
 * is listed exactly like one with a tab, and clicking either takes you there.
 */

import type { HostLocation } from "./bridge.js";
import { uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { openModal } from "./modal.js";
import { readUiPreference, watchUiPreference, writeUiPreference } from "./preferences.js";

/** What the dialog needs of the world: where to go when a row is picked. */
export interface ReferencesHandlers {
  navigate(module: string, line: number, column: number, project: string | null): void;
}

export interface ReferencesDialogLayout {
  width?: number;
  height?: number;
  scale?: number;
}

export const REFERENCES_MIN_SCALE = 0.8;
export const REFERENCES_MAX_SCALE = 2.0;
export const REFERENCES_SCALE_STEP = 0.1;
export const REFERENCES_MIN_WIDTH = 360;
export const REFERENCES_MIN_HEIGHT = 220;

// Ensure restoreUiPreferences hydrates the native per-user referencesDialog state on load.
watchUiPreference("referencesDialog", () => {
  // Consumed lazily via readUiPreference whenever the References dialog opens.
});

/** Clamps a References dialog text scale factor to `[0.8, 2.0]` rounded to 0.1 increments. */
export function clampReferencesScale(raw: number): number {
  if (!Number.isFinite(raw)) {
    return 1;
  }
  const rounded = Math.round(raw * 10) / 10;
  return Math.max(REFERENCES_MIN_SCALE, Math.min(REFERENCES_MAX_SCALE, rounded));
}

/** Clamps a References dialog width/height cleanly inside the current viewport. */
export function clampReferencesSize(
  width: number,
  height: number,
  viewportWidth: number,
  viewportHeight: number,
): { width: number; height: number } {
  const maxW = Math.max(200, viewportWidth - 24);
  const maxH = Math.max(180, viewportHeight - 24);
  const minW = Math.min(REFERENCES_MIN_WIDTH, maxW);
  const minH = Math.min(REFERENCES_MIN_HEIGHT, maxH);
  return {
    width: Math.round(Math.max(minW, Math.min(width, maxW))),
    height: Math.round(Math.max(minH, Math.min(height, maxH))),
  };
}

function loadReferencesLayout(): ReferencesDialogLayout {
  try {
    const raw = readUiPreference("referencesDialog");
    if (!raw) {
      return {};
    }
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    const layout: ReferencesDialogLayout = {};
    if (typeof parsed.width === "number" && Number.isFinite(parsed.width) && parsed.width > 0) {
      layout.width = parsed.width;
    }
    if (typeof parsed.height === "number" && Number.isFinite(parsed.height) && parsed.height > 0) {
      layout.height = parsed.height;
    }
    if (typeof parsed.scale === "number" && Number.isFinite(parsed.scale)) {
      layout.scale = clampReferencesScale(parsed.scale);
    }
    return layout;
  } catch {
    return {};
  }
}

function saveReferencesLayout(layout: ReferencesDialogLayout): void {
  const payload: ReferencesDialogLayout = {};
  if (layout.width !== undefined && layout.height !== undefined) {
    payload.width = layout.width;
    payload.height = layout.height;
  }
  if (layout.scale !== undefined && Math.abs(layout.scale - 1) >= 0.001) {
    payload.scale = layout.scale;
  }
  writeUiPreference("referencesDialog", JSON.stringify(payload));
}

let open: { dismiss: () => void } | null = null;

/**
 * Shows the references to one symbol, grouped by the module they are in.
 *
 * Replaces whatever is already showing rather than stacking: asking twice is asking again, and
 * two lists of results with no way to tell which is current is worse than one.
 */
export function openReferencesDialog(
  symbol: string,
  locations: readonly HostLocation[],
  handlers: ReferencesHandlers,
): void {
  closeReferencesDialog();

  const count = locations.length;
  const headingText =
    count === 0
      ? uiT("ui.vbide.references.noneTo", { symbol })
      : count === 1
        ? uiT("ui.vbide.references.oneTo", { symbol })
        : uiT("ui.vbide.references.manyTo", { count, symbol });

  let disposeLayoutListeners = (): void => {};

  const { card: dialog, dismiss } = openModal({
    backdropId: "references-backdrop",
    cardId: "references-card",
    label: headingText,
    closed: () => {
      disposeLayoutListeners();
      open = null;
    },
  });
  open = { dismiss };

  const layout = loadReferencesLayout();
  let scale = clampReferencesScale(layout.scale ?? 1);

  const applyScale = (next: number, persist: boolean): void => {
    scale = clampReferencesScale(next);
    dialog.style.setProperty("--references-scale", String(scale));
    zoomLabel.textContent = `${Math.round(scale * 100)}%`;
    zoomOutBtn.disabled = scale <= REFERENCES_MIN_SCALE + 0.001;
    zoomInBtn.disabled = scale >= REFERENCES_MAX_SCALE - 0.001;
    zoomLabel.disabled = Math.abs(scale - 1) < 0.001;
    if (persist) {
      layout.scale = scale;
      saveReferencesLayout(layout);
    }
  };

  const applySavedSize = (): void => {
    if (layout.width !== undefined && layout.height !== undefined) {
      const clamped = clampReferencesSize(
        layout.width,
        layout.height,
        window.innerWidth,
        window.innerHeight,
      );
      dialog.style.width = `${clamped.width}px`;
      dialog.style.height = `${clamped.height}px`;
      dialog.style.maxWidth = `${Math.max(REFERENCES_MIN_WIDTH, window.innerWidth - 24)}px`;
      dialog.style.maxHeight = `${Math.max(REFERENCES_MIN_HEIGHT, window.innerHeight - 24)}px`;
    } else {
      dialog.style.width = "";
      dialog.style.height = "";
      dialog.style.maxWidth = "";
      dialog.style.maxHeight = "";
    }
  };

  const header = document.createElement("div");
  header.id = "references-head";
  header.className = "modal-head";

  const title = document.createElement("h2");
  title.id = "references-title";
  title.textContent = headingText;

  const zoomControls = document.createElement("div");
  zoomControls.className = "references-zoom-controls";

  const zoomOutBtn = document.createElement("button");
  zoomOutBtn.type = "button";
  zoomOutBtn.id = "references-zoom-out";
  zoomOutBtn.className = "references-zoom-btn";
  zoomOutBtn.title = uiT("ui.vbide.references.zoomOut");
  zoomOutBtn.setAttribute("aria-label", uiT("ui.vbide.references.zoomOut"));
  zoomOutBtn.innerHTML = '<span class="codicon codicon-zoom-out" aria-hidden="true"></span>';
  zoomOutBtn.addEventListener("click", () => applyScale(scale - REFERENCES_SCALE_STEP, true));

  const zoomLabel = document.createElement("button");
  zoomLabel.type = "button";
  zoomLabel.id = "references-zoom-reset";
  zoomLabel.className = "references-zoom-pct";
  zoomLabel.title = uiT("ui.vbide.references.zoomReset");
  zoomLabel.setAttribute("aria-label", uiT("ui.vbide.references.zoomReset"));
  zoomLabel.addEventListener("click", () => applyScale(1, true));

  const zoomInBtn = document.createElement("button");
  zoomInBtn.type = "button";
  zoomInBtn.id = "references-zoom-in";
  zoomInBtn.className = "references-zoom-btn";
  zoomInBtn.title = uiT("ui.vbide.references.zoomIn");
  zoomInBtn.setAttribute("aria-label", uiT("ui.vbide.references.zoomIn"));
  zoomInBtn.innerHTML = '<span class="codicon codicon-zoom-in" aria-hidden="true"></span>';
  zoomInBtn.addEventListener("click", () => applyScale(scale + REFERENCES_SCALE_STEP, true));

  zoomControls.append(zoomOutBtn, zoomLabel, zoomInBtn);

  const copyAll = document.createElement("button");
  copyAll.type = "button";
  copyAll.id = "references-copy-all";
  copyAll.className = "references-copy-btn";
  copyAll.textContent = uiT("ui.vbide.references.copyAll");
  copyAll.hidden = count === 0;

  const close = document.createElement("button");
  close.type = "button";
  close.id = "references-close";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.settings.closeEsc"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", () => closeReferencesDialog());

  header.append(title, zoomControls, copyAll, close);

  const filterInput = document.createElement("input");
  filterInput.id = "references-filter";
  filterInput.type = "search";
  filterInput.className = "modal-text-input";
  filterInput.placeholder = uiT("ui.vbide.references.filterPlaceholder");
  filterInput.setAttribute("aria-label", uiT("ui.vbide.references.filterPlaceholder"));
  filterInput.dataset.escapeClear = "true";
  filterInput.hidden = count === 0;

  const body = document.createElement("div");
  body.id = "references-body";

  let visibleLocations: readonly HostLocation[] = locations;

  const renderBody = (): void => {
    const needle = filterInput.value.trim().toLowerCase();
    visibleLocations =
      needle.length === 0
        ? locations
        : locations.filter(
            (loc) =>
              loc.module.toLowerCase().includes(needle) ||
              (loc.preview ?? "").toLowerCase().includes(needle),
          );

    if (visibleLocations.length === 0) {
      copyAll.disabled = true;
      const empty = document.createElement("p");
      empty.className = "references-empty";
      empty.textContent =
        count === 0
          ? uiT("ui.vbide.references.emptyNone")
          : uiT("ui.vbide.references.emptyNoMatch", { query: filterInput.value.trim() });
      body.replaceChildren(empty);
      return;
    }
    copyAll.disabled = false;

    // Grouped by (project, module), in the order first seen, so cross-project modules with
    // identical names stay distinct rather than merging under one heading.
    const distinctProjects = new Set(
      locations.map((loc) => (loc.project ?? "").toLowerCase()).filter(Boolean),
    );
    const multiProject = distinctProjects.size > 1;
    const byGroup = new Map<
      string,
      { module: string; project: string | null; items: HostLocation[] }
    >();
    for (const location of visibleLocations) {
      const proj = location.project ?? null;
      const key = `${(proj ?? "").toLowerCase()}\0${location.module.toLowerCase()}`;
      const held = byGroup.get(key);
      if (held) {
        held.items.push(location);
      } else {
        byGroup.set(key, { module: location.module, project: proj, items: [location] });
      }
    }

    const fragment = document.createDocumentFragment();
    let groupIndex = 0;
    for (const { module, project, items: inModule } of byGroup.values()) {
      const group = document.createElement("div");
      group.className = "references-group";
      group.dataset.module = module;
      group.setAttribute("role", "group");

      const heading = document.createElement("div");
      const headingId = `references-group-head-${groupIndex++}`;
      heading.id = headingId;
      heading.className = "references-module";
      const label = multiProject && project ? `${module} (${project})` : module;
      heading.textContent = `${label}  (${inModule.length})`;
      group.setAttribute("aria-labelledby", headingId);
      group.appendChild(heading);

      for (const location of inModule) {
        const row = document.createElement("button");
        row.type = "button";
        row.className = "references-row";
        row.dataset.module = location.module;
        row.dataset.line = String(location.line);
        const copyPrefix =
          multiProject && location.project
            ? `${location.module} [${location.project}]`
            : location.module;
        row.dataset.copyText = `${copyPrefix} (${location.line}): ${(location.preview ?? "").trim()}`;

        const where = document.createElement("span");
        where.className = "references-line";
        where.textContent = String(location.line);

        const text = document.createElement("span");
        text.className = "references-preview";
        // Empty rather than absent when the host had no line to send: a row with a number and no
        // text still navigates, and dropping it would under-report the count in the title.
        text.textContent = location.preview ?? "";

        row.append(where, text);
        row.addEventListener("click", () => {
          closeReferencesDialog();
          handlers.navigate(
            location.module,
            location.line,
            location.column,
            location.project ?? null,
          );
        });

        group.appendChild(row);
      }

      fragment.appendChild(group);
    }

    body.replaceChildren(fragment);
  };

  let copyTimer: ReturnType<typeof setTimeout> | undefined;
  copyAll.addEventListener("click", () => {
    const distinctProjects = new Set(
      locations.map((loc) => (loc.project ?? "").toLowerCase()).filter(Boolean),
    );
    const multiProject = distinctProjects.size > 1;
    const text = visibleLocations
      .map((loc) => {
        const prefix = multiProject && loc.project ? `${loc.module} [${loc.project}]` : loc.module;
        return `${prefix} (${loc.line}): ${(loc.preview ?? "").trim()}`;
      })
      .join("\n");
    void navigator.clipboard
      ?.writeText(text)
      .then(() => {
        copyAll.textContent = uiT("ui.vbide.references.copied");
        clearTimeout(copyTimer);
        copyTimer = setTimeout(() => {
          if (copyAll.isConnected) {
            copyAll.textContent = uiT("ui.vbide.references.copyAll");
          }
        }, 1200);
      })
      .catch(() => {});
  });

  filterInput.addEventListener("input", renderBody);
  filterInput.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && filterInput.value.length > 0) {
      event.preventDefault();
      filterInput.value = "";
      renderBody();
    } else if (event.key === "ArrowDown" || event.key === "Enter") {
      const first = body.querySelector<HTMLElement>(".references-row");
      if (first) {
        event.preventDefault();
        first.focus();
      }
    }
  });

  body.addEventListener("keydown", (event) => {
    const row = (event.target as HTMLElement).closest<HTMLElement>(".references-row");
    if (!row) {
      return;
    }
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "c") {
      if (row.dataset.copyText) {
        event.preventDefault();
        void navigator.clipboard?.writeText(row.dataset.copyText).catch(() => {});
      }
      return;
    }
    if (
      event.key !== "ArrowDown" &&
      event.key !== "ArrowUp" &&
      event.key !== "Home" &&
      event.key !== "End"
    ) {
      return;
    }
    const rows = [...body.querySelectorAll<HTMLElement>(".references-row")];
    const idx = rows.indexOf(row);
    if (idx < 0 || rows.length === 0) {
      return;
    }
    event.preventDefault();
    const next =
      event.key === "Home"
        ? rows[0]
        : event.key === "End"
          ? rows[rows.length - 1]
          : event.key === "ArrowDown"
            ? rows[Math.min(rows.length - 1, idx + 1)]
            : rows[Math.max(0, idx - 1)];
    next?.focus();
  });

  const resizeHandle = document.createElement("div");
  resizeHandle.id = "references-resize-handle";
  resizeHandle.className = "references-resize-handle";
  resizeHandle.title = uiT("ui.vbide.references.resizeHandle");
  resizeHandle.setAttribute("aria-hidden", "true");

  resizeHandle.addEventListener("dblclick", () => {
    delete layout.width;
    delete layout.height;
    saveReferencesLayout(layout);
    applySavedSize();
  });

  let abortActiveResize: (() => void) | null = null;
  resizeHandle.addEventListener("pointerdown", (startEvent) => {
    if (startEvent.button !== 0) {
      return;
    }
    abortActiveResize?.();
    startEvent.preventDefault();
    startEvent.stopPropagation();
    const startRect = dialog.getBoundingClientRect();
    const startX = startEvent.clientX;
    const startY = startEvent.clientY;
    const isRtl = document.documentElement.dir === "rtl";
    const pointerId = startEvent.pointerId;
    try {
      resizeHandle.setPointerCapture(pointerId);
    } catch {
      // Fallback to window listeners below.
    }

    const onMove = (moveEvent: PointerEvent): void => {
      if (moveEvent.pointerId !== pointerId) {
        return;
      }
      // Card is centered in its flex backdrop, so 2x delta keeps the resize corner glued to the pointer.
      const dx = (moveEvent.clientX - startX) * (isRtl ? -2 : 2);
      const dy = (moveEvent.clientY - startY) * 2;
      const clamped = clampReferencesSize(
        startRect.width + dx,
        startRect.height + dy,
        window.innerWidth,
        window.innerHeight,
      );
      layout.width = clamped.width;
      layout.height = clamped.height;
      applySavedSize();
    };

    const cleanupResize = (): void => {
      try {
        resizeHandle.releasePointerCapture(pointerId);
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
      saveReferencesLayout(layout);
    };

    abortActiveResize = cleanupResize;
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onEnd);
    window.addEventListener("pointercancel", onEnd);
  });

  const onDialogKeyDown = (event: KeyboardEvent): void => {
    if (!event.ctrlKey || event.altKey) {
      return;
    }
    if (event.key === "=" || event.key === "+") {
      event.preventDefault();
      event.stopPropagation();
      applyScale(scale + REFERENCES_SCALE_STEP, true);
    } else if (event.key === "-" || event.key === "_") {
      event.preventDefault();
      event.stopPropagation();
      applyScale(scale - REFERENCES_SCALE_STEP, true);
    } else if (event.key === "0") {
      event.preventDefault();
      event.stopPropagation();
      applyScale(1, true);
    }
  };

  const onDialogWheel = (event: WheelEvent): void => {
    if (!event.ctrlKey) {
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    applyScale(scale + (event.deltaY < 0 ? REFERENCES_SCALE_STEP : -REFERENCES_SCALE_STEP), true);
  };

  const onWindowResize = (): void => {
    applySavedSize();
  };

  dialog.addEventListener("keydown", onDialogKeyDown);
  dialog.addEventListener("wheel", onDialogWheel, { passive: false });
  window.addEventListener("resize", onWindowResize);
  disposeLayoutListeners = () => {
    abortActiveResize?.();
    dialog.removeEventListener("keydown", onDialogKeyDown);
    dialog.removeEventListener("wheel", onDialogWheel);
    window.removeEventListener("resize", onWindowResize);
  };

  renderBody();
  dialog.append(header, filterInput, body, resizeHandle);
  applyScale(scale, false);
  applySavedSize();

  // Focus the first row so the keyboard can walk the list immediately, and Escape has somewhere
  // to be heard from.
  (body.querySelector<HTMLElement>(".references-row") ?? close).focus();
}

export function closeReferencesDialog(): void {
  open?.dismiss();
}
