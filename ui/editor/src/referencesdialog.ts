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

/** What the dialog needs of the world: where to go when a row is picked. */
export interface ReferencesHandlers {
  navigate(module: string, line: number, column: number, project: string | null): void;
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
  const headingText = count === 0
    ? uiT("ui.vbide.references.noneTo", { symbol })
    : count === 1
      ? uiT("ui.vbide.references.oneTo", { symbol })
      : uiT("ui.vbide.references.manyTo", { count, symbol });

  const { card: dialog, dismiss } = openModal({
    backdropId: "references-backdrop",
    cardId: "references-card",
    label: headingText,
    closed: () => {
      open = null;
    },
  });
  open = { dismiss };

  const header = document.createElement("div");
  header.id = "references-head";
  header.className = "modal-head";

  const title = document.createElement("h2");
  title.id = "references-title";
  title.textContent = headingText;

  const copyAll = document.createElement("button");
  copyAll.type = "button";
  copyAll.id = "references-copy-all";
  copyAll.className = "references-copy-btn";
  copyAll.textContent = uiT("ui.vbide.references.copyAll");
  copyAll.title = uiT("ui.vbide.references.copyAll");
  copyAll.hidden = count === 0;

  const close = document.createElement("button");
  close.type = "button";
  close.id = "references-close";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.settings.closeEsc"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", () => closeReferencesDialog());

  header.append(title, copyAll, close);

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
    visibleLocations = needle.length === 0
      ? locations
      : locations.filter((loc) =>
        loc.module.toLowerCase().includes(needle)
        || (loc.preview ?? "").toLowerCase().includes(needle));

    if (visibleLocations.length === 0) {
      copyAll.disabled = true;
      const empty = document.createElement("p");
      empty.className = "references-empty";
      empty.textContent = count === 0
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
    const byGroup = new Map<string, { module: string; project: string | null; items: HostLocation[] }>();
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
        const copyPrefix = multiProject && location.project ? `${location.module} [${location.project}]` : location.module;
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
            location.project ?? null);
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
    void navigator.clipboard?.writeText(text).then(() => {
      copyAll.textContent = uiT("ui.vbide.references.copied");
      clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        if (copyAll.isConnected) {
          copyAll.textContent = uiT("ui.vbide.references.copyAll");
        }
      }, 1200);
    }).catch(() => {});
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
    if (event.key !== "ArrowDown" && event.key !== "ArrowUp" && event.key !== "Home" && event.key !== "End") {
      return;
    }
    const rows = [...body.querySelectorAll<HTMLElement>(".references-row")];
    const idx = rows.indexOf(row);
    if (idx < 0 || rows.length === 0) {
      return;
    }
    event.preventDefault();
    const next = event.key === "Home"
      ? rows[0]
      : event.key === "End"
        ? rows[rows.length - 1]
        : event.key === "ArrowDown"
          ? rows[Math.min(rows.length - 1, idx + 1)]
          : rows[Math.max(0, idx - 1)];
    next?.focus();
  });

  renderBody();
  dialog.append(header, filterInput, body);

  // Focus the first row so the keyboard can walk the list immediately, and Escape has somewhere
  // to be heard from.
  (body.querySelector<HTMLElement>(".references-row") ?? close).focus();
}

export function closeReferencesDialog(): void {
  open?.dismiss();
}
