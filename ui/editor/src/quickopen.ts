/*
 * Quick Open Module (Ctrl+P): keyboard-first switcher across every open project's modules,
 * classes, forms, and document modules.
 */

import { ComponentKind, type ExplorerProject } from "./explorer.js";
import { compareLocaleStrings, isImeComposing, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { openModal } from "./modal.js";
import { sf } from "./sf.js";

export interface QuickOpenPowerQueryEntry {
  project: string;
  name: string;
  group?: string;
  description?: string;
  loadTarget?: string;
  iconClass?: string;
  isOpen?: boolean;
  isActive?: boolean;
  openRank?: number;
}

export interface QuickOpenHandlers {
  projects(): ExplorerProject[];
  recent?(): Array<{ module: string; project?: string | null; active?: boolean }>;
  powerQueries?(): QuickOpenPowerQueryEntry[];
  open(module: string, project?: string): void;
  openDesigner(module: string, project?: string): void;
  openPowerQuery?(project: string, queryName: string, modal: boolean): void;
  closed?(): void;
}

interface QuickOpenEntry {
  project: string;
  name: string;
  kind: number;
  isPowerQuery?: boolean;
  iconClass?: string;
  sheetName?: string;
  folder?: string;
  loadTarget?: string;
  openRank: number;
  isOpen: boolean;
  isActive: boolean;
  haystack: string;
}

let activeClose: (() => void) | null = null;

export function isQuickOpenOpen(): boolean {
  return activeClose !== null;
}

function iconForKind(kind: number): string {
  switch (kind) {
    case ComponentKind.ClassModule:
      return "symbol-class";
    case ComponentKind.Form:
      return "browser";
    case ComponentKind.Document:
      return "file";
    case ComponentKind.ActiveXDesigner:
      return "extensions";
    default:
      return "file-code";
  }
}

export function openQuickOpenDialog(handlers: QuickOpenHandlers): void {
  if (activeClose) {
    activeClose();
    return;
  }

  const projects = handlers.projects();
  const multiProject = projects.length > 1;
  const recentList = handlers.recent?.() ?? [];
  const openRankByKey = new Map<string, { rank: number; active: boolean }>();
  recentList.forEach((item, idx) => {
    const rank = item.active === true ? idx + 1000 : idx;
    const key = `${(item.project ?? "").toLowerCase()}\0${item.module.toLowerCase()}`;
    if (!openRankByKey.has(key)) {
      openRankByKey.set(key, { rank, active: item.active === true });
    }
    const bare = `\0${item.module.toLowerCase()}`;
    if (!openRankByKey.has(bare)) {
      openRankByKey.set(bare, { rank, active: item.active === true });
    }
  });

  const entries: QuickOpenEntry[] = [];
  for (const project of projects) {
    for (const comp of project.components) {
      const sheetName = comp.caption?.trim() || undefined;
      const folder = comp.folder?.trim() || undefined;
      const scopedKey = `${project.name.toLowerCase()}\0${comp.name.toLowerCase()}`;
      const match =
        openRankByKey.get(scopedKey) ??
        (!multiProject ? openRankByKey.get(`\0${comp.name.toLowerCase()}`) : undefined);
      const haystack = [comp.name, sheetName ?? "", folder ?? "", project.name]
        .join(" ")
        .toLowerCase();
      entries.push({
        project: project.name,
        name: comp.name,
        kind: comp.kind,
        ...(sheetName ? { sheetName } : {}),
        ...(folder ? { folder } : {}),
        openRank: match ? match.rank : Number.MAX_SAFE_INTEGER,
        isOpen: match !== undefined,
        isActive: match?.active === true,
        haystack,
      });
    }
  }

  const pqItems = handlers.powerQueries?.() ?? [];
  for (const pq of pqItems) {
    const group = pq.group?.trim() || undefined;
    const loadTarget = pq.loadTarget?.trim() || undefined;
    const haystack = [
      pq.name,
      "pq",
      "power query",
      group ?? "",
      pq.description ?? "",
      loadTarget ?? "",
      pq.project,
    ]
      .join(" ")
      .toLowerCase();
    entries.push({
      project: pq.project,
      name: pq.name,
      kind: -1,
      isPowerQuery: true,
      ...(pq.iconClass ? { iconClass: pq.iconClass } : {}),
      ...(group ? { folder: group } : {}),
      ...(loadTarget ? { loadTarget } : {}),
      openRank: pq.openRank ?? Number.MAX_SAFE_INTEGER,
      isOpen: pq.isOpen === true,
      isActive: pq.isActive === true,
      haystack,
    });
  }
  const hasPq = pqItems.length > 0;

  const { card, dismiss } = openModal({
    backdropId: "quickopen-backdrop",
    cardId: "quickopen-card",
    label: uiT("ui.vbide.quickOpen.title"),
    closed: () => {
      activeClose = null;
      handlers.closed?.();
    },
  });
  activeClose = dismiss;

  const input = document.createElement("input");
  input.id = "quickopen-input";
  input.type = "search";
  input.className = "modal-text-input";
  input.placeholder = hasPq
    ? uiT("ui.vbide.quickOpen.placeholderWithPq")
    : uiT("ui.vbide.quickOpen.placeholder");
  input.setAttribute("role", "combobox");
  input.setAttribute("aria-controls", "quickopen-list");
  input.setAttribute("aria-expanded", "true");
  input.setAttribute("aria-autocomplete", "list");
  input.setAttribute("aria-label", uiT("ui.vbide.quickOpen.title"));
  input.dataset.escapeClear = "true";

  const list = document.createElement("div");
  list.id = "quickopen-list";
  list.setAttribute("role", "listbox");
  list.setAttribute(
    "aria-label",
    hasPq ? uiT("ui.vbide.quickopen.listAriaWithPq") : uiT("ui.vbide.quickopen.listAria"),
  );

  const hint = document.createElement("div");
  hint.id = "quickopen-hint";
  hint.textContent = hasPq ? uiT("ui.vbide.quickOpen.hintWithPq") : uiT("ui.vbide.quickOpen.hint");

  card.append(input, list, hint);

  let shown: QuickOpenEntry[] = [];
  let selectedIndex = 0;

  const activate = (entry: QuickOpenEntry, alternate: boolean): void => {
    dismiss();
    if (entry.isPowerQuery) {
      handlers.openPowerQuery?.(entry.project, entry.name, alternate);
    } else if (alternate && entry.kind === ComponentKind.Form) {
      handlers.openDesigner(entry.name, entry.project);
    } else {
      handlers.open(entry.name, entry.project);
    }
  };

  let renderedRows: HTMLButtonElement[] = [];
  let lastPointerX = -1;
  let lastPointerY = -1;

  const updateSelection = (nextIndex: number, scroll = true): void => {
    if (renderedRows.length === 0) {
      selectedIndex = -1;
      input.removeAttribute("aria-activedescendant");
      return;
    }
    const clamped = Math.max(0, Math.min(renderedRows.length - 1, nextIndex));
    if (clamped === selectedIndex && !scroll) {
      return;
    }
    if (selectedIndex >= 0 && selectedIndex < renderedRows.length && selectedIndex !== clamped) {
      const prev = renderedRows[selectedIndex]!;
      prev.classList.remove("selected");
      prev.setAttribute("aria-selected", "false");
    }
    selectedIndex = clamped;
    const current = renderedRows[selectedIndex]!;
    current.classList.add("selected");
    current.setAttribute("aria-selected", "true");
    input.setAttribute("aria-activedescendant", current.id);
    if (scroll) {
      current.scrollIntoView({ block: "nearest" });
    }
  };

  const render = (): void => {
    const raw = input.value.trim().toLowerCase();
    const terms = raw.length > 0 ? raw.split(/\s+/).filter(Boolean) : [];
    shown =
      terms.length === 0
        ? [...entries].sort((a, b) => {
            if (a.openRank !== b.openRank) {
              return a.openRank - b.openRank;
            }
            return compareLocaleStrings(a.name, b.name);
          })
        : entries
            .filter((entry) => terms.every((t) => entry.haystack.includes(t)))
            .sort((a, b) => {
              const aStarts = a.name.toLowerCase().startsWith(raw) ? 0 : 1;
              const bStarts = b.name.toLowerCase().startsWith(raw) ? 0 : 1;
              if (aStarts !== bStarts) {
                return aStarts - bStarts;
              }
              if (a.openRank !== b.openRank) {
                return a.openRank - b.openRank;
              }
              return compareLocaleStrings(a.name, b.name);
            });

    if (shown.length === 0) {
      renderedRows = [];
      const empty = document.createElement("div");
      empty.className = "quickopen-empty";
      empty.textContent =
        entries.length === 0
          ? uiT("ui.vbide.quickOpen.emptyOpen")
          : input.value.trim().length > 0
            ? uiT("ui.vbide.quickOpen.noMatchesNamed", { query: input.value.trim() })
            : uiT("ui.vbide.quickOpen.noMatches");
      list.replaceChildren(empty);
      selectedIndex = -1;
      input.removeAttribute("aria-activedescendant");
      return;
    }

    const fragment = document.createDocumentFragment();
    renderedRows = [];
    shown.forEach((entry, idx) => {
      const row = document.createElement("button");
      row.type = "button";
      row.tabIndex = -1;
      row.id = `quickopen-opt-${idx}`;
      row.dataset.sf = sf("xl-list-row");
      row.className = "quickopen-row" + (idx === 0 ? " selected" : "");
      row.setAttribute("role", "option");
      row.setAttribute("aria-selected", String(idx === 0));

      const icon = document.createElement("span");
      icon.className = entry.isPowerQuery
        ? `quickopen-icon codicon ${entry.iconClass ?? "codicon-table member-tone-struct"}`
        : `quickopen-icon codicon codicon-${iconForKind(entry.kind)}`;
      icon.setAttribute("aria-hidden", "true");

      const name = document.createElement("span");
      name.className = "quickopen-name";
      name.textContent = entry.sheetName ? `${entry.name} (${entry.sheetName})` : entry.name;

      const metaParts: string[] = [];
      if (entry.isPowerQuery) {
        metaParts.push("PQ");
      }
      if (entry.isActive) {
        metaParts.push(uiT("ui.vbide.quickopen.active"));
      } else if (entry.isOpen) {
        metaParts.push(uiT("ui.vbide.quickopen.open"));
      }
      if (entry.loadTarget) {
        metaParts.push(entry.loadTarget);
      }
      if (entry.folder) {
        metaParts.push(entry.folder);
      }
      if (multiProject) {
        metaParts.push(entry.project);
      }
      const meta = document.createElement("span");
      meta.className = "quickopen-meta";
      meta.textContent = metaParts.join(" · ");

      row.append(icon, name, meta);
      row.addEventListener("pointermove", (event) => {
        if (event.clientX === lastPointerX && event.clientY === lastPointerY) {
          return;
        }
        lastPointerX = event.clientX;
        lastPointerY = event.clientY;
        updateSelection(idx, false);
      });
      row.addEventListener("click", (event) => activate(entry, event.ctrlKey || event.metaKey));
      renderedRows.push(row);
      fragment.appendChild(row);
    });

    list.replaceChildren(fragment);
    selectedIndex = 0;
    input.setAttribute("aria-activedescendant", "quickopen-opt-0");
  };

  input.addEventListener("input", render);
  input.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape" && input.value.length > 0) {
      event.preventDefault();
      input.value = "";
      render();
      return;
    }
    if (event.key === "ArrowDown") {
      event.preventDefault();
      updateSelection(selectedIndex + 1);
      return;
    }
    if (event.key === "ArrowUp") {
      event.preventDefault();
      updateSelection(selectedIndex - 1);
      return;
    }
    if (event.key === "Home" && event.ctrlKey) {
      event.preventDefault();
      updateSelection(0);
      return;
    }
    if (event.key === "End" && event.ctrlKey) {
      event.preventDefault();
      updateSelection(shown.length - 1);
      return;
    }
    if (event.key === "Enter" && selectedIndex >= 0 && shown[selectedIndex]) {
      event.preventDefault();
      activate(shown[selectedIndex]!, event.ctrlKey || event.metaKey);
    }
  });

  render();
  input.focus();
}
