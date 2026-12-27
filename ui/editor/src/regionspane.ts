/*
 * Dedicated Regions pane: lists all custom VBA regions (`'@Region` / `'@End Region`,
 * `'#region` / `'#endregion`, and `Rem` equivalents) across open VBA modules, matching the
 * Bookmarks pane layout with ScopeSelect narrowing, filter input, nested indentation,
 * click-to-jump navigation, and per-region / all-region fold controls (#550).
 */

import { showContextMenu, type ContextMenuItem } from "./contextmenu.js";
import "./i18nCatalog.js";
import {
  compareLocaleStrings,
  getActiveUiLanguage,
  isImeComposing,
  onDidChangeUiLanguage,
  uiT,
  uiTPlural,
} from "./i18n.js";
import { wireListKeyboardNav } from "./listnav.js";
import { createPanelEmpty } from "./panelempty.js";
import { ScopeSelect, type ScopeEntry, type ScopeFile } from "./scopeselect.js";
import { extractVbaRegions } from "./vbafolding.js";
import { sf } from "./sf.js";

export interface RegionDocumentSource {
  module: string;
  project: string | null;
  lines: readonly string[];
  active: boolean;
}

export interface RegionsPaneHost {
  /** Returns all open VBA documents and their current lines. */
  documents(): RegionDocumentSource[];
  /** Currently active VBA document identity, or null when none / non-VBA. */
  activeDocument(): { module: string; project: string | null } | null;
  /** Open project/file display names in explorer order. */
  files(): string[];
  /** Opens the module and places the caret on the region's opening line. */
  navigate(module: string, line: number, project: string | null): void;
  /** Folds or unfolds a single region in the active editor by its 1-based start line. */
  toggleFoldAtLine(startLine: number): Promise<void>;
  /** Returns whether the region starting at `startLine` in the active editor is collapsed. */
  isLineFolded(startLine: number): boolean;
  /** Folds all custom regions in the active editor. */
  foldAllRegions(): void;
  /** Unfolds all custom regions in the active editor. */
  unfoldAllRegions(): void;
  /** Sets the count badge on the Regions tab. */
  badge(count: number): void;
  /** Returns focus to the active editor on Escape. */
  focusEditor?: () => void;
}

export interface RegionPaneRow {
  project: string | null;
  module: string;
  label: string;
  startLine: number;
  endLine: number;
  depth: number;
  activeModule: boolean;
}

export interface RegionsPaneState {
  file: string | null;
  module: string | null;
  filter: string;
  rows: RegionPaneRow[];
}

export class RegionsPane {
  private readonly list: HTMLElement;
  private readonly foldAllBtn: HTMLButtonElement;
  private readonly unfoldAllBtn: HTMLButtonElement;
  private readonly filterInput: HTMLInputElement;
  private readonly summary: HTMLElement;
  private readonly scope: ScopeSelect;
  private readonly focusRow: (index: number) => void;

  private entries: RegionPaneRow[] = [];
  private filter = "";
  private pendingTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(
    root: HTMLElement,
    private readonly host: RegionsPaneHost,
  ) {
    this.list = root.querySelector("#regions-list") as HTMLElement;
    this.foldAllBtn = root.querySelector("#regions-fold-all") as HTMLButtonElement;
    this.unfoldAllBtn = root.querySelector("#regions-unfold-all") as HTMLButtonElement;
    this.filterInput = root.querySelector("#regions-filter") as HTMLInputElement;
    this.summary = root.querySelector("#regions-summary") as HTMLElement;

    this.scope = new ScopeSelect(
      "regions-scope",
      () => uiT("ui.vbide.pane.regions"),
      () => uiT("ui.vbide.pane.regions").toLocaleLowerCase(getActiveUiLanguage()),
      () => this.render(),
    );
    this.filterInput.before(this.scope.element);

    this.foldAllBtn.addEventListener("click", () => {
      this.host.foldAllRegions();
      this.schedule(80);
    });
    this.unfoldAllBtn.addEventListener("click", () => {
      this.host.unfoldAllRegions();
      this.schedule(80);
    });

    this.filterInput.addEventListener("input", () => {
      this.filter = this.filterInput.value.trim();
      this.render();
    });
    this.filterInput.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        if (this.filterInput.value.length > 0) {
          this.filterInput.value = "";
          this.filter = "";
          this.render();
        } else {
          this.host.focusEditor?.();
        }
      } else if (event.key === "ArrowDown" && this.entries.length > 0) {
        event.preventDefault();
        this.focusRow(0);
      } else if (event.key === "Enter" && this.entries.length > 0) {
        event.preventDefault();
        this.goTo(0);
      }
    });

    onDidChangeUiLanguage(() => this.render());

    this.list.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const toggleBtn = target.closest<HTMLButtonElement>(".region-fold-toggle");
      if (toggleBtn) {
        event.stopPropagation();
        const startLine = Number(toggleBtn.dataset.startLine);
        if (Number.isFinite(startLine) && startLine > 0) {
          void this.host.toggleFoldAtLine(startLine).then(() => this.render());
        }
        return;
      }
      const row = target.closest<HTMLElement>("[data-i]");
      if (row) {
        this.goTo(Number(row.dataset.i));
      }
    });

    this.focusRow = wireListKeyboardNav(this.list, {
      indexAttr: "data-i",
      getCount: () => this.entries.length,
      onActivate: (i) => this.goTo(i),
      onEscape: () => this.host.focusEditor?.(),
    });

    this.list.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-i]");
      if (!row) {
        return;
      }
      event.preventDefault();
      const i = Number(row.dataset.i);
      const entry = this.entries[i];
      if (!entry) {
        return;
      }
      const label = entry.label || uiT("ui.vbide.regions.untitled");
      const items: ContextMenuItem[] = [
        { label: uiT("ui.vbide.common.goTo"), run: () => this.goTo(i) },
      ];
      if (entry.activeModule) {
        const collapsed = this.host.isLineFolded(entry.startLine);
        items.push({
          label: collapsed
            ? uiT("ui.vbide.regions.unfoldRegion")
            : uiT("ui.vbide.regions.foldRegion"),
          run: () => {
            void this.host.toggleFoldAtLine(entry.startLine).then(() => this.render());
          },
        });
      }
      items.push(
        {},
        {
          label: uiT("ui.vbide.common.copyLocation"),
          run: () => {
            void navigator.clipboard
              ?.writeText(`${entry.module}:${entry.startLine}-${entry.endLine}`)
              .catch(() => {});
          },
        },
        {
          label: uiT("ui.vbide.common.copyName"),
          run: () => {
            void navigator.clipboard?.writeText(label).catch(() => {});
          },
        },
        {},
        {
          label: uiT("ui.vbide.toolbar.cmd.foldAllRegions"),
          run: () => {
            this.host.foldAllRegions();
            this.schedule(80);
          },
        },
        {
          label: uiT("ui.vbide.toolbar.cmd.unfoldAllRegions"),
          run: () => {
            this.host.unfoldAllRegions();
            this.schedule(80);
          },
        },
      );
      showContextMenu(event.clientX, event.clientY, items);
    });

    this.render();
  }

  /** Schedules a debounced re-scan and re-render (used on live typing and folding changes). */
  schedule(delayMs = 140): void {
    if (this.pendingTimer !== null) {
      clearTimeout(this.pendingTimer);
    }
    this.pendingTimer = setTimeout(() => {
      this.pendingTimer = null;
      this.render();
    }, delayMs);
  }

  rows(): RegionPaneRow[] {
    return this.entries.map((entry) => ({ ...entry }));
  }

  state(): RegionsPaneState {
    return {
      file: this.scope.scopeFile(),
      module: this.scope.scopeName(),
      filter: this.filter,
      rows: this.rows(),
    };
  }

  goTo(i: number): boolean {
    const entry = this.entries[i];
    if (!entry) {
      return false;
    }
    this.host.navigate(entry.module, entry.startLine, entry.project);
    return true;
  }

  render(): void {
    if (this.pendingTimer !== null) {
      clearTimeout(this.pendingTimer);
      this.pendingTimer = null;
    }

    const focused = (document.activeElement as HTMLElement | null)?.closest?.(
      "#regions-list [data-i]",
    );
    const focusedAt = focused ? Number((focused as HTMLElement).dataset.i) : -1;

    const docs = this.host.documents();
    const active = this.host.activeDocument();
    const everywhere: RegionPaneRow[] = [];

    for (const doc of docs) {
      const regions = extractVbaRegions(doc.lines);
      for (const r of regions) {
        everywhere.push({
          project: doc.project,
          module: doc.module,
          label: r.label,
          startLine: r.startLine,
          endLine: r.endLine,
          depth: r.depth,
          activeModule: doc.active,
        });
      }
    }

    everywhere.sort(
      (a, b) =>
        compareLocaleStrings(a.project ?? "", b.project ?? "") ||
        compareLocaleStrings(a.module, b.module) ||
        a.startLine - b.startLine ||
        b.endLine - a.endLine,
    );

    const files = new Map<string, ScopeFile>();
    for (const name of this.host.files()) {
      files.set(name.toLowerCase(), { name, count: 0 });
    }
    const modules = new Map<string, ScopeEntry>();
    for (const entry of everywhere) {
      const file = entry.project ?? "";
      if (file) {
        const counted = files.get(file.toLowerCase()) ?? { name: file, count: 0 };
        counted.count++;
        files.set(file.toLowerCase(), counted);
      }
      const key = `${file.toLowerCase()}/${entry.module.toLowerCase()}`;
      const mod = modules.get(key) ?? { key, name: entry.module, file, count: 0 };
      mod.count++;
      modules.set(key, mod);
    }

    const activeScope = active
      ? {
          key: `${(active.project ?? "").toLowerCase()}/${active.module.toLowerCase()}`,
          name: active.module,
          file: active.project ?? "",
        }
      : null;
    this.scope.setEntries([...modules.values()], activeScope, [...files.values()]);

    const needle = this.filter.toLowerCase();
    this.entries = everywhere.filter((entry) => {
      const file = entry.project ?? "";
      const key = `${file.toLowerCase()}/${entry.module.toLowerCase()}`;
      if (!this.scope.admits(key, file)) {
        return false;
      }
      if (!needle) {
        return true;
      }
      const label = (entry.label || uiT("ui.vbide.regions.untitled")).toLowerCase();
      return (
        label.includes(needle) ||
        entry.module.toLowerCase().includes(needle) ||
        file.toLowerCase().includes(needle)
      );
    });

    const activeHasRegions = everywhere.some((e) => e.activeModule);
    this.foldAllBtn.disabled = !activeHasRegions;
    this.unfoldAllBtn.disabled = !activeHasRegions;

    this.host.badge(everywhere.length);

    this.summary.textContent =
      this.entries.length === 0
        ? ""
        : uiTPlural("ui.vbide.regions.summaryOne", "ui.vbide.regions.summary", this.entries.length);

    const nameFiles = files.size > 1 && this.scope.showsEverything();
    const scrollTop = this.list.scrollTop;

    if (this.entries.length === 0) {
      const empty =
        everywhere.length === 0
          ? createPanelEmpty(uiT("ui.vbide.regions.empty"))
          : needle
            ? createPanelEmpty(uiT("ui.vbide.regions.emptyFiltered", { query: this.filter }), {
                label: uiT("ui.vbide.common.showAll"),
                onClick: () => {
                  this.filterInput.value = "";
                  this.filter = "";
                  this.scope.reset();
                  this.render();
                },
              })
            : createPanelEmpty(
                uiT("ui.vbide.regions.emptyInScope", {
                  scope: this.scope.scopeName() ?? uiT("ui.vbide.scope.oneFile"),
                  count: String(everywhere.length),
                }),
                {
                  label: uiT("ui.vbide.common.showAll"),
                  onClick: () => {
                    this.scope.reset();
                    this.render();
                  },
                },
              );
      this.list.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    this.entries.forEach((entry, i) => {
      const row = document.createElement("div");
      row.className = "row region-row";
      row.tabIndex = 0;
      row.dataset.i = String(i);
      row.dataset.regionStart = String(entry.startLine);
      row.dataset.regionEnd = String(entry.endLine);
      row.dataset.regionModule = entry.module;
      row.style.setProperty("--region-depth", String(Math.min(entry.depth, 6)));
      row.setAttribute("role", "listitem");

      const mark = document.createElement("span");
      mark.className = "mark codicon codicon-fold";
      mark.setAttribute("aria-hidden", "true");

      const body = document.createElement("div");
      body.className = "body";

      const text = document.createElement("div");
      text.className = "message";
      if (entry.label.length > 0) {
        text.textContent = entry.label;
      } else {
        text.textContent = uiT("ui.vbide.regions.untitled");
        text.classList.add("region-unnamed");
      }

      const lineCount = entry.endLine - entry.startLine + 1;
      const where = document.createElement("div");
      where.className = "where";
      where.textContent =
        (nameFiles && entry.project ? `${entry.project} - ` : "") +
        uiT("ui.vbide.regions.location", {
          module: entry.module,
          start: String(entry.startLine),
          end: String(entry.endLine),
          lines: uiTPlural(
            "ui.vbide.regions.lineCountOne",
            "ui.vbide.regions.lineCountMany",
            lineCount,
          ),
        });

      body.append(text, where);
      row.append(mark, body);

      if (entry.activeModule) {
        const collapsed = this.host.isLineFolded(entry.startLine);
        const toggleBtn = document.createElement("button");
        toggleBtn.type = "button";
        toggleBtn.dataset.sf = sf("xl-icon-btn", "sm");
        toggleBtn.className = "region-fold-toggle";
        toggleBtn.dataset.startLine = String(entry.startLine);
        toggleBtn.setAttribute("aria-pressed", String(collapsed));
        const actionLabel = collapsed
          ? uiT("ui.vbide.regions.unfoldRegion")
          : uiT("ui.vbide.regions.foldRegion");
        toggleBtn.title = actionLabel;
        toggleBtn.setAttribute("aria-label", actionLabel);
        const icon = document.createElement("span");
        icon.className = `codicon codicon-chevron-${collapsed ? "right" : "down"}`;
        icon.setAttribute("aria-hidden", "true");
        toggleBtn.appendChild(icon);
        row.appendChild(toggleBtn);
      }

      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
    this.list.scrollTop = scrollTop;

    if (focusedAt >= 0) {
      this.focusRow(Math.min(focusedAt, this.entries.length - 1));
    }
  }
}
