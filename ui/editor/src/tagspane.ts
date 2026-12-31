/*
 * The Tags pane: collects structured comment tags ('TODO, 'BUG, 'FIXME, 'NOTE, 'HACK, 'TAG,
 * with optional |Category|Subcategory) across every open project so developers can browse,
 * group, filter, and jump to them directly (#352).
 */

import {
  compareCodeTags,
  countByTag,
  filterCodeTags,
  formatTagBadge,
  groupCodeTags,
  tagTone,
  type CodeTagItem,
  type TagsGroupMode,
  type TagTreeNode,
} from "./codetags.js";
import { showContextMenu, type ContextMenuItem } from "./contextmenu.js";
import "./i18nCatalog.js";
import {
  getActiveUiLanguage,
  isImeComposing,
  onDidChangeUiLanguage,
  uiT,
  uiTPlural,
} from "./i18n.js";
import { createModalHeader, openModal } from "./modal.js";
import { createPanelEmpty } from "./panelempty.js";
import { SCOPE_ALL_FILES, ScopeSelect, type ScopeEntry, type ScopeFile } from "./scopeselect.js";
import { sf } from "./sf.js";

const ALL_TAGS_VALUE = "@all";

export interface TagsPaneHost {
  /** Opens the module and puts the caret on the tag's line and column. */
  navigate(module: string, line: number, column: number, project: string | null): void;
  /** Asks the host to scan open projects (true forces a fresh COM walk). */
  request(refresh: boolean): void;
  /** The open files, by display name, in the explorer's order. */
  files(): string[];
  /** The count the pane's tab wears; zero takes it off. */
  badge(count: number): void;
  /** Returns focus to the active editor when the user presses Escape. */
  focusEditor?: () => void;
}

/** Drawn state of the Tags pane, exposed to devsurface and harnesses. */
export interface TagsPaneState {
  group: TagsGroupMode;
  tag: string | null;
  query: string;
  file: string | null;
  module: string | null;
  files: string[];
  total: number;
  groups: string[];
  rows: CodeTagItem[];
}

export class TagsPane {
  private readonly list: HTMLElement;
  private readonly groupSelect: HTMLSelectElement;
  private readonly tagSelect: HTMLSelectElement;
  private readonly searchInput: HTMLInputElement;
  private readonly refreshButton: HTMLButtonElement;
  private readonly helpButton: HTMLButtonElement | null;
  private readonly summary: HTMLElement;
  private readonly scope: ScopeSelect;

  private allItems: CodeTagItem[] = [];
  private drawnRows: CodeTagItem[] = [];
  private drawnGroups: string[] = [];
  private groupMode: TagsGroupMode = "tag";
  private selectedTag: string | null = null;
  private query = "";
  private activeModule: { key: string; name: string; file: string } | null = null;
  private readonly collapsed = new Set<string>();
  private tagSignature = "";
  private requested = false;
  private searchTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(
    root: HTMLElement,
    private readonly host: TagsPaneHost,
  ) {
    this.list = root.querySelector("#tags-list") as HTMLElement;
    this.groupSelect = root.querySelector("#tags-group") as HTMLSelectElement;
    this.tagSelect = root.querySelector("#tags-kind") as HTMLSelectElement;
    this.searchInput = root.querySelector("#tags-search") as HTMLInputElement;
    this.refreshButton = root.querySelector("#tags-refresh") as HTMLButtonElement;
    this.helpButton = root.querySelector("#tags-help") as HTMLButtonElement | null;
    this.summary = root.querySelector("#tags-summary") as HTMLElement;

    const scopeSeat = root.querySelector("#tags-scope-seat") as HTMLElement;
    this.scope = new ScopeSelect(
      "tags-scope",
      () => uiT("ui.vbide.pane.tags"),
      () => uiT("ui.vbide.pane.tags").toLocaleLowerCase(getActiveUiLanguage()),
      () => this.render(),
    );
    scopeSeat.replaceWith(this.scope.element);

    this.groupSelect.addEventListener("change", () => {
      const value = this.groupSelect.value;
      this.groupMode = value === "module" || value === "flat" ? value : "tag";
      this.render();
    });

    this.tagSelect.addEventListener("change", () => {
      this.selectedTag = this.tagSelect.value === ALL_TAGS_VALUE ? null : this.tagSelect.value;
      this.markTagFilter();
      this.render();
    });

    this.searchInput.addEventListener("input", () => {
      this.query = this.searchInput.value;
      if (this.searchTimer !== null) {
        clearTimeout(this.searchTimer);
        this.searchTimer = null;
      }
      if (this.query.length === 0 || this.allItems.length <= 150) {
        this.render();
      } else {
        this.searchTimer = setTimeout(() => {
          this.searchTimer = null;
          this.render();
        }, 80);
      }
    });
    this.searchInput.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        if (this.searchTimer !== null) {
          clearTimeout(this.searchTimer);
          this.searchTimer = null;
        }
        if (this.searchInput.value.length > 0) {
          this.searchInput.value = "";
          this.query = "";
          this.render();
        } else {
          this.host.focusEditor?.();
        }
      } else if (event.key === "Enter") {
        event.preventDefault();
        if (this.searchTimer !== null) {
          clearTimeout(this.searchTimer);
          this.searchTimer = null;
          this.render();
        }
        if (this.drawnRows.length > 0) {
          this.goTo(0);
        }
      } else if (event.key === "ArrowDown") {
        const first = this.focusableRows()[0];
        if (first) {
          event.preventDefault();
          first.focus();
        }
      }
    });

    this.refreshButton.addEventListener("click", () => {
      this.requested = true;
      this.host.request(true);
    });

    this.helpButton?.addEventListener("click", () => {
      this.openHelpModal();
    });

    onDidChangeUiLanguage(() => {
      this.tagSignature = "";
      this.render();
    });

    this.list.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const groupRow = target.closest<HTMLElement>("[data-group-key]");
      if (groupRow) {
        this.toggleGroup(groupRow.dataset.groupKey!);
        return;
      }

      const itemRow = target.closest<HTMLElement>("[data-i]");
      if (itemRow) {
        this.goTo(Number(itemRow.dataset.i));
      }
    });

    this.list.addEventListener("keydown", (event) => {
      const focused = (event.target as HTMLElement).closest<HTMLElement>(
        "[data-group-key], [data-i]",
      );
      if (!focused) {
        return;
      }

      if (event.key === "Escape") {
        event.preventDefault();
        this.host.focusEditor?.();
        return;
      }

      if (
        event.key === "ArrowDown" ||
        event.key === "ArrowUp" ||
        event.key === "Home" ||
        event.key === "End"
      ) {
        const focusables = this.focusableRows();
        const at = focusables.indexOf(focused);
        if (at >= 0 && focusables.length > 0) {
          const next =
            event.key === "Home"
              ? focusables[0]
              : event.key === "End"
                ? focusables[focusables.length - 1]
                : focusables[at + (event.key === "ArrowDown" ? 1 : -1)];
          next?.focus();
        }
        event.preventDefault();
        return;
      }

      if (focused.dataset.groupKey !== undefined) {
        const key = focused.dataset.groupKey;
        if (event.key === "Enter" || event.key === " ") {
          this.toggleGroup(key);
          this.focusGroup(key);
          event.preventDefault();
        } else if (event.key === "ArrowLeft") {
          if (!this.collapsed.has(key)) {
            this.collapsed.add(key);
            this.render();
            this.focusGroup(key);
          } else if (focused.dataset.parentKey) {
            this.focusGroup(focused.dataset.parentKey);
          }
          event.preventDefault();
        } else if (event.key === "ArrowRight") {
          if (this.collapsed.has(key)) {
            this.collapsed.delete(key);
            this.render();
            this.focusGroup(key);
          } else {
            const focusables = this.focusableRows();
            const at = focusables.indexOf(focused);
            if (at >= 0) {
              focusables[at + 1]?.focus();
            }
          }
          event.preventDefault();
        }
        return;
      }

      const i = Number(focused.dataset.i);
      if (event.key === "Enter" || event.key === " ") {
        this.goTo(i);
        event.preventDefault();
      } else if (event.key === "ArrowLeft" && focused.dataset.parentKey) {
        this.focusGroup(focused.dataset.parentKey);
        event.preventDefault();
      }
    });

    this.list.addEventListener("contextmenu", (event) => {
      const target = event.target as HTMLElement;
      const itemRow = target.closest<HTMLElement>("[data-i]");
      const groupRow = target.closest<HTMLElement>("[data-group-key]");
      if (!itemRow && !groupRow) {
        return;
      }

      event.preventDefault();
      const menu: ContextMenuItem[] = [];
      if (itemRow) {
        const index = Number(itemRow.dataset.i);
        const item = this.drawnRows[index];
        if (item) {
          menu.push(
            { label: uiT("ui.vbide.common.goTo"), run: () => this.goTo(index) },
            {
              label: uiT("ui.vbide.tags.copyTagText"),
              run: () => {
                const badge = formatTagBadge(item);
                const full = item.text.length > 0 ? `'${badge} ${item.text}` : `'${badge}`;
                void navigator.clipboard?.writeText(full).catch(() => {});
              },
            },
            {
              label: uiT("ui.vbide.common.copyLocation"),
              run: () => {
                void navigator.clipboard?.writeText(`${item.module}:${item.line}`).catch(() => {});
              },
            },
          );
        }
      }

      if (this.groupMode !== "flat" && this.drawnGroups.length > 0) {
        if (menu.length > 0) {
          menu.push({});
        }
        menu.push(
          { label: uiT("ui.vbide.common.expandAll"), run: () => this.expandAll() },
          { label: uiT("ui.vbide.common.collapseAll"), run: () => this.collapseAll() },
        );
      }

      if (menu.length > 0) {
        showContextMenu(event.clientX, event.clientY, menu);
      }
    });

    this.render();
  }

  /** Called when the Tags pane comes forward; fetches project tags if not yet loaded. */
  shown(): void {
    if (!this.requested) {
      this.requested = true;
      this.host.request(false);
    }
  }

  /** Replaces the pane's full tag set from the host's `setTags` message. */
  update(tags: CodeTagItem[]): void {
    this.requested = true;
    if (sameTagList(this.allItems, tags)) {
      return;
    }
    this.allItems = tags;
    if (tags.length === 0) {
      this.collapsed.clear();
    } else if (this.collapsed.size > 512) {
      for (const key of [...this.collapsed]) {
        this.collapsed.delete(key);
        if (this.collapsed.size <= 512) {
          break;
        }
      }
    }
    this.render();
  }

  /** Follows the active editor tab for the `Current Module` scope option. */
  setActiveModule(module: string | null, project: string | null): void {
    if (module) {
      const file = project ?? "";
      this.activeModule = {
        key: moduleScopeKey(file, module),
        name: module,
        file,
      };
    } else {
      this.activeModule = null;
    }
    this.scope.setCurrent(this.activeModule);
    if (this.scope.scopeKind() === "current") {
      this.render();
    }
  }

  /** Re-syncs the file filter when open projects change. */
  filesChanged(): void {
    this.render();
  }

  /** Migrates the active scope filter and standing tag items when an unsaved workbook is saved under a new name. */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    if (!oldLow || !nextTrimmed || oldLow === nextTrimmed.toLowerCase()) {
      return;
    }

    if (this.activeModule && this.activeModule.file.toLowerCase() === oldLow) {
      this.activeModule = {
        key: moduleScopeKey(nextTrimmed, this.activeModule.name),
        name: this.activeModule.name,
        file: nextTrimmed,
      };
    }
    this.allItems = this.allItems.map((item) =>
      item.project.toLowerCase() === oldLow ? { ...item, project: nextTrimmed } : item,
    );
    this.scope.renameProject(oldProject, newProject);
    this.render();
  }

  /** Drawn item rows in visible order. */
  rows(): CodeTagItem[] {
    return [...this.drawnRows];
  }

  /** Full observable pane state for devsurface and tests. */
  state(): TagsPaneState {
    return {
      group: this.groupMode,
      tag: this.selectedTag,
      query: this.query,
      file: this.scope.scopeFile(),
      module:
        this.scope.scopeKind() === "module" || this.scope.scopeKind() === "current"
          ? this.scope.scopeName()
          : null,
      files: this.scope.files.hidden ? [] : this.host.files(),
      total: this.allItems.length,
      groups: [...this.drawnGroups],
      rows: this.rows(),
    };
  }

  /** Changes the grouping mode through the toolbar select. */
  setGroup(mode: TagsGroupMode): void {
    this.groupSelect.value = mode;
    this.groupSelect.dispatchEvent(new Event("change"));
  }

  /** Filters to one base tag, or null for all tags. */
  setTagFilter(tag: string | null): boolean {
    const wanted =
      tag === null
        ? ALL_TAGS_VALUE
        : [...this.tagSelect.options].find((opt) => opt.value.toUpperCase() === tag.toUpperCase())
            ?.value;
    if (!wanted) {
      return false;
    }
    this.tagSelect.value = wanted;
    this.tagSelect.dispatchEvent(new Event("change"));
    return true;
  }

  /** Updates the search query through the search input. */
  setQuery(text: string): void {
    this.searchInput.value = text;
    this.searchInput.dispatchEvent(new Event("input"));
  }

  /** Narrows to one file by name, or null for all files. */
  showFile(file: string | null): boolean {
    if (this.scope.files.hidden || (file !== null && !this.scope.hasFile(file))) {
      return false;
    }
    this.scope.selectOrInsertFile(file ?? SCOPE_ALL_FILES);
    return true;
  }

  /** Navigates to the i-th drawn item row. */
  goTo(i: number): boolean {
    const item = this.drawnRows[i];
    if (!item) {
      return false;
    }
    this.host.navigate(item.module, item.line, item.column, item.project);
    return true;
  }

  /** Presses Refresh. */
  refresh(): void {
    this.refreshButton.click();
  }

  /** Opens the Code Tags syntax and configuration reference modal. */
  private openHelpModal(): void {
    const { card, dismiss } = openModal({
      backdropId: "tags-help-backdrop",
      cardId: "tags-help-card",
      label: uiT("ui.vbide.tags.helpDialogAria"),
    });

    const { head, close } = createModalHeader({
      title: uiT("ui.vbide.tags.helpTitle"),
      titleClass: "tags-help-title",
      closeId: "tags-help-close",
      onClose: () => dismiss(),
    });
    head.id = "tags-help-head";

    const body = document.createElement("div");
    body.className = "tags-help-body";

    const intro = document.createElement("p");
    intro.className = "tags-help-intro";
    intro.textContent = uiT("ui.vbide.tags.helpIntro");
    body.appendChild(intro);

    const keywordsSection = document.createElement("div");
    keywordsSection.className = "tags-help-section";
    const keywordsHeading = document.createElement("h3");
    keywordsHeading.textContent = uiT("ui.vbide.tags.helpKeywordsHeading");
    const pills = document.createElement("div");
    pills.className = "tags-help-pills";
    for (const kw of ["TODO", "BUG", "FIXME", "NOTE", "HACK", "TAG"]) {
      const pill = document.createElement("span");
      pill.className = `tag-pill tag-tone-${tagTone(kw)}`;
      pill.dataset.sf = sf("xl-tag-pill");
      pill.textContent = kw;
      pills.appendChild(pill);
    }
    keywordsSection.append(keywordsHeading, pills);
    body.appendChild(keywordsSection);

    const syntaxSection = document.createElement("div");
    syntaxSection.className = "tags-help-section";
    const syntaxHeading = document.createElement("h3");
    syntaxHeading.textContent = uiT("ui.vbide.tags.helpSyntaxHeading");
    const list = document.createElement("dl");
    list.className = "tags-help-examples";

    const examples: ReadonlyArray<[string, string]> = [
      ["'TODO Refactor loop", uiT("ui.vbide.tags.helpExampleBasic")],
      ["' todo: Check edge case", uiT("ui.vbide.tags.helpExampleSpaces")],
      ["'BUG|Validation Empty input crashes", uiT("ui.vbide.tags.helpExampleCategory")],
      ["'TAG|UI|Ribbon Align status icon", uiT("ui.vbide.tags.helpExampleSubcategory")],
      ["x = 1 'NOTE Inline note", uiT("ui.vbide.tags.helpExampleInline")],
    ];

    for (const [codeText, descText] of examples) {
      const dt = document.createElement("dt");
      const code = document.createElement("code");
      code.textContent = codeText;
      dt.appendChild(code);
      const dd = document.createElement("dd");
      dd.textContent = descText;
      list.append(dt, dd);
    }
    syntaxSection.append(syntaxHeading, list);
    body.appendChild(syntaxSection);

    const notesSection = document.createElement("div");
    notesSection.className = "tags-help-section";
    const notesHeading = document.createElement("h3");
    notesHeading.textContent = uiT("ui.vbide.tags.helpBehaviorHeading");
    const notes = document.createElement("ul");
    notes.className = "tags-help-notes";
    for (const line of [
      uiT("ui.vbide.tags.helpNoteGroup"),
      uiT("ui.vbide.tags.helpNoteFilter"),
      uiT("ui.vbide.tags.helpNoteSkipped"),
    ]) {
      const li = document.createElement("li");
      li.textContent = line;
      notes.appendChild(li);
    }
    notesSection.append(notesHeading, notes);
    body.appendChild(notesSection);

    card.append(head, body);
    close.focus();
  }

  /** Clears all active filters back to showing every tag. */
  resetFilters(): void {
    if (this.searchTimer !== null) {
      clearTimeout(this.searchTimer);
      this.searchTimer = null;
    }
    this.selectedTag = null;
    this.tagSelect.value = ALL_TAGS_VALUE;
    this.markTagFilter();
    this.query = "";
    this.searchInput.value = "";
    this.scope.reset();
    this.render();
  }

  private toggleGroup(key: string): void {
    if (this.collapsed.has(key)) {
      this.collapsed.delete(key);
    } else {
      this.collapsed.add(key);
    }
    this.render();
  }

  private expandAll(): void {
    this.collapsed.clear();
    this.render();
  }

  private collapseAll(): void {
    for (const key of this.drawnGroups) {
      this.collapsed.add(key);
    }
    this.render();
  }

  private focusableRows(): HTMLElement[] {
    return [...this.list.querySelectorAll<HTMLElement>("[data-group-key], [data-i]")];
  }

  private focusGroup(key: string, preventScroll = false): void {
    const rows = this.list.querySelectorAll<HTMLElement>("[data-group-key]");
    for (const row of rows) {
      if (row.dataset.groupKey === key) {
        row.focus(preventScroll ? { preventScroll: true } : undefined);
        return;
      }
    }
  }

  private markTagFilter(): void {
    const narrowed = this.selectedTag !== null;
    this.tagSelect.classList.toggle("scope-narrowed", narrowed);
    this.tagSelect.title = narrowed
      ? uiT("ui.vbide.tags.filterShowingKind", { kind: this.selectedTag ?? "" })
      : uiT("ui.vbide.tags.filterShowingAll");
  }

  private rebuildTagSelect(scoped: readonly CodeTagItem[]): void {
    const counts = countByTag(scoped);
    const sig = JSON.stringify([
      scoped.length,
      counts.map((c) => [c.tag, c.count]),
      this.selectedTag,
    ]);
    if (sig === this.tagSignature) {
      return;
    }
    this.tagSignature = sig;

    const options: HTMLOptionElement[] = [
      makeOption(
        ALL_TAGS_VALUE,
        uiT("ui.vbide.tags.allTagsCount", { count: String(scoped.length) }),
      ),
    ];
    let selectedPresent = this.selectedTag === null;
    for (const entry of counts) {
      options.push(makeOption(entry.tag, `${entry.tag} (${entry.count})`));
      if (this.selectedTag !== null && entry.tag === this.selectedTag.toUpperCase()) {
        selectedPresent = true;
      }
    }
    if (this.selectedTag !== null && !selectedPresent) {
      options.push(makeOption(this.selectedTag, `${this.selectedTag} (0)`));
    }

    this.tagSelect.replaceChildren(...options);
    this.tagSelect.value = this.selectedTag ?? ALL_TAGS_VALUE;
    this.markTagFilter();
  }

  render(): void {
    const files = new Map<string, ScopeFile>();
    for (const name of this.host.files()) {
      files.set(name.toLowerCase(), { name, count: 0 });
    }
    const modules = new Map<string, ScopeEntry>();
    for (const item of this.allItems) {
      const file = item.project;
      const counted = files.get(file.toLowerCase()) ?? { name: file, count: 0 };
      counted.count++;
      files.set(file.toLowerCase(), counted);

      const key = moduleScopeKey(file, item.module);
      const mod = modules.get(key) ?? { key, name: item.module, file, count: 0 };
      mod.count++;
      modules.set(key, mod);
    }

    this.scope.setEntries([...modules.values()], this.activeModule, [...files.values()]);

    const scoped = this.allItems.filter((item) =>
      this.scope.admits(moduleScopeKey(item.project, item.module), item.project),
    );
    this.rebuildTagSelect(scoped);

    const filtered = filterCodeTags(scoped, { tag: this.selectedTag, query: this.query }).sort(
      compareCodeTags,
    );

    this.host.badge(this.allItems.length);
    const isFiltered =
      !this.scope.showsEverything() || this.selectedTag !== null || this.query.trim().length > 0;

    if (this.allItems.length === 0) {
      this.summary.textContent = "";
    } else if (isFiltered) {
      this.summary.textContent = uiTPlural(
        "ui.vbide.tags.summaryFilteredOne",
        "ui.vbide.tags.summaryFiltered",
        this.allItems.length,
        {
          shown: String(filtered.length),
          total: String(this.allItems.length),
        },
      );
    } else {
      this.summary.textContent = uiTPlural(
        "ui.vbide.tags.summaryOne",
        "ui.vbide.tags.summary",
        this.allItems.length,
      );
    }

    const nameFiles = files.size > 1 && this.scope.scopeFile() === null;
    const scrollTop = this.list.scrollTop;
    const active =
      document.activeElement instanceof HTMLElement && this.list.contains(document.activeElement)
        ? document.activeElement.closest<HTMLElement>("[data-group-key], [data-i]")
        : null;
    const focusedGroupKey = active?.dataset.groupKey ?? null;
    const focusedItem =
      active?.dataset.i !== undefined ? (this.drawnRows[Number(active.dataset.i)] ?? null) : null;
    this.drawnRows = [];
    this.drawnGroups = [];

    if (filtered.length === 0) {
      const empty =
        this.allItems.length === 0
          ? createPanelEmpty(uiT("ui.vbide.tags.empty"))
          : createPanelEmpty(
              uiT("ui.vbide.tags.emptyFiltered", { count: String(this.allItems.length) }),
              { label: uiT("ui.vbide.common.showAll"), onClick: () => this.resetFilters() },
            );

      this.list.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    if (this.groupMode === "flat") {
      this.list.setAttribute("role", "list");
      for (const item of filtered) {
        this.appendItemRow(fragment, item, 0, null, nameFiles, true);
      }
      this.list.replaceChildren(fragment);
      this.list.scrollTop = scrollTop;
      this.restoreListFocus(focusedGroupKey, focusedItem);
      return;
    }

    this.list.setAttribute("role", "tree");
    const tree = groupCodeTags(filtered, this.groupMode, nameFiles);
    for (const node of tree) {
      this.appendGroupNode(fragment, node, null, nameFiles);
    }
    this.list.replaceChildren(fragment);
    this.list.scrollTop = scrollTop;
    this.restoreListFocus(focusedGroupKey, focusedItem);
  }

  private restoreListFocus(groupKey: string | null, item: CodeTagItem | null): void {
    if (groupKey !== null) {
      this.focusGroup(groupKey, true);
      return;
    }
    if (!item) {
      return;
    }
    const idx = this.drawnRows.findIndex(
      (one) =>
        one.project === item.project &&
        one.module === item.module &&
        one.line === item.line &&
        one.column === item.column &&
        one.tag === item.tag,
    );
    if (idx >= 0) {
      this.list.querySelector<HTMLElement>(`[data-i="${idx}"]`)?.focus({ preventScroll: true });
    }
  }

  private appendGroupNode(
    target: DocumentFragment,
    node: TagTreeNode,
    parentKey: string | null,
    nameFiles: boolean,
  ): void {
    this.drawnGroups.push(node.key);
    const isCollapsed = this.collapsed.has(node.key);

    const header = document.createElement("div");
    header.className = `tag-group-row tag-group-${node.kind}`;
    header.tabIndex = 0;
    header.dataset.groupKey = node.key;
    if (parentKey) {
      header.dataset.parentKey = parentKey;
    }
    header.style.setProperty("--tag-depth", String(node.depth));
    header.setAttribute("role", "treeitem");
    header.setAttribute("aria-expanded", String(!isCollapsed));

    const twisty = document.createElement("span");
    twisty.className = `tag-twisty codicon codicon-chevron-${isCollapsed ? "right" : "down"}`;
    twisty.setAttribute("aria-hidden", "true");
    header.appendChild(twisty);

    if (node.kind === "tag") {
      const pill = document.createElement("span");
      pill.className = `tag-pill tag-tone-${tagTone(node.label)}`;
      pill.dataset.sf = sf("xl-tag-pill");
      pill.textContent = node.label;
      header.appendChild(pill);
    } else {
      if (node.kind === "module") {
        const icon = document.createElement("span");
        icon.className = "tag-group-icon codicon codicon-file-code";
        icon.setAttribute("aria-hidden", "true");
        header.appendChild(icon);
      }
      const name = document.createElement("span");
      name.className = "tag-group-name";
      name.textContent = node.label;
      header.appendChild(name);
    }

    const count = document.createElement("span");
    count.className = "tag-group-count";
    count.textContent = String(node.count);
    header.appendChild(count);

    target.appendChild(header);

    if (isCollapsed) {
      return;
    }

    const showFullBadge = this.groupMode === "module";
    for (const item of node.items) {
      this.appendItemRow(target, item, node.depth + 1, node.key, nameFiles, showFullBadge);
    }
    for (const child of node.children) {
      this.appendGroupNode(target, child, node.key, nameFiles);
    }
  }

  private appendItemRow(
    target: DocumentFragment,
    item: CodeTagItem,
    depth: number,
    parentKey: string | null,
    nameFiles: boolean,
    showFullBadge: boolean,
  ): void {
    const index = this.drawnRows.length;
    this.drawnRows.push(item);

    const row = document.createElement("div");
    row.className = "row tag-row";
    row.tabIndex = 0;
    row.dataset.i = String(index);
    if (parentKey) {
      row.dataset.parentKey = parentKey;
    }
    row.style.setProperty("--tag-depth", String(depth));
    row.setAttribute("role", this.groupMode === "flat" ? "listitem" : "treeitem");

    const tone = tagTone(item.tag);
    if (showFullBadge) {
      const pill = document.createElement("span");
      pill.className = `tag-pill tag-tone-${tone}`;
      pill.dataset.sf = sf("xl-tag-pill");
      pill.textContent = formatTagBadge(item);
      row.appendChild(pill);
    } else {
      const mark = document.createElement("span");
      mark.className = `tag-mark tag-tone-${tone} codicon codicon-tag`;
      mark.setAttribute("aria-hidden", "true");
      row.appendChild(mark);
    }

    const body = document.createElement("div");
    body.className = "body";

    const message = document.createElement("div");
    message.className = "message";
    if (item.text.length > 0) {
      message.textContent = item.text;
    } else {
      message.textContent = uiT("ui.vbide.tags.noNote");
      message.classList.add("tag-blank");
    }

    const where = document.createElement("div");
    where.className = "where";
    if (this.groupMode === "module") {
      where.textContent = uiT("ui.vbide.common.lineNumber", { line: item.line });
    } else {
      where.textContent =
        (nameFiles && item.project.length > 0 ? `${item.project} - ` : "") +
        uiT("ui.vbide.common.moduleLine", { module: item.module, line: item.line });
    }

    body.append(message, where);
    row.appendChild(body);
    target.appendChild(row);
  }
}

function moduleScopeKey(project: string, module: string): string {
  return `${project.toLowerCase()}/${module.toLowerCase()}`;
}

function makeOption(value: string, label: string): HTMLOptionElement {
  const opt = document.createElement("option");
  opt.value = value;
  opt.textContent = label;
  return opt;
}

function sameTagList(a: readonly CodeTagItem[], b: readonly CodeTagItem[]): boolean {
  if (a.length !== b.length) {
    return false;
  }
  for (let i = 0; i < a.length; i++) {
    const left = a[i]!;
    const right = b[i]!;
    if (
      left.project !== right.project ||
      left.module !== right.module ||
      left.line !== right.line ||
      left.column !== right.column ||
      left.tag !== right.tag ||
      left.category !== right.category ||
      left.subcategory !== right.subcategory ||
      left.text !== right.text
    ) {
      return false;
    }
  }
  return true;
}
