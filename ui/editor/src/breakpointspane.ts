/*
 * Project-wide Breakpoints pane: lists every tracked breakpoint across open modules with
 * multi-workbook ScopeSelect filtering, click-to-jump, per-row enable/disable checkboxes,
 * inline-validated condition/hit-mode/logpoint rules, live search input, Disable/Enable All,
 * Space/F2/Delete keyboard shortcuts, clipboard copy actions, and DevSurface probe methods.
 */

import {
  formatBreakpointListText,
  formatHitCountInput,
  sameBreakpointProject,
  validateBreakpointRule,
  type BreakpointEntry,
  type BreakpointStore,
  type HitCountMode,
} from "./breakpoints.js";
import { writeClipboardText } from "./clipboard.js";
import { showContextMenu } from "./contextmenu.js";
import "./i18nCatalog.js";
import { getActiveUiLanguage, onDidChangeUiLanguage, uiT, uiTPlural } from "./i18n.js";
import { wireListKeyboardNav } from "./listnav.js";
import { createModalHeader, openModal } from "./modal.js";
import { createPanelEmpty } from "./panelempty.js";
import { SCOPE_ALL_FILES, ScopeSelect, type ScopeEntry, type ScopeFile } from "./scopeselect.js";
import { sf } from "./sf.js";

export type RuleEditorFocusField = "condition" | "hitCount" | "logMessage";

export interface BreakpointsPaneHost {
  navigate(module: string, line: number, project: string | null): void;
  remove(module: string, line: number, project: string | null): void;
  toggleEnabled(module: string, line: number, project: string | null): void;
  toggleAllEnabled(projectFilter?: string | null): void;
  clearAll(projectFilter?: string | null): void;
  openProjects?(): readonly string[];
  badge(count: number): void;
  focusEditor?: () => void;
}

export interface BreakpointPaneRow {
  project: string | null;
  module: string;
  line: number;
  text: string;
  enabled: boolean;
  condition: string | null;
  hitCount: number | null;
  hitCountMode: HitCountMode | null;
  logMessage: string | null;
  hits: number;
}

export interface BreakpointsPaneState {
  file: string | null;
  files: string[];
  query: string;
  total: number;
  anyEnabled: boolean;
  rows: BreakpointPaneRow[];
}

export class BreakpointsPane {
  private readonly list: HTMLElement;
  private readonly clear: HTMLButtonElement;
  private readonly toggleAllBtn: HTMLButtonElement | null;
  private readonly filterInput: HTMLInputElement | null;
  private readonly summary: HTMLElement;
  private readonly scope: ScopeSelect;
  private readonly focusRow: (index: number) => void;
  private entries: BreakpointEntry[] = [];
  private filterQuery = "";

  constructor(
    root: HTMLElement,
    private readonly store: BreakpointStore,
    private readonly host: BreakpointsPaneHost,
  ) {
    this.list = root.querySelector("#breakpoints-list") as HTMLElement;
    this.clear = root.querySelector("#breakpoints-clear") as HTMLButtonElement;
    this.toggleAllBtn = root.querySelector<HTMLButtonElement>("#breakpoints-toggle-all");
    this.filterInput = root.querySelector<HTMLInputElement>("#breakpoints-filter");
    this.summary = root.querySelector("#breakpoints-summary") as HTMLElement;

    this.scope = new ScopeSelect(
      "breakpoints-scope",
      () => uiT("ui.vbide.pane.breakpoints"),
      () => uiT("ui.vbide.pane.breakpoints").toLocaleLowerCase(getActiveUiLanguage()),
      () => this.render(),
    );
    if (this.filterInput) {
      this.filterInput.before(this.scope.files);
    } else {
      this.summary.before(this.scope.files);
    }

    this.toggleAllBtn?.addEventListener("click", () => this.toggleAll());
    this.clear.addEventListener("click", () => this.clearShown());

    this.filterInput?.addEventListener("input", () => {
      this.filterQuery = (this.filterInput?.value ?? "").trim().toLowerCase();
      this.render();
    });

    store.onDidChange(() => this.render());
    onDidChangeUiLanguage(() => this.render());

    this.list.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const toggleBox = target.closest<HTMLInputElement>("[data-bp-toggle]");
      if (toggleBox) {
        event.stopPropagation();
        this.toggleAt(Number(toggleBox.dataset.bpToggle));
        return;
      }
      const editBtn = target.closest<HTMLButtonElement>("[data-bp-edit]");
      if (editBtn) {
        event.stopPropagation();
        this.editRuleAt(Number(editBtn.dataset.bpEdit));
        return;
      }
      const removeBtn = target.closest<HTMLButtonElement>("[data-bp-remove]");
      if (removeBtn) {
        event.stopPropagation();
        this.removeAt(Number(removeBtn.dataset.bpRemove));
        return;
      }
      const row = target.closest<HTMLElement>("[data-bp-i]");
      if (row) {
        this.goTo(Number(row.dataset.bpI));
      }
    });

    this.list.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-bp-i]");
      if (!row) {
        return;
      }
      event.preventDefault();
      const index = Number(row.dataset.bpI);
      const entry = this.entries[index];
      const isEnabled = entry ? entry.enabled !== false : true;
      const scopedFile = this.scope.scopeFile();
      const anyEnabled = this.store.hasAnyEnabled(scopedFile);
      const openFiles = this.host.openProjects?.() ?? [];
      const multiProj = openFiles.length > 1;
      showContextMenu(event.clientX, event.clientY, [
        {
          label: uiT("ui.vbide.breakpoints.goToLine"),
          run: () => {
            this.goTo(index);
          },
        },
        {
          label: uiT(isEnabled ? "ui.vbide.breakpoints.disable" : "ui.vbide.breakpoints.enable"),
          run: () => {
            this.toggleAt(index);
          },
        },
        {
          label: uiT("ui.vbide.breakpoints.editCondition"),
          run: () => this.editRuleAt(index),
        },
        {
          label: uiT("ui.vbide.breakpoints.addLogpoint"),
          run: () => this.editRuleAt(index, "logMessage"),
        },
        {
          label: uiT("ui.vbide.breakpoints.remove"),
          run: () => {
            this.removeAt(index);
          },
        },
        {},
        {
          label: uiT("ui.vbide.margin.copyLineReference"),
          enabled: entry !== undefined,
          run: () => {
            if (entry) {
              const ref =
                multiProj && entry.project
                  ? `${entry.project}!${entry.module}:${entry.line}`
                  : `${entry.module}:${entry.line}`;
              void writeClipboardText(ref);
            }
          },
        },
        {
          label: uiT("ui.vbide.breakpoints.copyAll"),
          enabled: this.entries.length > 0,
          run: () => this.copyShown(),
        },
        {},
        {
          label: uiT(
            anyEnabled ? "ui.vbide.breakpoints.disableAll" : "ui.vbide.breakpoints.enableAll",
          ),
          run: () => this.toggleAll(),
        },
        {
          label:
            scopedFile !== null
              ? uiT("ui.vbide.bookmarks.clearFile")
              : uiT("ui.vbide.margin.clearAllBreakpoints"),
          run: () => this.clearShown(),
        },
      ]);
    });

    this.focusRow = wireListKeyboardNav(this.list, {
      indexAttr: "data-bp-i",
      getCount: () => this.entries.length,
      onActivate: (index) => {
        this.goTo(index);
      },
      onSpace: (index) => {
        this.toggleAt(index);
      },
      onDelete: (index) => {
        this.removeAt(index);
      },
      onEscape: () => this.host.focusEditor?.(),
      onKey: (event, index) => {
        if (event.key === "F2") {
          this.editRuleAt(index);
          return true;
        }
        return false;
      },
    });

    this.render();
  }

  /** Drawn rows in order, for DevSurface and the AI Agent door. */
  rows(): BreakpointPaneRow[] {
    return this.entries.map((entry) => ({
      project: entry.project,
      module: entry.module,
      line: entry.line,
      text: entry.text,
      enabled: entry.enabled !== false,
      condition: entry.condition ?? null,
      hitCount: entry.hitCount ?? null,
      hitCountMode: entry.hitCount !== undefined ? (entry.hitCountMode ?? "gte") : null,
      logMessage: entry.logMessage ?? null,
      hits: entry.hits ?? 0,
    }));
  }

  /** Full pane snapshot for `ui.breakpointsPane`. */
  state(): BreakpointsPaneState {
    const openProjects = this.host.openProjects?.() ?? [];
    const allEntries = this.store.all(openProjects);
    const scopedFile = this.scope.scopeFile();
    return {
      file: scopedFile,
      files: this.scope.files.hidden ? [] : [...openProjects],
      query: this.filterInput?.value ?? this.filterQuery,
      total: allEntries.length,
      anyEnabled: this.store.hasAnyEnabled(scopedFile),
      rows: this.rows(),
    };
  }

  /** Narrows to one open workbook by name, or back to all workbooks (`null`). */
  showFile(file: string | null): boolean {
    if (this.scope.files.hidden || (file !== null && !this.scope.hasFile(file))) {
      return false;
    }
    this.scope.selectOrInsertFile(file ?? SCOPE_ALL_FILES);
    return true;
  }

  /** Migrates the active file filter when an unsaved workbook is saved under a new name. */
  renameProject(oldProject: string, newProject: string): void {
    this.scope.renameProject(oldProject, newProject);
  }

  /** Updates the live filter input and repaints immediately. */
  setQuery(text: string): void {
    if (this.filterInput) {
      this.filterInput.value = text;
      this.filterInput.dispatchEvent(new Event("input", { bubbles: true }));
      return;
    }
    this.filterQuery = text.trim().toLowerCase();
    this.render();
  }

  /** Navigates to the `index`-th drawn row. */
  goTo(index: number): boolean {
    const entry = this.entries[index];
    if (!entry) {
      return false;
    }
    this.host.navigate(entry.module, entry.line, entry.project);
    return true;
  }

  /** Toggles Enabled <-> Disabled on the `index`-th drawn row while keeping list focus steady. */
  toggleAt(index: number): boolean {
    const entry = this.entries[index];
    if (!entry) {
      return false;
    }
    const hadFocus = this.list.contains(document.activeElement);
    this.host.toggleEnabled(entry.module, entry.line, entry.project);
    if (hadFocus && this.entries.length > 0) {
      this.focusRow(Math.min(index, this.entries.length - 1));
    }
    return true;
  }

  /** Removes the `index`-th drawn row and keeps keyboard focus clamped inside the list. */
  removeAt(index: number): boolean {
    const entry = this.entries[index];
    if (!entry) {
      return false;
    }
    const hadFocus = this.list.contains(document.activeElement);
    this.host.remove(entry.module, entry.line, entry.project);
    if (hadFocus && this.entries.length > 0) {
      this.focusRow(Math.min(index, this.entries.length - 1));
    }
    return true;
  }

  /** Validates and applies a Condition / Hit Count / Logpoint rule to the `index`-th drawn row. */
  setRuleAt(
    index: number,
    input: { condition?: string; hitCountRaw?: string; logMessage?: string },
  ): { ok: boolean; error?: string } {
    const entry = this.entries[index];
    if (!entry) {
      return { ok: false, error: "row out of range" };
    }
    const check = validateBreakpointRule(input);
    if (!check.ok) {
      return { ok: false, error: uiT(check.errorKey) };
    }
    this.store.setRule(entry.project, entry.module, entry.line, check.rule);
    return { ok: true };
  }

  /** Toggles Disable All / Enable All for the active workbook scope (or all open workbooks). */
  toggleAll(): void {
    const scopedFile = this.scope.scopeFile();
    const targetProjects = scopedFile ? [scopedFile] : this.host.openProjects?.();
    if (this.store.count(targetProjects) > 0) {
      this.host.toggleAllEnabled(scopedFile);
    }
  }

  /** Clears breakpoints in the active workbook scope (or all open workbooks when unscoped). */
  clearShown(): void {
    const scopedFile = this.scope.scopeFile();
    const targetProjects = scopedFile ? [scopedFile] : this.host.openProjects?.();
    if (this.store.count(targetProjects) > 0) {
      this.host.clearAll(scopedFile);
    }
  }

  /** Copies the currently visible breakpoint rows to the clipboard as a formatted list. */
  copyShown(): boolean {
    if (this.entries.length === 0) {
      return false;
    }
    void writeClipboardText(formatBreakpointListText(this.entries));
    return true;
  }

  private editRuleAt(index: number, initialFocus?: RuleEditorFocusField): void {
    const entry = this.entries[index];
    if (!entry) return;
    this.openRuleEditorFor(entry.project, entry.module, entry.line, initialFocus);
  }

  /** Opens the Condition / Hit Count / Logpoint modal for `(project, module, line)`. */
  openRuleEditorFor(
    project: string | null,
    module: string,
    line: number,
    initialFocus: RuleEditorFocusField = "condition",
  ): void {
    const existing = this.store.getRuleAt(project, module, line);
    const { card, dismiss } = openModal({
      backdropId: "bp-rule-backdrop",
      cardId: "bp-rule-card",
      label: uiT("ui.vbide.breakpoints.editCondition"),
      variant: "tool",
    });

    const { head } = createModalHeader({
      title: uiT("ui.vbide.breakpoints.ruleTitle", {
        location: `${module}:${line}`,
      }),
      closeId: "bp-rule-close",
      onClose: () => dismiss(),
    });

    const body = document.createElement("div");
    body.className = "bp-rule-body";

    const makeField = (
      id: string,
      labelKey: string,
      placeholderKey: string,
      value: string,
    ): HTMLInputElement => {
      const wrap = document.createElement("div");
      wrap.className = "bp-rule-field";
      const lbl = document.createElement("label");
      lbl.htmlFor = id;
      lbl.textContent = uiT(labelKey);
      const input = document.createElement("input");
      input.type = "text";
      input.id = id;
      input.dataset.sf = sf("xl-field");
      input.placeholder = uiT(placeholderKey);
      input.value = value;
      wrap.append(lbl, input);
      body.appendChild(wrap);
      return input;
    };

    card.appendChild(head);
    card.appendChild(body);
    const condInput = makeField(
      "bp-rule-condition",
      "ui.vbide.breakpoints.conditionLabel",
      "ui.vbide.breakpoints.conditionPlaceholder",
      existing?.condition ?? "",
    );
    const hitInput = makeField(
      "bp-rule-hitcount",
      "ui.vbide.breakpoints.hitCountLabel",
      "ui.vbide.breakpoints.hitCountPlaceholder",
      formatHitCountInput(existing?.hitCount, existing?.hitCountMode),
    );
    const logInput = makeField(
      "bp-rule-log",
      "ui.vbide.breakpoints.logpointLabel",
      "ui.vbide.breakpoints.logpointPlaceholder",
      existing?.logMessage ?? "",
    );

    const errorBox = document.createElement("div");
    errorBox.id = "bp-rule-error";
    errorBox.className = "bp-rule-error";
    errorBox.setAttribute("role", "alert");
    errorBox.hidden = true;
    body.appendChild(errorBox);

    const clearValidationError = (): void => {
      errorBox.hidden = true;
      errorBox.textContent = "";
      for (const inp of [condInput, hitInput, logInput]) {
        inp.removeAttribute("aria-invalid");
      }
    };

    const footer = document.createElement("div");
    footer.className = "modal-buttons";
    const clearBtn = document.createElement("button");
    clearBtn.type = "button";
    clearBtn.className = "modal-button";
    clearBtn.textContent = uiT("ui.vbide.breakpoints.clearRule");
    clearBtn.addEventListener("click", () => {
      this.store.setRule(project, module, line, {});
      dismiss();
    });

    const commitSave = (): void => {
      const check = validateBreakpointRule({
        condition: condInput.value,
        hitCountRaw: hitInput.value,
        logMessage: logInput.value,
      });
      if (!check.ok) {
        clearValidationError();
        errorBox.textContent = uiT(check.errorKey);
        errorBox.hidden = false;
        const badInput =
          check.field === "condition"
            ? condInput
            : check.field === "hitCount"
              ? hitInput
              : logInput;
        badInput.setAttribute("aria-invalid", "true");
        badInput.focus();
        return;
      }
      this.store.setRule(project, module, line, check.rule);
      dismiss();
    };

    const saveBtn = document.createElement("button");
    saveBtn.type = "button";
    saveBtn.id = "bp-rule-save";
    saveBtn.className = "modal-button primary";
    saveBtn.textContent = uiT("ui.vbide.themes.save");
    saveBtn.addEventListener("click", commitSave);

    for (const input of [condInput, hitInput, logInput]) {
      input.addEventListener("input", () => {
        if (!errorBox.hidden) {
          clearValidationError();
        }
      });
      input.addEventListener("keydown", (event) => {
        if (event.key === "Enter" && !event.isComposing) {
          event.preventDefault();
          commitSave();
        }
      });
    }

    footer.append(clearBtn, saveBtn);
    card.appendChild(footer);
    if (initialFocus === "logMessage") {
      logInput.focus();
    } else if (initialFocus === "hitCount") {
      hitInput.focus();
    } else {
      condInput.focus();
    }
  }

  private matchesFilter(entry: BreakpointEntry): boolean {
    if (!this.filterQuery) {
      return true;
    }
    const q = this.filterQuery;
    const loc = `${entry.project ?? ""} ${entry.module}:${entry.line}`.toLowerCase();
    if (loc.includes(q) || entry.text.toLowerCase().includes(q)) {
      return true;
    }
    if (entry.condition && entry.condition.toLowerCase().includes(q)) {
      return true;
    }
    if (entry.logMessage && entry.logMessage.toLowerCase().includes(q)) {
      return true;
    }
    if (entry.hitCount !== undefined) {
      const formatted = formatHitCountInput(entry.hitCount, entry.hitCountMode).toLowerCase();
      if (String(entry.hitCount).includes(q) || formatted.includes(q)) {
        return true;
      }
    }
    return false;
  }

  private resolveEntryFile(entry: BreakpointEntry, openFiles: readonly string[]): string {
    const raw = entry.project ?? "";
    if (!raw) {
      return openFiles[0] ?? "";
    }
    return openFiles.find((name) => sameBreakpointProject(name, raw)) ?? raw;
  }

  render(): void {
    const focused = (document.activeElement as HTMLElement | null)?.closest?.(
      "#breakpoints-list [data-bp-i]",
    );
    const focusedAt = focused ? Number((focused as HTMLElement).dataset.bpI) : -1;
    const scrollTop = this.list.scrollTop;

    const openFiles = this.host.openProjects?.() ?? [];
    const allEntries = this.store.all(openFiles);
    const totalCount = allEntries.length;

    const files = new Map<string, ScopeFile>();
    for (const name of openFiles) {
      files.set(name.toLowerCase(), { name, count: 0 });
    }
    const modules = new Map<string, ScopeEntry>();
    for (const entry of allEntries) {
      const file = this.resolveEntryFile(entry, openFiles);
      const fileKey = file.toLowerCase();
      const counted = files.get(fileKey) ?? { name: file, count: 0 };
      counted.count++;
      if (file) {
        files.set(fileKey, counted);
      }
      const modKey = `${fileKey}/${entry.module.toLowerCase()}`;
      const modEntry = modules.get(modKey) ?? { key: modKey, name: entry.module, file, count: 0 };
      modEntry.count++;
      modules.set(modKey, modEntry);
    }
    this.scope.setEntries([...modules.values()], null, [...files.values()]);

    const scopedEntries = allEntries.filter((entry) => {
      const file = this.resolveEntryFile(entry, openFiles);
      return this.scope.admits(`${file.toLowerCase()}/${entry.module.toLowerCase()}`, file);
    });
    this.entries = this.filterQuery
      ? scopedEntries.filter((e) => this.matchesFilter(e))
      : scopedEntries;

    const narrowedFile = this.scope.scopeFile();
    this.host.badge(totalCount);

    this.clear.disabled = scopedEntries.length === 0;
    const clearTextEl = this.clear.querySelector("span:last-child");
    if (clearTextEl) {
      clearTextEl.textContent = narrowedFile
        ? uiT("ui.vbide.bookmarks.clearFile")
        : uiT("ui.vbide.shell.bookmarksClearAll");
    }
    this.clear.title = narrowedFile
      ? uiT("ui.vbide.breakpoints.clearFileTitle", {
          file: narrowedFile,
        })
      : uiT("ui.vbide.margin.clearAllBreakpoints");

    if (this.toggleAllBtn) {
      this.toggleAllBtn.disabled = scopedEntries.length === 0;
      const anyEnabled = scopedEntries.some((e) => e.enabled !== false);
      const iconEl = this.toggleAllBtn.querySelector(".codicon");
      const textEl = this.toggleAllBtn.querySelector("span:last-child");
      if (iconEl) {
        iconEl.className = anyEnabled ? "codicon codicon-circle-slash" : "codicon codicon-pass";
      }
      if (textEl) {
        textEl.textContent = uiT(
          anyEnabled ? "ui.vbide.breakpoints.disableAll" : "ui.vbide.breakpoints.enableAll",
        );
      }
      this.toggleAllBtn.title = uiT(
        anyEnabled ? "ui.vbide.breakpoints.disableAllTitle" : "ui.vbide.breakpoints.enableAllTitle",
      );
    }

    this.summary.textContent =
      scopedEntries.length === 0
        ? ""
        : uiTPlural(
            "ui.vbide.breakpoints.summaryOne",
            "ui.vbide.breakpoints.summary",
            scopedEntries.length,
          );

    if (totalCount === 0) {
      this.list.replaceChildren(createPanelEmpty(uiT("ui.vbide.breakpoints.empty")));
      return;
    }

    if (scopedEntries.length === 0 && narrowedFile) {
      this.list.replaceChildren(
        createPanelEmpty(
          uiT("ui.vbide.breakpoints.emptyInFile", {
            file: narrowedFile,
            count: String(totalCount),
          }),
          {
            label: uiT("ui.vbide.common.showAll"),
            onClick: () => {
              this.scope.reset();
              this.render();
            },
          },
        ),
      );
      return;
    }

    if (this.entries.length === 0) {
      this.list.replaceChildren(createPanelEmpty(uiT("ui.vbide.breakpoints.filterEmpty")));
      return;
    }

    const fragment = document.createDocumentFragment();
    const showProject = files.size > 1 && this.scope.showsEverything();

    this.entries.forEach((entry, index) => {
      const isEnabled = entry.enabled !== false;
      const row = document.createElement("div");
      row.className = isEnabled ? "row bookmark-row bp-row" : "row bookmark-row bp-row bp-disabled";
      row.setAttribute("role", "listitem");
      row.tabIndex = 0;
      row.dataset.bpI = String(index);

      const toggle = document.createElement("input");
      toggle.type = "checkbox";
      toggle.className = "bp-enable-check";
      toggle.checked = isEnabled;
      toggle.dataset.bpToggle = String(index);
      const toggleLabel = uiT(
        isEnabled ? "ui.vbide.breakpoints.disable" : "ui.vbide.breakpoints.enable",
      );
      toggle.title = toggleLabel;
      toggle.setAttribute("aria-label", toggleLabel);

      const icon = document.createElement("span");
      const hasRule = Boolean(entry.condition || entry.hitCount || entry.logMessage);
      icon.className = !isEnabled
        ? "mark codicon codicon-circle-outline"
        : entry.logMessage
          ? "mark codicon codicon-debug-breakpoint-log"
          : hasRule
            ? "mark codicon codicon-debug-breakpoint-conditional"
            : "mark codicon codicon-debug-breakpoint";
      icon.setAttribute("aria-hidden", "true");

      const body = document.createElement("div");
      body.className = "body";

      const text = document.createElement("div");
      text.className = "message";
      text.textContent = entry.text;

      const where = document.createElement("div");
      where.className = "where";
      const fileLabel = this.resolveEntryFile(entry, openFiles);
      where.textContent =
        showProject && fileLabel
          ? `${fileLabel} / ${entry.module}:${entry.line}`
          : `${entry.module}:${entry.line}`;

      body.append(text, where);

      const ruleBadges: HTMLElement[] = [];
      if (entry.condition) {
        const pill = document.createElement("span");
        pill.className = "bp-rule-pill";
        pill.textContent = uiT("ui.vbide.breakpoints.pillCondition", { expr: entry.condition });
        ruleBadges.push(pill);
      }
      if (entry.hitCount !== undefined) {
        const modeKey =
          entry.hitCountMode === "eq"
            ? "ui.vbide.breakpoints.pillHitCountEq"
            : entry.hitCountMode === "mod"
              ? "ui.vbide.breakpoints.pillHitCountMod"
              : "ui.vbide.breakpoints.pillHitCount";
        if (entry.hits && entry.hits > 0 && !entry.hitCountMode) {
          const pill = document.createElement("span");
          pill.className = "bp-rule-pill bp-rule-pill-hits";
          pill.textContent = uiT("ui.vbide.breakpoints.pillHitsTarget", {
            hits: String(entry.hits),
            count: String(entry.hitCount),
          });
          ruleBadges.push(pill);
        } else {
          const pill = document.createElement("span");
          pill.className = "bp-rule-pill";
          pill.textContent = uiT(modeKey, {
            count: String(entry.hitCount),
          });
          ruleBadges.push(pill);
          if (entry.hits && entry.hits > 0) {
            const livePill = document.createElement("span");
            livePill.className = "bp-rule-pill bp-rule-pill-hits";
            livePill.textContent = uiT("ui.vbide.breakpoints.pillHits", {
              hits: String(entry.hits),
            });
            ruleBadges.push(livePill);
          }
        }
      } else if (entry.hits && entry.hits > 0) {
        const pill = document.createElement("span");
        pill.className = "bp-rule-pill bp-rule-pill-hits";
        pill.textContent = uiT("ui.vbide.breakpoints.pillHits", {
          hits: String(entry.hits),
        });
        ruleBadges.push(pill);
      }
      if (entry.logMessage) {
        const pill = document.createElement("span");
        pill.className = "bp-rule-pill bp-rule-pill-log";
        pill.textContent = uiT("ui.vbide.breakpoints.pillLogpoint", { expr: entry.logMessage });
        ruleBadges.push(pill);
      }

      const edit = document.createElement("button");
      edit.type = "button";
      edit.className = "bookmark-remove";
      edit.dataset.bpEdit = String(index);
      edit.title = uiT("ui.vbide.breakpoints.editCondition");
      edit.setAttribute("aria-label", uiT("ui.vbide.breakpoints.editCondition"));
      edit.innerHTML = '<span class="codicon codicon-edit" aria-hidden="true"></span>';

      const remove = document.createElement("button");
      remove.type = "button";
      remove.className = "bookmark-remove";
      remove.dataset.bpRemove = String(index);
      remove.title = uiT("ui.vbide.breakpoints.remove");
      remove.setAttribute("aria-label", uiT("ui.vbide.breakpoints.remove"));
      remove.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';

      row.append(toggle, icon, body, ...ruleBadges, edit, remove);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
    this.list.scrollTop = scrollTop;
    if (focusedAt >= 0 && this.entries.length > 0) {
      this.focusRow(Math.min(focusedAt, this.entries.length - 1));
    }
  }
}
