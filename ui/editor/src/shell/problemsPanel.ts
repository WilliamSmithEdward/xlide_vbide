import {
  badgeTypeForSeverity,
  highestProblemBadgeType,
  mergeProblemBadgeType,
  type ProblemBadgeSummary,
  type ProblemBadgeType,
} from "../badges.js";
import type { AnalysisStatus } from "../bridgeTypes.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { problemCountKey, type ExplorerProject } from "../explorer.js";
import {
  formatLocaleNumber,
  getActiveUiLanguage,
  getLocaleCollator,
  isImeComposing,
  uiT,
  uiTPlural,
} from "../i18n.js";
import { createPanelEmpty } from "../panelempty.js";
import { ScopeSelect, type ScopeEntry } from "../scopeselect.js";
import {
  PROBLEMS_DRAWN_AT_MOST,
  SEVERITY_MARK,
  SEVERITY_RANK,
  findingsEqual,
  severityGroup,
  type SeverityGroup,
  type ShellFinding,
} from "../shellTypes.js";
import { sf } from "../sf.js";

export interface ProblemsPanelHandlers {
  navigate(
    module: string,
    line: number,
    column: number,
    selectLine?: boolean,
    project?: string,
    face?: string,
  ): void;
  quickFixesFor(
    module: string,
    project: string | null,
    line: number,
    column: number,
    face?: string,
  ): Promise<{ title: string; run: () => void }[] | null>;
  quickFixAt(
    module: string,
    project: string | null,
    line: number,
    column: number,
    face?: string,
  ): void;
  canSuppressRule(code: string): boolean;
  suppressFinding(module: string, project: string | null, line: number, code: string): void;
  canTurnOffRule(code: string): boolean;
  turnOffRule(code: string): void;
  formatRuleLabel?(code: string): string;
  openAnalysisRules(focusCode?: string): void;
  isCodeStyleRule?(code: string): boolean;
  canFixCodeStyleRule?(code: string): boolean;
  fixCodeStyleRule?(module: string, project: string | null, code: string): void;
  suppressCodeStyleFinding?(
    module: string,
    project: string | null,
    line: number,
    code: string,
  ): void;
  hideCodeStyleRuleFromProblems?(code: string): void;
  openCodeStyle?(focusRuleCode?: string): void;
  reanalyse(): void;
  unignoreProject(project: string): void;
  focusEditor?: () => void;
  getProjects(): ExplorerProject[];
  setTabBadge(count: number, badgeType: ProblemBadgeType): void;
  setExplorerProblemCounts(counts: Map<string, ProblemBadgeSummary>): void;
}

export class ProblemsPanel {
  readonly listElement: HTMLElement;
  readonly filtersElement: HTMLElement;

  private readonly statusProblems: HTMLElement;
  private readonly handlers: ProblemsPanelHandlers;
  /** Counts the Problems menus asked for and the presses since, so a late one knows it is late. */
  private problemMenuAsked = 0;
  /** Which module's problems the list shows: everything, the active tab's, or one named. */
  private readonly scope: ScopeSelect;
  private filterText = "";
  /** Which severity groups the problems list shows. All on until the developer says otherwise. */
  private readonly severityFilters: Record<SeverityGroup, boolean> = {
    errors: true,
    warnings: true,
    messages: true,
  };
  private activeModuleName: string | null = null;
  private activeModuleProject: string | null = null;
  private activeModuleFace: string | null = null;
  private vbaFindings: ShellFinding[] = [];
  private pqFindings: ShellFinding[] = [];
  private codeStyleFindings: ShellFinding[] = [];
  private findings: ShellFinding[] = [];
  private findingsRevision = 0;
  private projectsRevision = 0;
  private analysisStatus: AnalysisStatus = "ready";
  private analysisStatusDetail: string | null = null;
  private readonly refreshButton: HTMLButtonElement;
  private cachedScopesKey: string | null = null;
  /** What the panel was last built from, so an identical publish does not rebuild it. */
  private lastPanelKey: string | null = null;

  constructor(root: HTMLElement, statusProblems: HTMLElement, handlers: ProblemsPanelHandlers) {
    this.handlers = handlers;
    this.statusProblems = statusProblems;
    this.listElement = root.querySelector("#panel-list") as HTMLElement;
    this.filtersElement = root.querySelector("#problems-filters") as HTMLElement;

    // The severity toggles: each shows its count always and filters the list when pressed out,
    // the way the studio's Error List reads. State lives here, pressed-ness on the button.
    // Ctrl+click SOLOS a group - only it shows - and soloing the solo brings everything back,
    // the same gesture the Tests pane's filters take.
    this.filtersElement.addEventListener("click", (event) => {
      const button = (event.target as HTMLElement).closest(
        "[data-severity-filter]",
      ) as HTMLElement | null;
      const group = button?.dataset.severityFilter as SeverityGroup | undefined;
      if (!button || !group) {
        return;
      }

      const groups = Object.keys(this.severityFilters) as SeverityGroup[];
      if (event.ctrlKey || event.metaKey) {
        const alreadySolo =
          this.severityFilters[group] &&
          groups.every((other) => other === group || !this.severityFilters[other]);
        for (const other of groups) {
          this.severityFilters[other] = alreadySolo || other === group;
        }
      } else {
        this.severityFilters[group] = !this.severityFilters[group];
      }

      for (const other of groups) {
        this.filtersElement
          .querySelector(`[data-severity-filter="${other}"]`)
          ?.setAttribute("aria-pressed", String(this.severityFilters[other]));
      }

      this.render();
    });

    // The scope selector, at the row's right: the severity toggles say WHICH KIND, this says
    // WHOSE. It sits beside them rather than in a menu because narrowing to the module being
    // worked on is a per-minute gesture, not a setting.
    this.scope = new ScopeSelect(
      "problems-scope",
      () => uiT("ui.vbide.problems.scopeAria"),
      () => uiT("ui.vbide.problems.scopeNoun"),
      () => this.render(),
    );
    const problemsFilter = document.createElement("input");
    problemsFilter.id = "problems-text-filter";
    problemsFilter.type = "search";
    problemsFilter.className = "problems-text-filter";
    problemsFilter.placeholder = uiT("ui.vbide.problems.textFilterPlaceholder");
    problemsFilter.setAttribute("aria-label", uiT("ui.vbide.problems.textFilterAria"));
    problemsFilter.addEventListener("input", () => {
      this.filterText = problemsFilter.value.trim().toLowerCase();
      this.render();
    });
    problemsFilter.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Escape" && problemsFilter.value.length > 0) {
        event.preventDefault();
        problemsFilter.value = "";
        this.filterText = "";
        this.render();
      } else if (event.key === "ArrowDown") {
        const first = this.listElement.querySelector<HTMLElement>(".row[data-line]");
        if (first) {
          event.preventDefault();
          first.focus();
        }
      }
    });
    const refreshBtn = document.createElement("button");
    refreshBtn.id = "problems-refresh";
    refreshBtn.type = "button";
    refreshBtn.dataset.sf = sf("xl-icon-btn");
    refreshBtn.title = uiT("ui.vbide.problems.reanalyse");
    refreshBtn.setAttribute("aria-label", uiT("ui.vbide.problems.reanalyse"));
    refreshBtn.innerHTML = '<span class="codicon codicon-refresh" aria-hidden="true"></span>';
    refreshBtn.addEventListener("click", () => {
      this.handlers.reanalyse();
    });
    this.refreshButton = refreshBtn;
    this.filtersElement.append(problemsFilter, this.scope.element, refreshBtn);

    this.listElement.addEventListener("click", (event) => {
      const row = (event.target as HTMLElement).closest("[data-line]") as HTMLElement | null;
      this.goTo(row);
    });

    this.listElement.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest("[data-line]") as HTMLElement | null;
      if (!row) {
        return;
      }

      event.preventDefault();
      const message = row.querySelector(".message")?.textContent ?? "";

      /*
       * A PROBLEMS row carries its finding's code, and the code is what earns the extra items:
       * the locals and watch panels share this list element, and their rows get the plain menu.
       *
       * Two scopes on purpose, named so the difference is legible in the menu itself: the inline
       * suppression is a comment that travels with the code, the machine-wide switch is this
       * user's settings file. The third item opens the dialog focused on the rule, for reading
       * what the rule IS before deciding which of the two to reach for.
       */
      const code = row.dataset.code ?? "";
      const module = row.dataset.moduleName ?? "";
      const line = Number(row.dataset.line ?? "0");
      const column = Number(row.dataset.column ?? "1");
      const project = row.dataset.project || null;
      const face = row.dataset.face || undefined;
      const at = { x: event.clientX, y: event.clientY };

      // The fixes are asked of the host, so the menu opens an answer later. A press or a key in
      // that time means the developer has gone on to something else, and a menu arriving at the
      // old point would land under whatever they pressed next.
      const asked = ++this.problemMenuAsked;
      const movedOn = (): void => {
        this.problemMenuAsked++;
      };
      document.addEventListener("pointerdown", movedOn, { capture: true, once: true });
      document.addEventListener("keydown", movedOn, { capture: true, once: true });

      void (async () => {
        try {
          const formattedFinding = `${module} (${line}, ${column})${code ? ` [${code}]` : ""}: ${message}`;
          const items: ContextMenuItem[] = [
            { label: uiT("ui.vbide.common.goTo"), run: () => this.goTo(row) },
            {
              label: uiT("ui.vbide.problems.copyMessage"),
              run: () => {
                void navigator.clipboard?.writeText(message).catch(() => {});
              },
            },
            {
              label: uiT("ui.vbide.problems.copyFinding"),
              run: () => {
                void navigator.clipboard?.writeText(formattedFinding).catch(() => {});
              },
            },
            {
              label: uiT("ui.vbide.problems.copyAllVisible"),
              run: () => {
                const all = [...this.listElement.querySelectorAll<HTMLElement>(".row[data-line]")]
                  .map((r) => {
                    const m = r.dataset.moduleName ?? "";
                    const l = r.dataset.line ?? "1";
                    const c = r.dataset.column ?? "1";
                    const rc = r.dataset.code ?? "";
                    const msg = r.querySelector(".message")?.textContent ?? "";
                    return `${m} (${l}, ${c})${rc ? ` [${rc}]` : ""}: ${msg}`;
                  })
                  .join("\n");
                if (all) {
                  void navigator.clipboard?.writeText(all).catch(() => {});
                }
              },
            },
          ];

          if (code.length > 0 && module.length > 0 && line >= 1 && face === "pq") {
            try {
              const fixes = await this.handlers.quickFixesFor(module, project, line, column, face);
              if (fixes && fixes.length > 0) {
                items.push({});
                for (const fix of fixes) {
                  items.push({ label: fix.title, run: fix.run });
                }
              }
            } catch {
              // Omit quick fixes if lookup failed, and still show the rest of the menu.
            }
          } else if (
            code.length > 0 &&
            module.length > 0 &&
            line >= 1 &&
            face !== "pq" &&
            this.handlers.isCodeStyleRule?.(code)
          ) {
            items.push({});
            const ruleLabel = this.handlers.formatRuleLabel?.(code) ?? code;

            if (this.handlers.canFixCodeStyleRule?.(code) && this.handlers.fixCodeStyleRule) {
              items.push({
                label: uiT("ui.vbide.problems.codeStyleFixModuleMenu", { code: ruleLabel }),
                run: () => this.handlers.fixCodeStyleRule!(module, project, code),
              });
            }

            if (code !== "suppression-directive" && this.handlers.suppressCodeStyleFinding) {
              items.push({
                label: uiT("ui.vbide.problems.suppressInlineMenu", { code: ruleLabel }),
                run: () => this.handlers.suppressCodeStyleFinding!(module, project, line, code),
              });
            }

            if (this.handlers.hideCodeStyleRuleFromProblems) {
              items.push({
                label: uiT("ui.vbide.problems.codeStyleHideFromProblemsMenu", { code: ruleLabel }),
                run: () => this.handlers.hideCodeStyleRuleFromProblems!(code),
              });
            }

            if (this.handlers.openCodeStyle) {
              items.push({
                label: uiT("ui.vbide.problems.codeStyleSettingsMenu"),
                run: () => this.handlers.openCodeStyle!(code),
              });
            }
          } else if (code.length > 0 && module.length > 0 && line >= 1 && face !== "pq") {
            items.push({});

            // THE FINDING'S OWN FIXES, the ones the lightbulb offers at its squiggle, so the pane is
            // a place to fix from and not only to look from (the owner, 2026-09-05: "missing on
            // right click here too?"). Asked of the host for the finding's module, which need not
            // be the shown one. A module the page holds no text for gets the one item that goes
            // there and opens the editor's own menu, since there is nothing here to place a fix on.
            try {
              const fixes = await this.handlers.quickFixesFor(module, project, line, column, face);
              if (fixes === null) {
                items.push({
                  label: uiT("ui.vbide.problems.quickFixMenu"),
                  run: () => this.handlers.quickFixAt(module, project, line, column, face),
                });
                items.push({});
              } else if (fixes.length > 0) {
                for (const fix of fixes) {
                  items.push({ label: fix.title, run: fix.run });
                }
                items.push({});
              }
            } catch {
              // Omit quick fixes if the host/engine request failed, and still show the rest of the menu.
            }

            // CURATED, the way every menu in this product is: an entry that can never apply to this
            // finding is left out rather than shown disabled. The directive rule's own findings take
            // no suppression comment, and a rule the analyzer will not allow off has no machine-wide
            // switch to offer - the dialog's Always-on section is where that fact lives.
            const ruleLabel = this.handlers.formatRuleLabel?.(code) ?? code;

            if (this.handlers.canSuppressRule(code)) {
              items.push({
                label: uiT("ui.vbide.problems.suppressInlineMenu", { code: ruleLabel }),
                run: () => this.handlers.suppressFinding(module, project, line, code),
              });
            }

            if (this.handlers.canTurnOffRule(code)) {
              items.push({
                label: uiT("ui.vbide.problems.turnOffRuleMenu", { code: ruleLabel }),
                run: () => this.handlers.turnOffRule(code),
              });
            }

            items.push({
              label: uiT("ui.vbide.problems.analyzerRulesMenu"),
              run: () => this.handlers.openAnalysisRules(code),
            });
          }

          if (asked !== this.problemMenuAsked) {
            return;
          }

          showContextMenu(at.x, at.y, items);
        } finally {
          document.removeEventListener("pointerdown", movedOn, { capture: true });
          document.removeEventListener("keydown", movedOn, { capture: true });
        }
      })();
    });

    this.listElement.addEventListener("keydown", (event) => {
      if (event.target instanceof HTMLButtonElement) {
        return;
      }
      const active =
        document.activeElement instanceof HTMLElement &&
        this.listElement.contains(document.activeElement)
          ? document.activeElement.closest<HTMLElement>(".row[data-line]")
          : null;
      if (event.key === "Escape") {
        event.preventDefault();
        handlers.focusEditor?.();
        return;
      }
      if (
        (event.ctrlKey || event.metaKey) &&
        event.key.toLowerCase() === "c" &&
        active &&
        !window.getSelection()?.toString().length
      ) {
        const m = active.dataset.moduleName ?? "";
        const l = active.dataset.line ?? "1";
        const c = active.dataset.column ?? "1";
        const rc = active.dataset.code ?? "";
        const msg = active.querySelector(".message")?.textContent ?? "";
        event.preventDefault();
        void navigator.clipboard
          ?.writeText(`${m} (${l}, ${c})${rc ? ` [${rc}]` : ""}: ${msg}`)
          .catch(() => {});
        return;
      }
      if (event.key === "Home" || event.key === "End") {
        const rows = [...this.listElement.querySelectorAll<HTMLElement>(".row[data-line]")];
        if (rows.length > 0) {
          event.preventDefault();
          (event.key === "Home" ? rows[0] : rows[rows.length - 1])?.focus();
        }
        return;
      }
      if (event.key === "ArrowDown") {
        const next = active ? active.nextElementSibling : this.listElement.firstElementChild;
        if (next instanceof HTMLElement && next.dataset.line) {
          event.preventDefault();
          next.focus();
        }
        return;
      }
      if (event.key === "ArrowUp") {
        let prev: Element | null = active ? active.previousElementSibling : null;
        if (!active) {
          const rows = this.listElement.querySelectorAll<HTMLElement>(".row[data-line]");
          prev = rows[rows.length - 1] ?? null;
        }
        if (prev instanceof HTMLElement && prev.dataset.line) {
          event.preventDefault();
          prev.focus();
        }
        return;
      }
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        this.goTo(document.activeElement as HTMLElement | null);
      }
    });
  }

  onActiveModuleChanged(module: string | null, project: string | null, face: string | null): void {
    this.activeModuleName = module;
    this.activeModuleProject = project;
    this.activeModuleFace = face;
    this.scope.setCurrent(this.currentScope());
    this.render();
  }

  onProjectsChanged(): void {
    this.projectsRevision += 1;
    // The problems scope offers every open file, so it follows the tree: a file opening or
    // closing changes what there is to narrow to, with or without a finding in it.
    this.render();
  }

  /** Migrates active scope filter and standing findings when a project is saved under a new name. */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }

    let movedFindings = false;
    const renameList = (items: ShellFinding[]): ShellFinding[] =>
      items.map((finding) => {
        if ((finding.project ?? "").toLowerCase() === oldLow) {
          movedFindings = true;
          return { ...finding, project: nextTrimmed };
        }
        return finding;
      });
    this.vbaFindings = renameList(this.vbaFindings);
    this.pqFindings = renameList(this.pqFindings);
    this.codeStyleFindings = renameList(this.codeStyleFindings);
    if (movedFindings) {
      this.findings = this.mergedFindings();
      this.findingsRevision += 1;
    }
    if (this.activeModuleProject && this.activeModuleProject.toLowerCase() === oldLow) {
      this.activeModuleProject = nextTrimmed;
    }
    this.scope.renameProject(oldProject, newProject);
    this.cachedScopesKey = null;
    this.lastPanelKey = null;
    this.render();
  }

  /** Replaces the VBA host findings, merging with live Power Query M diagnostics. */
  setFindings(findings: ShellFinding[]): void {
    this.vbaFindings = findings;
    this.applyMergedFindings();
  }

  /** Replaces the live Power Query M diagnostics, merging with VBA host findings. */
  setPowerQueryFindings(findings: ShellFinding[]): void {
    this.pqFindings = findings;
    this.applyMergedFindings();
  }

  /** Replaces the live Code Style info diagnostics, merging with analyzer and Power Query findings (#673). */
  setCodeStyleFindings(findings: ShellFinding[]): void {
    this.codeStyleFindings = findings;
    this.applyMergedFindings();
  }

  /** Updates engine availability status so Problems never mistakes an offline engine for clean code (#567, #576). */
  setAnalysisStatus(status: AnalysisStatus, detail?: string): void {
    const normalizedDetail = status === "unavailable" && detail?.trim() ? detail.trim() : null;
    if (this.analysisStatus === status && this.analysisStatusDetail === normalizedDetail) {
      return;
    }
    this.analysisStatus = status;
    this.analysisStatusDetail = normalizedDetail;
    this.render();
  }

  refreshLocalization(): void {
    const problemsFilter =
      this.filtersElement.querySelector<HTMLInputElement>("#problems-text-filter");
    if (problemsFilter) {
      problemsFilter.placeholder = uiT("ui.vbide.problems.textFilterPlaceholder");
      problemsFilter.setAttribute("aria-label", uiT("ui.vbide.problems.textFilterAria"));
    }
    this.refreshButton.title = uiT("ui.vbide.problems.reanalyse");
    this.refreshButton.setAttribute("aria-label", uiT("ui.vbide.problems.reanalyse"));
    this.cachedScopesKey = null;
    this.lastPanelKey = null;
    this.render();
  }

  private mergedFindings(): ShellFinding[] {
    if (this.pqFindings.length === 0 && this.codeStyleFindings.length === 0) {
      return this.vbaFindings;
    }
    return [...this.vbaFindings, ...this.pqFindings, ...this.codeStyleFindings];
  }

  private applyMergedFindings(): void {
    const merged = this.mergedFindings();
    if (findingsEqual(this.findings, merged)) {
      return;
    }
    this.findings = merged;
    this.findingsRevision += 1;
    this.render();
  }

  private goTo(row: HTMLElement | null): void {
    if (!row?.dataset.line) {
      return;
    }
    this.handlers.navigate(
      row.dataset.moduleName ?? "",
      Number(row.dataset.line),
      Number(row.dataset.column ?? "1"),
      false,
      row.dataset.project || undefined,
      row.dataset.face || undefined,
    );
  }

  private scopeKeyOf(
    project: string | null | undefined,
    module: string,
    face?: string | null,
  ): string {
    return face === "pq"
      ? `pq\0${problemCountKey(project, module)}`
      : problemCountKey(project, module);
  }

  private currentScope(): { key: string; name: string; file: string } | null {
    if (!this.activeModuleName) {
      return null;
    }
    return {
      key: this.scopeKeyOf(this.activeModuleProject, this.activeModuleName, this.activeModuleFace),
      name:
        this.activeModuleFace === "pq" ? `${this.activeModuleName} [PQ]` : this.activeModuleName,
      file: this.activeModuleProject ?? "",
    };
  }

  render(): void {
    // The scope selector's own list, rebuilt from the findings and open projects only when
    // either revision (or the UI language) moved. Settled BEFORE the render key is taken,
    // because a scope whose module or file has gone falls back to All in here and the key
    // must carry what paints.
    const lang = getActiveUiLanguage();
    const collator = getLocaleCollator();
    const homeOf = (finding: ShellFinding) =>
      this.scopeKeyOf(finding.project ?? null, finding.module, finding.face);
    const current = this.currentScope();

    const scopesRevKey = `${this.findingsRevision}:${this.projectsRevision}:${lang}`;
    if (scopesRevKey !== this.cachedScopesKey) {
      this.cachedScopesKey = scopesRevKey;
      const scopes = new Map<string, ScopeEntry>();
      const fileCounts = new Map<string, { name: string; count: number }>();
      for (const finding of this.findings) {
        const home = homeOf(finding);
        const file = finding.project ?? "";
        const already = scopes.get(home);
        if (already) {
          already.count++;
        } else {
          const displayName = finding.face === "pq" ? `${finding.module} [PQ]` : finding.module;
          scopes.set(home, { key: home, name: displayName, file, count: 1 });
        }

        const holding = fileCounts.get(file.toLowerCase());
        if (holding) {
          holding.count++;
        } else {
          fileCounts.set(file.toLowerCase(), { name: file, count: 1 });
        }
      }

      // EVERY OPEN FILE AND EVERY MODULE IN IT IS OFFERED, not only the ones with findings.
      for (const project of this.handlers.getProjects()) {
        if (!project.name) {
          continue;
        }

        if (!fileCounts.has(project.name.toLowerCase())) {
          fileCounts.set(project.name.toLowerCase(), { name: project.name, count: 0 });
        }

        for (const component of project.components) {
          const home = problemCountKey(project.name, component.name);
          if (!scopes.has(home)) {
            scopes.set(home, { key: home, name: component.name, file: project.name, count: 0 });
          }
        }
      }

      this.scope.setEntries(
        [...scopes.values()].sort(
          (a, b) => collator.compare(a.file, b.file) || collator.compare(a.name, b.name),
        ),
        current,
        [...fileCounts.values()].sort((a, b) => collator.compare(a.name, b.name)),
      );
    }

    const hidden = this.listElement.hidden;
    const key = JSON.stringify([
      lang,
      this.findingsRevision,
      this.projectsRevision,
      this.analysisStatus,
      this.analysisStatusDetail ?? "",
      this.activeModuleProject ?? "",
      this.severityFilters,
      this.filterText,
      this.scope.stateKey(),
      this.scope.scopeKind() === "current" ? (current?.key ?? "") : "",
      hidden,
    ]);
    if (key === this.lastPanelKey) {
      return;
    }
    this.lastPanelKey = key;

    // Everything the scope admits. The severity toggles count within it - "2 Errors" beside a
    // list scoped to one module means two in that module, or the number and the list would
    // contradict each other - while the tree badges and the squiggles keep the full picture.
    const inScope = this.findings.filter((finding) =>
      this.scope.admits(homeOf(finding), finding.project ?? ""),
    );

    // A filtered-out severity still says how many it is hiding, which is what makes toggling it
    // back on an informed act.
    const totals: Record<SeverityGroup, number> = { errors: 0, warnings: 0, messages: 0 };
    for (const finding of inScope) {
      totals[severityGroup(finding.severity)]++;
    }

    for (const button of this.filtersElement.querySelectorAll<HTMLElement>(
      "[data-severity-filter]",
    )) {
      const group = button.dataset.severityFilter as SeverityGroup;
      const label = button.querySelector(".filter-count");
      if (label) {
        const n = totals[group];
        label.textContent =
          group === "errors"
            ? n === 1
              ? uiT("ui.vbide.problems.errorOne")
              : uiT("ui.vbide.problems.errorMany", { count: n })
            : group === "warnings"
              ? n === 1
                ? uiT("ui.vbide.problems.warningOne")
                : uiT("ui.vbide.problems.warningMany", { count: n })
              : n === 1
                ? uiT("ui.vbide.problems.messageOne")
                : uiT("ui.vbide.problems.messageMany", { count: n });
      }
    }

    const needle = this.filterText;
    const visible = inScope.filter((finding) => {
      if (!this.severityFilters[severityGroup(finding.severity)]) {
        return false;
      }
      if (!needle) {
        return true;
      }
      return (
        finding.message.toLowerCase().includes(needle) ||
        finding.module.toLowerCase().includes(needle) ||
        (finding.code ?? "").toLowerCase().includes(needle)
      );
    });

    // THE TAB WEARS THE NUMBER the list is showing: what the scope admits and the toggles let
    // through, summed - so a pane folded away still says how much is waiting in it, and the
    // number agrees with the rows a click would reveal (the owner, 2026-09-05).
    this.handlers.setTabBadge(visible.length, highestProblemBadgeType(visible));

    // Ambient status-bar error/warning summary across all findings so issues stay visible even
    // when the bottom dock is collapsed.
    let allErrors = 0;
    let allWarnings = 0;
    for (const f of this.findings) {
      const grp = severityGroup(f.severity);
      if (grp === "errors") {
        allErrors++;
      } else if (grp === "warnings") {
        allWarnings++;
      }
    }
    this.statusProblems.hidden = allErrors === 0 && allWarnings === 0;
    this.statusProblems.innerHTML =
      `<span class="codicon codicon-error" aria-hidden="true"></span>${allErrors}` +
      ` <span class="codicon codicon-warning" aria-hidden="true"></span>${allWarnings}`;
    const summaryLabel = uiT("ui.vbide.status.errorsWarnings", {
      errors: uiTPlural(
        "ui.vbide.status.errorCountOne",
        "ui.vbide.status.errorCountMany",
        allErrors,
      ),
      warnings: uiTPlural(
        "ui.vbide.status.warningCountOne",
        "ui.vbide.status.warningCountMany",
        allWarnings,
      ),
    });
    this.statusProblems.setAttribute("aria-label", summaryLabel);
    this.statusProblems.title = uiT("ui.vbide.status.errorsWarningsTitle", {
      summary: summaryLabel,
    });

    if (hidden) {
      this.publishProblemCounts();
      return;
    }

    const scrollTop = this.listElement.scrollTop;
    const activeRow =
      document.activeElement instanceof HTMLElement &&
      this.listElement.contains(document.activeElement)
        ? document.activeElement.closest<HTMLElement>(".row[data-line]")
        : null;
    const focusedProblem = activeRow
      ? {
          project: activeRow.dataset.project ?? "",
          moduleName: activeRow.dataset.moduleName ?? "",
          line: activeRow.dataset.line ?? "",
          column: activeRow.dataset.column ?? "",
          code: activeRow.dataset.code ?? "",
          face: activeRow.dataset.face ?? "",
        }
      : null;

    // Worst first, then by where they are, so the order does not depend on which module the
    // engine happened to analyse first. Severities the developer pressed out stay out of the
    // list; every other surface - badges, squiggles, tree - keeps the full picture.
    const sorted = visible.sort(
      (a, b) =>
        SEVERITY_RANK[a.severity] - SEVERITY_RANK[b.severity] ||
        collator.compare(a.module, b.module) ||
        a.line - b.line ||
        a.column - b.column,
    );

    if (sorted.length === 0) {
      if (inScope.length > 0) {
        const banner = this.analysisStatusBanner(true);
        if (banner) {
          this.listElement.replaceChildren(banner, this.emptyPanel(inScope.length));
        } else {
          this.listElement.replaceChildren(this.emptyPanel(inScope.length));
        }
      } else {
        this.listElement.replaceChildren(this.emptyPanel(inScope.length));
      }
      this.publishProblemCounts();
      return;
    }

    // A module name findings know from more than one project names its project in each row,
    // the way the tabs do; a unique name stays bare.
    const findingHomes = new Map<string, Set<string>>();
    for (const finding of this.findings) {
      const lower = finding.module.toLowerCase();
      let homes = findingHomes.get(lower);
      if (!homes) {
        homes = new Set();
        findingHomes.set(lower, homes);
      }
      homes.add((finding.project ?? "").toLowerCase());
    }

    // A LIST NOBODY CAN READ IS NOT WORTH BUILDING. One malformed `End Function` in a
    // 7,200-procedure module has the analyzer report every later procedure as declared inside
    // one, and the pane then built a row per finding: 36,005 nodes and a 283,239px list, at
    // 182ms of layout, on every publish (measured 2026-08-21). Nobody scrolls seven thousand
    // rows - they narrow the scope, which the two selects above are for - so the pane draws
    // the worst of them and says plainly how many it is not drawing.
    const drawn = sorted.slice(0, PROBLEMS_DRAWN_AT_MOST);
    const fragment = document.createDocumentFragment();

    // Keep the offline/restarting notice and Retry Analysis action visible even when stale rows
    // from an earlier pass are still on screen (#576).
    const statusBanner = this.analysisStatusBanner(true);
    if (statusBanner) {
      fragment.appendChild(statusBanner);
    }

    for (const finding of drawn) {
      const collides = (findingHomes.get(finding.module.toLowerCase())?.size ?? 0) > 1;

      const row = document.createElement("div");
      row.className = `row ${finding.severity}`;
      row.setAttribute("role", "listitem");
      row.tabIndex = 0;
      row.dataset.moduleName = finding.module;
      row.dataset.line = String(finding.line);
      row.dataset.column = String(finding.column);
      row.dataset.project = finding.project ?? "";
      row.dataset.code = finding.code ?? "";
      row.dataset.face = finding.face ?? "";

      // The severity is carried by a glyph and by the text, never by colour alone.
      const mark = document.createElement("span");
      mark.className = "mark";
      mark.textContent = SEVERITY_MARK[finding.severity];
      const severityAriaKey =
        finding.severity === "error"
          ? "ui.vbide.monaco.error"
          : finding.severity === "warning"
            ? "ui.vbide.monaco.warning"
            : "ui.vbide.monaco.info";
      mark.setAttribute("aria-label", uiT(severityAriaKey));

      const body = document.createElement("div");
      body.className = "body";

      const message = document.createElement("div");
      message.className = "message";
      message.textContent = finding.message;

      const where = document.createElement("div");
      where.className = "where";
      where.textContent =
        `${finding.module}` +
        (finding.face === "pq" ? " [PQ]" : "") +
        (collides && finding.project ? ` (${finding.project})` : "") +
        ` (${finding.line}, ${finding.column})` +
        (finding.code ? `   ${finding.code}` : "");

      body.append(message, where);
      row.append(mark, body);
      fragment.appendChild(row);
    }

    if (sorted.length > drawn.length) {
      const more = document.createElement("div");
      more.className = "panel-more";
      more.dataset.sf = sf("xl-panel-more");
      more.textContent = uiT("ui.vbide.shell.problemsOverflow", {
        total: formatLocaleNumber(sorted.length),
        shown: formatLocaleNumber(drawn.length),
      });
      fragment.appendChild(more);
    }

    this.listElement.replaceChildren(fragment);
    if (scrollTop !== 0) {
      this.listElement.scrollTop = scrollTop;
    }
    if (focusedProblem) {
      const target = [...this.listElement.querySelectorAll<HTMLElement>(".row[data-line]")].find(
        (el) =>
          (el.dataset.project ?? "") === focusedProblem.project &&
          (el.dataset.moduleName ?? "") === focusedProblem.moduleName &&
          (el.dataset.line ?? "") === focusedProblem.line &&
          (el.dataset.column ?? "") === focusedProblem.column &&
          (el.dataset.code ?? "") === focusedProblem.code &&
          (el.dataset.face ?? "") === focusedProblem.face,
      );
      target?.focus({ preventScroll: true });
    }

    this.publishProblemCounts();
  }

  /**
   * Builds the engine lifecycle notice (and Retry Analysis button when unavailable) for both the
   * empty state and the top of a stale findings list (#567, #576).
   */
  private analysisStatusBanner(banner: boolean): HTMLElement | null {
    if (this.analysisStatus === "starting" || this.analysisStatus === "restarting") {
      return createPanelEmpty(
        uiT(
          this.analysisStatus === "restarting"
            ? "ui.vbide.problems.engineRestarting"
            : "ui.vbide.problems.engineStarting",
        ),
        undefined,
        { banner },
      );
    }
    if (this.analysisStatus === "unavailable") {
      const base = uiT("ui.vbide.problems.engineUnavailable");
      const message = this.analysisStatusDetail ? `${base} (${this.analysisStatusDetail})` : base;
      return createPanelEmpty(
        message,
        {
          label: uiT("ui.vbide.problems.retryAnalysis"),
          onClick: () => this.handlers.reanalyse(),
        },
        { banner },
      );
    }
    return null;
  }

  /**
   * What the list says when it has no rows to show. An empty pane with no cause reads as a
   * broken pane, and each of the three ways to arrive here has a different answer: nothing is
   * wrong anywhere, nothing is wrong HERE while something is wrong elsewhere, or the severity
   * toggles are holding everything back. The scoped case carries its own way out.
   */
  private emptyPanel(inScope: number): HTMLElement {
    if (inScope > 0) {
      const byText = this.filterText.trim().length > 0;
      const message = byText
        ? inScope === 1
          ? uiT("ui.vbide.problems.emptyHiddenByTextOne")
          : uiT("ui.vbide.problems.emptyHiddenByTextMany", { count: inScope })
        : inScope === 1
          ? uiT("ui.vbide.problems.emptyHiddenBySeverityOne")
          : uiT("ui.vbide.problems.emptyHiddenBySeverityMany", { count: inScope });
      return createPanelEmpty(message, {
        label: uiT("ui.vbide.problems.clearFilters"),
        onClick: () => {
          this.filterText = "";
          const input =
            this.filtersElement.querySelector<HTMLInputElement>("#problems-text-filter");
          if (input) {
            input.value = "";
          }
          for (const group of Object.keys(this.severityFilters) as SeverityGroup[]) {
            this.severityFilters[group] = true;
            this.filtersElement
              .querySelector(`[data-severity-filter="${group}"]`)
              ?.setAttribute("aria-pressed", "true");
          }
          this.render();
        },
      });
    }

    const statusNotice = this.analysisStatusBanner(false);
    if (statusNotice) {
      return statusNotice;
    }

    const projects = this.handlers.getProjects();
    const ignoredProjectByName = (name: string | null | undefined): ExplorerProject | undefined => {
      if (!name) {
        return undefined;
      }
      const lower = name.toLowerCase();
      return projects.find(
        (project) => project.ignored === true && project.name.toLowerCase() === lower,
      );
    };

    // Unscoped and nothing in scope: check whether every open unlocked project (or the active
    // project when nothing else has findings) is ignored before claiming the workspace is clean (#567).
    if (this.scope.showsEverything()) {
      const unlocked = projects.filter((project) => !project.locked);
      if (unlocked.length > 0 && unlocked.every((project) => project.ignored === true)) {
        const activeIgnored = ignoredProjectByName(this.activeModuleProject);
        if (unlocked.length === 1) {
          const sole = unlocked[0]!;
          return createPanelEmpty(uiT("ui.vbide.problems.projectIgnored", { project: sole.name }), {
            label: uiT("ui.vbide.explorer.stopIgnoringProject"),
            onClick: () => this.handlers.unignoreProject(sole.name),
          });
        }
        return createPanelEmpty(
          uiT("ui.vbide.problems.allProjectsIgnored"),
          activeIgnored
            ? {
                label: uiT("ui.vbide.explorer.stopIgnoringProject"),
                onClick: () => this.handlers.unignoreProject(activeIgnored.name),
              }
            : undefined,
        );
      }

      const activeIgnored = ignoredProjectByName(this.activeModuleProject);
      if (activeIgnored && this.findings.length === 0) {
        return createPanelEmpty(
          uiT("ui.vbide.problems.projectIgnored", { project: activeIgnored.name }),
          {
            label: uiT("ui.vbide.explorer.stopIgnoringProject"),
            onClick: () => this.handlers.unignoreProject(activeIgnored.name),
          },
        );
      }

      return createPanelEmpty(uiT("ui.vbide.problems.emptyNoneFound"));
    }

    const scopedIgnored = ignoredProjectByName(this.scope.scopeFile());
    if (scopedIgnored) {
      return createPanelEmpty(
        uiT("ui.vbide.problems.projectIgnored", { project: scopedIgnored.name }),
        {
          label: uiT("ui.vbide.explorer.stopIgnoringProject"),
          onClick: () => this.handlers.unignoreProject(scopedIgnored.name),
        },
      );
    }

    const where = this.scope.scopeName();
    const elsewhere = this.findings.length;
    const message =
      (where
        ? uiT("ui.vbide.problems.emptyInWhere", { where })
        : uiT("ui.vbide.shell.emptyTitle")) +
      (elsewhere > 0 ? ` ${uiT("ui.vbide.problems.elsewhere", { count: elsewhere })}` : "");

    return createPanelEmpty(message, {
      label: uiT("ui.vbide.problems.showAll"),
      onClick: () => {
        this.scope.reset();
        this.render();
      },
    });
  }

  /**
   * Counts per component change with the findings, so the tree follows them. Filed by
   * (project, module), because a count belongs to one project's module and a shared name
   * must not pool them. The tab badges are the workspace's, fed the same findings - and all
   * of them count the WHOLE workspace, whatever the panel's scope is showing.
   */
  private publishProblemCounts(): void {
    const counts = new Map<string, ProblemBadgeSummary>();
    for (const finding of this.findings) {
      // Power Query diagnostics are rendered directly from PowerQueryStore on PQ rows;
      // excluding them here prevents polluting a same-named VBA module in Explorer.
      if (finding.face === "pq") {
        continue;
      }
      const key = problemCountKey(finding.project ?? null, finding.module);
      const sev = badgeTypeForSeverity(finding.severity);
      const prev = counts.get(key);
      counts.set(key, {
        count: (prev?.count ?? 0) + 1,
        badgeType: mergeProblemBadgeType(prev?.badgeType, sev),
      });
    }

    this.handlers.setExplorerProblemCounts(counts);
  }
}
