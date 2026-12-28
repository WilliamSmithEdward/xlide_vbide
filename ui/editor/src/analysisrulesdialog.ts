/*
 * The analyzer rules dialog: every rule the bundled analyzer ships, with the severity moves it
 * permits, saved FOR THIS MACHINE the moment a tick changes.
 *
 * The list is fetched from the host, which reads it from the engine, which enumerates the
 * analyzer actually running - never a list written down here, so a rule added upstream appears
 * the day the engine is rebuilt. The ticks are guarded by the analyzer's own rules: a warning or
 * information rule can be turned off; a rule whose default is error can at most be reported as a
 * warning, and only where the analyzer marks that safe - most error rules mirror a VBE compile
 * failure and render fixed, with the reason on the row.
 *
 * This is machine policy, persisted in user-space settings.json. One finding at one line is the
 * inline directives' job - those travel with the code, and the problems pane and lightbulb offer
 * them beside the machine-wide switch this dialog owns.
 */

import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import { isImeComposing, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import type { HostAnalysisRule, HostAnalysisRules } from "./bridge.js";

interface RulesAccess {
  fetch(): Promise<HostAnalysisRules | null>;
  /** off | warning | error | information | default (clears the override). */
  set(code: string, severity: string): void;
}

/**
 * Opens the dialog. One at a time: opening while open focuses the one that exists. `focusCode`
 * scrolls to and highlights one rule, for the problems pane's "Analyzer Rules..." on a finding.
 */
export function openAnalysisRulesDialog(
  access: RulesAccess,
  closed: () => void,
  focusCode?: string,
): void {
  if (focusExistingModal("analysis-rules-backdrop", "#analysis-rules-card input")) {
    return;
  }

  const { card, dismiss } = openModal({
    backdropId: "analysis-rules-backdrop",
    cardId: "analysis-rules-card",
    label: uiT("ui.vbide.rules.title"),
    closed,
  });

  const head = document.createElement("div");
  head.id = "analysis-rules-head";
  head.className = "modal-head";

  const title = document.createElement("span");
  title.textContent = uiT("ui.vbide.rules.title");

  const close = createModalCloseButton({
    id: "analysis-rules-close",
    ariaLabel: uiT("ui.vbide.settings.closeEsc"),
    onClose: dismiss,
  });

  head.append(title, close);
  card.appendChild(head);

  // Where these choices live, said plainly: the one fact that separates this dialog from the
  // inline directives sitting two menu items away.
  const scope = document.createElement("div");
  scope.className = "analysis-rules-scope";
  scope.textContent = uiT("ui.vbide.rules.scope");
  card.appendChild(scope);

  const filterBar = document.createElement("div");
  filterBar.className = "analysis-rules-toolbar";

  const search = document.createElement("input");
  search.type = "search";
  search.id = "analysis-rules-search";
  search.placeholder = uiT("ui.vbide.rules.searchPlaceholder");
  search.dataset.escapeClear = "true";
  search.setAttribute("aria-label", uiT("ui.vbide.rules.searchPlaceholder"));

  const modifiedBtn = document.createElement("button");
  modifiedBtn.type = "button";
  modifiedBtn.className = "analysis-rules-btn";
  modifiedBtn.setAttribute("aria-pressed", "false");
  modifiedBtn.textContent = uiT("ui.vbide.rules.modifiedOnly", { count: 0 });

  const resetBtn = document.createElement("button");
  resetBtn.type = "button";
  resetBtn.className = "analysis-rules-btn";
  resetBtn.textContent = uiT("ui.vbide.rules.resetOverrides");
  resetBtn.disabled = true;

  filterBar.append(search, modifiedBtn, resetBtn);
  card.appendChild(filterBar);

  let modifiedOnly = false;
  const syncOverrideButtons = (): void => {
    const count = overrides.size;
    modifiedBtn.textContent = uiT("ui.vbide.rules.modifiedOnly", { count });
    modifiedBtn.setAttribute("aria-pressed", String(modifiedOnly));
    resetBtn.disabled = count === 0;
  };

  const body = document.createElement("div");
  body.id = "analysis-rules-body";
  body.textContent = uiT("ui.vbide.rules.loading");
  card.appendChild(body);

  let catalog: HostAnalysisRule[] = [];
  // The standing overrides, kept current OPTIMISTICALLY as ticks change: the host validates and
  // persists, and its notice reports the outcome; the next open re-reads the truth.
  const overrides = new Map<string, string>();

  const SEVERITY_LABEL_KEYS: Readonly<Record<string, string>> = {
    error: "ui.vbide.rules.severity.error",
    warning: "ui.vbide.rules.severity.warning",
    information: "ui.vbide.rules.severity.information",
    hint: "ui.vbide.rules.severity.hint",
    off: "ui.vbide.rules.severity.off",
  };
  const CATEGORY_LABEL_KEYS: Readonly<Record<string, string>> = {
    syntax: "ui.vbide.rules.category.syntax",
    declaration: "ui.vbide.rules.category.declaration",
    "module-kind": "ui.vbide.rules.category.moduleKind",
    "project-symbol": "ui.vbide.rules.category.projectSymbol",
    semantic: "ui.vbide.rules.category.semantic",
    style: "ui.vbide.rules.category.style",
  };
  const localizeSeverity = (severity: string): string => {
    const key = SEVERITY_LABEL_KEYS[severity.toLowerCase()];
    return key ? uiT(key) : severity;
  };
  const localizeCategory = (category: string): string => {
    const key = CATEGORY_LABEL_KEYS[category.toLowerCase()];
    return key ? uiT(key) : category;
  };

  const rowFor = (rule: HostAnalysisRule): HTMLElement => {
    const row = document.createElement("div");
    row.className = "settings-row analysis-rule-row";
    row.dataset.code = rule.code;

    const text = document.createElement("div");
    text.className = "settings-text";

    const label = document.createElement("label");
    label.className = "settings-label";
    label.textContent = rule.title;
    label.htmlFor = `analysis-rule-${rule.code}`;

    const description = document.createElement("div");
    description.className = "settings-description";
    description.textContent = uiT("ui.vbide.rules.ruleMeta", {
      code: rule.code,
      category: localizeCategory(rule.category),
      severity: localizeSeverity(rule.defaultSeverity),
    });

    text.append(label, description);
    row.appendChild(text);

    const canTurnOff = rule.allowed.includes("off");
    const canDowngrade = rule.defaultSeverity === "error" && rule.allowed.includes("warning");

    /*
     * ONE right-hand container per row, whatever it holds. The row is flex space-between, so
     * three loose children - text, a label, a checkbox - spread into three ragged columns, which
     * is exactly what the first build looked like. Two children pin the text left and the
     * control right, and the checkboxes land on one shared edge whether or not a label sits
     * beside them.
     */
    const control = document.createElement("div");
    control.className = "analysis-rule-control";
    row.appendChild(control);

    if (canTurnOff) {
      const tick = document.createElement("input");
      tick.type = "checkbox";
      tick.id = `analysis-rule-${rule.code}`;
      tick.checked = overrides.get(rule.code) !== "off";
      tick.title = uiT("ui.vbide.rules.untickedTooltip");
      tick.addEventListener("change", () => {
        if (tick.checked) {
          overrides.delete(rule.code);
        } else {
          overrides.set(rule.code, "off");
        }
        access.set(rule.code, tick.checked ? "default" : "off");
        syncOverrideButtons();
      });
      control.appendChild(tick);
    } else if (canDowngrade) {
      const tick = document.createElement("input");
      tick.type = "checkbox";
      tick.id = `analysis-rule-${rule.code}`;
      tick.checked = overrides.get(rule.code) === "warning";
      tick.title = uiT("ui.vbide.rules.tickedWarningTooltip");
      tick.addEventListener("change", () => {
        if (tick.checked) {
          overrides.set(rule.code, "warning");
        } else {
          overrides.delete(rule.code);
        }
        access.set(rule.code, tick.checked ? "warning" : "default");
        syncOverrideButtons();
      });
      const asWarning = document.createElement("label");
      asWarning.className = "analysis-rule-hint";
      asWarning.textContent = uiT("ui.vbide.rules.asWarning");
      asWarning.htmlFor = tick.id;
      control.append(asWarning, tick);
    }
    // A rule that permits nothing gets NO control at all: those live together in the
    // "Always on" section at the bottom, whose heading says why once instead of 99 times.

    return row;
  };

  let loaded = false;
  let pendingFocus = focusCode;

  const draw = (): void => {
    syncOverrideButtons();
    if (!loaded) {
      return;
    }
    const wanted = search.value.trim().toLowerCase();

    const shown = catalog.filter((rule) => {
      if (modifiedOnly && !overrides.has(rule.code)) {
        return false;
      }
      return (
        wanted.length === 0 ||
        rule.code.toLowerCase().includes(wanted) ||
        rule.title.toLowerCase().includes(wanted) ||
        rule.category.toLowerCase().includes(wanted) ||
        localizeCategory(rule.category).toLowerCase().includes(wanted) ||
        localizeSeverity(rule.defaultSeverity).toLowerCase().includes(wanted)
      );
    });

    if (shown.length === 0) {
      const empty = document.createElement("div");
      empty.className = "settings-description";
      empty.textContent =
        catalog.length === 0
          ? uiT("ui.vbide.rules.engineNotRunning")
          : modifiedOnly && overrides.size === 0
            ? uiT("ui.vbide.rules.noModified")
            : uiT("ui.vbide.rules.noMatches", { query: search.value.trim() });
      body.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();

    /*
     * THE ADJUSTABLE RULES FIRST, grouped by category; everything the analyzer permits no
     * override on gathers into one "Always on" section at the bottom (the owner, 2026-08-27).
     * Ninety-nine of the 122 rules are fixed - interleaved, they buried the twenty-three a
     * person can actually change, and every one of them repeated the same badge.
     */
    const adjustable = shown.filter((rule) => rule.allowed.length > 0);
    const fixed = shown.filter((rule) => rule.allowed.length === 0);

    let category = "";
    for (const rule of adjustable) {
      if (rule.category !== category) {
        category = rule.category;
        const heading = document.createElement("div");
        heading.className = "analysis-rules-category";
        heading.textContent = localizeCategory(category);
        fragment.appendChild(heading);
      }

      fragment.appendChild(rowFor(rule));
    }

    if (fixed.length > 0) {
      const heading = document.createElement("div");
      heading.className = "analysis-rules-category analysis-rules-always-on";
      heading.textContent = uiT("ui.vbide.rules.alwaysOn");
      fragment.appendChild(heading);

      const why = document.createElement("div");
      why.className = "settings-description";
      why.textContent = uiT("ui.vbide.rules.alwaysOnWhy");
      fragment.appendChild(why);

      for (const rule of fixed) {
        fragment.appendChild(rowFor(rule));
      }
    }

    body.replaceChildren(fragment);

    if (pendingFocus !== undefined && wanted.length === 0) {
      const target = body.querySelector<HTMLElement>(`[data-code="${CSS.escape(pendingFocus)}"]`);
      if (target) {
        pendingFocus = undefined;
        target.classList.add("analysis-rule-focused");
        target.scrollIntoView({ block: "center" });
      }
    }
  };

  search.addEventListener("input", draw);
  search.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape" && search.value.length > 0) {
      event.preventDefault();
      search.value = "";
      draw();
    }
  });
  modifiedBtn.addEventListener("click", () => {
    modifiedOnly = !modifiedOnly;
    draw();
  });
  resetBtn.addEventListener("click", () => {
    if (overrides.size === 0) {
      return;
    }
    overrides.clear();
    access.set("*", "default");
    modifiedOnly = false;
    draw();
  });

  search.focus();

  void access
    .fetch()
    .then((answer) => {
      if (!body.isConnected) {
        return;
      }

      loaded = true;
      catalog = answer?.rules ?? [];
      overrides.clear();
      for (const [code, severity] of Object.entries(answer?.overrides ?? {})) {
        overrides.set(code, severity);
      }

      draw();
      if (!card.contains(document.activeElement)) {
        search.focus();
      }
    })
    .catch(() => {
      if (!body.isConnected) {
        return;
      }
      loaded = true;
      catalog = [];
      draw();
    });
}
