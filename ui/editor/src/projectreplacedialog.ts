/*
 * Project-Wide Bulk Replace with Dry-Run Diff Preview modal: lets developers preview
 * before/after diffs across all open VBA modules (plain text or regex with $1 captures),
 * toggle individual matches, and apply selected replacements cleanly.
 */

import "./i18nCatalog.js";
import { uiT, uiTPlural } from "./i18n.js";
import { createModalHeader, openModal } from "./modal.js";
import {
  applyProjectReplacePlan,
  planProjectReplace,
  type AppliedModuleReplacement,
  type ProjectReplacePlan,
  type ReplaceModuleInput,
} from "./projectreplace.js";
import { sf } from "./sf.js";

export interface ProjectReplaceDialogHost {
  getModules(): readonly ReplaceModuleInput[];
  applyReplacements(updated: readonly AppliedModuleReplacement[]): number;
}

let activeProjectReplace: { dismiss: () => void } | null = null;

export function openProjectReplaceDialog(host: ProjectReplaceDialogHost): void {
  activeProjectReplace?.dismiss();
  const modal = openModal({
    backdropId: "projreplace-backdrop",
    cardId: "projreplace-card",
    label: uiT("ui.vbide.projreplace.title"),
    variant: "tool",
    resizable: {
      preferenceKey: "projectReplaceDialog",
      minWidth: 520,
      minHeight: 380,
      handleId: "projreplace-resize-handle",
    },
    closed: () => {
      if (activeProjectReplace === modal) {
        activeProjectReplace = null;
      }
    },
  });
  activeProjectReplace = modal;
  const { card, dismiss } = modal;

  const { head } = createModalHeader({
    title: uiT("ui.vbide.projreplace.title"),
    closeId: "projreplace-close",
    onClose: () => dismiss(),
  });

  const inputs = document.createElement("div");
  inputs.className = "projreplace-inputs";

  const findInput = document.createElement("input");
  findInput.type = "text";
  findInput.id = "projreplace-find";
  findInput.dataset.sf = sf("xl-field");
  findInput.placeholder = uiT("ui.vbide.projreplace.findPlaceholder");

  const replaceInput = document.createElement("input");
  replaceInput.type = "text";
  replaceInput.id = "projreplace-replace";
  replaceInput.dataset.sf = sf("xl-field");
  replaceInput.placeholder = uiT("ui.vbide.projreplace.replacePlaceholder");

  inputs.append(findInput, replaceInput);

  const opts = document.createElement("div");
  opts.className = "projreplace-options";

  const makeCheck = (id: string, labelKey: string): HTMLInputElement => {
    const lbl = document.createElement("label");
    lbl.className = "depgraph-check";
    const box = document.createElement("input");
    box.type = "checkbox";
    box.id = id;
    const span = document.createElement("span");
    span.textContent = uiT(labelKey);
    lbl.append(box, span);
    opts.appendChild(lbl);
    return box;
  };

  const matchCaseBox = makeCheck("projreplace-case", "ui.vbide.projreplace.matchCase");
  const wholeWordBox = makeCheck("projreplace-word", "ui.vbide.projreplace.wholeWord");
  const regexBox = makeCheck("projreplace-regex", "ui.vbide.projreplace.regex");

  const summaryRow = document.createElement("div");
  summaryRow.className = "projreplace-summary-row";
  const summary = document.createElement("div");
  summary.id = "projreplace-summary";
  summary.className = "health-summary";

  const selectAllLabel = document.createElement("label");
  selectAllLabel.className = "depgraph-check";
  const selectAllBox = document.createElement("input");
  selectAllBox.type = "checkbox";
  selectAllBox.id = "projreplace-select-all";
  selectAllBox.checked = true;
  const selectAllText = document.createElement("span");
  selectAllText.textContent = uiT("ui.vbide.edit.selectAll");
  selectAllLabel.append(selectAllBox, selectAllText);
  selectAllLabel.hidden = true;
  summaryRow.append(summary, selectAllLabel);

  const list = document.createElement("div");
  list.id = "projreplace-list";
  list.className = "projreplace-list";
  list.setAttribute("role", "list");

  const footer = document.createElement("div");
  footer.className = "modal-buttons";

  const applyBtn = document.createElement("button");
  applyBtn.type = "button";
  applyBtn.id = "projreplace-apply";
  applyBtn.className = "modal-button primary";
  applyBtn.disabled = true;
  applyBtn.textContent = uiT("ui.vbide.projreplace.apply");

  const cancelBtn = document.createElement("button");
  cancelBtn.type = "button";
  cancelBtn.className = "modal-button";
  cancelBtn.textContent = uiT("ui.vbide.tabs.menuClose");
  cancelBtn.addEventListener("click", () => dismiss());

  footer.append(cancelBtn, applyBtn);

  let currentModules = host.getModules();
  let currentPlan: ProjectReplacePlan = {
    query: "",
    replacement: "",
    matches: [],
    totalOccurrences: 0,
    moduleCount: 0,
  };
  const selectedIds = new Set<string>();

  const updateApplyState = (): void => {
    applyBtn.disabled = selectedIds.size === 0;
  };

  const recompute = (): void => {
    currentModules = host.getModules();
    currentPlan = planProjectReplace(currentModules, findInput.value, replaceInput.value, {
      matchCase: matchCaseBox.checked,
      wholeWord: wholeWordBox.checked,
      regex: regexBox.checked,
    });
    selectedIds.clear();
    for (const m of currentPlan.matches) {
      selectedIds.add(m.id);
    }

    if (currentPlan.error) {
      summary.textContent = uiT("ui.vbide.projreplace.invalidRegex", { error: currentPlan.error });
      selectAllLabel.hidden = true;
      list.replaceChildren();
      updateApplyState();
      return;
    }

    if (!findInput.value) {
      summary.textContent = uiT("ui.vbide.projreplace.hint");
      selectAllLabel.hidden = true;
      list.replaceChildren();
      updateApplyState();
      return;
    }

    summary.textContent = uiT("ui.vbide.projreplace.summary", {
      matches: uiTPlural(
        "ui.vbide.projreplace.lineCountOne",
        "ui.vbide.projreplace.lineCountMany",
        currentPlan.matches.length,
      ),
      modules: uiTPlural(
        "ui.vbide.projreplace.moduleCountOne",
        "ui.vbide.projreplace.moduleCountMany",
        currentPlan.moduleCount,
      ),
    });

    if (currentPlan.matches.length === 0) {
      selectAllLabel.hidden = true;
      const empty = document.createElement("div");
      empty.className = "health-empty";
      empty.textContent = uiT("ui.vbide.projreplace.noMatches");
      list.replaceChildren(empty);
      updateApplyState();
      return;
    }

    selectAllLabel.hidden = false;
    selectAllBox.checked = true;

    const frag = document.createDocumentFragment();
    for (const item of currentPlan.matches.slice(0, 200)) {
      const row = document.createElement("label");
      row.className = "projreplace-row";
      row.setAttribute("role", "listitem");

      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = true;
      cb.addEventListener("change", () => {
        if (cb.checked) selectedIds.add(item.id);
        else selectedIds.delete(item.id);
        updateApplyState();
      });

      const body = document.createElement("div");
      body.className = "projreplace-row-body";

      const loc = document.createElement("div");
      loc.className = "projreplace-loc";
      loc.textContent = `${item.module}:${item.line}`;

      const beforeEl = document.createElement("div");
      beforeEl.className = "projreplace-before";
      beforeEl.textContent = `- ${item.before.trim()}`;

      const afterEl = document.createElement("div");
      afterEl.className = "projreplace-after";
      afterEl.textContent = `+ ${item.after.trim()}`;

      body.append(loc, beforeEl, afterEl);
      row.append(cb, body);
      frag.appendChild(row);
    }
    list.replaceChildren(frag);
    updateApplyState();
  };

  applyBtn.addEventListener("click", () => {
    const applied = applyProjectReplacePlan(currentModules, currentPlan, selectedIds);
    if (applied.updatedModules.length > 0) {
      host.applyReplacements(applied.updatedModules);
    }
    dismiss();
  });

  selectAllBox.addEventListener("change", () => {
    const check = selectAllBox.checked;
    selectedIds.clear();
    for (const cb of list.querySelectorAll<HTMLInputElement>('input[type="checkbox"]')) {
      cb.checked = check;
    }
    if (check) {
      for (const m of currentPlan.matches) selectedIds.add(m.id);
    }
    updateApplyState();
  });

  findInput.addEventListener("input", recompute);
  replaceInput.addEventListener("input", recompute);
  matchCaseBox.addEventListener("change", recompute);
  wholeWordBox.addEventListener("change", recompute);
  regexBox.addEventListener("change", recompute);

  recompute();
  card.append(head, inputs, opts, summaryRow, list, footer);
  findInput.focus();
}
