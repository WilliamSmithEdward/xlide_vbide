/*
 * Reference Map export modal (#494).
 *
 * Lets the developer choose any open unlocked project, pick an output format (Markdown, Mermaid,
 * JSON, or CSV), toggle cross-module-only filtering and unreferenced procedure reporting, inspect
 * the live formatted preview, and either copy to clipboard (for external AI tools) or save to file.
 */

import { copyWithButtonFeedback } from "./clipboard.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import {
  extensionForFormat,
  filteredEdgesOf,
  formatReferenceMap,
  type ReferenceMapData,
  type ReferenceMapFormat,
} from "./referencemap.js";
import { sf } from "./sf.js";

export interface ReferenceMapDialogOptions {
  projects: readonly string[];
  initialProject?: string | null;
  requestMap: (project: string) => Promise<{ map: ReferenceMapData | null; error?: string }>;
  saveFile: (project: string, ext: string, content: string) => void;
  openDependencyGraph?: (project: string, tab?: "modules" | "procedures") => void;
  closed?: () => void;
}

export function openReferenceMapDialog(options: ReferenceMapDialogOptions): void {
  if (focusExistingModal("refmap-card", "#refmap-project")) {
    return;
  }

  let selectedProject =
    options.initialProject && options.projects.includes(options.initialProject)
      ? options.initialProject
      : (options.projects[0] ?? "");
  let format: ReferenceMapFormat = "markdown";
  let crossModuleOnly = true;
  let includeUnreferenced = false;
  let currentMap: ReferenceMapData | null = null;
  let currentError: string | null = null;
  let currentOutput = "";
  let requestSeq = 0;

  const { card, dismiss } = openModal({
    backdropId: "refmap-backdrop",
    cardId: "refmap-card",
    label: uiT("ui.vbide.refmap.title"),
    resizable: {
      preferenceKey: "refMapDialog",
      minWidth: 520,
      minHeight: 420,
      handleId: "refmap-resize-handle",
    },
    closed: () => {
      requestSeq++;
      options.closed?.();
    },
  });

  // Header (shared modal scaffold: flex space-between)
  const head = document.createElement("div");
  head.id = "refmap-head";
  head.className = "modal-head";

  const title = document.createElement("span");
  title.textContent = uiT("ui.vbide.refmap.title");

  const closeBtn = createModalCloseButton({ onClose: dismiss });

  head.append(title, closeBtn);
  card.appendChild(head);

  // Controls bar
  const controls = document.createElement("div");
  controls.className = "refmap-controls";

  const row1 = document.createElement("div");
  row1.className = "refmap-control-row";

  const projLabel = document.createElement("label");
  projLabel.className = "refmap-field";
  const projCaption = document.createElement("span");
  projCaption.className = "refmap-field-label";
  projCaption.textContent = uiT("ui.vbide.refmap.project");
  const projSelect = document.createElement("select");
  projSelect.id = "refmap-project";
  projSelect.dataset.sf = sf("xl-select");
  projSelect.className = "refmap-select";
  for (const name of options.projects) {
    const opt = document.createElement("option");
    opt.value = name;
    opt.textContent = name;
    projSelect.appendChild(opt);
  }
  projSelect.value = selectedProject;
  projSelect.disabled = options.projects.length === 0;
  projLabel.append(projCaption, projSelect);

  const fmtLabel = document.createElement("label");
  fmtLabel.className = "refmap-field";
  const fmtCaption = document.createElement("span");
  fmtCaption.className = "refmap-field-label";
  fmtCaption.textContent = uiT("ui.vbide.refmap.format");
  const fmtSelect = document.createElement("select");
  fmtSelect.id = "refmap-format";
  fmtSelect.dataset.sf = sf("xl-select");
  fmtSelect.className = "refmap-select refmap-select-narrow";
  const formatChoices: [ReferenceMapFormat, string][] = [
    ["markdown", "Markdown (.md)"],
    ["mermaid", "Mermaid (.mmd)"],
    ["json", "JSON (.json)"],
    ["csv", "CSV (.csv)"],
  ];
  for (const [val, label] of formatChoices) {
    const opt = document.createElement("option");
    opt.value = val;
    opt.textContent = label;
    fmtSelect.appendChild(opt);
  }
  fmtSelect.value = format;
  fmtLabel.append(fmtCaption, fmtSelect);

  row1.append(projLabel, fmtLabel);

  const row2 = document.createElement("div");
  row2.className = "refmap-options-row";

  const crossLabel = document.createElement("label");
  crossLabel.className = "refmap-check";
  const crossCheck = document.createElement("input");
  crossCheck.type = "checkbox";
  crossCheck.checked = crossModuleOnly;
  const crossText = document.createElement("span");
  crossText.textContent = uiT("ui.vbide.refmap.crossModuleOnly");
  crossLabel.append(crossCheck, crossText);

  const unusedLabel = document.createElement("label");
  unusedLabel.className = "refmap-check";
  const unusedCheck = document.createElement("input");
  unusedCheck.type = "checkbox";
  unusedCheck.checked = includeUnreferenced;
  const unusedText = document.createElement("span");
  unusedText.textContent = uiT("ui.vbide.refmap.includeUnreferenced");
  unusedLabel.append(unusedCheck, unusedText);

  row2.append(crossLabel, unusedLabel);
  controls.append(row1, row2);
  card.appendChild(controls);

  // Stats strip
  const stats = document.createElement("div");
  stats.className = "refmap-stats";
  card.appendChild(stats);

  // Preview area
  const preview = document.createElement("pre");
  preview.className = "refmap-preview";
  preview.dir = "ltr";
  card.appendChild(preview);

  // Footer (.modal-buttons for consistent spacing)
  const foot = document.createElement("div");
  foot.className = "refmap-foot";

  const buttons = document.createElement("div");
  buttons.className = "modal-buttons";

  const copyBtn = document.createElement("button");
  copyBtn.type = "button";
  copyBtn.className = "modal-button primary";
  copyBtn.textContent = uiT("ui.vbide.refmap.copy");

  const saveBtn = document.createElement("button");
  saveBtn.type = "button";
  saveBtn.className = "modal-button";
  saveBtn.textContent = uiT("ui.vbide.refmap.saveFile");

  const graphBtn = options.openDependencyGraph ? document.createElement("button") : null;
  if (graphBtn) {
    graphBtn.type = "button";
    graphBtn.id = "refmap-open-depgraph";
    graphBtn.className = "modal-button";
    graphBtn.textContent = uiT("ui.vbide.depgraph.modalTitle");
    graphBtn.disabled = options.projects.length === 0;
    graphBtn.addEventListener("click", () => {
      const proj = selectedProject;
      const targetTab = crossModuleOnly ? "modules" : "procedures";
      dismiss();
      if (proj) options.openDependencyGraph?.(proj, targetTab);
    });
  }

  const doneBtn = document.createElement("button");
  doneBtn.type = "button";
  doneBtn.className = "modal-button";
  doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");
  doneBtn.addEventListener("click", dismiss);

  if (graphBtn) {
    buttons.append(graphBtn, saveBtn, copyBtn, doneBtn);
  } else {
    buttons.append(saveBtn, copyBtn, doneBtn);
  }
  foot.appendChild(buttons);
  card.appendChild(foot);

  const renderPreview = (): void => {
    if (currentError) {
      stats.textContent = localizeHostMessage(currentError, uiT);
      preview.textContent = "";
      currentOutput = "";
      copyBtn.disabled = true;
      saveBtn.disabled = true;
      return;
    }

    if (!currentMap) {
      stats.textContent =
        options.projects.length === 0
          ? uiT("ui.vbide.refmap.noProjects")
          : uiT("ui.vbide.refmap.loading");
      preview.textContent = "";
      currentOutput = "";
      copyBtn.disabled = true;
      saveBtn.disabled = true;
      return;
    }

    const edges = filteredEdgesOf(currentMap, crossModuleOnly);
    stats.textContent = uiT("ui.vbide.refmap.stats", {
      modules: String(currentMap.modules.length),
      procedures: String(currentMap.procedures.length),
      calls: String(edges.length),
    });
    currentOutput = formatReferenceMap(currentMap, {
      format,
      crossModuleOnly,
      includeUnreferenced,
    });
    preview.textContent = currentOutput;
    copyBtn.disabled = currentOutput.length === 0;
    saveBtn.disabled = currentOutput.length === 0;
  };

  const loadProject = (): void => {
    if (!selectedProject) {
      currentMap = null;
      currentError = null;
      renderPreview();
      return;
    }
    const seq = ++requestSeq;
    currentMap = null;
    currentError = null;
    renderPreview();
    void options.requestMap(selectedProject).then(
      (reply) => {
        if (seq !== requestSeq) {
          return;
        }
        currentMap = reply.map;
        currentError = reply.error ?? null;
        renderPreview();
      },
      (err: unknown) => {
        if (seq !== requestSeq) {
          return;
        }
        currentMap = null;
        currentError = err instanceof Error ? err.message : String(err);
        renderPreview();
      },
    );
  };

  projSelect.addEventListener("change", () => {
    selectedProject = projSelect.value;
    loadProject();
  });

  fmtSelect.addEventListener("change", () => {
    format = fmtSelect.value as ReferenceMapFormat;
    renderPreview();
  });

  crossCheck.addEventListener("change", () => {
    crossModuleOnly = crossCheck.checked;
    renderPreview();
  });

  unusedCheck.addEventListener("change", () => {
    includeUnreferenced = unusedCheck.checked;
    renderPreview();
  });

  copyBtn.addEventListener("click", () => {
    if (!currentOutput) return;
    copyWithButtonFeedback(copyBtn, currentOutput, {
      copiedLabel: uiT("ui.vbide.refmap.copied"),
      idleLabel: () => uiT("ui.vbide.refmap.copy"),
      durationMs: 1500,
    });
  });

  saveBtn.addEventListener("click", () => {
    if (!currentOutput || !selectedProject) return;
    options.saveFile(selectedProject, extensionForFormat(format), currentOutput);
  });

  loadProject();
  (options.projects.length > 0 ? projSelect : doneBtn).focus();
}
