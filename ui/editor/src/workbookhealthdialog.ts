/*
 * Workbook Health & Dead-Code Audit modal: summarizes project-wide code health metrics
 * (score, errors, warnings, unused code, missing Option Explicit) and lists top hotspot
 * modules with click-to-jump navigation.
 */

import { copyWithButtonFeedback } from "./clipboard.js";
import { formatComplexityReport, type ProcedureComplexity } from "./complexity.js";
import "./i18nCatalog.js";
import { uiT, uiTPlural } from "./i18n.js";
import { createModalHeader, openModal } from "./modal.js";
import type { WorkbookHealthReport } from "./workbookhealth.js";
import { sf } from "./sf.js";

export interface WorkbookHealthDialogHost {
  navigate(module: string, line: number, project: string | null): void;
  fixMissingOptionExplicit?: () => number;
  openDepGraph?: () => void;
  complexityHotspots?: readonly ProcedureComplexity[];
}

export function openWorkbookHealthDialog(
  report: WorkbookHealthReport,
  host: WorkbookHealthDialogHost,
): void {
  const { card, dismiss } = openModal({
    backdropId: "health-backdrop",
    cardId: "health-card",
    label: uiT("ui.vbide.health.title"),
    variant: "tool",
    resizable: {
      preferenceKey: "workbookHealthDialog",
      minWidth: 460,
      minHeight: 360,
      handleId: "health-resize-handle",
    },
  });

  const { head } = createModalHeader({
    title: uiT("ui.vbide.health.title"),
    closeId: "health-close",
    onClose: () => dismiss(),
  });

  const summary = document.createElement("p");
  summary.className = "health-summary";
  summary.textContent = uiT("ui.vbide.health.summary", {
    projects: uiTPlural(
      "ui.vbide.health.projectCountOne",
      "ui.vbide.health.projectCountMany",
      report.projectCount,
    ),
    modules: uiTPlural(
      "ui.vbide.health.moduleCountOne",
      "ui.vbide.health.moduleCountMany",
      report.moduleCount,
    ),
    procedures: uiTPlural(
      "ui.vbide.health.procedureCountOne",
      "ui.vbide.health.procedureCountMany",
      report.procedureCount,
    ),
  });

  const grid = document.createElement("div");
  grid.className = "health-kpi-grid";
  const kpis: ReadonlyArray<[string, string, string]> = [
    [
      uiT("ui.vbide.health.score"),
      `${report.score}/100`,
      report.score >= 80 ? "ok" : report.score >= 50 ? "warn" : "bad",
    ],
    [
      uiT("ui.vbide.health.errors"),
      String(report.errorCount),
      report.errorCount === 0 ? "ok" : "bad",
    ],
    [
      uiT("ui.vbide.health.warnings"),
      String(report.warningCount),
      report.warningCount === 0 ? "ok" : "warn",
    ],
    [
      uiT("ui.vbide.health.unused"),
      String(report.unusedCount),
      report.unusedCount === 0 ? "ok" : "warn",
    ],
    [
      uiT("ui.vbide.health.missingOptionExplicit"),
      String(report.missingOptionExplicitCount),
      report.missingOptionExplicitCount === 0 ? "ok" : "warn",
    ],
  ];
  for (const [label, value, tone] of kpis) {
    const tile = document.createElement("div");
    tile.className = `health-kpi health-kpi-${tone}`;
    const valEl = document.createElement("div");
    valEl.className = "health-kpi-value";
    valEl.textContent = value;
    const lblEl = document.createElement("div");
    lblEl.className = "health-kpi-label";
    lblEl.textContent = label;
    tile.append(valEl, lblEl);
    grid.appendChild(tile);
  }

  const heading = document.createElement("h3");
  heading.dataset.sf = sf("xl-section-head");
  heading.className = "health-section-head";
  heading.textContent = uiT("ui.vbide.health.hotspots");

  const list = document.createElement("div");
  list.id = "health-hotspots";
  list.className = "health-hotspots";
  list.setAttribute("role", "list");

  if (report.hotspots.length === 0) {
    list.classList.add("health-hotspots-empty");
    const clean = document.createElement("div");
    clean.className = "health-empty";
    clean.textContent = uiT("ui.vbide.health.clean");
    list.appendChild(clean);
  } else {
    for (const spot of report.hotspots) {
      const row = document.createElement("button");
      row.type = "button";
      row.dataset.sf = sf("xl-list-row");
      row.className = "health-hotspot-row";
      row.setAttribute("role", "listitem");

      const name = document.createElement("span");
      name.className = "health-hotspot-name";
      name.textContent = spot.project ? `${spot.project} / ${spot.module}` : spot.module;

      const counts = document.createElement("span");
      counts.className = "health-hotspot-counts";
      counts.textContent = uiT("ui.vbide.health.hotspotCounts", {
        errors: String(spot.errors),
        warnings: String(spot.warnings),
        unused: String(spot.unused),
      });

      row.append(name, counts);
      row.addEventListener("click", () => {
        dismiss();
        host.navigate(spot.module, spot.firstLine, spot.project);
      });
      list.appendChild(row);
    }
  }

  const footer = document.createElement("div");
  footer.className = "modal-buttons";
  if (host.openDepGraph) {
    const depBtn = document.createElement("button");
    depBtn.type = "button";
    depBtn.id = "health-depgraph";
    depBtn.className = "modal-button";
    depBtn.textContent = uiT("ui.vbide.depgraph.title");
    depBtn.addEventListener("click", () => {
      dismiss();
      host.openDepGraph?.();
    });
    footer.appendChild(depBtn);
  }
  if (report.missingOptionExplicitCount > 0 && host.fixMissingOptionExplicit) {
    const fixBtn = document.createElement("button");
    fixBtn.type = "button";
    fixBtn.id = "health-fix-oe";
    fixBtn.className = "modal-button";
    fixBtn.textContent = uiT("ui.vbide.health.fixOptionExplicit");
    fixBtn.addEventListener("click", () => {
      host.fixMissingOptionExplicit?.();
      dismiss();
    });
    footer.appendChild(fixBtn);
  }
  const doneBtn = document.createElement("button");
  doneBtn.type = "button";
  doneBtn.className = "modal-button primary";
  doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");
  doneBtn.addEventListener("click", () => dismiss());
  footer.appendChild(doneBtn);

  card.append(head, summary, grid, heading, list);

  const complexityRows = host.complexityHotspots ?? [];
  if (complexityRows.length > 0) {
    const cxHead = document.createElement("div");
    cxHead.className = "health-cx-head";
    const cxTitle = document.createElement("h3");
    cxTitle.dataset.sf = sf("xl-section-head");
    cxTitle.className = "health-section-head";
    cxTitle.textContent = uiT("ui.vbide.complexity.heading");

    const cxCopy = document.createElement("button");
    cxCopy.type = "button";
    cxCopy.id = "health-cx-copy";
    cxCopy.className = "modal-button";
    cxCopy.textContent = uiT("ui.vbide.complexity.copyReport");
    cxCopy.addEventListener("click", () => {
      copyWithButtonFeedback(cxCopy, formatComplexityReport(complexityRows, "markdown"), {
        copiedLabel: uiT("ui.vbide.depgraph.copied"),
        idleLabel: () => uiT("ui.vbide.complexity.copyReport"),
        durationMs: 1400,
        optimistic: true,
      });
    });
    cxHead.append(cxTitle, cxCopy);

    const cxList = document.createElement("div");
    cxList.id = "health-complexity";
    cxList.className = "health-hotspots health-cx-list";
    cxList.setAttribute("role", "list");
    for (const item of complexityRows.slice(0, 8)) {
      const row = document.createElement("button");
      row.type = "button";
      row.dataset.sf = sf("xl-list-row");
      row.className = `health-hotspot-row health-cx-${item.rating}`;
      row.setAttribute("role", "listitem");

      const name = document.createElement("span");
      name.className = "health-hotspot-name";
      name.textContent = `${item.module}.${item.procedure}`;

      const meta = document.createElement("span");
      meta.className = "health-hotspot-counts";
      meta.textContent = uiT("ui.vbide.complexity.rowMeta", {
        complexity: String(item.complexity),
        nesting: String(item.maxNesting),
        loc: String(item.loc),
      });

      row.append(name, meta);
      row.addEventListener("click", () => {
        dismiss();
        host.navigate(item.module, item.line, item.project);
      });
      cxList.appendChild(row);
    }
    card.append(cxHead, cxList);
  }

  card.appendChild(footer);
}
