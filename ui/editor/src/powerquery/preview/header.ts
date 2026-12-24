import type { PowerQueryPreviewReply } from "../pqStore.js";
import type { PreviewMode, StepPreviewDelta } from "./dataModel.js";

export interface PreviewHeaderRefs {
  readonly head: HTMLElement;
  readonly collapseBtn: HTMLButtonElement;
  readonly sourceBadge: HTMLElement;
  readonly targetBadge: HTMLButtonElement;
  readonly deltaBadge: HTMLElement;
  readonly staleBadge: HTMLButtonElement;
  readonly statsBadge: HTMLElement;
  readonly filterInput: HTMLInputElement;
  readonly filterClearBtn: HTMLButtonElement;
  readonly modeSelect: HTMLSelectElement;
  readonly rowsSelect: HTMLSelectElement;
  readonly wrapBtn: HTMLButtonElement;
  readonly autoPreviewBtn: HTMLButtonElement;
  readonly exportBtn: HTMLButtonElement;
  readonly runBtn: HTMLButtonElement;
  readonly maxBtn: HTMLButtonElement | null;
}

export interface PreviewHeaderCallbacks {
  readonly initialMode: PreviewMode;
  readonly initialMaxRows: number;
  readonly hasToggleMaximize: boolean;
  readonly onToggleCollapse: () => void;
  readonly onClearStepTarget: () => void;
  readonly onRerun: () => void;
  readonly onFilterInput: () => void;
  readonly onFilterClear: () => void;
  readonly onModeChange: (mode: PreviewMode) => void;
  readonly onMaxRowsChange: (maxRows: number) => void;
  readonly onToggleWrap: () => boolean;
  readonly onToggleAutoPreview: () => boolean;
  readonly onOpenExportMenu: () => void;
  readonly onToggleMaximize: () => void;
}

export function buildPreviewHeaderDom(cb: PreviewHeaderCallbacks): PreviewHeaderRefs {
  const head = document.createElement("div");
  head.className = "pq-preview-head";
  head.dataset.sf = "@head";

  const left = document.createElement("div");
  left.className = "pq-preview-head-left";
  left.dataset.sf = "@head-left";

  const collapseBtn = document.createElement("button");
  collapseBtn.type = "button";
  collapseBtn.className = "pq-icon-btn codicon codicon-chevron-down";
  collapseBtn.title = "Collapse / expand data preview";
  collapseBtn.setAttribute("aria-label", "Toggle data preview");
  collapseBtn.setAttribute("aria-expanded", "true");
  collapseBtn.addEventListener("click", () => cb.onToggleCollapse());

  const title = document.createElement("span");
  title.className = "pq-preview-title";
  title.dataset.sf = "@title";
  title.textContent = "Preview";

  const sourceBadge = document.createElement("span");
  sourceBadge.className = "pq-pill";
  sourceBadge.hidden = true;

  const targetBadge = document.createElement("button");
  targetBadge.type = "button";
  targetBadge.className = "pq-pill accent pq-step-target-btn";
  targetBadge.hidden = true;
  targetBadge.addEventListener("click", () => cb.onClearStepTarget());

  const deltaBadge = document.createElement("span");
  deltaBadge.className = "pq-pill pq-delta-pill";
  deltaBadge.hidden = true;

  const staleBadge = document.createElement("button");
  staleBadge.type = "button";
  staleBadge.className = "pq-pill pq-stale-pill";
  staleBadge.textContent = "Stale · Re-run";
  staleBadge.title = "Formula changed since this preview ran. Click to re-evaluate.";
  staleBadge.hidden = true;
  staleBadge.addEventListener("click", () => cb.onRerun());

  const statsBadge = document.createElement("span");
  statsBadge.className = "pq-preview-stats";
  statsBadge.dataset.sf = "@stats";

  left.append(collapseBtn, title, sourceBadge, targetBadge, deltaBadge, staleBadge, statsBadge);

  const right = document.createElement("div");
  right.className = "pq-preview-head-right";
  right.dataset.sf = "@head-right";

  const filterWrap = document.createElement("div");
  filterWrap.className = "pq-filter-wrap";

  const filterInput = document.createElement("input");
  filterInput.type = "text";
  filterInput.className = "modal-text-input pq-preview-filter";
  filterInput.placeholder = "Filter rows / find column...";
  filterInput.setAttribute("aria-label", "Filter preview rows or columns");
  filterInput.dataset.escapeClear = "true";
  filterInput.addEventListener("input", () => cb.onFilterInput());
  filterInput.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape" && filterInput.value.length > 0) {
      ev.preventDefault();
      ev.stopPropagation();
      cb.onFilterClear();
    }
  });

  const filterClearBtn = document.createElement("button");
  filterClearBtn.type = "button";
  filterClearBtn.className = "pq-filter-clear codicon codicon-close";
  filterClearBtn.title = "Clear filter";
  filterClearBtn.setAttribute("aria-label", "Clear preview filter");
  filterClearBtn.hidden = true;
  filterClearBtn.addEventListener("click", () => {
    cb.onFilterClear();
    filterInput.focus();
  });
  filterWrap.append(filterInput, filterClearBtn);

  const modeSelect = document.createElement("select");
  modeSelect.className = "pq-preview-select";
  modeSelect.setAttribute("aria-label", "Preview source mode");
  for (const [val, label] of [
    ["auto", "Auto"],
    ["loaded", "Loaded only"],
    ["live", "Live Mashup"],
  ] as const) {
    const opt = document.createElement("option");
    opt.value = val;
    opt.textContent = label;
    modeSelect.appendChild(opt);
  }
  modeSelect.value = cb.initialMode;
  modeSelect.addEventListener("change", () => cb.onModeChange(modeSelect.value as PreviewMode));

  const rowsSelect = document.createElement("select");
  rowsSelect.className = "pq-preview-select";
  rowsSelect.setAttribute("aria-label", "Preview row limit");
  for (const n of [50, 100, 500, 1000]) {
    const opt = document.createElement("option");
    opt.value = String(n);
    opt.textContent = `${n} rows`;
    rowsSelect.appendChild(opt);
  }
  rowsSelect.value = String(cb.initialMaxRows);
  rowsSelect.addEventListener("change", () => cb.onMaxRowsChange(Number(rowsSelect.value) || 100));

  const wrapBtn = document.createElement("button");
  wrapBtn.type = "button";
  wrapBtn.className = "pq-icon-btn codicon codicon-word-wrap";
  wrapBtn.title = "Toggle wrap text in preview cells";
  wrapBtn.setAttribute("aria-label", "Toggle wrap text in preview cells");
  wrapBtn.setAttribute("aria-pressed", "false");
  wrapBtn.addEventListener("click", () => {
    const wrapText = cb.onToggleWrap();
    wrapBtn.setAttribute("aria-pressed", String(wrapText));
    wrapBtn.classList.toggle("active", wrapText);
  });

  const autoPreviewBtn = document.createElement("button");
  autoPreviewBtn.type = "button";
  autoPreviewBtn.className = "pq-icon-btn codicon codicon-debug-rerun";
  autoPreviewBtn.title = "Auto-preview after grid transforms (off)";
  autoPreviewBtn.setAttribute("aria-label", "Toggle auto-preview after grid transforms");
  autoPreviewBtn.setAttribute("aria-pressed", "false");
  autoPreviewBtn.addEventListener("click", () => {
    const autoPreview = cb.onToggleAutoPreview();
    autoPreviewBtn.setAttribute("aria-pressed", String(autoPreview));
    autoPreviewBtn.classList.toggle("active", autoPreview);
    autoPreviewBtn.title = autoPreview
      ? "Auto-preview after grid transforms (on)"
      : "Auto-preview after grid transforms (off)";
  });

  const exportBtn = document.createElement("button");
  exportBtn.type = "button";
  exportBtn.className = "modal-button pq-preview-export";
  exportBtn.textContent = "Copy";
  exportBtn.title = "Copy preview data as CSV, TSV, JSON, or Markdown";
  exportBtn.setAttribute("aria-label", "Copy preview data");
  exportBtn.hidden = true;
  exportBtn.addEventListener("click", () => cb.onOpenExportMenu());

  const runBtn = document.createElement("button");
  runBtn.type = "button";
  runBtn.className = "modal-button pq-preview-run";
  runBtn.textContent = "Preview";
  runBtn.title = "Run live data preview (Ctrl+Enter)";
  runBtn.addEventListener("click", () => cb.onRerun());

  right.append(filterWrap, modeSelect, rowsSelect, wrapBtn, autoPreviewBtn, exportBtn, runBtn);

  let maxBtn: HTMLButtonElement | null = null;
  if (cb.hasToggleMaximize) {
    maxBtn = document.createElement("button");
    maxBtn.type = "button";
    maxBtn.className = "pq-icon-btn codicon codicon-screen-full";
    maxBtn.title = "Maximize / restore preview pane";
    maxBtn.setAttribute("aria-label", "Toggle maximize preview pane");
    maxBtn.setAttribute("aria-pressed", "false");
    maxBtn.addEventListener("click", () => cb.onToggleMaximize());
    right.appendChild(maxBtn);
  }

  head.append(left, right);

  return {
    head,
    collapseBtn,
    sourceBadge,
    targetBadge,
    deltaBadge,
    staleBadge,
    statsBadge,
    filterInput,
    filterClearBtn,
    modeSelect,
    rowsSelect,
    wrapBtn,
    autoPreviewBtn,
    exportBtn,
    runBtn,
    maxBtn,
  };
}

export function renderPreviewHeaderState(opts: {
  readonly hdr: PreviewHeaderRefs;
  readonly reply: PowerQueryPreviewReply | null;
  readonly activeStep: string | null;
  readonly currentDelta: StepPreviewDelta | null;
  readonly filteredCountLabel: string | null;
  readonly refreshStaleIndicator: () => void;
}): void {
  const { hdr, reply: r, activeStep, currentDelta, filteredCountLabel } = opts;
  if (!r || !r.ok) {
    hdr.sourceBadge.hidden = true;
    hdr.sourceBadge.removeAttribute("title");
    hdr.exportBtn.hidden = true;
    hdr.targetBadge.hidden = !activeStep;
    if (activeStep) {
      hdr.targetBadge.textContent = `Step: ${activeStep} ×`;
      hdr.targetBadge.title = "Return to final query output";
      hdr.targetBadge.disabled = false;
    }
    hdr.deltaBadge.hidden = true;
    hdr.staleBadge.hidden = true;
    hdr.statsBadge.textContent = "";
    return;
  }

  hdr.exportBtn.hidden = !(r.kind === "table" || r.kind === "record" || r.kind === "list");
  hdr.sourceBadge.hidden = false;
  hdr.sourceBadge.textContent =
    r.source === "worksheet"
      ? "Loaded (Sheet)"
      : r.source === "dataModel"
        ? "Loaded (Model)"
        : "Live Mashup";
  if (r.sheetRange) {
    hdr.sourceBadge.title = `Source range: ${r.sheetRange}`;
  } else {
    hdr.sourceBadge.removeAttribute("title");
  }

  const stepName = activeStep ?? r.step ?? null;
  const targetParts: string[] = [];
  if (stepName) targetParts.push(`Step: ${stepName}`);
  if (r.draft) targetParts.push("Draft");
  hdr.targetBadge.hidden = targetParts.length === 0;
  hdr.targetBadge.textContent = stepName ? `${targetParts.join(" · ")} ×` : targetParts.join(" · ");
  hdr.targetBadge.disabled = !stepName;
  if (stepName) {
    hdr.targetBadge.title = "Click to clear step preview and show final output";
  } else {
    hdr.targetBadge.removeAttribute("title");
  }

  if (currentDelta && currentDelta.badges.length > 0) {
    hdr.deltaBadge.hidden = false;
    hdr.deltaBadge.textContent = currentDelta.badges.join(", ");
    hdr.deltaBadge.title = "Change compared to previous step";
  } else {
    hdr.deltaBadge.hidden = true;
  }

  opts.refreshStaleIndicator();

  const stats: string[] = [];
  if (filteredCountLabel) {
    stats.push(filteredCountLabel);
  } else if (r.kind === "table") {
    const shownRows = r.rows?.length ?? 0;
    const shownCols = r.visibleColumns ?? r.columns?.length ?? 0;
    const totalCols = r.totalColumns ?? shownCols;
    if (typeof r.totalRows === "number") {
      stats.push(
        r.truncated
          ? `${shownRows} of ${r.totalRows.toLocaleString()} rows`
          : `${r.totalRows.toLocaleString()} row${r.totalRows === 1 ? "" : "s"}`,
      );
    } else {
      stats.push(
        r.truncated
          ? `First ${shownRows} rows (capped)`
          : `${shownRows} row${shownRows === 1 ? "" : "s"}`,
      );
    }
    stats.push(
      totalCols > shownCols
        ? `${shownCols} of ${totalCols} cols`
        : `${totalCols} col${totalCols === 1 ? "" : "s"}`,
    );
  } else if (r.kind === "record") {
    stats.push(`${r.fields?.length ?? 0} fields`);
  } else if (r.kind === "list") {
    stats.push(`${r.items?.length ?? 0}${r.truncated ? "+" : ""} items`);
  } else if (r.kind === "binary") {
    stats.push(`${(r.byteLength ?? 0).toLocaleString()} bytes`);
  } else {
    stats.push(r.kind);
  }
  stats.push(`${r.elapsedMs} ms`);
  hdr.statsBadge.textContent = stats.join(" · ");
}
