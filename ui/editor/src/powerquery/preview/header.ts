import { formatLocaleNumber, isImeComposing, uiT } from "../../i18n.js";
import type { PowerQueryPreviewReply } from "../pqStore.js";
import type { PreviewMode, StepPreviewDelta } from "./dataModel.js";
import { sf, sfSlot } from "../../sf.js";

export interface PreviewHeaderRefs {
  readonly head: HTMLElement;
  readonly collapseBtn: HTMLButtonElement;
  readonly titleEl: HTMLElement;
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
  readonly retranslate: (opts: { busy: boolean; autoPreview: boolean; maximized: boolean }) => void;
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
  head.dataset.sf = sfSlot("xl-pq-preview", "@head");

  const left = document.createElement("div");
  left.className = "pq-preview-head-left";
  left.dataset.sf = sfSlot("xl-pq-preview", "@head-left");

  const collapseBtn = document.createElement("button");
  collapseBtn.type = "button";
  collapseBtn.className = "pq-icon-btn codicon codicon-chevron-down";
  collapseBtn.title = uiT("ui.vbide.pq.preview.collapseTitle");
  collapseBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.toggleAria"));
  collapseBtn.setAttribute("aria-expanded", "true");
  collapseBtn.addEventListener("click", () => cb.onToggleCollapse());

  const title = document.createElement("span");
  title.className = "pq-preview-title";
  title.dataset.sf = sfSlot("xl-pq-preview", "@title");
  title.textContent = uiT("ui.vbide.pq.preview.title");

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
  staleBadge.textContent = uiT("ui.vbide.pq.preview.staleRerun");
  staleBadge.title = uiT("ui.vbide.pq.preview.staleTitle");
  staleBadge.hidden = true;
  staleBadge.addEventListener("click", () => cb.onRerun());

  const statsBadge = document.createElement("span");
  statsBadge.className = "pq-preview-stats";
  statsBadge.dataset.sf = sfSlot("xl-pq-preview", "@stats");

  left.append(collapseBtn, title, sourceBadge, targetBadge, deltaBadge, staleBadge, statsBadge);

  const right = document.createElement("div");
  right.className = "pq-preview-head-right";
  right.dataset.sf = sfSlot("xl-pq-preview", "@head-right");

  const filterWrap = document.createElement("div");
  filterWrap.className = "pq-filter-wrap";

  const filterInput = document.createElement("input");
  filterInput.type = "text";
  filterInput.className = "modal-text-input pq-preview-filter";
  filterInput.placeholder = uiT("ui.vbide.pq.preview.filterPlaceholder");
  filterInput.setAttribute("aria-label", uiT("ui.vbide.pq.preview.filterAria"));
  filterInput.dataset.escapeClear = "true";
  filterInput.addEventListener("input", () => cb.onFilterInput());
  filterInput.addEventListener("keydown", (ev) => {
    if (isImeComposing(ev)) {
      return;
    }
    if (ev.key === "Escape" && filterInput.value.length > 0) {
      ev.preventDefault();
      ev.stopPropagation();
      cb.onFilterClear();
    }
  });

  const filterClearBtn = document.createElement("button");
  filterClearBtn.type = "button";
  filterClearBtn.className = "pq-filter-clear codicon codicon-close";
  filterClearBtn.title = uiT("ui.vbide.pq.preview.clearFilterTitle");
  filterClearBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.clearFilterAria"));
  filterClearBtn.hidden = true;
  filterClearBtn.addEventListener("click", () => {
    cb.onFilterClear();
    filterInput.focus();
  });
  filterWrap.append(filterInput, filterClearBtn);

  const modeSelect = document.createElement("select");
  modeSelect.dataset.sf = sf("xl-select", "compact");
  modeSelect.className = "pq-preview-select";
  modeSelect.setAttribute("aria-label", uiT("ui.vbide.pq.preview.sourceModeAria"));
  const modeOptions: { val: PreviewMode; key: string; opt: HTMLOptionElement }[] = [];
  for (const [val, key] of [
    ["auto", "ui.vbide.pq.preview.modeAuto"],
    ["loaded", "ui.vbide.pq.preview.modeLoadedOnly"],
    ["live", "ui.vbide.pq.preview.modeLiveMashup"],
  ] as const) {
    const opt = document.createElement("option");
    opt.value = val;
    opt.textContent = uiT(key);
    modeSelect.appendChild(opt);
    modeOptions.push({ val, key, opt });
  }
  modeSelect.value = cb.initialMode;
  modeSelect.addEventListener("change", () => cb.onModeChange(modeSelect.value as PreviewMode));

  const rowsSelect = document.createElement("select");
  rowsSelect.dataset.sf = sf("xl-select", "compact");
  rowsSelect.className = "pq-preview-select";
  rowsSelect.setAttribute("aria-label", uiT("ui.vbide.pq.preview.rowLimitAria"));
  const rowOptions: { count: number; opt: HTMLOptionElement }[] = [];
  for (const n of [50, 100, 500, 1000]) {
    const opt = document.createElement("option");
    opt.value = String(n);
    opt.textContent = uiT("ui.vbide.pq.preview.rowLimitOption", { count: n });
    rowsSelect.appendChild(opt);
    rowOptions.push({ count: n, opt });
  }
  rowsSelect.value = String(cb.initialMaxRows);
  rowsSelect.addEventListener("change", () => cb.onMaxRowsChange(Number(rowsSelect.value) || 100));

  const wrapBtn = document.createElement("button");
  wrapBtn.type = "button";
  wrapBtn.className = "pq-icon-btn codicon codicon-word-wrap";
  wrapBtn.title = uiT("ui.vbide.pq.preview.wrapTextTitle");
  wrapBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.wrapTextTitle"));
  wrapBtn.setAttribute("aria-pressed", "false");
  wrapBtn.addEventListener("click", () => {
    const wrapText = cb.onToggleWrap();
    wrapBtn.setAttribute("aria-pressed", String(wrapText));
    wrapBtn.classList.toggle("active", wrapText);
  });

  const autoPreviewBtn = document.createElement("button");
  autoPreviewBtn.type = "button";
  autoPreviewBtn.className = "pq-icon-btn codicon codicon-debug-rerun";
  autoPreviewBtn.title = uiT("ui.vbide.pq.preview.autoPreviewOffTitle");
  autoPreviewBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.autoPreviewAria"));
  autoPreviewBtn.setAttribute("aria-pressed", "false");
  autoPreviewBtn.addEventListener("click", () => {
    const autoPreview = cb.onToggleAutoPreview();
    autoPreviewBtn.setAttribute("aria-pressed", String(autoPreview));
    autoPreviewBtn.classList.toggle("active", autoPreview);
    autoPreviewBtn.title = autoPreview
      ? uiT("ui.vbide.pq.preview.autoPreviewOnTitle")
      : uiT("ui.vbide.pq.preview.autoPreviewOffTitle");
  });

  const exportBtn = document.createElement("button");
  exportBtn.type = "button";
  exportBtn.className = "modal-button pq-preview-export";
  exportBtn.textContent = uiT("ui.vbide.edit.copy");
  exportBtn.title = uiT("ui.vbide.pq.preview.copyDataTitle");
  exportBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.copyDataAria"));
  exportBtn.hidden = true;
  exportBtn.addEventListener("click", () => cb.onOpenExportMenu());

  const runBtn = document.createElement("button");
  runBtn.type = "button";
  runBtn.className = "modal-button pq-preview-run";
  runBtn.textContent = uiT("ui.vbide.pq.preview.title");
  runBtn.title = uiT("ui.vbide.pq.preview.runTitle");
  runBtn.addEventListener("click", () => cb.onRerun());

  right.append(filterWrap, modeSelect, rowsSelect, wrapBtn, autoPreviewBtn, exportBtn, runBtn);

  let maxBtn: HTMLButtonElement | null = null;
  if (cb.hasToggleMaximize) {
    maxBtn = document.createElement("button");
    maxBtn.type = "button";
    maxBtn.className = "pq-icon-btn codicon codicon-screen-full";
    maxBtn.title = uiT("ui.vbide.pq.preview.maximizeRestoreTitle");
    maxBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.toggleMaximizeAria"));
    maxBtn.setAttribute("aria-pressed", "false");
    maxBtn.addEventListener("click", () => cb.onToggleMaximize());
    right.appendChild(maxBtn);
  }

  head.append(left, right);

  return {
    head,
    collapseBtn,
    titleEl: title,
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
    retranslate: ({ busy, autoPreview, maximized }) => {
      collapseBtn.title = uiT("ui.vbide.pq.preview.collapseTitle");
      collapseBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.toggleAria"));
      title.textContent = uiT("ui.vbide.pq.preview.title");
      staleBadge.textContent = uiT("ui.vbide.pq.preview.staleRerun");
      staleBadge.title = uiT("ui.vbide.pq.preview.staleTitle");
      filterInput.placeholder = uiT("ui.vbide.pq.preview.filterPlaceholder");
      filterInput.setAttribute("aria-label", uiT("ui.vbide.pq.preview.filterAria"));
      filterClearBtn.title = uiT("ui.vbide.pq.preview.clearFilterTitle");
      filterClearBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.clearFilterAria"));
      modeSelect.setAttribute("aria-label", uiT("ui.vbide.pq.preview.sourceModeAria"));
      for (const entry of modeOptions) {
        entry.opt.textContent = uiT(entry.key);
      }
      rowsSelect.setAttribute("aria-label", uiT("ui.vbide.pq.preview.rowLimitAria"));
      for (const entry of rowOptions) {
        entry.opt.textContent = uiT("ui.vbide.pq.preview.rowLimitOption", { count: entry.count });
      }
      wrapBtn.title = uiT("ui.vbide.pq.preview.wrapTextTitle");
      wrapBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.wrapTextTitle"));
      autoPreviewBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.autoPreviewAria"));
      autoPreviewBtn.title = autoPreview
        ? uiT("ui.vbide.pq.preview.autoPreviewOnTitle")
        : uiT("ui.vbide.pq.preview.autoPreviewOffTitle");
      exportBtn.textContent = uiT("ui.vbide.edit.copy");
      exportBtn.title = uiT("ui.vbide.pq.preview.copyDataTitle");
      exportBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.copyDataAria"));
      runBtn.textContent = busy
        ? uiT("ui.vbide.pq.preview.running")
        : uiT("ui.vbide.pq.preview.title");
      runBtn.title = uiT("ui.vbide.pq.preview.runTitle");
      if (maxBtn) {
        maxBtn.setAttribute("aria-label", uiT("ui.vbide.pq.preview.toggleMaximizeAria"));
        maxBtn.title = maximized
          ? uiT("ui.vbide.pq.preview.restoreHeightTitle")
          : uiT("ui.vbide.pq.preview.maximizeTitle");
      }
    },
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
      hdr.targetBadge.textContent = uiT("ui.vbide.pq.preview.stepBadgeClose", { step: activeStep });
      hdr.targetBadge.title = uiT("ui.vbide.pq.preview.returnFinalTitle");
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
      ? uiT("ui.vbide.pq.preview.sourceLoadedSheet")
      : r.source === "dataModel"
        ? uiT("ui.vbide.pq.preview.sourceLoadedModel")
        : uiT("ui.vbide.pq.preview.sourceLiveMashup");
  if (r.sheetRange) {
    hdr.sourceBadge.title = uiT("ui.vbide.pq.preview.sourceRangeTitle", { range: r.sheetRange });
  } else {
    hdr.sourceBadge.removeAttribute("title");
  }

  const stepName = activeStep ?? r.step ?? null;
  const targetParts: string[] = [];
  if (stepName) targetParts.push(uiT("ui.vbide.pq.preview.stepBadge", { step: stepName }));
  if (r.draft) targetParts.push(uiT("ui.vbide.pq.preview.draftBadge"));
  hdr.targetBadge.hidden = targetParts.length === 0;
  hdr.targetBadge.textContent = stepName ? `${targetParts.join(" · ")} ×` : targetParts.join(" · ");
  hdr.targetBadge.disabled = !stepName;
  if (stepName) {
    hdr.targetBadge.title = uiT("ui.vbide.pq.preview.clearStepPreviewTitle");
  } else {
    hdr.targetBadge.removeAttribute("title");
  }

  if (currentDelta && currentDelta.badges.length > 0) {
    hdr.deltaBadge.hidden = false;
    hdr.deltaBadge.textContent = currentDelta.badges.join(", ");
    hdr.deltaBadge.title = uiT("ui.vbide.pq.preview.deltaTitle");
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
          ? uiT("ui.vbide.pq.preview.rowsOfTotal", {
              shown: formatLocaleNumber(shownRows),
              total: formatLocaleNumber(r.totalRows),
            })
          : r.totalRows === 1
            ? uiT("ui.vbide.pq.preview.oneRow")
            : uiT("ui.vbide.pq.preview.rowLimitOption", {
                count: formatLocaleNumber(r.totalRows),
              }),
      );
    } else {
      stats.push(
        r.truncated
          ? uiT("ui.vbide.pq.preview.firstRowsCapped", { shown: formatLocaleNumber(shownRows) })
          : shownRows === 1
            ? uiT("ui.vbide.pq.preview.oneRow")
            : uiT("ui.vbide.pq.preview.rowLimitOption", { count: formatLocaleNumber(shownRows) }),
      );
    }
    stats.push(
      totalCols > shownCols
        ? uiT("ui.vbide.pq.preview.colsOfTotal", {
            shown: formatLocaleNumber(shownCols),
            total: formatLocaleNumber(totalCols),
          })
        : totalCols === 1
          ? uiT("ui.vbide.pq.preview.oneCol")
          : uiT("ui.vbide.pq.preview.manyCols", { count: formatLocaleNumber(totalCols) }),
    );
  } else if (r.kind === "record") {
    stats.push(
      uiT("ui.vbide.pq.preview.manyFields", { count: formatLocaleNumber(r.fields?.length ?? 0) }),
    );
  } else if (r.kind === "list") {
    stats.push(
      uiT("ui.vbide.pq.preview.manyItems", {
        count: `${formatLocaleNumber(r.items?.length ?? 0)}${r.truncated ? "+" : ""}`,
      }),
    );
  } else if (r.kind === "binary") {
    stats.push(uiT("ui.vbide.pq.preview.bytes", { count: formatLocaleNumber(r.byteLength ?? 0) }));
  } else {
    stats.push(r.kind);
  }
  stats.push(`${r.elapsedMs} ms`);
  hdr.statsBadge.textContent = stats.join(" · ");
}
