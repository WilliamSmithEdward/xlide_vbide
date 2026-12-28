import { closeContextMenu } from "../contextmenu.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { formatLocaleNumber, uiT } from "../i18n.js";
import type {
  PowerQueryDrillStep,
  PowerQueryPreviewColumn,
  PowerQueryPreviewError,
  PowerQueryPreviewReply,
} from "./pqStore.js";
import {
  comparePreviewCells,
  computeColumnProfile,
  computeColumnQuality,
  formatCellText,
  isCellEmpty,
  type ColumnProfileStats,
  type ColumnQualitySummary,
  type DisplayedPreviewTable,
  type PqPreviewCallbacks,
  type PreviewMode,
  type StepPreviewDelta,
} from "./preview/dataModel.js";
import {
  buildPreviewHeaderDom,
  renderPreviewHeaderState,
  type PreviewHeaderRefs,
} from "./preview/header.js";
import {
  openPreviewCellContextMenu,
  openPreviewColumnContextMenu,
  openPreviewExportMenu,
} from "./preview/menus.js";
import {
  renderPreviewCrumbs,
  renderPreviewErrorInspectBar,
  renderPreviewFunction,
  renderPreviewList,
  renderPreviewProfileBar,
  renderPreviewRecord,
  renderPreviewTable,
  type CellPopulateHandlers,
} from "./preview/renderers.js";
import { sf } from "../sf.js";

export {
  computeColumnProfile,
  computePreviewDelta,
  formatCellText,
  formatPreviewAsCsv,
  formatPreviewAsJson,
  formatPreviewAsMarkdown,
  formatPreviewAsTsv,
  isCellEmpty,
  isCellError,
  mTypeGlyph,
  type ColumnProfileStats,
  type PqPreviewCallbacks,
  type PreviewMode,
  type PreviewRequestOptions,
  type StepPreviewDelta,
} from "./preview/dataModel.js";
export {
  buildInsertedStepSnippet,
  formatMColumnSelector,
  formatMLiteralValue,
  insertStepIntoMFormulaDetailed,
} from "./preview/mTransform.js";

export class PqPreviewPane {
  readonly root: HTMLElement;
  private readonly hdr: PreviewHeaderRefs;
  private readonly crumbsBar: HTMLElement;
  private readonly profileBar: HTMLElement;
  private readonly errorInspectBar: HTMLElement;
  private readonly bodyEl: HTMLElement;

  private mode: PreviewMode = "auto";
  private maxRows = 100;
  private activeStep: string | null = null;
  private drillPath: PowerQueryDrillStep[] = [];
  private currentReply: PowerQueryPreviewReply | null = null;
  private currentDelta: StepPreviewDelta | null = null;
  private filterQuery = "";
  private filterTimer: ReturnType<typeof setTimeout> | undefined;
  private filteredCountLabel: string | null = null;
  private selectedProfileCol: number | null = null;
  private sortColIdx: number | null = null;
  private sortDir: "asc" | "desc" | null = null;
  private wrapText = false;
  private autoPreview = false;
  private inspectedError: PowerQueryPreviewError | null = null;
  private collapsed = false;
  private busy = false;
  private requestSeq = 0;
  private queryLabel = "";
  private drillStale = false;
  private readonly qualityCache = new WeakMap<
    PowerQueryPreviewReply,
    Map<number, ColumnQualitySummary>
  >();
  private readonly profileCache = new WeakMap<
    PowerQueryPreviewReply,
    Map<number, ColumnProfileStats>
  >();
  private readonly lowerRowCache = new WeakMap<PowerQueryPreviewReply, string[][]>();

  constructor(private readonly callbacks: PqPreviewCallbacks) {
    this.root = document.createElement("div");
    this.root.className = "pq-preview-pane";
    this.root.dataset.sf = sf("xl-pq-preview");

    this.hdr = buildPreviewHeaderDom({
      initialMode: this.mode,
      initialMaxRows: this.maxRows,
      hasToggleMaximize: Boolean(this.callbacks.onToggleMaximize),
      onToggleCollapse: () => this.setCollapsed(!this.collapsed),
      onClearStepTarget: () => {
        if (!this.activeStep && !this.currentReply?.step) return;
        this.activeStep = null;
        this.drillPath = [];
        this.currentDelta = null;
        this.callbacks.onStepCleared?.();
        void this.triggerPreview(this.mode, null);
      },
      onRerun: () => {
        void this.triggerPreview();
      },
      onFilterInput: () => {
        this.syncFilterClearBtn();
        if (this.filterTimer !== undefined) clearTimeout(this.filterTimer);
        this.filterTimer = setTimeout(() => {
          this.filterTimer = undefined;
          this.filterQuery = this.hdr.filterInput.value;
          this.renderBody();
        }, 120);
      },
      onFilterClear: () => this.setFilterValue(""),
      onModeChange: (mode) => {
        this.mode = mode;
        if (this.currentReply) {
          void this.triggerPreview();
        }
      },
      onMaxRowsChange: (maxRows) => {
        this.maxRows = maxRows;
        if (this.currentReply) {
          void this.triggerPreview();
        }
      },
      onToggleWrap: () => {
        this.wrapText = !this.wrapText;
        this.bodyEl.classList.toggle("pq-grid-wrap-text", this.wrapText);
        return this.wrapText;
      },
      onToggleAutoPreview: () => {
        this.autoPreview = !this.autoPreview;
        return this.autoPreview;
      },
      onOpenExportMenu: () => {
        if (!this.currentReply) return;
        openPreviewExportMenu({
          reply: this.currentReply,
          anchor: this.hdr.exportBtn,
          filterQuery: this.filterQuery,
          getDisplayedTable: (r) => this.getDisplayedTable(r),
          copyToClipboard: (text, msg) => this.copyToClipboard(text, msg),
        });
      },
      onToggleMaximize: () => {
        if (this.collapsed) {
          this.setCollapsed(false);
        }
        const maximized = this.callbacks.onToggleMaximize?.() ?? false;
        this.syncMaximizedButton(maximized);
      },
    });

    this.crumbsBar = document.createElement("div");
    this.crumbsBar.className = "pq-preview-crumbs";
    this.crumbsBar.hidden = true;

    this.profileBar = document.createElement("div");
    this.profileBar.className = "pq-preview-profile";
    this.profileBar.hidden = true;

    this.errorInspectBar = document.createElement("div");
    this.errorInspectBar.className = "pq-preview-err-inspect";
    this.errorInspectBar.setAttribute("role", "alert");
    this.errorInspectBar.hidden = true;

    this.bodyEl = document.createElement("div");
    this.bodyEl.className = "pq-preview-body";

    this.root.append(
      this.hdr.head,
      this.crumbsBar,
      this.profileBar,
      this.errorInspectBar,
      this.bodyEl,
    );
    this.renderBody();
  }

  private copyToClipboard(text: string, successMsg: string): void {
    const clip = navigator.clipboard;
    if (!clip?.writeText) {
      this.callbacks.onStatus?.(uiT("ui.vbide.pq.preview.clipboardUnavailable"), true);
      return;
    }
    void clip.writeText(text).then(
      () => this.callbacks.onStatus?.(successMsg),
      () => this.callbacks.onStatus?.(uiT("ui.vbide.pq.preview.clipboardWriteFailed"), true),
    );
  }

  private syncFilterClearBtn(): void {
    this.hdr.filterClearBtn.hidden = this.hdr.filterInput.value.length === 0;
  }

  private setFilterValue(val: string): void {
    if (this.filterTimer !== undefined) {
      clearTimeout(this.filterTimer);
      this.filterTimer = undefined;
    }
    this.hdr.filterInput.value = val;
    this.filterQuery = val;
    this.syncFilterClearBtn();
    this.renderBody();
  }

  retranslate(maximized = false): void {
    this.hdr.retranslate({
      busy: this.busy,
      autoPreview: this.autoPreview,
      maximized,
    });
    this.renderHeader();
    this.renderCrumbs();
    this.renderBody();
  }

  syncMaximizedButton(maximized: boolean): void {
    if (!this.hdr.maxBtn) return;
    this.hdr.maxBtn.className = `pq-icon-btn codicon ${maximized ? "codicon-screen-normal" : "codicon-screen-full"}`;
    this.hdr.maxBtn.setAttribute("aria-pressed", String(maximized));
    this.hdr.maxBtn.title = maximized
      ? uiT("ui.vbide.pq.preview.restoreHeightTitle")
      : uiT("ui.vbide.pq.preview.maximizeTitle");
  }

  cancelInFlight(): void {
    this.requestSeq++;
    if (this.busy) {
      this.busy = false;
      this.hdr.runBtn.disabled = false;
      this.hdr.exportBtn.disabled = false;
      this.hdr.runBtn.textContent = uiT("ui.vbide.pq.preview.title");
      this.bodyEl.removeAttribute("aria-busy");
    }
  }

  setCollapsed(next: boolean): void {
    this.collapsed = next;
    this.root.classList.toggle("collapsed", next);
    this.hdr.collapseBtn.className = `pq-icon-btn codicon codicon-chevron-${next ? "right" : "down"}`;
    this.hdr.collapseBtn.setAttribute("aria-expanded", String(!next));
    this.crumbsBar.hidden = next || this.drillPath.length === 0;
    this.profileBar.hidden = next || this.selectedProfileCol === null;
    this.errorInspectBar.hidden = next || this.inspectedError === null;
    this.bodyEl.hidden = next;
    if (!next) {
      this.renderHeader();
      this.renderCrumbs();
      this.renderBody();
    }
    this.callbacks.onCollapsedChange?.(next);
  }

  isCollapsed(): boolean {
    return this.collapsed;
  }

  getActiveStep(): string | null {
    return this.activeStep;
  }

  setTargetQuery(
    queryName: string,
    cached?: PowerQueryPreviewReply | null,
    delta?: StepPreviewDelta | null,
  ): void {
    this.cancelInFlight();
    if (this.filterTimer !== undefined) {
      clearTimeout(this.filterTimer);
      this.filterTimer = undefined;
    }
    this.hdr.filterInput.value = "";
    this.filterQuery = "";
    this.syncFilterClearBtn();
    this.queryLabel = queryName;
    this.activeStep = null;
    this.drillPath = [];
    this.selectedProfileCol = null;
    this.sortColIdx = null;
    this.sortDir = null;
    this.inspectedError = null;
    this.filteredCountLabel = null;
    this.currentReply = cached ?? null;
    this.currentDelta = delta ?? null;
    this.renderHeader();
    this.renderCrumbs();
    this.renderBody();
  }

  setDelta(delta: StepPreviewDelta | null): void {
    this.currentDelta = delta;
    this.renderHeader();
  }

  refreshStaleIndicator(edited = false): void {
    if (edited && this.drillPath.length > 0 && this.currentReply?.ok) {
      this.drillStale = true;
    }
    const stale =
      this.drillPath.length > 0
        ? Boolean(this.currentReply?.ok && this.drillStale)
        : Boolean(this.currentReply?.ok && this.callbacks.isStale?.());
    this.hdr.staleBadge.hidden = !stale;
  }

  private clearFilterInput(): void {
    if (this.filterTimer !== undefined) {
      clearTimeout(this.filterTimer);
      this.filterTimer = undefined;
    }
    this.filterQuery = "";
    this.hdr.filterInput.value = "";
    this.hdr.filterClearBtn.hidden = true;
  }

  async triggerPreview(
    overrideMode?: PreviewMode,
    overrideStep?: string | null,
  ): Promise<PowerQueryPreviewReply | null> {
    if (overrideStep !== undefined) {
      this.activeStep = overrideStep;
      this.drillPath = [];
      this.currentDelta = null;
      this.drillStale = false;
      this.clearFilterInput();
    }
    const modeToUse =
      overrideMode ?? (this.activeStep || this.drillPath.length > 0 ? "live" : this.mode);
    const seq = ++this.requestSeq;
    this.busy = true;
    this.hdr.runBtn.disabled = true;
    this.hdr.exportBtn.disabled = true;
    this.hdr.runBtn.textContent = uiT("ui.vbide.pq.preview.running");
    this.bodyEl.setAttribute("aria-busy", "true");
    if (this.collapsed) this.setCollapsed(false);
    this.renderHeader();
    this.renderCrumbs();
    this.renderLoading();

    try {
      const reply = await this.callbacks.runPreview({
        mode: modeToUse,
        maxRows: this.maxRows,
        step: this.activeStep,
        drillPath: [...this.drillPath],
      });
      if (seq !== this.requestSeq) return null;
      this.currentReply = reply;
      if (this.drillPath.length > 0 && reply.ok) {
        this.drillStale = false;
      }
      this.selectedProfileCol = null;
      this.sortColIdx = null;
      this.sortDir = null;
      this.inspectedError = null;
      this.filteredCountLabel = null;
      this.renderHeader();
      this.renderCrumbs();
      this.renderBody();
      return reply;
    } catch (err) {
      if (seq !== this.requestSeq) return null;
      const msg = err instanceof Error ? err.message : String(err);
      this.currentReply = {
        ok: false,
        source: modeToUse,
        kind: "none",
        elapsedMs: 0,
        draft: false,
        truncated: false,
        refusal: msg,
      };
      this.selectedProfileCol = null;
      this.sortColIdx = null;
      this.sortDir = null;
      this.inspectedError = null;
      this.filteredCountLabel = null;
      this.renderHeader();
      this.renderCrumbs();
      this.renderBody();
      return this.currentReply;
    } finally {
      if (seq === this.requestSeq) {
        this.busy = false;
        this.hdr.runBtn.disabled = false;
        this.hdr.exportBtn.disabled = false;
        this.hdr.runBtn.textContent = uiT("ui.vbide.pq.preview.title");
        this.bodyEl.removeAttribute("aria-busy");
      }
    }
  }

  private renderLoading(): void {
    const note = document.createElement("div");
    note.className = "pq-preview-empty";
    const spin = document.createElement("span");
    spin.className = "codicon codicon-loading codicon-modifier-spin";
    const text = document.createElement("span");
    text.textContent = this.activeStep
      ? uiT("ui.vbide.pq.preview.evaluatingStep", { step: this.activeStep })
      : uiT("ui.vbide.pq.preview.loading");
    note.append(spin, text);
    this.bodyEl.replaceChildren(note);
  }

  private getCachedQuality(
    r: PowerQueryPreviewReply,
    rows: readonly (readonly unknown[])[],
    cIdx: number,
  ): ColumnQualitySummary {
    let map = this.qualityCache.get(r);
    if (!map) {
      map = new Map();
      this.qualityCache.set(r, map);
    }
    let q = map.get(cIdx);
    if (!q) {
      q = computeColumnQuality(rows, cIdx);
      map.set(cIdx, q);
    }
    return q;
  }

  private getCachedProfile(
    r: PowerQueryPreviewReply,
    col: PowerQueryPreviewColumn,
    rows: readonly (readonly unknown[])[],
    cIdx: number,
  ): ColumnProfileStats {
    let map = this.profileCache.get(r);
    if (!map) {
      map = new Map();
      this.profileCache.set(r, map);
    }
    let p = map.get(cIdx);
    if (!p) {
      p = computeColumnProfile(col, rows, cIdx);
      map.set(cIdx, p);
    }
    return p;
  }

  private getLowerRows(r: PowerQueryPreviewReply, colCount: number): string[][] {
    let cached = this.lowerRowCache.get(r);
    if (!cached) {
      const allRows = r.rows ?? [];
      cached = new Array<string[]>(allRows.length);
      for (let i = 0; i < allRows.length; i++) {
        const row = allRows[i]!;
        const limit = Math.min(colCount, row.length);
        const lower = new Array<string>(limit);
        for (let c = 0; c < limit; c++) {
          lower[c] = formatCellText(row[c]).toLowerCase();
        }
        cached[i] = lower;
      }
      this.lowerRowCache.set(r, cached);
    }
    return cached;
  }

  private getDisplayedTable(r: PowerQueryPreviewReply): DisplayedPreviewTable {
    const allCols = r.columns ?? [];
    const visibleColCount = r.visibleColumns ?? allCols.length;
    const cols = allCols.slice(0, visibleColCount);
    const allRows = r.rows ?? [];
    const needle = this.filterQuery.trim().toLowerCase();

    const matchingColIndices: number[] = [];
    for (let c = 0; c < cols.length; c++) {
      if (!needle || cols[c]!.name.toLowerCase().includes(needle)) {
        matchingColIndices.push(c);
      }
    }

    const filteredRows: { origRowIdx: number; cells: readonly unknown[] }[] = [];
    if (!needle) {
      for (let i = 0; i < allRows.length; i++) {
        filteredRows.push({ origRowIdx: i, cells: allRows[i]! });
      }
    } else {
      const lowerRows = this.getLowerRows(r, cols.length);
      for (let i = 0; i < allRows.length; i++) {
        const lower = lowerRows[i]!;
        let matched = false;
        for (let c = 0; c < lower.length; c++) {
          if (lower[c]!.includes(needle)) {
            matched = true;
            break;
          }
        }
        if (matched) {
          filteredRows.push({ origRowIdx: i, cells: allRows[i]! });
        }
      }
    }

    const colOnlyFilter = Boolean(
      needle && matchingColIndices.length > 0 && filteredRows.length === 0,
    );
    const displayColIndices = colOnlyFilter ? matchingColIndices : cols.map((_, i) => i);
    const displayCols = displayColIndices.map((i) => cols[i]!);
    const displayRows = colOnlyFilter
      ? allRows.map((cells, origRowIdx) => ({ origRowIdx, cells }))
      : filteredRows;

    // Optional client-side sort (preserving origRowIdx so cell drill-down targets the real row,
    // and keeping empty/null cells at the bottom in both ascending and descending order!)
    if (this.sortColIdx !== null && this.sortDir !== null && this.sortColIdx < cols.length) {
      const sCol = this.sortColIdx;
      const mult = this.sortDir === "asc" ? 1 : -1;
      displayRows.sort((a, b) => {
        const av = sCol < a.cells.length ? a.cells[sCol] : null;
        const bv = sCol < b.cells.length ? b.cells[sCol] : null;
        const aEmpty = isCellEmpty(av);
        const bEmpty = isCellEmpty(bv);
        if (aEmpty && bEmpty) return a.origRowIdx - b.origRowIdx;
        if (aEmpty) return 1;
        if (bEmpty) return -1;
        return comparePreviewCells(av, bv) * mult || a.origRowIdx - b.origRowIdx;
      });
    }

    return { cols, allRows, displayColIndices, displayCols, displayRows, colOnlyFilter, needle };
  }

  private renderHeader(): void {
    renderPreviewHeaderState({
      hdr: this.hdr,
      reply: this.currentReply,
      activeStep: this.activeStep,
      currentDelta: this.currentDelta,
      filteredCountLabel: this.filteredCountLabel,
      refreshStaleIndicator: () => this.refreshStaleIndicator(),
    });
  }

  private renderCrumbs(): void {
    renderPreviewCrumbs({
      crumbsBar: this.crumbsBar,
      collapsed: this.collapsed,
      drillPath: this.drillPath,
      activeStep: this.activeStep,
      queryLabel: this.queryLabel,
      onResetRoot: () => {
        this.drillPath = [];
        void this.triggerPreview("live");
      },
      onSliceTo: (targetLen) => {
        this.drillPath = this.drillPath.slice(0, targetLen);
        void this.triggerPreview("live");
      },
    });
  }

  private renderProfileBar(
    r: PowerQueryPreviewReply,
    cols: readonly PowerQueryPreviewColumn[],
    rows: readonly (readonly unknown[])[],
  ): void {
    renderPreviewProfileBar({
      profileBar: this.profileBar,
      collapsed: this.collapsed,
      selectedProfileCol: this.selectedProfileCol,
      cols,
      getStats: (col, colIdx) => this.getCachedProfile(r, col, rows, colIdx),
      filterQuery: this.filterQuery,
      onClose: () => {
        const prevCol = this.selectedProfileCol;
        this.selectedProfileCol = null;
        this.syncHeaderSelectionInPlace();
        this.profileBar.hidden = true;
        if (prevCol !== null) {
          this.bodyEl
            .querySelector<HTMLElement>(`th.pq-grid-colhead[data-col="${prevCol}"]`)
            ?.focus();
        }
      },
      onSetFilter: (val) => this.setFilterValue(val),
    });
  }

  private syncHeaderSelectionInPlace(): void {
    const headers = this.bodyEl.querySelectorAll<HTMLElement>("th.pq-grid-colhead[data-col]");
    for (const th of headers) {
      const cIdx = Number(th.dataset.col);
      const selected = this.selectedProfileCol === cIdx;
      th.classList.toggle("selected", selected);
      if (selected) th.setAttribute("aria-current", "true");
      else th.removeAttribute("aria-current");
    }
  }

  private renderErrorInspectBar(): void {
    renderPreviewErrorInspectBar({
      errorInspectBar: this.errorInspectBar,
      collapsed: this.collapsed,
      inspectedError: this.inspectedError,
      onDismiss: () => {
        this.inspectedError = null;
        this.errorInspectBar.hidden = true;
      },
    });
  }

  private getCellHandlers(): CellPopulateHandlers {
    return {
      onInspectError: (err) => {
        this.inspectedError = err;
        this.renderErrorInspectBar();
      },
      onDrill: (hop) => {
        this.drillPath = [...this.drillPath, hop];
        this.clearFilterInput();
        void this.triggerPreview("live");
      },
    };
  }

  private insertAndMaybePreview(stepName: string, expression: string): void {
    const inserted = this.callbacks.onInsertStep?.(stepName, expression);
    if (inserted !== false && this.autoPreview) {
      void this.triggerPreview("live");
    }
  }

  private renderBody(): void {
    if (this.collapsed) return;
    this.renderErrorInspectBar();

    const r = this.currentReply;
    const filterable = Boolean(
      r?.ok && (r.kind === "table" || r.kind === "record" || r.kind === "list"),
    );
    this.hdr.filterInput.disabled = !filterable;
    if (!filterable) {
      this.hdr.filterClearBtn.hidden = true;
    }
    if (!r) {
      this.profileBar.hidden = true;
      const empty = document.createElement("div");
      empty.className = "pq-preview-empty";
      const msg = document.createElement("span");
      msg.textContent = uiT("ui.vbide.pq.preview.emptyHint");
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "modal-button primary";
      btn.textContent = uiT("ui.vbide.pq.preview.runPreview");
      btn.addEventListener("click", () => {
        void this.triggerPreview();
      });
      empty.append(msg, btn);
      this.bodyEl.replaceChildren(empty);
      return;
    }

    if (!r.ok) {
      this.profileBar.hidden = true;
      const box = document.createElement("div");
      box.className = "pq-preview-empty";
      const msg = document.createElement("span");
      msg.textContent = r.refusal
        ? localizeHostMessage(r.refusal, uiT)
        : uiT("ui.vbide.pq.preview.unavailable");
      box.appendChild(msg);
      if (r.source === "loaded") {
        const liveBtn = document.createElement("button");
        liveBtn.type = "button";
        liveBtn.className = "modal-button primary";
        liveBtn.textContent = uiT("ui.vbide.pq.preview.evaluateLive");
        liveBtn.addEventListener("click", () => {
          void this.triggerPreview("live");
        });
        box.appendChild(liveBtn);
      }
      this.bodyEl.replaceChildren(box);
      return;
    }

    if (r.kind === "error") {
      this.profileBar.hidden = true;
      const card = document.createElement("div");
      card.className = "pq-preview-error-card";
      const title = document.createElement("div");
      title.className = "pq-preview-error-title";
      const rawReason = r.evaluationError?.reason;
      title.textContent =
        !rawReason || rawReason === "EvaluationError"
          ? uiT("ui.vbide.pq.preview.evaluationError")
          : localizeHostMessage(rawReason, uiT);
      const msg = document.createElement("div");
      msg.className = "pq-preview-error-msg";
      msg.textContent = r.evaluationError?.message
        ? localizeHostMessage(r.evaluationError.message, uiT)
        : uiT("ui.vbide.pq.preview.evalErrorDefault");
      card.append(title, msg);
      if (r.evaluationError?.detail) {
        const det = document.createElement("div");
        det.className = "pq-preview-error-detail";
        det.textContent = localizeHostMessage(r.evaluationError.detail, uiT);
        card.appendChild(det);
      }
      this.bodyEl.replaceChildren(card);
      return;
    }

    if (r.kind === "table") {
      const view = this.getDisplayedTable(r);
      this.filteredCountLabel = view.needle
        ? view.colOnlyFilter
          ? uiT("ui.vbide.pq.preview.filteredColsRows", {
              shownCols: formatLocaleNumber(view.displayColIndices.length),
              totalCols: formatLocaleNumber(view.cols.length),
              rows: formatLocaleNumber(view.allRows.length),
            })
          : uiT("ui.vbide.pq.preview.filteredRows", {
              shown: formatLocaleNumber(view.displayRows.length),
              total: formatLocaleNumber(view.allRows.length),
            })
        : null;
      this.renderHeader();
      this.renderProfileBar(r, view.cols, view.allRows);

      const canInsertStep = Boolean(
        this.callbacks.onInsertStep && this.drillPath.length === 0 && !this.activeStep,
      );
      renderPreviewTable({
        bodyEl: this.bodyEl,
        view,
        filterQuery: this.filterQuery,
        selectedProfileCol: this.selectedProfileCol,
        sortColIdx: this.sortColIdx,
        sortDir: this.sortDir,
        getQuality: (cIdx) => this.getCachedQuality(r, view.allRows, cIdx),
        onToggleProfile: (cIdx, shiftKey) => {
          if (shiftKey) {
            this.cycleColumnSort(cIdx);
            return;
          }
          this.selectedProfileCol = this.selectedProfileCol === cIdx ? null : cIdx;
          // Toggle selection in place without rebuilding the table DOM or resetting scroll position!
          this.syncHeaderSelectionInPlace();
          this.renderProfileBar(r, view.cols, view.allRows);
        },
        onColumnContextMenu: (x, y, col, cIdx, allCols, allRows) => {
          openPreviewColumnContextMenu({
            x,
            y,
            col,
            cIdx,
            allCols,
            allRows,
            sortColIdx: this.sortColIdx,
            sortDir: this.sortDir,
            canInsertStep,
            onSetSort: (colIdx, dir) => {
              this.sortColIdx = colIdx;
              this.sortDir = dir;
              this.renderBody();
            },
            copyToClipboard: (text, msg) => this.copyToClipboard(text, msg),
            insertAndMaybePreview: (stepName, expr) => this.insertAndMaybePreview(stepName, expr),
          });
        },
        onCellContextMenu: (x, y, col, cell, row, allCols, allRows) => {
          openPreviewCellContextMenu({
            x,
            y,
            col,
            cell,
            row,
            allCols,
            allRows,
            canInsertStep,
            copyToClipboard: (text, msg) => this.copyToClipboard(text, msg),
            insertAndMaybePreview: (stepName, expr) => this.insertAndMaybePreview(stepName, expr),
          });
        },
        cellHandlers: this.getCellHandlers(),
      });
      return;
    }

    this.profileBar.hidden = true;

    if (r.kind === "record") {
      this.filteredCountLabel = renderPreviewRecord({
        bodyEl: this.bodyEl,
        reply: r,
        filterQuery: this.filterQuery,
        cellHandlers: this.getCellHandlers(),
      });
      this.renderHeader();
      return;
    }

    if (r.kind === "list") {
      this.filteredCountLabel = renderPreviewList({
        bodyEl: this.bodyEl,
        reply: r,
        filterQuery: this.filterQuery,
        cellHandlers: this.getCellHandlers(),
      });
      this.renderHeader();
      return;
    }

    if (r.kind === "function") {
      renderPreviewFunction(this.bodyEl, r);
      return;
    }

    if (r.kind === "binary") {
      const card = document.createElement("div");
      card.className = "pq-preview-scalar-card";
      const pill = document.createElement("span");
      pill.className = "pq-pill";
      pill.textContent = uiT("ui.vbide.pq.preview.binary");
      const val = document.createElement("code");
      val.textContent = uiT("ui.vbide.pq.preview.bytes", {
        count: formatLocaleNumber(r.byteLength ?? 0),
      });
      card.append(pill, val);
      this.bodyEl.replaceChildren(card);
      return;
    }

    // Scalar value
    const card = document.createElement("div");
    card.className = "pq-preview-scalar-card";
    const pill = document.createElement("span");
    pill.className = "pq-pill";
    pill.textContent = r.valueTypeName ?? uiT("ui.vbide.pq.preview.scalar");
    const val = document.createElement("code");
    val.className = "pq-preview-scalar-val";
    val.textContent = formatCellText(r.value);
    const copyBtn = document.createElement("button");
    copyBtn.type = "button";
    copyBtn.className = "pq-mini-btn";
    copyBtn.textContent = uiT("ui.vbide.edit.copy");
    copyBtn.addEventListener("click", () => {
      this.copyToClipboard(formatCellText(r.value), uiT("ui.vbide.pq.preview.copiedScalarValue"));
    });
    card.append(pill, val, copyBtn);
    this.bodyEl.replaceChildren(card);
  }

  private cycleColumnSort(cIdx: number): void {
    const prevWrap = this.bodyEl.querySelector<HTMLElement>(".pq-grid-wrap");
    const prevScrollLeft = prevWrap?.scrollLeft ?? 0;
    const prevScrollTop = prevWrap?.scrollTop ?? 0;
    if (this.sortColIdx !== cIdx) {
      this.sortColIdx = cIdx;
      this.sortDir = "asc";
    } else if (this.sortDir === "asc") {
      this.sortDir = "desc";
    } else {
      this.sortColIdx = null;
      this.sortDir = null;
    }
    this.renderBody();
    const nextWrap = this.bodyEl.querySelector<HTMLElement>(".pq-grid-wrap");
    if (nextWrap) {
      nextWrap.scrollLeft = prevScrollLeft;
      nextWrap.scrollTop = prevScrollTop;
    }
    this.bodyEl
      .querySelector<HTMLElement>(`th.pq-grid-colhead[data-col="${cIdx}"]`)
      ?.focus({ preventScroll: true });
  }

  dispose(): void {
    closeContextMenu();
    if (this.filterTimer !== undefined) {
      clearTimeout(this.filterTimer);
      this.filterTimer = undefined;
    }
    this.cancelInFlight();
    this.root.remove();
  }
}
