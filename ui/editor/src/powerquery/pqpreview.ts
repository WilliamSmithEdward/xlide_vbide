import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { formatMIdentifier } from "./mCatalog.js";
import { parseMDocument } from "./mParser.js";
import type {
  PowerQueryDrillStep,
  PowerQueryPreviewColumn,
  PowerQueryPreviewError,
  PowerQueryPreviewReply,
} from "./pqStore.js";

export type PreviewMode = "auto" | "loaded" | "live";

export interface PreviewRequestOptions {
  readonly mode: PreviewMode;
  readonly maxRows: number;
  readonly step: string | null;
  readonly drillPath: readonly PowerQueryDrillStep[];
}

export interface PqPreviewCallbacks {
  readonly runPreview: (opts: PreviewRequestOptions) => Promise<PowerQueryPreviewReply>;
  readonly onInsertStep?: (stepName: string, mExpression: string) => void;
  readonly onStatus?: (text: string, isError?: boolean) => void;
  readonly isStale?: () => boolean;
}

export interface ColumnProfileStats {
  readonly name: string;
  readonly typeName: string;
  readonly total: number;
  readonly valid: number;
  readonly empty: number;
  readonly errors: number;
  readonly distinct: number;
  readonly unique: number;
  readonly min: string | null;
  readonly max: string | null;
  readonly topValues: readonly { readonly label: string; readonly count: number }[];
}

export interface StepPreviewDelta {
  readonly colDiff: number;
  readonly rowDiff: number | null;
  readonly typeChanges: number;
  readonly errorDiff: number;
  readonly badges: readonly string[];
}

interface TaggedCell {
  readonly __xlide: string;
  readonly text?: string;
  readonly reason?: string;
  readonly message?: string;
  readonly detail?: string | null;
  readonly cols?: number;
  readonly fields?: number;
  readonly count?: number;
  readonly hasMore?: boolean;
  readonly bytes?: number;
}

function asTaggedCell(val: unknown): TaggedCell | null {
  if (val && typeof val === "object" && !Array.isArray(val) && "__xlide" in val) {
    return val as TaggedCell;
  }
  return null;
}

export function isCellError(val: unknown): boolean {
  return asTaggedCell(val)?.__xlide === "error";
}

export function isCellEmpty(val: unknown): boolean {
  return val === null || val === undefined || val === "";
}

export function formatCellText(val: unknown): string {
  if (val === null || val === undefined) return "null";
  if (typeof val === "string") return val;
  if (typeof val === "number") return Number.isFinite(val) ? String(val) : String(val);
  if (typeof val === "boolean") return val ? "TRUE" : "FALSE";
  const tag = asTaggedCell(val);
  if (tag) {
    switch (tag.__xlide) {
      case "date":
      case "datetime":
      case "datetimezone":
      case "time":
      case "duration":
      case "specialNumber":
      case "type":
        return tag.text ?? "";
      case "table":
        return `Table (${tag.cols ?? 0} cols)`;
      case "record":
        return `Record (${tag.fields ?? 0} fields)`;
      case "list":
        return `List (${tag.count ?? 0}${tag.hasMore ? "+" : ""} items)`;
      case "binary":
        return `Binary (${(tag.bytes ?? 0).toLocaleString()} B)`;
      case "function":
        return "Function";
      case "error":
        return `Error: ${tag.reason ?? "Error"}`;
    }
  }
  try {
    return JSON.stringify(val);
  } catch {
    return String(val);
  }
}

export function mTypeGlyph(typeName: string, kind: string): { label: string; tone: string } {
  const lower = `${typeName} ${kind}`.toLowerCase();
  if (lower.includes("int64") || lower.includes("int32") || lower.includes("int16") || lower.includes("byte")) {
    return { label: "123", tone: "num" };
  }
  if (lower.includes("currency")) return { label: "$", tone: "num" };
  if (lower.includes("percentage")) return { label: "%", tone: "num" };
  if (lower.includes("number") || lower.includes("double") || lower.includes("single") || lower.includes("decimal")) {
    return { label: "1.2", tone: "num" };
  }
  if (lower.includes("datetimezone")) return { label: "DTZ", tone: "date" };
  if (lower.includes("datetime")) return { label: "DT", tone: "date" };
  if (lower.includes("date")) return { label: "Date", tone: "date" };
  if (lower.includes("time")) return { label: "Time", tone: "date" };
  if (lower.includes("duration")) return { label: "Dur", tone: "date" };
  if (lower.includes("logical")) return { label: "T/F", tone: "bool" };
  if (lower.includes("text")) return { label: "ABC", tone: "text" };
  if (lower.includes("binary")) return { label: "BIN", tone: "other" };
  if (lower.includes("table")) return { label: "Tbl", tone: "other" };
  if (lower.includes("record")) return { label: "Rec", tone: "other" };
  if (lower.includes("list")) return { label: "Lst", tone: "other" };
  return { label: "any", tone: "any" };
}

export function computeColumnProfile(
  col: PowerQueryPreviewColumn,
  rows: readonly (readonly unknown[])[],
  colIdx: number,
): ColumnProfileStats {
  let valid = 0;
  let empty = 0;
  let errors = 0;
  const freq = new Map<string, number>();
  let minNum: number | null = null;
  let maxNum: number | null = null;
  let minStr: string | null = null;
  let maxStr: string | null = null;
  let allNumeric = true;

  for (const row of rows) {
    const cell = colIdx < row.length ? row[colIdx] : null;
    if (isCellError(cell)) {
      errors++;
      continue;
    }
    if (isCellEmpty(cell)) {
      empty++;
      continue;
    }
    valid++;
    const label = formatCellText(cell);
    freq.set(label, (freq.get(label) ?? 0) + 1);

    if (typeof cell === "number" && Number.isFinite(cell)) {
      if (minNum === null || cell < minNum) minNum = cell;
      if (maxNum === null || cell > maxNum) maxNum = cell;
    } else {
      allNumeric = false;
    }
    if (minStr === null || label < minStr) minStr = label;
    if (maxStr === null || label > maxStr) maxStr = label;
  }

  let unique = 0;
  for (const c of freq.values()) {
    if (c === 1) unique++;
  }

  const topValues = Array.from(freq.entries())
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
    .slice(0, 5)
    .map(([label, count]) => ({ label, count }));

  return {
    name: col.name,
    typeName: col.typeName,
    total: rows.length,
    valid,
    empty,
    errors,
    distinct: freq.size,
    unique,
    min: valid === 0 ? null : allNumeric && minNum !== null ? String(minNum) : minStr,
    max: valid === 0 ? null : allNumeric && maxNum !== null ? String(maxNum) : maxStr,
    topValues,
  };
}

export function computePreviewDelta(
  prev: PowerQueryPreviewReply | undefined,
  cur: PowerQueryPreviewReply | undefined,
): StepPreviewDelta | null {
  if (!prev || !cur || !prev.ok || !cur.ok || prev.kind !== "table" || cur.kind !== "table") {
    return null;
  }
  const prevCols = prev.columns ?? [];
  const curCols = cur.columns ?? [];
  const colDiff = (cur.totalColumns ?? curCols.length) - (prev.totalColumns ?? prevCols.length);

  const prevTypeMap = new Map(prevCols.map((c) => [c.name, c.typeName]));
  let typeChanges = 0;
  for (const c of curCols) {
    const pt = prevTypeMap.get(c.name);
    if (pt && pt !== c.typeName) typeChanges++;
  }

  const prevCount = prev.totalRows ?? (prev.truncated ? null : (prev.rows?.length ?? 0));
  const curCount = cur.totalRows ?? (cur.truncated ? null : (cur.rows?.length ?? 0));
  const rowDiff = prevCount !== null && curCount !== null ? curCount - prevCount : null;

  const countErrors = (rows: readonly (readonly unknown[])[] | null | undefined): number => {
    let n = 0;
    for (const r of rows ?? []) {
      for (const c of r) if (isCellError(c)) n++;
    }
    return n;
  };
  const errorDiff = countErrors(cur.rows) - countErrors(prev.rows);

  const badges: string[] = [];
  if (colDiff !== 0) badges.push(`${colDiff > 0 ? "+" : ""}${colDiff} col${Math.abs(colDiff) === 1 ? "" : "s"}`);
  if (rowDiff !== null && rowDiff !== 0) badges.push(`${rowDiff > 0 ? "+" : ""}${rowDiff} row${Math.abs(rowDiff) === 1 ? "" : "s"}`);
  if (typeChanges > 0) badges.push(`${typeChanges} type${typeChanges === 1 ? "" : "s"} changed`);
  if (errorDiff !== 0) badges.push(`${errorDiff > 0 ? "+" : ""}${errorDiff} error${Math.abs(errorDiff) === 1 ? "" : "s"}`);

  return { colDiff, rowDiff, typeChanges, errorDiff, badges };
}

export function formatPreviewAsCsv(
  columns: readonly PowerQueryPreviewColumn[],
  rows: readonly (readonly unknown[])[],
): string {
  const esc = (s: string): string =>
    /[",\r\n]/.test(s) ? `"${s.replace(/"/g, "\"\"")}"` : s;
  const out: string[] = [columns.map((c) => esc(c.name)).join(",")];
  for (const row of rows) {
    out.push(
      columns
        .map((_, idx) => {
          const val = idx < row.length ? row[idx] : null;
          return val === null || val === undefined ? "" : esc(formatCellText(val));
        })
        .join(","),
    );
  }
  return out.join("\r\n");
}

function escapeMQuotedText(text: string): string {
  return `"${text.replace(/"/g, "\"\"")}"`;
}

export function buildInsertedStepSnippet(
  action: "filterNotNull" | "sortAsc" | "sortDesc" | "removeColumn" | "changeType",
  prevStepIdent: string,
  columnName: string,
  targetMType = "type text",
): { stepName: string; expression: string } {
  const colText = escapeMQuotedText(columnName);
  const colBracket = `[${columnName}]`;
  switch (action) {
    case "filterNotNull":
      return {
        stepName: "Filtered Rows",
        expression: `Table.SelectRows(${prevStepIdent}, each ${colBracket} <> null and ${colBracket} <> "")`,
      };
    case "sortAsc":
      return {
        stepName: "Sorted Rows",
        expression: `Table.Sort(${prevStepIdent}, {{${colText}, Order.Ascending}})`,
      };
    case "sortDesc":
      return {
        stepName: "Sorted Rows",
        expression: `Table.Sort(${prevStepIdent}, {{${colText}, Order.Descending}})`,
      };
    case "removeColumn":
      return {
        stepName: "Removed Columns",
        expression: `Table.RemoveColumns(${prevStepIdent}, {${colText}})`,
      };
    case "changeType":
      return {
        stepName: "Changed Type",
        expression: `Table.TransformColumnTypes(${prevStepIdent}, {{${colText}, ${targetMType}}})`,
      };
  }
}

export function formatMColumnSelector(columnName: string): string {
  return `[${columnName}]`;
}

export function formatMLiteralValue(val: unknown): string {
  if (val === null || val === undefined) return "null";
  if (typeof val === "boolean") return val ? "true" : "false";
  if (typeof val === "number") return Number.isFinite(val) ? String(val) : "null";
  if (typeof val === "string") return escapeMQuotedText(val);
  const tag = asTaggedCell(val);
  if (tag?.__xlide === "date" && tag.text) {
    const parts = tag.text.split("-").map(Number);
    if (parts.length === 3 && parts.every((n) => Number.isFinite(n))) {
      return `#date(${parts[0]}, ${parts[1]}, ${parts[2]})`;
    }
  }
  return escapeMQuotedText(formatCellText(val));
}

export function insertStepIntoMFormula(
  formula: string,
  baseStepName: string,
  expressionTemplate: string,
  indentUnit = "    ",
): string | null {
  const analysis = parseMDocument(formula);
  const letScope = analysis.scopes.find((s) => s.kind === "let" && s.parentId === 0);
  if (!letScope || letScope.bindings.length === 0) return null;

  const existingNames = new Set(letScope.bindings.map((b) => b.name.toLowerCase()));
  let chosen = baseStepName;
  let suffix = 1;
  while (existingNames.has(chosen.toLowerCase())) {
    chosen = `${baseStepName} ${suffix++}`;
  }

  const resultStep = letScope.bindings.find((b) => b.isResultStep) ?? letScope.bindings[letScope.bindings.length - 1]!;
  const prevIdent = formatMIdentifier(resultStep.name);
  const newIdent = formatMIdentifier(chosen);
  const expr = expressionTemplate.replace(/__PREV__/g, prevIdent);

  let pDepth = 0;
  let bDepth = 0;
  let cDepth = 0;
  let letDepth = 0;
  let inTokStart = -1;
  for (const tok of analysis.tokens) {
    if (tok.kind === "punct") {
      if (tok.value === "(") pDepth++;
      else if (tok.value === ")" && pDepth > 0) pDepth--;
      else if (tok.value === "[") bDepth++;
      else if (tok.value === "]" && bDepth > 0) bDepth--;
      else if (tok.value === "{") cDepth++;
      else if (tok.value === "}" && cDepth > 0) cDepth--;
    } else if (tok.kind === "keyword" && pDepth === 0 && bDepth === 0 && cDepth === 0) {
      if (tok.value === "let") letDepth++;
      else if (tok.value === "in") {
        if (letDepth === 1) {
          inTokStart = tok.start;
          break;
        }
        if (letDepth > 1) letDepth--;
      }
    }
  }
  if (inTokStart < 0) return null;

  const eol = formula.includes("\r\n") ? "\r\n" : "\n";
  const beforeIn = formula.slice(0, inTokStart).replace(/[ \t\r\n]+$/, "");
  const needsComma = !beforeIn.endsWith(",");
  return `${beforeIn}${needsComma ? "," : ""}${eol}${indentUnit}${newIdent} = ${expr}${eol}in${eol}${indentUnit}${newIdent}`;
}

export class PqPreviewPane {
  readonly root: HTMLElement;
  private readonly sourceBadge: HTMLElement;
  private readonly targetBadge: HTMLElement;
  private readonly deltaBadge: HTMLElement;
  private readonly staleBadge: HTMLElement;
  private readonly statsBadge: HTMLElement;
  private readonly filterInput: HTMLInputElement;
  private readonly modeSelect: HTMLSelectElement;
  private readonly rowsSelect: HTMLSelectElement;
  private readonly runBtn: HTMLButtonElement;
  private readonly collapseBtn: HTMLButtonElement;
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
  private selectedProfileCol: number | null = null;
  private inspectedError: PowerQueryPreviewError | null = null;
  private collapsed = false;
  private busy = false;
  private requestSeq = 0;
  private queryLabel = "";

  constructor(private readonly callbacks: PqPreviewCallbacks) {
    this.root = document.createElement("div");
    this.root.className = "pq-preview-pane";

    const head = document.createElement("div");
    head.className = "pq-preview-head";

    const left = document.createElement("div");
    left.className = "pq-preview-head-left";

    this.collapseBtn = document.createElement("button");
    this.collapseBtn.type = "button";
    this.collapseBtn.className = "pq-icon-btn codicon codicon-chevron-down";
    this.collapseBtn.title = "Collapse / expand data preview";
    this.collapseBtn.setAttribute("aria-label", "Toggle data preview");
    this.collapseBtn.addEventListener("click", () => this.setCollapsed(!this.collapsed));

    const title = document.createElement("span");
    title.className = "pq-preview-title";
    title.textContent = "Preview";

    this.sourceBadge = document.createElement("span");
    this.sourceBadge.className = "pq-pill";
    this.sourceBadge.hidden = true;

    this.targetBadge = document.createElement("span");
    this.targetBadge.className = "pq-pill accent";
    this.targetBadge.hidden = true;

    this.deltaBadge = document.createElement("span");
    this.deltaBadge.className = "pq-pill pq-delta-pill";
    this.deltaBadge.hidden = true;

    this.staleBadge = document.createElement("span");
    this.staleBadge.className = "pq-pill pq-stale-pill";
    this.staleBadge.textContent = "Stale";
    this.staleBadge.hidden = true;

    this.statsBadge = document.createElement("span");
    this.statsBadge.className = "pq-preview-stats";

    left.append(
      this.collapseBtn,
      title,
      this.sourceBadge,
      this.targetBadge,
      this.deltaBadge,
      this.staleBadge,
      this.statsBadge,
    );

    const right = document.createElement("div");
    right.className = "pq-preview-head-right";

    this.filterInput = document.createElement("input");
    this.filterInput.type = "search";
    this.filterInput.className = "modal-text-input pq-preview-filter";
    this.filterInput.placeholder = "Filter rows / find column...";
    this.filterInput.setAttribute("aria-label", "Filter preview rows or columns");
    this.filterInput.dataset.escapeClear = "true";
    this.filterInput.addEventListener("input", () => {
      this.filterQuery = this.filterInput.value;
      this.renderBody();
    });

    this.modeSelect = document.createElement("select");
    this.modeSelect.className = "pq-preview-select";
    this.modeSelect.setAttribute("aria-label", "Preview source mode");
    for (const [val, label] of [
      ["auto", "Auto"],
      ["loaded", "Loaded only"],
      ["live", "Live Mashup"],
    ] as const) {
      const opt = document.createElement("option");
      opt.value = val;
      opt.textContent = label;
      this.modeSelect.appendChild(opt);
    }
    this.modeSelect.value = this.mode;
    this.modeSelect.addEventListener("change", () => {
      this.mode = this.modeSelect.value as PreviewMode;
    });

    this.rowsSelect = document.createElement("select");
    this.rowsSelect.className = "pq-preview-select";
    this.rowsSelect.setAttribute("aria-label", "Preview row limit");
    for (const n of [50, 100, 500, 1000]) {
      const opt = document.createElement("option");
      opt.value = String(n);
      opt.textContent = `${n} rows`;
      this.rowsSelect.appendChild(opt);
    }
    this.rowsSelect.value = String(this.maxRows);
    this.rowsSelect.addEventListener("change", () => {
      this.maxRows = Number(this.rowsSelect.value) || 100;
    });

    this.runBtn = document.createElement("button");
    this.runBtn.type = "button";
    this.runBtn.className = "modal-button pq-preview-run";
    this.runBtn.textContent = "Preview";
    this.runBtn.title = "Run live data preview (Ctrl+Enter)";
    this.runBtn.addEventListener("click", () => {
      void this.triggerPreview();
    });

    right.append(this.filterInput, this.modeSelect, this.rowsSelect, this.runBtn);
    head.append(left, right);

    this.crumbsBar = document.createElement("div");
    this.crumbsBar.className = "pq-preview-crumbs";
    this.crumbsBar.hidden = true;

    this.profileBar = document.createElement("div");
    this.profileBar.className = "pq-preview-profile";
    this.profileBar.hidden = true;

    this.errorInspectBar = document.createElement("div");
    this.errorInspectBar.className = "pq-preview-err-inspect";
    this.errorInspectBar.hidden = true;

    this.bodyEl = document.createElement("div");
    this.bodyEl.className = "pq-preview-body";

    this.root.append(head, this.crumbsBar, this.profileBar, this.errorInspectBar, this.bodyEl);
    this.renderBody();
  }

  setCollapsed(next: boolean): void {
    this.collapsed = next;
    this.root.classList.toggle("collapsed", next);
    this.collapseBtn.className = `pq-icon-btn codicon codicon-chevron-${next ? "right" : "down"}`;
    this.crumbsBar.hidden = next || this.drillPath.length === 0;
    this.profileBar.hidden = next || this.selectedProfileCol === null;
    this.errorInspectBar.hidden = next || this.inspectedError === null;
    this.bodyEl.hidden = next;
  }

  isCollapsed(): boolean {
    return this.collapsed;
  }

  getActiveStep(): string | null {
    return this.activeStep;
  }

  setTargetQuery(queryName: string, cached?: PowerQueryPreviewReply | null, delta?: StepPreviewDelta | null): void {
    this.queryLabel = queryName;
    this.activeStep = null;
    this.drillPath = [];
    this.selectedProfileCol = null;
    this.inspectedError = null;
    this.currentReply = cached ?? null;
    this.currentDelta = delta ?? null;
    this.renderHeader();
    this.renderCrumbs();
    this.renderBody();
  }

  setStepTarget(step: string | null): void {
    this.activeStep = step;
    this.drillPath = [];
    this.selectedProfileCol = null;
    this.inspectedError = null;
    this.renderHeader();
    this.renderCrumbs();
  }

  setDelta(delta: StepPreviewDelta | null): void {
    this.currentDelta = delta;
    this.renderHeader();
  }

  refreshStaleIndicator(): void {
    const stale = Boolean(this.currentReply?.ok && this.callbacks.isStale?.());
    this.staleBadge.hidden = !stale;
  }

  async triggerPreview(overrideMode?: PreviewMode, overrideStep?: string | null): Promise<PowerQueryPreviewReply | null> {
    if (this.busy) return null;
    if (overrideStep !== undefined) {
      this.activeStep = overrideStep;
      this.drillPath = [];
    }
    const modeToUse = overrideMode ?? (this.activeStep || this.drillPath.length > 0 ? "live" : this.mode);
    const seq = ++this.requestSeq;
    this.busy = true;
    this.runBtn.disabled = true;
    this.runBtn.textContent = "Running...";
    if (this.collapsed) this.setCollapsed(false);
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
      this.selectedProfileCol = null;
      this.inspectedError = null;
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
      this.renderHeader();
      this.renderBody();
      return this.currentReply;
    } finally {
      if (seq === this.requestSeq) {
        this.busy = false;
        this.runBtn.disabled = false;
        this.runBtn.textContent = "Preview";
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
      ? `Evaluating step '${this.activeStep}' in Excel Power Query...`
      : "Loading Power Query preview from Excel...";
    note.append(spin, text);
    this.bodyEl.replaceChildren(note);
  }

  private renderHeader(): void {
    const r = this.currentReply;
    if (!r || !r.ok) {
      this.sourceBadge.hidden = true;
      this.targetBadge.hidden = !this.activeStep;
      if (this.activeStep) {
        this.targetBadge.textContent = `Step: ${this.activeStep}`;
      }
      this.deltaBadge.hidden = true;
      this.staleBadge.hidden = true;
      this.statsBadge.textContent = "";
      return;
    }

    this.sourceBadge.hidden = false;
    this.sourceBadge.textContent =
      r.source === "worksheet"
        ? "Loaded (Sheet)"
        : r.source === "dataModel"
          ? "Loaded (Model)"
          : "Live Mashup";

    const targetParts: string[] = [];
    if (r.step) targetParts.push(`Step: ${r.step}`);
    if (r.draft) targetParts.push("Draft");
    this.targetBadge.hidden = targetParts.length === 0;
    this.targetBadge.textContent = targetParts.join(" · ");

    if (this.currentDelta && this.currentDelta.badges.length > 0) {
      this.deltaBadge.hidden = false;
      this.deltaBadge.textContent = this.currentDelta.badges.join(", ");
      this.deltaBadge.title = "Change compared to previous step";
    } else {
      this.deltaBadge.hidden = true;
    }

    this.refreshStaleIndicator();

    const stats: string[] = [];
    if (r.kind === "table") {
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
        stats.push(r.truncated ? `First ${shownRows} rows (capped)` : `${shownRows} row${shownRows === 1 ? "" : "s"}`);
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
    this.statsBadge.textContent = stats.join(" · ");
  }

  private renderCrumbs(): void {
    if (this.collapsed || this.drillPath.length === 0) {
      this.crumbsBar.hidden = true;
      this.crumbsBar.replaceChildren();
      return;
    }
    this.crumbsBar.hidden = false;
    const frag = document.createDocumentFragment();

    const rootBtn = document.createElement("button");
    rootBtn.type = "button";
    rootBtn.className = "pq-crumb-btn";
    rootBtn.textContent = this.activeStep ? `${this.queryLabel || "Query"} (${this.activeStep})` : (this.queryLabel || "Root");
    rootBtn.addEventListener("click", () => {
      this.drillPath = [];
      void this.triggerPreview("live");
    });
    frag.appendChild(rootBtn);

    for (let i = 0; i < this.drillPath.length; i++) {
      const sep = document.createElement("span");
      sep.className = "pq-crumb-sep";
      sep.textContent = ">";
      frag.appendChild(sep);

      const hop = this.drillPath[i]!;
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pq-crumb-btn" + (i === this.drillPath.length - 1 ? " current" : "");
      btn.textContent =
        hop.label ??
        (hop.kind === "cell"
          ? `Row ${(hop.row ?? 0) + 1} · [${hop.column ?? ""}]`
          : hop.kind === "field"
            ? `[${hop.field ?? ""}]`
            : `{${hop.index ?? 0}}`);
      const targetLen = i + 1;
      btn.addEventListener("click", () => {
        if (targetLen < this.drillPath.length) {
          this.drillPath = this.drillPath.slice(0, targetLen);
          void this.triggerPreview("live");
        }
      });
      frag.appendChild(btn);
    }

    this.crumbsBar.replaceChildren(frag);
  }

  private renderProfileBar(cols: readonly PowerQueryPreviewColumn[], rows: readonly (readonly unknown[])[]): void {
    if (this.collapsed || this.selectedProfileCol === null || this.selectedProfileCol >= cols.length) {
      this.profileBar.hidden = true;
      this.profileBar.replaceChildren();
      return;
    }

    const col = cols[this.selectedProfileCol]!;
    const stats = computeColumnProfile(col, rows, this.selectedProfileCol);
    this.profileBar.hidden = false;

    const frag = document.createDocumentFragment();
    const head = document.createElement("div");
    head.className = "pq-profile-head";

    const nameEl = document.createElement("strong");
    nameEl.textContent = col.name;
    const typeEl = document.createElement("span");
    typeEl.className = "pq-pill";
    typeEl.textContent = `${col.typeName}${col.nullable ? " (nullable)" : ""}`;

    const metrics = document.createElement("span");
    metrics.className = "pq-profile-metrics";
    metrics.textContent = [
      `${stats.valid} valid`,
      `${stats.empty} empty`,
      `${stats.errors} errors`,
      `${stats.distinct} distinct`,
      `${stats.unique} unique`,
      stats.min !== null ? `min: ${stats.min}` : "",
      stats.max !== null ? `max: ${stats.max}` : "",
    ]
      .filter(Boolean)
      .join(" · ");

    const close = document.createElement("button");
    close.type = "button";
    close.className = "pq-icon-btn codicon codicon-close";
    close.setAttribute("aria-label", "Close column profile");
    close.addEventListener("click", () => {
      this.selectedProfileCol = null;
      this.profileBar.hidden = true;
    });

    head.append(nameEl, typeEl, metrics, close);
    frag.appendChild(head);

    if (stats.topValues.length > 0) {
      const dist = document.createElement("div");
      dist.className = "pq-profile-dist";
      const maxCount = stats.topValues[0]!.count;
      for (const item of stats.topValues) {
        const chip = document.createElement("div");
        chip.className = "pq-profile-chip";
        const bar = document.createElement("span");
        bar.className = "pq-profile-bar-fill";
        bar.style.width = `${Math.max(8, Math.round((item.count / maxCount) * 100))}%`;
        const lbl = document.createElement("span");
        lbl.className = "pq-profile-chip-label";
        lbl.textContent = `${item.label} (${item.count})`;
        chip.append(bar, lbl);
        dist.appendChild(chip);
      }
      frag.appendChild(dist);
    }

    this.profileBar.replaceChildren(frag);
  }

  private renderErrorInspectBar(): void {
    if (this.collapsed || !this.inspectedError) {
      this.errorInspectBar.hidden = true;
      this.errorInspectBar.replaceChildren();
      return;
    }
    this.errorInspectBar.hidden = false;
    const err = this.inspectedError;
    const text = document.createElement("span");
    text.className = "pq-err-inspect-text";
    text.textContent = `${err.reason}: ${err.message}${err.detail ? ` (${err.detail})` : ""}`;
    const close = document.createElement("button");
    close.type = "button";
    close.className = "pq-icon-btn codicon codicon-close";
    close.setAttribute("aria-label", "Dismiss error detail");
    close.addEventListener("click", () => {
      this.inspectedError = null;
      this.errorInspectBar.hidden = true;
    });
    this.errorInspectBar.replaceChildren(text, close);
  }

  private renderBody(): void {
    if (this.collapsed) return;
    this.renderErrorInspectBar();

    const r = this.currentReply;
    if (!r) {
      this.profileBar.hidden = true;
      const empty = document.createElement("div");
      empty.className = "pq-preview-empty";
      const msg = document.createElement("span");
      msg.textContent = "Click Preview (Ctrl+Enter) to view live data, column types, and quality stats, or click a step in Applied Steps to inspect intermediate results.";
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "modal-button primary";
      btn.textContent = "Run Preview";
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
      msg.textContent = r.refusal ?? "Preview unavailable.";
      box.appendChild(msg);
      if (r.source === "loaded") {
        const liveBtn = document.createElement("button");
        liveBtn.type = "button";
        liveBtn.className = "modal-button primary";
        liveBtn.textContent = "Evaluate Live (Mashup)";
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
      title.textContent = r.evaluationError?.reason ?? "Evaluation Error";
      const msg = document.createElement("div");
      msg.className = "pq-preview-error-msg";
      msg.textContent = r.evaluationError?.message ?? "An error occurred while evaluating this query.";
      card.append(title, msg);
      if (r.evaluationError?.detail) {
        const det = document.createElement("div");
        det.className = "pq-preview-error-detail";
        det.textContent = r.evaluationError.detail;
        card.appendChild(det);
      }
      this.bodyEl.replaceChildren(card);
      return;
    }

    if (r.kind === "table") {
      this.renderTable(r);
      return;
    }

    this.profileBar.hidden = true;

    if (r.kind === "record") {
      this.renderRecord(r);
      return;
    }

    if (r.kind === "list") {
      this.renderList(r);
      return;
    }

    if (r.kind === "function") {
      this.renderFunction(r);
      return;
    }

    if (r.kind === "binary") {
      const card = document.createElement("div");
      card.className = "pq-preview-scalar-card";
      const pill = document.createElement("span");
      pill.className = "pq-pill";
      pill.textContent = "binary";
      const val = document.createElement("code");
      val.textContent = `${(r.byteLength ?? 0).toLocaleString()} bytes`;
      card.append(pill, val);
      this.bodyEl.replaceChildren(card);
      return;
    }

    // Scalar value
    const card = document.createElement("div");
    card.className = "pq-preview-scalar-card";
    const pill = document.createElement("span");
    pill.className = "pq-pill";
    pill.textContent = r.valueTypeName ?? "scalar";
    const val = document.createElement("code");
    val.className = "pq-preview-scalar-val";
    val.textContent = formatCellText(r.value);
    const copyBtn = document.createElement("button");
    copyBtn.type = "button";
    copyBtn.className = "pq-mini-btn";
    copyBtn.textContent = "Copy";
    copyBtn.addEventListener("click", () => {
      void navigator.clipboard?.writeText(formatCellText(r.value)).catch(() => {});
      this.callbacks.onStatus?.("Copied scalar preview value.");
    });
    card.append(pill, val, copyBtn);
    this.bodyEl.replaceChildren(card);
  }

  private renderTable(r: PowerQueryPreviewReply): void {
    const allCols = r.columns ?? [];
    const visibleColCount = r.visibleColumns ?? allCols.length;
    const cols = allCols.slice(0, visibleColCount);
    const allRows = r.rows ?? [];
    const needle = this.filterQuery.trim().toLowerCase();

    // Match columns if filter targets column names, or filter rows across all visible columns
    const matchingColIndices: number[] = [];
    for (let c = 0; c < cols.length; c++) {
      if (!needle || cols[c]!.name.toLowerCase().includes(needle)) {
        matchingColIndices.push(c);
      }
    }

    const filteredRows: { origRowIdx: number; cells: readonly unknown[] }[] = [];
    for (let i = 0; i < allRows.length; i++) {
      const row = allRows[i]!;
      if (!needle) {
        filteredRows.push({ origRowIdx: i, cells: row });
        continue;
      }
      if (row.some((cell) => formatCellText(cell).toLowerCase().includes(needle))) {
        filteredRows.push({ origRowIdx: i, cells: row });
      }
    }

    // If filter matched column names but zero row cells, show all rows narrowed to matching columns!
    const displayColIndices =
      needle && matchingColIndices.length > 0 && filteredRows.length === 0
        ? matchingColIndices
        : cols.map((_, i) => i);
    const displayRows =
      needle && matchingColIndices.length > 0 && filteredRows.length === 0
        ? allRows.map((cells, origRowIdx) => ({ origRowIdx, cells }))
        : filteredRows;

    this.renderProfileBar(cols, allRows);

    if (cols.length === 0) {
      const empty = document.createElement("div");
      empty.className = "pq-preview-empty";
      empty.textContent = "Empty table (0 columns).";
      this.bodyEl.replaceChildren(empty);
      return;
    }

    const wrap = document.createElement("div");
    wrap.className = "pq-grid-wrap";

    const table = document.createElement("table");
    table.className = "pq-grid";

    const thead = document.createElement("thead");
    const trHead = document.createElement("tr");

    const cornerTh = document.createElement("th");
    cornerTh.className = "pq-grid-rownum";
    cornerTh.textContent = "#";
    trHead.appendChild(cornerTh);

    for (const cIdx of displayColIndices) {
      const col = cols[cIdx]!;
      const th = document.createElement("th");
      th.className = "pq-grid-colhead" + (this.selectedProfileCol === cIdx ? " selected" : "");
      const profile = computeColumnProfile(col, allRows, cIdx);
      const glyph = mTypeGlyph(col.typeName, col.kind);

      const topRow = document.createElement("div");
      topRow.className = "pq-colhead-top";

      const typeBadge = document.createElement("span");
      typeBadge.className = `pq-type-glyph tone-${glyph.tone}`;
      typeBadge.textContent = glyph.label;
      typeBadge.title = `${col.typeName}${col.nullable ? " (nullable)" : ""}`;

      const nameEl = document.createElement("span");
      nameEl.className = "pq-colhead-name";
      nameEl.textContent = col.name;

      topRow.append(typeBadge, nameEl);

      // 3px Column Quality bar (Valid / Error / Empty)
      const qBar = document.createElement("div");
      qBar.className = "pq-col-quality";
      const total = Math.max(1, profile.total);
      const validPct = Math.round((profile.valid / total) * 100);
      const errPct = Math.round((profile.errors / total) * 100);
      const emptyPct = Math.max(0, 100 - validPct - errPct);

      if (validPct > 0) {
        const seg = document.createElement("span");
        seg.className = "pq-qual-valid";
        seg.style.width = `${validPct}%`;
        qBar.appendChild(seg);
      }
      if (errPct > 0) {
        const seg = document.createElement("span");
        seg.className = "pq-qual-error";
        seg.style.width = `${errPct}%`;
        qBar.appendChild(seg);
      }
      if (emptyPct > 0) {
        const seg = document.createElement("span");
        seg.className = "pq-qual-empty";
        seg.style.width = `${emptyPct}%`;
        qBar.appendChild(seg);
      }
      th.title = `${col.name} (${col.typeName}): ${profile.valid} valid, ${profile.empty} empty, ${profile.errors} errors, ${profile.distinct} distinct (click for profile)`;

      th.append(topRow, qBar);
      th.addEventListener("click", () => {
        this.selectedProfileCol = this.selectedProfileCol === cIdx ? null : cIdx;
        this.renderTable(r);
      });
      th.addEventListener("contextmenu", (ev) => {
        ev.preventDefault();
        this.openColumnContextMenu(ev.clientX, ev.clientY, col, cols, allRows);
      });

      trHead.appendChild(th);
    }

    thead.appendChild(trHead);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    if (displayRows.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = displayColIndices.length + 1;
      td.className = "pq-grid-empty-row";
      td.textContent = needle ? `No preview rows matching "${this.filterQuery}".` : "0 rows returned.";
      tr.appendChild(td);
      tbody.appendChild(tr);
    } else {
      for (const { origRowIdx, cells } of displayRows) {
        const tr = document.createElement("tr");
        const numTd = document.createElement("td");
        numTd.className = "pq-grid-rownum";
        numTd.textContent = String(origRowIdx + 1);
        tr.appendChild(numTd);

        for (const cIdx of displayColIndices) {
          const col = cols[cIdx]!;
          const cell = cIdx < cells.length ? cells[cIdx] : null;
          const td = document.createElement("td");
          this.populateCell(td, cell, { kind: "cell", row: origRowIdx, column: col.name });
          td.addEventListener("contextmenu", (ev) => {
            ev.preventDefault();
            this.openCellContextMenu(ev.clientX, ev.clientY, col, cell, cells, cols, allRows);
          });
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
    }

    table.appendChild(tbody);
    wrap.appendChild(table);
    this.bodyEl.replaceChildren(wrap);
  }

  private renderRecord(r: PowerQueryPreviewReply): void {
    const fields = r.fields ?? [];
    const wrap = document.createElement("div");
    wrap.className = "pq-grid-wrap";
    const table = document.createElement("table");
    table.className = "pq-grid";

    const thead = document.createElement("thead");
    thead.innerHTML = "<tr><th>Field</th><th>Type</th><th>Value</th></tr>";
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    for (const f of fields) {
      const tr = document.createElement("tr");
      const nameTd = document.createElement("td");
      nameTd.className = "pq-kv-key";
      nameTd.textContent = f.name;
      const typeTd = document.createElement("td");
      typeTd.className = "pq-kv-type";
      typeTd.textContent = f.typeName;
      const valTd = document.createElement("td");
      this.populateCell(valTd, f.value, { kind: "field", field: f.name });
      tr.append(nameTd, typeTd, valTd);
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    wrap.appendChild(table);
    this.bodyEl.replaceChildren(wrap);
  }

  private renderList(r: PowerQueryPreviewReply): void {
    const items = r.items ?? [];
    const wrap = document.createElement("div");
    wrap.className = "pq-grid-wrap";
    const table = document.createElement("table");
    table.className = "pq-grid";

    const thead = document.createElement("thead");
    thead.innerHTML = "<tr><th class=\"pq-grid-rownum\">#</th><th>Type</th><th>Value</th></tr>";
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    for (const item of items) {
      const tr = document.createElement("tr");
      const idxTd = document.createElement("td");
      idxTd.className = "pq-grid-rownum";
      idxTd.textContent = String(item.index);
      const typeTd = document.createElement("td");
      typeTd.className = "pq-kv-type";
      typeTd.textContent = item.typeName;
      const valTd = document.createElement("td");
      this.populateCell(valTd, item.value, { kind: "item", index: item.index });
      tr.append(idxTd, typeTd, valTd);
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    wrap.appendChild(table);
    this.bodyEl.replaceChildren(wrap);
  }

  private renderFunction(r: PowerQueryPreviewReply): void {
    const info = r.functionInfo;
    const card = document.createElement("div");
    card.className = "pq-preview-fn-card";
    const params = info?.parameters ?? [];
    const sig = document.createElement("code");
    sig.className = "pq-preview-fn-sig";
    const paramText = params
      .map((p) => `${p.optional ? "optional " : ""}${formatMIdentifier(p.name)} as ${p.typeName}`)
      .join(", ");
    sig.textContent = `(${paramText}) as ${info?.returnType ?? "any"}`;
    card.appendChild(sig);
    if (info?.documentation?.description) {
      const desc = document.createElement("div");
      desc.className = "pq-preview-fn-desc";
      desc.textContent = info.documentation.description;
      card.appendChild(desc);
    }
    this.bodyEl.replaceChildren(card);
  }

  private populateCell(td: HTMLTableCellElement, cell: unknown, drillHop: PowerQueryDrillStep): void {
    if (cell === null || cell === undefined) {
      td.className = "pq-cell-null";
      td.textContent = "null";
      return;
    }
    if (cell === "") {
      td.className = "pq-cell-empty";
      td.textContent = "\"\"";
      return;
    }
    if (typeof cell === "number") {
      td.className = "pq-cell-num";
      td.textContent = String(cell);
      return;
    }
    if (typeof cell === "boolean") {
      td.className = "pq-cell-bool";
      td.textContent = cell ? "TRUE" : "FALSE";
      return;
    }
    if (typeof cell === "string") {
      td.className = "pq-cell-text";
      td.textContent = cell;
      return;
    }

    const tag = asTaggedCell(cell);
    if (tag) {
      if (tag.__xlide === "error") {
        td.className = "pq-cell-error";
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "pq-cell-pill error";
        btn.textContent = `Error: ${tag.reason ?? "Error"}`;
        btn.title = tag.message ?? "Evaluation error";
        btn.addEventListener("click", () => {
          this.inspectedError = {
            reason: tag.reason ?? "Error",
            message: tag.message ?? "Evaluation error",
            detail: tag.detail ?? null,
          };
          this.renderErrorInspectBar();
        });
        td.appendChild(btn);
        return;
      }

      if (tag.__xlide === "table" || tag.__xlide === "record" || tag.__xlide === "list") {
        td.className = "pq-cell-nested";
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "pq-cell-pill nested";
        btn.textContent = formatCellText(cell);
        btn.title = "Click to drill into nested value";
        btn.addEventListener("click", () => {
          this.drillPath = [...this.drillPath, drillHop];
          void this.triggerPreview("live");
        });
        td.appendChild(btn);
        return;
      }

      if (tag.__xlide === "date" || tag.__xlide === "datetime" || tag.__xlide === "datetimezone" || tag.__xlide === "time" || tag.__xlide === "duration") {
        td.className = "pq-cell-date";
        td.textContent = tag.text ?? "";
        return;
      }

      td.className = "pq-cell-muted";
      td.textContent = formatCellText(cell);
      return;
    }

    td.className = "pq-cell-text";
    td.textContent = formatCellText(cell);
  }

  private openColumnContextMenu(
    x: number,
    y: number,
    col: PowerQueryPreviewColumn,
    allCols: readonly PowerQueryPreviewColumn[],
    allRows: readonly (readonly unknown[])[],
  ): void {
    const items: ContextMenuItem[] = [
      {
        label: `Copy selector [${col.name}]`,
        run: () => {
          void navigator.clipboard?.writeText(formatMColumnSelector(col.name)).catch(() => {});
          this.callbacks.onStatus?.(`Copied [${col.name}].`);
        },
      },
      {
        label: `Copy name "${col.name}"`,
        run: () => {
          void navigator.clipboard?.writeText(escapeMQuotedText(col.name)).catch(() => {});
          this.callbacks.onStatus?.(`Copied "${col.name}".`);
        },
      },
      {
        label: "Copy Preview as CSV",
        run: () => {
          void navigator.clipboard?.writeText(formatPreviewAsCsv(allCols, allRows)).catch(() => {});
          this.callbacks.onStatus?.("Copied preview rows as CSV.");
        },
      },
    ];

    if (this.callbacks.onInsertStep) {
      items.push(
        {},
        {
          label: `Insert Step: Filter Non-Empty [${col.name}]`,
          run: () => {
            const snip = buildInsertedStepSnippet("filterNotNull", "__PREV__", col.name);
            this.callbacks.onInsertStep?.(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Sort Ascending by "${col.name}"`,
          run: () => {
            const snip = buildInsertedStepSnippet("sortAsc", "__PREV__", col.name);
            this.callbacks.onInsertStep?.(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Sort Descending by "${col.name}"`,
          run: () => {
            const snip = buildInsertedStepSnippet("sortDesc", "__PREV__", col.name);
            this.callbacks.onInsertStep?.(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Remove Column "${col.name}"`,
          run: () => {
            const snip = buildInsertedStepSnippet("removeColumn", "__PREV__", col.name);
            this.callbacks.onInsertStep?.(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Change Type of "${col.name}"`,
          run: () => {
            const snip = buildInsertedStepSnippet("changeType", "__PREV__", col.name, "type text");
            this.callbacks.onInsertStep?.(snip.stepName, snip.expression);
          },
        },
      );
    }

    showContextMenu(x, y, items);
  }

  private openCellContextMenu(
    x: number,
    y: number,
    col: PowerQueryPreviewColumn,
    cell: unknown,
    row: readonly unknown[],
    allCols: readonly PowerQueryPreviewColumn[],
    allRows: readonly (readonly unknown[])[],
  ): void {
    const items: ContextMenuItem[] = [
      {
        label: "Copy Cell Value",
        run: () => {
          void navigator.clipboard?.writeText(formatCellText(cell)).catch(() => {});
          this.callbacks.onStatus?.("Copied cell value.");
        },
      },
      {
        label: "Copy Cell as M Literal",
        run: () => {
          void navigator.clipboard?.writeText(formatMLiteralValue(cell)).catch(() => {});
          this.callbacks.onStatus?.("Copied M literal.");
        },
      },
      {
        label: "Copy Row as JSON",
        run: () => {
          const obj: Record<string, unknown> = {};
          for (let i = 0; i < allCols.length; i++) {
            obj[allCols[i]!.name] = i < row.length ? row[i] : null;
          }
          void navigator.clipboard?.writeText(JSON.stringify(obj, null, 2)).catch(() => {});
          this.callbacks.onStatus?.("Copied row as JSON.");
        },
      },
      {
        label: "Copy Preview as CSV",
        run: () => {
          void navigator.clipboard?.writeText(formatPreviewAsCsv(allCols, allRows)).catch(() => {});
          this.callbacks.onStatus?.("Copied preview rows as CSV.");
        },
      },
      {},
      {
        label: `Copy selector [${col.name}]`,
        run: () => {
          void navigator.clipboard?.writeText(formatMColumnSelector(col.name)).catch(() => {});
          this.callbacks.onStatus?.(`Copied [${col.name}].`);
        },
      },
    ];
    showContextMenu(x, y, items);
  }

  dispose(): void {
    this.requestSeq++;
    this.root.remove();
  }
}
