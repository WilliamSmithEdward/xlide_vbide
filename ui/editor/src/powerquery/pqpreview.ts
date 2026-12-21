import { closeContextMenu, showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { formatMFieldSelector, formatMIdentifier } from "./mCatalog.js";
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
  readonly onInsertStep?: (stepName: string, mExpression: string) => boolean | void;
  readonly onStatus?: (text: string, isError?: boolean) => void;
  readonly isStale?: () => boolean;
  readonly onStepCleared?: () => void;
  readonly onCollapsedChange?: (collapsed: boolean) => void;
  readonly onToggleMaximize?: () => boolean;
  /**
   * Shows other rows than a query's preview - a DAX query's results: its own title and Run
   * button, and no Power Query source modes or auto-preview.
   */
  readonly variant?: {
    readonly title: string;
    readonly runLabel: string;
    readonly runTitle: string;
  };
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
        return typeof tag.bytes === "number" ? `Binary (${tag.bytes.toLocaleString()} B)` : "Binary";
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

export function formatPreviewAsTsv(
  columns: readonly PowerQueryPreviewColumn[],
  rows: readonly (readonly unknown[])[],
): string {
  const esc = (s: string): string => s.replace(/\r?\n/g, " ").replace(/\t/g, " ");
  const out: string[] = [columns.map((c) => esc(c.name)).join("\t")];
  for (const row of rows) {
    out.push(
      columns
        .map((_, idx) => {
          const val = idx < row.length ? row[idx] : null;
          return val === null || val === undefined ? "" : esc(formatCellText(val));
        })
        .join("\t"),
    );
  }
  return out.join("\r\n");
}

export function formatPreviewAsJson(
  columns: readonly PowerQueryPreviewColumn[],
  rows: readonly (readonly unknown[])[],
): string {
  const records = rows.map((row) => {
    const obj: Record<string, unknown> = {};
    for (let i = 0; i < columns.length; i++) {
      obj[columns[i]!.name] = i < row.length ? row[i] : null;
    }
    return obj;
  });
  return JSON.stringify(records, null, 2);
}

export function formatPreviewAsMarkdown(
  columns: readonly PowerQueryPreviewColumn[],
  rows: readonly (readonly unknown[])[],
): string {
  const esc = (s: string): string =>
    s.replace(/\\/g, "\\\\").replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const header = `| ${columns.map((c) => esc(c.name)).join(" | ")} |`;
  const sep = `| ${columns.map(() => "---").join(" | ")} |`;
  const body = rows.map(
    (row) =>
      `| ${columns
        .map((_, idx) => {
          const val = idx < row.length ? row[idx] : null;
          return val === null || val === undefined ? "" : esc(formatCellText(val));
        })
        .join(" | ")} |`,
  );
  return [header, sep, ...body].join("\n");
}

function escapeMQuotedText(text: string): string {
  const escaped = text
    .replace(/#\(/g, "#(#)(")
    .replace(/"/g, "\"\"")
    .replace(/\r/g, "#(cr)")
    .replace(/\n/g, "#(lf)")
    .replace(/\t/g, "#(tab)");
  return `"${escaped}"`;
}

export function formatMColumnSelector(columnName: string): string {
  return `[${formatMFieldSelector(columnName)}]`;
}

export function buildInsertedStepSnippet(
  action: "filterNotNull" | "filterEquals" | "filterNotEquals" | "sortAsc" | "sortDesc" | "removeColumn" | "changeType",
  prevStepIdent: string,
  columnName: string,
  targetArg = "type text",
): { stepName: string; expression: string } {
  const colText = escapeMQuotedText(columnName);
  const colBracket = formatMColumnSelector(columnName);
  switch (action) {
    case "filterNotNull":
      return {
        stepName: "Filtered Rows",
        expression: `Table.SelectRows(${prevStepIdent}, each ${colBracket} <> null and ${colBracket} <> "")`,
      };
    case "filterEquals":
      return {
        stepName: "Filtered Rows",
        expression: `Table.SelectRows(${prevStepIdent}, each ${colBracket} = ${targetArg})`,
      };
    case "filterNotEquals":
      return {
        stepName: "Filtered Rows",
        expression: `Table.SelectRows(${prevStepIdent}, each ${colBracket} <> ${targetArg})`,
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
        expression: `Table.TransformColumnTypes(${prevStepIdent}, {{${colText}, ${targetArg}}})`,
      };
  }
}

export function formatMLiteralValue(val: unknown): string {
  if (val === null || val === undefined) return "null";
  if (typeof val === "boolean") return val ? "true" : "false";
  if (typeof val === "number") {
    if (Number.isNaN(val)) return "#nan";
    if (!Number.isFinite(val)) return val > 0 ? "#infinity" : "-#infinity";
    return String(val);
  }
  if (typeof val === "string") return escapeMQuotedText(val);
  const tag = asTaggedCell(val);
  if (tag && tag.text) {
    if (tag.__xlide === "specialNumber") {
      if (tag.text === "Infinity" || tag.text === "#infinity") return "#infinity";
      if (tag.text === "-Infinity" || tag.text === "-#infinity") return "-#infinity";
      if (tag.text === "NaN" || tag.text === "#nan") return "#nan";
    }
    if (tag.__xlide === "date") {
      const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(tag.text);
      if (m) return `#date(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])})`;
    }
    if (tag.__xlide === "time") {
      const m = /^(\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)/.exec(tag.text);
      if (m) return `#time(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])})`;
    }
    if (tag.__xlide === "datetime") {
      const m = /^(\d{4})-(\d{1,2})-(\d{1,2})[T ](\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)/.exec(tag.text);
      if (m) {
        return `#datetime(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])}, ${Number(m[4])}, ${Number(m[5])}, ${Number(m[6])})`;
      }
    }
    if (tag.__xlide === "datetimezone") {
      const m = /^(\d{4})-(\d{1,2})-(\d{1,2})[T ](\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)(Z|[+-]\d{2}:\d{2})$/i.exec(tag.text);
      if (m) {
        let offH = 0;
        let offM = 0;
        if (m[7]!.toUpperCase() !== "Z") {
          const sign = m[7]![0] === "-" ? -1 : 1;
          const [hh, mm] = m[7]!.slice(1).split(":").map(Number);
          offH = sign * (hh ?? 0);
          offM = sign * (mm ?? 0);
        }
        return `#datetimezone(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])}, ${Number(m[4])}, ${Number(m[5])}, ${Number(m[6])}, ${offH}, ${offM})`;
      }
    }
    if (tag.__xlide === "duration") {
      const m = /^(-)?(?:(\d+)\.)?(\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)$/.exec(tag.text);
      if (m) {
        const sign = m[1] ? "-" : "";
        return `${sign}#duration(${Number(m[2] ?? 0)}, ${Number(m[3])}, ${Number(m[4])}, ${Number(m[5])})`;
      }
    }
  }
  return escapeMQuotedText(formatCellText(val));
}

export function insertStepIntoMFormulaDetailed(
  formula: string,
  baseStepName: string,
  expressionTemplate: string,
  indentUnit = "    ",
): { formula: string; stepName: string } | null {
  const analysis = parseMDocument(formula);
  // Only insert into a top-level `let ... in <Step>` query (never a custom function or nested `let`).
  const firstTok = analysis.tokens[0];
  if (!firstTok || firstTok.kind !== "keyword" || firstTok.value !== "let") return null;

  const letScope = analysis.scopes.find((s) => s.kind === "let" && s.parentId === 0 && s.startOffset === firstTok.start);
  if (!letScope || letScope.bindings.length === 0) return null;

  // Require the `in` clause to be a single result step identifier so complex `in` expressions are never lost.
  const resultStep = letScope.bindings.find((b) => b.isResultStep);
  if (!resultStep) return null;

  let pDepth = 0;
  let bDepth = 0;
  let cDepth = 0;
  let letDepth = 0;
  let inTokIdx = -1;
  for (let idx = 0; idx < analysis.tokens.length; idx++) {
    const tok = analysis.tokens[idx]!;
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
          inTokIdx = idx;
          break;
        }
        if (letDepth > 1) letDepth--;
      }
    }
  }
  if (inTokIdx < 1 || inTokIdx + 2 !== analysis.tokens.length) return null;

  const existingNames = new Set(letScope.bindings.map((b) => b.name.toLowerCase()));
  let chosen = baseStepName;
  let suffix = 1;
  while (existingNames.has(chosen.toLowerCase())) {
    chosen = `${baseStepName} ${suffix++}`;
  }

  const prevIdent = formatMIdentifier(resultStep.name);
  const newIdent = formatMIdentifier(chosen);
  // Use a function replacer so `$&` or `$1` inside step names is never interpreted by String.prototype.replace.
  const expr = expressionTemplate.replace(/__PREV__/g, () => prevIdent);

  const inTok = analysis.tokens[inTokIdx]!;
  const lastCodeBeforeIn = analysis.tokens[inTokIdx - 1]!;
  const eol = formula.includes("\r\n") ? "\r\n" : "\n";
  const alreadyHasComma = lastCodeBeforeIn.kind === "punct" && lastCodeBeforeIn.value === ",";

  // Insert the comma right after the last non-comment token before `in` so trailing `//` comments stay intact!
  const beforeLastCodeEnd = formula.slice(0, lastCodeBeforeIn.end);
  const trailingBetween = formula.slice(lastCodeBeforeIn.end, inTok.start).replace(/[ \t\r\n]+$/, "");
  const comma = alreadyHasComma ? "" : ",";

  const trailingAfterResult = formula.slice(analysis.tokens[inTokIdx + 1]!.end);
  const nextFormula = `${beforeLastCodeEnd}${comma}${trailingBetween}${eol}${indentUnit}${newIdent} = ${expr}${eol}in${eol}${indentUnit}${newIdent}${trailingAfterResult}`;
  return { formula: nextFormula, stepName: chosen };
}

export function insertStepIntoMFormula(
  formula: string,
  baseStepName: string,
  expressionTemplate: string,
  indentUnit = "    ",
): string | null {
  return insertStepIntoMFormulaDetailed(formula, baseStepName, expressionTemplate, indentUnit)?.formula ?? null;
}

interface ColumnQualitySummary {
  readonly total: number;
  readonly valid: number;
  readonly empty: number;
  readonly errors: number;
}

function computeColumnQuality(rows: readonly (readonly unknown[])[], colIdx: number): ColumnQualitySummary {
  let valid = 0;
  let empty = 0;
  let errors = 0;
  for (const row of rows) {
    const cell = colIdx < row.length ? row[colIdx] : null;
    if (isCellError(cell)) errors++;
    else if (isCellEmpty(cell)) empty++;
    else valid++;
  }
  return { total: rows.length, valid, empty, errors };
}

function numericSortValue(v: unknown): number | null {
  if (typeof v === "number") return v;
  const tag = asTaggedCell(v);
  if (tag && tag.__xlide === "specialNumber") {
    if (tag.text === "-Infinity") return -Infinity;
    if (tag.text === "Infinity") return Infinity;
    if (tag.text === "NaN") return Number.NaN;
  }
  return null;
}

function comparePreviewCells(a: unknown, b: unknown): number {
  const aNum = numericSortValue(a);
  const bNum = numericSortValue(b);
  if (aNum !== null && bNum !== null) {
    const aNaN = Number.isNaN(aNum);
    const bNaN = Number.isNaN(bNum);
    if (aNaN && bNaN) return 0;
    if (aNaN) return 1;
    if (bNaN) return -1;
    if (aNum === bNum) return 0;
    return aNum < bNum ? -1 : 1;
  }
  if (typeof a === "boolean" && typeof b === "boolean") {
    return (a ? 1 : 0) - (b ? 1 : 0);
  }
  return formatCellText(a).localeCompare(formatCellText(b), undefined, { numeric: true, sensitivity: "base" });
}

const CHANGE_TYPE_TARGETS: readonly { label: string; mType: string }[] = [
  { label: "Text (type text)", mType: "type text" },
  { label: "Whole Number (Int64.Type)", mType: "Int64.Type" },
  { label: "Decimal Number (type number)", mType: "type number" },
  { label: "Currency (Currency.Type)", mType: "Currency.Type" },
  { label: "Date (type date)", mType: "type date" },
  { label: "DateTime (type datetime)", mType: "type datetime" },
  { label: "Logical (type logical)", mType: "type logical" },
];

export class PqPreviewPane {
  readonly root: HTMLElement;
  private readonly sourceBadge: HTMLElement;
  private readonly targetBadge: HTMLButtonElement;
  private readonly deltaBadge: HTMLElement;
  private readonly staleBadge: HTMLButtonElement;
  private readonly statsBadge: HTMLElement;
  private readonly filterInput: HTMLInputElement;
  private readonly filterClearBtn: HTMLButtonElement;
  private readonly modeSelect: HTMLSelectElement;
  private readonly rowsSelect: HTMLSelectElement;
  private readonly wrapBtn: HTMLButtonElement;
  private readonly autoPreviewBtn: HTMLButtonElement;
  private readonly exportBtn: HTMLButtonElement;
  private readonly runBtn: HTMLButtonElement;
  private readonly maxBtn: HTMLButtonElement | null;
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
  private readonly qualityCache = new WeakMap<PowerQueryPreviewReply, Map<number, ColumnQualitySummary>>();
  private readonly profileCache = new WeakMap<PowerQueryPreviewReply, Map<number, ColumnProfileStats>>();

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
    this.collapseBtn.setAttribute("aria-expanded", "true");
    this.collapseBtn.addEventListener("click", () => this.setCollapsed(!this.collapsed));

    const title = document.createElement("span");
    title.className = "pq-preview-title";
    title.textContent = callbacks.variant?.title ?? "Preview";

    this.sourceBadge = document.createElement("span");
    this.sourceBadge.className = "pq-pill";
    this.sourceBadge.hidden = true;

    this.targetBadge = document.createElement("button");
    this.targetBadge.type = "button";
    this.targetBadge.className = "pq-pill accent pq-step-target-btn";
    this.targetBadge.hidden = true;
    this.targetBadge.addEventListener("click", () => {
      if (!this.activeStep && !this.currentReply?.step) return;
      this.activeStep = null;
      this.drillPath = [];
      this.currentDelta = null;
      this.callbacks.onStepCleared?.();
      void this.triggerPreview(this.mode, null);
    });

    this.deltaBadge = document.createElement("span");
    this.deltaBadge.className = "pq-pill pq-delta-pill";
    this.deltaBadge.hidden = true;

    this.staleBadge = document.createElement("button");
    this.staleBadge.type = "button";
    this.staleBadge.className = "pq-pill pq-stale-pill";
    this.staleBadge.textContent = "Stale · Re-run";
    this.staleBadge.title = "Formula changed since this preview ran. Click to re-evaluate.";
    this.staleBadge.hidden = true;
    this.staleBadge.addEventListener("click", () => {
      void this.triggerPreview();
    });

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

    const filterWrap = document.createElement("div");
    filterWrap.className = "pq-filter-wrap";

    this.filterInput = document.createElement("input");
    this.filterInput.type = "text";
    this.filterInput.className = "modal-text-input pq-preview-filter";
    this.filterInput.placeholder = "Filter rows / find column...";
    this.filterInput.setAttribute("aria-label", "Filter preview rows or columns");
    this.filterInput.dataset.escapeClear = "true";
    this.filterInput.addEventListener("input", () => {
      this.syncFilterClearBtn();
      if (this.filterTimer !== undefined) clearTimeout(this.filterTimer);
      this.filterTimer = setTimeout(() => {
        this.filterTimer = undefined;
        this.filterQuery = this.filterInput.value;
        this.renderBody();
      }, 120);
    });
    this.filterInput.addEventListener("keydown", (ev) => {
      if (ev.key === "Escape" && this.filterInput.value.length > 0) {
        ev.preventDefault();
        ev.stopPropagation();
        this.setFilterValue("");
      }
    });

    this.filterClearBtn = document.createElement("button");
    this.filterClearBtn.type = "button";
    this.filterClearBtn.className = "pq-filter-clear codicon codicon-close";
    this.filterClearBtn.title = "Clear filter";
    this.filterClearBtn.setAttribute("aria-label", "Clear preview filter");
    this.filterClearBtn.hidden = true;
    this.filterClearBtn.addEventListener("click", () => {
      this.setFilterValue("");
      this.filterInput.focus();
    });
    filterWrap.append(this.filterInput, this.filterClearBtn);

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
      if (this.currentReply) {
        void this.triggerPreview();
      }
    });

    this.rowsSelect = document.createElement("select");
    this.rowsSelect.className = "pq-preview-select";
    this.rowsSelect.setAttribute("aria-label", "Preview row limit");
    if (callbacks.variant) this.maxRows = 1000;
    for (const n of callbacks.variant ? [100, 1000, 10000] : [50, 100, 500, 1000]) {
      const opt = document.createElement("option");
      opt.value = String(n);
      opt.textContent = `${n} rows`;
      this.rowsSelect.appendChild(opt);
    }
    this.rowsSelect.value = String(this.maxRows);
    this.rowsSelect.addEventListener("change", () => {
      this.maxRows = Number(this.rowsSelect.value) || 100;
      if (this.currentReply) {
        void this.triggerPreview();
      }
    });

    this.wrapBtn = document.createElement("button");
    this.wrapBtn.type = "button";
    this.wrapBtn.className = "pq-icon-btn codicon codicon-word-wrap";
    this.wrapBtn.title = "Toggle wrap text in preview cells";
    this.wrapBtn.setAttribute("aria-label", "Toggle wrap text in preview cells");
    this.wrapBtn.setAttribute("aria-pressed", "false");
    this.wrapBtn.addEventListener("click", () => {
      this.wrapText = !this.wrapText;
      this.wrapBtn.setAttribute("aria-pressed", String(this.wrapText));
      this.wrapBtn.classList.toggle("active", this.wrapText);
      this.bodyEl.classList.toggle("pq-grid-wrap-text", this.wrapText);
    });

    this.autoPreviewBtn = document.createElement("button");
    this.autoPreviewBtn.type = "button";
    this.autoPreviewBtn.className = "pq-icon-btn codicon codicon-debug-rerun";
    this.autoPreviewBtn.title = "Auto-preview after grid transforms (off)";
    this.autoPreviewBtn.setAttribute("aria-label", "Toggle auto-preview after grid transforms");
    this.autoPreviewBtn.setAttribute("aria-pressed", "false");
    this.autoPreviewBtn.addEventListener("click", () => {
      this.autoPreview = !this.autoPreview;
      this.autoPreviewBtn.setAttribute("aria-pressed", String(this.autoPreview));
      this.autoPreviewBtn.classList.toggle("active", this.autoPreview);
      this.autoPreviewBtn.title = this.autoPreview
        ? "Auto-preview after grid transforms (on)"
        : "Auto-preview after grid transforms (off)";
    });

    this.exportBtn = document.createElement("button");
    this.exportBtn.type = "button";
    this.exportBtn.className = "modal-button pq-preview-export";
    this.exportBtn.textContent = "Copy";
    this.exportBtn.title = "Copy preview data as CSV, TSV, JSON, or Markdown";
    this.exportBtn.setAttribute("aria-label", "Copy preview data");
    this.exportBtn.hidden = true;
    this.exportBtn.addEventListener("click", () => {
      this.openExportMenu();
    });

    this.runBtn = document.createElement("button");
    this.runBtn.type = "button";
    this.runBtn.className = "modal-button pq-preview-run";
    this.runBtn.textContent = callbacks.variant?.runLabel ?? "Preview";
    this.runBtn.title = callbacks.variant?.runTitle ?? "Run live data preview (Ctrl+Enter)";
    this.runBtn.addEventListener("click", () => {
      void this.triggerPreview();
    });

    if (callbacks.variant) {
      this.modeSelect.hidden = true;
      this.autoPreviewBtn.hidden = true;
    }
    right.append(filterWrap, this.modeSelect, this.rowsSelect, this.wrapBtn, this.autoPreviewBtn, this.exportBtn, this.runBtn);

    if (this.callbacks.onToggleMaximize) {
      this.maxBtn = document.createElement("button");
      this.maxBtn.type = "button";
      this.maxBtn.className = "pq-icon-btn codicon codicon-screen-full";
      this.maxBtn.title = "Maximize / restore preview pane";
      this.maxBtn.setAttribute("aria-label", "Toggle maximize preview pane");
      this.maxBtn.setAttribute("aria-pressed", "false");
      this.maxBtn.addEventListener("click", () => {
        if (this.collapsed) {
          this.setCollapsed(false);
        }
        const maximized = this.callbacks.onToggleMaximize?.() ?? false;
        this.syncMaximizedButton(maximized);
      });
      right.appendChild(this.maxBtn);
    } else {
      this.maxBtn = null;
    }

    head.append(left, right);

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

    this.root.append(head, this.crumbsBar, this.profileBar, this.errorInspectBar, this.bodyEl);
    this.renderBody();
  }

  private copyToClipboard(text: string, successMsg: string): void {
    const clip = navigator.clipboard;
    if (!clip?.writeText) {
      this.callbacks.onStatus?.("Clipboard is unavailable in this host.", true);
      return;
    }
    void clip.writeText(text).then(
      () => this.callbacks.onStatus?.(successMsg),
      () => this.callbacks.onStatus?.("Could not write to clipboard.", true),
    );
  }

  private syncFilterClearBtn(): void {
    this.filterClearBtn.hidden = this.filterInput.value.length === 0;
  }

  private setFilterValue(val: string): void {
    if (this.filterTimer !== undefined) {
      clearTimeout(this.filterTimer);
      this.filterTimer = undefined;
    }
    this.filterInput.value = val;
    this.filterQuery = val;
    this.syncFilterClearBtn();
    this.renderBody();
  }

  syncMaximizedButton(maximized: boolean): void {
    if (!this.maxBtn) return;
    this.maxBtn.className = `pq-icon-btn codicon ${maximized ? "codicon-screen-normal" : "codicon-screen-full"}`;
    this.maxBtn.setAttribute("aria-pressed", String(maximized));
    this.maxBtn.title = maximized ? "Restore preview height" : "Maximize preview pane";
  }

  cancelInFlight(): void {
    this.requestSeq++;
    if (this.busy) {
      this.busy = false;
      this.runBtn.disabled = false;
      this.exportBtn.disabled = false;
      this.runBtn.textContent = "Preview";
      this.bodyEl.removeAttribute("aria-busy");
    }
  }

  setCollapsed(next: boolean): void {
    this.collapsed = next;
    this.root.classList.toggle("collapsed", next);
    this.collapseBtn.className = `pq-icon-btn codicon codicon-chevron-${next ? "right" : "down"}`;
    this.collapseBtn.setAttribute("aria-expanded", String(!next));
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

  setTargetQuery(queryName: string, cached?: PowerQueryPreviewReply | null, delta?: StepPreviewDelta | null): void {
    this.cancelInFlight();
    if (this.filterTimer !== undefined) {
      clearTimeout(this.filterTimer);
      this.filterTimer = undefined;
    }
    this.filterInput.value = "";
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

  setStepTarget(step: string | null): void {
    this.cancelInFlight();
    this.activeStep = step;
    this.drillPath = [];
    this.selectedProfileCol = null;
    this.sortColIdx = null;
    this.sortDir = null;
    this.inspectedError = null;
    this.filteredCountLabel = null;
    this.renderHeader();
    this.renderCrumbs();
  }

  setDelta(delta: StepPreviewDelta | null): void {
    this.currentDelta = delta;
    this.renderHeader();
  }

  private drillStale = false;

  refreshStaleIndicator(edited = false): void {
    if (edited && this.drillPath.length > 0 && this.currentReply?.ok) {
      this.drillStale = true;
    }
    const stale = this.drillPath.length > 0
      ? Boolean(this.currentReply?.ok && this.drillStale)
      : Boolean(this.currentReply?.ok && this.callbacks.isStale?.());
    this.staleBadge.hidden = !stale;
  }

  private clearFilterInput(): void {
    if (this.filterTimer !== undefined) {
      clearTimeout(this.filterTimer);
      this.filterTimer = undefined;
    }
    this.filterQuery = "";
    this.filterInput.value = "";
    this.filterClearBtn.hidden = true;
  }

  async triggerPreview(overrideMode?: PreviewMode, overrideStep?: string | null): Promise<PowerQueryPreviewReply | null> {
    if (overrideStep !== undefined) {
      this.activeStep = overrideStep;
      this.drillPath = [];
      this.currentDelta = null;
      this.drillStale = false;
      this.clearFilterInput();
    }
    const modeToUse = overrideMode ?? (this.activeStep || this.drillPath.length > 0 ? "live" : this.mode);
    const seq = ++this.requestSeq;
    this.busy = true;
    this.runBtn.disabled = true;
    this.exportBtn.disabled = true;
    this.runBtn.textContent = "Running...";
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
        this.runBtn.disabled = false;
        this.exportBtn.disabled = false;
        this.runBtn.textContent = this.callbacks.variant?.runLabel ?? "Preview";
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
      ? `Evaluating step '${this.activeStep}' in Excel Power Query...`
      : "Loading Power Query preview from Excel...";
    note.append(spin, text);
    this.bodyEl.replaceChildren(note);
  }

  private getCachedQuality(r: PowerQueryPreviewReply, rows: readonly (readonly unknown[])[], cIdx: number): ColumnQualitySummary {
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

  private getCachedProfile(r: PowerQueryPreviewReply, col: PowerQueryPreviewColumn, rows: readonly (readonly unknown[])[], cIdx: number): ColumnProfileStats {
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

  private readonly lowerRowCache = new WeakMap<PowerQueryPreviewReply, string[][]>();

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

  private getDisplayedTable(r: PowerQueryPreviewReply): {
    cols: PowerQueryPreviewColumn[];
    allRows: readonly (readonly unknown[])[];
    displayColIndices: number[];
    displayCols: PowerQueryPreviewColumn[];
    displayRows: { origRowIdx: number; cells: readonly unknown[] }[];
    colOnlyFilter: boolean;
    needle: string;
  } {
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

    const colOnlyFilter = Boolean(needle && matchingColIndices.length > 0 && filteredRows.length === 0);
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
        return comparePreviewCells(av, bv) * mult || (a.origRowIdx - b.origRowIdx);
      });
    }

    return { cols, allRows, displayColIndices, displayCols, displayRows, colOnlyFilter, needle };
  }

  private openExportMenu(): void {
    const r = this.currentReply;
    if (!r || !r.ok) return;
    const rect = this.exportBtn.getBoundingClientRect();
    const items: ContextMenuItem[] = [];
    if (r.kind === "table") {
      const view = this.getDisplayedTable(r);
      const exportCols = view.displayCols;
      const exportRows = view.displayRows.map((entry) =>
        view.displayColIndices.map((cIdx) => (cIdx < entry.cells.length ? entry.cells[cIdx] : null)),
      );
      items.push(
        { label: "Copy as CSV", run: () => this.copyToClipboard(formatPreviewAsCsv(exportCols, exportRows), "Copied preview as CSV.") },
        { label: "Copy as TSV (Excel)", run: () => this.copyToClipboard(formatPreviewAsTsv(exportCols, exportRows), "Copied preview as TSV.") },
        { label: "Copy as JSON", run: () => this.copyToClipboard(formatPreviewAsJson(exportCols, exportRows), "Copied preview as JSON.") },
        { label: "Copy as Markdown Table", run: () => this.copyToClipboard(formatPreviewAsMarkdown(exportCols, exportRows), "Copied preview as Markdown.") },
      );
    } else if (r.kind === "record") {
      const needle = this.filterQuery.trim().toLowerCase();
      const allFields = r.fields ?? [];
      const fields = needle
        ? allFields.filter((f) => f.name.toLowerCase().includes(needle) || formatCellText(f.value).toLowerCase().includes(needle))
        : allFields;
      const obj: Record<string, unknown> = {};
      for (const f of fields) obj[f.name] = f.value;
      items.push({ label: "Copy Record as JSON", run: () => this.copyToClipboard(JSON.stringify(obj, null, 2), "Copied record as JSON.") });
    } else if (r.kind === "list") {
      const needle = this.filterQuery.trim().toLowerCase();
      const allItems = r.items ?? [];
      const filtered = needle
        ? allItems.filter((it) => formatCellText(it.value).toLowerCase().includes(needle))
        : allItems;
      const vals = filtered.map((it) => it.value);
      items.push({ label: "Copy List as JSON", run: () => this.copyToClipboard(JSON.stringify(vals, null, 2), "Copied list as JSON.") });
    }
    if (items.length > 0) {
      showContextMenu(rect.left, rect.bottom + 2, items);
    }
  }

  private renderHeader(): void {
    const r = this.currentReply;
    if (!r || !r.ok) {
      this.sourceBadge.hidden = true;
      this.sourceBadge.removeAttribute("title");
      this.exportBtn.hidden = true;
      this.targetBadge.hidden = !this.activeStep;
      if (this.activeStep) {
        this.targetBadge.textContent = `Step: ${this.activeStep} ×`;
        this.targetBadge.title = "Return to final query output";
        this.targetBadge.disabled = false;
      }
      this.deltaBadge.hidden = true;
      this.staleBadge.hidden = true;
      this.statsBadge.textContent = "";
      return;
    }

    this.exportBtn.hidden = !(r.kind === "table" || r.kind === "record" || r.kind === "list");
    this.sourceBadge.hidden = false;
    this.sourceBadge.textContent =
      r.source === "dax"
        ? "DAX"
        : r.source === "mdx"
        ? "MDX"
        : r.source === "worksheet"
        ? "Loaded (Sheet)"
        : r.source === "dataModel"
          ? "Loaded (Model)"
          : "Live Mashup";
    if (r.sheetRange) {
      this.sourceBadge.title = `Source range: ${r.sheetRange}`;
    } else {
      this.sourceBadge.removeAttribute("title");
    }

    const stepName = this.activeStep ?? r.step ?? null;
    const targetParts: string[] = [];
    if (stepName) targetParts.push(`Step: ${stepName}`);
    if (r.draft) targetParts.push("Draft");
    this.targetBadge.hidden = targetParts.length === 0;
    this.targetBadge.textContent = stepName ? `${targetParts.join(" · ")} ×` : targetParts.join(" · ");
    this.targetBadge.disabled = !stepName;
    if (stepName) {
      this.targetBadge.title = "Click to clear step preview and show final output";
    } else {
      this.targetBadge.removeAttribute("title");
    }

    if (this.currentDelta && this.currentDelta.badges.length > 0) {
      this.deltaBadge.hidden = false;
      this.deltaBadge.textContent = this.currentDelta.badges.join(", ");
      this.deltaBadge.title = "Change compared to previous step";
    } else {
      this.deltaBadge.hidden = true;
    }

    this.refreshStaleIndicator();

    const stats: string[] = [];
    if (this.filteredCountLabel) {
      stats.push(this.filteredCountLabel);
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

  private renderProfileBar(
    r: PowerQueryPreviewReply,
    cols: readonly PowerQueryPreviewColumn[],
    rows: readonly (readonly unknown[])[],
  ): void {
    if (this.collapsed || this.selectedProfileCol === null || this.selectedProfileCol >= cols.length) {
      this.profileBar.hidden = true;
      this.profileBar.replaceChildren();
      return;
    }

    const col = cols[this.selectedProfileCol]!;
    const stats = this.getCachedProfile(r, col, rows, this.selectedProfileCol);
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
      const prevCol = this.selectedProfileCol;
      this.selectedProfileCol = null;
      this.syncHeaderSelectionInPlace();
      this.profileBar.hidden = true;
      if (prevCol !== null) {
        this.bodyEl.querySelector<HTMLElement>(`th.pq-grid-colhead[data-col="${prevCol}"]`)?.focus();
      }
    });

    head.append(nameEl, typeEl, metrics, close);
    frag.appendChild(head);

    if (stats.topValues.length > 0) {
      const dist = document.createElement("div");
      dist.className = "pq-profile-dist";
      const maxCount = stats.topValues[0]!.count;
      for (const item of stats.topValues) {
        const chip = document.createElement("button");
        chip.type = "button";
        const activeFilter = this.filterQuery.trim().toLowerCase() === item.label.trim().toLowerCase();
        chip.className = "pq-profile-chip" + (activeFilter ? " active" : "");
        chip.title = activeFilter ? `Clear filter for "${item.label}"` : `Filter rows by "${item.label}"`;
        const bar = document.createElement("span");
        bar.className = "pq-profile-bar-fill";
        bar.style.width = `${Math.max(8, Math.round((item.count / maxCount) * 100))}%`;
        const lbl = document.createElement("span");
        lbl.className = "pq-profile-chip-label";
        lbl.textContent = `${item.label} (${item.count})`;
        chip.append(bar, lbl);
        chip.addEventListener("click", () => {
          this.setFilterValue(activeFilter ? "" : item.label);
        });
        dist.appendChild(chip);
      }
      frag.appendChild(dist);
    }

    this.profileBar.replaceChildren(frag);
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
    const filterable = Boolean(r?.ok && (r.kind === "table" || r.kind === "record" || r.kind === "list"));
    this.filterInput.disabled = !filterable;
    if (!filterable) {
      this.filterClearBtn.hidden = true;
    }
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
      this.copyToClipboard(formatCellText(r.value), "Copied scalar preview value.");
    });
    card.append(pill, val, copyBtn);
    this.bodyEl.replaceChildren(card);
  }

  private renderTable(r: PowerQueryPreviewReply): void {
    const { cols, allRows, displayColIndices, displayRows, colOnlyFilter, needle } = this.getDisplayedTable(r);

    this.filteredCountLabel = needle
      ? colOnlyFilter
        ? `${displayColIndices.length} of ${cols.length} cols · ${allRows.length} rows`
        : `${displayRows.length} of ${allRows.length} rows`
      : null;
    this.renderHeader();
    this.renderProfileBar(r, cols, allRows);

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

    // Single delegated contextmenu handler on the table (avoids attaching up to 50,000 per-cell listeners!)
    table.addEventListener("contextmenu", (ev) => {
      const target = ev.target as HTMLElement | null;
      const th = target?.closest<HTMLTableCellElement>("th.pq-grid-colhead[data-col]");
      if (th) {
        ev.preventDefault();
        const cIdx = Number(th.dataset.col);
        const col = cols[cIdx];
        const rect = ev.clientX === 0 && ev.clientY === 0 ? th.getBoundingClientRect() : null;
        const x = rect ? rect.left : ev.clientX;
        const y = rect ? rect.bottom : ev.clientY;
        if (col) this.openColumnContextMenu(x, y, col, cIdx, cols, allRows);
        return;
      }
      const td = target?.closest<HTMLTableCellElement>("td[data-row][data-col]");
      if (td) {
        ev.preventDefault();
        const rIdx = Number(td.dataset.row);
        const cIdx = Number(td.dataset.col);
        const col = cols[cIdx];
        const row = allRows[rIdx];
        if (col && row) {
          const cell = cIdx < row.length ? row[cIdx] : null;
          const rect = ev.clientX === 0 && ev.clientY === 0 ? td.getBoundingClientRect() : null;
          const x = rect ? rect.left : ev.clientX;
          const y = rect ? rect.bottom : ev.clientY;
          this.openCellContextMenu(x, y, col, cell, row, cols, allRows);
        }
      }
    });

    const thead = document.createElement("thead");
    const trHead = document.createElement("tr");

    const cornerTh = document.createElement("th");
    cornerTh.className = "pq-grid-rownum";
    cornerTh.textContent = "#";
    trHead.appendChild(cornerTh);

    for (const cIdx of displayColIndices) {
      const col = cols[cIdx]!;
      const th = document.createElement("th");
      const isSelected = this.selectedProfileCol === cIdx;
      th.className = "pq-grid-colhead" + (isSelected ? " selected" : "");
      th.dataset.col = String(cIdx);
      th.tabIndex = 0;
      if (isSelected) th.setAttribute("aria-current", "true");
      if (this.sortColIdx === cIdx && this.sortDir) {
        th.setAttribute("aria-sort", this.sortDir === "asc" ? "ascending" : "descending");
      }

      const quality = this.getCachedQuality(r, allRows, cIdx);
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

      if (this.sortColIdx === cIdx && this.sortDir) {
        const sortIcon = document.createElement("span");
        sortIcon.className = "pq-col-sort";
        sortIcon.setAttribute("aria-hidden", "true");
        sortIcon.textContent = this.sortDir === "asc" ? "▲" : "▼";
        topRow.appendChild(sortIcon);
      }

      // 3px Column Quality bar (Valid / Error / Empty: handles 0 rows and guarantees >=2% sliver for any error!)
      const qBar = document.createElement("div");
      qBar.className = "pq-col-quality";
      if (quality.total > 0) {
        let validPct = Math.round((quality.valid / quality.total) * 100);
        let errPct = quality.errors > 0 ? Math.max(2, Math.round((quality.errors / quality.total) * 100)) : 0;
        if (validPct + errPct > 100) {
          validPct = Math.max(0, 100 - errPct);
        }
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
      }
      th.title = `${col.name} (${col.typeName}): ${quality.valid} valid, ${quality.empty} empty, ${quality.errors} errors (click for profile, Shift+click to sort)`;

      const toggleProfile = (shiftKey: boolean): void => {
        if (shiftKey) {
          this.cycleColumnSort(cIdx);
          return;
        }
        this.selectedProfileCol = this.selectedProfileCol === cIdx ? null : cIdx;
        // Toggle selection in place without rebuilding the table DOM or resetting scroll position!
        this.syncHeaderSelectionInPlace();
        this.renderProfileBar(r, cols, allRows);
      };

      th.append(topRow, qBar);
      th.addEventListener("click", (ev) => toggleProfile(ev.shiftKey));
      th.addEventListener("keydown", (ev) => {
        if (ev.key === "Enter" || ev.key === " ") {
          ev.preventDefault();
          toggleProfile(ev.shiftKey);
        }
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
          td.dataset.row = String(origRowIdx);
          td.dataset.col = String(cIdx);
          this.populateCell(td, cell, { kind: "cell", row: origRowIdx, column: col.name });
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
    }

    table.appendChild(tbody);
    wrap.appendChild(table);
    this.bodyEl.replaceChildren(wrap);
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
    this.bodyEl.querySelector<HTMLElement>(`th.pq-grid-colhead[data-col="${cIdx}"]`)?.focus({ preventScroll: true });
  }

  private renderRecord(r: PowerQueryPreviewReply): void {
    const allFields = r.fields ?? [];
    const needle = this.filterQuery.trim().toLowerCase();
    const fields = needle
      ? allFields.filter(
          (f) =>
            f.name.toLowerCase().includes(needle) ||
            formatCellText(f.value).toLowerCase().includes(needle),
        )
      : allFields;
    this.filteredCountLabel = needle ? `${fields.length} of ${allFields.length} fields` : null;
    this.renderHeader();

    const wrap = document.createElement("div");
    wrap.className = "pq-grid-wrap";
    const table = document.createElement("table");
    table.className = "pq-grid";

    const thead = document.createElement("thead");
    thead.innerHTML = "<tr><th>Field</th><th>Type</th><th>Value</th></tr>";
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    if (fields.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = 3;
      td.className = "pq-grid-empty-row";
      td.textContent = needle ? `No fields matching "${this.filterQuery}".` : "Empty record (0 fields).";
      tr.appendChild(td);
      tbody.appendChild(tr);
    } else {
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
    }
    table.appendChild(tbody);
    wrap.appendChild(table);
    this.bodyEl.replaceChildren(wrap);
  }

  private renderList(r: PowerQueryPreviewReply): void {
    const allItems = r.items ?? [];
    const needle = this.filterQuery.trim().toLowerCase();
    const items = needle
      ? allItems.filter(
          (it) =>
            String(it.index).includes(needle) ||
            formatCellText(it.value).toLowerCase().includes(needle),
        )
      : allItems;
    this.filteredCountLabel = needle ? `${items.length} of ${allItems.length} items` : null;
    this.renderHeader();

    const wrap = document.createElement("div");
    wrap.className = "pq-grid-wrap";
    const table = document.createElement("table");
    table.className = "pq-grid";

    const thead = document.createElement("thead");
    thead.innerHTML = "<tr><th class=\"pq-grid-rownum\">#</th><th>Type</th><th>Value</th></tr>";
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    if (items.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = 3;
      td.className = "pq-grid-empty-row";
      td.textContent = needle ? `No items matching "${this.filterQuery}".` : "Empty list (0 items).";
      tr.appendChild(td);
      tbody.appendChild(tr);
    } else {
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
          this.clearFilterInput();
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
    cIdx: number,
    allCols: readonly PowerQueryPreviewColumn[],
    allRows: readonly (readonly unknown[])[],
  ): void {
    const selector = formatMColumnSelector(col.name);
    const items: ContextMenuItem[] = [
      {
        label: `Sort Preview Ascending`,
        checked: this.sortColIdx === cIdx && this.sortDir === "asc",
        run: () => {
          this.sortColIdx = cIdx;
          this.sortDir = "asc";
          this.renderBody();
        },
      },
      {
        label: `Sort Preview Descending`,
        checked: this.sortColIdx === cIdx && this.sortDir === "desc",
        run: () => {
          this.sortColIdx = cIdx;
          this.sortDir = "desc";
          this.renderBody();
        },
      },
      ...(this.sortColIdx !== null
        ? [
            {
              label: "Clear Preview Sort",
              run: () => {
                this.sortColIdx = null;
                this.sortDir = null;
                this.renderBody();
              },
            },
          ]
        : []),
      {},
      {
        label: `Copy selector ${selector}`,
        run: () => this.copyToClipboard(selector, `Copied ${selector}.`),
      },
      {
        label: `Copy name "${col.name}"`,
        run: () => this.copyToClipboard(escapeMQuotedText(col.name), `Copied "${col.name}".`),
      },
      {
        label: "Copy Preview as CSV",
        run: () => this.copyToClipboard(formatPreviewAsCsv(allCols, allRows), "Copied preview rows as CSV."),
      },
      {
        label: "Copy Preview as TSV (Excel)",
        run: () => this.copyToClipboard(formatPreviewAsTsv(allCols, allRows), "Copied preview rows as TSV."),
      },
    ];

    // Only offer top-level M step insertion when viewing the final query output (never when drilled or time-traveling an intermediate step).
    if (this.callbacks.onInsertStep && this.drillPath.length === 0 && !this.activeStep) {
      const insertAndMaybePreview = (stepName: string, expression: string): void => {
        const inserted = this.callbacks.onInsertStep?.(stepName, expression);
        if (inserted !== false && this.autoPreview) {
          void this.triggerPreview("live");
        }
      };
      items.push(
        {},
        {
          label: `Insert Step: Filter Non-Empty ${selector}`,
          run: () => {
            const snip = buildInsertedStepSnippet("filterNotNull", "__PREV__", col.name);
            insertAndMaybePreview(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Sort Ascending by "${col.name}"`,
          run: () => {
            const snip = buildInsertedStepSnippet("sortAsc", "__PREV__", col.name);
            insertAndMaybePreview(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Sort Descending by "${col.name}"`,
          run: () => {
            const snip = buildInsertedStepSnippet("sortDesc", "__PREV__", col.name);
            insertAndMaybePreview(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Remove Column "${col.name}"`,
          run: () => {
            const snip = buildInsertedStepSnippet("removeColumn", "__PREV__", col.name);
            insertAndMaybePreview(snip.stepName, snip.expression);
          },
        },
        {},
        ...CHANGE_TYPE_TARGETS.map((target) => ({
          label: `Insert Step: Change Type -> ${target.label}`,
          run: () => {
            const snip = buildInsertedStepSnippet("changeType", "__PREV__", col.name, target.mType);
            insertAndMaybePreview(snip.stepName, snip.expression);
          },
        })),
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
    const selector = formatMColumnSelector(col.name);
    const literal = formatMLiteralValue(cell);
    const tag = asTaggedCell(cell);
    const isScalarLike =
      !tag ||
      (tag.__xlide !== "table" &&
        tag.__xlide !== "record" &&
        tag.__xlide !== "list" &&
        tag.__xlide !== "error" &&
        tag.__xlide !== "binary" &&
        tag.__xlide !== "function" &&
        tag.__xlide !== "type");

    const items: ContextMenuItem[] = [
      {
        label: "Copy Cell Value",
        run: () => this.copyToClipboard(formatCellText(cell), "Copied cell value."),
      },
      {
        label: "Copy Cell as M Literal",
        run: () => this.copyToClipboard(literal, "Copied M literal."),
      },
      {
        label: "Copy Row as JSON",
        run: () => {
          const obj: Record<string, unknown> = {};
          for (let i = 0; i < allCols.length; i++) {
            obj[allCols[i]!.name] = i < row.length ? row[i] : null;
          }
          this.copyToClipboard(JSON.stringify(obj, null, 2), "Copied row as JSON.");
        },
      },
      {
        label: "Copy Preview as CSV",
        run: () => this.copyToClipboard(formatPreviewAsCsv(allCols, allRows), "Copied preview rows as CSV."),
      },
      {},
      {
        label: `Copy selector ${selector}`,
        run: () => this.copyToClipboard(selector, `Copied ${selector}.`),
      },
    ];

    if (this.callbacks.onInsertStep && this.drillPath.length === 0 && !this.activeStep && isScalarLike) {
      const insertAndMaybePreview = (stepName: string, expression: string): void => {
        const inserted = this.callbacks.onInsertStep?.(stepName, expression);
        if (inserted !== false && this.autoPreview) {
          void this.triggerPreview("live");
        }
      };
      const shortVal = literal.length > 28 ? `${literal.slice(0, 25)}...` : literal;
      items.push(
        {},
        {
          label: `Insert Step: Filter ${selector} = ${shortVal}`,
          run: () => {
            const snip = buildInsertedStepSnippet("filterEquals", "__PREV__", col.name, literal);
            insertAndMaybePreview(snip.stepName, snip.expression);
          },
        },
        {
          label: `Insert Step: Exclude ${selector} = ${shortVal}`,
          run: () => {
            const snip = buildInsertedStepSnippet("filterNotEquals", "__PREV__", col.name, literal);
            insertAndMaybePreview(snip.stepName, snip.expression);
          },
        },
      );
    }

    showContextMenu(x, y, items);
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
