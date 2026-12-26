import "../../i18nCatalog.js";
import {
  compareLocaleStrings,
  compareLocaleStringsNumeric,
  formatLocaleNumber,
  uiT,
  uiTPlural,
} from "../../i18n.js";
import type {
  PowerQueryDrillStep,
  PowerQueryPreviewColumn,
  PowerQueryPreviewReply,
} from "../pqStore.js";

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

export interface TaggedCell {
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

export interface ColumnQualitySummary {
  readonly total: number;
  readonly valid: number;
  readonly empty: number;
  readonly errors: number;
}

export interface DisplayedPreviewTable {
  readonly cols: PowerQueryPreviewColumn[];
  readonly allRows: readonly (readonly unknown[])[];
  readonly displayColIndices: number[];
  readonly displayCols: PowerQueryPreviewColumn[];
  readonly displayRows: { origRowIdx: number; cells: readonly unknown[] }[];
  readonly colOnlyFilter: boolean;
  readonly needle: string;
}

export function asTaggedCell(val: unknown): TaggedCell | null {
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
        return uiT("ui.vbide.pq.preview.nestedTable", { count: tag.cols ?? 0 });
      case "record":
        return uiT("ui.vbide.pq.preview.nestedRecord", { count: tag.fields ?? 0 });
      case "list":
        return uiT("ui.vbide.pq.preview.nestedList", {
          count: `${tag.count ?? 0}${tag.hasMore ? "+" : ""}`,
        });
      case "binary":
        return typeof tag.bytes === "number"
          ? uiT("ui.vbide.pq.preview.nestedBinaryBytes", { bytes: formatLocaleNumber(tag.bytes) })
          : uiT("ui.vbide.pq.preview.nestedBinary");
      case "function":
        return uiT("ui.vbide.pq.preview.nestedFunction");
      case "error":
        return uiT("ui.vbide.pq.preview.errorCell", {
          reason: tag.reason ?? uiT("ui.vbide.pq.preview.errorFallback"),
        });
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
  if (
    lower.includes("int64") ||
    lower.includes("int32") ||
    lower.includes("int16") ||
    lower.includes("byte")
  ) {
    return { label: "123", tone: "num" };
  }
  if (lower.includes("currency")) return { label: "$", tone: "num" };
  if (lower.includes("percentage")) return { label: "%", tone: "num" };
  if (
    lower.includes("number") ||
    lower.includes("double") ||
    lower.includes("single") ||
    lower.includes("decimal")
  ) {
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

export function computeColumnQuality(
  rows: readonly (readonly unknown[])[],
  colIdx: number,
): ColumnQualitySummary {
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
    .sort((a, b) => b[1] - a[1] || compareLocaleStrings(a[0], b[0]))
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
  if (colDiff !== 0) {
    badges.push(
      uiTPlural("ui.vbide.pq.preview.deltaColsOne", "ui.vbide.pq.preview.deltaColsMany", colDiff, {
        signed: `${colDiff > 0 ? "+" : ""}${colDiff}`,
      }),
    );
  }
  if (rowDiff !== null && rowDiff !== 0) {
    badges.push(
      uiTPlural("ui.vbide.pq.preview.deltaRowsOne", "ui.vbide.pq.preview.deltaRowsMany", rowDiff, {
        signed: `${rowDiff > 0 ? "+" : ""}${rowDiff}`,
      }),
    );
  }
  if (typeChanges > 0) {
    badges.push(
      uiTPlural(
        "ui.vbide.pq.preview.deltaTypesOne",
        "ui.vbide.pq.preview.deltaTypesMany",
        typeChanges,
      ),
    );
  }
  if (errorDiff !== 0) {
    badges.push(
      uiTPlural(
        "ui.vbide.pq.preview.deltaErrorsOne",
        "ui.vbide.pq.preview.deltaErrorsMany",
        errorDiff,
        {
          signed: `${errorDiff > 0 ? "+" : ""}${errorDiff}`,
        },
      ),
    );
  }

  return { colDiff, rowDiff, typeChanges, errorDiff, badges };
}

export function formatPreviewAsCsv(
  columns: readonly PowerQueryPreviewColumn[],
  rows: readonly (readonly unknown[])[],
): string {
  const esc = (s: string): string => (/[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);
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

export function comparePreviewCells(a: unknown, b: unknown): number {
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
  return compareLocaleStringsNumeric(formatCellText(a), formatCellText(b));
}
