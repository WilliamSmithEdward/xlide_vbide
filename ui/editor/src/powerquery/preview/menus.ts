import { showContextMenu, type ContextMenuItem } from "../../contextmenu.js";
import type { PowerQueryPreviewColumn, PowerQueryPreviewReply } from "../pqStore.js";
import {
  asTaggedCell,
  formatCellText,
  formatPreviewAsCsv,
  formatPreviewAsJson,
  formatPreviewAsMarkdown,
  formatPreviewAsTsv,
  type DisplayedPreviewTable,
} from "./dataModel.js";
import {
  CHANGE_TYPE_TARGETS,
  buildInsertedStepSnippet,
  escapeMQuotedText,
  formatMColumnSelector,
  formatMLiteralValue,
} from "./mTransform.js";

export interface PreviewExportMenuContext {
  readonly reply: PowerQueryPreviewReply;
  readonly anchor: HTMLElement;
  readonly filterQuery: string;
  readonly getDisplayedTable: (r: PowerQueryPreviewReply) => DisplayedPreviewTable;
  readonly copyToClipboard: (text: string, successMsg: string) => void;
}

export function openPreviewExportMenu(ctx: PreviewExportMenuContext): void {
  const r = ctx.reply;
  if (!r.ok) return;
  const rect = ctx.anchor.getBoundingClientRect();
  const items: ContextMenuItem[] = [];
  if (r.kind === "table") {
    const view = ctx.getDisplayedTable(r);
    const exportCols = view.displayCols;
    const exportRows = view.displayRows.map((entry) =>
      view.displayColIndices.map((cIdx) => (cIdx < entry.cells.length ? entry.cells[cIdx] : null)),
    );
    items.push(
      {
        label: "Copy as CSV",
        run: () =>
          ctx.copyToClipboard(formatPreviewAsCsv(exportCols, exportRows), "Copied preview as CSV."),
      },
      {
        label: "Copy as TSV (Excel)",
        run: () =>
          ctx.copyToClipboard(formatPreviewAsTsv(exportCols, exportRows), "Copied preview as TSV."),
      },
      {
        label: "Copy as JSON",
        run: () =>
          ctx.copyToClipboard(
            formatPreviewAsJson(exportCols, exportRows),
            "Copied preview as JSON.",
          ),
      },
      {
        label: "Copy as Markdown Table",
        run: () =>
          ctx.copyToClipboard(
            formatPreviewAsMarkdown(exportCols, exportRows),
            "Copied preview as Markdown.",
          ),
      },
    );
  } else if (r.kind === "record") {
    const needle = ctx.filterQuery.trim().toLowerCase();
    const allFields = r.fields ?? [];
    const fields = needle
      ? allFields.filter(
          (f) =>
            f.name.toLowerCase().includes(needle) ||
            formatCellText(f.value).toLowerCase().includes(needle),
        )
      : allFields;
    const obj: Record<string, unknown> = {};
    for (const f of fields) obj[f.name] = f.value;
    items.push({
      label: "Copy Record as JSON",
      run: () => ctx.copyToClipboard(JSON.stringify(obj, null, 2), "Copied record as JSON."),
    });
  } else if (r.kind === "list") {
    const needle = ctx.filterQuery.trim().toLowerCase();
    const allItems = r.items ?? [];
    const filtered = needle
      ? allItems.filter((it) => formatCellText(it.value).toLowerCase().includes(needle))
      : allItems;
    const vals = filtered.map((it) => it.value);
    items.push({
      label: "Copy List as JSON",
      run: () => ctx.copyToClipboard(JSON.stringify(vals, null, 2), "Copied list as JSON."),
    });
  }
  if (items.length > 0) {
    showContextMenu(rect.left, rect.bottom + 2, items);
  }
}

export interface ColumnContextMenuOptions {
  readonly x: number;
  readonly y: number;
  readonly col: PowerQueryPreviewColumn;
  readonly cIdx: number;
  readonly allCols: readonly PowerQueryPreviewColumn[];
  readonly allRows: readonly (readonly unknown[])[];
  readonly sortColIdx: number | null;
  readonly sortDir: "asc" | "desc" | null;
  readonly canInsertStep: boolean;
  readonly onSetSort: (colIdx: number | null, dir: "asc" | "desc" | null) => void;
  readonly copyToClipboard: (text: string, successMsg: string) => void;
  readonly insertAndMaybePreview: (stepName: string, expression: string) => void;
}

export function openPreviewColumnContextMenu(opts: ColumnContextMenuOptions): void {
  const { x, y, col, cIdx, allCols, allRows } = opts;
  const selector = formatMColumnSelector(col.name);
  const items: ContextMenuItem[] = [
    {
      label: `Sort Preview Ascending`,
      checked: opts.sortColIdx === cIdx && opts.sortDir === "asc",
      run: () => opts.onSetSort(cIdx, "asc"),
    },
    {
      label: `Sort Preview Descending`,
      checked: opts.sortColIdx === cIdx && opts.sortDir === "desc",
      run: () => opts.onSetSort(cIdx, "desc"),
    },
    ...(opts.sortColIdx !== null
      ? [
          {
            label: "Clear Preview Sort",
            run: () => opts.onSetSort(null, null),
          },
        ]
      : []),
    {},
    {
      label: `Copy selector ${selector}`,
      run: () => opts.copyToClipboard(selector, `Copied ${selector}.`),
    },
    {
      label: `Copy name "${col.name}"`,
      run: () => opts.copyToClipboard(escapeMQuotedText(col.name), `Copied "${col.name}".`),
    },
    {
      label: "Copy Preview as CSV",
      run: () =>
        opts.copyToClipboard(formatPreviewAsCsv(allCols, allRows), "Copied preview rows as CSV."),
    },
    {
      label: "Copy Preview as TSV (Excel)",
      run: () =>
        opts.copyToClipboard(formatPreviewAsTsv(allCols, allRows), "Copied preview rows as TSV."),
    },
  ];

  // Only offer top-level M step insertion when viewing the final query output (never when drilled or time-traveling an intermediate step).
  if (opts.canInsertStep) {
    items.push(
      {},
      {
        label: `Insert Step: Filter Non-Empty ${selector}`,
        run: () => {
          const snip = buildInsertedStepSnippet("filterNotNull", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: `Insert Step: Sort Ascending by "${col.name}"`,
        run: () => {
          const snip = buildInsertedStepSnippet("sortAsc", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: `Insert Step: Sort Descending by "${col.name}"`,
        run: () => {
          const snip = buildInsertedStepSnippet("sortDesc", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: `Insert Step: Remove Column "${col.name}"`,
        run: () => {
          const snip = buildInsertedStepSnippet("removeColumn", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {},
      ...CHANGE_TYPE_TARGETS.map((target) => ({
        label: `Insert Step: Change Type -> ${target.label}`,
        run: () => {
          const snip = buildInsertedStepSnippet("changeType", "__PREV__", col.name, target.mType);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      })),
    );
  }

  showContextMenu(x, y, items);
}

export interface CellContextMenuOptions {
  readonly x: number;
  readonly y: number;
  readonly col: PowerQueryPreviewColumn;
  readonly cell: unknown;
  readonly row: readonly unknown[];
  readonly allCols: readonly PowerQueryPreviewColumn[];
  readonly allRows: readonly (readonly unknown[])[];
  readonly canInsertStep: boolean;
  readonly copyToClipboard: (text: string, successMsg: string) => void;
  readonly insertAndMaybePreview: (stepName: string, expression: string) => void;
}

export function openPreviewCellContextMenu(opts: CellContextMenuOptions): void {
  const { x, y, col, cell, row, allCols, allRows } = opts;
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
      run: () => opts.copyToClipboard(formatCellText(cell), "Copied cell value."),
    },
    {
      label: "Copy Cell as M Literal",
      run: () => opts.copyToClipboard(literal, "Copied M literal."),
    },
    {
      label: "Copy Row as JSON",
      run: () => {
        const obj: Record<string, unknown> = {};
        for (let i = 0; i < allCols.length; i++) {
          obj[allCols[i]!.name] = i < row.length ? row[i] : null;
        }
        opts.copyToClipboard(JSON.stringify(obj, null, 2), "Copied row as JSON.");
      },
    },
    {
      label: "Copy Preview as CSV",
      run: () =>
        opts.copyToClipboard(formatPreviewAsCsv(allCols, allRows), "Copied preview rows as CSV."),
    },
    {},
    {
      label: `Copy selector ${selector}`,
      run: () => opts.copyToClipboard(selector, `Copied ${selector}.`),
    },
  ];

  if (opts.canInsertStep && isScalarLike) {
    const shortVal = literal.length > 28 ? `${literal.slice(0, 25)}...` : literal;
    items.push(
      {},
      {
        label: `Insert Step: Filter ${selector} = ${shortVal}`,
        run: () => {
          const snip = buildInsertedStepSnippet("filterEquals", "__PREV__", col.name, literal);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: `Insert Step: Exclude ${selector} = ${shortVal}`,
        run: () => {
          const snip = buildInsertedStepSnippet("filterNotEquals", "__PREV__", col.name, literal);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
    );
  }

  showContextMenu(x, y, items);
}
