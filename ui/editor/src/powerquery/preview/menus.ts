import { showContextMenu, type ContextMenuItem } from "../../contextmenu.js";
import { uiT } from "../../i18n.js";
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
        label: uiT("ui.vbide.pq.preview.menu.copyCsv"),
        run: () =>
          ctx.copyToClipboard(
            formatPreviewAsCsv(exportCols, exportRows),
            uiT("ui.vbide.pq.preview.copiedCsv"),
          ),
      },
      {
        label: uiT("ui.vbide.pq.preview.menu.copyTsv"),
        run: () =>
          ctx.copyToClipboard(
            formatPreviewAsTsv(exportCols, exportRows),
            uiT("ui.vbide.pq.preview.copiedTsv"),
          ),
      },
      {
        label: uiT("ui.vbide.pq.preview.menu.copyJson"),
        run: () =>
          ctx.copyToClipboard(
            formatPreviewAsJson(exportCols, exportRows),
            uiT("ui.vbide.pq.preview.copiedJson"),
          ),
      },
      {
        label: uiT("ui.vbide.pq.preview.menu.copyMarkdown"),
        run: () =>
          ctx.copyToClipboard(
            formatPreviewAsMarkdown(exportCols, exportRows),
            uiT("ui.vbide.pq.preview.copiedMarkdown"),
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
      label: uiT("ui.vbide.pq.preview.menu.copyRecordJson"),
      run: () =>
        ctx.copyToClipboard(
          JSON.stringify(obj, null, 2),
          uiT("ui.vbide.pq.preview.copiedRecordJson"),
        ),
    });
  } else if (r.kind === "list") {
    const needle = ctx.filterQuery.trim().toLowerCase();
    const allItems = r.items ?? [];
    const filtered = needle
      ? allItems.filter((it) => formatCellText(it.value).toLowerCase().includes(needle))
      : allItems;
    const vals = filtered.map((it) => it.value);
    items.push({
      label: uiT("ui.vbide.pq.preview.menu.copyListJson"),
      run: () =>
        ctx.copyToClipboard(
          JSON.stringify(vals, null, 2),
          uiT("ui.vbide.pq.preview.copiedListJson"),
        ),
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
      label: uiT("ui.vbide.pq.preview.menu.sortAsc"),
      checked: opts.sortColIdx === cIdx && opts.sortDir === "asc",
      run: () => opts.onSetSort(cIdx, "asc"),
    },
    {
      label: uiT("ui.vbide.pq.preview.menu.sortDesc"),
      checked: opts.sortColIdx === cIdx && opts.sortDir === "desc",
      run: () => opts.onSetSort(cIdx, "desc"),
    },
    ...(opts.sortColIdx !== null
      ? [
          {
            label: uiT("ui.vbide.pq.preview.menu.clearSort"),
            run: () => opts.onSetSort(null, null),
          },
        ]
      : []),
    {},
    {
      label: uiT("ui.vbide.pq.preview.menu.copySelector", { selector }),
      run: () =>
        opts.copyToClipboard(selector, uiT("ui.vbide.pq.preview.copiedValue", { value: selector })),
    },
    {
      label: uiT("ui.vbide.pq.preview.menu.copyName", { name: col.name }),
      run: () =>
        opts.copyToClipboard(
          escapeMQuotedText(col.name),
          uiT("ui.vbide.pq.preview.copiedValue", { value: `"${col.name}"` }),
        ),
    },
    {
      label: uiT("ui.vbide.pq.preview.menu.copyPreviewCsv"),
      run: () =>
        opts.copyToClipboard(
          formatPreviewAsCsv(allCols, allRows),
          uiT("ui.vbide.pq.preview.copiedCsv"),
        ),
    },
    {
      label: uiT("ui.vbide.pq.preview.menu.copyPreviewTsv"),
      run: () =>
        opts.copyToClipboard(
          formatPreviewAsTsv(allCols, allRows),
          uiT("ui.vbide.pq.preview.copiedTsv"),
        ),
    },
  ];

  // Only offer top-level M step insertion when viewing the final query output (never when drilled or time-traveling an intermediate step).
  if (opts.canInsertStep) {
    items.push(
      {},
      {
        label: uiT("ui.vbide.pq.preview.menu.insertFilterNonEmpty", { selector }),
        run: () => {
          const snip = buildInsertedStepSnippet("filterNotNull", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: uiT("ui.vbide.pq.preview.menu.insertSortAsc", { name: col.name }),
        run: () => {
          const snip = buildInsertedStepSnippet("sortAsc", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: uiT("ui.vbide.pq.preview.menu.insertSortDesc", { name: col.name }),
        run: () => {
          const snip = buildInsertedStepSnippet("sortDesc", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: uiT("ui.vbide.pq.preview.menu.insertRemoveColumn", { name: col.name }),
        run: () => {
          const snip = buildInsertedStepSnippet("removeColumn", "__PREV__", col.name);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {},
      ...CHANGE_TYPE_TARGETS.map((target) => ({
        label: uiT("ui.vbide.pq.preview.menu.insertChangeType", { target: uiT(target.labelKey) }),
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
      label: uiT("ui.vbide.pq.preview.menu.copyCellValue"),
      run: () =>
        opts.copyToClipboard(formatCellText(cell), uiT("ui.vbide.pq.preview.copiedCellValue")),
    },
    {
      label: uiT("ui.vbide.pq.preview.menu.copyCellLiteral"),
      run: () => opts.copyToClipboard(literal, uiT("ui.vbide.pq.preview.copiedMLiteral")),
    },
    {
      label: uiT("ui.vbide.pq.preview.menu.copyRowJson"),
      run: () => {
        const obj: Record<string, unknown> = {};
        for (let i = 0; i < allCols.length; i++) {
          obj[allCols[i]!.name] = i < row.length ? row[i] : null;
        }
        opts.copyToClipboard(
          JSON.stringify(obj, null, 2),
          uiT("ui.vbide.pq.preview.copiedRowJson"),
        );
      },
    },
    {
      label: uiT("ui.vbide.pq.preview.menu.copyPreviewCsv"),
      run: () =>
        opts.copyToClipboard(
          formatPreviewAsCsv(allCols, allRows),
          uiT("ui.vbide.pq.preview.copiedCsv"),
        ),
    },
    {},
    {
      label: uiT("ui.vbide.pq.preview.menu.copySelector", { selector }),
      run: () =>
        opts.copyToClipboard(selector, uiT("ui.vbide.pq.preview.copiedValue", { value: selector })),
    },
  ];

  if (opts.canInsertStep && isScalarLike) {
    const shortVal = literal.length > 28 ? `${literal.slice(0, 25)}...` : literal;
    items.push(
      {},
      {
        label: uiT("ui.vbide.pq.preview.menu.insertFilterEquals", { selector, value: shortVal }),
        run: () => {
          const snip = buildInsertedStepSnippet("filterEquals", "__PREV__", col.name, literal);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
      {
        label: uiT("ui.vbide.pq.preview.menu.insertExcludeEquals", { selector, value: shortVal }),
        run: () => {
          const snip = buildInsertedStepSnippet("filterNotEquals", "__PREV__", col.name, literal);
          opts.insertAndMaybePreview(snip.stepName, snip.expression);
        },
      },
    );
  }

  showContextMenu(x, y, items);
}
