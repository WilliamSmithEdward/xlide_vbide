import { localizeHostMessage } from "../../hostmessagei18n.js";
import { uiT } from "../../i18n.js";
import { formatMIdentifier } from "../mCatalog.js";
import type {
  PowerQueryDrillStep,
  PowerQueryPreviewColumn,
  PowerQueryPreviewError,
  PowerQueryPreviewReply,
} from "../pqStore.js";
import {
  asTaggedCell,
  formatCellText,
  mTypeGlyph,
  type ColumnProfileStats,
  type ColumnQualitySummary,
  type DisplayedPreviewTable,
} from "./dataModel.js";

export interface CellPopulateHandlers {
  readonly onInspectError: (err: PowerQueryPreviewError) => void;
  readonly onDrill: (hop: PowerQueryDrillStep) => void;
}

export function populatePreviewCell(
  td: HTMLTableCellElement,
  cell: unknown,
  drillHop: PowerQueryDrillStep,
  handlers: CellPopulateHandlers,
): void {
  if (cell === null || cell === undefined) {
    td.className = "pq-cell-null";
    td.textContent = "null";
    return;
  }
  if (cell === "") {
    td.className = "pq-cell-empty";
    td.textContent = '""';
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
    td.textContent = cell;
    return;
  }

  const tag = asTaggedCell(cell);
  if (tag) {
    if (tag.__xlide === "error") {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pq-cell-pill error";
      btn.textContent = uiT("ui.vbide.pq.preview.errorCell", {
        reason: tag.reason ?? uiT("ui.vbide.pq.preview.errorFallback"),
      });
      btn.title = tag.message ?? uiT("ui.vbide.pq.preview.evalErrorTitle");
      btn.addEventListener("click", () => {
        handlers.onInspectError({
          reason: tag.reason ?? uiT("ui.vbide.pq.preview.errorFallback"),
          message: tag.message ?? uiT("ui.vbide.pq.preview.evalErrorTitle"),
          detail: tag.detail ?? null,
        });
      });
      td.appendChild(btn);
      return;
    }

    if (tag.__xlide === "table" || tag.__xlide === "record" || tag.__xlide === "list") {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pq-cell-pill nested";
      btn.textContent = formatCellText(cell);
      btn.title = uiT("ui.vbide.pq.preview.drillNestedTitle");
      btn.addEventListener("click", () => {
        handlers.onDrill(drillHop);
      });
      td.appendChild(btn);
      return;
    }

    if (
      tag.__xlide === "date" ||
      tag.__xlide === "datetime" ||
      tag.__xlide === "datetimezone" ||
      tag.__xlide === "time" ||
      tag.__xlide === "duration"
    ) {
      td.className = "pq-cell-date";
      td.textContent = tag.text ?? "";
      return;
    }

    td.className = "pq-cell-muted";
    td.textContent = formatCellText(cell);
    return;
  }

  td.textContent = formatCellText(cell);
}

export function renderPreviewCrumbs(opts: {
  readonly crumbsBar: HTMLElement;
  readonly collapsed: boolean;
  readonly drillPath: readonly PowerQueryDrillStep[];
  readonly activeStep: string | null;
  readonly queryLabel: string;
  readonly onResetRoot: () => void;
  readonly onSliceTo: (len: number) => void;
}): void {
  const { crumbsBar, collapsed, drillPath, activeStep, queryLabel } = opts;
  if (collapsed || drillPath.length === 0) {
    crumbsBar.hidden = true;
    crumbsBar.replaceChildren();
    return;
  }
  crumbsBar.hidden = false;
  const frag = document.createDocumentFragment();

  const rootBtn = document.createElement("button");
  rootBtn.type = "button";
  rootBtn.className = "pq-crumb-btn";
  rootBtn.textContent = activeStep
    ? `${queryLabel || uiT("ui.vbide.pq.preview.crumbQuery")} (${activeStep})`
    : queryLabel || uiT("ui.vbide.pq.preview.crumbRoot");
  rootBtn.addEventListener("click", () => opts.onResetRoot());
  frag.appendChild(rootBtn);

  for (let i = 0; i < drillPath.length; i++) {
    const sep = document.createElement("span");
    sep.className = "pq-crumb-sep";
    sep.textContent = ">";
    frag.appendChild(sep);

    const hop = drillPath[i]!;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "pq-crumb-btn" + (i === drillPath.length - 1 ? " current" : "");
    btn.textContent =
      hop.label ??
      (hop.kind === "cell"
        ? uiT("ui.vbide.pq.preview.crumbRowCol", {
            row: (hop.row ?? 0) + 1,
            column: hop.column ?? "",
          })
        : hop.kind === "field"
          ? `[${hop.field ?? ""}]`
          : `{${hop.index ?? 0}}`);
    const targetLen = i + 1;
    btn.addEventListener("click", () => {
      if (targetLen < drillPath.length) {
        opts.onSliceTo(targetLen);
      }
    });
    frag.appendChild(btn);
  }

  crumbsBar.replaceChildren(frag);
}

export function renderPreviewProfileBar(opts: {
  readonly profileBar: HTMLElement;
  readonly collapsed: boolean;
  readonly selectedProfileCol: number | null;
  readonly cols: readonly PowerQueryPreviewColumn[];
  readonly getStats: (col: PowerQueryPreviewColumn, colIdx: number) => ColumnProfileStats;
  readonly filterQuery: string;
  readonly onClose: () => void;
  readonly onSetFilter: (val: string) => void;
}): void {
  const { profileBar, collapsed, selectedProfileCol, cols } = opts;
  if (collapsed || selectedProfileCol === null || selectedProfileCol >= cols.length) {
    profileBar.hidden = true;
    profileBar.replaceChildren();
    return;
  }

  const col = cols[selectedProfileCol]!;
  const stats = opts.getStats(col, selectedProfileCol);
  profileBar.hidden = false;

  const frag = document.createDocumentFragment();
  const head = document.createElement("div");
  head.className = "pq-profile-head";

  const nameEl = document.createElement("strong");
  nameEl.textContent = col.name;
  const typeEl = document.createElement("span");
  typeEl.className = "pq-pill";
  typeEl.textContent = col.nullable
    ? uiT("ui.vbide.pq.preview.typeNullable", { typeName: col.typeName })
    : col.typeName;

  const metrics = document.createElement("span");
  metrics.className = "pq-profile-metrics";
  metrics.textContent = [
    uiT("ui.vbide.pq.preview.profileValid", { count: stats.valid }),
    uiT("ui.vbide.pq.preview.profileEmpty", { count: stats.empty }),
    uiT("ui.vbide.pq.preview.profileErrors", { count: stats.errors }),
    uiT("ui.vbide.pq.preview.profileDistinct", { count: stats.distinct }),
    uiT("ui.vbide.pq.preview.profileUnique", { count: stats.unique }),
    stats.min !== null ? uiT("ui.vbide.pq.preview.profileMin", { value: stats.min }) : "",
    stats.max !== null ? uiT("ui.vbide.pq.preview.profileMax", { value: stats.max }) : "",
  ]
    .filter(Boolean)
    .join(" · ");

  const close = document.createElement("button");
  close.type = "button";
  close.className = "pq-icon-btn codicon codicon-close";
  close.setAttribute("aria-label", uiT("ui.vbide.pq.preview.closeProfileAria"));
  close.addEventListener("click", () => opts.onClose());

  head.append(nameEl, typeEl, metrics, close);
  frag.appendChild(head);

  if (stats.topValues.length > 0) {
    const dist = document.createElement("div");
    dist.className = "pq-profile-dist";
    const maxCount = stats.topValues[0]!.count;
    for (const item of stats.topValues) {
      const chip = document.createElement("button");
      chip.type = "button";
      const activeFilter =
        opts.filterQuery.trim().toLowerCase() === item.label.trim().toLowerCase();
      chip.className = "pq-profile-chip" + (activeFilter ? " active" : "");
      chip.title = activeFilter
        ? uiT("ui.vbide.pq.preview.clearValueFilterTitle", { value: item.label })
        : uiT("ui.vbide.pq.preview.filterByValueTitle", { value: item.label });
      const bar = document.createElement("span");
      bar.className = "pq-profile-bar-fill";
      bar.style.width = `${Math.max(8, Math.round((item.count / maxCount) * 100))}%`;
      const lbl = document.createElement("span");
      lbl.className = "pq-profile-chip-label";
      lbl.textContent = `${item.label} (${item.count})`;
      chip.append(bar, lbl);
      chip.addEventListener("click", () => {
        opts.onSetFilter(activeFilter ? "" : item.label);
      });
      dist.appendChild(chip);
    }
    frag.appendChild(dist);
  }

  profileBar.replaceChildren(frag);
}

export function renderPreviewErrorInspectBar(opts: {
  readonly errorInspectBar: HTMLElement;
  readonly collapsed: boolean;
  readonly inspectedError: PowerQueryPreviewError | null;
  readonly onDismiss: () => void;
}): void {
  const { errorInspectBar, collapsed, inspectedError } = opts;
  if (collapsed || !inspectedError) {
    errorInspectBar.hidden = true;
    errorInspectBar.replaceChildren();
    return;
  }
  errorInspectBar.hidden = false;
  const text = document.createElement("span");
  text.className = "pq-err-inspect-text";
  const reason =
    inspectedError.reason === "EvaluationError"
      ? uiT("ui.vbide.pq.preview.evaluationError")
      : localizeHostMessage(inspectedError.reason, uiT);
  const message = localizeHostMessage(inspectedError.message, uiT);
  const detail = inspectedError.detail ? localizeHostMessage(inspectedError.detail, uiT) : "";
  text.textContent = `${reason}: ${message}${detail ? ` (${detail})` : ""}`;
  const close = document.createElement("button");
  close.type = "button";
  close.className = "pq-icon-btn codicon codicon-close";
  close.setAttribute("aria-label", uiT("ui.vbide.pq.preview.dismissErrorAria"));
  close.addEventListener("click", () => opts.onDismiss());
  errorInspectBar.replaceChildren(text, close);
}

export interface TableRenderContext {
  readonly bodyEl: HTMLElement;
  readonly view: DisplayedPreviewTable;
  readonly filterQuery: string;
  readonly selectedProfileCol: number | null;
  readonly sortColIdx: number | null;
  readonly sortDir: "asc" | "desc" | null;
  readonly getQuality: (cIdx: number) => ColumnQualitySummary;
  readonly onToggleProfile: (cIdx: number, shiftKey: boolean) => void;
  readonly onColumnContextMenu: (
    x: number,
    y: number,
    col: PowerQueryPreviewColumn,
    cIdx: number,
    allCols: readonly PowerQueryPreviewColumn[],
    allRows: readonly (readonly unknown[])[],
  ) => void;
  readonly onCellContextMenu: (
    x: number,
    y: number,
    col: PowerQueryPreviewColumn,
    cell: unknown,
    row: readonly unknown[],
    allCols: readonly PowerQueryPreviewColumn[],
    allRows: readonly (readonly unknown[])[],
  ) => void;
  readonly cellHandlers: CellPopulateHandlers;
}

export function renderPreviewTable(ctx: TableRenderContext): void {
  const { cols, allRows, displayColIndices, displayRows, needle } = ctx.view;

  if (cols.length === 0) {
    const empty = document.createElement("div");
    empty.className = "pq-preview-empty";
    empty.textContent = uiT("ui.vbide.pq.preview.emptyTable");
    ctx.bodyEl.replaceChildren(empty);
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
      if (col) ctx.onColumnContextMenu(x, y, col, cIdx, cols, allRows);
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
        ctx.onCellContextMenu(x, y, col, cell, row, cols, allRows);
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
    const isSelected = ctx.selectedProfileCol === cIdx;
    th.className = "pq-grid-colhead" + (isSelected ? " selected" : "");
    th.dataset.col = String(cIdx);
    th.tabIndex = 0;
    if (isSelected) th.setAttribute("aria-current", "true");
    if (ctx.sortColIdx === cIdx && ctx.sortDir) {
      th.setAttribute("aria-sort", ctx.sortDir === "asc" ? "ascending" : "descending");
    }

    const quality = ctx.getQuality(cIdx);
    const glyph = mTypeGlyph(col.typeName, col.kind);

    const topRow = document.createElement("div");
    topRow.className = "pq-colhead-top";

    const typeBadge = document.createElement("span");
    typeBadge.className = `pq-type-glyph tone-${glyph.tone}`;
    typeBadge.textContent = glyph.label;
    typeBadge.title = col.nullable
      ? uiT("ui.vbide.pq.preview.typeNullable", { typeName: col.typeName })
      : col.typeName;

    const nameEl = document.createElement("span");
    nameEl.className = "pq-colhead-name";
    nameEl.textContent = col.name;

    topRow.append(typeBadge, nameEl);

    if (ctx.sortColIdx === cIdx && ctx.sortDir) {
      const sortIcon = document.createElement("span");
      sortIcon.className = "pq-col-sort";
      sortIcon.setAttribute("aria-hidden", "true");
      sortIcon.textContent = ctx.sortDir === "asc" ? "▲" : "▼";
      topRow.appendChild(sortIcon);
    }

    // 3px Column Quality bar (Valid / Error / Empty: handles 0 rows and guarantees >=2% sliver for any error!)
    const qBar = document.createElement("div");
    qBar.className = "pq-col-quality";
    if (quality.total > 0) {
      let validPct = Math.round((quality.valid / quality.total) * 100);
      const errPct =
        quality.errors > 0 ? Math.max(2, Math.round((quality.errors / quality.total) * 100)) : 0;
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
    th.title = uiT("ui.vbide.pq.preview.colQualityTitle", {
      name: col.name,
      typeName: col.typeName,
      valid: quality.valid,
      empty: quality.empty,
      errors: quality.errors,
    });

    th.append(topRow, qBar);
    th.addEventListener("click", (ev) => ctx.onToggleProfile(cIdx, ev.shiftKey));
    th.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter" || ev.key === " ") {
        ev.preventDefault();
        ctx.onToggleProfile(cIdx, ev.shiftKey);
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
    td.textContent = needle
      ? uiT("ui.vbide.pq.preview.noRowsMatching", { query: ctx.filterQuery })
      : uiT("ui.vbide.pq.preview.zeroRows");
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
        populatePreviewCell(
          td,
          cell,
          { kind: "cell", row: origRowIdx, column: col.name },
          ctx.cellHandlers,
        );
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
  }

  table.appendChild(tbody);
  wrap.appendChild(table);
  ctx.bodyEl.replaceChildren(wrap);
}

export function renderPreviewRecord(opts: {
  readonly bodyEl: HTMLElement;
  readonly reply: PowerQueryPreviewReply;
  readonly filterQuery: string;
  readonly cellHandlers: CellPopulateHandlers;
}): string | null {
  const allFields = opts.reply.fields ?? [];
  const needle = opts.filterQuery.trim().toLowerCase();
  const fields = needle
    ? allFields.filter(
        (f) =>
          f.name.toLowerCase().includes(needle) ||
          formatCellText(f.value).toLowerCase().includes(needle),
      )
    : allFields;

  const wrap = document.createElement("div");
  wrap.className = "pq-grid-wrap";
  const table = document.createElement("table");
  table.className = "pq-grid";

  const thead = document.createElement("thead");
  const headRow = document.createElement("tr");
  for (const labelKey of [
    "ui.vbide.pq.preview.colField",
    "ui.vbide.pq.preview.colType",
    "ui.vbide.pq.preview.colValue",
  ]) {
    const th = document.createElement("th");
    th.textContent = uiT(labelKey);
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  if (fields.length === 0) {
    const tr = document.createElement("tr");
    const td = document.createElement("td");
    td.colSpan = 3;
    td.className = "pq-grid-empty-row";
    td.textContent = needle
      ? uiT("ui.vbide.pq.preview.noFieldsMatching", { query: opts.filterQuery })
      : uiT("ui.vbide.pq.preview.emptyRecord");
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
      populatePreviewCell(valTd, f.value, { kind: "field", field: f.name }, opts.cellHandlers);
      tr.append(nameTd, typeTd, valTd);
      tbody.appendChild(tr);
    }
  }
  table.appendChild(tbody);
  wrap.appendChild(table);
  opts.bodyEl.replaceChildren(wrap);
  return needle
    ? uiT("ui.vbide.pq.preview.filteredFields", {
        shown: fields.length,
        total: allFields.length,
      })
    : null;
}

export function renderPreviewList(opts: {
  readonly bodyEl: HTMLElement;
  readonly reply: PowerQueryPreviewReply;
  readonly filterQuery: string;
  readonly cellHandlers: CellPopulateHandlers;
}): string | null {
  const allItems = opts.reply.items ?? [];
  const needle = opts.filterQuery.trim().toLowerCase();
  const items = needle
    ? allItems.filter(
        (it) =>
          String(it.index).includes(needle) ||
          formatCellText(it.value).toLowerCase().includes(needle),
      )
    : allItems;

  const wrap = document.createElement("div");
  wrap.className = "pq-grid-wrap";
  const table = document.createElement("table");
  table.className = "pq-grid";

  const thead = document.createElement("thead");
  const headRow = document.createElement("tr");
  const numTh = document.createElement("th");
  numTh.className = "pq-grid-rownum";
  numTh.textContent = "#";
  headRow.appendChild(numTh);
  for (const labelKey of ["ui.vbide.pq.preview.colType", "ui.vbide.pq.preview.colValue"]) {
    const th = document.createElement("th");
    th.textContent = uiT(labelKey);
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  if (items.length === 0) {
    const tr = document.createElement("tr");
    const td = document.createElement("td");
    td.colSpan = 3;
    td.className = "pq-grid-empty-row";
    td.textContent = needle
      ? uiT("ui.vbide.pq.preview.noItemsMatching", { query: opts.filterQuery })
      : uiT("ui.vbide.pq.preview.emptyList");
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
      populatePreviewCell(
        valTd,
        item.value,
        { kind: "item", index: item.index },
        opts.cellHandlers,
      );
      tr.append(idxTd, typeTd, valTd);
      tbody.appendChild(tr);
    }
  }
  table.appendChild(tbody);
  wrap.appendChild(table);
  opts.bodyEl.replaceChildren(wrap);
  return needle
    ? uiT("ui.vbide.pq.preview.filteredItems", {
        shown: items.length,
        total: allItems.length,
      })
    : null;
}

export function renderPreviewFunction(bodyEl: HTMLElement, r: PowerQueryPreviewReply): void {
  const info = r.functionInfo;
  const card = document.createElement("div");
  card.className = "pq-preview-fn-card";
  const params = info?.parameters ?? [];
  const sig = document.createElement("code");
  sig.className = "pq-preview-fn-sig";
  const paramText = params
    .map((p) => `${p.optional ? "optional " : ""}${formatMIdentifier(p.name)} as ${p.typeName}`)
    .join(", ");
  sig.textContent = uiT("ui.vbide.pq.preview.fnSignature", {
    params: paramText,
    returnType: info?.returnType ?? uiT("ui.vbide.pq.preview.typeAny"),
  });
  card.appendChild(sig);
  if (info?.documentation?.description) {
    const desc = document.createElement("div");
    desc.className = "pq-preview-fn-desc";
    desc.textContent = info.documentation.description;
    card.appendChild(desc);
  }
  bodyEl.replaceChildren(card);
}
