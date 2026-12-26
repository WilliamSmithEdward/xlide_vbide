import type * as monaco from "monaco-editor/editor/editor.api.js";
import { formatLocaleNumber, uiT, uiTPlural } from "../../i18n.js";
import { memberGlyphElement, pqQueryGlyphClass } from "../../membericons.js";
import { applyPowerQueryMarkers, getModelMParse } from "../mLanguage.js";
import { computeWorkbookLineage } from "../mLineage.js";
import {
  loadTargetLabel,
  type PowerQueryItem,
  type PowerQueryStore,
  type PowerQueryWorkbook,
} from "../pqStore.js";
import type { PowerQueryLoadPayload } from "./types.js";
import { sf } from "../../sf.js";

export interface DiagnosticsCursorState {
  index: number;
  navigatedOnce: boolean;
}

export function renderDiagnosticsBar(opts: {
  readonly diagFooter: HTMLElement | null;
  readonly model: monaco.editor.ITextModel | null;
  readonly editor: monaco.editor.IStandaloneCodeEditor | null;
  readonly store: PowerQueryStore;
  readonly selectedProject: string;
  readonly selectedQuery: string;
  readonly hasQuery: boolean;
  readonly cursor: DiagnosticsCursorState;
}): void {
  const { diagFooter, model, editor, store, selectedProject, selectedQuery, hasQuery, cursor } =
    opts;
  if (!diagFooter || !model || !hasQuery) {
    if (diagFooter) diagFooter.replaceChildren();
    return;
  }
  const matchedDiags =
    selectedProject && selectedQuery
      ? store.getDiagnosticsForFormula(selectedProject, selectedQuery, model.getValue())
      : [];
  const diags = matchedDiags !== null ? applyPowerQueryMarkers(model, matchedDiags) : [];
  const errors = diags.filter((d) => d.severity === "error");
  const warnings = diags.filter((d) => d.severity === "warning");
  const infos = diags.filter((d) => d.severity === "info");
  const ordered = [...errors, ...warnings, ...infos];

  if (cursor.index >= ordered.length) {
    cursor.index = 0;
    cursor.navigatedOnce = false;
  }

  const frag = document.createDocumentFragment();
  const summary = document.createElement("button");
  summary.type = "button";
  summary.className =
    "pq-diag-summary" +
    (errors.length > 0 ? " has-error" : warnings.length > 0 ? " has-warning" : "");
  const parts: string[] = [];
  if (errors.length > 0 || warnings.length > 0) {
    parts.push(
      uiTPlural(
        "ui.vbide.pq.inspector.errorsCountOne",
        "ui.vbide.pq.inspector.errorsCount",
        errors.length,
      ),
    );
    parts.push(
      uiTPlural(
        "ui.vbide.pq.inspector.warningsCountOne",
        "ui.vbide.pq.inspector.warningsCount",
        warnings.length,
      ),
    );
  }
  if (infos.length > 0) {
    parts.push(uiT("ui.vbide.pq.inspector.infoCount", { count: infos.length }));
  }
  summary.textContent =
    ordered.length === 0 ? uiT("ui.vbide.pq.inspector.noIssues") : parts.join(", ");
  summary.disabled = ordered.length === 0;
  summary.title = ordered.length > 0 ? uiT("ui.vbide.pq.inspector.cycleDiagnostics") : "";
  summary.addEventListener("click", () => {
    if (ordered.length === 0 || !editor) return;
    if (cursor.navigatedOnce) {
      cursor.index = (cursor.index + 1) % ordered.length;
    } else {
      cursor.navigatedOnce = true;
    }
    const target = ordered[cursor.index]!;
    editor.revealLineInCenter(target.startLine);
    editor.setPosition({ lineNumber: target.startLine, column: target.startColumn });
    editor.focus();
    renderDiagnosticsBar(opts);
  });
  frag.appendChild(summary);

  const activeDiag = ordered[cursor.index] ?? ordered[0];
  if (activeDiag) {
    const preview = document.createElement("span");
    preview.className = "pq-diag-first";
    const idxNote = ordered.length > 1 ? `[${cursor.index + 1}/${ordered.length}] ` : "";
    preview.textContent = uiT("ui.vbide.pq.inspector.diagLine", {
      prefix: idxNote,
      line: activeDiag.startLine,
      message: activeDiag.message,
    });
    frag.appendChild(preview);
  }
  diagFooter.replaceChildren(frag);
}

export function highlightActiveStepRow(
  inspectorBody: HTMLElement | null,
  inspectorTab: "steps" | "lineage",
  editor: monaco.editor.IStandaloneCodeEditor | null,
): void {
  if (!inspectorBody || inspectorTab !== "steps" || !editor) return;
  const caretLine = editor.getPosition()?.lineNumber ?? 1;
  const rows = inspectorBody.querySelectorAll<HTMLElement>(".pq-step-row[data-step-line]");
  for (const row of rows) {
    const start = Number(row.dataset.stepLine);
    const end = Number(row.dataset.stepEndLine);
    row.classList.toggle("current", caretLine >= start && caretLine <= end);
  }
}

export interface RenderInspectorContext {
  readonly inspectorBody: HTMLElement | null;
  readonly inspectorTab: "steps" | "lineage";
  readonly workbook: PowerQueryWorkbook | undefined;
  readonly query: PowerQueryItem | undefined;
  readonly model: monaco.editor.ITextModel | null;
  readonly editor: monaco.editor.IStandaloneCodeEditor | null;
  readonly store: PowerQueryStore;
  readonly activePreviewStep: string | null;
  readonly onHighlightActiveStep: () => void;
  readonly onTriggerStepPreview: (stepName: string | null, prevStepName: string | null) => void;
  readonly onSelectQuery: (project: string, queryName: string) => void;
  readonly onApplyLoadTarget: (
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ) => void;
}

export function renderInspectorPanel(ctx: RenderInspectorContext): void {
  const { inspectorBody, workbook: wb, query: q, model, editor, store } = ctx;
  if (!inspectorBody) return;
  if (!wb || !q || !model) {
    const empty = document.createElement("div");
    empty.className = "pq-empty-note";
    empty.textContent = uiT("ui.vbide.pq.inspector.emptySelect");
    inspectorBody.replaceChildren(empty);
    return;
  }

  if (ctx.inspectorTab === "steps") {
    const analysis = getModelMParse(model);
    const caretLine = editor?.getPosition()?.lineNumber ?? 1;
    const activePreviewStep = ctx.activePreviewStep;
    const canPreviewSteps = analysis.queryKind !== "function";
    const frag = document.createDocumentFragment();

    if (analysis.outline.length === 0) {
      const empty = document.createElement("div");
      empty.className = "pq-empty-note";
      empty.textContent = uiT("ui.vbide.pq.inspector.singleExpression");
      frag.appendChild(empty);
    } else {
      const topSteps = analysis.outline;
      const appendStep = (
        item: (typeof analysis.outline)[number],
        depth: number,
        prevTopStepName: string | null,
      ): void => {
        const rowWrap = document.createElement("div");
        rowWrap.className = "pq-step-item" + (activePreviewStep === item.name ? " previewing" : "");

        const btn = document.createElement("button");
        btn.type = "button";
        const isCurrent = caretLine >= item.line && caretLine <= item.endLine;
        btn.className =
          "pq-step-row" + (isCurrent ? " current" : "") + (item.isResultStep ? " result" : "");
        btn.style.paddingInlineStart = `${10 + depth * 14}px`;
        btn.dataset.stepLine = String(item.line);
        btn.dataset.stepEndLine = String(item.endLine);

        const glyph = memberGlyphElement(item.kind);
        const nameSpan = document.createElement("span");
        nameSpan.className = "pq-step-name";
        nameSpan.textContent = item.name;

        const detailSpan = document.createElement("span");
        detailSpan.className = "pq-step-detail";
        detailSpan.textContent = item.isResultStep
          ? item.operation
            ? uiT("ui.vbide.pq.inspector.stepResultOp", { operation: item.operation })
            : uiT("ui.vbide.pq.inspector.stepResultIn")
          : item.operation || item.detail || item.kind;

        btn.append(glyph, nameSpan, detailSpan);
        btn.addEventListener("click", () => {
          if (!editor) return;
          editor.revealLineInCenter(item.line);
          editor.setPosition({ lineNumber: item.line, column: 1 });
          editor.focus();
          ctx.onHighlightActiveStep();
        });
        rowWrap.appendChild(btn);

        // Top-level `let` steps (on non-function queries) can be previewed directly via Step Time Travel!
        if (canPreviewSteps && depth === 0 && item.kind !== "Parameter") {
          const isPreviewing = activePreviewStep === item.name;
          const eyeBtn = document.createElement("button");
          eyeBtn.type = "button";
          eyeBtn.className =
            "pq-step-preview-btn codicon codicon-eye" + (isPreviewing ? " active" : "");
          eyeBtn.title = isPreviewing
            ? uiT("ui.vbide.pq.inspector.returnFromStepTitle", { step: item.name })
            : uiT("ui.vbide.pq.inspector.previewStepTitle", { step: item.name });
          eyeBtn.setAttribute(
            "aria-label",
            uiT("ui.vbide.pq.inspector.previewStepAria", { step: item.name }),
          );
          eyeBtn.setAttribute("aria-pressed", String(isPreviewing));
          eyeBtn.addEventListener("click", (ev) => {
            ev.stopPropagation();
            if (isPreviewing) {
              ctx.onTriggerStepPreview(null, null);
            } else {
              ctx.onTriggerStepPreview(item.name, prevTopStepName);
            }
          });
          rowWrap.appendChild(eyeBtn);
        }

        frag.appendChild(rowWrap);

        for (const child of item.children) {
          appendStep(child, depth + 1, null);
        }
      };

      for (let idx = 0; idx < topSteps.length; idx++) {
        const prevName = idx > 0 ? topSteps[idx - 1]!.name : null;
        appendStep(topSteps[idx]!, 0, prevName);
      }
    }
    inspectorBody.replaceChildren(frag);
    return;
  }

  // Lineage & Load tab
  const queryRefs = wb.queries.map((item) => ({
    name: item.name,
    formula: store.getEffectiveFormula(wb.display, item.name),
  }));
  const lineageMap = computeWorkbookLineage(queryRefs);
  const lineage = lineageMap.get(q.name) ?? { upstream: [], downstream: [], circular: false };

  const frag = document.createDocumentFragment();

  if (lineage.circular) {
    const warn = document.createElement("div");
    warn.className = "pq-lineage-warn";
    warn.textContent = uiT("ui.vbide.pq.inspector.circularRef");
    frag.appendChild(warn);
  }

  const addSection = (title: string, items: readonly string[], emptyText: string): void => {
    const head = document.createElement("div");
    head.className = "pq-inspector-heading";
    head.textContent = `${title} (${items.length})`;
    frag.appendChild(head);

    if (items.length === 0) {
      const none = document.createElement("div");
      none.className = "pq-empty-note";
      none.textContent = emptyText;
      frag.appendChild(none);
      return;
    }

    for (const targetName of items) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pq-lineage-link";
      const targetItem = wb.queries.find(
        (item) => item.name.toLowerCase() === targetName.toLowerCase(),
      );
      const targetAnalysis = store.getAnalysis(wb.display, targetItem?.name ?? targetName);
      const ic = document.createElement("span");
      ic.className = `codicon ${pqQueryGlyphClass(targetItem?.isParameterQuery === true, targetAnalysis.queryKind)}`;
      const tx = document.createElement("span");
      tx.className = "pq-lineage-link-text";
      tx.textContent = targetName;
      btn.append(ic, tx);
      btn.addEventListener("click", () => {
        ctx.onSelectQuery(wb.display, targetName);
      });
      frag.appendChild(btn);
    }
  };

  addSection(
    uiT("ui.vbide.pq.inspector.upstreamHeading"),
    lineage.upstream,
    uiT("ui.vbide.pq.inspector.upstreamEmpty"),
  );
  addSection(
    uiT("ui.vbide.pq.inspector.downstreamHeading"),
    lineage.downstream,
    uiT("ui.vbide.pq.inspector.downstreamEmpty"),
  );

  // Load Destination controls (`action=load`)
  const loadHead = document.createElement("div");
  loadHead.className = "pq-inspector-heading";
  loadHead.textContent = uiT("ui.vbide.pq.inspector.loadDestination");
  frag.appendChild(loadHead);

  const loadForm = document.createElement("div");
  loadForm.className = "pq-load-form";

  const targetSelect = document.createElement("select");
  targetSelect.dataset.sf = sf("xl-select");
  targetSelect.className = "pq-load-select";
  targetSelect.setAttribute("aria-label", uiT("ui.vbide.pq.inspector.loadDestAria"));
  for (const [val, labelKey] of [
    ["connectionOnly", "ui.vbide.pq.inspector.loadConnectionOnly"],
    ["worksheet", "ui.vbide.pq.inspector.loadWorksheet"],
    ["dataModel", "ui.vbide.pq.inspector.loadDataModel"],
    ["worksheetAndModel", "ui.vbide.pq.inspector.loadWorksheetAndModel"],
  ] as const) {
    const opt = document.createElement("option");
    opt.value = val;
    opt.textContent = uiT(labelKey);
    targetSelect.appendChild(opt);
  }
  const initialTarget =
    q.connection.loadTarget === "worksheet" ||
    q.connection.loadTarget === "dataModel" ||
    q.connection.loadTarget === "worksheetAndModel"
      ? q.connection.loadTarget
      : "connectionOnly";
  targetSelect.value = initialTarget;

  const sheetRow = document.createElement("div");
  sheetRow.className = "pq-load-sheet-row";
  const sheetInput = document.createElement("input");
  sheetInput.type = "text";
  sheetInput.className = "modal-text-input pq-load-input";
  sheetInput.placeholder = uiT("ui.vbide.pq.inspector.sheetPlaceholder");
  sheetInput.setAttribute("aria-label", uiT("ui.vbide.pq.inspector.destSheetAria"));
  const cellInput = document.createElement("input");
  cellInput.type = "text";
  cellInput.className = "modal-text-input pq-load-cell";
  cellInput.placeholder = "A1";
  cellInput.value = "A1";
  cellInput.setAttribute("aria-label", uiT("ui.vbide.pq.inspector.destCellAria"));
  sheetRow.append(sheetInput, cellInput);

  const syncSheetRow = (): void => {
    const needsSheet =
      targetSelect.value === "worksheet" || targetSelect.value === "worksheetAndModel";
    sheetRow.hidden = !needsSheet;
  };
  syncSheetRow();
  targetSelect.addEventListener("change", syncSheetRow);

  const loadApplyBtn = document.createElement("button");
  loadApplyBtn.type = "button";
  loadApplyBtn.className = "modal-button pq-load-btn";
  loadApplyBtn.textContent = uiT("ui.vbide.pq.inspector.applyLoadTarget");
  loadApplyBtn.addEventListener("click", () => {
    const target = targetSelect.value as PowerQueryLoadPayload["target"];
    const sheet = sheetInput.value.trim();
    const cell = cellInput.value.trim();
    ctx.onApplyLoadTarget(wb.display, q.name, {
      target,
      ...(sheet ? { sheet } : {}),
      ...(cell ? { cell } : {}),
    });
  });

  loadForm.append(targetSelect, sheetRow, loadApplyBtn);
  frag.appendChild(loadForm);

  const connHead = document.createElement("div");
  connHead.className = "pq-inspector-heading";
  connHead.textContent = uiT("ui.vbide.pq.inspector.connectionDetails");
  frag.appendChild(connHead);

  const noneLabel = uiT("ui.vbide.pq.inspector.none");
  const rows: [string, string][] = [
    [uiT("ui.vbide.pq.inspector.propLoadTarget"), loadTargetLabel(q.connection)],
    [uiT("ui.vbide.pq.inspector.propConnection"), q.connection.name ?? noneLabel],
    [
      uiT("ui.vbide.pq.inspector.propWorksheetRanges"),
      q.connection.ranges.length > 0 ? q.connection.ranges.join(", ") : noneLabel,
    ],
    [
      uiT("ui.vbide.pq.inspector.propDataModel"),
      q.connection.inModel
        ? typeof q.connection.recordCount === "number"
          ? uiT("ui.vbide.pq.inspector.yesRows", {
              count: formatLocaleNumber(q.connection.recordCount),
            })
          : uiT("ui.vbide.pq.inspector.yes")
        : uiT("ui.vbide.pq.inspector.no"),
    ],
    [
      uiT("ui.vbide.pq.inspector.propLastRefreshed"),
      q.connection.refreshDate ?? uiT("ui.vbide.pq.inspector.neverUnknown"),
    ],
    [
      uiT("ui.vbide.pq.inspector.propRefreshAll"),
      q.connection.refreshWithRefreshAll
        ? uiT("ui.vbide.pq.inspector.included")
        : uiT("ui.vbide.pq.inspector.excluded"),
    ],
    [
      uiT("ui.vbide.pq.inspector.propBackgroundRefresh"),
      q.connection.backgroundQuery
        ? uiT("ui.vbide.pq.inspector.enabled")
        : uiT("ui.vbide.pq.inspector.synchronous"),
    ],
  ];

  const dl = document.createElement("div");
  dl.className = "pq-conn-grid";
  for (const [k, v] of rows) {
    const row = document.createElement("div");
    row.className = "pq-conn-row";
    const keyEl = document.createElement("span");
    keyEl.className = "pq-conn-key";
    keyEl.textContent = k;
    const valEl = document.createElement("span");
    valEl.className = "pq-conn-val";
    valEl.textContent = v;
    row.append(keyEl, valEl);
    dl.appendChild(row);
  }
  frag.appendChild(dl);
  inspectorBody.replaceChildren(frag);
}
