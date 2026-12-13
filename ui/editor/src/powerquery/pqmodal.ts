import * as monaco from "monaco-editor/editor/editor.api.js";
import { memberGlyphElement } from "../membericons.js";
import { openModal, type OpenModal } from "../modal.js";
import { currentSettings, editorFontPixels, onSettingsApplied } from "../settings.js";
import { effectiveTheme } from "../theme.js";
import { formatMDocument } from "./mFormat.js";
import {
  POWER_QUERY_LANGUAGE_ID,
  applyPowerQueryDiagnostics,
  getModelMAnalysis,
} from "./mLanguage.js";
import { computeWorkbookLineage, rewriteQueryReferences } from "./mLineage.js";
import { PqPreviewPane, computePreviewDelta, insertStepIntoMFormula, type PreviewRequestOptions } from "./pqpreview.js";
export { insertStepIntoMFormula };
import {
  loadTargetBadge,
  loadTargetLabel,
  type PowerQueryGroup,
  type PowerQueryItem,
  type PowerQueryMutationReply,
  type PowerQueryPreviewReply,
  type PowerQueryStore,
  type PowerQueryWorkbook,
} from "./pqStore.js";

export const PQ_MODAL_URI_SCHEME = "xlide-pq-modal";

export interface PowerQueryLoadPayload {
  readonly target: "connectionOnly" | "worksheet" | "dataModel" | "worksheetAndModel";
  readonly sheet?: string;
  readonly cell?: string;
}

export interface PowerQueryModalHost {
  readonly store: PowerQueryStore;
  readonly refreshList: () => Promise<void>;
  readonly createQuery: (project: string, name: string, formula: string, description: string) => Promise<PowerQueryMutationReply>;
  readonly updateQuery: (
    project: string,
    queryName: string,
    payload: {
      formula?: string;
      description?: string;
      newName?: string;
      relatedUpdates?: { name: string; formula: string }[];
    },
  ) => Promise<PowerQueryMutationReply>;
  readonly deleteQuery: (project: string, queryName: string, deleteConnection: boolean) => Promise<PowerQueryMutationReply>;
  readonly refreshQuery: (project: string, queryName: string) => Promise<PowerQueryMutationReply>;
  readonly refreshAll: (project: string) => Promise<PowerQueryMutationReply>;
  readonly loadQuery: (project: string, queryName: string, payload: PowerQueryLoadPayload) => Promise<PowerQueryMutationReply>;
  readonly previewQuery: (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ) => Promise<PowerQueryPreviewReply>;
  readonly openInCodeTab: (project: string, queryName: string, line?: number) => void;
  readonly syncOpenCodeModel: (project: string, queryName: string, formula: string) => void;
  readonly setCodeTabDirty?: (project: string, queryName: string, dirty: boolean) => void;
  readonly notifyModalState?: (open: boolean) => void;
}

export interface PowerQueryModalOpenOptions {
  readonly project?: string | undefined;
  readonly queryName?: string | undefined;
}

export interface PowerQueryModalController {
  readonly open: (opts?: PowerQueryModalOpenOptions) => void;
  readonly close: () => void;
  readonly selectQuery: (project: string, queryName: string) => void;
  readonly applyCurrent: () => Promise<void>;
  readonly isOpen: () => boolean;
  readonly state: () => { open: boolean; project: string | null; queryName: string | null };
  readonly resolveModalContext: (model: monaco.editor.ITextModel) => { project: string; queryName: string } | null;
}

const TEMPLATES: readonly { id: string; label: string; defaultName: string; formula: string; description: string }[] = [
  {
    id: "blank",
    label: "Blank Query",
    defaultName: "Query1",
    formula: "let\r\n    Source = \"\"\r\nin\r\n    Source",
    description: "",
  },
  {
    id: "table",
    label: "From Excel Table",
    defaultName: "TableQuery1",
    formula: "let\r\n    Source = Excel.CurrentWorkbook(){[Name=\"Table1\"]}[Content]\r\nin\r\n    Source",
    description: "Loads an Excel table from the current workbook.",
  },
  {
    id: "parameter",
    label: "Parameter",
    defaultName: "Param1",
    formula: "\"Value\" meta [IsParameterQuery=true, Type=\"Text\", IsParameterQueryRequired=true]",
    description: "Power Query parameter.",
  },
  {
    id: "function",
    label: "Custom Function",
    defaultName: "fnTransform",
    formula: "(input as text) as text =>\r\nlet\r\n    Cleaned = Text.Trim(input)\r\nin\r\n    Cleaned",
    description: "Reusable M function.",
  },
];

/**
 * Shows an accessible confirmation alertdialog before deleting a Power Query, listing any
 * downstream queries that reference it and letting the user choose whether to delete the
 * workbook connection and bound worksheet tables.
 */
export function confirmDeletePowerQuery(
  store: PowerQueryStore,
  project: string,
  queryName: string,
): Promise<{ confirmed: boolean; deleteConnection: boolean }> {
  return new Promise((resolve) => {
    const wb = store.findWorkbook(project);
    const found = store.findQuery(project, queryName);
    const isDirty = store.isDirty(project, queryName);
    let downstream: readonly string[] = [];
    if (wb) {
      const refs = wb.queries.map((q) => ({
        name: q.name,
        formula: store.getEffectiveFormula(wb.display, q.name),
      }));
      downstream = computeWorkbookLineage(refs).get(found?.query.name ?? queryName)?.downstream ?? [];
    }

    let settled = false;
    const finish = (confirmed: boolean, deleteConnection: boolean): void => {
      if (settled) return;
      settled = true;
      resolve({ confirmed, deleteConnection });
    };

    const dlg = openModal({
      backdropId: "pq-delete-backdrop",
      cardId: "pq-delete-card",
      label: `Delete Power Query ${queryName}`,
      role: "alertdialog",
      closed: () => finish(false, false),
    });

    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = `Delete Power Query "${queryName}"?`;

    const desc = document.createElement("p");
    desc.className = "pq-confirm-desc";
    desc.textContent =
      "This removes the query from the Excel workbook immediately and cannot be undone with Ctrl+Z.";

    dlg.card.append(title, desc);

    if (isDirty) {
      const dirtyWarn = document.createElement("p");
      dirtyWarn.className = "pq-confirm-warn";
      dirtyWarn.textContent = "This query has unsaved edits that will be lost.";
      dlg.card.appendChild(dirtyWarn);
    }

    if (downstream.length > 0) {
      const depWarn = document.createElement("p");
      depWarn.className = "pq-confirm-warn";
      const listPreview = downstream.slice(0, 6).join(", ") + (downstream.length > 6 ? `, +${downstream.length - 6} more` : "");
      depWarn.textContent = `Referenced by ${downstream.length} downstream quer${downstream.length === 1 ? "y" : "ies"}: ${listPreview}. Deleting it will break those queries.`;
      dlg.card.appendChild(depWarn);
    }

    const connLabel = document.createElement("label");
    connLabel.className = "pq-confirm-check";
    const connCheck = document.createElement("input");
    connCheck.type = "checkbox";
    connCheck.checked = true;
    const connText = document.createElement("span");
    connText.textContent = "Also remove workbook connection and bound worksheet tables";
    connLabel.append(connCheck, connText);
    dlg.card.appendChild(connLabel);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "modal-button";
    cancelBtn.textContent = "Cancel";
    cancelBtn.addEventListener("click", () => {
      finish(false, false);
      dlg.forceDismiss();
    });

    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "modal-button danger";
    delBtn.textContent = "Delete Query";
    delBtn.addEventListener("click", () => {
      const deleteConnection = connCheck.checked;
      finish(true, deleteConnection);
      dlg.forceDismiss();
    });

    buttons.append(cancelBtn, delBtn);
    dlg.card.appendChild(buttons);
    cancelBtn.focus();
  });
}

/**
 * Inserts a new step at the end of a top-level `let ... in <prevStep>` M formula, replacing
 * `__PREV__` in `expressionTemplate` with the previous step's identifier and updating `in`.
 */
function hasOpenMonacoPopup(container: HTMLElement | null, editor: monaco.editor.IStandaloneCodeEditor | null): boolean {
  if (editor) {
    const sel = editor.getSelection();
    if (sel && !sel.isEmpty()) return true;
  }
  if (!container) return false;
  // Monaco widgets can mount inside container OR in document.body (fixedOverflowWidgets: true)
  const selectors = [
    ".suggest-widget.visible",
    ".parameter-hints-widget.visible",
    ".monaco-hover.visible",
    ".find-widget.visible",
    ".rename-box.visible",
    ".context-view .monaco-menu-container",
  ];
  for (const sel of selectors) {
    const el = container.querySelector(sel) ?? document.querySelector(`.monaco-editor ${sel}`);
    if (el && (el as HTMLElement).offsetParent !== null) {
      return true;
    }
  }
  return false;
}

export function createPowerQueryModal(host: PowerQueryModalHost): PowerQueryModalController {
  let modal: OpenModal | null = null;
  let editor: monaco.editor.IStandaloneCodeEditor | null = null;
  let model: monaco.editor.ITextModel | null = null;
  let previewPane: PqPreviewPane | null = null;
  let unsubStore: (() => void) | null = null;
  let unsubSettings: (() => void) | null = null;
  let editTimer: ReturnType<typeof setTimeout> | undefined;

  let selectedProject = "";
  let selectedQuery = "";
  let pendingOpenTarget: PowerQueryModalOpenOptions | null = null;
  let filterText = "";
  let groupedView = true;
  let inspectorTab: "steps" | "lineage" = "steps";
  let inspectorMobileOpen = false;
  let suppressEditorSync = false;
  let collapsedGroups = new Set<string>();
  let busy = false;
  let diagCursorIndex = 0;

  // DOM refs inside active modal
  let wbSelect: HTMLSelectElement | null = null;
  let fastCombineBadge: HTMLElement | null = null;
  let treeContainer: HTMLElement | null = null;
  let queryCountEl: HTMLElement | null = null;
  let nameInput: HTMLInputElement | null = null;
  let renameRefsWrap: HTMLElement | null = null;
  let renameRefsCheck: HTMLInputElement | null = null;
  let descInput: HTMLInputElement | null = null;
  let metaLoadEl: HTMLElement | null = null;
  let metaGroupEl: HTMLElement | null = null;
  let metaRefreshedEl: HTMLElement | null = null;
  let applyBtn: HTMLButtonElement | null = null;
  let discardBtn: HTMLButtonElement | null = null;
  let formatBtn: HTMLButtonElement | null = null;
  let openTabBtn: HTMLButtonElement | null = null;
  let refreshBtn: HTMLButtonElement | null = null;
  let dupBtn: HTMLButtonElement | null = null;
  let copyMBtn: HTMLButtonElement | null = null;
  let delBtn: HTMLButtonElement | null = null;
  let newBtn: HTMLButtonElement | null = null;
  let refreshAllBtn: HTMLButtonElement | null = null;
  let syncBtn: HTMLButtonElement | null = null;
  let diagFooter: HTMLElement | null = null;
  let inspectorEl: HTMLElement | null = null;
  let inspectorBody: HTMLElement | null = null;
  let statusEl: HTMLElement | null = null;
  let editorHost: HTMLElement | null = null;
  let emptyEditorEl: HTMLElement | null = null;
  let lastLoadedHostFormula = "";

  const clearDomRefs = (): void => {
    wbSelect = null;
    fastCombineBadge = null;
    treeContainer = null;
    queryCountEl = null;
    nameInput = null;
    renameRefsWrap = null;
    renameRefsCheck = null;
    descInput = null;
    metaLoadEl = null;
    metaGroupEl = null;
    metaRefreshedEl = null;
    applyBtn = null;
    discardBtn = null;
    formatBtn = null;
    openTabBtn = null;
    refreshBtn = null;
    dupBtn = null;
    copyMBtn = null;
    delBtn = null;
    newBtn = null;
    refreshAllBtn = null;
    syncBtn = null;
    diagFooter = null;
    inspectorEl = null;
    inspectorBody = null;
    statusEl = null;
    editorHost = null;
    emptyEditorEl = null;
  };

  const setStatus = (text: string, isError = false): void => {
    if (!statusEl) return;
    statusEl.textContent = text;
    statusEl.classList.toggle("error", isError);
  };

  const runBusy = async <T>(fn: () => Promise<T>): Promise<T | undefined> => {
    if (busy) return undefined;
    busy = true;
    syncActionDisabled();
    try {
      return await fn();
    } finally {
      busy = false;
      syncActionDisabled();
    }
  };

  const currentWorkbook = (): PowerQueryWorkbook | undefined => {
    const snap = host.store.getSnapshot();
    if (selectedProject) {
      const exact = host.store.findWorkbook(selectedProject);
      if (exact) return exact;
    }
    return snap.workbooks[0];
  };

  const currentQueryItem = (): PowerQueryItem | undefined => {
    const wb = currentWorkbook();
    if (!wb || !selectedQuery) return undefined;
    const lower = selectedQuery.toLowerCase();
    return wb.queries.find((q) => q.name.toLowerCase() === lower);
  };

  const uniqueNameInWorkbook = (wb: PowerQueryWorkbook, base: string): string => {
    const existing = new Set(wb.queries.map((q) => q.name.toLowerCase()));
    if (!existing.has(base.toLowerCase())) return base;
    const stripped = base.replace(/\d+$/, "");
    let n = 1;
    while (existing.has(`${stripped}${n}`.toLowerCase())) n++;
    return `${stripped}${n}`;
  };

  const updateRenameVisibility = (): void => {
    if (!nameInput || !renameRefsWrap) return;
    const changed = Boolean(selectedQuery) && nameInput.value.trim() !== "" && nameInput.value.trim() !== selectedQuery;
    renameRefsWrap.hidden = !changed;
  };

  const syncActionDisabled = (): void => {
    const hasWb = Boolean(currentWorkbook());
    const hasQuery = Boolean(currentQueryItem());
    const dirty = selectedProject && selectedQuery ? host.store.isDirty(selectedProject, selectedQuery) : false;

    if (applyBtn) {
      applyBtn.disabled = busy || !hasQuery || !dirty;
      applyBtn.textContent = dirty ? "Apply *" : "Apply";
    }
    if (discardBtn) discardBtn.disabled = busy || !hasQuery || !dirty;
    if (formatBtn) formatBtn.disabled = busy || !hasQuery;
    if (refreshBtn) refreshBtn.disabled = busy || !hasQuery;
    if (openTabBtn) openTabBtn.disabled = busy || !hasQuery;
    if (dupBtn) dupBtn.disabled = busy || !hasQuery;
    if (copyMBtn) copyMBtn.disabled = busy || !hasQuery;
    if (delBtn) delBtn.disabled = busy || !hasQuery;
    if (newBtn) newBtn.disabled = busy || !hasWb;
    if (refreshAllBtn) refreshAllBtn.disabled = busy || !hasWb;
    if (syncBtn) syncBtn.disabled = busy;
  };

  const renderDiagnosticsBar = (): void => {
    if (!diagFooter || !model || !currentQueryItem()) {
      if (diagFooter) diagFooter.replaceChildren();
      return;
    }
    const diags = applyPowerQueryDiagnostics(model);
    if (selectedProject && selectedQuery) {
      host.store.setDiagnostics(selectedProject, selectedQuery, diags);
    }
    const errors = diags.filter((d) => d.severity === "error");
    const warnings = diags.filter((d) => d.severity === "warning");
    const ordered = [...errors, ...warnings, ...diags.filter((d) => d.severity === "info")];

    if (diagCursorIndex >= ordered.length) diagCursorIndex = 0;

    const frag = document.createDocumentFragment();
    const summary = document.createElement("button");
    summary.type = "button";
    summary.className = "pq-diag-summary" + (errors.length > 0 ? " has-error" : warnings.length > 0 ? " has-warning" : "");
    summary.textContent =
      errors.length === 0 && warnings.length === 0
        ? "No Power Query M syntax or semantic issues"
        : `${errors.length} error${errors.length === 1 ? "" : "s"}, ${warnings.length} warning${warnings.length === 1 ? "" : "s"}`;
    summary.title = ordered.length > 0 ? "Click to cycle through diagnostics" : "";
    summary.addEventListener("click", () => {
      if (ordered.length === 0 || !editor) return;
      const target = ordered[diagCursorIndex % ordered.length]!;
      diagCursorIndex = (diagCursorIndex + 1) % ordered.length;
      editor.revealLineInCenter(target.startLine);
      editor.setPosition({ lineNumber: target.startLine, column: target.startColumn });
      editor.focus();
      renderDiagnosticsBar();
    });
    frag.appendChild(summary);

    const activeDiag = ordered[diagCursorIndex] ?? ordered[0];
    if (activeDiag) {
      const preview = document.createElement("span");
      preview.className = "pq-diag-first";
      const idxNote = ordered.length > 1 ? `[${diagCursorIndex + 1}/${ordered.length}] ` : "";
      preview.textContent = `${idxNote}Ln ${activeDiag.startLine}: ${activeDiag.message}`;
      frag.appendChild(preview);
    }
    diagFooter.replaceChildren(frag);
  };

  const highlightActiveStepRow = (): void => {
    if (!inspectorBody || inspectorTab !== "steps" || !editor) return;
    const caretLine = editor.getPosition()?.lineNumber ?? 1;
    const rows = inspectorBody.querySelectorAll<HTMLElement>(".pq-step-row[data-step-line]");
    for (const row of rows) {
      const start = Number(row.dataset.stepLine);
      const end = Number(row.dataset.stepEndLine);
      row.classList.toggle("current", caretLine >= start && caretLine <= end);
    }
  };

  const triggerStepPreview = async (stepName: string | null, prevStepName: string | null): Promise<void> => {
    if (!previewPane || !selectedProject || !selectedQuery) return;
    const reply = await previewPane.triggerPreview("live", stepName);
    if (reply && prevStepName) {
      const prevCached = host.store.getPreview(selectedProject, selectedQuery, prevStepName)?.reply;
      previewPane.setDelta(computePreviewDelta(prevCached, reply));
    } else {
      previewPane.setDelta(null);
    }
    if (inspectorTab === "steps") {
      renderInspector();
    }
  };

  const renderInspector = (): void => {
    if (!inspectorBody) return;
    const wb = currentWorkbook();
    const q = currentQueryItem();
    if (!wb || !q || !model) {
      const empty = document.createElement("div");
      empty.className = "pq-empty-note";
      empty.textContent = "Select a query to inspect its applied steps, dependencies, and load target.";
      inspectorBody.replaceChildren(empty);
      return;
    }

    if (inspectorTab === "steps") {
      const { analysis } = getModelMAnalysis(model);
      const caretLine = editor?.getPosition()?.lineNumber ?? 1;
      const activePreviewStep = previewPane?.getActiveStep() ?? null;
      const frag = document.createDocumentFragment();

      if (analysis.outline.length === 0) {
        const empty = document.createElement("div");
        empty.className = "pq-empty-note";
        empty.textContent = "Single expression (no let ... in steps).";
        frag.appendChild(empty);
      } else {
        const topSteps = analysis.outline;
        const appendStep = (
          item: (typeof analysis.outline)[number],
          depth: number,
          prevTopStepName: string | null,
        ): void => {
          const rowWrap = document.createElement("div");
          rowWrap.className =
            "pq-step-item" +
            (activePreviewStep === item.name ? " previewing" : "");

          const btn = document.createElement("button");
          btn.type = "button";
          const isCurrent = caretLine >= item.line && caretLine <= item.endLine;
          btn.className = "pq-step-row" + (isCurrent ? " current" : "") + (item.isResultStep ? " result" : "");
          btn.style.paddingLeft = `${10 + depth * 14}px`;
          btn.dataset.stepLine = String(item.line);
          btn.dataset.stepEndLine = String(item.endLine);

          const glyph = memberGlyphElement(item.kind);
          const nameSpan = document.createElement("span");
          nameSpan.className = "pq-step-name";
          nameSpan.textContent = item.name;

          const detailSpan = document.createElement("span");
          detailSpan.className = "pq-step-detail";
          detailSpan.textContent = item.isResultStep
            ? (item.operation ? `${item.operation} · in` : "in")
            : (item.operation || item.detail || item.kind);

          btn.append(glyph, nameSpan, detailSpan);
          btn.addEventListener("click", () => {
            if (!editor) return;
            editor.revealLineInCenter(item.line);
            editor.setPosition({ lineNumber: item.line, column: 1 });
            editor.focus();
            highlightActiveStepRow();
          });
          rowWrap.appendChild(btn);

          // Top-level `let` steps can be previewed directly via Step Time Travel!
          if (depth === 0 && item.kind !== "Parameter") {
            const eyeBtn = document.createElement("button");
            eyeBtn.type = "button";
            eyeBtn.className =
              "pq-step-preview-btn codicon codicon-eye" +
              (activePreviewStep === item.name ? " active" : "");
            eyeBtn.title = `Preview real data at step '${item.name}'`;
            eyeBtn.setAttribute("aria-label", `Preview step ${item.name}`);
            eyeBtn.addEventListener("click", (ev) => {
              ev.stopPropagation();
              void triggerStepPreview(item.name, prevTopStepName);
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
      formula: host.store.getEffectiveFormula(wb.display, item.name),
    }));
    const lineageMap = computeWorkbookLineage(queryRefs);
    const lineage = lineageMap.get(q.name) ?? { upstream: [], downstream: [], circular: false };

    const frag = document.createDocumentFragment();

    if (lineage.circular) {
      const warn = document.createElement("div");
      warn.className = "pq-lineage-warn";
      warn.textContent = "Circular query reference detected in this dependency chain.";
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
        const ic = document.createElement("span");
        ic.className = "codicon codicon-table";
        const tx = document.createElement("span");
        tx.className = "pq-lineage-link-text";
        tx.textContent = targetName;
        btn.append(ic, tx);
        btn.addEventListener("click", () => {
          selectQueryInternal(wb.display, targetName);
        });
        frag.appendChild(btn);
      }
    };

    addSection("Upstream Dependencies", lineage.upstream, "No references to other queries in this workbook.");
    addSection("Referenced By (Downstream)", lineage.downstream, "No other queries in this workbook reference this query.");

    // Load Destination controls (`action=load`)
    const loadHead = document.createElement("div");
    loadHead.className = "pq-inspector-heading";
    loadHead.textContent = "Load Destination";
    frag.appendChild(loadHead);

    const loadForm = document.createElement("div");
    loadForm.className = "pq-load-form";

    const targetSelect = document.createElement("select");
    targetSelect.className = "pq-load-select";
    targetSelect.setAttribute("aria-label", "Load destination");
    for (const [val, label] of [
      ["connectionOnly", "Connection only"],
      ["worksheet", "Worksheet table"],
      ["dataModel", "Data Model"],
      ["worksheetAndModel", "Worksheet + Data Model"],
    ] as const) {
      const opt = document.createElement("option");
      opt.value = val;
      opt.textContent = label;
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
    sheetInput.placeholder = "Sheet (optional)";
    sheetInput.setAttribute("aria-label", "Destination worksheet name");
    const cellInput = document.createElement("input");
    cellInput.type = "text";
    cellInput.className = "modal-text-input pq-load-cell";
    cellInput.placeholder = "A1";
    cellInput.value = "A1";
    cellInput.setAttribute("aria-label", "Destination cell address");
    sheetRow.append(sheetInput, cellInput);

    const syncSheetRow = (): void => {
      const needsSheet = targetSelect.value === "worksheet" || targetSelect.value === "worksheetAndModel";
      sheetRow.hidden = !needsSheet;
    };
    syncSheetRow();
    targetSelect.addEventListener("change", syncSheetRow);

    const loadApplyBtn = document.createElement("button");
    loadApplyBtn.type = "button";
    loadApplyBtn.className = "modal-button pq-load-btn";
    loadApplyBtn.textContent = "Apply Load Target";
    loadApplyBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const target = targetSelect.value as PowerQueryLoadPayload["target"];
        setStatus(`Loading '${q.name}' to ${target}...`);
        const reply = await host.loadQuery(wb.display, q.name, {
          target,
          ...(sheetInput.value.trim() ? { sheet: sheetInput.value.trim() } : {}),
          ...(cellInput.value.trim() ? { cell: cellInput.value.trim() } : {}),
        });
        setStatus(
          reply.ok ? (reply.detail ?? `Updated load target for '${q.name}'.`) : (reply.refusal ?? "Load failed."),
          !reply.ok,
        );
        if (reply.ok) {
          loadSelectedIntoEditor();
        }
      });
    });

    loadForm.append(targetSelect, sheetRow, loadApplyBtn);
    frag.appendChild(loadForm);

    const connHead = document.createElement("div");
    connHead.className = "pq-inspector-heading";
    connHead.textContent = "Connection Details";
    frag.appendChild(connHead);

    const rows: [string, string][] = [
      ["Load target", loadTargetLabel(q.connection)],
      ["Connection", q.connection.name ?? "(none)"],
      ["Worksheet ranges", q.connection.ranges.length > 0 ? q.connection.ranges.join(", ") : "(none)"],
      ["Data Model", q.connection.inModel ? (typeof q.connection.recordCount === "number" ? `Yes (${q.connection.recordCount.toLocaleString()} rows)` : "Yes") : "No"],
      ["Last refreshed", q.connection.refreshDate ?? "(never / unknown)"],
      ["Refresh All", q.connection.refreshWithRefreshAll ? "Included" : "Excluded"],
      ["Background refresh", q.connection.backgroundQuery ? "Enabled" : "Synchronous"],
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
  };

  const renderTree = (): void => {
    if (!treeContainer) return;
    const wb = currentWorkbook();
    const frag = document.createDocumentFragment();

    if (!wb) {
      if (queryCountEl) queryCountEl.textContent = "0";
      const empty = document.createElement("div");
      empty.className = "pq-empty-note";
      empty.textContent = host.store.getSnapshot().refusal ?? "No open Excel workbook found.";
      frag.appendChild(empty);
      treeContainer.replaceChildren(frag);
      return;
    }

    if (queryCountEl) queryCountEl.textContent = String(wb.queries.length);
    if (fastCombineBadge) {
      fastCombineBadge.hidden = !wb.fastCombine;
    }

    const needle = filterText.trim().toLowerCase();
    const filtered = needle
      ? wb.queries.filter((q) =>
          q.name.toLowerCase().includes(needle)
          || q.description.toLowerCase().includes(needle)
          || host.store.getEffectiveFormula(wb.display, q.name).toLowerCase().includes(needle))
      : wb.queries;

    if (filtered.length === 0) {
      const empty = document.createElement("div");
      empty.className = "pq-empty-note";
      empty.textContent = needle ? `No queries matching "${filterText}".` : "No Power Queries in this workbook. Click Create to add one.";
      frag.appendChild(empty);
      treeContainer.replaceChildren(frag);
      return;
    }

    const appendQueryRow = (q: PowerQueryItem, depth: number): void => {
      const analysis = host.store.getAnalysis(wb.display, q.name);
      const isSelected = q.name.toLowerCase() === selectedQuery.toLowerCase();
      const isDirty = host.store.isDirty(wb.display, q.name);
      const diags = host.store.getDiagnostics(wb.display, q.name);
      const errCount = diags.filter((d) => d.severity === "error").length;

      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pq-tree-row" + (isSelected ? " active" : "") + (isDirty ? " dirty" : "");
      btn.style.paddingLeft = `${10 + depth * 14}px`;

      const icon = document.createElement("span");
      const kindIcon =
        q.isParameterQuery || analysis.queryKind === "parameter"
          ? "codicon-symbol-parameter member-tone-param"
          : analysis.queryKind === "function"
            ? "codicon-symbol-method member-tone-method"
            : analysis.queryKind === "value"
              ? "codicon-symbol-constant member-tone-constant"
              : "codicon-table member-tone-struct";
      icon.className = `codicon ${kindIcon} pq-tree-icon`;

      const label = document.createElement("span");
      label.className = "pq-tree-name";
      label.textContent = isDirty ? `${q.name} *` : q.name;

      const badge = document.createElement("span");
      badge.className = "pq-tree-badge";
      badge.textContent = loadTargetBadge(q.connection);

      btn.append(icon, label);
      if (errCount > 0) {
        const err = document.createElement("span");
        err.className = "pq-tree-err";
        err.textContent = String(errCount);
        err.title = `${errCount} error${errCount === 1 ? "" : "s"}`;
        btn.appendChild(err);
      }
      btn.appendChild(badge);
      btn.addEventListener("click", () => selectQueryInternal(wb.display, q.name));
      frag.appendChild(btn);
    };

    if (!groupedView || needle || wb.groups.length === 0) {
      for (const q of filtered) {
        appendQueryRow(q, 0);
      }
      treeContainer.replaceChildren(frag);
      return;
    }

    const groupById = new Map<string, PowerQueryGroup>();
    const childrenByParent = new Map<string, PowerQueryGroup[]>();
    for (const g of wb.groups) groupById.set(g.id, g);
    for (const g of wb.groups) {
      const pk = g.parentId && groupById.has(g.parentId) ? g.parentId : "";
      let list = childrenByParent.get(pk);
      if (!list) {
        list = [];
        childrenByParent.set(pk, list);
      }
      list.push(g);
    }

    const queriesByGroup = new Map<string, PowerQueryItem[]>();
    for (const q of filtered) {
      const gid = q.groupId && groupById.has(q.groupId) ? q.groupId : "";
      let list = queriesByGroup.get(gid);
      if (!list) {
        list = [];
        queriesByGroup.set(gid, list);
      }
      list.push(q);
    }

    const walk = (parentId: string, depth: number, visited: Set<string>): void => {
      for (const g of childrenByParent.get(parentId) ?? []) {
        if (visited.has(g.id)) continue;
        visited.add(g.id);
        const isOpen = !collapsedGroups.has(g.id);
        const gBtn = document.createElement("button");
        gBtn.type = "button";
        gBtn.className = "pq-tree-group";
        gBtn.style.paddingLeft = `${8 + depth * 14}px`;
        const chev = document.createElement("span");
        chev.className = `codicon codicon-chevron-${isOpen ? "down" : "right"}`;
        const folder = document.createElement("span");
        folder.className = `codicon codicon-folder${isOpen ? "-opened" : ""}`;
        const gName = document.createElement("span");
        gName.className = "pq-tree-name";
        gName.textContent = g.name;
        gBtn.append(chev, folder, gName);
        gBtn.addEventListener("click", () => {
          if (collapsedGroups.has(g.id)) collapsedGroups.delete(g.id);
          else collapsedGroups.add(g.id);
          renderTree();
        });
        frag.appendChild(gBtn);
        if (isOpen) {
          walk(g.id, depth + 1, visited);
          for (const q of queriesByGroup.get(g.id) ?? []) {
            appendQueryRow(q, depth + 1);
          }
        }
      }
    };

    walk("", 0, new Set());
    for (const q of queriesByGroup.get("") ?? []) {
      appendQueryRow(q, 0);
    }

    treeContainer.replaceChildren(frag);
  };

  const loadSelectedIntoEditor = (autoLoadedPreview = true): void => {
    const wb = currentWorkbook();
    const q = currentQueryItem();

    const hasQuery = Boolean(wb && q);
    if (editorHost) editorHost.hidden = !hasQuery;
    if (emptyEditorEl) emptyEditorEl.hidden = hasQuery;

    if (!wb || !q) {
      if (model) {
        editor?.setModel(null);
        model.dispose();
        model = null;
      }
      lastLoadedHostFormula = "";
      if (nameInput) {
        nameInput.value = "";
        nameInput.disabled = true;
      }
      if (descInput) {
        descInput.value = "";
        descInput.disabled = true;
      }
      if (metaLoadEl) metaLoadEl.textContent = "";
      if (metaGroupEl) metaGroupEl.textContent = "";
      if (metaRefreshedEl) metaRefreshedEl.textContent = "";
      previewPane?.setTargetQuery("", null, null);
      updateRenameVisibility();
      syncActionDisabled();
      renderDiagnosticsBar();
      renderInspector();
      return;
    }

    const draft = host.store.getDraft(wb.display, q.name);
    const effectiveFormula = draft?.formula ?? q.formula;
    const effectiveDesc = draft?.description ?? q.description;
    const effectiveName = draft?.name ?? q.name;
    lastLoadedHostFormula = q.formula;

    if (nameInput) {
      nameInput.disabled = false;
      if (document.activeElement !== nameInput) {
        nameInput.value = effectiveName;
      }
    }
    if (descInput) {
      descInput.disabled = false;
      if (document.activeElement !== descInput) {
        descInput.value = effectiveDesc;
      }
    }
    const groupName = q.groupId ? wb.groups.find((g) => g.id === q.groupId)?.name : undefined;
    if (metaGroupEl) {
      metaGroupEl.textContent = groupName ? `Group: ${groupName}` : "Ungrouped";
    }
    if (metaLoadEl) {
      metaLoadEl.textContent = loadTargetLabel(q.connection);
    }
    if (metaRefreshedEl) {
      metaRefreshedEl.textContent = q.connection.refreshDate ? `Refreshed ${q.connection.refreshDate}` : "";
    }

    if (editor) {
      const targetUri = monaco.Uri.parse(
        `${PQ_MODAL_URI_SCHEME}://doc/${encodeURIComponent(wb.display.toLowerCase())}/${encodeURIComponent(q.name)}`,
      );
      suppressEditorSync = true;
      try {
        if (model && model.uri.toString() !== targetUri.toString()) {
          editor.setModel(null);
          model.dispose();
          model = null;
        }
        if (!model) {
          model = monaco.editor.createModel(effectiveFormula, POWER_QUERY_LANGUAGE_ID, targetUri);
          editor.setModel(model);
        } else if (model.getValue() !== effectiveFormula) {
          model.pushEditOperations(
            [],
            [{ range: model.getFullModelRange(), text: effectiveFormula }],
            () => null,
          );
        }
      } finally {
        suppressEditorSync = false;
      }
      editor.layout();
    }

    const cachedPreview = host.store.getPreview(wb.display, q.name, null)?.reply ?? null;
    previewPane?.setTargetQuery(q.name, cachedPreview, null);

    // Tier 1 instant preview: automatically read worksheet/Data Model data (zero Mashup eval, <10ms!)
    // so the user sees live data immediately AND schema-aware M completions activate right away!
    const hasLoadedSource =
      q.connection.loadTarget === "worksheet" ||
      q.connection.loadTarget === "dataModel" ||
      q.connection.loadTarget === "worksheetAndModel";
    if (autoLoadedPreview && !cachedPreview && hasLoadedSource && !host.store.isDirty(wb.display, q.name)) {
      void previewPane?.triggerPreview("loaded", null);
    }

    diagCursorIndex = 0;
    updateRenameVisibility();
    syncActionDisabled();
    renderDiagnosticsBar();
    renderInspector();
  };

  const selectQueryInternal = (project: string, queryName: string): void => {
    const canonProj = host.store.canonicalProject(project);
    selectedProject = canonProj;
    selectedQuery = queryName;
    if (wbSelect) wbSelect.value = canonProj;
    renderTree();
    loadSelectedIntoEditor(true);
  };

  const applyCurrentDraft = async (): Promise<void> => {
    await runBusy(async () => {
      const wb = currentWorkbook();
      const q = currentQueryItem();
      if (!wb || !q || !model) return;

      const newFormula = model.getValue();
      const newDesc = descInput?.value ?? q.description;
      const requestedName = (nameInput?.value ?? q.name).trim();
      if (!requestedName) {
        setStatus("Query name cannot be empty.", true);
        return;
      }

      const isRename = requestedName !== q.name;
      let relatedUpdates: { name: string; formula: string }[] | undefined;
      if (isRename && renameRefsCheck?.checked) {
        relatedUpdates = [];
        for (const other of wb.queries) {
          if (other.name === q.name) continue;
          const otherFormula = host.store.getEffectiveFormula(wb.display, other.name);
          const rewritten = rewriteQueryReferences(otherFormula, q.name, requestedName);
          if (rewritten.count > 0) {
            relatedUpdates.push({ name: other.name, formula: rewritten.formula });
          }
        }
      }

      const selfRewritten = isRename ? rewriteQueryReferences(newFormula, q.name, requestedName) : null;
      const formulaToSave = selfRewritten && selfRewritten.count > 0 ? selfRewritten.formula : newFormula;

      setStatus(`Applying '${requestedName}' to ${wb.display}...`);
      const reply = await host.updateQuery(wb.display, q.name, {
        formula: formulaToSave,
        description: newDesc,
        ...(isRename ? { newName: requestedName } : {}),
        ...(relatedUpdates && relatedUpdates.length > 0 ? { relatedUpdates } : {}),
      });

      if (!reply.ok) {
        setStatus(reply.refusal ?? "Could not update Power Query.", true);
        return;
      }

      host.store.clearDraft(wb.display, q.name);
      host.setCodeTabDirty?.(wb.display, q.name, false);

      // Clear/sync downstream drafts and open Code View tabs that were updated on rename!
      if (relatedUpdates) {
        for (const dep of relatedUpdates) {
          host.store.clearDraft(wb.display, dep.name);
          host.syncOpenCodeModel(wb.display, dep.name, dep.formula);
          host.setCodeTabDirty?.(wb.display, dep.name, false);
        }
      }

      if (isRename) {
        selectedQuery = requestedName;
      }
      host.syncOpenCodeModel(wb.display, selectedQuery, formulaToSave);
      host.setCodeTabDirty?.(wb.display, selectedQuery, false);

      const refNote = reply.updatedReferences && reply.updatedReferences > 0
        ? ` (updated ${reply.updatedReferences} dependent quer${reply.updatedReferences === 1 ? "y" : "ies"})`
        : "";
      setStatus(`${reply.detail ?? `Applied '${selectedQuery}'.`}${refNote}`);
      renderTree();
      loadSelectedIntoEditor(false);
    });
  };

  const syncWorkbooksDropdown = (): void => {
    if (!wbSelect) return;
    const snap = host.store.getSnapshot();
    const frag = document.createDocumentFragment();
    for (const wb of snap.workbooks) {
      const opt = document.createElement("option");
      opt.value = wb.display;
      opt.textContent = `${wb.display} (${wb.queries.length})`;
      frag.appendChild(opt);
    }
    wbSelect.replaceChildren(frag);
    const activeWb = currentWorkbook();
    if (activeWb) {
      selectedProject = activeWb.display;
      wbSelect.value = activeWb.display;
    }
  };

  const confirmCloseWithDirtyDrafts = (): boolean => {
    const dirtyList = host.store.listDirtyDrafts();
    if (dirtyList.length === 0) return true;

    const dlg = openModal({
      backdropId: "pq-unsaved-backdrop",
      cardId: "pq-unsaved-card",
      label: "Unsaved Power Query changes",
      role: "alertdialog",
    });

    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = "Unsaved Power Query edits";

    const desc = document.createElement("p");
    desc.className = "pq-confirm-desc";
    const names = dirtyList.slice(0, 4).map((d) => d.queryName).join(", ");
    desc.textContent = `${dirtyList.length} quer${dirtyList.length === 1 ? "y has" : "ies have"} unapplied changes (${names}${dirtyList.length > 4 ? ", ..." : ""}). Close and keep drafts in memory, discard them, or keep editing?`;

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const keepEditingBtn = document.createElement("button");
    keepEditingBtn.type = "button";
    keepEditingBtn.className = "modal-button";
    keepEditingBtn.textContent = "Keep Editing";
    keepEditingBtn.addEventListener("click", () => dlg.forceDismiss());

    const discardCloseBtn = document.createElement("button");
    discardCloseBtn.type = "button";
    discardCloseBtn.className = "modal-button danger";
    discardCloseBtn.textContent = "Discard & Close";
    discardCloseBtn.addEventListener("click", () => {
      for (const item of dirtyList) {
        host.store.clearDraft(item.project, item.queryName);
        const saved = host.store.findQuery(item.project, item.queryName)?.query;
        if (saved) host.syncOpenCodeModel(item.project, item.queryName, saved.formula);
        host.setCodeTabDirty?.(item.project, item.queryName, false);
      }
      dlg.forceDismiss();
      modal?.forceDismiss();
    });

    const keepDraftsCloseBtn = document.createElement("button");
    keepDraftsCloseBtn.type = "button";
    keepDraftsCloseBtn.className = "modal-button primary";
    keepDraftsCloseBtn.textContent = "Keep Drafts & Close";
    keepDraftsCloseBtn.addEventListener("click", () => {
      dlg.forceDismiss();
      modal?.forceDismiss();
    });

    buttons.append(keepEditingBtn, discardCloseBtn, keepDraftsCloseBtn);
    dlg.card.append(title, desc, buttons);
    keepEditingBtn.focus();
    return false;
  };

  const open = (opts?: PowerQueryModalOpenOptions): void => {
    if (modal) {
      if (opts?.project && opts?.queryName) {
        selectQueryInternal(opts.project, opts.queryName);
      }
      return;
    }

    // Reset per-open UI state cleanly so stale filter/tab state never leaks across reopens
    filterText = "";
    groupedView = true;
    inspectorTab = "steps";
    inspectorMobileOpen = false;
    diagCursorIndex = 0;
    pendingOpenTarget = opts?.project || opts?.queryName ? opts : null;

    const snap = host.store.getSnapshot();
    const initWb = (opts?.project ? host.store.findWorkbook(opts.project) : undefined) ?? snap.workbooks[0];
    selectedProject = initWb?.display ?? "";
    selectedQuery =
      opts?.queryName && initWb?.queries.some((q) => q.name.toLowerCase() === opts.queryName!.toLowerCase())
        ? initWb.queries.find((q) => q.name.toLowerCase() === opts.queryName!.toLowerCase())!.name
        : initWb?.queries[0]?.name ?? "";

    modal = openModal({
      backdropId: "pq-modal-backdrop",
      cardId: "pq-modal",
      label: "Power Query Explorer and Editor",
      shouldDismissOnEscape: () => !hasOpenMonacoPopup(editorHost, editor),
      beforeDismiss: () => confirmCloseWithDirtyDrafts(),
      closed: () => {
        if (editTimer !== undefined) {
          clearTimeout(editTimer);
          editTimer = undefined;
        }
        unsubStore?.();
        unsubStore = null;
        unsubSettings?.();
        unsubSettings = null;
        previewPane?.dispose();
        previewPane = null;
        editor?.dispose();
        editor = null;
        model?.dispose();
        model = null;
        modal = null;
        pendingOpenTarget = null;
        clearDomRefs();
        host.notifyModalState?.(false);
      },
    });
    host.notifyModalState?.(true);

    const card = modal.card;

    // --- Header ---
    const head = document.createElement("div");
    head.className = "modal-head pq-modal-head";

    const titleWrap = document.createElement("div");
    titleWrap.className = "pq-modal-title-wrap";
    const dbIcon = document.createElement("span");
    dbIcon.className = "codicon codicon-database";
    const titleEl = document.createElement("h2");
    titleEl.className = "modal-title";
    titleEl.textContent = "Power Query Explorer & Editor";

    wbSelect = document.createElement("select");
    wbSelect.className = "pq-wb-select";
    wbSelect.setAttribute("aria-label", "Workbook");
    wbSelect.addEventListener("change", () => {
      selectedProject = wbSelect!.value;
      const wb = currentWorkbook();
      selectedQuery = wb?.queries[0]?.name ?? "";
      renderTree();
      loadSelectedIntoEditor(true);
    });

    fastCombineBadge = document.createElement("span");
    fastCombineBadge.className = "pq-pill accent";
    fastCombineBadge.textContent = "Fast Combine";
    fastCombineBadge.hidden = true;

    titleWrap.append(dbIcon, titleEl, wbSelect, fastCombineBadge);

    const headActions = document.createElement("div");
    headActions.className = "pq-modal-head-actions";

    const templateSelect = document.createElement("select");
    templateSelect.className = "pq-template-select";
    templateSelect.setAttribute("aria-label", "New query template");
    for (const tpl of TEMPLATES) {
      const opt = document.createElement("option");
      opt.value = tpl.id;
      opt.textContent = `+ ${tpl.label}`;
      templateSelect.appendChild(opt);
    }

    newBtn = document.createElement("button");
    newBtn.type = "button";
    newBtn.className = "modal-button primary";
    newBtn.textContent = "Create";
    newBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const wb = currentWorkbook();
        if (!wb) {
          setStatus("No Excel workbook available.", true);
          return;
        }
        const tpl = TEMPLATES.find((t) => t.id === templateSelect.value) ?? TEMPLATES[0]!;
        const name = uniqueNameInWorkbook(wb, tpl.defaultName);
        setStatus(`Creating '${name}'...`);
        const reply = await host.createQuery(wb.display, name, tpl.formula, tpl.description);
        if (!reply.ok) {
          setStatus(reply.refusal ?? "Could not create query.", true);
          return;
        }
        setStatus(reply.detail ?? `Created '${name}'.`);
        selectQueryInternal(wb.display, name);
        nameInput?.focus();
        nameInput?.select();
      });
    });

    refreshAllBtn = document.createElement("button");
    refreshAllBtn.type = "button";
    refreshAllBtn.className = "modal-button";
    refreshAllBtn.textContent = "Refresh All";
    refreshAllBtn.title = "Trigger Workbook.RefreshAll in Excel";
    refreshAllBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const wb = currentWorkbook();
        if (!wb) return;
        setStatus(`Refreshing all connections in ${wb.display}...`);
        const reply = await host.refreshAll(wb.display);
        setStatus(reply.ok ? (reply.detail ?? "Refreshed all queries.") : (reply.refusal ?? "RefreshAll failed."), !reply.ok);
      });
    });

    syncBtn = document.createElement("button");
    syncBtn.type = "button";
    syncBtn.className = "modal-button";
    syncBtn.textContent = "Reload";
    syncBtn.title = "Re-read Workbook.Queries from Excel";
    syncBtn.addEventListener("click", () => {
      void runBusy(async () => {
        setStatus("Reloading Power Queries from Excel...");
        await host.refreshList();
        syncWorkbooksDropdown();
        renderTree();
        loadSelectedIntoEditor(false);
        setStatus("Reloaded from Excel.");
      });
    });

    const inspectorToggleBtn = document.createElement("button");
    inspectorToggleBtn.type = "button";
    inspectorToggleBtn.className = "pq-icon-btn pq-inspector-toggle codicon codicon-layout-sidebar-right";
    inspectorToggleBtn.title = "Toggle Steps & Lineage Inspector";
    inspectorToggleBtn.setAttribute("aria-label", "Toggle Inspector");
    inspectorToggleBtn.addEventListener("click", () => {
      inspectorMobileOpen = !inspectorMobileOpen;
      inspectorEl?.classList.toggle("open", inspectorMobileOpen);
      editor?.layout();
    });

    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = "modal-close codicon codicon-close";
    closeBtn.title = "Close (Esc)";
    closeBtn.setAttribute("aria-label", "Close Power Query Explorer");
    closeBtn.addEventListener("click", () => modal?.dismiss());

    headActions.append(templateSelect, newBtn, refreshAllBtn, syncBtn, inspectorToggleBtn, closeBtn);
    head.append(titleWrap, headActions);

    // --- 3-Pane Body ---
    const body = document.createElement("div");
    body.className = "pq-modal-body";

    // Left: Explorer Sidebar
    const sidebar = document.createElement("div");
    sidebar.className = "pq-modal-sidebar";

    const sideHead = document.createElement("div");
    sideHead.className = "pq-pane-head";
    const sideTitle = document.createElement("span");
    sideTitle.textContent = "Queries";
    queryCountEl = document.createElement("span");
    queryCountEl.className = "pq-count-pill";
    const groupToggleBtn = document.createElement("button");
    groupToggleBtn.type = "button";
    groupToggleBtn.className = "pq-icon-btn codicon codicon-list-tree";
    groupToggleBtn.title = "Toggle Query Groups / Flat list";
    groupToggleBtn.setAttribute("aria-label", "Toggle Query Groups");
    groupToggleBtn.addEventListener("click", () => {
      groupedView = !groupedView;
      groupToggleBtn.className = `pq-icon-btn codicon ${groupedView ? "codicon-list-tree" : "codicon-list-flat"}`;
      renderTree();
    });
    sideHead.append(sideTitle, queryCountEl, groupToggleBtn);

    const searchInput = document.createElement("input");
    searchInput.type = "search";
    searchInput.className = "modal-text-input pq-search-input";
    searchInput.placeholder = "Filter queries or M code...";
    searchInput.setAttribute("aria-label", "Filter queries or M code");
    searchInput.dataset.escapeClear = "true";
    searchInput.addEventListener("input", () => {
      filterText = searchInput.value;
      renderTree();
    });

    treeContainer = document.createElement("div");
    treeContainer.className = "pq-tree-list";

    const sideFoot = document.createElement("div");
    sideFoot.className = "pq-sidebar-foot";

    dupBtn = document.createElement("button");
    dupBtn.type = "button";
    dupBtn.className = "pq-mini-btn";
    dupBtn.textContent = "Duplicate";
    dupBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const wb = currentWorkbook();
        const q = currentQueryItem();
        if (!wb || !q) return;
        const copyName = uniqueNameInWorkbook(wb, `${q.name}_Copy`);
        const formula = host.store.getEffectiveFormula(wb.display, q.name);
        const reply = await host.createQuery(wb.display, copyName, formula, q.description);
        if (!reply.ok) {
          setStatus(reply.refusal ?? "Could not duplicate query.", true);
          return;
        }
        setStatus(`Duplicated '${q.name}' as '${copyName}'.`);
        selectQueryInternal(wb.display, copyName);
      });
    });

    copyMBtn = document.createElement("button");
    copyMBtn.type = "button";
    copyMBtn.className = "pq-mini-btn";
    copyMBtn.textContent = "Copy M";
    copyMBtn.addEventListener("click", () => {
      const text = model?.getValue() ?? "";
      if (!text) return;
      void navigator.clipboard?.writeText(text).catch(() => {});
      setStatus(`Copied M formula for '${selectedQuery}'.`);
    });

    delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "pq-mini-btn danger";
    delBtn.textContent = "Delete";
    delBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const wb = currentWorkbook();
        const q = currentQueryItem();
        if (!wb || !q) return;
        const choice = await confirmDeletePowerQuery(host.store, wb.display, q.name);
        if (!choice.confirmed) return;
        setStatus(`Deleting '${q.name}'...`);
        const reply = await host.deleteQuery(wb.display, q.name, choice.deleteConnection);
        if (!reply.ok) {
          setStatus(reply.refusal ?? "Could not delete query.", true);
          return;
        }
        setStatus(reply.detail ?? `Deleted '${q.name}'.`);
        const nextWb = currentWorkbook();
        selectedQuery = nextWb?.queries[0]?.name ?? "";
        renderTree();
        loadSelectedIntoEditor(true);
      });
    });

    sideFoot.append(dupBtn, copyMBtn, delBtn);
    sidebar.append(sideHead, searchInput, treeContainer, sideFoot);

    // Center: Metadata + Toolbar + Full Monaco M Editor + Diagnostics Footer + Live Preview Pane
    const main = document.createElement("div");
    main.className = "pq-modal-main";

    const metaGrid = document.createElement("div");
    metaGrid.className = "pq-meta-bar";

    const nameRow = document.createElement("div");
    nameRow.className = "pq-meta-field";
    const nameLbl = document.createElement("label");
    nameLbl.textContent = "Name";
    nameLbl.htmlFor = "pq-modal-name-input";
    nameInput = document.createElement("input");
    nameInput.id = "pq-modal-name-input";
    nameInput.type = "text";
    nameInput.className = "modal-text-input pq-name-input";
    nameInput.addEventListener("input", () => {
      if (selectedProject && selectedQuery && model) {
        const dirty = host.store.setDraft(selectedProject, selectedQuery, model.getValue(), descInput?.value, nameInput!.value.trim());
        host.setCodeTabDirty?.(selectedProject, selectedQuery, dirty);
        updateRenameVisibility();
        syncActionDisabled();
      }
    });
    nameInput.addEventListener("keydown", (ev) => {
      if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "s") {
        ev.preventDefault();
        void applyCurrentDraft();
      }
    });
    renameRefsWrap = document.createElement("label");
    renameRefsWrap.className = "pq-rename-refs";
    renameRefsWrap.hidden = true;
    renameRefsCheck = document.createElement("input");
    renameRefsCheck.type = "checkbox";
    renameRefsCheck.checked = true;
    const renameRefsSpan = document.createElement("span");
    renameRefsSpan.textContent = "Update references";
    renameRefsWrap.append(renameRefsCheck, renameRefsSpan);
    nameRow.append(nameLbl, nameInput, renameRefsWrap);

    const descRow = document.createElement("div");
    descRow.className = "pq-meta-field pq-meta-desc";
    const descLbl = document.createElement("label");
    descLbl.textContent = "Description";
    descLbl.htmlFor = "pq-modal-desc-input";
    descInput = document.createElement("input");
    descInput.id = "pq-modal-desc-input";
    descInput.type = "text";
    descInput.className = "modal-text-input";
    descInput.placeholder = "Optional query description...";
    descInput.addEventListener("input", () => {
      if (selectedProject && selectedQuery && model) {
        const dirty = host.store.setDraft(selectedProject, selectedQuery, model.getValue(), descInput!.value, nameInput?.value.trim());
        host.setCodeTabDirty?.(selectedProject, selectedQuery, dirty);
        syncActionDisabled();
      }
    });
    descInput.addEventListener("keydown", (ev) => {
      if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "s") {
        ev.preventDefault();
        void applyCurrentDraft();
      }
    });
    descRow.append(descLbl, descInput);

    metaGrid.append(nameRow, descRow);

    const editorBar = document.createElement("div");
    editorBar.className = "pq-editor-bar";

    const metaPills = document.createElement("div");
    metaPills.className = "pq-meta-pills";
    metaGroupEl = document.createElement("span");
    metaGroupEl.className = "pq-pill";
    metaLoadEl = document.createElement("span");
    metaLoadEl.className = "pq-pill";
    metaRefreshedEl = document.createElement("span");
    metaRefreshedEl.className = "pq-pill muted";
    metaPills.append(metaGroupEl, metaLoadEl, metaRefreshedEl);

    const editorActions = document.createElement("div");
    editorActions.className = "pq-editor-actions";

    applyBtn = document.createElement("button");
    applyBtn.type = "button";
    applyBtn.className = "modal-button primary";
    applyBtn.textContent = "Apply";
    applyBtn.title = "Write formula, description, and name to Excel (Ctrl+S)";
    applyBtn.addEventListener("click", () => { void applyCurrentDraft(); });

    discardBtn = document.createElement("button");
    discardBtn.type = "button";
    discardBtn.className = "modal-button";
    discardBtn.textContent = "Discard";
    discardBtn.addEventListener("click", () => {
      if (!selectedProject || !selectedQuery) return;
      host.store.clearDraft(selectedProject, selectedQuery);
      host.setCodeTabDirty?.(selectedProject, selectedQuery, false);
      const q = currentQueryItem();
      if (q) {
        host.syncOpenCodeModel(selectedProject, selectedQuery, q.formula);
      }
      loadSelectedIntoEditor(false);
      renderTree();
      setStatus(`Reverted unsaved changes to '${selectedQuery}'.`);
    });

    formatBtn = document.createElement("button");
    formatBtn.type = "button";
    formatBtn.className = "modal-button";
    formatBtn.textContent = "Format M";
    formatBtn.addEventListener("click", () => {
      if (!editor || !model) return;
      const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
      const original = model.getValue();
      const formatted = formatMDocument(original, indent);
      if (formatted !== original) {
        editor.pushUndoStop();
        editor.executeEdits("pq-modal-format", [{ range: model.getFullModelRange(), text: formatted }]);
        editor.pushUndoStop();
      }
      editor.focus();
    });

    refreshBtn = document.createElement("button");
    refreshBtn.type = "button";
    refreshBtn.className = "modal-button";
    refreshBtn.textContent = "Refresh";
    refreshBtn.addEventListener("click", () => {
      void runBusy(async () => {
        if (!selectedProject || !selectedQuery) return;
        setStatus(`Refreshing '${selectedQuery}'...`);
        const reply = await host.refreshQuery(selectedProject, selectedQuery);
        setStatus(reply.ok ? (reply.detail ?? `Refreshed '${selectedQuery}'.`) : (reply.refusal ?? "Refresh failed."), !reply.ok);
        if (reply.ok) {
          void previewPane?.triggerPreview("loaded", null);
        }
      });
    });

    openTabBtn = document.createElement("button");
    openTabBtn.type = "button";
    openTabBtn.className = "modal-button";
    openTabBtn.textContent = "Code Tab";
    openTabBtn.title = "Open this query as a first-class editor tab in the main workspace";
    openTabBtn.addEventListener("click", () => {
      if (!selectedProject || !selectedQuery) return;
      const line = editor?.getPosition()?.lineNumber ?? 1;
      const proj = selectedProject;
      const qName = selectedQuery;
      // Keep drafts intentionally when switching to Code Tab (same shared pqStore!)
      modal?.forceDismiss();
      host.openInCodeTab(proj, qName, line);
    });

    editorActions.append(applyBtn, discardBtn, formatBtn, refreshBtn, openTabBtn);
    editorBar.append(metaPills, editorActions);

    const editorStage = document.createElement("div");
    editorStage.className = "pq-editor-stage";
    editorHost = document.createElement("div");
    editorHost.className = "pq-monaco-host";
    emptyEditorEl = document.createElement("div");
    emptyEditorEl.className = "pq-empty-editor";
    emptyEditorEl.textContent = "Select a Power Query on the left or create a new query to edit its M formula.";
    editorStage.append(editorHost, emptyEditorEl);

    diagFooter = document.createElement("div");
    diagFooter.className = "pq-diag-bar";

    // Live Data Preview Pane inside the modal workbench!
    previewPane = new PqPreviewPane({
      runPreview: async (reqOpts) => {
        const wb = currentWorkbook();
        const q = currentQueryItem();
        if (!wb || !q) {
          return {
            ok: false,
            source: reqOpts.mode,
            kind: "none",
            elapsedMs: 0,
            draft: false,
            truncated: false,
            refusal: "No query selected.",
          };
        }
        const effectiveFormula = model?.getValue() ?? host.store.getEffectiveFormula(wb.display, q.name);
        const isDirty = host.store.isDirty(wb.display, q.name);
        const reply = await host.previewQuery(wb.display, q.name, {
          ...reqOpts,
          ...(isDirty ? { formula: effectiveFormula } : {}),
        });
        if (reply.ok && reqOpts.drillPath.length === 0) {
          host.store.setPreview(wb.display, q.name, reqOpts.step, effectiveFormula, reply);
        }
        return reply;
      },
      onInsertStep: (stepName, mExprTemplate) => {
        if (!editor || !model) return;
        const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
        const nextText = insertStepIntoMFormula(model.getValue(), stepName, mExprTemplate, indent);
        if (!nextText) {
          setStatus("Step insertion requires a top-level 'let ... in' M query.", true);
          return;
        }
        editor.pushUndoStop();
        editor.executeEdits("pq-preview-insert-step", [{ range: model.getFullModelRange(), text: nextText }]);
        editor.pushUndoStop();
        editor.focus();
        setStatus(`Inserted step '${stepName}'. Press Ctrl+Enter to preview or Ctrl+S to apply.`);
      },
      onStatus: (text, isErr) => setStatus(text, isErr),
      isStale: () =>
        Boolean(
          selectedProject &&
            selectedQuery &&
            host.store.isPreviewStale(selectedProject, selectedQuery, previewPane?.getActiveStep() ?? null),
        ),
    });

    main.append(metaGrid, editorBar, editorStage, diagFooter, previewPane.root);

    // Right: Applied Steps (Outline + Step Time Travel) & Lineage / Load Destination
    inspectorEl = document.createElement("div");
    inspectorEl.className = "pq-modal-inspector";

    const inspTabs = document.createElement("div");
    inspTabs.className = "pq-inspector-tabs";
    inspTabs.setAttribute("role", "tablist");
    inspTabs.setAttribute("aria-label", "Power Query Inspector");

    const stepsTabBtn = document.createElement("button");
    stepsTabBtn.type = "button";
    stepsTabBtn.className = "pq-insp-tab active";
    stepsTabBtn.setAttribute("role", "tab");
    stepsTabBtn.setAttribute("aria-selected", "true");
    stepsTabBtn.textContent = "Applied Steps";

    const lineageTabBtn = document.createElement("button");
    lineageTabBtn.type = "button";
    lineageTabBtn.className = "pq-insp-tab";
    lineageTabBtn.setAttribute("role", "tab");
    lineageTabBtn.setAttribute("aria-selected", "false");
    lineageTabBtn.textContent = "Lineage & Load";

    const setInspTab = (tab: "steps" | "lineage"): void => {
      inspectorTab = tab;
      stepsTabBtn.classList.toggle("active", tab === "steps");
      stepsTabBtn.setAttribute("aria-selected", String(tab === "steps"));
      lineageTabBtn.classList.toggle("active", tab === "lineage");
      lineageTabBtn.setAttribute("aria-selected", String(tab === "lineage"));
      renderInspector();
    };
    stepsTabBtn.addEventListener("click", () => setInspTab("steps"));
    lineageTabBtn.addEventListener("click", () => setInspTab("lineage"));
    inspTabs.append(stepsTabBtn, lineageTabBtn);

    inspectorBody = document.createElement("div");
    inspectorBody.className = "pq-inspector-body";
    inspectorEl.append(inspTabs, inspectorBody);

    body.append(sidebar, main, inspectorEl);

    // Footer status strip
    const foot = document.createElement("div");
    foot.className = "pq-modal-foot";
    statusEl = document.createElement("span");
    statusEl.className = "pq-status-text";
    statusEl.setAttribute("role", "status");
    statusEl.setAttribute("aria-live", "polite");
    statusEl.textContent = "Full Excel Power Query M IntelliSense + Live Data Preview active (Ctrl+Space completions, Ctrl+Enter preview, Ctrl+S apply).";
    foot.appendChild(statusEl);

    card.append(head, body, foot);

    // Mount Monaco editor with full M IntelliSense
    const settings = currentSettings();
    editor = monaco.editor.create(editorHost, {
      model: null,
      language: POWER_QUERY_LANGUAGE_ID,
      theme: effectiveTheme(settings.theme),
      automaticLayout: true,
      fontSize: editorFontPixels(settings),
      tabSize: settings.formatIndentSize,
      insertSpaces: true,
      minimap: { enabled: false },
      lineNumbers: "on",
      wordWrap: "off",
      scrollBeyondLastLine: false,
      quickSuggestions: { other: true, comments: false, strings: false },
      suggestOnTriggerCharacters: true,
      parameterHints: { enabled: true },
      hover: { enabled: "on", delay: 180 },
      fixedOverflowWidgets: true,
    });

    unsubSettings = onSettingsApplied((next) => {
      editor?.updateOptions({
        fontSize: editorFontPixels(next),
        tabSize: next.formatIndentSize,
      });
    });

    editor.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS, () => {
      void applyCurrentDraft();
    });
    editor.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.Enter, () => {
      void previewPane?.triggerPreview();
    });

    editor.onDidChangeModelContent(() => {
      if (suppressEditorSync || !model || !selectedProject || !selectedQuery) return;
      const value = model.getValue();
      const dirty = host.store.setDraft(selectedProject, selectedQuery, value, descInput?.value, nameInput?.value.trim());
      host.syncOpenCodeModel(selectedProject, selectedQuery, value);
      host.setCodeTabDirty?.(selectedProject, selectedQuery, dirty);
      syncActionDisabled();
      previewPane?.refreshStaleIndicator();
      if (editTimer !== undefined) clearTimeout(editTimer);
      editTimer = setTimeout(() => {
        renderDiagnosticsBar();
        renderInspector();
      }, 150);
    });

    editor.onDidChangeCursorPosition(() => {
      if (inspectorTab === "steps") {
        highlightActiveStepRow();
      }
    });

    syncWorkbooksDropdown();
    renderTree();
    loadSelectedIntoEditor(true);

    // Set initial accessible focus inside the modal
    if (selectedQuery && editor) {
      editor.focus();
    } else {
      searchInput.focus();
    }

    unsubStore = host.store.onChanged(() => {
      if (!modal) return;
      syncWorkbooksDropdown();
      const wb = currentWorkbook();
      const q = currentQueryItem();
      if (!q && wb && wb.queries.length > 0 && selectedQuery) {
        // Selected query was deleted externally; pick first available query
        selectedQuery = wb.queries[0]!.name;
        loadSelectedIntoEditor(true);
      } else if (!q && selectedQuery) {
        selectedQuery = "";
        loadSelectedIntoEditor(false);
      } else if (wb && q && q.formula !== lastLoadedHostFormula) {
        // External edit/refresh arrived from Excel or HTTP API
        if (!host.store.isDirty(wb.display, q.name)) {
          loadSelectedIntoEditor(false);
        } else {
          setStatus(`'${q.name}' changed in Excel while you have unsaved edits. Click Discard to reload or Apply to overwrite.`, true);
        }
      } else {
        // Refresh metadata pills (load target, refresh date, group) without resetting editor
        if (wb && q) {
          const groupName = q.groupId ? wb.groups.find((g) => g.id === q.groupId)?.name : undefined;
          if (metaGroupEl) metaGroupEl.textContent = groupName ? `Group: ${groupName}` : "Ungrouped";
          if (metaLoadEl) metaLoadEl.textContent = loadTargetLabel(q.connection);
          if (metaRefreshedEl) metaRefreshedEl.textContent = q.connection.refreshDate ? `Refreshed ${q.connection.refreshDate}` : "";
          if (inspectorTab === "lineage") renderInspector();
        }
      }
      renderTree();
      syncActionDisabled();
    });

    // Fetch fresh Excel state on open while preserving any explicit pre-hydration target!
    void host.refreshList().then(() => {
      if (!modal) return;
      syncWorkbooksDropdown();
      if (pendingOpenTarget) {
        const targetWb = pendingOpenTarget.project
          ? host.store.findWorkbook(pendingOpenTarget.project)
          : currentWorkbook();
        if (targetWb) {
          selectedProject = targetWb.display;
          if (wbSelect) wbSelect.value = targetWb.display;
          if (pendingOpenTarget.queryName) {
            const found = targetWb.queries.find(
              (q) => q.name.toLowerCase() === pendingOpenTarget!.queryName!.toLowerCase(),
            );
            if (found) selectedQuery = found.name;
          }
        }
        pendingOpenTarget = null;
      }
      if (!selectedQuery) {
        const wb = currentWorkbook();
        selectedQuery = wb?.queries[0]?.name ?? "";
      }
      renderTree();
      loadSelectedIntoEditor(true);
    });
  };

  return {
    open,
    close: () => modal?.dismiss(),
    selectQuery: (project, queryName) => {
      if (modal) {
        selectQueryInternal(project, queryName);
      } else {
        open({ project, queryName });
      }
    },
    applyCurrent: () => applyCurrentDraft(),
    isOpen: () => modal !== null,
    state: () => ({
      open: modal !== null,
      project: modal && selectedProject ? selectedProject : null,
      queryName: modal && selectedQuery ? selectedQuery : null,
    }),
    resolveModalContext: (targetModel) => {
      if (model && targetModel === model && selectedProject && selectedQuery) {
        return { project: selectedProject, queryName: selectedQuery };
      }
      return null;
    },
  };
}
