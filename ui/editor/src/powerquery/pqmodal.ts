import * as monaco from "monaco-editor/editor/editor.api.js";
import { highlightOccurrencesOptions, syncHighlightOccurrences } from "../highlightOccurrences.js";
import { editorHoverOptions } from "../hoverPopup.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { isImeComposing, onDidChangeUiLanguage, uiT } from "../i18n.js";
import { openModal, type OpenModal } from "../modal.js";
import {
  currentSettings,
  editorFontFamilyCss,
  editorFontPixels,
  onSettingsApplied,
} from "../settings.js";
import { effectiveTheme } from "../theme.js";
import { formatMDocument } from "./mFormat.js";
import { POWER_QUERY_LANGUAGE_ID, POWER_QUERY_MARKER_OWNER } from "./mLanguage.js";
import { PqPreviewPane, computePreviewDelta, insertStepIntoMFormulaDetailed } from "./pqpreview.js";
import { loadTargetLabel, type PowerQueryItem, type PowerQueryWorkbook } from "./pqStore.js";
import {
  applyCurrentQueryDraft,
  applyQueryLoadTarget,
  createDatabaseQueryViaWizard,
  createQueryFromTemplate,
  deleteSelectedQuery,
  duplicateSelectedQuery,
  refreshAllWorkbookQueries,
  refreshSelectedQuery,
  reloadWorkbookQueries,
  type ModalActionContext,
} from "./modal/actions.js";
import { confirmCloseWithDirtyDrafts, confirmDeletePowerQuery } from "./modal/dialogs.js";
import {
  highlightActiveStepRow as highlightActiveStepRowInDom,
  renderDiagnosticsBar as renderDiagnosticsBarInDom,
  renderInspectorPanel,
  type DiagnosticsCursorState,
} from "./modal/inspector.js";
import { buildPowerQueryModalLayout } from "./modal/layout.js";
import {
  renderQueryTree,
  syncWorkbooksDropdown as syncWorkbooksDropdownInDom,
  updateTreeRowBadgesInPlace as updateTreeRowBadgesInDom,
  wireQueryTreeKeyboardNav,
} from "./modal/tree.js";
import {
  PQ_MODAL_URI_SCHEME,
  type ModalDomRefs,
  type PowerQueryLoadPayload,
  type PowerQueryModalController,
  type PowerQueryModalHost,
  type PowerQueryModalOpenOptions,
} from "./modal/types.js";
import {
  hasOpenMonacoPopup,
  installModalResizeHandles,
  installPreviewSplitter,
} from "./modal/windowChrome.js";
import { sf } from "../sf.js";

export { insertStepIntoMFormulaDetailed };
export { confirmDeletePowerQuery };
export {
  PQ_MODAL_URI_SCHEME,
  type PowerQueryLoadPayload,
  type PowerQueryModalController,
  type PowerQueryModalHost,
  type PowerQueryModalOpenOptions,
};

export function createPowerQueryModal(host: PowerQueryModalHost): PowerQueryModalController {
  let modal: OpenModal | null = null;
  let dom: ModalDomRefs | null = null;
  let editor: monaco.editor.IStandaloneCodeEditor | null = null;
  let model: monaco.editor.ITextModel | null = null;
  let previewPane: PqPreviewPane | null = null;
  let unsubStore: (() => void) | null = null;
  let unsubPreview: (() => void) | null = null;
  let unsubSettings: (() => void) | null = null;
  let unsubLanguage: (() => void) | null = null;
  let editTimer: ReturnType<typeof setTimeout> | undefined;
  let searchTimer: ReturnType<typeof setTimeout> | undefined;
  let abortSplitterDrag: (() => void) | null = null;
  let disposeResizeHandles: (() => void) | null = null;
  let lastLoadedQueryKey = "";
  let lastLoadedHostFormula = "";

  let selectedProject = "";
  let selectedQuery = "";
  let pendingOpenTarget: PowerQueryModalOpenOptions | null = null;
  let openSeq = 0;
  let filterText = "";
  let groupedView = true;
  let inspectorTab: "steps" | "lineage" = "steps";
  let inspectorOpen = true;
  let modalMaximized = false;
  let savedModalSize: { width: number; height: number } | null = null;
  let previewMaximized = false;
  let suppressEditorSync = false;
  let suppressStoreSync = false;
  const collapsedGroups = new Set<string>();
  let busy = false;
  const diagCursor: DiagnosticsCursorState = { index: 0, navigatedOnce: false };

  const setStatus = (text: string, isError = false): void => {
    if (!dom) return;
    dom.statusEl.textContent = text ? localizeHostMessage(text, uiT) : "";
    dom.statusEl.classList.toggle("error", isError);
  };

  const runBusy = async <T>(fn: () => Promise<T>): Promise<T | undefined> => {
    if (busy) return undefined;
    const mySeq = openSeq;
    busy = true;
    syncActionDisabled();
    try {
      return await fn();
    } catch (err) {
      if (modal && openSeq === mySeq) {
        const msg = err instanceof Error ? err.message : String(err);
        setStatus(msg || uiT("ui.vbide.pq.operationFailed"), true);
      }
      return undefined;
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

  const updateRenameVisibility = (): void => {
    if (!dom) return;
    const changed =
      Boolean(selectedQuery) &&
      dom.nameInput.value.trim() !== "" &&
      dom.nameInput.value.trim() !== selectedQuery;
    dom.renameRefsWrap.hidden = !changed;
  };

  const syncActionDisabled = (): void => {
    if (!dom) return;
    const hasWb = Boolean(currentWorkbook());
    const hasQuery = Boolean(currentQueryItem());
    const dirty =
      selectedProject && selectedQuery ? host.store.isDirty(selectedProject, selectedQuery) : false;

    dom.applyBtn.disabled = busy || !hasQuery || !dirty;
    dom.applyBtn.textContent = dirty ? uiT("ui.vbide.pq.applyDirty") : uiT("ui.vbide.pq.apply");
    dom.discardBtn.disabled = busy || !hasQuery || !dirty;
    dom.formatBtn.disabled = busy || !hasQuery;
    dom.refreshBtn.disabled = busy || !hasQuery;
    dom.openTabBtn.disabled = busy || !hasQuery;
    dom.dupBtn.disabled = busy || !hasQuery;
    dom.copyMBtn.disabled = busy || !hasQuery;
    dom.delBtn.disabled = busy || !hasQuery;
    dom.newBtn.disabled = busy || !hasWb;
    dom.dbWizardBtn.disabled = busy || !hasWb;
    dom.refreshAllBtn.disabled = busy || !hasWb;
    dom.syncBtn.disabled = busy;
  };

  const renderDiagnosticsBar = (): void => {
    renderDiagnosticsBarInDom({
      diagFooter: dom?.diagFooter ?? null,
      model,
      editor,
      store: host.store,
      selectedProject,
      selectedQuery,
      hasQuery: Boolean(currentQueryItem()),
      cursor: diagCursor,
    });
  };

  const highlightActiveStepRow = (): void => {
    highlightActiveStepRowInDom(dom?.inspectorBody ?? null, inspectorTab, editor);
  };

  const triggerStepPreview = async (
    stepName: string | null,
    prevStepName: string | null,
  ): Promise<void> => {
    if (!previewPane || !selectedProject || !selectedQuery) return;
    const proj = selectedProject;
    const qName = selectedQuery;
    const reply = await previewPane.triggerPreview(stepName ? "live" : "auto", stepName);
    if (
      !reply ||
      !modal ||
      selectedProject !== proj ||
      selectedQuery !== qName ||
      previewPane?.getActiveStep() !== stepName
    ) {
      return;
    }
    if (prevStepName && !host.store.isPreviewStale(proj, qName, prevStepName)) {
      const prevCached = host.store.getPreview(proj, qName, prevStepName)?.reply;
      previewPane.setDelta(computePreviewDelta(prevCached, reply));
    } else {
      previewPane.setDelta(null);
    }
    if (inspectorTab === "steps") {
      renderInspector();
    }
  };

  const renderTree = (): void => {
    renderQueryTree({
      treeContainer: dom?.treeContainer ?? null,
      queryCountEl: dom?.queryCountEl ?? null,
      fastCombineBadge: dom?.fastCombineBadge ?? null,
      store: host.store,
      workbook: currentWorkbook(),
      selectedQuery,
      filterText,
      groupedView,
      collapsedGroups,
      onSelectQuery: selectQueryInternal,
      onRerenderTree: renderTree,
    });
  };

  const updateTreeRowBadgesInPlace = (): void => {
    updateTreeRowBadgesInDom({
      treeContainer: dom?.treeContainer ?? null,
      store: host.store,
      workbook: currentWorkbook(),
      onFallbackRerender: renderTree,
    });
  };

  const syncWorkbooksDropdown = (): void => {
    syncWorkbooksDropdownInDom({
      wbSelect: dom?.wbSelect ?? null,
      store: host.store,
      currentWorkbook,
      onSelectedProject: (project) => {
        selectedProject = project;
      },
    });
  };

  const loadSelectedIntoEditor = (autoLoadedPreview = true): void => {
    const wb = currentWorkbook();
    const q = currentQueryItem();

    const hasQuery = Boolean(wb && q);
    if (dom) {
      dom.editorStageEl.hidden = previewMaximized;
      dom.editorHost.hidden = !hasQuery;
      dom.emptyEditorEl.hidden = hasQuery;
    }

    if (!wb || !q) {
      if (model) {
        editor?.setModel(null);
        monaco.editor.setModelMarkers(model, POWER_QUERY_MARKER_OWNER, []);
        model.dispose();
        model = null;
      }
      lastLoadedHostFormula = "";
      if (dom) {
        dom.nameInput.value = "";
        dom.nameInput.disabled = true;
        dom.descInput.value = "";
        dom.descInput.disabled = true;
        dom.metaLoadEl.textContent = "";
        dom.metaLoadEl.hidden = true;
        dom.metaGroupEl.textContent = "";
        dom.metaGroupEl.hidden = true;
        dom.metaRefreshedEl.textContent = "";
        dom.metaRefreshedEl.hidden = true;
      }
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

    const loadedKey = `${wb.display.toLowerCase()}\0${q.name.toLowerCase()}`;
    const switchedQuery = loadedKey !== lastLoadedQueryKey;
    lastLoadedQueryKey = loadedKey;

    if (dom) {
      dom.nameInput.disabled = false;
      if (switchedQuery || document.activeElement !== dom.nameInput) {
        dom.nameInput.value = effectiveName;
      }
      dom.descInput.disabled = false;
      if (switchedQuery || document.activeElement !== dom.descInput) {
        dom.descInput.value = effectiveDesc;
      }
      const groupName = q.groupId ? wb.groups.find((g) => g.id === q.groupId)?.name : undefined;
      dom.metaGroupEl.textContent = groupName
        ? uiT("ui.vbide.pq.modal.groupLabel", { name: groupName })
        : uiT("ui.vbide.pq.modal.ungrouped");
      dom.metaGroupEl.hidden = false;
      dom.metaLoadEl.textContent = loadTargetLabel(q.connection);
      dom.metaLoadEl.hidden = false;
      dom.metaRefreshedEl.textContent = q.connection.refreshDate
        ? uiT("ui.vbide.pq.modal.refreshedAt", { date: q.connection.refreshDate })
        : "";
      dom.metaRefreshedEl.hidden = !q.connection.refreshDate;
    }

    if (editor) {
      const targetUri = monaco.Uri.from({
        scheme: PQ_MODAL_URI_SCHEME,
        authority: "doc",
        path: "/active",
        query: new URLSearchParams({ project: wb.display.toLowerCase(), query: q.name }).toString(),
      });
      suppressEditorSync = true;
      try {
        if (model && model.uri.toString() !== targetUri.toString()) {
          editor.setModel(null);
          monaco.editor.setModelMarkers(model, POWER_QUERY_MARKER_OWNER, []);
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
    if (
      autoLoadedPreview &&
      !cachedPreview &&
      hasLoadedSource &&
      !host.store.isDirty(wb.display, q.name) &&
      !previewPane?.isCollapsed()
    ) {
      void previewPane?.triggerPreview("loaded", null);
    }

    if (host.store.getDiagnosticsForFormula(wb.display, q.name, effectiveFormula) === null) {
      host.analyzeQuery?.(wb.display, q.name, effectiveFormula);
    }

    diagCursor.index = 0;
    diagCursor.navigatedOnce = false;
    updateRenameVisibility();
    syncActionDisabled();
    renderDiagnosticsBar();
    renderInspector();
  };

  const flushPendingEditSync = (): void => {
    if (editTimer !== undefined) {
      clearTimeout(editTimer);
      editTimer = undefined;
      if (modal && model && selectedProject && selectedQuery) {
        host.syncOpenCodeModel(selectedProject, selectedQuery, model.getValue());
      }
    }
  };

  const selectQueryInternal = (project: string, queryName: string): void => {
    flushPendingEditSync();
    pendingOpenTarget = null;
    const canonProj = host.store.canonicalProject(project);
    selectedProject = canonProj;
    selectedQuery = queryName;
    if (dom) dom.wbSelect.value = canonProj;
    renderTree();
    loadSelectedIntoEditor(true);
  };

  const actionCtx: ModalActionContext = {
    host,
    isOpenWithSeq: (seq) => Boolean(modal && openSeq === seq),
    getOpenSeq: () => openSeq,
    getDom: () => dom,
    getModel: () => model,
    getPreviewPane: () => previewPane,
    getSelectedProject: () => selectedProject,
    getSelectedQuery: () => selectedQuery,
    setSelectedQuery: (qName) => {
      selectedQuery = qName;
    },
    setSuppressStoreSync: (suppressed) => {
      suppressStoreSync = suppressed;
    },
    currentWorkbook,
    currentQueryItem,
    setStatus,
    runBusy,
    syncWorkbooksDropdown,
    renderTree,
    loadSelectedIntoEditor,
    selectQueryInternal,
    syncActionDisabled,
  };

  const renderInspector = (): void => {
    renderInspectorPanel({
      inspectorBody: dom?.inspectorBody ?? null,
      inspectorTab,
      workbook: currentWorkbook(),
      query: currentQueryItem(),
      model,
      editor,
      store: host.store,
      activePreviewStep: previewPane?.getActiveStep() ?? null,
      onHighlightActiveStep: highlightActiveStepRow,
      onTriggerStepPreview: (stepName, prevStepName) => {
        void triggerStepPreview(stepName, prevStepName);
      },
      onSelectQuery: (proj, targetName) => selectQueryInternal(proj, targetName),
      onApplyLoadTarget: (proj, qName, payload) =>
        applyQueryLoadTarget(actionCtx, proj, qName, payload),
    });
  };

  const open = (opts?: PowerQueryModalOpenOptions): void => {
    if (modal) {
      if (opts?.inspectorTab && opts.inspectorTab !== inspectorTab) {
        inspectorTab = opts.inspectorTab;
        dom?.setInspectorTabUi(inspectorTab);
      }
      if (opts?.project && opts?.queryName) {
        selectQueryInternal(opts.project, opts.queryName);
      } else if (opts?.inspectorTab) {
        renderInspector();
      }
      return;
    }

    // Reset per-open UI state cleanly so stale filter/tab state never leaks across reopens
    const myOpenSeq = ++openSeq;
    filterText = "";
    groupedView = true;
    inspectorTab = opts?.inspectorTab ?? "steps";
    inspectorOpen = window.innerWidth > 960;
    previewMaximized = false;
    diagCursor.index = 0;
    diagCursor.navigatedOnce = false;
    pendingOpenTarget = opts?.project || opts?.queryName ? opts : null;

    const snap = host.store.getSnapshot();
    const initWb =
      (opts?.project ? host.store.findWorkbook(opts.project) : undefined) ?? snap.workbooks[0];
    selectedProject = initWb?.display ?? "";
    selectedQuery =
      opts?.queryName &&
      initWb?.queries.some((q) => q.name.toLowerCase() === opts.queryName!.toLowerCase())
        ? initWb.queries.find((q) => q.name.toLowerCase() === opts.queryName!.toLowerCase())!.name
        : (initWb?.queries[0]?.name ?? "");

    const editorActionDisposables: monaco.IDisposable[] = [];
    const isNarrowModal = (): boolean => {
      const width = modal?.card.clientWidth || window.innerWidth;
      return width <= 960 || window.innerWidth <= 960;
    };
    const syncInspectorLayout = (): void => {
      const narrow = isNarrowModal();
      dom?.modalBodyEl.classList.toggle("pq-narrow", narrow);
      if (narrow) {
        dom?.modalBodyEl.classList.remove("inspector-collapsed");
        dom?.inspectorEl.classList.toggle("open", inspectorOpen);
      } else {
        dom?.inspectorEl.classList.remove("open");
        dom?.modalBodyEl.classList.toggle("inspector-collapsed", !inspectorOpen);
      }
      if (dom) {
        dom.inspectorToggleEl.setAttribute("aria-expanded", String(inspectorOpen));
        dom.inspectorToggleEl.classList.toggle("active", inspectorOpen);
        dom.inspectorToggleEl.title = inspectorOpen
          ? uiT("ui.vbide.pq.modal.hideInspector")
          : uiT("ui.vbide.pq.modal.showInspector");
      }
      editor?.layout();
    };

    modal = openModal({
      backdropId: "pq-modal-backdrop",
      cardId: "pq-modal",
      label: uiT("ui.vbide.toolbar.cmd.openPowerQuery"),
      shouldDismissOnEscape: () => {
        if (isNarrowModal() && inspectorOpen) {
          inspectorOpen = false;
          syncInspectorLayout();
          return false;
        }
        return !hasOpenMonacoPopup(dom?.editorHost ?? null, editor);
      },
      beforeDismiss: () => confirmCloseWithDirtyDrafts(host, modal, flushPendingEditSync),
      closed: () => {
        openSeq++;
        abortSplitterDrag?.();
        abortSplitterDrag = null;
        disposeResizeHandles?.();
        disposeResizeHandles = null;
        if (searchTimer !== undefined) {
          clearTimeout(searchTimer);
          searchTimer = undefined;
        }
        if (editTimer !== undefined) {
          clearTimeout(editTimer);
          editTimer = undefined;
        }
        lastLoadedQueryKey = "";
        unsubStore?.();
        unsubStore = null;
        unsubPreview?.();
        unsubPreview = null;
        unsubSettings?.();
        unsubSettings = null;
        unsubLanguage?.();
        unsubLanguage = null;
        previewPane?.dispose();
        previewPane = null;
        for (const action of editorActionDisposables.splice(0)) {
          action.dispose();
        }
        editor?.dispose();
        editor = null;
        if (model) {
          monaco.editor.setModelMarkers(model, POWER_QUERY_MARKER_OWNER, []);
          model.dispose();
          model = null;
        }
        modal = null;
        pendingOpenTarget = null;
        dom = null;
        host.notifyModalState?.(false);
      },
    });
    host.notifyModalState?.(true);

    const card = modal.card;
    card.dataset.sf = sf("xl-pq-shell");

    const formatActiveFormula = (): void => {
      if (!editor || !model) return;
      const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
      const original = model.getValue();
      const formatted = formatMDocument(original, indent, model.getEOL());
      if (formatted !== original) {
        editor.pushUndoStop();
        editor.executeEdits("pq-modal-format", [
          { range: model.getFullModelRange(), text: formatted },
        ]);
        editor.pushUndoStop();
      }
      editor.focus();
    };

    // Card-level keyboard shortcuts so Ctrl+S, Ctrl+Enter, and Ctrl+Shift+F work even when focus is outside Monaco
    card.addEventListener("keydown", (ev) => {
      if (isImeComposing(ev)) return;
      if (ev.defaultPrevented) return;
      const mod = ev.ctrlKey || ev.metaKey;
      if (!mod) return;
      const key = ev.key.toLowerCase();
      if (key === "s" && !ev.shiftKey && !ev.altKey) {
        ev.preventDefault();
        if (
          !busy &&
          selectedProject &&
          selectedQuery &&
          host.store.isDirty(selectedProject, selectedQuery)
        ) {
          void applyCurrentQueryDraft(actionCtx);
        }
      } else if (ev.key === "Enter" && !ev.shiftKey && !ev.altKey) {
        if (!selectedProject || !selectedQuery) return;
        ev.preventDefault();
        void previewPane?.triggerPreview();
      } else if (key === "f" && ev.shiftKey && !ev.altKey) {
        ev.preventDefault();
        formatActiveFormula();
      }
    });

    const setPreviewMaximized = (next: boolean): void => {
      previewMaximized = next;
      if (dom) {
        dom.editorStageEl.hidden = next;
        dom.previewSplitterEl.hidden = next;
      }
      previewPane?.root.classList.toggle("maximized", next);
      previewPane?.syncMaximizedButton(next);
      if (!next) {
        editor?.layout();
      }
    };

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
            refusal: uiT("ui.vbide.pq.status.noQuerySelected"),
          };
        }
        const effectiveFormula =
          model?.getValue() ?? host.store.getEffectiveFormula(wb.display, q.name);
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
        if (!editor || !model) return false;
        const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
        const inserted = insertStepIntoMFormulaDetailed(
          model.getValue(),
          stepName,
          mExprTemplate,
          indent,
        );
        if (!inserted) {
          setStatus(uiT("ui.vbide.pq.status.stepRequiresLet"), true);
          return false;
        }
        editor.pushUndoStop();
        editor.executeEdits("pq-preview-insert-step", [
          { range: model.getFullModelRange(), text: inserted.formula },
        ]);
        editor.pushUndoStop();
        editor.focus();
        setStatus(uiT("ui.vbide.pq.status.insertedStep", { step: inserted.stepName }));
        return true;
      },
      onStatus: (text, isErr) => setStatus(text, isErr),
      isStale: () =>
        Boolean(
          selectedProject &&
          selectedQuery &&
          host.store.isPreviewStale(
            selectedProject,
            selectedQuery,
            previewPane?.getActiveStep() ?? null,
          ),
        ),
      onStepCleared: () => {
        if (inspectorTab === "steps") renderInspector();
      },
      onCollapsedChange: (collapsed) => {
        if (collapsed && previewMaximized) setPreviewMaximized(false);
        if (dom) dom.previewSplitterEl.hidden = collapsed || previewMaximized;
        editor?.layout();
      },
      onToggleMaximize: () => {
        setPreviewMaximized(!previewMaximized);
        return previewMaximized;
      },
    });

    const applyModalGeometry = (): void => {
      if (!modal || !dom) return;
      card.classList.toggle("pq-modal-maximized", modalMaximized);
      if (modalMaximized) {
        card.style.removeProperty("width");
        card.style.removeProperty("height");
      } else if (savedModalSize) {
        const maxW = Math.max(640, window.innerWidth - 16);
        const maxH = Math.max(420, window.innerHeight - 16);
        card.style.width = `${Math.max(640, Math.min(maxW, savedModalSize.width))}px`;
        card.style.height = `${Math.max(420, Math.min(maxH, savedModalSize.height))}px`;
      } else {
        card.style.removeProperty("width");
        card.style.removeProperty("height");
      }
      dom.maximizeBtnEl.classList.toggle("codicon-screen-full", !modalMaximized);
      dom.maximizeBtnEl.classList.toggle("codicon-screen-normal", modalMaximized);
      dom.maximizeBtnEl.title = modalMaximized
        ? uiT("ui.vbide.pq.modal.restoreWindow")
        : uiT("ui.vbide.pq.modal.maximizeWindow");
      dom.maximizeBtnEl.setAttribute(
        "aria-label",
        modalMaximized
          ? uiT("ui.vbide.pq.modal.restoreExplorerAria")
          : uiT("ui.vbide.pq.modal.maximizeExplorerAria"),
      );
      dom.maximizeBtnEl.setAttribute("aria-pressed", String(modalMaximized));
      requestAnimationFrame(() => {
        if (!modal || !dom) return;
        dom.head.classList.toggle(
          "pq-head-stacked",
          card.clientWidth > 0 && card.clientWidth < 1040,
        );
        syncInspectorLayout();
      });
    };

    dom = buildPowerQueryModalLayout(card, {
      initialInspectorTab: inspectorTab,
      initialInspectorOpen: inspectorOpen,
      previewRoot: previewPane.root,
      onWorkbookChange: (project) => {
        flushPendingEditSync();
        pendingOpenTarget = null;
        selectedProject = project;
        const wb = currentWorkbook();
        selectedQuery = wb?.queries[0]?.name ?? "";
        renderTree();
        loadSelectedIntoEditor(true);
      },
      onCreateTemplate: (templateId) => createQueryFromTemplate(actionCtx, templateId),
      onOpenDbWizard: () => createDatabaseQueryViaWizard(actionCtx),
      onRefreshAll: () => refreshAllWorkbookQueries(actionCtx),
      onReload: () => reloadWorkbookQueries(actionCtx),
      onToggleInspector: () => {
        inspectorOpen = !inspectorOpen;
        syncInspectorLayout();
      },
      onToggleMaximize: () => {
        modalMaximized = !modalMaximized;
        applyModalGeometry();
      },
      onClose: () => modal?.dismiss(),
      onToggleGrouped: () => {
        groupedView = !groupedView;
        renderTree();
        return groupedView;
      },
      onFilterChange: (text) => {
        filterText = text;
        if (searchTimer !== undefined) {
          clearTimeout(searchTimer);
          searchTimer = undefined;
        }
        if (filterText.length === 0) {
          renderTree();
        } else {
          searchTimer = setTimeout(() => {
            searchTimer = undefined;
            if (modal) renderTree();
          }, 100);
        }
      },
      onDuplicate: () => duplicateSelectedQuery(actionCtx),
      onCopyM: () => {
        const text = model?.getValue() ?? "";
        if (!text) return;
        const qName = selectedQuery;
        const clip = navigator.clipboard;
        if (!clip?.writeText) {
          setStatus(uiT("ui.vbide.pq.status.clipboardUnavailable"), true);
          return;
        }
        void clip.writeText(text).then(
          () => setStatus(uiT("ui.vbide.pq.status.copiedFormula", { name: qName })),
          () => setStatus(uiT("ui.vbide.pq.status.copyFormulaFailed"), true),
        );
      },
      onDelete: () => deleteSelectedQuery(actionCtx),
      onNameInput: (trimmed) => {
        if (selectedProject && selectedQuery && model) {
          const dirty = host.store.setDraft(
            selectedProject,
            selectedQuery,
            model.getValue(),
            dom?.descInput.value,
            trimmed,
          );
          host.setCodeTabDirty?.(selectedProject, selectedQuery, dirty);
          updateRenameVisibility();
          syncActionDisabled();
        }
      },
      onDescInput: (value) => {
        if (selectedProject && selectedQuery && model) {
          const dirty = host.store.setDraft(
            selectedProject,
            selectedQuery,
            model.getValue(),
            value,
            dom?.nameInput.value.trim(),
          );
          host.setCodeTabDirty?.(selectedProject, selectedQuery, dirty);
          syncActionDisabled();
        }
      },
      onApply: () => {
        void applyCurrentQueryDraft(actionCtx);
      },
      onDiscard: () => {
        if (busy || !selectedProject || !selectedQuery) return;
        const proj = selectedProject;
        const qName = selectedQuery;
        host.store.clearDraft(proj, qName);
        host.setCodeTabDirty?.(proj, qName, false);
        const q = currentQueryItem();
        if (q) {
          host.syncOpenCodeModel(proj, qName, q.formula);
        }
        loadSelectedIntoEditor(false);
        updateTreeRowBadgesInPlace();
        setStatus(uiT("ui.vbide.pq.status.reverted", { name: qName }));
      },
      onFormat: formatActiveFormula,
      onRefreshQuery: () => refreshSelectedQuery(actionCtx),
      onOpenCodeTab: () => {
        if (!selectedProject || !selectedQuery) return;
        const line = editor?.getPosition()?.lineNumber ?? 1;
        const proj = selectedProject;
        const qName = selectedQuery;
        // Flush any pending debounced edit and sync all dirty drafts into open Code View models
        // before dismissing the modal so the Code Tab sees the exact latest text.
        flushPendingEditSync();
        for (const item of host.store.listDirtyDrafts()) {
          host.syncOpenCodeModel(item.project, item.queryName, item.draft.formula);
          host.setCodeTabDirty?.(item.project, item.queryName, true);
        }
        modal?.forceDismiss();
        host.openInCodeTab(proj, qName, line);
      },
      onSelectInspectorTab: (tab) => {
        inspectorTab = tab;
        renderInspector();
      },
    });

    abortSplitterDrag = installPreviewSplitter({
      previewSplitter: dom.previewSplitterEl,
      main: dom.main,
      getPreviewPane: () => previewPane,
      layoutEditor: () => editor?.layout(),
    });
    wireQueryTreeKeyboardNav(dom.treeContainer);

    disposeResizeHandles = installModalResizeHandles({
      card,
      head: dom.head,
      isMaximized: () => modalMaximized,
      isOpen: () => modal !== null,
      onSavedSize: (size) => {
        savedModalSize = size;
      },
      onSyncLayout: syncInspectorLayout,
      layoutEditor: () => editor?.layout(),
    }).dispose;

    applyModalGeometry();

    // Mount Monaco editor with full M IntelliSense
    const settings = currentSettings();
    editor = monaco.editor.create(dom.editorHost, {
      model: null,
      language: POWER_QUERY_LANGUAGE_ID,
      theme: effectiveTheme(settings.theme),
      automaticLayout: true,
      fontFamily: editorFontFamilyCss(settings),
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
      hover: editorHoverOptions(settings.hoverPopup, "design", 180),
      fixedOverflowWidgets: true,
      ...highlightOccurrencesOptions(settings.highlightOccurrences),
    });

    unsubSettings = onSettingsApplied((next) => {
      if (!editor) {
        return;
      }
      editor.updateOptions({
        fontFamily: editorFontFamilyCss(next),
        fontSize: editorFontPixels(next),
        tabSize: next.formatIndentSize,
        hover: editorHoverOptions(next.hoverPopup, "design", 180),
        ...highlightOccurrencesOptions(next.highlightOccurrences),
      });
      syncHighlightOccurrences(editor, next.highlightOccurrences);
    });

    // Scope modal shortcuts to this editor instance via a context key and dispose them on close
    // so they never hijack Ctrl+S / Ctrl+Enter / Ctrl+Shift+F in other Monaco editors.
    editor.createContextKey("xlidePqModalEditor", true);
    editorActionDisposables.push(
      editor.addAction({
        id: "xlide.pqModal.apply",
        label: uiT("ui.vbide.pq.action.apply"),
        keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS],
        precondition: "xlidePqModalEditor",
        run: () => {
          if (
            !busy &&
            selectedProject &&
            selectedQuery &&
            host.store.isDirty(selectedProject, selectedQuery)
          ) {
            void applyCurrentQueryDraft(actionCtx);
          }
        },
      }),
      editor.addAction({
        id: "xlide.pqModal.preview",
        label: uiT("ui.vbide.pq.action.preview"),
        keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.Enter],
        precondition: "xlidePqModalEditor",
        run: () => {
          void previewPane?.triggerPreview();
        },
      }),
      editor.addAction({
        id: "xlide.pqModal.format",
        label: uiT("ui.vbide.pq.action.format"),
        keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyF],
        precondition: "xlidePqModalEditor",
        run: () => {
          formatActiveFormula();
        },
      }),
    );

    editor.onDidChangeModelContent(() => {
      if (suppressEditorSync || !model || !selectedProject || !selectedQuery) return;
      const proj = selectedProject;
      const qName = selectedQuery;
      const value = model.getValue();
      const dirty = host.store.setDraft(
        proj,
        qName,
        value,
        dom?.descInput.value,
        dom?.nameInput.value.trim(),
      );
      host.setCodeTabDirty?.(proj, qName, dirty);
      syncActionDisabled();
      previewPane?.refreshStaleIndicator(true);
      if (editTimer !== undefined) clearTimeout(editTimer);
      editTimer = setTimeout(() => {
        editTimer = undefined;
        if (!modal || !model || selectedProject !== proj || selectedQuery !== qName) return;
        const text = model.getValue();
        host.syncOpenCodeModel(proj, qName, text);
        // Never wipe in-progress Load Destination form inputs while typing in the editor.
        if (!(inspectorTab === "lineage" && dom?.inspectorBody.contains(document.activeElement))) {
          const prevScroll = dom?.inspectorBody.scrollTop ?? 0;
          renderInspector();
          if (dom) dom.inspectorBody.scrollTop = prevScroll;
        }
      }, 150);
    });

    editor.onDidChangeCursorPosition(() => {
      if (inspectorTab === "steps") {
        highlightActiveStepRow();
      }
    });

    syncWorkbooksDropdown();
    renderTree();
    unsubLanguage = onDidChangeUiLanguage(() => {
      dom?.retranslate();
      if (dom) {
        dom.inspectorToggleEl.title = inspectorOpen
          ? uiT("ui.vbide.pq.modal.hideInspector")
          : uiT("ui.vbide.pq.modal.showInspector");
        dom.maximizeBtnEl.title = modalMaximized
          ? uiT("ui.vbide.pq.modal.restoreWindow")
          : uiT("ui.vbide.pq.modal.maximizeWindow");
      }
      syncWorkbooksDropdown();
      renderTree();
      renderDiagnosticsBar();
      renderInspector();
      previewPane?.retranslate(previewMaximized);
      syncActionDisabled();
    });
    loadSelectedIntoEditor(true);

    // Set initial accessible focus inside the modal
    if (selectedQuery && editor) {
      editor.focus();
    } else {
      dom.searchInput.focus();
    }

    unsubPreview = host.store.onPreviewChanged(() => {
      if (modal) {
        previewPane?.refreshStaleIndicator();
      }
    });

    unsubStore = host.store.onChanged((reason) => {
      if (!modal || suppressStoreSync) return;
      if (reason === "draft" || reason === "diagnostics") {
        // Lightweight in-place update: never wipe the tree DOM or reset Lineage/Load inputs on every keystroke!
        updateTreeRowBadgesInPlace();
        syncActionDisabled();
        if (reason === "diagnostics") {
          renderDiagnosticsBar();
        }
        return;
      }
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
          setStatus(uiT("ui.vbide.pq.changedInExcelConflict", { name: q.name }), true);
        }
      } else {
        // Refresh metadata pills (load target, refresh date, group) without resetting editor or active form inputs
        if (wb && q && dom) {
          const groupName = q.groupId ? wb.groups.find((g) => g.id === q.groupId)?.name : undefined;
          dom.metaGroupEl.textContent = groupName
            ? uiT("ui.vbide.pq.modal.groupLabel", { name: groupName })
            : uiT("ui.vbide.pq.modal.ungrouped");
          dom.metaGroupEl.hidden = false;
          dom.metaLoadEl.textContent = loadTargetLabel(q.connection);
          dom.metaLoadEl.hidden = false;
          dom.metaRefreshedEl.textContent = q.connection.refreshDate
            ? uiT("ui.vbide.pq.modal.refreshedAt", { date: q.connection.refreshDate })
            : "";
          dom.metaRefreshedEl.hidden = !q.connection.refreshDate;
          const activeInInspector = dom.inspectorBody.contains(document.activeElement);
          if (inspectorTab === "lineage" && !activeInInspector) renderInspector();
        }
      }
      renderTree();
      syncActionDisabled();
    });

    // Fetch fresh Excel state on open while preserving any explicit pre-hydration target!
    void host
      .refreshList()
      .then(() => {
        if (!modal || openSeq !== myOpenSeq) return;
        const prevProject = selectedProject;
        const prevQuery = selectedQuery;
        syncWorkbooksDropdown();
        if (pendingOpenTarget) {
          const targetWb = pendingOpenTarget.project
            ? host.store.findWorkbook(pendingOpenTarget.project)
            : currentWorkbook();
          if (targetWb) {
            selectedProject = targetWb.display;
            if (dom) dom.wbSelect.value = targetWb.display;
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
        if (
          selectedProject !== prevProject ||
          selectedQuery !== prevQuery ||
          (!model && Boolean(selectedQuery))
        ) {
          loadSelectedIntoEditor(true);
        }
      })
      .catch((err) => {
        if (modal && openSeq === myOpenSeq) {
          setStatus(err instanceof Error ? err.message : String(err), true);
        }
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
    renameProject: (oldProject, newProject) => {
      const oldLow = oldProject.trim().toLowerCase();
      const nextTrimmed = newProject.trim();
      const nextLow = nextTrimmed.toLowerCase();
      if (!oldLow || !nextLow || oldLow === nextLow) {
        return;
      }
      if (selectedProject.toLowerCase() === oldLow) {
        selectedProject = nextTrimmed;
      }
      const prefix = `${oldLow}\0`;
      if (lastLoadedQueryKey.startsWith(prefix)) {
        lastLoadedQueryKey = `${nextLow}\0${lastLoadedQueryKey.slice(prefix.length)}`;
      }
      if (pendingOpenTarget?.project && pendingOpenTarget.project.toLowerCase() === oldLow) {
        pendingOpenTarget = { ...pendingOpenTarget, project: nextTrimmed };
      }
      if (modal) {
        syncWorkbooksDropdown();
        renderTree();
        syncActionDisabled();
      }
    },
    applyCurrent: () => applyCurrentQueryDraft(actionCtx),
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
