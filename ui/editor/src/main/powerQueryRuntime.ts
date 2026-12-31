import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import {
  POWER_QUERY_FACE,
  isPowerQueryFace,
  namesTheSameProject,
  type DocumentId,
  type DocumentStore,
} from "../documents.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { uiT } from "../i18n.js";
import { applyPowerQueryMarkers } from "../powerquery/mLanguage.js";
import {
  computeRelatedQueryRewrites,
  computeWorkbookLineage,
  rewriteQueryReferences,
} from "../powerquery/mLineage.js";
import {
  adaptUpstreamPqDiagnostics,
  type UpstreamPqDiagnostic,
  type UpstreamPqGraphCycle,
} from "../powerquery/pqDiagnosticsProvider.js";
import { createPowerQueryModal, type PowerQueryLoadPayload } from "../powerquery/pqmodal.js";
import type { PreviewRequestOptions } from "../powerquery/pqpreview.js";
import {
  PowerQueryStore,
  type PowerQueryListReply,
  type PowerQueryMutationReply,
  type PowerQueryPreviewReply,
} from "../powerquery/pqStore.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import {
  buildPowerQueryQuickFixes,
  buildPowerQueryQuickOpenEntries,
  createPowerQueryDevSurfaceAdapter,
  reanalyzePowerQueriesForLanguage,
  registerPowerQueryGlobalsAndCallbacks,
  toExplorerOutline,
  type PowerQueryDevSurfaceAdapter,
  type PowerQueryQuickOpenEntry,
} from "./powerQueryIntegrations.js";

export { toExplorerOutline };

export interface PowerQueryRuntimeDeps {
  bridge: EditorBridge;
  documents: DocumentStore;
  pqContextRefreshers: Set<() => void>;
  getWorkspace: () => Workspace | undefined;
  getShell: () => Shell | undefined;
  refreshOutlineNow: (force?: boolean) => void;
  scheduleOutlineRefresh: () => void;
}

export interface PowerQueryRuntime {
  store: PowerQueryStore;
  modal: ReturnType<typeof createPowerQueryModal>;
  isSuppressingCodeEcho(): boolean;
  clearDiagTimer(project: string, queryName: string): void;
  pushFindingsToShell(): void;
  analyzeWithEngine(project: string, queryName: string, formula: string): void;
  scheduleAnalyzeDebounced(
    canonProj: string,
    queryName: string,
    resolveFormula: () => string | null,
    refreshOutline?: boolean,
  ): void;
  analyzeWorkbookWithEngine(snap: PowerQueryListReply): void;
  refreshList(): Promise<void>;
  createQuery(
    project: string,
    name: string,
    formula: string,
    description: string,
  ): Promise<PowerQueryMutationReply>;
  updateQuery(
    project: string,
    queryName: string,
    payload: {
      formula?: string;
      description?: string;
      newName?: string;
      relatedUpdates?: { name: string; formula: string }[];
    },
  ): Promise<PowerQueryMutationReply>;
  deleteQuery(
    project: string,
    queryName: string,
    deleteConnection: boolean,
  ): Promise<PowerQueryMutationReply>;
  refreshQuery(project: string, queryName: string): Promise<PowerQueryMutationReply>;
  refreshAll(project: string): Promise<PowerQueryMutationReply>;
  refreshWithNotice(project: string, queryName?: string): Promise<void>;
  loadQuery(
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ): Promise<PowerQueryMutationReply>;
  previewQuery(
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ): Promise<PowerQueryPreviewReply>;
  syncOpenCodeModel(
    project: string,
    queryName: string,
    formula: string,
    skipAnalyze?: boolean,
  ): void;
  discardDraft(project: string, queryName: string): void;
  ensureModel(id: DocumentId): monaco.editor.ITextModel | null;
  applyPendingJumpIfActive(
    id: DocumentId | null | undefined,
    editor: monaco.editor.IStandaloneCodeEditor,
  ): void;
  openCodeTab(project: string, queryName: string, line?: number, column?: number): void;
  applyTabDraft(project: string, queryName: string, thenSaveWorkbook: boolean): Promise<boolean>;
  handleTabClose(id: DocumentId, action?: string): boolean;
  getQuickFixes(
    module: string,
    project: string | null,
    line: number,
    column: number,
  ): { title: string; run: () => void }[];
  wireBridgeAndFocusHandlers(): void;
  renameProject(oldProject: string, newProject: string): void;
  reanalyzeOnLanguageChange(): void;
  buildQuickOpenEntries(
    pqOpenRank: Map<string, { rank: number; active: boolean }>,
  ): PowerQueryQuickOpenEntry[];
  devSurfaceAdapter(): PowerQueryDevSurfaceAdapter;
}

export function createPowerQueryRuntime(deps: PowerQueryRuntimeDeps): PowerQueryRuntime {
  const {
    bridge,
    documents,
    pqContextRefreshers,
    getWorkspace,
    getShell,
    refreshOutlineNow,
    scheduleOutlineRefresh,
  } = deps;

  const pqStore = new PowerQueryStore();
  const pqDiagTimers = new Map<string, ReturnType<typeof setTimeout>>();
  const pqEngineQuerySeq = new Map<string, number>();
  const pqWatchedDispose = new WeakSet<monaco.editor.ITextModel>();
  const pqModelLastId = new WeakMap<
    monaco.editor.ITextModel,
    { project: string; module: string }
  >();
  let pqRefreshSeq = 0;
  let pqEngineBatchSeq = 0;
  let lastPqBadgeKey = "";
  let suppressPqCodeEcho = false;
  let pendingPqJump: { project: string; queryName: string; line: number; column: number } | null =
    null;

  const bumpPqEngineQuerySeq = (key: string): number => {
    if (pqEngineQuerySeq.size >= 512 && !pqEngineQuerySeq.has(key)) {
      const oldest = pqEngineQuerySeq.keys().next().value;
      if (oldest !== undefined) pqEngineQuerySeq.delete(oldest);
    }
    const seq = (pqEngineQuerySeq.get(key) ?? 0) + 1;
    pqEngineQuerySeq.set(key, seq);
    return seq;
  };

  const clearDiagTimer = (project: string, queryName: string): void => {
    const canonProj = pqStore.canonicalProject(project);
    const timerKey = `${canonProj.toLowerCase()}\0${queryName.toLowerCase()}`;
    const prev = pqDiagTimers.get(timerKey);
    if (prev !== undefined) {
      clearTimeout(prev);
      pqDiagTimers.delete(timerKey);
    }
    // Invalidate any in-flight engine analysis for this query so stale responses cannot resurrect findings.
    bumpPqEngineQuerySeq(timerKey);
  };

  const pushFindingsToShell = (): void => {
    const all = pqStore.allDiagnostics();
    getShell()?.setPowerQueryFindings(
      all.map(({ project, queryName, diagnostic }) => ({
        project,
        module: queryName,
        face: POWER_QUERY_FACE,
        line: diagnostic.startLine,
        column: diagnostic.startColumn,
        severity: diagnostic.severity,
        code: diagnostic.code,
        message: diagnostic.message,
      })),
    );
    const counts = new Map<string, number>();
    for (const item of all) {
      const k = `${item.project.toLowerCase()}\0${item.queryName.toLowerCase()}`;
      counts.set(k, (counts.get(k) ?? 0) + 1);
    }
    const badgeKey = [...counts.entries()]
      .sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))
      .map(([k, v]) => `${k}=${v}`)
      .join("|");
    if (badgeKey !== lastPqBadgeKey) {
      lastPqBadgeKey = badgeKey;
      getWorkspace()?.redrawTabs();
    }
  };

  const applyTextMinimal = (model: monaco.editor.ITextModel, nextText: string): void => {
    if (model.getValue() === nextText) return;
    suppressPqCodeEcho = true;
    try {
      model.pushStackElement();
      model.pushEditOperations(
        [],
        [{ range: model.getFullModelRange(), text: nextText }],
        () => null,
      );
      model.pushStackElement();
    } finally {
      suppressPqCodeEcho = false;
    }
  };

  const syncPowerQueryAvailable = (): void => {
    getShell()?.setPowerQueryAvailable(pqStore.isSupported());
    pqContextRefreshers.forEach((refresh) => refresh());
  };

  const syncCleanOpenPqModelsFromSnapshot = (snap: PowerQueryListReply): void => {
    let activePqUpdated = false;
    const workspace = getWorkspace();
    const activeDoc = workspace?.activeDocument();
    const existingKeys = new Set<string>();
    for (const wb of snap.workbooks) {
      for (const q of wb.queries) {
        existingKeys.add(`${wb.display.toLowerCase()}\0${q.name.toLowerCase()}`);
        const m = documents.get(q.name, wb.display, POWER_QUERY_FACE);
        if (!m) continue;
        const isDirty = pqStore.isDirty(wb.display, q.name);
        if (!isDirty && m.getValue() !== q.formula) {
          applyTextMinimal(m, q.formula);
          if (
            activeDoc &&
            isPowerQueryFace(activeDoc) &&
            activeDoc.module.toLowerCase() === q.name.toLowerCase() &&
            (!activeDoc.project || namesTheSameProject(activeDoc.project, wb.display))
          ) {
            activePqUpdated = true;
          }
        }
        // Apply current upstream diagnostics as Monaco markers on open PQ tabs.
        applyPowerQueryMarkers(m, pqStore.getDiagnostics(wb.display, q.name));
      }
    }

    // Close open Power Query tabs whose query was deleted externally in Excel.
    if (snap.ok && snap.supported && workspace) {
      for (const group of workspace.snapshot().groups) {
        for (const tab of group.tabs) {
          if (!isPowerQueryFace(tab)) continue;
          const proj = pqStore.canonicalProject(tab.project ?? "");
          const key = `${proj.toLowerCase()}\0${tab.module.toLowerCase()}`;
          if (!existingKeys.has(key)) {
            if (proj) {
              clearDiagTimer(proj, tab.module);
              pqStore.clearDraft(proj, tab.module);
            }
            if (
              pendingPqJump &&
              pendingPqJump.queryName.toLowerCase() === tab.module.toLowerCase() &&
              (!tab.project || namesTheSameProject(tab.project, pendingPqJump.project))
            ) {
              pendingPqJump = null;
            }
            bridge.closeModule(tab.module, tab.project ?? undefined, "discard", POWER_QUERY_FACE);
          }
        }
      }
    }

    pushFindingsToShell();
    if (activePqUpdated) {
      refreshOutlineNow(false);
    }
  };

  const analyzeWithEngine = (project: string, queryName: string, formula: string): void => {
    const canonProj = pqStore.canonicalProject(project);
    if (!canonProj) return;
    const key = `${canonProj.toLowerCase()}\0${queryName.toLowerCase()}`;
    const pendingTimer = pqDiagTimers.get(key);
    if (pendingTimer !== undefined) {
      clearTimeout(pendingTimer);
      pqDiagTimers.delete(key);
    }
    const seq = bumpPqEngineQuerySeq(key);

    // Build the workbook dependency graph in O(Q) from cached external refs so single-query edits
    // preserve cross-query cycles without re-running full-workbook cycle DFS on every keystroke.
    const wb = pqStore.findWorkbook(canonProj);
    let graph: { name: string; dependencies: string[] }[] | undefined;
    if (wb && wb.queries.length > 0) {
      const lowerName = queryName.toLowerCase();
      const canonByLower = new Map<string, string>();
      for (const q of wb.queries) {
        canonByLower.set(q.name.toLowerCase(), q.name);
      }
      graph = wb.queries.map((q) => {
        const effectiveFormula =
          q.name.toLowerCase() === lowerName
            ? formula
            : pqStore.getEffectiveFormula(wb.display, q.name);
        const deps = new Set<string>();
        for (const ref of pqStore.getExternalRefs(wb.display, q.name, effectiveFormula)) {
          const target = canonByLower.get(ref.toLowerCase());
          if (target !== undefined) {
            deps.add(target);
          }
        }
        return { name: q.name, dependencies: [...deps] };
      });
    }

    void bridge
      .requestPowerQuery(
        { action: "engineAnalyze" },
        JSON.stringify(graph ? { formula, graph } : { formula }),
      )
      .then((raw) => {
        if (pqEngineQuerySeq.get(key) !== seq) return;
        if (!pqStore.findQuery(canonProj, queryName)) return;
        const upstream = Array.isArray(raw?.diagnostics)
          ? (raw.diagnostics as UpstreamPqDiagnostic[])
          : null;
        if (!upstream) return;
        const cycles = Array.isArray(raw?.cycles) ? (raw.cycles as UpstreamPqGraphCycle[]) : [];
        const adapted = adaptUpstreamPqDiagnostics(formula, upstream, cycles, queryName);
        pqStore.setDiagnostics(canonProj, queryName, adapted, formula);
        const existing = documents.get(queryName, canonProj, POWER_QUERY_FACE);
        if (existing && !existing.isDisposed() && existing.getValue() === formula) {
          applyPowerQueryMarkers(existing, adapted);
        }
        pushFindingsToShell();
      });
  };

  const scheduleAnalyzeDebounced = (
    canonProj: string,
    queryName: string,
    resolveFormula: () => string | null,
    refreshOutline = false,
  ): void => {
    const timerKey = `${canonProj.toLowerCase()}\0${queryName.toLowerCase()}`;
    const prevTimer = pqDiagTimers.get(timerKey);
    if (prevTimer !== undefined) {
      clearTimeout(prevTimer);
    }
    bumpPqEngineQuerySeq(timerKey);
    pqDiagTimers.set(
      timerKey,
      setTimeout(() => {
        pqDiagTimers.delete(timerKey);
        const nextFormula = resolveFormula();
        if (nextFormula === null) return;
        analyzeWithEngine(canonProj, queryName, nextFormula);
        if (refreshOutline) {
          scheduleOutlineRefresh();
        }
      }, 180),
    );
  };

  const analyzeWorkbookWithEngine = (snap: PowerQueryListReply): void => {
    if (!snap.ok || !snap.supported || snap.workbooks.length === 0) return;
    const batchSeq = ++pqEngineBatchSeq;
    for (const wb of snap.workbooks) {
      if (wb.queries.length === 0) continue;
      const queries = wb.queries.map((q) => ({
        name: q.name,
        formula: pqStore.getEffectiveFormula(wb.display, q.name),
      }));
      const seqSnapshot = new Map<string, number>();
      for (const item of queries) {
        const key = `${wb.display.toLowerCase()}\0${item.name.toLowerCase()}`;
        seqSnapshot.set(key, pqEngineQuerySeq.get(key) ?? 0);
      }
      const lineage = computeWorkbookLineage(queries);
      const graph = queries.map((q) => ({
        name: q.name,
        dependencies: [...(lineage.get(q.name)?.upstream ?? [])],
      }));
      void bridge
        .requestPowerQuery({ action: "engineAnalyze" }, JSON.stringify({ queries, graph }))
        .then((raw) => {
          if (batchSeq !== pqEngineBatchSeq) return;
          const byQuery = raw?.byQuery as Record<string, UpstreamPqDiagnostic[]> | undefined;
          if (!byQuery || typeof byQuery !== "object") return;
          const cycles = Array.isArray(raw?.cycles) ? (raw.cycles as UpstreamPqGraphCycle[]) : [];
          for (const item of queries) {
            const key = `${wb.display.toLowerCase()}\0${item.name.toLowerCase()}`;
            if ((pqEngineQuerySeq.get(key) ?? 0) !== seqSnapshot.get(key)) continue;
            if (!pqStore.findQuery(wb.display, item.name)) continue;
            const upstream = Array.isArray(byQuery[item.name]) ? byQuery[item.name]! : [];
            const adapted = adaptUpstreamPqDiagnostics(item.formula, upstream, cycles, item.name);
            pqStore.setDiagnostics(wb.display, item.name, adapted, item.formula);
            const existing = documents.get(item.name, wb.display, POWER_QUERY_FACE);
            if (existing && !existing.isDisposed() && existing.getValue() === item.formula) {
              applyPowerQueryMarkers(existing, adapted);
            }
          }
          pushFindingsToShell();
        });
    }
  };

  const refreshList = async (): Promise<void> => {
    const seq = ++pqRefreshSeq;
    const raw = await bridge.requestPowerQuery({ action: "list" });
    if (seq !== pqRefreshSeq) return;
    const reply = raw as unknown as PowerQueryListReply;
    if (reply && typeof reply.ok === "boolean" && Array.isArray(reply.workbooks)) {
      pqStore.setSnapshot(reply);
      syncPowerQueryAvailable();
      syncCleanOpenPqModelsFromSnapshot(reply);
      analyzeWorkbookWithEngine(reply);
    }
  };

  const applyMutationReply = (raw: Record<string, unknown>): PowerQueryMutationReply => {
    const reply = raw as unknown as PowerQueryMutationReply;
    if (reply?.state && Array.isArray(reply.state.workbooks)) {
      pqStore.setSnapshot(reply.state);
      syncPowerQueryAvailable();
      syncCleanOpenPqModelsFromSnapshot(reply.state);
      analyzeWorkbookWithEngine(reply.state);
    }
    return (
      reply ?? {
        ok: false,
        action: "unknown",
        refusal: uiT("ui.vbide.host.pq.unexpectedResponse"),
      }
    );
  };

  const createQuery = async (
    project: string,
    name: string,
    formula: string,
    description: string,
  ): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      { action: "create", project },
      JSON.stringify({ name, formula, description }),
    );
    return applyMutationReply(raw);
  };

  const updateQuery = async (
    project: string,
    queryName: string,
    payload: {
      formula?: string;
      description?: string;
      newName?: string;
      relatedUpdates?: { name: string; formula: string }[];
    },
  ): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      { action: "update", project, name: queryName },
      JSON.stringify({ name: queryName, ...payload }),
    );
    return applyMutationReply(raw);
  };

  const deleteQuery = async (
    project: string,
    queryName: string,
    deleteConnection: boolean,
  ): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      {
        action: "delete",
        project,
        name: queryName,
        deleteConnection: deleteConnection ? "1" : "0",
      },
      JSON.stringify({ name: queryName, deleteConnection }),
    );
    const reply = applyMutationReply(raw);
    if (reply.ok) {
      const canonProj = pqStore.canonicalProject(project);
      clearDiagTimer(canonProj, queryName);
      pqStore.clearDraft(canonProj, queryName);
      if (
        pendingPqJump &&
        pendingPqJump.queryName.toLowerCase() === queryName.toLowerCase() &&
        namesTheSameProject(pendingPqJump.project, canonProj)
      ) {
        pendingPqJump = null;
      }
      pushFindingsToShell();
    }
    return reply;
  };

  const refreshQuery = async (
    project: string,
    queryName: string,
  ): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery({ action: "refresh", project, name: queryName });
    const reply = applyMutationReply(raw);
    if (reply.ok) pqStore.invalidatePreview(project, queryName);
    return reply;
  };

  const refreshAll = async (project: string): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery({ action: "refreshAll", project });
    const reply = applyMutationReply(raw);
    if (reply.ok) pqStore.invalidatePreview(project);
    return reply;
  };

  const refreshWithNotice = async (project: string, queryName?: string): Promise<void> => {
    const shell = getShell();
    if (queryName !== undefined) {
      shell?.notify(uiT("ui.vbide.pq.refreshingQuery", { name: queryName }));
      const reply = await refreshQuery(project, queryName);
      getShell()?.notify(
        reply.ok
          ? reply.detail
            ? localizeHostMessage(reply.detail, uiT)
            : uiT("ui.vbide.pq.refreshedQuery", { name: queryName })
          : reply.refusal
            ? localizeHostMessage(reply.refusal, uiT)
            : uiT("ui.vbide.pq.refreshFailed"),
      );
      return;
    }
    shell?.notify(uiT("ui.vbide.pq.refreshingAll", { project }));
    const reply = await refreshAll(project);
    getShell()?.notify(
      reply.ok
        ? reply.detail
          ? localizeHostMessage(reply.detail, uiT)
          : uiT("ui.vbide.pq.refreshedAll")
        : reply.refusal
          ? localizeHostMessage(reply.refusal, uiT)
          : uiT("ui.vbide.pq.refreshAllFailed"),
    );
  };

  const loadQuery = async (
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      { action: "load", project, name: queryName, target: payload.target },
      JSON.stringify({ name: queryName, ...payload }),
    );
    const reply = applyMutationReply(raw);
    if (reply.ok) pqStore.invalidatePreview(project, queryName);
    return reply;
  };

  const previewQuery = async (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ): Promise<PowerQueryPreviewReply> => {
    const raw = await bridge.requestPowerQuery(
      {
        action: "preview",
        project,
        name: queryName,
        mode: opts.mode,
        maxRows: opts.maxRows,
        ...(opts.step ? { step: opts.step } : {}),
      },
      JSON.stringify({
        name: queryName,
        mode: opts.mode,
        maxRows: opts.maxRows,
        ...(opts.step ? { step: opts.step } : {}),
        ...(opts.formula !== undefined ? { formula: opts.formula } : {}),
        ...(opts.drillPath.length > 0 ? { drillPath: opts.drillPath } : {}),
      }),
    );
    return raw as unknown as PowerQueryPreviewReply;
  };

  const syncOpenCodeModel = (
    project: string,
    queryName: string,
    formula: string,
    skipAnalyze = false,
  ): void => {
    const canonProj = pqStore.canonicalProject(project);
    const existing = documents.get(queryName, canonProj, POWER_QUERY_FACE);
    const workspace = getWorkspace();
    if (existing) {
      const changed = existing.getValue() !== formula;
      if (changed) {
        applyTextMinimal(existing, formula);
      }
      applyPowerQueryMarkers(existing, pqStore.getDiagnostics(canonProj, queryName));
      if (!skipAnalyze) {
        if (changed) {
          scheduleAnalyzeDebounced(canonProj, queryName, () =>
            existing.isDisposed() ? null : existing.getValue(),
          );
        } else {
          analyzeWithEngine(canonProj, queryName, formula);
        }
      }
      const activeDoc = workspace?.activeDocument();
      if (
        activeDoc &&
        isPowerQueryFace(activeDoc) &&
        activeDoc.module.toLowerCase() === queryName.toLowerCase() &&
        (!activeDoc.project || namesTheSameProject(activeDoc.project, canonProj))
      ) {
        refreshOutlineNow(false);
      }
    } else if (!skipAnalyze) {
      analyzeWithEngine(canonProj, queryName, formula);
    }
    const dirty = pqStore.isDirty(canonProj, queryName);
    workspace?.setFaceDirty(
      { module: queryName, project: canonProj, face: POWER_QUERY_FACE },
      dirty,
    );
  };

  const discardDraft = (project: string, queryName: string): void => {
    const canonProj = pqStore.canonicalProject(project);
    const found = pqStore.findQuery(canonProj, queryName);
    if (!found) return;
    if (!pqStore.isDirty(canonProj, queryName)) {
      getShell()?.notify(uiT("ui.vbide.pq.noUnappliedChanges", { name: queryName }));
      return;
    }
    clearDiagTimer(canonProj, queryName);
    pqStore.clearDraft(canonProj, queryName);
    syncOpenCodeModel(canonProj, queryName, found.query.formula);
    getShell()?.notify(uiT("ui.vbide.pq.discardedChanges", { name: queryName }));
  };

  const ensureModel = (id: DocumentId): monaco.editor.ITextModel | null => {
    if (!isPowerQueryFace(id)) return null;
    const project = pqStore.canonicalProject(
      id.project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "",
    );
    const formula = pqStore.getEffectiveFormula(project, id.module);
    const model = documents.openPowerQuery(id.module, project || id.project, formula);
    if (project) {
      pqModelLastId.set(model, { project, module: id.module });
    }
    if (!pqWatchedDispose.has(model)) {
      pqWatchedDispose.add(model);
      model.onWillDispose(() => {
        const currentId = documents.idOf(model) ?? pqModelLastId.get(model);
        const currentProj = pqStore.canonicalProject(currentId?.project ?? "");
        if (currentId && currentProj) {
          clearDiagTimer(currentProj, currentId.module);
        }
      });
    }
    if (project) {
      const existingDiags = pqStore.getDiagnostics(project, id.module);
      applyPowerQueryMarkers(model, existingDiags);
      if (existingDiags.length === 0 || pqStore.isDirty(project, id.module)) {
        analyzeWithEngine(project, id.module, formula);
      }
      getWorkspace()?.setFaceDirty(id, pqStore.isDirty(project, id.module));
      pushFindingsToShell();
    }
    return model;
  };

  const applyPendingJumpIfActive = (
    id: DocumentId | null | undefined,
    editor: monaco.editor.IStandaloneCodeEditor,
  ): void => {
    if (!pendingPqJump || !id || !isPowerQueryFace(id)) return;
    if (
      id.module.toLowerCase() === pendingPqJump.queryName.toLowerCase() &&
      (!id.project || namesTheSameProject(id.project, pendingPqJump.project))
    ) {
      const { line, column } = pendingPqJump;
      pendingPqJump = null;
      editor.revealLineInCenter(line);
      editor.setPosition({ lineNumber: line, column: Math.max(1, column) });
      editor.focus();
    }
  };

  const openCodeTab = (project: string, queryName: string, line?: number, column = 1): void => {
    const canonProj = pqStore.canonicalProject(project);
    const id: DocumentId = { module: queryName, project: canonProj, face: POWER_QUERY_FACE };
    ensureModel(id);

    const workspace = getWorkspace();
    const active = workspace?.activeDocument();
    if (
      active &&
      isPowerQueryFace(active) &&
      active.module.toLowerCase() === queryName.toLowerCase() &&
      (!active.project || namesTheSameProject(active.project, canonProj))
    ) {
      if (line && line > 0 && workspace) {
        const ed = workspace.activeEditor();
        ed.revealLineInCenter(line);
        ed.setPosition({ lineNumber: line, column: Math.max(1, column) });
        ed.focus();
      }
      return;
    }

    pendingPqJump = line && line > 0 ? { project: canonProj, queryName, line, column } : null;
    void bridge
      .requestPowerQuery({ action: "open", project: canonProj, name: queryName })
      .then((raw) => {
        const reply = raw as { ok?: boolean; refusal?: string };
        if (reply && reply.ok === false) {
          if (
            pendingPqJump &&
            pendingPqJump.queryName.toLowerCase() === queryName.toLowerCase() &&
            namesTheSameProject(pendingPqJump.project, canonProj)
          ) {
            pendingPqJump = null;
          }
          if (reply.refusal) {
            getShell()?.notify(localizeHostMessage(reply.refusal, uiT));
          }
          return;
        }
        const ws = getWorkspace();
        if (ws) {
          applyPendingJumpIfActive(ws.activeDocument(), ws.activeEditor());
        }
      });
  };

  let pqApplyQueue: Promise<unknown> = Promise.resolve();
  const serializePqApply = <T>(work: () => Promise<T>): Promise<T> => {
    const next = pqApplyQueue.then(work, work);
    pqApplyQueue = next.catch(() => undefined);
    return next;
  };

  const applyTabDraft = (
    project: string,
    queryName: string,
    thenSaveWorkbook: boolean,
  ): Promise<boolean> =>
    serializePqApply(async () => {
      const canonProj = pqStore.canonicalProject(project);
      const model = documents.get(queryName, canonProj, POWER_QUERY_FACE);
      const hadOpenTab = model !== null;
      const formula = model ? model.getValue() : pqStore.getEffectiveFormula(canonProj, queryName);
      const draft = pqStore.getDraft(canonProj, queryName);
      const requestedName = draft?.name?.trim();
      const isRename = Boolean(requestedName && requestedName !== queryName);

      let relatedUpdates: { name: string; formula: string }[] | undefined;
      if (isRename && requestedName) {
        const wb = pqStore.findWorkbook(canonProj);
        relatedUpdates = computeRelatedQueryRewrites(
          (wb?.queries ?? []).map((other) => ({
            name: other.name,
            formula: pqStore.getEffectiveFormula(canonProj, other.name),
          })),
          queryName,
          requestedName,
        );
      }

      const selfRewritten =
        isRename && requestedName
          ? rewriteQueryReferences(formula, queryName, requestedName)
          : null;
      const finalFormula =
        selfRewritten && selfRewritten.count > 0 ? selfRewritten.formula : formula;

      const reply = await updateQuery(canonProj, queryName, {
        formula: finalFormula,
        ...(draft ? { description: draft.description } : {}),
        ...(isRename && requestedName ? { newName: requestedName } : {}),
        ...(relatedUpdates && relatedUpdates.length > 0 ? { relatedUpdates } : {}),
      });
      if (!reply.ok) {
        getShell()?.notify(
          reply.refusal
            ? localizeHostMessage(reply.refusal, uiT)
            : uiT("ui.vbide.pq.couldNotApply", { name: queryName }),
        );
        return false;
      }

      const targetName = isRename && requestedName ? requestedName : queryName;
      const editedWhileSaving =
        model !== null && !model.isDisposed() && model.getValue() !== formula;

      clearDiagTimer(canonProj, queryName);
      pqStore.clearDraft(canonProj, queryName);
      getWorkspace()?.setFaceDirty(
        { module: queryName, project: canonProj, face: POWER_QUERY_FACE },
        false,
      );
      if (relatedUpdates) {
        for (const dep of relatedUpdates) {
          pqStore.clearDraft(canonProj, dep.name);
          syncOpenCodeModel(canonProj, dep.name, dep.formula);
        }
      }
      if (isRename && requestedName) {
        if (hadOpenTab) {
          openCodeTab(canonProj, requestedName);
        }
        if (editedWhileSaving && model && !model.isDisposed()) {
          const liveFormula = model.getValue();
          const stillDirty = pqStore.setDraft(canonProj, requestedName, liveFormula);
          syncOpenCodeModel(canonProj, requestedName, liveFormula);
          getWorkspace()?.setFaceDirty(
            { module: requestedName, project: canonProj, face: POWER_QUERY_FACE },
            stillDirty,
          );
        } else {
          syncOpenCodeModel(canonProj, requestedName, finalFormula);
        }
      } else if (editedWhileSaving && model && !model.isDisposed()) {
        const liveFormula = model.getValue();
        const stillDirty = pqStore.setDraft(canonProj, targetName, liveFormula);
        getWorkspace()?.setFaceDirty(
          { module: targetName, project: canonProj, face: POWER_QUERY_FACE },
          stillDirty,
        );
        analyzeWithEngine(canonProj, targetName, liveFormula);
      } else {
        syncOpenCodeModel(canonProj, queryName, finalFormula);
      }
      getShell()?.notify(
        reply.detail
          ? localizeHostMessage(reply.detail, uiT)
          : uiT("ui.vbide.pq.appliedNotice", { name: targetName }),
      );
      if (thenSaveWorkbook) {
        bridge.runCommand({ id: "saveOnly", target: "host" });
      }
      return true;
    });

  const pqModal = createPowerQueryModal({
    store: pqStore,
    refreshList,
    createQuery,
    updateQuery,
    deleteQuery,
    refreshQuery,
    refreshAll,
    loadQuery,
    previewQuery,
    openInCodeTab: openCodeTab,
    syncOpenCodeModel,
    setCodeTabDirty: (project, queryName, dirty) => {
      const canonProj = pqStore.canonicalProject(project);
      getWorkspace()?.setFaceDirty(
        { module: queryName, project: canonProj, face: POWER_QUERY_FACE },
        dirty,
      );
    },
    analyzeQuery: (project, queryName, formula) => analyzeWithEngine(project, queryName, formula),
    notifyModalState: (open) => bridge.notifyPowerQueryModalState(open),
  });

  registerPowerQueryGlobalsAndCallbacks({
    pqStore,
    pqModal,
    documents,
    openCodeTab,
  });

  const handleTabClose = (id: DocumentId, action?: string): boolean => {
    if (!isPowerQueryFace(id) || !id.project) {
      return false;
    }
    if (
      pendingPqJump &&
      pendingPqJump.queryName.toLowerCase() === id.module.toLowerCase() &&
      namesTheSameProject(pendingPqJump.project, id.project)
    ) {
      pendingPqJump = null;
    }
    if (!pqStore.isDirty(id.project, id.module)) {
      return false;
    }
    if (action === "save") {
      void applyTabDraft(id.project, id.module, false).then((ok) => {
        if (ok) {
          bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
        }
      });
      return true;
    }
    if (action === "discard") {
      clearDiagTimer(id.project, id.module);
      pqStore.clearDraft(id.project, id.module);
      const saved = pqStore.findQuery(id.project, id.module);
      if (saved) {
        analyzeWithEngine(saved.workbook.display, saved.query.name, saved.query.formula);
      }
      pushFindingsToShell();
      bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
      return true;
    }
    const project = id.project;
    getShell()?.confirmClose(
      id.module,
      project,
      async (chosen) => {
        if (chosen === "save") {
          const ok = await applyTabDraft(project, id.module, false);
          if (!ok) return;
        } else {
          clearDiagTimer(project, id.module);
          pqStore.clearDraft(project, id.module);
          const saved = pqStore.findQuery(project, id.module);
          if (saved) {
            analyzeWithEngine(saved.workbook.display, saved.query.name, saved.query.formula);
          }
          pushFindingsToShell();
        }
        bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
      },
      id.face,
    );
    return true;
  };

  const getQuickFixes = (
    module: string,
    project: string | null,
    line: number,
    column: number,
  ): { title: string; run: () => void }[] =>
    buildPowerQueryQuickFixes(
      {
        pqStore,
        documents,
        getWorkspace,
        getShell,
        applyTextMinimal,
        analyzeWithEngine,
        pushFindingsToShell,
      },
      module,
      project,
      line,
      column,
    );

  const wireBridgeAndFocusHandlers = (): void => {
    bridge.powerQueryStamped = (stamp) => {
      if (stamp <= pqStore.getLastStamp()) return;
      void refreshList();
    };

    let lastReportedPqDirty = false;
    pqStore.onChanged((reason) => {
      if (reason !== "draft" && reason !== "snapshot") return;
      const dirty = pqStore.hasAnyDirtyDrafts();
      if (dirty !== lastReportedPqDirty) {
        lastReportedPqDirty = dirty;
        bridge.notifyPowerQueryDirtyState(dirty);
      }
    });

    let pqSaveInFlight = false;
    bridge.powerQueryApplySaveRequested = (_queryName, requestedProject) => {
      if (pqSaveInFlight) {
        return;
      }
      pqSaveInFlight = true;
      void (async () => {
        try {
          const modalProject = pqModal.isOpen() ? pqModal.state().project : null;
          if (pqModal.isOpen()) {
            const modalOk = await pqModal.applyCurrent();
            if (!modalOk) return;
          }
          // Wait for any in-flight Apply button write before inspecting remaining dirty drafts.
          await pqApplyQueue;
          const targetProject =
            modalProject ?? requestedProject ?? getWorkspace()?.activeDocument()?.project ?? null;
          const dirtyDrafts = pqStore
            .listDirtyDrafts()
            .filter((item) => !targetProject || namesTheSameProject(item.project, targetProject));
          for (const item of dirtyDrafts) {
            const ok = await applyTabDraft(item.project, item.queryName, false);
            if (!ok) return;
          }
          bridge.runCommand({
            id: "saveOnly",
            target: "host",
            ...(targetProject ? { project: targetProject } : {}),
          });
        } finally {
          pqSaveInFlight = false;
        }
      })();
    };

    // Pick up external Power Query edits (e.g. from Excel's native Power Query Editor) when VBE regains focus.
    // Defer past the focusing click gesture (250ms) so the refresh never races with a click on a tree item.
    let lastPqFocusRefresh = 0;
    let pqFocusRefreshTimer: ReturnType<typeof setTimeout> | undefined;
    window.addEventListener("focus", () => {
      if (!pqStore.isSupported() || pqModal.isOpen()) return;
      const now = Date.now();
      if (now - lastPqFocusRefresh < 2500) return;
      lastPqFocusRefresh = now;
      clearTimeout(pqFocusRefreshTimer);
      pqFocusRefreshTimer = setTimeout(() => {
        if (!pqStore.isSupported() || pqModal.isOpen()) return;
        void refreshList();
      }, 250);
    });

    bridge.onEngineReady = () => {
      if (pqStore.isSupported()) {
        analyzeWorkbookWithEngine(pqStore.getSnapshot());
      }
    };

    bridge.onPowerQueryTextChanged = (queryName, project, model) => {
      if (suppressPqCodeEcho) return;
      const proj = pqStore.canonicalProject(
        project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "",
      );
      if (!proj) return;
      const dirty = pqStore.setDraft(proj, queryName, model.getValue());
      getWorkspace()?.setFaceDirty(
        { module: queryName, project: proj, face: POWER_QUERY_FACE },
        dirty,
      );
      scheduleAnalyzeDebounced(
        proj,
        queryName,
        () => (model.isDisposed() ? null : model.getValue()),
        true,
      );
    };
  };

  const reanalyzeOnLanguageChange = (): void =>
    reanalyzePowerQueriesForLanguage({
      pqStore,
      getWorkspace,
      analyzeWorkbookWithEngine,
      analyzeWithEngine,
    });

  const renameProject = (oldProject: string, newProject: string): void => {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }

    pqStore.renameProject(oldProject, newProject);
    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextLow}\0`;
    const rescheduled: string[] = [];
    for (const [key, timer] of [...pqDiagTimers.entries()]) {
      if (key.startsWith(prefix)) {
        clearTimeout(timer);
        pqDiagTimers.delete(key);
        rescheduled.push(key.slice(prefix.length));
      }
    }
    for (const [key, seq] of [...pqEngineQuerySeq.entries()]) {
      if (key.startsWith(prefix)) {
        pqEngineQuerySeq.delete(key);
        pqEngineQuerySeq.set(`${nextPrefix}${key.slice(prefix.length)}`, seq);
      }
    }
    pqEngineBatchSeq++;
    if (pendingPqJump && pendingPqJump.project.toLowerCase() === oldLow) {
      pendingPqJump = { ...pendingPqJump, project: nextTrimmed };
    }
    pqModal.renameProject(oldProject, newProject);
    pushFindingsToShell();
    if (rescheduled.length > 0) {
      const wb = pqStore.findWorkbook(nextTrimmed);
      if (wb) {
        for (const queryLow of rescheduled) {
          const item = wb.queries.find((q) => q.name.toLowerCase() === queryLow);
          if (item) {
            analyzeWithEngine(
              wb.display,
              item.name,
              pqStore.getEffectiveFormula(wb.display, item.name),
            );
          }
        }
      }
    }
  };

  const buildQuickOpenEntries = (
    pqOpenRank: Map<string, { rank: number; active: boolean }>,
  ): PowerQueryQuickOpenEntry[] => buildPowerQueryQuickOpenEntries(pqStore, pqOpenRank);

  const devSurfaceAdapter = (): PowerQueryDevSurfaceAdapter =>
    createPowerQueryDevSurfaceAdapter({
      pqStore,
      pqModal,
      getWorkspace,
      openCodeTab,
      applyTabDraft,
      refreshList,
      previewQuery,
      loadQuery,
    });

  return {
    store: pqStore,
    modal: pqModal,
    isSuppressingCodeEcho: () => suppressPqCodeEcho,
    clearDiagTimer,
    pushFindingsToShell,
    analyzeWithEngine,
    scheduleAnalyzeDebounced,
    analyzeWorkbookWithEngine,
    refreshList,
    createQuery,
    updateQuery,
    deleteQuery,
    refreshQuery,
    refreshAll,
    refreshWithNotice,
    loadQuery,
    previewQuery,
    syncOpenCodeModel,
    discardDraft,
    ensureModel,
    applyPendingJumpIfActive,
    openCodeTab,
    applyTabDraft,
    handleTabClose,
    getQuickFixes,
    wireBridgeAndFocusHandlers,
    renameProject,
    reanalyzeOnLanguageChange,
    buildQuickOpenEntries,
    devSurfaceAdapter,
  };
}
