import * as monaco from "monaco-editor/editor/editor.api.js";
import { POWER_QUERY_FACE, isPowerQueryFace, type DocumentStore } from "../documents.js";
import type { ExplorerProcedure } from "../explorer.js";
import { pqQueryGlyphClass } from "../membericons.js";
import { setPowerQueryLanguageCallbacks } from "../powerquery/mLanguage.js";
import { computeLineStarts, positionToOffset } from "../powerquery/mLexer.js";
import type { MOutlineItem } from "../powerquery/mParser.js";
import {
  pqAnalyzeFromUpstream,
  pqCatalog,
  pqFormat,
  pqLineage,
  pqOutline,
  pqReferences,
  pqRewriteReferences,
} from "../powerquery/pqApi.js";
import type { PowerQueryLoadPayload, createPowerQueryModal } from "../powerquery/pqmodal.js";
import type { PreviewRequestOptions } from "../powerquery/pqpreview.js";
import {
  loadTargetBadge,
  type PowerQueryListReply,
  type PowerQueryMutationReply,
  type PowerQueryPreviewReply,
  type PowerQueryStore,
} from "../powerquery/pqStore.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";

export function toExplorerOutline(items: readonly MOutlineItem[]): ExplorerProcedure[] {
  return items.map((item) => ({
    name: item.name,
    kind: item.kind,
    line: item.line,
    endLine: item.endLine,
    detail: item.isResultStep
      ? item.operation
        ? `${item.operation} (in)`
        : "in"
      : item.operation || item.detail,
    ...(item.children.length > 0 ? { children: toExplorerOutline(item.children) } : {}),
  }));
}

export interface PowerQueryQuickOpenEntry {
  project: string;
  name: string;
  group?: string;
  description?: string;
  loadTarget?: string;
  iconClass?: string;
  isOpen?: boolean;
  isActive?: boolean;
  openRank?: number;
}

export interface PowerQueryDevSurfaceAdapter {
  state: () => {
    supported: boolean;
    stamp: number;
    modalOpen: boolean;
    modalProject: string | null;
    modalQuery: string | null;
    activeTab: { project: string | null; queryName: string; dirty: boolean } | null;
    workbooks: { display: string; queryCount: number; dirtyCount: number }[];
  };
  openModal: (project?: string, queryName?: string) => void;
  closeModal: () => boolean;
  openCode: (project: string, queryName: string, line?: number) => void;
  applyTab: (project: string, queryName: string) => Promise<boolean>;
  refreshList: () => Promise<void>;
  preview: (
    project: string,
    queryName: string,
    opts?: Partial<PreviewRequestOptions> & { formula?: string },
  ) => Promise<PowerQueryPreviewReply>;
  load: (
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ) => Promise<PowerQueryMutationReply>;
}

export function registerPowerQueryGlobalsAndCallbacks(deps: {
  pqStore: PowerQueryStore;
  pqModal: ReturnType<typeof createPowerQueryModal>;
  documents: DocumentStore;
  openCodeTab: (project: string, queryName: string, line?: number, column?: number) => void;
}): void {
  const { pqStore, pqModal, documents, openCodeTab } = deps;

  // Shared Power Query M intelligence surface for the xlide-api powerquery route
  // (one brain between the Monaco editor, modal workbench, and external API callers).
  (globalThis as Record<string, unknown>).xlidePowerQuery = {
    analyzeFromUpstream: pqAnalyzeFromUpstream,
    outline: pqOutline,
    lineage: pqLineage,
    references: pqReferences,
    rewriteReferences: pqRewriteReferences,
    format: pqFormat,
    catalog: pqCatalog,
    openModal: (project?: string, queryName?: string) => pqModal.open({ project, queryName }),
    closeModal: () => {
      const wasOpen = pqModal.isOpen();
      pqModal.close();
      return wasOpen;
    },
    modalState: () => pqModal.state(),
  };

  setPowerQueryLanguageCallbacks({
    resolveContext: (model) => {
      const modalCtx = pqModal.resolveModalContext(model);
      if (modalCtx) {
        const wb = pqStore.findWorkbook(modalCtx.project);
        return {
          project: modalCtx.project,
          queryName: modalCtx.queryName,
          workbookQueries: wb?.queries ?? [],
        };
      }
      const docId = documents.idOf(model);
      if (docId && isPowerQueryFace(docId)) {
        const wb = pqStore.findWorkbook(docId.project);
        return {
          project: wb?.display ?? docId.project ?? "",
          queryName: docId.module,
          workbookQueries: wb?.queries ?? [],
        };
      }
      return null;
    },
    navigateToQuery: (project, queryName) => {
      if (pqModal.isOpen()) {
        pqModal.selectQuery(project, queryName);
      } else {
        openCodeTab(project, queryName);
      }
    },
    getColumnsForQuery: (project, queryName) => pqStore.getSchemaColumns(project, queryName),
    getEffectiveFormula: (project, queryName) => pqStore.getEffectiveFormula(project, queryName),
  });
}

export function buildPowerQueryQuickFixes(
  deps: {
    pqStore: PowerQueryStore;
    documents: DocumentStore;
    getWorkspace: () => Workspace | undefined;
    getShell: () => Shell | undefined;
    applyTextMinimal: (model: monaco.editor.ITextModel, nextText: string) => void;
    analyzeWithEngine: (project: string, queryName: string, formula: string) => void;
    pushFindingsToShell: () => void;
  },
  module: string,
  project: string | null,
  line: number,
  column: number,
): { title: string; run: () => void }[] {
  const {
    pqStore,
    documents,
    getWorkspace,
    getShell,
    applyTextMinimal,
    analyzeWithEngine,
    pushFindingsToShell,
  } = deps;

  const canonProj = pqStore.canonicalProject(
    project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "",
  );
  if (!canonProj) return [];
  const openModel = documents.get(module, canonProj, POWER_QUERY_FACE);
  const openVersion = openModel && !openModel.isDisposed() ? openModel.getVersionId() : null;
  const closedFormula =
    openVersion === null ? pqStore.getEffectiveFormula(canonProj, module) : null;
  const diags = pqStore
    .getDiagnostics(canonProj, module)
    .filter(
      (d) =>
        d.fixTitle &&
        d.fixReplacement !== undefined &&
        d.startLine <= line &&
        d.endLine >= line &&
        (d.startLine !== d.endLine ||
          (d.startColumn <= column && d.endColumn >= column) ||
          d.startColumn === column),
    );
  return diags.map((d) => ({
    title: d.fixTitle!,
    run: () => {
      const range = d.fixRange ?? {
        startLine: d.startLine,
        startColumn: d.startColumn,
        endLine: d.endLine,
        endColumn: d.endColumn,
      };
      const existing = documents.get(module, canonProj, POWER_QUERY_FACE);
      if (openVersion !== null) {
        if (
          !existing ||
          existing.isDisposed() ||
          existing !== openModel ||
          existing.getVersionId() !== openVersion
        ) {
          getShell()?.notify(
            "The query changed before the fix could be applied. Right-click again.",
          );
          return;
        }
        existing.pushStackElement();
        existing.pushEditOperations(
          [],
          [
            {
              range: new monaco.Range(
                range.startLine,
                range.startColumn,
                range.endLine,
                range.endColumn,
              ),
              text: d.fixReplacement!,
            },
          ],
          () => null,
        );
        existing.pushStackElement();
        return;
      }
      // Apply edit to draft when the query is not open in a code tab (respecting mixed \r\n / \n line endings).
      const current = pqStore.getEffectiveFormula(canonProj, module);
      if (closedFormula !== null && current !== closedFormula) {
        getShell()?.notify("The query changed before the fix could be applied. Right-click again.");
        return;
      }
      const lineStarts = computeLineStarts(current);
      const startOff = positionToOffset(
        lineStarts,
        range.startLine,
        range.startColumn,
        current.length,
      );
      const endOff = positionToOffset(lineStarts, range.endLine, range.endColumn, current.length);
      const updated = current.slice(0, startOff) + d.fixReplacement! + current.slice(endOff);
      if (existing && !existing.isDisposed()) {
        applyTextMinimal(existing, updated);
      }
      const dirty = pqStore.setDraft(canonProj, module, updated);
      getWorkspace()?.setFaceDirty({ module, project: canonProj, face: POWER_QUERY_FACE }, dirty);
      analyzeWithEngine(canonProj, module, updated);
      pushFindingsToShell();
      getShell()?.notify(`Applied quick fix in '${module}' (unapplied draft).`);
    },
  }));
}

export function reanalyzePowerQueriesForLanguage(deps: {
  pqStore: PowerQueryStore;
  getWorkspace: () => Workspace | undefined;
  analyzeWorkbookWithEngine: (snap: PowerQueryListReply) => void;
  analyzeWithEngine: (project: string, queryName: string, formula: string) => void;
}): void {
  const { pqStore, getWorkspace, analyzeWorkbookWithEngine, analyzeWithEngine } = deps;
  if (!pqStore.isSupported()) return;
  const snap = pqStore.getSnapshot();
  analyzeWorkbookWithEngine(snap);
  const reanalyzed = new Set<string>();
  for (const wb of snap.workbooks) {
    for (const q of wb.queries) {
      if (pqStore.isDirty(wb.display, q.name)) {
        const key = `${wb.display.toLowerCase()}\0${q.name.toLowerCase()}`;
        reanalyzed.add(key);
        analyzeWithEngine(wb.display, q.name, pqStore.getEffectiveFormula(wb.display, q.name));
      }
    }
  }
  const workspace = getWorkspace();
  if (!workspace) return;
  for (const group of workspace.snapshot().groups) {
    for (const tab of group.tabs) {
      if (isPowerQueryFace(tab) && tab.project && pqStore.isDirty(tab.project, tab.module)) {
        const canonProj = pqStore.canonicalProject(tab.project);
        const key = `${canonProj.toLowerCase()}\0${tab.module.toLowerCase()}`;
        if (!reanalyzed.has(key)) {
          reanalyzed.add(key);
          analyzeWithEngine(
            canonProj,
            tab.module,
            pqStore.getEffectiveFormula(canonProj, tab.module),
          );
        }
      }
    }
  }
}

export function buildPowerQueryQuickOpenEntries(
  pqStore: PowerQueryStore,
  pqOpenRank: Map<string, { rank: number; active: boolean }>,
): PowerQueryQuickOpenEntry[] {
  if (!pqStore.isSupported()) return [];
  const list: PowerQueryQuickOpenEntry[] = [];
  for (const wb of pqStore.getSnapshot().workbooks) {
    if (!wb.supported) continue;
    const groupNameById = new Map(wb.groups.map((g) => [g.id, g.name]));
    for (const q of wb.queries) {
      const key = `${wb.display.toLowerCase()}\0${q.name.toLowerCase()}`;
      const match = pqOpenRank.get(key);
      const group = q.groupId ? groupNameById.get(q.groupId) : undefined;
      const analysis = pqStore.getAnalysis(wb.display, q.name);
      list.push({
        project: wb.display,
        name: q.name,
        ...(group ? { group } : {}),
        ...(q.description ? { description: q.description } : {}),
        loadTarget: loadTargetBadge(q.connection),
        iconClass: pqQueryGlyphClass(q.isParameterQuery, analysis.queryKind),
        isOpen: match !== undefined,
        isActive: match?.active === true,
        openRank: match ? (match.active ? match.rank + 1000 : match.rank) : Number.MAX_SAFE_INTEGER,
      });
    }
  }
  return list;
}

export function createPowerQueryDevSurfaceAdapter(deps: {
  pqStore: PowerQueryStore;
  pqModal: ReturnType<typeof createPowerQueryModal>;
  getWorkspace: () => Workspace | undefined;
  openCodeTab: (project: string, queryName: string, line?: number) => void;
  applyTabDraft: (
    project: string,
    queryName: string,
    thenSaveWorkbook: boolean,
  ) => Promise<boolean>;
  refreshList: () => Promise<void>;
  previewQuery: (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ) => Promise<PowerQueryPreviewReply>;
  loadQuery: (
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ) => Promise<PowerQueryMutationReply>;
}): PowerQueryDevSurfaceAdapter {
  const {
    pqStore,
    pqModal,
    getWorkspace,
    openCodeTab,
    applyTabDraft,
    refreshList,
    previewQuery,
    loadQuery,
  } = deps;

  return {
    state: () => {
      const snap = pqStore.getSnapshot();
      const modalState = pqModal.state();
      const activeDoc = getWorkspace()?.activeDocument() ?? null;
      const activeTab =
        activeDoc && isPowerQueryFace(activeDoc)
          ? {
              project: activeDoc.project ?? null,
              queryName: activeDoc.module,
              dirty: activeDoc.project
                ? pqStore.isDirty(activeDoc.project, activeDoc.module)
                : false,
            }
          : null;
      return {
        supported: pqStore.isSupported(),
        stamp: snap.stamp,
        modalOpen: modalState.open,
        modalProject: modalState.project,
        modalQuery: modalState.queryName,
        activeTab,
        workbooks: snap.workbooks.map((wb) => ({
          display: wb.display,
          queryCount: wb.queries.length,
          dirtyCount: wb.queries.filter((q) => pqStore.isDirty(wb.display, q.name)).length,
        })),
      };
    },
    openModal: (project, queryName) => pqModal.open({ project, queryName }),
    closeModal: () => {
      if (!pqModal.isOpen()) return false;
      pqModal.close();
      return true;
    },
    openCode: (project, queryName, line) => openCodeTab(project, queryName, line),
    applyTab: (project, queryName) => applyTabDraft(project, queryName, false),
    refreshList,
    preview: (project, queryName, opts) =>
      previewQuery(project, queryName, {
        mode: opts?.mode ?? "auto",
        maxRows: opts?.maxRows ?? 100,
        step: opts?.step ?? null,
        drillPath: opts?.drillPath ?? [],
        ...(opts?.formula !== undefined ? { formula: opts.formula } : {}),
      }),
    load: (project, queryName, payload) => loadQuery(project, queryName, payload),
  };
}
