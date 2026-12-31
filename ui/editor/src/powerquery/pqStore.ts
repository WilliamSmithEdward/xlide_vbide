import { formatLocaleNumber, uiT } from "../i18n.js";
import { parseMDocument, type MDocumentAnalysis } from "./mParser.js";
import type { MDiagnostic } from "./pqDiagnosticsProvider.js";

export interface PowerQueryGroup {
  readonly id: string;
  readonly name: string;
  readonly description: string;
  readonly parentId?: string | null;
  readonly order: number;
}

export interface PowerQueryConnection {
  readonly name?: string | null;
  readonly loadTarget: "connectionOnly" | "worksheet" | "dataModel" | "worksheetAndModel" | string;
  readonly ranges: readonly string[];
  readonly inModel: boolean;
  readonly recordCount?: number | null;
  readonly refreshDate?: string | null;
  readonly refreshWithRefreshAll: boolean;
  readonly backgroundQuery: boolean;
}

export interface PowerQueryItem {
  readonly name: string;
  readonly formula: string;
  readonly description: string;
  readonly groupId?: string | null;
  readonly order?: number | null;
  readonly isParameterQuery: boolean;
  readonly resultType?: string | null;
  readonly connection: PowerQueryConnection;
}

export interface PowerQueryWorkbook {
  readonly projectId: string;
  readonly display: string;
  readonly supported: boolean;
  readonly fastCombine: boolean;
  readonly groups: readonly PowerQueryGroup[];
  readonly queries: readonly PowerQueryItem[];
  readonly refusal?: string | null;
}

export interface PowerQueryListReply {
  readonly ok: boolean;
  readonly supported: boolean;
  readonly host: string;
  readonly stamp: number;
  readonly workbooks: readonly PowerQueryWorkbook[];
  readonly refusal?: string | null;
}

export interface PowerQueryMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly project?: string | null;
  readonly queryName?: string | null;
  readonly newName?: string | null;
  readonly updatedReferences?: number;
  readonly removedTables?: number;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly state?: PowerQueryListReply | null;
}

export interface PowerQueryPreviewColumn {
  readonly name: string;
  readonly typeName: string;
  readonly kind: string;
  readonly nullable: boolean;
}

export interface PowerQueryPreviewError {
  readonly reason: string;
  readonly message: string;
  readonly detail?: string | null;
}

export interface PowerQueryDrillStep {
  readonly kind: "cell" | "field" | "item";
  readonly row?: number;
  readonly column?: string;
  readonly field?: string;
  readonly index?: number;
  readonly label?: string;
}

export interface PowerQueryPreviewRecordField {
  readonly name: string;
  readonly typeName: string;
  readonly value: unknown;
}

export interface PowerQueryPreviewListItem {
  readonly index: number;
  readonly typeName: string;
  readonly value: unknown;
}

export interface PowerQueryPreviewFunctionParam {
  readonly name: string;
  readonly optional: boolean;
  readonly typeName: string;
}

export interface PowerQueryPreviewFunctionInfo {
  readonly returnType?: string;
  readonly parameters?: readonly PowerQueryPreviewFunctionParam[];
  readonly documentation?: { readonly name?: string | null; readonly description?: string | null };
}

export interface PowerQueryPreviewReply {
  readonly ok: boolean;
  readonly project?: string | null;
  readonly projectId?: string | null;
  readonly queryName?: string | null;
  readonly step?: string | null;
  readonly source: "worksheet" | "dataModel" | "mashup" | "loaded" | string;
  readonly kind:
    "table" | "record" | "list" | "scalar" | "function" | "binary" | "error" | "none" | string;
  readonly elapsedMs: number;
  readonly draft: boolean;
  readonly truncated: boolean;
  readonly totalRows?: number | null;
  readonly visibleColumns?: number | null;
  readonly totalColumns?: number | null;
  readonly truncatedColumns?: boolean | null;
  readonly sheetRange?: string | null;
  readonly columns?: readonly PowerQueryPreviewColumn[] | null;
  readonly rows?: readonly (readonly unknown[])[] | null;
  readonly fields?: readonly PowerQueryPreviewRecordField[] | null;
  readonly items?: readonly PowerQueryPreviewListItem[] | null;
  readonly value?: unknown;
  readonly valueTypeName?: string | null;
  readonly functionInfo?: PowerQueryPreviewFunctionInfo | null;
  readonly byteLength?: number | null;
  readonly evaluationError?: PowerQueryPreviewError | null;
  readonly refusal?: string | null;
}

export interface CachedPreviewEntry {
  readonly reply: PowerQueryPreviewReply;
  readonly formulaHash: string;
  readonly step: string | null;
  readonly capturedAt: number;
}

export interface PowerQueryDraft {
  formula: string;
  description: string;
  name: string;
  dirty: boolean;
}

function normalizeEol(text: string): string {
  return text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
}

/** Fast deterministic dual-lane FNV-1a digest so preview caches never retain duplicate formula copies. */
function hashFormula(text: string): string {
  const norm = normalizeEol(text);
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  for (let i = 0; i < norm.length; i++) {
    const c = norm.charCodeAt(i);
    h1 ^= c;
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= c + (i & 0xff);
    h2 = Math.imul(h2, 0x85ebca6b);
  }
  return `${norm.length.toString(16)}:${(h1 >>> 0).toString(16)}:${(h2 >>> 0).toString(16)}`;
}

const MAX_PREVIEW_CACHE = 24;

export type PqStoreChangeReason = "snapshot" | "draft" | "diagnostics" | "preview";

export function pqItemKey(project: string, queryName: string): string {
  return `${project.toLowerCase()}\0${queryName.toLowerCase()}`;
}

export function pqStepPreviewKey(project: string, queryName: string, step: string | null): string {
  return `${project.toLowerCase()}\0${queryName.toLowerCase()}\0${(step ?? "").toLowerCase()}`;
}

export function loadTargetLabel(conn: PowerQueryConnection | undefined): string {
  if (!conn) return uiT("ui.vbide.pq.load.connectionOnly");
  switch (conn.loadTarget) {
    case "worksheetAndModel":
      return conn.ranges[0]
        ? uiT("ui.vbide.pq.load.rangePlusModel", { range: conn.ranges[0] })
        : uiT("ui.vbide.pq.load.sheetPlusModel");
    case "worksheet":
      return conn.ranges[0] ?? uiT("ui.vbide.pq.load.worksheet");
    case "dataModel":
      return typeof conn.recordCount === "number"
        ? uiT("ui.vbide.pq.load.dataModelRows", { count: formatLocaleNumber(conn.recordCount) })
        : uiT("ui.vbide.pq.load.dataModel");
    default:
      return uiT("ui.vbide.pq.load.connectionOnly");
  }
}

export function loadTargetBadge(conn: PowerQueryConnection | undefined): string {
  if (!conn) return uiT("ui.vbide.pq.load.badgeConn");
  switch (conn.loadTarget) {
    case "worksheetAndModel":
      return uiT("ui.vbide.pq.load.badgeSheetModel");
    case "worksheet":
      return uiT("ui.vbide.pq.load.badgeSheet");
    case "dataModel":
      return uiT("ui.vbide.pq.load.badgeModel");
    default:
      return uiT("ui.vbide.pq.load.badgeConn");
  }
}

export interface WorkbookQueryHierarchy {
  readonly groupById: Map<string, PowerQueryGroup>;
  readonly childrenByParent: Map<string, PowerQueryGroup[]>;
  readonly queriesByGroup: Map<string, PowerQueryItem[]>;
}

export function buildWorkbookQueryHierarchy(
  wb: Pick<PowerQueryWorkbook, "groups" | "queries">,
  filterFn?: (q: PowerQueryItem) => boolean,
): WorkbookQueryHierarchy {
  const groupById = new Map<string, PowerQueryGroup>();
  const childrenByParent = new Map<string, PowerQueryGroup[]>();
  for (const g of wb.groups) {
    groupById.set(g.id, g);
  }
  for (const g of wb.groups) {
    const parentKey = g.parentId && groupById.has(g.parentId) ? g.parentId : "";
    let list = childrenByParent.get(parentKey);
    if (!list) {
      list = [];
      childrenByParent.set(parentKey, list);
    }
    list.push(g);
  }

  const queriesByGroup = new Map<string, PowerQueryItem[]>();
  for (const q of wb.queries) {
    if (filterFn && !filterFn(q)) continue;
    const gid = q.groupId && groupById.has(q.groupId) ? q.groupId : "";
    let list = queriesByGroup.get(gid);
    if (!list) {
      list = [];
      queriesByGroup.set(gid, list);
    }
    list.push(q);
  }

  return { groupById, childrenByParent, queriesByGroup };
}

interface CachedAnalysis {
  readonly formula: string;
  readonly analysis: MDocumentAnalysis;
}

interface CachedExternalRefs {
  readonly formula: string;
  readonly refs: readonly string[];
}

interface StoredDiagnostics {
  readonly diagnostics: readonly MDiagnostic[];
  readonly formula: string | undefined;
}

export class PowerQueryStore {
  private snapshot: PowerQueryListReply = {
    ok: true,
    supported: false,
    host: "",
    stamp: 0,
    workbooks: [],
    refusal: null,
  };

  private readonly drafts = new Map<string, PowerQueryDraft>();
  private readonly analysisCache = new Map<string, CachedAnalysis>();
  private readonly externalRefsCache = new Map<string, CachedExternalRefs>();
  private readonly diagnosticsByKey = new Map<string, StoredDiagnostics>();
  private readonly previewsByStepKey = new Map<string, CachedPreviewEntry>();
  private readonly schemaByKey = new Map<string, readonly PowerQueryPreviewColumn[]>();
  private readonly schemaIsFinalByKey = new Map<string, boolean>();
  private readonly listeners = new Set<(reason: PqStoreChangeReason) => void>();
  private readonly previewListeners = new Set<() => void>();
  private lastKnownStamp = 0;

  public getSnapshot(): PowerQueryListReply {
    return this.snapshot;
  }

  public getLastStamp(): number {
    return this.lastKnownStamp;
  }

  public isSupported(): boolean {
    return this.snapshot.supported && this.snapshot.host.toLowerCase() === "excel";
  }

  public onChanged(listener: (reason: PqStoreChangeReason) => void): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  public onPreviewChanged(listener: () => void): () => void {
    this.previewListeners.add(listener);
    return () => {
      this.previewListeners.delete(listener);
    };
  }

  private emit(reason: PqStoreChangeReason): void {
    for (const fn of this.listeners) {
      fn(reason);
    }
  }

  private emitPreview(): void {
    for (const fn of this.previewListeners) {
      fn();
    }
  }

  /** Resolves either a workbook display name or projectId to its canonical display key. */
  public canonicalProject(project: string | null | undefined): string {
    if (!project) return this.snapshot.workbooks[0]?.display ?? "";
    const wb = this.findWorkbook(project);
    return wb ? wb.display : project;
  }

  private itemKey(project: string, queryName: string): string {
    return pqItemKey(this.canonicalProject(project), queryName);
  }

  public setSnapshot(next: PowerQueryListReply): void {
    const prevByWorkbook = new Map<string, Map<string, string>>();
    for (const wb of this.snapshot.workbooks) {
      const m = new Map<string, string>();
      for (const q of wb.queries) {
        m.set(q.name, q.formula);
      }
      prevByWorkbook.set(wb.display.toLowerCase(), m);
    }

    if (next.stamp > this.lastKnownStamp) {
      this.lastKnownStamp = next.stamp;
    }
    this.snapshot = next;

    const liveKeys = new Set<string>();
    for (const wb of next.workbooks) {
      const prevQueries = prevByWorkbook.get(wb.display.toLowerCase());
      const nameSetChanged =
        !prevQueries ||
        prevQueries.size !== wb.queries.length ||
        wb.queries.some((q) => !prevQueries.has(q.name));

      for (const q of wb.queries) {
        const key = pqItemKey(wb.display, q.name);
        liveKeys.add(key);
        const draft = this.drafts.get(key);
        if (draft && !draft.dirty) {
          draft.formula = q.formula;
          draft.description = q.description;
          draft.name = q.name;
        }
        const prevFormula = prevQueries?.get(q.name);
        const formulaChanged =
          prevFormula !== undefined && prevFormula !== q.formula && !draft?.dirty;
        if (nameSetChanged || formulaChanged) {
          this.diagnosticsByKey.delete(key);
          if (formulaChanged) {
            this.analysisCache.delete(key);
            this.externalRefsCache.delete(key);
            this.schemaIsFinalByKey.delete(key);
          }
        }
      }
    }

    for (const key of Array.from(this.drafts.keys())) {
      if (!liveKeys.has(key)) {
        this.drafts.delete(key);
      }
    }
    for (const key of Array.from(this.diagnosticsByKey.keys())) {
      if (!liveKeys.has(key)) {
        this.diagnosticsByKey.delete(key);
      }
    }
    for (const key of Array.from(this.analysisCache.keys())) {
      if (!liveKeys.has(key)) {
        this.analysisCache.delete(key);
      }
    }
    for (const key of Array.from(this.externalRefsCache.keys())) {
      if (!liveKeys.has(key)) {
        this.externalRefsCache.delete(key);
      }
    }
    for (const key of Array.from(this.schemaByKey.keys())) {
      if (!liveKeys.has(key)) {
        this.schemaByKey.delete(key);
        this.schemaIsFinalByKey.delete(key);
      }
    }
    for (const stepKey of Array.from(this.previewsByStepKey.keys())) {
      const sep1 = stepKey.indexOf("\0");
      const sep2 = sep1 >= 0 ? stepKey.indexOf("\0", sep1 + 1) : -1;
      const baseKey = sep2 >= 0 ? stepKey.slice(0, sep2) : stepKey;
      if (!liveKeys.has(baseKey)) {
        this.previewsByStepKey.delete(stepKey);
      }
    }

    this.emit("snapshot");
  }

  public findWorkbook(project: string | null | undefined): PowerQueryWorkbook | undefined {
    if (!project) return this.snapshot.workbooks[0];
    const lower = project.toLowerCase();
    return this.snapshot.workbooks.find(
      (wb) => wb.display.toLowerCase() === lower || wb.projectId.toLowerCase() === lower,
    );
  }

  public findQuery(
    project: string | null | undefined,
    queryName: string,
  ): { workbook: PowerQueryWorkbook; query: PowerQueryItem } | undefined {
    const wb = this.findWorkbook(project);
    if (!wb) return undefined;
    const lower = queryName.toLowerCase();
    const query = wb.queries.find((q) => q.name.toLowerCase() === lower);
    return query ? { workbook: wb, query } : undefined;
  }

  public getDraft(project: string, queryName: string): PowerQueryDraft | undefined {
    return this.drafts.get(this.itemKey(project, queryName));
  }

  public getEffectiveFormula(project: string, queryName: string): string {
    const draft = this.drafts.get(this.itemKey(project, queryName));
    if (draft) return draft.formula;
    return this.findQuery(project, queryName)?.query.formula ?? "";
  }

  public setDraft(
    project: string,
    queryName: string,
    formula: string,
    description?: string,
    newName?: string,
  ): boolean {
    const found = this.findQuery(project, queryName);
    const canonProject = found?.workbook.display ?? this.canonicalProject(project);
    const canonName = found?.query.name ?? queryName;
    const key = pqItemKey(canonProject, canonName);
    const prev = this.drafts.get(key);
    const hostFormula = found?.query.formula ?? "";
    const hostDesc = found?.query.description ?? "";
    const effectiveDesc = description ?? prev?.description ?? hostDesc;
    const effectiveName = newName ?? prev?.name ?? canonName;
    const dirty =
      normalizeEol(formula) !== normalizeEol(hostFormula) ||
      effectiveDesc !== hostDesc ||
      effectiveName !== canonName;

    const prevDirty = prev?.dirty === true;
    const prevName = prev?.name ?? canonName;

    this.drafts.set(key, {
      formula,
      description: effectiveDesc,
      name: effectiveName,
      dirty,
    });

    // Only trigger Explorer/modal listeners when dirty state or pending rename actually changed!
    if (prevDirty !== dirty || prevName !== effectiveName) {
      this.emit("draft");
    }
    return dirty;
  }

  public clearDraft(project: string, queryName: string): void {
    const key = this.itemKey(project, queryName);
    if (this.drafts.delete(key)) {
      this.diagnosticsByKey.delete(key);
      this.analysisCache.delete(key);
      this.externalRefsCache.delete(key);
      this.emit("draft");
    }
  }

  public hasAnyDirtyDrafts(): boolean {
    for (const d of this.drafts.values()) {
      if (d.dirty) return true;
    }
    return false;
  }

  public listDirtyDrafts(): { project: string; queryName: string; draft: PowerQueryDraft }[] {
    const out: { project: string; queryName: string; draft: PowerQueryDraft }[] = [];
    for (const wb of this.snapshot.workbooks) {
      for (const q of wb.queries) {
        const draft = this.drafts.get(pqItemKey(wb.display, q.name));
        if (draft?.dirty) {
          out.push({ project: wb.display, queryName: q.name, draft });
        }
      }
    }
    return out;
  }

  public isDirty(project: string, queryName: string): boolean {
    return this.drafts.get(this.itemKey(project, queryName))?.dirty === true;
  }

  public getAnalysis(
    project: string,
    queryName: string,
    overrideFormula?: string,
  ): MDocumentAnalysis {
    const formula = overrideFormula ?? this.getEffectiveFormula(project, queryName);
    const key = this.itemKey(project, queryName);
    const cached = this.analysisCache.get(key);
    if (cached && cached.formula === formula) {
      return cached.analysis;
    }
    const analysis = parseMDocument(formula);
    this.analysisCache.set(key, { formula, analysis });
    return analysis;
  }

  public getExternalRefs(project: string, queryName: string, formula?: string): readonly string[] {
    const effectiveFormula = formula ?? this.getEffectiveFormula(project, queryName);
    const key = this.itemKey(project, queryName);
    const cached = this.externalRefsCache.get(key);
    if (cached && cached.formula === effectiveFormula) {
      return cached.refs;
    }
    const analysis = this.getAnalysis(project, queryName, effectiveFormula);
    const refs = [...analysis.externalRefs];
    this.externalRefsCache.set(key, { formula: effectiveFormula, refs });
    return refs;
  }

  public setDiagnostics(
    project: string,
    queryName: string,
    diagnostics: readonly MDiagnostic[],
    formula?: string,
  ): void {
    const key = this.itemKey(project, queryName);
    const prev = this.diagnosticsByKey.get(key);
    if (
      prev &&
      prev.formula === formula &&
      prev.diagnostics.length === diagnostics.length &&
      prev.diagnostics.every(
        (p, idx) =>
          p.code === diagnostics[idx]!.code &&
          p.start === diagnostics[idx]!.start &&
          p.end === diagnostics[idx]!.end &&
          p.message === diagnostics[idx]!.message,
      )
    ) {
      return;
    }
    this.diagnosticsByKey.set(key, { diagnostics, formula });
    this.emit("diagnostics");
  }

  public getDiagnostics(project: string, queryName: string): readonly MDiagnostic[] {
    return this.diagnosticsByKey.get(this.itemKey(project, queryName))?.diagnostics ?? [];
  }

  public getDiagnosticsForFormula(
    project: string,
    queryName: string,
    formula: string,
  ): readonly MDiagnostic[] | null {
    const entry = this.diagnosticsByKey.get(this.itemKey(project, queryName));
    if (!entry) return null;
    if (entry.formula !== undefined && entry.formula !== formula) return null;
    return entry.diagnostics;
  }

  public allDiagnostics(): { project: string; queryName: string; diagnostic: MDiagnostic }[] {
    const out: { project: string; queryName: string; diagnostic: MDiagnostic }[] = [];
    for (const wb of this.snapshot.workbooks) {
      for (const q of wb.queries) {
        const entry = this.diagnosticsByKey.get(pqItemKey(wb.display, q.name));
        if (!entry) continue;
        for (const d of entry.diagnostics) {
          out.push({ project: wb.display, queryName: q.name, diagnostic: d });
        }
      }
    }
    return out;
  }

  /** Stores a live preview result and updates the query's cached column schema for M IntelliSense. */
  public setPreview(
    project: string,
    queryName: string,
    step: string | null,
    formula: string,
    reply: PowerQueryPreviewReply,
  ): void {
    const canonProject = this.canonicalProject(project);
    const stepKey = pqStepPreviewKey(canonProject, queryName, step);
    // True LRU insert with bounded capacity so preview tables do not grow memory unboundedly.
    this.previewsByStepKey.delete(stepKey);
    if (this.previewsByStepKey.size >= MAX_PREVIEW_CACHE) {
      const oldest = this.previewsByStepKey.keys().next().value;
      if (oldest !== undefined) this.previewsByStepKey.delete(oldest);
    }
    this.previewsByStepKey.set(stepKey, {
      reply,
      formulaHash: hashFormula(formula),
      step,
      capturedAt: Date.now(),
    });

    if (reply.ok && reply.kind === "table" && reply.columns && reply.columns.length > 0) {
      // Final-output previews always refresh schema; step previews refresh schema when no final schema is cached.
      const baseKey = pqItemKey(canonProject, queryName);
      if (step === null || !this.schemaIsFinalByKey.get(baseKey)) {
        this.schemaByKey.set(baseKey, reply.columns);
        this.schemaIsFinalByKey.set(baseKey, step === null);
      }
    }
    this.emitPreview();
  }

  public getPreview(
    project: string,
    queryName: string,
    step: string | null = null,
  ): CachedPreviewEntry | undefined {
    const canonProject = this.canonicalProject(project);
    const key = pqStepPreviewKey(canonProject, queryName, step);
    const entry = this.previewsByStepKey.get(key);
    if (entry) {
      this.previewsByStepKey.delete(key);
      this.previewsByStepKey.set(key, entry);
    }
    return entry;
  }

  public getSchemaColumns(project: string, queryName: string): readonly PowerQueryPreviewColumn[] {
    return this.schemaByKey.get(this.itemKey(project, queryName)) ?? [];
  }

  public invalidatePreview(project: string, queryName?: string): void {
    const canonProject = this.canonicalProject(project);
    const prefix = queryName
      ? `${pqItemKey(canonProject, queryName)}\0`
      : `${canonProject.toLowerCase()}\0`;
    let removed = false;
    for (const stepKey of Array.from(this.previewsByStepKey.keys())) {
      if (stepKey.startsWith(prefix)) {
        this.previewsByStepKey.delete(stepKey);
        removed = true;
      }
    }
    if (queryName) {
      this.schemaIsFinalByKey.delete(pqItemKey(canonProject, queryName));
    } else {
      for (const key of Array.from(this.schemaIsFinalByKey.keys())) {
        if (key.startsWith(prefix)) {
          this.schemaIsFinalByKey.delete(key);
        }
      }
    }
    if (removed) {
      this.emitPreview();
    }
  }

  public isPreviewStale(project: string, queryName: string, step: string | null = null): boolean {
    const entry = this.getPreview(project, queryName, step);
    if (!entry) return true;
    return entry.formulaHash !== hashFormula(this.getEffectiveFormula(project, queryName));
  }

  /**
   * Migrates dirty M formula drafts and analysis/diagnostic/preview/schema caches in place when
   * an open workbook changes display name on `Save As` (#658).
   */
  public renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }

    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextLow}\0`;
    const rekeyMap = <T>(map: Map<string, T>): boolean => {
      let moved = false;
      for (const [key, val] of [...map.entries()]) {
        if (key.startsWith(prefix)) {
          map.delete(key);
          map.set(`${nextPrefix}${key.slice(prefix.length)}`, val);
          moved = true;
        }
      }
      return moved;
    };

    const movedDrafts = rekeyMap(this.drafts);
    rekeyMap(this.analysisCache);
    rekeyMap(this.externalRefsCache);
    const movedDiags = rekeyMap(this.diagnosticsByKey);
    const movedPreviews = rekeyMap(this.previewsByStepKey);
    rekeyMap(this.schemaByKey);
    rekeyMap(this.schemaIsFinalByKey);

    let snapshotMoved = false;
    if (this.snapshot.workbooks.some((wb) => wb.display.toLowerCase() === oldLow)) {
      this.snapshot = {
        ...this.snapshot,
        workbooks: this.snapshot.workbooks.map((wb) =>
          wb.display.toLowerCase() === oldLow ? { ...wb, display: nextTrimmed } : wb,
        ),
      };
      snapshotMoved = true;
    }

    if (snapshotMoved || movedDrafts || movedDiags) {
      this.emit(snapshotMoved ? "snapshot" : movedDrafts ? "draft" : "diagnostics");
    }
    if (movedPreviews) {
      this.emitPreview();
    }
  }
}
