import type { MDiagnostic } from "./mDiagnostics";
import { parseMDocument, type MDocumentAnalysis } from "./mParser";
import { runPqDiagnostics } from "./pqDiagnosticsProvider";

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
  readonly kind: "table" | "record" | "list" | "scalar" | "function" | "binary" | "error" | "none" | string;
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

export function pqItemKey(project: string, queryName: string): string {
  return `${project.toLowerCase()}\0${queryName.toLowerCase()}`;
}

export function pqStepPreviewKey(project: string, queryName: string, step: string | null): string {
  return `${project.toLowerCase()}\0${queryName.toLowerCase()}\0${(step ?? "").toLowerCase()}`;
}

export function loadTargetLabel(conn: PowerQueryConnection | undefined): string {
  if (!conn) return "Connection only";
  switch (conn.loadTarget) {
    case "worksheetAndModel":
      return conn.ranges[0] ? `${conn.ranges[0]} + Model` : "Sheet + Model";
    case "worksheet":
      return conn.ranges[0] ?? "Worksheet";
    case "dataModel":
      return typeof conn.recordCount === "number"
        ? `Data Model (${conn.recordCount.toLocaleString()} rows)`
        : "Data Model";
    default:
      return "Connection only";
  }
}

export function loadTargetBadge(conn: PowerQueryConnection | undefined): string {
  if (!conn) return "Conn";
  switch (conn.loadTarget) {
    case "worksheetAndModel":
      return "Sheet+Model";
    case "worksheet":
      return "Sheet";
    case "dataModel":
      return "Model";
    default:
      return "Conn";
  }
}

interface CachedAnalysis {
  readonly formula: string;
  readonly analysis: MDocumentAnalysis;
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
  private readonly diagnosticsByKey = new Map<string, readonly MDiagnostic[]>();
  private readonly previewsByStepKey = new Map<string, CachedPreviewEntry>();
  private readonly schemaByKey = new Map<string, readonly PowerQueryPreviewColumn[]>();
  private readonly listeners = new Set<() => void>();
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

  public onChanged(listener: () => void): () => void {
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

  private emit(): void {
    for (const fn of this.listeners) {
      fn();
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
    if (next.stamp > this.lastKnownStamp) {
      this.lastKnownStamp = next.stamp;
    }
    this.snapshot = next;

    const liveKeys = new Set<string>();
    for (const wb of next.workbooks) {
      for (const q of wb.queries) {
        const key = pqItemKey(wb.display, q.name);
        liveKeys.add(key);
        const draft = this.drafts.get(key);
        if (draft && !draft.dirty) {
          draft.formula = q.formula;
          draft.description = q.description;
          draft.name = q.name;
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
    for (const key of Array.from(this.schemaByKey.keys())) {
      if (!liveKeys.has(key)) {
        this.schemaByKey.delete(key);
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

    this.emit();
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

    // Only trigger full Explorer/modal list re-renders when dirty state or pending rename actually changed!
    if (prevDirty !== dirty || prevName !== effectiveName) {
      this.emit();
    }
    return dirty;
  }

  public clearDraft(project: string, queryName: string): void {
    if (this.drafts.delete(this.itemKey(project, queryName))) {
      this.emit();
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

  public getAnalysis(project: string, queryName: string, overrideFormula?: string): MDocumentAnalysis {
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

  public setDiagnostics(project: string, queryName: string, diags: readonly MDiagnostic[]): void {
    const key = this.itemKey(project, queryName);
    const prev = this.diagnosticsByKey.get(key);
    if (
      prev &&
      prev.length === diags.length &&
      prev.every(
        (p, idx) =>
          p.code === diags[idx]!.code &&
          p.start === diags[idx]!.start &&
          p.end === diags[idx]!.end &&
          p.message === diags[idx]!.message,
      )
    ) {
      return;
    }
    this.diagnosticsByKey.set(key, diags);
    this.emit();
  }

  public getDiagnostics(project: string, queryName: string): readonly MDiagnostic[] {
    return this.diagnosticsByKey.get(this.itemKey(project, queryName)) ?? [];
  }

  public allDiagnostics(): { project: string; queryName: string; diagnostic: MDiagnostic }[] {
    const out: { project: string; queryName: string; diagnostic: MDiagnostic }[] = [];
    for (const wb of this.snapshot.workbooks) {
      for (const q of wb.queries) {
        const list = this.diagnosticsByKey.get(pqItemKey(wb.display, q.name));
        if (!list) continue;
        for (const d of list) {
          out.push({ project: wb.display, queryName: q.name, diagnostic: d });
        }
      }
    }
    return out;
  }

  public diagnoseQuery(project: string, queryName: string, formula: string): MDiagnostic[] {
    const wb = this.findWorkbook(project);
    const workbookQueries = wb ? wb.queries.map((q) => q.name) : [];
    const analysis = this.getAnalysis(project, queryName, formula);
    const { diagnostics } = runPqDiagnostics(analysis, {
      workbookQueries,
      currentQueryName: queryName,
    });
    this.diagnosticsByKey.set(this.itemKey(project, queryName), diagnostics);
    return diagnostics;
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
    this.previewsByStepKey.set(stepKey, {
      reply,
      formulaHash: normalizeEol(formula),
      step,
      capturedAt: Date.now(),
    });

    if (reply.ok && reply.kind === "table" && reply.columns && reply.columns.length > 0) {
      // Cache schema for completions (always update for final output, or if no schema cached yet)
      const baseKey = pqItemKey(canonProject, queryName);
      if (step === null || !this.schemaByKey.has(baseKey)) {
        this.schemaByKey.set(baseKey, reply.columns);
      }
    }
    this.emitPreview();
  }

  public getPreview(project: string, queryName: string, step: string | null = null): CachedPreviewEntry | undefined {
    const canonProject = this.canonicalProject(project);
    return this.previewsByStepKey.get(pqStepPreviewKey(canonProject, queryName, step));
  }

  public getSchemaColumns(project: string, queryName: string): readonly PowerQueryPreviewColumn[] {
    return this.schemaByKey.get(this.itemKey(project, queryName)) ?? [];
  }

  public isPreviewStale(project: string, queryName: string, step: string | null = null): boolean {
    const entry = this.getPreview(project, queryName, step);
    if (!entry) return false;
    return entry.formulaHash !== normalizeEol(this.getEffectiveFormula(project, queryName));
  }
}
