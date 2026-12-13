import { diagnoseMDocument, type MDiagnostic } from "./mDiagnostics";
import { parseMDocument, type MDocumentAnalysis } from "./mParser";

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
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly state?: PowerQueryListReply | null;
}

export interface PowerQueryDraft {
  formula: string;
  description: string;
  name: string;
  dirty: boolean;
}

export function pqItemKey(project: string, queryName: string): string {
  return `${project.toLowerCase()}\0${queryName.toLowerCase()}`;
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
  private readonly listeners = new Set<() => void>();

  public getSnapshot(): PowerQueryListReply {
    return this.snapshot;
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

  private emit(): void {
    for (const fn of this.listeners) {
      fn();
    }
  }

  public setSnapshot(next: PowerQueryListReply): void {
    this.snapshot = next;
    // Prune drafts for queries that no longer exist on the host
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
        this.diagnosticsByKey.delete(key);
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
    return this.drafts.get(pqItemKey(project, queryName));
  }

  public getEffectiveFormula(project: string, queryName: string): string {
    const draft = this.drafts.get(pqItemKey(project, queryName));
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
    const hostFormula = found?.query.formula ?? "";
    const hostDesc = found?.query.description ?? "";
    const effectiveDesc = description ?? this.drafts.get(pqItemKey(project, queryName))?.description ?? hostDesc;
    const effectiveName = newName ?? this.drafts.get(pqItemKey(project, queryName))?.name ?? queryName;
    const dirty =
      formula !== hostFormula ||
      effectiveDesc !== hostDesc ||
      effectiveName !== queryName;

    const key = pqItemKey(project, queryName);
    this.drafts.set(key, {
      formula,
      description: effectiveDesc,
      name: effectiveName,
      dirty,
    });
    this.emit();
    return dirty;
  }

  public clearDraft(project: string, queryName: string): void {
    if (this.drafts.delete(pqItemKey(project, queryName))) {
      this.emit();
    }
  }

  public isDirty(project: string, queryName: string): boolean {
    return this.drafts.get(pqItemKey(project, queryName))?.dirty === true;
  }

  public getAnalysis(project: string, queryName: string, overrideFormula?: string): MDocumentAnalysis {
    const formula = overrideFormula ?? this.getEffectiveFormula(project, queryName);
    const key = pqItemKey(project, queryName);
    const cached = this.analysisCache.get(key);
    if (cached && cached.formula === formula) {
      return cached.analysis;
    }
    const analysis = parseMDocument(formula);
    this.analysisCache.set(key, { formula, analysis });
    return analysis;
  }

  public setDiagnostics(project: string, queryName: string, diags: readonly MDiagnostic[]): void {
    this.diagnosticsByKey.set(pqItemKey(project, queryName), diags);
    this.emit();
  }

  public getDiagnostics(project: string, queryName: string): readonly MDiagnostic[] {
    return this.diagnosticsByKey.get(pqItemKey(project, queryName)) ?? [];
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
    const diags = diagnoseMDocument(analysis, {
      workbookQueries,
      currentQueryName: queryName,
    });
    this.diagnosticsByKey.set(pqItemKey(project, queryName), diags);
    return diags;
  }
}
