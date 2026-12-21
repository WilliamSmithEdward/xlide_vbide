/*
 * Each workbook's Data Model as the host last read it, what the developer has typed into a
 * measure's tab and not applied, the measures started here and not in Excel yet, and the DAX
 * queries - which belong to no workbook file, so the page keeps them (in localStorage, by workbook).
 */

import { WorkbookItemStore, type ItemListReply, type ItemWorkbook } from "../names/itemStore.js";
import type { DaxFunctionInfo, DaxModelInfo } from "./daxAnalysis.js";
import { readUiPreference, watchUiPreference, writeUiPreference } from "../preferences.js";

export interface DaxColumn {
  readonly name: string;
  readonly dataType: string;
}

export interface DaxTable {
  readonly name: string;
  readonly rows?: number | null;
  readonly columns: readonly DaxColumn[];
}

export interface DaxMeasure {
  /** The tab's name: [Total Sales]. */
  readonly fullName: string;
  readonly name: string;
  readonly table: string;
  readonly formula: string;
  readonly description?: string | null;
  readonly format?: string | null;
  readonly formatKind?: string | null;
  readonly decimals?: number | null;
  readonly thousands?: boolean | null;
  readonly hash: string;
}

export interface DaxRelationship {
  readonly fromTable: string;
  readonly fromColumn: string;
  readonly toTable: string;
  readonly toColumn: string;
  readonly active: boolean;
}

export interface DaxWorkbook extends ItemWorkbook {
  readonly hasModel: boolean;
  readonly tables: readonly DaxTable[];
  readonly measures: readonly DaxMeasure[];
  readonly relationships: readonly DaxRelationship[];
}

export type DaxListReply = ItemListReply<DaxWorkbook>;

export interface DaxMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly project?: string | null;
  readonly name?: string | null;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly workbook?: DaxWorkbook | null;
  readonly line?: number | null;
  readonly column?: number | null;
}

export interface DaxFunctionsReply {
  readonly ok: boolean;
  readonly functions: readonly DaxFunctionInfo[];
  readonly refusal?: string | null;
}

/** A measure started here: its name and table, until an apply makes it Excel's. */
export interface NewMeasure {
  readonly name: string;
  readonly table: string;
}

/** A measure's tab name from its name. Measure names cannot hold brackets, query names here hold none. */
export const measureTabName = (name: string): string => `[${name}]`;

/** Whether a dax tab is a measure's ([Total]) rather than a query's (Query 1). */
export const isMeasureTab = (fullName: string): boolean => fullName.length > 2 && fullName.startsWith("[") && fullName.endsWith("]");

/** A measure's name from its tab's. */
export const measureNameOf = (fullName: string): string => (isMeasureTab(fullName) ? fullName.slice(1, -1) : fullName);

const key = (project: string): string => project.toLowerCase();

export class DaxStore extends WorkbookItemStore<DaxWorkbook, DaxMeasure> {
  private readonly newMeasures = new Map<string, Map<string, NewMeasure>>();
  private queries: Record<string, Record<string, string>> = {};
  private functionList: DaxFunctionInfo[] = [];
  private functionMap = new Map<string, DaxFunctionInfo>();

  constructor() {
    super();
    this.queries = parseQueries(readUiPreference("daxQueries"));
    // The host's copy arrives after the page starts and is the one that counts: the WebView's
    // own storage is per process, so it would lose the queries with every new Excel.
    watchUiPreference("daxQueries", (stored) => {
      writeUiPreference("daxQueries", stored);
      this.queries = parseQueries(stored);
      this.changed();
    });
  }

  protected itemsOf(workbook: DaxWorkbook): readonly DaxMeasure[] {
    return workbook.measures;
  }

  protected textOf(item: DaxMeasure): string {
    return item.formula;
  }

  /** The model as the checks and completion read it, with the measures started here. */
  modelOf(project: string | null | undefined): DaxModelInfo | null {
    const wb = this.findWorkbook(project);
    if (!wb || !wb.hasModel) return null;
    const started = [...(this.newMeasures.get(key(wb.display))?.values() ?? [])]
      .map((one) => ({ name: one.name, table: one.table, formula: this.getEffective(wb.display, measureTabName(one.name)) }));
    return {
      tables: wb.tables,
      measures: [...wb.measures.map((one) => ({ name: one.name, table: one.table, formula: this.getEffective(wb.display, one.fullName), description: one.description ?? null, format: one.format ?? null })), ...started],
    };
  }

  findMeasure(project: string | null | undefined, fullName: string): DaxMeasure | undefined {
    return this.findItem(project, fullName);
  }

  /** A workbook's measures on one table, Excel's and the ones started here, by name. */
  measuresOn(project: string, table: string): { readonly fullName: string; readonly name: string; readonly isNew: boolean }[] {
    const wb = this.findWorkbook(project);
    if (!wb) return [];
    const saved = wb.measures.filter((one) => one.table.toLowerCase() === table.toLowerCase())
      .map((one) => ({ fullName: one.fullName, name: one.name, isNew: false }));
    const started = [...(this.newMeasures.get(key(wb.display))?.values() ?? [])]
      .filter((one) => one.table.toLowerCase() === table.toLowerCase())
      .map((one) => ({ fullName: measureTabName(one.name), name: one.name, isNew: true }));
    return [...saved, ...started].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
  }

  newMeasureOf(project: string | null | undefined, fullName: string): NewMeasure | undefined {
    const wb = this.findWorkbook(project);
    return wb ? this.newMeasures.get(key(wb.display))?.get(measureNameOf(fullName).toLowerCase()) : undefined;
  }

  isNewMeasure(project: string | null | undefined, fullName: string): boolean {
    return this.newMeasureOf(project, fullName) !== undefined;
  }

  /** Starts a measure here: a draft with a name and a table, written by the next apply. */
  startMeasure(project: string, name: string, table: string, formula: string): void {
    const canon = this.canonicalProject(project);
    let started = this.newMeasures.get(key(canon));
    if (!started) {
      started = new Map();
      this.newMeasures.set(key(canon), started);
    }
    started.set(name.toLowerCase(), { name, table });
    this.setDraft(canon, measureTabName(name), formula);
    this.rememberSpelling(canon, measureTabName(name));
    this.changed();
  }

  /** Drops a measure started here, draft and all. */
  dropNewMeasure(project: string, fullName: string): void {
    const canon = this.canonicalProject(project);
    this.newMeasures.get(key(canon))?.delete(measureNameOf(fullName).toLowerCase());
    this.clearDraft(canon, fullName);
    this.changed();
  }

  /** The measure became Excel's: it is no longer only started here. */
  forgetNewMeasure(project: string, fullName: string): void {
    this.newMeasures.get(key(this.canonicalProject(project)))?.delete(measureNameOf(fullName).toLowerCase());
  }

  /** A new measure's draft is dirty even when it says what it started with: nothing is in Excel yet. */
  override isDirty(project: string | null | undefined, fullName: string): boolean {
    return super.isDirty(project, fullName) || this.isNewMeasure(project, fullName);
  }

  override anyDirty(): boolean {
    return super.anyDirty() || [...this.newMeasures.values()].some((one) => one.size > 0);
  }

  /** Every measure with something to apply, by workbook. */
  dirtyMeasures(project?: string): { project: string; fullName: string }[] {
    const seen = new Set<string>();
    const out: { project: string; fullName: string }[] = [];
    const add = (p: string, fullName: string): void => {
      const k = `${key(p)}\0${fullName.toLowerCase()}`;
      if (seen.has(k) || !isMeasureTab(fullName)) return;
      if (project && key(project) !== key(p)) return;
      seen.add(k);
      out.push({ project: p, fullName });
    };
    for (const one of this.dirtyItems()) add(one.project, one.fullName);
    for (const wb of this.getWorkbooks()) {
      for (const started of this.newMeasures.get(key(wb.display))?.values() ?? []) add(wb.display, measureTabName(started.name));
    }
    return out;
  }

  dirtyWorkbooks(): string[] {
    return [...new Set(this.dirtyMeasures().map((one) => one.project))];
  }

  // ---- queries: the page's own, by workbook ----

  queriesOf(project: string): string[] {
    return Object.keys(this.queries[key(this.canonicalProject(project))] ?? {})
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" }));
  }

  queryText(project: string, name: string): string | undefined {
    return this.queries[key(this.canonicalProject(project))]?.[name];
  }

  hasQuery(project: string, name: string): boolean {
    return this.queryText(project, name) !== undefined;
  }

  setQuery(project: string, name: string, text: string): void {
    const k = key(this.canonicalProject(project));
    const was = this.queries[k]?.[name];
    (this.queries[k] ??= {})[name] = text;
    this.saveQueries();
    if (was === undefined) this.changed();
  }

  removeQuery(project: string, name: string): void {
    const k = key(this.canonicalProject(project));
    if (this.queries[k]) {
      delete this.queries[k]![name];
      this.saveQueries();
      this.changed();
    }
  }

  renameQuery(project: string, from: string, to: string): void {
    const k = key(this.canonicalProject(project));
    const text = this.queries[k]?.[from];
    if (text === undefined) return;
    delete this.queries[k]![from];
    this.queries[k]![to] = text;
    this.saveQueries();
    this.changed();
  }

  /** The next free "Query N" in a workbook. */
  nextQueryName(project: string): string {
    const taken = new Set(this.queriesOf(project).map((one) => one.toLowerCase()));
    for (let n = 1; ; n++) {
      if (!taken.has(`query ${n}`)) return `Query ${n}`;
    }
  }

  private saveQueries(): void {
    writeUiPreference("daxQueries", JSON.stringify(this.queries));
  }

  // ---- the engine's functions ----

  setFunctions(functions: readonly DaxFunctionInfo[]): void {
    this.functionList = [...functions];
    this.functionMap = new Map(functions.map((one) => [one.name.toUpperCase(), one]));
    this.changed();
  }

  functions(): readonly DaxFunctionInfo[] {
    return this.functionList;
  }

  functionMapOf(): ReadonlyMap<string, DaxFunctionInfo> {
    return this.functionMap;
  }

  hasFunctions(): boolean {
    return this.functionList.length > 0;
  }

  /** Whether any open workbook has something in its Data Model. */
  anyModel(): boolean {
    return this.getWorkbooks().some((one) => one.hasModel);
  }
}

/** The stored queries, by workbook then name; anything else in the store reads as none. */
function parseQueries(raw: string | null): Record<string, Record<string, string>> {
  if (!raw) return {};
  try {
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return {};
    const out: Record<string, Record<string, string>> = {};
    for (const [book, list] of Object.entries(parsed as Record<string, unknown>)) {
      if (!list || typeof list !== "object" || Array.isArray(list)) continue;
      const kept: Record<string, string> = {};
      for (const [name, text] of Object.entries(list as Record<string, unknown>)) {
        if (typeof text === "string") kept[name] = text;
      }
      out[book] = kept;
    }
    return out;
  } catch {
    return {};
  }
}
