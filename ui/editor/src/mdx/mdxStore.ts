/*
 * MDX's page state: each workbook's Data Model PivotTables and their named sets as the host last
 * read them, what has been typed into a set's tab and not applied, the sets started here, each
 * workbook's cube (for completion and the checks), the engine's MDX functions, and the MDX
 * queries - which belong to no workbook file, so the page keeps them (in the native preference
 * store, by workbook, as DAX's are).
 */

import { WorkbookItemStore, type ItemListReply, type ItemWorkbook } from "../names/itemStore.js";
import { readUiPreference, watchUiPreference, writeUiPreference } from "../preferences.js";
import type { MdxCubeInfo, MdxFunctionForm, MdxHierarchyInfo, MdxMeasureInfo, MdxDimensionInfo } from "./mdxAnalysis.js";

export interface MdxSet {
  /** The tab's name: [Top Two] @ Pivot!PT1. */
  readonly fullName: string;
  /** In brackets, as Excel names it: [Top Two]. */
  readonly name: string;
  readonly sheet: string;
  readonly pivot: string;
  readonly formula: string;
  readonly dynamic: boolean;
  readonly displayFolder?: string | null;
  readonly placed: boolean;
  readonly hash: string;
}

export interface MdxPivot {
  readonly sheet: string;
  readonly name: string;
  /** The query the PivotTable runs now. */
  readonly mdx?: string | null;
}

export interface MdxWorkbook extends ItemWorkbook {
  readonly hasModel: boolean;
  readonly pivots: readonly MdxPivot[];
  readonly sets: readonly MdxSet[];
  /** Excel was too busy to answer: ask again in a moment. */
  readonly busy?: boolean | null;
}

export type MdxListReply = ItemListReply<MdxWorkbook>;

export interface MdxMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly project?: string | null;
  readonly name?: string | null;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly workbook?: MdxWorkbook | null;
  readonly line?: number | null;
  readonly column?: number | null;
}

export interface MdxSchemaReply {
  readonly ok: boolean;
  readonly project?: string | null;
  readonly cube: string;
  readonly dimensions: readonly MdxDimensionInfo[];
  readonly hierarchies: readonly MdxHierarchyInfo[];
  readonly measures: readonly MdxMeasureInfo[];
  readonly refusal?: string | null;
  readonly busy?: boolean | null;
}

export interface MdxFunctionsReply {
  readonly ok: boolean;
  readonly functions: readonly MdxFunctionForm[];
  readonly refusal?: string | null;
  readonly busy?: boolean | null;
}

/** A set started here: where it goes, until an apply makes it Excel's. */
export interface NewSet {
  readonly name: string;
  readonly sheet: string;
  readonly pivot: string;
  readonly dynamic: boolean;
}

/** The separator between a set and its PivotTable in a tab's name (MdxEngine.SetTabSeparator). */
const SET_TAB_SEPARATOR = " @ ";

/** A set's tab name: [Top Two] @ Pivot!PT1. */
export const setTabName = (name: string, sheet: string, pivot: string): string => `${bracketed(name)}${SET_TAB_SEPARATOR}${sheet}!${pivot}`;

/** Whether an mdx tab is a set's ([Top Two] @ Pivot!PT1) rather than a query's (MDX Query 1). */
export const isSetTab = (fullName: string): boolean => fullName.startsWith("[") && fullName.lastIndexOf(SET_TAB_SEPARATOR) > 0;

/** A set's name, in brackets, from its tab's. */
export const setNameOf = (fullName: string): string => {
  const at = fullName.lastIndexOf(SET_TAB_SEPARATOR);
  return at > 0 ? fullName.slice(0, at) : fullName;
};

/** Where a set's tab says it lives: the sheet and the PivotTable. */
export const setPlaceOf = (fullName: string): { sheet: string; pivot: string } | null => {
  const at = fullName.lastIndexOf(SET_TAB_SEPARATOR);
  if (at < 0) return null;
  const place = fullName.slice(at + SET_TAB_SEPARATOR.length);
  const bang = place.lastIndexOf("!");
  return bang > 0 ? { sheet: place.slice(0, bang), pivot: place.slice(bang + 1) } : null;
};

/** A name in brackets: Top Two and [Top Two] are both [Top Two]. */
export function bracketed(name: string): string {
  const trimmed = name.trim();
  return trimmed.startsWith("[") && trimmed.endsWith("]") ? trimmed : `[${trimmed.replace(/]/g, "]]")}]`;
}

const key = (project: string): string => project.toLowerCase();

export class MdxStore extends WorkbookItemStore<MdxWorkbook, MdxSet> {
  private readonly newSets = new Map<string, Map<string, NewSet>>();
  private readonly cubes = new Map<string, MdxCubeInfo>();
  private queries: Record<string, Record<string, string>> = {};
  private functionList: MdxFunctionForm[] = [];
  private functionMap = new Map<string, MdxFunctionForm[]>();

  constructor() {
    super();
    this.queries = parseQueries(readUiPreference("mdxQueries"));
    // The host's copy is the one that counts: the WebView's own storage is per process.
    watchUiPreference("mdxQueries", (stored) => {
      writeUiPreference("mdxQueries", stored);
      this.queries = parseQueries(stored);
      this.changed();
    });
  }

  protected itemsOf(workbook: MdxWorkbook): readonly MdxSet[] {
    return workbook.sets;
  }

  protected textOf(item: MdxSet): string {
    return item.formula;
  }

  findSet(project: string | null | undefined, fullName: string): MdxSet | undefined {
    return this.findItem(project, fullName);
  }

  /** A workbook's PivotTables on its model. */
  pivotsOf(project: string): readonly MdxPivot[] {
    return this.findWorkbook(project)?.pivots ?? [];
  }

  /** One PivotTable's sets, Excel's and the ones started here, by name. */
  setsOn(project: string, sheet: string, pivot: string): { readonly fullName: string; readonly name: string; readonly isNew: boolean; readonly placed: boolean }[] {
    const wb = this.findWorkbook(project);
    if (!wb) return [];
    const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
    const saved = wb.sets.filter((one) => same(one.sheet, sheet) && same(one.pivot, pivot))
      .map((one) => ({ fullName: one.fullName, name: one.name, isNew: false, placed: one.placed }));
    const started = [...(this.newSets.get(key(wb.display))?.values() ?? [])]
      .filter((one) => same(one.sheet, sheet) && same(one.pivot, pivot))
      .map((one) => ({ fullName: setTabName(one.name, one.sheet, one.pivot), name: one.name, isNew: true, placed: false }));
    return [...saved, ...started].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
  }

  /** Names of the sets a PivotTable has, for the checks of one of its sets' formulas. */
  setNamesOn(project: string, sheet: string, pivot: string): string[] {
    return this.setsOn(project, sheet, pivot).map((one) => one.name);
  }

  newSetOf(project: string | null | undefined, fullName: string): NewSet | undefined {
    const wb = this.findWorkbook(project);
    return wb ? this.newSets.get(key(wb.display))?.get(fullName.toLowerCase()) : undefined;
  }

  isNewSet(project: string | null | undefined, fullName: string): boolean {
    return this.newSetOf(project, fullName) !== undefined;
  }

  startSet(project: string, set: NewSet, formula: string): string {
    const canon = this.canonicalProject(project);
    const fullName = setTabName(set.name, set.sheet, set.pivot);
    let started = this.newSets.get(key(canon));
    if (!started) {
      started = new Map();
      this.newSets.set(key(canon), started);
    }
    started.set(fullName.toLowerCase(), { ...set, name: bracketed(set.name) });
    this.setDraft(canon, fullName, formula);
    this.rememberSpelling(canon, fullName);
    this.changed();
    return fullName;
  }

  dropNewSet(project: string, fullName: string): void {
    const canon = this.canonicalProject(project);
    this.newSets.get(key(canon))?.delete(fullName.toLowerCase());
    this.clearDraft(canon, fullName);
    this.changed();
  }

  forgetNewSet(project: string, fullName: string): void {
    this.newSets.get(key(this.canonicalProject(project)))?.delete(fullName.toLowerCase());
  }

  override isDirty(project: string | null | undefined, fullName: string): boolean {
    return super.isDirty(project, fullName) || this.isNewSet(project, fullName);
  }

  override anyDirty(): boolean {
    return super.anyDirty() || [...this.newSets.values()].some((one) => one.size > 0);
  }

  /** Every set with something to apply, by workbook. */
  dirtySets(project?: string): { project: string; fullName: string }[] {
    const seen = new Set<string>();
    const out: { project: string; fullName: string }[] = [];
    const add = (p: string, fullName: string): void => {
      const k = `${key(p)}\0${fullName.toLowerCase()}`;
      if (seen.has(k) || !isSetTab(fullName)) return;
      if (project && key(project) !== key(p)) return;
      seen.add(k);
      out.push({ project: p, fullName });
    };
    for (const one of this.dirtyItems()) add(one.project, one.fullName);
    for (const wb of this.getWorkbooks()) {
      for (const started of this.newSets.get(key(wb.display))?.values() ?? []) add(wb.display, setTabName(started.name, started.sheet, started.pivot));
    }
    return out;
  }

  dirtyWorkbooks(): string[] {
    return [...new Set(this.dirtySets().map((one) => one.project))];
  }

  // ---- the cube ----

  setCube(project: string, cube: MdxCubeInfo): void {
    this.cubes.set(key(this.canonicalProject(project)), cube);
    this.changed();
  }

  cubeOf(project: string | null | undefined): MdxCubeInfo | null {
    if (!project) return null;
    return this.cubes.get(key(this.canonicalProject(project))) ?? null;
  }

  hasCube(project: string): boolean {
    return this.cubes.has(key(this.canonicalProject(project)));
  }

  forgetCube(project: string): void {
    this.cubes.delete(key(this.canonicalProject(project)));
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

  /** The next free "MDX Query N" in a workbook. */
  nextQueryName(project: string): string {
    const taken = new Set(this.queriesOf(project).map((one) => one.toLowerCase()));
    for (let n = 1; ; n++) {
      if (!taken.has(`mdx query ${n}`)) return `MDX Query ${n}`;
    }
  }

  private saveQueries(): void {
    writeUiPreference("mdxQueries", JSON.stringify(this.queries));
  }

  // ---- the engine's functions ----

  setFunctions(functions: readonly MdxFunctionForm[]): void {
    this.functionList = [...functions];
    this.functionMap = new Map();
    for (const one of functions) {
      const k = one.name.toUpperCase();
      const forms = this.functionMap.get(k);
      if (forms) forms.push(one);
      else this.functionMap.set(k, [one]);
    }
    this.changed();
  }

  functions(): readonly MdxFunctionForm[] {
    return this.functionList;
  }

  functionMapOf(): ReadonlyMap<string, readonly MdxFunctionForm[]> {
    return this.functionMap;
  }

  hasFunctions(): boolean {
    return this.functionList.length > 0;
  }

  anyModel(): boolean {
    return this.getWorkbooks().some((one) => one.hasModel);
  }
}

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
