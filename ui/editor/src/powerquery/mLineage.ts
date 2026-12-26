import { compareLocaleStrings } from "../i18n.js";
import { formatMIdentifier } from "./mCatalog";
import { parseMDocument, resolveBindingInScope, type MDocumentAnalysis } from "./mParser";

export interface MWorkbookQueryRef {
  readonly name: string;
  readonly formula: string;
}

export interface MQueryLineage {
  readonly upstream: readonly string[];
  readonly downstream: readonly string[];
  readonly circular: boolean;
}

export interface MReferenceMatch {
  readonly queryName: string;
  readonly line: number;
  readonly column: number;
  readonly endLine: number;
  readonly endColumn: number;
  readonly start: number;
  readonly end: number;
  readonly preview: string;
}

/**
 * Computes direct upstream (queries referenced by `targetName`) and direct downstream
 * (queries that reference `targetName`), plus cycle detection across the workbook's queries.
 */
export function computeWorkbookLineage(
  queries: readonly MWorkbookQueryRef[],
  cachedAnalyses?: ReadonlyMap<string, MDocumentAnalysis>,
): Map<string, MQueryLineage> {
  const names = new Set(queries.map((q) => q.name));
  const upstreamMap = new Map<string, string[]>();
  const downstreamMap = new Map<string, string[]>();

  for (const q of queries) {
    upstreamMap.set(q.name, []);
    downstreamMap.set(q.name, []);
  }

  for (const q of queries) {
    const analysis = cachedAnalyses?.get(q.name) ?? parseMDocument(q.formula);
    const deps: string[] = [];
    for (const ref of analysis.externalRefs) {
      if (ref !== q.name && names.has(ref)) {
        deps.push(ref);
      }
    }
    deps.sort((a, b) => compareLocaleStrings(a, b));
    upstreamMap.set(q.name, deps);
    for (const dep of deps) {
      downstreamMap.get(dep)?.push(q.name);
    }
  }

  for (const list of downstreamMap.values()) {
    list.sort((a, b) => compareLocaleStrings(a, b));
  }

  const hasCycle = (start: string): boolean => {
    const visited = new Set<string>();
    const stack = [...(upstreamMap.get(start) ?? [])];
    while (stack.length > 0) {
      const cur = stack.pop()!;
      if (cur === start) return true;
      if (visited.has(cur)) continue;
      visited.add(cur);
      for (const next of upstreamMap.get(cur) ?? []) {
        stack.push(next);
      }
    }
    return false;
  };

  const result = new Map<string, MQueryLineage>();
  for (const q of queries) {
    result.set(q.name, {
      upstream: upstreamMap.get(q.name) ?? [],
      downstream: downstreamMap.get(q.name) ?? [],
      circular: hasCycle(q.name),
    });
  }
  return result;
}

/**
 * Finds all references to `targetQueryName` across every query in the workbook
 * (excluding references shadowed by a local `let` step or parameter of the same name).
 */
export function findQueryReferences(
  queries: readonly MWorkbookQueryRef[],
  targetQueryName: string,
): MReferenceMatch[] {
  const matches: MReferenceMatch[] = [];
  for (const q of queries) {
    const analysis = parseMDocument(q.formula);
    let lines: string[] | null = null;
    for (const ref of analysis.identifierRefs) {
      if (ref.token.value !== targetQueryName) continue;
      if (
        resolveBindingInScope(
          analysis.scopes,
          ref.scopeId,
          targetQueryName,
          ref.excludeBindingStarts,
        )
      )
        continue;
      if (!lines) lines = q.formula.split(/\r?\n/);
      matches.push({
        queryName: q.name,
        line: ref.token.startLine,
        column: ref.token.startColumn,
        endLine: ref.token.endLine,
        endColumn: ref.token.endColumn,
        start: ref.token.start,
        end: ref.token.end,
        preview: (lines[ref.token.startLine - 1] ?? "").trim(),
      });
    }
  }
  return matches;
}

/**
 * Rewrites every non-shadowed reference to `oldName` inside `formula` to `newName`,
 * applying M `#"..."` identifier quoting automatically when needed.
 */
export function rewriteQueryReferences(
  formula: string,
  oldName: string,
  newName: string,
): { formula: string; count: number } {
  if (oldName === newName) return { formula, count: 0 };
  const analysis = parseMDocument(formula);
  const replacement = formatMIdentifier(newName);
  const edits: { start: number; end: number }[] = [];

  for (const ref of analysis.identifierRefs) {
    if (ref.token.value !== oldName) continue;
    if (resolveBindingInScope(analysis.scopes, ref.scopeId, oldName, ref.excludeBindingStarts))
      continue;
    edits.push({ start: ref.token.start, end: ref.token.end });
  }

  if (edits.length === 0) return { formula, count: 0 };
  edits.sort((a, b) => a.start - b.start);
  const chunks: string[] = [];
  let cursor = 0;
  for (const edit of edits) {
    chunks.push(formula.slice(cursor, edit.start), replacement);
    cursor = edit.end;
  }
  chunks.push(formula.slice(cursor));
  return { formula: chunks.join(""), count: edits.length };
}

export interface MRelatedQueryRewrite {
  name: string;
  formula: string;
  replacements: number;
}

/**
 * Rewrites non-shadowed references to `oldName` across `queries`, returning only queries whose
 * formula changed (and renaming any self-entry matching `oldName` case-insensitively to `newName`).
 */
export function computeRelatedQueryRewrites(
  queries: readonly { name: string; formula: string }[],
  oldName: string,
  newName: string,
): MRelatedQueryRewrite[] {
  const canonicalOld =
    queries.find((q) => q.name.toLowerCase() === oldName.toLowerCase())?.name ?? oldName;
  if (canonicalOld === newName) return [];
  const oldLower = canonicalOld.toLowerCase();
  const updates: MRelatedQueryRewrite[] = [];
  for (const q of queries) {
    const rewritten = rewriteQueryReferences(q.formula, canonicalOld, newName);
    if (rewritten.count > 0) {
      updates.push({
        name: q.name.toLowerCase() === oldLower ? newName : q.name,
        formula: rewritten.formula,
        replacements: rewritten.count,
      });
    }
  }
  return updates;
}
