import {
  M_INTRINSICS,
  M_INTRINSIC_MAP,
  M_KEYWORDS,
  M_PRIMITIVE_TYPES,
  getMLibraryCatalog,
  type MLibrarySymbol,
} from "./mCatalog.js";
import { formatMDocument } from "./mFormat.js";
import {
  computeRelatedQueryRewrites,
  computeWorkbookLineage,
  findQueryReferences,
  type MWorkbookQueryRef,
} from "./mLineage.js";
import { parseMDocument, type MOutlineItem, type MQueryKind } from "./mParser.js";
import {
  adaptUpstreamPqDiagnostics,
  type MDiagnostic,
  type UpstreamPqDiagnostic,
  type UpstreamPqGraphCycle,
} from "./pqDiagnosticsProvider.js";

export interface PqAnalyzeResult {
  readonly ok: true;
  readonly queryName: string | null;
  readonly queryKind: MQueryKind;
  readonly diagnosticsSource: "upstream";
  readonly outline: readonly MOutlineItem[];
  readonly diagnostics: readonly MDiagnostic[];
  readonly externalRefs: readonly string[];
  readonly errorCount: number;
  readonly warningCount: number;
  readonly infoCount: number;
}

export interface PqOutlineResult {
  readonly ok: true;
  readonly queryKind: MQueryKind;
  readonly outline: readonly MOutlineItem[];
}

export interface PqLineageNode {
  readonly name: string;
  readonly queryKind: MQueryKind;
  readonly upstream: readonly string[];
  readonly downstream: readonly string[];
  readonly circular: boolean;
}

export interface PqLineageResult {
  readonly ok: true;
  readonly queryCount: number;
  readonly focus: string | null;
  readonly nodes: readonly PqLineageNode[];
  readonly edges: readonly { readonly from: string; readonly to: string }[];
  readonly cycles: readonly string[];
}

export interface PqReferencesResult {
  readonly ok: true;
  readonly name: string;
  readonly count: number;
  readonly references: ReturnType<typeof findQueryReferences>;
}

export interface PqRewriteResult {
  readonly ok: true;
  readonly oldName: string;
  readonly newName: string;
  readonly totalReplacements: number;
  readonly relatedUpdates: readonly {
    readonly name: string;
    readonly formula: string;
    readonly replacements: number;
  }[];
}

export interface PqFormatResult {
  readonly ok: true;
  readonly formatted: string;
  readonly changed: boolean;
}

export interface PqCatalogQuery {
  readonly name?: string;
  readonly namespace?: string;
  readonly prefix?: string;
  readonly search?: string;
  readonly kind?: string;
  readonly limit?: number;
}

export function pqAnalyzeFromUpstream(
  formula: string,
  upstream: readonly UpstreamPqDiagnostic[] = [],
  cycles: readonly UpstreamPqGraphCycle[] = [],
  queryName?: string | null,
): PqAnalyzeResult {
  const analysis = parseMDocument(formula);
  const diagnostics = adaptUpstreamPqDiagnostics(formula, upstream, cycles, queryName ?? undefined);
  let errorCount = 0;
  let warningCount = 0;
  let infoCount = 0;
  for (const d of diagnostics) {
    if (d.severity === "error") errorCount++;
    else if (d.severity === "warning") warningCount++;
    else infoCount++;
  }
  return {
    ok: true,
    queryName: queryName ?? null,
    queryKind: analysis.queryKind,
    diagnosticsSource: "upstream" as const,
    outline: analysis.outline,
    diagnostics,
    externalRefs: [...analysis.externalRefs],
    errorCount,
    warningCount,
    infoCount,
  };
}

export function pqOutline(formula: string): PqOutlineResult {
  const analysis = parseMDocument(formula);
  return {
    ok: true,
    queryKind: analysis.queryKind,
    outline: analysis.outline,
  };
}

export function pqLineage(
  queries: readonly MWorkbookQueryRef[],
  focusName?: string | null,
): PqLineageResult {
  const analyses = new Map(queries.map((q) => [q.name, parseMDocument(q.formula)]));
  const lineage = computeWorkbookLineage(queries, analyses);

  let focus: string | null = null;
  if (focusName && focusName.trim().length > 0) {
    const wanted = focusName.trim().toLowerCase();
    focus = queries.find((q) => q.name.toLowerCase() === wanted)?.name ?? focusName.trim();
  }

  const keepSet = new Set<string>();
  if (focus) {
    // Use separate upstream and downstream visited sets so cyclic graphs never drop downstream nodes.
    const upVisited = new Set<string>();
    const downVisited = new Set<string>();
    const walkUp = (name: string): void => {
      if (upVisited.has(name)) return;
      upVisited.add(name);
      keepSet.add(name);
      for (const up of lineage.get(name)?.upstream ?? []) walkUp(up);
    };
    const walkDown = (name: string): void => {
      if (downVisited.has(name)) return;
      downVisited.add(name);
      keepSet.add(name);
      for (const down of lineage.get(name)?.downstream ?? []) walkDown(down);
    };
    walkUp(focus);
    walkDown(focus);
  }

  const nodes: PqLineageNode[] = [];
  const edges: { from: string; to: string }[] = [];
  const cycles: string[] = [];

  for (const q of queries) {
    if (focus && !keepSet.has(q.name)) continue;
    const entry = lineage.get(q.name) ?? { upstream: [], downstream: [], circular: false };
    const analysis = analyses.get(q.name);
    nodes.push({
      name: q.name,
      queryKind: analysis?.queryKind ?? "query",
      upstream: entry.upstream,
      downstream: entry.downstream,
      circular: entry.circular,
    });
    if (entry.circular) cycles.push(q.name);
    for (const dep of entry.upstream) {
      if (!focus || keepSet.has(dep)) {
        edges.push({ from: dep, to: q.name });
      }
    }
  }

  return {
    ok: true,
    queryCount: queries.length,
    focus,
    nodes,
    edges,
    cycles,
  };
}

export function pqReferences(
  queries: readonly MWorkbookQueryRef[],
  targetName: string,
): PqReferencesResult {
  const canonical =
    queries.find((q) => q.name.toLowerCase() === targetName.toLowerCase())?.name ?? targetName;
  const refs = findQueryReferences(queries, canonical);
  return {
    ok: true,
    name: canonical,
    count: refs.length,
    references: refs,
  };
}

export function pqRewriteReferences(
  queries: readonly MWorkbookQueryRef[],
  oldName: string,
  newName: string,
): PqRewriteResult {
  const canonicalOld =
    queries.find((q) => q.name.toLowerCase() === oldName.toLowerCase())?.name ?? oldName;
  const relatedUpdates = computeRelatedQueryRewrites(queries, canonicalOld, newName);
  let totalReplacements = 0;
  for (const item of relatedUpdates) {
    totalReplacements += item.replacements;
  }

  return {
    ok: true,
    oldName: canonicalOld,
    newName,
    totalReplacements,
    relatedUpdates,
  };
}

export function pqFormat(formula: string): PqFormatResult {
  const formatted = formatMDocument(formula);
  return {
    ok: true,
    formatted,
    changed: formatted !== formula,
  };
}

function describeSymbol(sym: MLibrarySymbol): Record<string, unknown> {
  const catalog = getMLibraryCatalog();
  if (sym.kind === "function") {
    return {
      name: sym.name,
      kind: sym.kind,
      namespace: sym.namespace,
      category: sym.category,
      signature: sym.signature,
      returnType: sym.returnType,
      minArgs: sym.minArgs,
      maxArgs: sym.maxArgs,
      summary: sym.summary,
      parameters: sym.params.map((p) => {
        const enumMembers = p.enumNamespace
          ? (catalog.enumsByNamespace.get(p.enumNamespace) ?? []).map((e) => e.name)
          : undefined;
        return {
          name: p.name,
          type: p.type,
          optional: p.optional,
          nullable: p.nullable,
          ...(p.enumNamespace
            ? { enumNamespace: p.enumNamespace, enumValues: enumMembers ?? [] }
            : {}),
        };
      }),
    };
  }
  return {
    name: sym.name,
    kind: sym.kind,
    namespace: sym.namespace,
    typeName: sym.typeName,
    value: sym.value,
    summary: sym.summary,
  };
}

export function pqCatalog(query: PqCatalogQuery = {}): Record<string, unknown> {
  const catalog = getMLibraryCatalog();
  const name = query.name?.trim() ?? "";
  const namespace = query.namespace?.trim() ?? "";
  const prefix = query.prefix?.trim() ?? "";
  const search = query.search?.trim() ?? "";
  const kind = query.kind?.trim().toLowerCase() ?? "";
  const rawLimit =
    typeof query.limit === "number" && Number.isFinite(query.limit) ? query.limit : 80;
  const limit = Math.max(1, Math.min(1000, Math.floor(rawLimit)));

  if (name.length > 0) {
    const intrinsic = M_INTRINSIC_MAP.get(name.toLowerCase());
    if (intrinsic) {
      return {
        ok: true,
        found: true,
        caseMismatch: intrinsic.name !== name,
        symbol: {
          name: intrinsic.name,
          kind: "intrinsic",
          signature: intrinsic.signature,
          summary: intrinsic.summary,
        },
      };
    }

    const exact =
      catalog.byName.get(name) ??
      (catalog.byLowerName.has(name.toLowerCase())
        ? catalog.byName.get(catalog.byLowerName.get(name.toLowerCase())!)
        : undefined);
    if (exact) {
      return {
        ok: true,
        found: true,
        caseMismatch: exact.name !== name,
        symbol: describeSymbol(exact),
      };
    }

    // Check if the caller named a namespace or enum group (e.g. "JoinKind" or "Table")
    const nsMatch = catalog.namespaces.find((ns) => ns.toLowerCase() === name.toLowerCase());
    if (nsMatch) {
      const members = catalog.byNamespace.get(nsMatch) ?? [];
      return {
        ok: true,
        found: true,
        isNamespace: true,
        namespace: nsMatch,
        description: catalog.namespaceDescription(nsMatch),
        memberCount: members.length,
        members: members.map((m) =>
          m.kind === "function"
            ? { name: m.name, kind: m.kind, signature: m.signature, returnType: m.returnType }
            : { name: m.name, kind: m.kind, typeName: m.typeName, value: m.value },
        ),
      };
    }

    return {
      ok: true,
      found: false,
      name,
      detail: `No Power Query M symbol or namespace named '${name}'. Try action=catalog&search=${encodeURIComponent(name)}.`,
    };
  }

  if (namespace.length > 0 || prefix.length > 0 || search.length > 0 || kind.length > 0) {
    const nsLower = namespace.toLowerCase();
    const prefixLower = prefix.toLowerCase();
    const searchLower = search.toLowerCase();

    const matches: Record<string, unknown>[] = [];
    for (const sym of catalog.all) {
      if (nsLower && sym.namespace.toLowerCase() !== nsLower) continue;
      if (kind && sym.kind !== kind) continue;
      if (prefixLower && !sym.name.toLowerCase().startsWith(prefixLower)) continue;
      if (searchLower) {
        const hay =
          sym.kind === "function"
            ? `${sym.name} ${sym.category} ${sym.signature} ${sym.summary}`.toLowerCase()
            : `${sym.name} ${sym.typeName} ${sym.summary}`.toLowerCase();
        if (!hay.includes(searchLower)) continue;
      }
      matches.push(
        sym.kind === "function"
          ? {
              name: sym.name,
              kind: sym.kind,
              namespace: sym.namespace,
              signature: sym.signature,
              returnType: sym.returnType,
            }
          : {
              name: sym.name,
              kind: sym.kind,
              namespace: sym.namespace,
              typeName: sym.typeName,
              value: sym.value,
            },
      );
    }

    if (!nsLower && (!kind || kind === "intrinsic")) {
      for (const intr of M_INTRINSICS) {
        if (prefixLower && !intr.name.toLowerCase().startsWith(prefixLower)) continue;
        if (
          searchLower &&
          !`${intr.name} ${intr.signature} ${intr.summary}`.toLowerCase().includes(searchLower)
        )
          continue;
        matches.push({
          name: intr.name,
          kind: "intrinsic",
          signature: intr.signature,
          summary: intr.summary,
        });
      }
    }

    return {
      ok: true,
      totalMatches: matches.length,
      count: Math.min(matches.length, limit),
      truncated: matches.length > limit,
      items: matches.slice(0, limit),
    };
  }

  let typeCount = 0;
  let enumCount = 0;
  let constantCount = 0;
  for (const c of catalog.constants) {
    if (c.kind === "type") typeCount++;
    else if (c.kind === "enum") enumCount++;
    else constantCount++;
  }

  return {
    ok: true,
    total: catalog.all.length,
    functionCount: catalog.functions.length,
    typeCount,
    enumCount,
    constantCount,
    intrinsicCount: M_INTRINSICS.length,
    namespaceCount: catalog.namespaces.length,
    keywords: M_KEYWORDS,
    primitiveTypes: M_PRIMITIVE_TYPES,
    intrinsics: M_INTRINSICS.map((i) => ({ name: i.name, signature: i.signature })),
    namespaces: catalog.namespaces.map((ns) => ({
      name: ns,
      count: catalog.byNamespace.get(ns)?.length ?? 0,
      description: catalog.namespaceDescription(ns),
    })),
  };
}
