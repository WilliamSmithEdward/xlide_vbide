/*
 * Cross-module VBA Call Graph, Call Hierarchy, and Module Dependency Graph (pure, no Monaco/DOM).
 *
 * Scans project module texts to build:
 *   1. Incoming & Outgoing Call Hierarchy trees for any procedure (with cycle detection and
 *      entry-point detection for Workbook/Worksheet/UserForm/Click/Auto_* handlers).
 *   2. Module-to-Module Dependency Graph with Tarjan strongly-connected-component (SCC)
 *      circular dependency detection, hub/isolated classification, and Mermaid/SVG export.
 */

import { compareLocaleStrings } from "./i18n.js";
import {
  stripVbaLineStringsAndComments,
  VBA_PROC_END_RE,
  VBA_PROC_START_RE,
} from "./procedureat.js";
export { stripVbaLineStringsAndComments as stripStringsAndComments } from "./procedureat.js";
import { escapeMermaidLabel, MERMAID_RESERVED_IDS, type ReferenceMapData } from "./referencemap.js";

export interface CallGraphModuleInput {
  project?: string | null;
  module: string;
  source: string;
}

export interface ProcedureDef {
  project: string | null;
  module: string;
  name: string;
  kind: "Sub" | "Function" | "Property Get" | "Property Let" | "Property Set";
  scope: "Public" | "Private" | "Friend";
  startLine: number;
  endLine: number;
  isEntryPoint: boolean;
}

export interface CallSite {
  fromProject: string | null;
  fromModule: string;
  fromProcedure: string;
  fromLine: number;
  toProject: string | null;
  toModule: string;
  toProcedure: string;
  toLine: number;
  snippet: string;
}

export interface CallHierarchyNode {
  project: string | null;
  module: string;
  procedure: string;
  line: number;
  callSiteLine: number | null;
  snippet: string;
  isEntryPoint: boolean;
  isCycle: boolean;
  children: CallHierarchyNode[];
}

export interface ModuleDependencyNode {
  project: string | null;
  module: string;
  procedureCount: number;
  inDegree: number;
  outDegree: number;
  inCycle: boolean;
  isHub: boolean;
  isIsolated: boolean;
}

export interface ModuleDependencyEdge {
  from: string;
  to: string;
  callCount: number;
  inCycle: boolean;
  calls: { fromProcedure: string; toProcedure: string; line: number }[];
}

export interface ModuleDependencyGraph {
  nodes: ModuleDependencyNode[];
  edges: ModuleDependencyEdge[];
  cycles: string[][];
}

export interface ProjectCallGraph {
  procedures: ProcedureDef[];
  callSites: CallSite[];
}

const ENTRY_POINT_RE =
  /^(?:Workbook_|Worksheet_|UserForm_|Auto_Open$|Auto_Close$|AutoExec$|.*_(?:Click|Change|Initialize|Activate|Deactivate|BeforeClose|BeforeSave|SelectionChange|DblClick)$)/i;

const VBA_KEYWORDS = new Set([
  "if",
  "then",
  "else",
  "elseif",
  "end",
  "for",
  "to",
  "step",
  "next",
  "each",
  "in",
  "do",
  "while",
  "wend",
  "loop",
  "until",
  "select",
  "case",
  "with",
  "dim",
  "redim",
  "preserve",
  "const",
  "set",
  "let",
  "call",
  "sub",
  "function",
  "property",
  "get",
  "public",
  "private",
  "friend",
  "static",
  "byval",
  "byref",
  "optional",
  "paramarray",
  "as",
  "new",
  "nothing",
  "true",
  "false",
  "null",
  "empty",
  "and",
  "or",
  "not",
  "xor",
  "mod",
  "is",
  "like",
  "on",
  "error",
  "goto",
  "resume",
  "exit",
  "option",
  "explicit",
  "compare",
  "base",
  "debug",
  "print",
  "msgbox",
  "me",
  "err",
  "cstr",
  "clng",
  "cint",
  "cdbl",
  "cbool",
  "cdate",
  "ccur",
  "cvar",
  "len",
  "left",
  "right",
  "mid",
  "trim",
  "ltrim",
  "rtrim",
  "ucase",
  "lcase",
  "instr",
  "replace",
  "split",
  "join",
  "ubound",
  "lbound",
  "isarray",
  "isempty",
  "isnull",
  "isnumeric",
  "isobject",
  "typename",
  "vartype",
  "iif",
  "format",
  "array",
  "val",
  "str",
  "chr",
  "asc",
  "timer",
  "now",
  "date",
  "time",
  "doevents",
]);

function procKey(module: string, proc: string): string {
  return `${module.toLowerCase()}\u0000${proc.toLowerCase()}`;
}

/** Scans all modules to extract procedures and resolved intra/inter-module call sites. */
export function buildProjectCallGraph(modules: readonly CallGraphModuleInput[]): ProjectCallGraph {
  const procedures: ProcedureDef[] = [];
  const linesByModule = new Map<
    string,
    { project: string | null; module: string; lines: string[] }
  >();

  for (const mod of modules) {
    const lines = mod.source.split(/\r?\n/);
    linesByModule.set(mod.module.toLowerCase(), {
      project: mod.project ?? null,
      module: mod.module,
      lines,
    });

    let current: ProcedureDef | null = null;
    for (let i = 0; i < lines.length; i++) {
      const lineNo = i + 1;
      const raw = lines[i] ?? "";
      if (!current) {
        const m = raw.match(VBA_PROC_START_RE);
        if (m) {
          const scopeRaw = (m[1] ?? "Public").toLowerCase();
          const scope: ProcedureDef["scope"] =
            scopeRaw === "private" ? "Private" : scopeRaw === "friend" ? "Friend" : "Public";
          const kindNorm = (m[2] ?? "Sub").replace(/\s+/g, " ");
          const kind = (
            kindNorm.toLowerCase() === "sub"
              ? "Sub"
              : kindNorm.toLowerCase() === "function"
                ? "Function"
                : kindNorm.toLowerCase() === "property get"
                  ? "Property Get"
                  : kindNorm.toLowerCase() === "property let"
                    ? "Property Let"
                    : "Property Set"
          ) as ProcedureDef["kind"];
          const name = m[3] ?? "";
          current = {
            project: mod.project ?? null,
            module: mod.module,
            name,
            kind,
            scope,
            startLine: lineNo,
            endLine: lineNo,
            isEntryPoint: ENTRY_POINT_RE.test(name),
          };
        }
      } else if (VBA_PROC_END_RE.test(raw)) {
        current.endLine = lineNo;
        procedures.push(current);
        current = null;
      }
    }
    if (current) {
      current.endLine = lines.length;
      procedures.push(current);
    }
  }

  // Index procedures by lowercase name and by module+name.
  const byName = new Map<string, ProcedureDef[]>();
  const byModAndName = new Map<string, ProcedureDef>();
  for (const p of procedures) {
    const low = p.name.toLowerCase();
    const list = byName.get(low) ?? [];
    list.push(p);
    byName.set(low, list);
    byModAndName.set(procKey(p.module, p.name), p);
  }

  const callSites: CallSite[] = [];
  const identRe = /(?:([\p{L}_][\p{L}\p{N}\p{M}_]*)\s*\.\s*)?([\p{L}_][\p{L}\p{N}\p{M}_]*)/gu;

  for (const caller of procedures) {
    const entry = linesByModule.get(caller.module.toLowerCase());
    if (!entry) continue;
    const seenOnLine = new Set<string>();

    // Walk body lines (skip the signature header line itself).
    for (let lineNo = caller.startLine + 1; lineNo < caller.endLine; lineNo++) {
      const rawLine = entry.lines[lineNo - 1] ?? "";
      const cleaned = stripVbaLineStringsAndComments(rawLine);
      if (!cleaned.trim()) continue;
      // Skip Dim / Const / ReDim declaration lines.
      if (/^\s*(?:Dim|Const|Static|ReDim)\b/i.test(cleaned)) continue;

      seenOnLine.clear();
      identRe.lastIndex = 0;
      let match: RegExpExecArray | null;
      while ((match = identRe.exec(cleaned)) !== null) {
        const qualifier = match[1] ?? null;
        const name = match[2] ?? "";
        const lowName = name.toLowerCase();
        if (VBA_KEYWORDS.has(lowName)) continue;

        // Avoid matching the LHS of a Function/Property return assignment (`FuncName = ...`).
        const afterIdx = match.index + match[0].length;
        const rest = cleaned.slice(afterIdx);
        if (!qualifier && lowName === caller.name.toLowerCase() && /^\s*=/.test(rest)) {
          continue;
        }

        let target: ProcedureDef | undefined;
        if (qualifier) {
          if (qualifier.toLowerCase() === "me") {
            target = byModAndName.get(procKey(caller.module, name));
          } else {
            target = byModAndName.get(procKey(qualifier, name));
          }
        } else {
          // Prefer same-module match first, then unique or public project match.
          const sameMod = byModAndName.get(procKey(caller.module, name));
          if (sameMod) {
            target = sameMod;
          } else {
            const candidates = byName.get(lowName);
            if (candidates && candidates.length > 0) {
              target =
                candidates.find((c) => c.scope !== "Private") ??
                (candidates.length === 1 ? candidates[0] : undefined);
            }
          }
        }

        if (!target) continue;
        // Skip self-name unless explicitly invoked with parentheses or Call.
        if (
          target.module.toLowerCase() === caller.module.toLowerCase() &&
          target.name.toLowerCase() === caller.name.toLowerCase() &&
          !/^\s*\(/.test(rest) &&
          !/\bCall\s+$/i.test(cleaned.slice(0, match.index))
        ) {
          continue;
        }

        const dedupeKey = `${lineNo}:${procKey(target.module, target.name)}`;
        if (seenOnLine.has(dedupeKey)) continue;
        seenOnLine.add(dedupeKey);

        callSites.push({
          fromProject: caller.project,
          fromModule: caller.module,
          fromProcedure: caller.name,
          fromLine: lineNo,
          toProject: target.project,
          toModule: target.module,
          toProcedure: target.name,
          toLine: target.startLine,
          snippet: rawLine.trim(),
        });
      }
    }
  }

  return { procedures, callSites };
}

/** Builds a recursive Incoming or Outgoing Call Hierarchy tree with cycle detection. */
export function buildCallHierarchy(
  graph: ProjectCallGraph,
  targetModule: string,
  targetProcedure: string,
  direction: "incoming" | "outgoing",
  maxDepth = 8,
): CallHierarchyNode | null {
  const rootDef =
    graph.procedures.find(
      (p) =>
        p.module.toLowerCase() === targetModule.toLowerCase() &&
        p.name.toLowerCase() === targetProcedure.toLowerCase(),
    ) ?? graph.procedures.find((p) => p.name.toLowerCase() === targetProcedure.toLowerCase());

  if (!rootDef) {
    return null;
  }

  const procMap = new Map<string, ProcedureDef>();
  for (const p of graph.procedures) {
    procMap.set(procKey(p.module, p.name), p);
  }

  const expand = (
    def: ProcedureDef,
    callSiteLine: number | null,
    snippet: string,
    ancestors: Set<string>,
    depth: number,
  ): CallHierarchyNode => {
    const children: CallHierarchyNode[] = [];

    if (depth < maxDepth) {
      const edges =
        direction === "incoming"
          ? graph.callSites.filter(
              (c) =>
                c.toModule.toLowerCase() === def.module.toLowerCase() &&
                c.toProcedure.toLowerCase() === def.name.toLowerCase(),
            )
          : graph.callSites.filter(
              (c) =>
                c.fromModule.toLowerCase() === def.module.toLowerCase() &&
                c.fromProcedure.toLowerCase() === def.name.toLowerCase(),
            );

      // Deduplicate repeated calls to the same procedure at the same level (keep earliest line).
      const seenChild = new Set<string>();
      for (const edge of edges) {
        const nextMod = direction === "incoming" ? edge.fromModule : edge.toModule;
        const nextProc = direction === "incoming" ? edge.fromProcedure : edge.toProcedure;
        const nextKey = procKey(nextMod, nextProc);
        if (seenChild.has(nextKey)) continue;
        seenChild.add(nextKey);

        const nextDef = procMap.get(nextKey);
        if (!nextDef) continue;

        if (ancestors.has(nextKey)) {
          children.push({
            project: nextDef.project,
            module: nextDef.module,
            procedure: nextDef.name,
            line: nextDef.startLine,
            callSiteLine: edge.fromLine,
            snippet: edge.snippet,
            isEntryPoint: nextDef.isEntryPoint,
            isCycle: true,
            children: [],
          });
        } else {
          const nextAncestors = new Set(ancestors);
          nextAncestors.add(nextKey);
          children.push(expand(nextDef, edge.fromLine, edge.snippet, nextAncestors, depth + 1));
        }
      }
    }

    return {
      project: def.project,
      module: def.module,
      procedure: def.name,
      line: def.startLine,
      callSiteLine,
      snippet,
      isEntryPoint: def.isEntryPoint,
      isCycle: false,
      children,
    };
  };

  const rootKey = procKey(rootDef.module, rootDef.name);
  return expand(rootDef, null, "", new Set([rootKey]), 0);
}

/** Computes a Module-to-Module Dependency Graph with Tarjan SCC circular dependency detection. */
export function buildModuleDependencyGraph(
  modules: readonly CallGraphModuleInput[],
  graph?: ProjectCallGraph,
): ModuleDependencyGraph {
  const cg = graph ?? buildProjectCallGraph(modules);

  const procCountByMod = new Map<string, number>();
  const projectByMod = new Map<string, string | null>();
  const canonicalName = new Map<string, string>();

  for (const m of modules) {
    const low = m.module.toLowerCase();
    canonicalName.set(low, m.module);
    projectByMod.set(low, m.project ?? null);
    procCountByMod.set(low, 0);
  }
  for (const p of cg.procedures) {
    const low = p.module.toLowerCase();
    canonicalName.set(low, p.module);
    procCountByMod.set(low, (procCountByMod.get(low) ?? 0) + 1);
  }

  // Aggregate cross-module edges.
  const edgeMap = new Map<string, ModuleDependencyEdge>();
  const adj = new Map<string, Set<string>>();
  for (const name of canonicalName.values()) {
    adj.set(name, new Set());
  }

  for (const site of cg.callSites) {
    const fromLow = site.fromModule.toLowerCase();
    const toLow = site.toModule.toLowerCase();
    if (fromLow === toLow) continue;
    const from = canonicalName.get(fromLow) ?? site.fromModule;
    const to = canonicalName.get(toLow) ?? site.toModule;
    const key = `${from}\u0000${to}`;
    const edge = edgeMap.get(key) ?? {
      from,
      to,
      callCount: 0,
      inCycle: false,
      calls: [],
    };
    edge.callCount++;
    edge.calls.push({
      fromProcedure: site.fromProcedure,
      toProcedure: site.toProcedure,
      line: site.fromLine,
    });
    edgeMap.set(key, edge);
    if (!adj.has(from)) adj.set(from, new Set());
    adj.get(from)!.add(to);
  }

  // Tarjan's Strongly Connected Components to find all circular module dependencies.
  let index = 0;
  const indices = new Map<string, number>();
  const lowlink = new Map<string, number>();
  const onStack = new Set<string>();
  const stack: string[] = [];
  const cycles: string[][] = [];

  const strongConnect = (v: string): void => {
    indices.set(v, index);
    lowlink.set(v, index);
    index++;
    stack.push(v);
    onStack.add(v);

    for (const w of adj.get(v) ?? []) {
      if (!indices.has(w)) {
        strongConnect(w);
        lowlink.set(v, Math.min(lowlink.get(v)!, lowlink.get(w)!));
      } else if (onStack.has(w)) {
        lowlink.set(v, Math.min(lowlink.get(v)!, indices.get(w)!));
      }
    }

    if (lowlink.get(v) === indices.get(v)) {
      const scc: string[] = [];
      let w: string;
      do {
        w = stack.pop()!;
        onStack.delete(w);
        scc.push(w);
      } while (w !== v);
      if (scc.length > 1) {
        cycles.push(scc.sort((a, b) => compareLocaleStrings(a, b)));
      }
    }
  };

  for (const mod of [...canonicalName.values()].sort((a, b) => compareLocaleStrings(a, b))) {
    if (!indices.has(mod)) {
      strongConnect(mod);
    }
  }

  const cycleNodes = new Set<string>();
  for (const scc of cycles) {
    for (const m of scc) cycleNodes.add(m);
  }

  const inDeg = new Map<string, number>();
  const outDeg = new Map<string, number>();
  const edges = [...edgeMap.values()].sort(
    (a, b) => compareLocaleStrings(a.from, b.from) || compareLocaleStrings(a.to, b.to),
  );
  for (const e of edges) {
    if (cycleNodes.has(e.from) && cycleNodes.has(e.to)) {
      // Check both are in the same SCC.
      e.inCycle = cycles.some((scc) => scc.includes(e.from) && scc.includes(e.to));
    }
    outDeg.set(e.from, (outDeg.get(e.from) ?? 0) + 1);
    inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);
  }

  const nodes: ModuleDependencyNode[] = [...canonicalName.entries()]
    .map(([low, mod]) => {
      const iDeg = inDeg.get(mod) ?? 0;
      const oDeg = outDeg.get(mod) ?? 0;
      return {
        project: projectByMod.get(low) ?? null,
        module: mod,
        procedureCount: procCountByMod.get(low) ?? 0,
        inDegree: iDeg,
        outDegree: oDeg,
        inCycle: cycleNodes.has(mod),
        isHub: iDeg + oDeg >= 3,
        isIsolated: iDeg === 0 && oDeg === 0,
      };
    })
    .sort(
      (a, b) =>
        b.inDegree + b.outDegree - (a.inDegree + a.outDegree) ||
        compareLocaleStrings(a.module, b.module),
    );

  return { nodes, edges, cycles };
}

/** Converts the analyzer engine's full-project ReferenceMapData into a ProjectCallGraph (covers all open and unopened modules). */
export function buildProjectCallGraphFromReferenceMap(map: ReferenceMapData): ProjectCallGraph {
  const procLineMap = new Map<string, number>();
  const procedures: ProcedureDef[] = map.procedures.map((p) => {
    procLineMap.set(procKey(p.module, p.name), p.line);
    const kindLow = p.kind.toLowerCase();
    const kind: ProcedureDef["kind"] =
      kindLow === "function"
        ? "Function"
        : kindLow.includes("get")
          ? "Property Get"
          : kindLow.includes("let")
            ? "Property Let"
            : kindLow.includes("set")
              ? "Property Set"
              : "Sub";
    const visLow = p.visibility.toLowerCase();
    const scope: ProcedureDef["scope"] =
      visLow === "private" ? "Private" : visLow === "friend" ? "Friend" : "Public";
    return {
      project: map.project,
      module: p.module,
      name: p.name,
      kind,
      scope,
      startLine: p.line,
      endLine: p.line,
      isEntryPoint: p.isEventHandler || ENTRY_POINT_RE.test(p.name),
    };
  });

  const callSites: CallSite[] = map.edges.map((e) => ({
    fromProject: map.project,
    fromModule: e.fromModule,
    fromProcedure: e.fromProcedure,
    fromLine: e.line,
    toProject: map.project,
    toModule: e.toModule,
    toProcedure: e.toProcedure,
    toLine: procLineMap.get(procKey(e.toModule, e.toProcedure)) ?? 1,
    snippet: `${e.toModule}.${e.toProcedure}`,
  }));

  return { procedures, callSites };
}

/** Builds a ModuleDependencyGraph directly from the analyzer engine's full-project ReferenceMapData. */
export function buildModuleDependencyGraphFromReferenceMap(
  map: ReferenceMapData,
): ModuleDependencyGraph {
  const graph = buildProjectCallGraphFromReferenceMap(map);
  const modInputs: CallGraphModuleInput[] = map.modules.map((m) => ({
    project: map.project,
    module: m.name,
    source: "",
  }));
  return buildModuleDependencyGraph(modInputs, graph);
}

/** Formats a ModuleDependencyGraph as a Mermaid flowchart diagram. */
export function formatDependencyGraphMermaid(depGraph: ModuleDependencyGraph): string {
  const lines: string[] = ["flowchart LR"];
  const idByModule = new Map<string, string>();
  const usedIds = new Set<string>();
  let nextFallback = 1;
  const safeId = (name: string): string => {
    const key = name.toLowerCase();
    const existing = idByModule.get(key);
    if (existing) return existing;
    const isCleanAscii = /^[A-Za-z][A-Za-z0-9_]*$/.test(name);
    let candidate =
      isCleanAscii && !MERMAID_RESERVED_IDS.has(key) && !usedIds.has(name)
        ? name
        : `M${nextFallback++}`;
    while (usedIds.has(candidate) || MERMAID_RESERVED_IDS.has(candidate.toLowerCase())) {
      candidate = `M${nextFallback++}`;
    }
    usedIds.add(candidate);
    idByModule.set(key, candidate);
    return candidate;
  };
  for (const node of depGraph.nodes) {
    const id = safeId(node.module);
    const label = escapeMermaidLabel(node.module);
    lines.push(`  ${id}["${label} (${node.procedureCount})"]`);
  }
  for (const edge of depGraph.edges) {
    const arrow = edge.inCycle ? "-.->" : "-->";
    const label = edge.callCount === 1 ? "1 call" : `${edge.callCount} calls`;
    lines.push(`  ${safeId(edge.from)} ${arrow}|${label}| ${safeId(edge.to)}`);
  }
  return lines.join("\n");
}
