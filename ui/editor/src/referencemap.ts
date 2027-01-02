/**
 * Pure formatters for project Reference Map exports (#494): Markdown, Mermaid, JSON, and CSV.
 * Imports nothing so unit tests can run directly in Node without a DOM.
 */

import { compareLocaleStrings } from "./i18n.js";

export interface ReferenceMapModule {
  name: string;
  kind: string;
}

export interface ReferenceMapProcedure {
  module: string;
  name: string;
  kind: string;
  visibility: string;
  line: number;
  isEventHandler: boolean;
}

export interface ReferenceMapEdge {
  fromModule: string;
  fromProcedure: string;
  toModule: string;
  toProcedure: string;
  line: number;
  crossModule: boolean;
}

export interface ReferenceMapData {
  project: string;
  modules: ReferenceMapModule[];
  procedures: ReferenceMapProcedure[];
  edges: ReferenceMapEdge[];
}

export type ReferenceMapFormat = "markdown" | "mermaid" | "json" | "csv";

export interface ReferenceMapFormatOptions {
  format: ReferenceMapFormat;
  crossModuleOnly: boolean;
  includeUnreferenced: boolean;
}

export function extensionForFormat(format: ReferenceMapFormat): string {
  switch (format) {
    case "markdown":
      return "md";
    case "mermaid":
      return "mmd";
    case "json":
      return "json";
    case "csv":
      return "csv";
  }
}

export function unreferencedProceduresOf(map: ReferenceMapData): ReferenceMapProcedure[] {
  const referenced = new Set<string>();
  for (const edge of map.edges) {
    referenced.add(`${edge.toModule.toLowerCase()}|${edge.toProcedure.toLowerCase()}`);
  }
  return map.procedures
    .filter(
      (p) =>
        !p.isEventHandler && !referenced.has(`${p.module.toLowerCase()}|${p.name.toLowerCase()}`),
    )
    .sort((a, b) => compareLocaleStrings(a.module, b.module) || a.line - b.line);
}

export function filteredEdgesOf(
  map: ReferenceMapData,
  crossModuleOnly: boolean,
): ReferenceMapEdge[] {
  return crossModuleOnly ? map.edges.filter((e) => e.crossModule) : map.edges;
}

function csvCell(value: string | number | boolean): string {
  const raw = String(value);
  return /[",\r\n]/.test(raw) ? `"${raw.replace(/"/g, '""')}"` : raw;
}

const ASCII_MERMAID_IDENT_RE = /^[A-Za-z][A-Za-z0-9_]*$/;

/** Flowchart keywords that cannot safely be used as bare Mermaid node IDs. */
export const MERMAID_RESERVED_IDS = new Set([
  "end",
  "subgraph",
  "graph",
  "flowchart",
  "direction",
  "click",
  "style",
  "class",
  "classdef",
  "linkstyle",
  "default",
  "call",
  "href",
  "interpolate",
  "acctitle",
  "accdescr",
]);

/**
 * Escapes arbitrary module, procedure, or workbook text for safe placement inside a double-quoted
 * Mermaid node label (`id["..."]`), preventing syntax breaks from quotes, brackets, or entities.
 */
export function escapeMermaidLabel(raw: string): string {
  return raw
    .replace(/[\r\n]+/g, " ")
    .replace(/&/g, "&amp;")
    .replace(/#/g, "&#35;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\[/g, "&#91;")
    .replace(/\]/g, "&#93;")
    .replace(/`/g, "&#96;");
}

function sanitizeMermaidComment(raw: string): string {
  return raw.replace(/[\r\n]+/g, " ");
}

function makeMermaidNodeIdAllocator(
  prefix: string,
): (canonicalKey: string, preferred: string | null) => string {
  const idByKey = new Map<string, string>();
  const usedIds = new Set<string>();
  let nextFallback = 1;
  return (canonicalKey: string, preferred: string | null): string => {
    const existing = idByKey.get(canonicalKey);
    if (existing) return existing;
    let candidate =
      preferred &&
      ASCII_MERMAID_IDENT_RE.test(preferred) &&
      !MERMAID_RESERVED_IDS.has(preferred.toLowerCase()) &&
      !usedIds.has(preferred)
        ? preferred
        : "";
    while (
      !candidate ||
      usedIds.has(candidate) ||
      MERMAID_RESERVED_IDS.has(candidate.toLowerCase())
    ) {
      candidate = `${prefix}${nextFallback++}`;
    }
    usedIds.add(candidate);
    idByKey.set(canonicalKey, candidate);
    return candidate;
  };
}

export function formatReferenceMap(
  map: ReferenceMapData,
  options: ReferenceMapFormatOptions,
): string {
  const edges = filteredEdgesOf(map, options.crossModuleOnly);
  const unreferenced = options.includeUnreferenced ? unreferencedProceduresOf(map) : [];

  if (options.format === "json") {
    const payload: Record<string, unknown> = {
      project: map.project,
      crossModuleOnly: options.crossModuleOnly,
      modules: map.modules,
      procedures: map.procedures,
      edges,
    };
    if (options.includeUnreferenced) {
      payload.unreferencedProcedures = unreferenced;
    }
    return JSON.stringify(payload, null, 2) + "\n";
  }

  if (options.format === "csv") {
    const lines = ["FromModule,FromProcedure,ToModule,ToProcedure,Line,CrossModule"];
    for (const edge of edges) {
      lines.push(
        [
          csvCell(edge.fromModule),
          csvCell(edge.fromProcedure),
          csvCell(edge.toModule),
          csvCell(edge.toProcedure),
          csvCell(edge.line),
          csvCell(edge.crossModule),
        ].join(","),
      );
    }
    if (options.includeUnreferenced && unreferenced.length > 0) {
      lines.push("");
      lines.push("UnreferencedModule,UnreferencedProcedure,Kind,Visibility,Line");
      for (const proc of unreferenced) {
        lines.push(
          [
            csvCell(proc.module),
            csvCell(proc.name),
            csvCell(proc.kind),
            csvCell(proc.visibility),
            csvCell(proc.line),
          ].join(","),
        );
      }
    }
    return lines.join("\n") + "\n";
  }

  if (options.format === "mermaid") {
    const lines = ["flowchart LR"];
    const allocateId = makeMermaidNodeIdAllocator("N");
    const declaredLabelByKey = new Map<string, string>();
    for (const proc of map.procedures) {
      const k = `${proc.module.toLowerCase()}\0${proc.name.toLowerCase()}`;
      if (!declaredLabelByKey.has(k)) {
        declaredLabelByKey.set(k, `${proc.module}.${proc.name}`);
      }
    }
    const resolveEndpoint = (
      modName: string,
      procName: string,
    ): { key: string; id: string; label: string } => {
      const key = `${modName.toLowerCase()}\0${procName.toLowerCase()}`;
      const preferred =
        ASCII_MERMAID_IDENT_RE.test(modName) && ASCII_MERMAID_IDENT_RE.test(procName)
          ? `${modName}__${procName}`
          : null;
      const id = allocateId(key, preferred);
      const rawLabel = declaredLabelByKey.get(key) ?? `${modName}.${procName}`;
      if (!declaredLabelByKey.has(key)) {
        declaredLabelByKey.set(key, rawLabel);
      }
      return { key, id, label: escapeMermaidLabel(rawLabel) };
    };

    const seenPairs = new Set<string>();
    for (const edge of edges) {
      const from = resolveEndpoint(edge.fromModule, edge.fromProcedure);
      const to = resolveEndpoint(edge.toModule, edge.toProcedure);
      const pairKey = `${from.key}\u0001${to.key}`;
      if (seenPairs.has(pairKey)) {
        continue;
      }
      seenPairs.add(pairKey);
      lines.push(`  ${from.id}["${from.label}"] --> ${to.id}["${to.label}"]`);
    }
    if (seenPairs.size === 0) {
      lines.push(`  empty["No matching calls in ${escapeMermaidLabel(map.project)}"]`);
    }
    if (options.includeUnreferenced && unreferenced.length > 0) {
      lines.push("  %% Unreferenced procedures:");
      for (const proc of unreferenced) {
        lines.push(
          `  %% ${sanitizeMermaidComment(proc.module)}.${sanitizeMermaidComment(proc.name)} (line ${proc.line})`,
        );
      }
    }
    return lines.join("\n") + "\n";
  }

  // Markdown (default)
  const lines: string[] = [
    `# Reference Map: ${map.project}`,
    "",
    `- Modules: ${map.modules.length}`,
    `- Procedures: ${map.procedures.length}`,
    `- ${options.crossModuleOnly ? "Cross-module calls" : "Calls"}: ${edges.length}`,
    "",
    "## Calls by Module",
    "",
  ];

  if (edges.length === 0) {
    lines.push("_No matching calls found._", "");
  } else {
    const byModule = new Map<string, ReferenceMapEdge[]>();
    for (const edge of edges) {
      const list = byModule.get(edge.fromModule) ?? [];
      list.push(edge);
      byModule.set(edge.fromModule, list);
    }
    const sortedModules = [...byModule.keys()].sort((a, b) => compareLocaleStrings(a, b));
    for (const modName of sortedModules) {
      lines.push(`### ${modName}`);
      const modEdges = byModule
        .get(modName)!
        .slice()
        .sort((a, b) => a.line - b.line || compareLocaleStrings(a.toModule, b.toModule));
      for (const edge of modEdges) {
        lines.push(
          `- \`${edge.fromProcedure}\` (line ${edge.line}) -> \`${edge.toModule}.${edge.toProcedure}\``,
        );
      }
      lines.push("");
    }
  }

  if (options.includeUnreferenced) {
    lines.push("## Unreferenced Procedures", "");
    if (unreferenced.length === 0) {
      lines.push("_None._", "");
    } else {
      for (const proc of unreferenced) {
        lines.push(
          `- \`${proc.module}.${proc.name}\` (${proc.visibility} ${proc.kind}, line ${proc.line})`,
        );
      }
      lines.push("");
    }
  }

  return lines.join("\n");
}
