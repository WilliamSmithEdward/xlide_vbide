/*
 * VBA Procedure Complexity & Maintainability Analyzer (pure, no Monaco/DOM).
 *
 * Computes Cyclomatic Complexity, Max Nesting Depth, Lines of Code (LOC), and
 * Parameter Count for every Sub, Function, and Property across a VBA project.
 */

export interface ComplexityModuleInput {
  project?: string | null;
  module: string;
  source: string;
}

import { compareLocaleStrings } from "./i18n.js";
import {
  stripVbaLineStringsAndComments,
  VBA_PROC_END_RE,
  VBA_PROC_START_RE,
} from "./procedureat.js";

export interface ProcedureComplexity {
  project: string | null;
  module: string;
  procedure: string;
  line: number;
  loc: number;
  params: number;
  complexity: number;
  maxNesting: number;
  rating: "ok" | "warn" | "high";
}

function extractParams(line: string): string {
  const open = line.indexOf("(");
  if (open < 0) return "";
  const close = line.lastIndexOf(")");
  return close > open ? line.slice(open + 1, close) : line.slice(open + 1);
}

function countParams(rawParams: string): number {
  const trimmed = rawParams.trim();
  if (!trimmed) return 0;
  let depth = 0;
  let count = 1;
  for (const ch of trimmed) {
    if (ch === "(") depth++;
    else if (ch === ")") depth = Math.max(0, depth - 1);
    else if (ch === "," && depth === 0) count++;
  }
  return count;
}

/** Analyzes all procedures in a single VBA module. */
export function analyzeModuleComplexity(
  module: string,
  source: string,
  project: string | null = null,
): ProcedureComplexity[] {
  const lines = source.split(/\r?\n/);
  const out: ProcedureComplexity[] = [];

  let active: {
    name: string;
    line: number;
    params: number;
    loc: number;
    complexity: number;
    nesting: number;
    maxNesting: number;
  } | null = null;

  for (let i = 0; i < lines.length; i++) {
    const cleaned = stripVbaLineStringsAndComments(lines[i] ?? "");
    const trimmed = cleaned.trim();

    if (!active) {
      const m = cleaned.match(VBA_PROC_START_RE);
      if (m?.[3]) {
        active = {
          name: m[3],
          line: i + 1,
          params: countParams(extractParams(cleaned)),
          loc: 1,
          complexity: 1,
          nesting: 0,
          maxNesting: 0,
        };
      }
      continue;
    }

    if (trimmed.length > 0) {
      active.loc++;
    }

    if (VBA_PROC_END_RE.test(cleaned)) {
      const rating: ProcedureComplexity["rating"] =
        active.complexity >= 15 || active.maxNesting >= 5 || active.loc >= 120
          ? "high"
          : active.complexity >= 8 || active.maxNesting >= 3 || active.loc >= 60
            ? "warn"
            : "ok";
      out.push({
        project,
        module,
        procedure: active.name,
        line: active.line,
        loc: active.loc,
        params: active.params,
        complexity: active.complexity,
        maxNesting: active.maxNesting,
        rating,
      });
      active = null;
      continue;
    }

    if (!trimmed) continue;

    // Decision points contributing to Cyclomatic Complexity.
    if (/^If\b/i.test(trimmed)) {
      active.complexity++;
      // Block If (ends with `Then` and nothing after) increases nesting depth.
      if (/\bThen\s*$/i.test(trimmed)) {
        active.nesting++;
        if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
      }
    } else if (/^ElseIf\b/i.test(trimmed)) {
      active.complexity++;
    } else if (/^(?:For|Do|While)\b/i.test(trimmed)) {
      active.complexity++;
      active.nesting++;
      if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
    } else if (/^Select\s+Case\b/i.test(trimmed)) {
      active.nesting++;
      if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
    } else if (/^Case\b/i.test(trimmed) && !/^Case\s+Else\b/i.test(trimmed)) {
      active.complexity++;
    } else if (/^With\b/i.test(trimmed)) {
      active.nesting++;
      if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
    } else if (/^(?:End\s+If|End\s+Select|End\s+With|Next|Loop|Wend)\b/i.test(trimmed)) {
      active.nesting = Math.max(0, active.nesting - 1);
    }

    // Boolean operators & IIf / On Error branches.
    const boolOps = trimmed.match(/\b(?:And|Or|Xor|IIf)\b/gi);
    if (boolOps) active.complexity += boolOps.length;
    if (/\bOn\s+Error\s+GoTo\s+[\p{L}_]/iu.test(trimmed)) {
      active.complexity++;
    }
  }

  return out;
}

/** Analyzes all modules in a project and returns procedures sorted by complexity desc. */
export function analyzeProjectComplexity(
  modules: readonly ComplexityModuleInput[],
): ProcedureComplexity[] {
  const all: ProcedureComplexity[] = [];
  for (const m of modules) {
    all.push(...analyzeModuleComplexity(m.module, m.source, m.project ?? null));
  }
  return all.sort(
    (a, b) =>
      b.complexity - a.complexity ||
      b.maxNesting - a.maxNesting ||
      b.loc - a.loc ||
      compareLocaleStrings(a.module, b.module),
  );
}

/** Formats complexity hotspots as Markdown or CSV. */
export function formatComplexityReport(
  rows: readonly ProcedureComplexity[],
  format: "markdown" | "csv",
): string {
  if (format === "csv") {
    const out = ["Module,Procedure,Line,Complexity,MaxNesting,LOC,Params,Rating"];
    for (const r of rows) {
      out.push(
        `${r.module},${r.procedure},${r.line},${r.complexity},${r.maxNesting},${r.loc},${r.params},${r.rating}`,
      );
    }
    return out.join("\n");
  }
  const out = [
    "| Module | Procedure | Line | Complexity | Max Nesting | LOC | Params | Rating |",
    "| --- | --- | ---: | ---: | ---: | ---: | ---: | --- |",
  ];
  for (const r of rows) {
    out.push(
      `| ${r.module} | ${r.procedure} | ${r.line} | ${r.complexity} | ${r.maxNesting} | ${r.loc} | ${r.params} | ${r.rating} |`,
    );
  }
  return out.join("\n");
}
