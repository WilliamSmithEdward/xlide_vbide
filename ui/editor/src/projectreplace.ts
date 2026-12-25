/*
 * Project-Wide Bulk Replace with Dry-Run Diff Preview (pure, no Monaco/DOM).
 *
 * Computes per-module, per-line before/after previews supporting plain text, case-sensitive,
 * whole-word, and regex (with $1/$2 capture groups) replacements, and applies only the
 * user-selected match IDs cleanly.
 */

export interface ReplaceModuleInput {
  project?: string | null;
  module: string;
  source: string;
}

export interface ProjectReplaceOptions {
  regex?: boolean;
  matchCase?: boolean;
  wholeWord?: boolean;
}

export interface ReplaceMatchItem {
  id: string;
  project: string | null;
  module: string;
  line: number;
  before: string;
  after: string;
  matchCount: number;
}

export interface ProjectReplacePlan {
  query: string;
  replacement: string;
  error?: string;
  matches: ReplaceMatchItem[];
  totalOccurrences: number;
  moduleCount: number;
}

export interface AppliedModuleReplacement {
  project: string | null;
  module: string;
  source: string;
  replacedLines: number;
}

function escapeRegex(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function buildSearchRegex(query: string, options: ProjectReplaceOptions): RegExp | null {
  if (!query) return null;
  let pattern = options.regex ? query : escapeRegex(query);
  if (options.wholeWord) {
    pattern = `\\b(?:${pattern})\\b`;
  }
  const flags = options.matchCase ? "g" : "gi";
  return new RegExp(pattern, flags);
}

/** Builds a dry-run diff plan across all provided modules. */
export function planProjectReplace(
  modules: readonly ReplaceModuleInput[],
  query: string,
  replacement: string,
  options: ProjectReplaceOptions = {},
): ProjectReplacePlan {
  if (!query) {
    return { query, replacement, matches: [], totalOccurrences: 0, moduleCount: 0 };
  }

  let regex: RegExp | null;
  try {
    regex = buildSearchRegex(query, options);
  } catch (err) {
    return {
      query,
      replacement,
      error: err instanceof Error ? err.message : String(err),
      matches: [],
      totalOccurrences: 0,
      moduleCount: 0,
    };
  }
  if (!regex) {
    return { query, replacement, matches: [], totalOccurrences: 0, moduleCount: 0 };
  }

  const matches: ReplaceMatchItem[] = [];
  const touchedModules = new Set<string>();
  let totalOccurrences = 0;

  for (const mod of modules) {
    const lines = mod.source.split(/\r?\n/);
    for (let i = 0; i < lines.length; i++) {
      const before = lines[i] ?? "";
      regex.lastIndex = 0;
      const found = before.match(regex);
      if (!found || found.length === 0) continue;

      regex.lastIndex = 0;
      const after = options.regex
        ? before.replace(regex, replacement)
        : before.replace(regex, () => replacement);
      if (after === before) continue;

      const lineNo = i + 1;
      const id = `${mod.project ?? ""}::${mod.module}::${lineNo}`;
      matches.push({
        id,
        project: mod.project ?? null,
        module: mod.module,
        line: lineNo,
        before,
        after,
        matchCount: found.length,
      });
      touchedModules.add(`${mod.project ?? ""}::${mod.module}`);
      totalOccurrences += found.length;
    }
  }

  return {
    query,
    replacement,
    matches,
    totalOccurrences,
    moduleCount: touchedModules.size,
  };
}

/** Applies only the selected match IDs from a plan to produce updated module texts. */
export function applyProjectReplacePlan(
  modules: readonly ReplaceModuleInput[],
  plan: ProjectReplacePlan,
  selectedIds: ReadonlySet<string>,
): { updatedModules: AppliedModuleReplacement[]; totalLinesReplaced: number } {
  const byMod = new Map<string, Map<number, string>>();
  for (const m of plan.matches) {
    if (!selectedIds.has(m.id)) continue;
    const key = `${(m.project ?? "").toLowerCase()}\u0000${m.module.toLowerCase()}`;
    let lineMap = byMod.get(key);
    if (!lineMap) {
      lineMap = new Map<number, string>();
      byMod.set(key, lineMap);
    }
    lineMap.set(m.line, m.after);
  }

  const updatedModules: AppliedModuleReplacement[] = [];
  let totalLinesReplaced = 0;

  for (const mod of modules) {
    const key = `${(mod.project ?? "").toLowerCase()}\u0000${mod.module.toLowerCase()}`;
    const lineMap = byMod.get(key);
    if (!lineMap || lineMap.size === 0) continue;

    const eol = mod.source.includes("\r\n") ? "\r\n" : "\n";
    const lines = mod.source.split(/\r?\n/);
    let replacedLines = 0;
    for (const [lineNo, nextText] of lineMap.entries()) {
      const idx = lineNo - 1;
      if (idx >= 0 && idx < lines.length) {
        lines[idx] = nextText;
        replacedLines++;
      }
    }
    if (replacedLines > 0) {
      updatedModules.push({
        project: mod.project ?? null,
        module: mod.module,
        source: lines.join(eol),
        replacedLines,
      });
      totalLinesReplaced += replacedLines;
    }
  }

  return { updatedModules, totalLinesReplaced };
}
