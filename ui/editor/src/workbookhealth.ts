/*
 * Workbook Health & Dead-Code Audit aggregator (no Monaco or DOM imports).
 *
 * Computes project-wide quality metrics from live Explorer projects and analyzer Problems:
 * module/procedure totals, error/warning/info counts, unused/dead-code findings, missing
 * Option Explicit count, top hotspot modules, and a 0-100 health score.
 */

import { compareLocaleStrings } from "./i18n.js";

export interface HealthProjectInput {
  name: string;
  components: readonly {
    name: string;
    procedures?: readonly { name: string; line: number }[];
  }[];
}

export interface HealthProblemInput {
  project?: string | null;
  module: string;
  line: number;
  severity: "error" | "warning" | "info" | string;
  code?: string | null;
  message: string;
}

export interface ModuleHotspot {
  project: string | null;
  module: string;
  errors: number;
  warnings: number;
  infos: number;
  unused: number;
  firstLine: number;
}

export interface WorkbookHealthReport {
  projectCount: number;
  moduleCount: number;
  procedureCount: number;
  errorCount: number;
  warningCount: number;
  infoCount: number;
  unusedCount: number;
  missingOptionExplicitCount: number;
  score: number;
  hotspots: ModuleHotspot[];
}

const UNUSED_CODE_RE = /(?:unused|never-read|never-used|dead-code|unreachable)/i;
const OPTION_EXPLICIT_RE = /option-explicit/i;

export function computeWorkbookHealth(
  projects: readonly HealthProjectInput[],
  problems: readonly HealthProblemInput[],
): WorkbookHealthReport {
  let moduleCount = 0;
  let procedureCount = 0;
  for (const project of projects) {
    moduleCount += project.components.length;
    for (const comp of project.components) {
      procedureCount += comp.procedures?.length ?? 0;
    }
  }

  let errorCount = 0;
  let warningCount = 0;
  let infoCount = 0;
  let unusedCount = 0;
  let missingOptionExplicitCount = 0;

  const byMod = new Map<string, ModuleHotspot>();
  for (const p of problems) {
    const sev = p.severity.toLowerCase();
    const isErr = sev === "error";
    const isWarn = sev === "warning";
    if (isErr) errorCount++;
    else if (isWarn) warningCount++;
    else infoCount++;

    const code = p.code ?? "";
    const isUnused = UNUSED_CODE_RE.test(code);
    if (isUnused) unusedCount++;
    if (OPTION_EXPLICIT_RE.test(code)) missingOptionExplicitCount++;

    const key = `${(p.project ?? "").toLowerCase()}\u0000${p.module.toLowerCase()}`;
    const existing = byMod.get(key) ?? {
      project: p.project ?? null,
      module: p.module,
      errors: 0,
      warnings: 0,
      infos: 0,
      unused: 0,
      firstLine: p.line >= 1 ? p.line : 1,
    };
    if (isErr) existing.errors++;
    else if (isWarn) existing.warnings++;
    else existing.infos++;
    if (isUnused) existing.unused++;
    if (p.line >= 1 && p.line < existing.firstLine) {
      existing.firstLine = p.line;
    }
    byMod.set(key, existing);
  }

  const hotspots = [...byMod.values()]
    .sort(
      (a, b) =>
        b.errors - a.errors ||
        b.warnings - a.warnings ||
        b.unused - a.unused ||
        b.infos - a.infos ||
        compareLocaleStrings(a.module, b.module),
    )
    .slice(0, 12);

  // Health score: starts at 100, deducts 8 per error, 2 per warning, 0.5 per info (clamped 0..100).
  const penalty = errorCount * 8 + warningCount * 2 + Math.floor(infoCount * 0.5);
  const score = Math.max(0, Math.min(100, 100 - penalty));

  return {
    projectCount: projects.length,
    moduleCount,
    procedureCount,
    errorCount,
    warningCount,
    infoCount,
    unusedCount,
    missingOptionExplicitCount,
    score,
    hotspots,
  };
}
