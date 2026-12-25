/*
 * Built-In Procedure Profiler (pure, no Monaco/DOM):
 *   - Non-destructive VBA timing instrumentation using Timer (with midnight wrap).
 *   - Structured Immediate output parser (`[XLIDE_PROF]|Module|Procedure|ms`).
 *   - Aggregation into sortable hotspot rows (calls, totalMs, avgMs, maxMs, pct) and
 *     Markdown/CSV report export.
 */

function stripStringsAndComments(line: string): string {
  let out = "";
  let inString = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') i++;
        else inString = false;
      }
      out += " ";
    } else if (ch === '"') {
      inString = true;
      out += " ";
    } else if (ch === "'") {
      break;
    } else {
      out += ch;
    }
  }
  return /^\s*Rem\b/i.test(out) ? "" : out;
}

export const PROFILER_PREFIX = "[XLIDE_PROF]|";

export interface ProfilerSample {
  module: string;
  procedure: string;
  ms: number;
}

export interface ProfilerRow {
  module: string;
  procedure: string;
  calls: number;
  totalMs: number;
  avgMs: number;
  maxMs: number;
  pct: number;
}

const PROC_START_RE =
  /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)\b/i;

const PROC_END_RE = /^\s*End\s+(Sub|Function|Property)\b/i;

function emitStatement(moduleName: string, procName: string): string {
  const safeMod = moduleName.replace(/"/g, '""');
  const safeProc = procName.replace(/"/g, '""');
  return `    Debug.Print "${PROFILER_PREFIX}${safeMod}|${safeProc}|" & Format$((Timer - xlProfT0_ + IIf(Timer < xlProfT0_, 86400#, 0#)) * 1000#, "0.000")`;
}

/** Returns an instrumented copy of a VBA module that logs per-procedure timings to Immediate. */
export function instrumentModuleForProfiling(source: string, moduleName: string): string {
  const eol = source.includes("\r\n") ? "\r\n" : "\n";
  const lines = source.split(/\r?\n/);
  const out: string[] = [];

  let currentProc: { name: string; kind: string } | null = null;
  let inContinuationHeader = false;

  for (let i = 0; i < lines.length; i++) {
    const raw = lines[i] ?? "";
    const cleaned = stripStringsAndComments(raw);

    if (inContinuationHeader) {
      out.push(raw);
      if (!/_\s*$/.test(cleaned)) {
        inContinuationHeader = false;
        out.push("    Dim xlProfT0_ As Double: xlProfT0_ = Timer");
      }
      continue;
    }

    if (!currentProc) {
      const m = raw.match(PROC_START_RE);
      out.push(raw);
      if (m) {
        const kindRaw = m[1] ?? "Sub";
        const kind = kindRaw.toLowerCase().startsWith("property")
          ? "Property"
          : kindRaw.toLowerCase() === "function"
            ? "Function"
            : "Sub";
        currentProc = { name: m[2] ?? "", kind };
        if (/_\s*$/.test(cleaned)) {
          inContinuationHeader = true;
        } else {
          out.push("    Dim xlProfT0_ As Double: xlProfT0_ = Timer");
        }
      }
      continue;
    }

    if (PROC_END_RE.test(cleaned)) {
      out.push(emitStatement(moduleName, currentProc.name));
      out.push(raw);
      currentProc = null;
      continue;
    }

    // Handle Exit Sub / Exit Function / Exit Property (both standalone and single-line If).
    const exitKindRe = new RegExp(`^(\\s*)Exit\\s+${currentProc.kind}\\b`, "i");
    const singleIfExitRe = new RegExp(
      `^(\\s*If\\b.+\\bThen)\\s+(Exit\\s+${currentProc.kind}\\b.*)$`,
      "i",
    );
    const singleIfMatch = cleaned.match(singleIfExitRe);
    if (singleIfMatch && !/\bElse\b/i.test(cleaned)) {
      out.push(singleIfMatch[1] ?? "");
      out.push(emitStatement(moduleName, currentProc.name));
      out.push(`    ${(singleIfMatch[2] ?? "").trim()}`);
      out.push("    End If");
      continue;
    }
    if (exitKindRe.test(cleaned)) {
      out.push(emitStatement(moduleName, currentProc.name));
      out.push(raw);
      continue;
    }

    out.push(raw);
  }

  return out.join(eol);
}

/** Parses a single Immediate output line for a `[XLIDE_PROF]|Module|Proc|ms` record. */
export function parseProfilerLine(line: string): ProfilerSample | null {
  const idx = line.indexOf(PROFILER_PREFIX);
  if (idx < 0) return null;
  const payload = line.slice(idx + PROFILER_PREFIX.length).trim();
  const parts = payload.split("|");
  if (parts.length < 3) return null;
  const module = (parts[0] ?? "").trim();
  const procedure = (parts[1] ?? "").trim();
  // Support comma or dot decimal separators depending on Windows locale.
  const ms = Number((parts[2] ?? "").trim().replace(",", "."));
  if (!module || !procedure || !Number.isFinite(ms) || ms < 0) return null;
  return { module, procedure, ms };
}

/** Aggregates raw profiler samples into sorted hotspot rows. */
export function aggregateProfilerSamples(samples: readonly ProfilerSample[]): ProfilerRow[] {
  const map = new Map<
    string,
    { module: string; procedure: string; calls: number; totalMs: number; maxMs: number }
  >();
  let grandTotal = 0;

  for (const s of samples) {
    grandTotal += s.ms;
    const key = `${s.module.toLowerCase()}\u0000${s.procedure.toLowerCase()}`;
    const existing = map.get(key) ?? {
      module: s.module,
      procedure: s.procedure,
      calls: 0,
      totalMs: 0,
      maxMs: 0,
    };
    existing.calls++;
    existing.totalMs += s.ms;
    if (s.ms > existing.maxMs) existing.maxMs = s.ms;
    map.set(key, existing);
  }

  return [...map.values()]
    .map((r) => ({
      ...r,
      avgMs: r.calls > 0 ? r.totalMs / r.calls : 0,
      pct: grandTotal > 0 ? (r.totalMs / grandTotal) * 100 : 100,
    }))
    .sort(
      (a, b) =>
        b.totalMs - a.totalMs || b.calls - a.calls || a.procedure.localeCompare(b.procedure),
    );
}

/** Formats aggregated profiler rows as Markdown or CSV. */
export function formatProfilerReport(
  rows: readonly ProfilerRow[],
  format: "markdown" | "csv",
): string {
  if (format === "csv") {
    const out = ["Module,Procedure,Calls,TotalMs,AvgMs,MaxMs,Percent"];
    for (const r of rows) {
      out.push(
        `${r.module},${r.procedure},${r.calls},${r.totalMs.toFixed(3)},${r.avgMs.toFixed(3)},${r.maxMs.toFixed(3)},${r.pct.toFixed(1)}`,
      );
    }
    return out.join("\n");
  }
  const out = [
    "| Module | Procedure | Calls | Total (ms) | Avg (ms) | Max (ms) | % |",
    "| --- | --- | ---: | ---: | ---: | ---: | ---: |",
  ];
  for (const r of rows) {
    out.push(
      `| ${r.module} | ${r.procedure} | ${r.calls} | ${r.totalMs.toFixed(2)} | ${r.avgMs.toFixed(2)} | ${r.maxMs.toFixed(2)} | ${r.pct.toFixed(1)}% |`,
    );
  }
  return out.join("\n");
}
