/*
 * Built-In Procedure Profiler (pure, no Monaco/DOM):
 *   - Non-destructive VBA timing instrumentation using Timer (with midnight wrap) and in-VBA
 *     per-procedure accumulator arrays (`xlProfCalls_`, `xlProfTotal_`, `xlProfMax_`) so high
 *     call counts (1,000+ calls) never overflow VBE7's ~200-line Immediate ring buffer (#547).
 *   - Structured Immediate output parsers for both summarized (`[XLIDE_PROF_SUM]|Mod|Proc|calls|totalMs|maxMs`)
 *     and legacy per-call (`[XLIDE_PROF]|Mod|Proc|ms`) records, plus completion metadata (`[XLIDE_PROF_META]|<count>`).
 *   - Aggregation into sortable hotspot rows (calls, totalMs, avgMs, maxMs, pct) and
 *     Markdown/CSV report export.
 */

import { compareLocaleStrings } from "./i18n.js";
import {
  stripVbaLineStringsAndComments,
  VBA_PROC_END_RE,
  VBA_PROC_START_RE,
} from "./procedureat.js";

export const PROFILER_PREFIX = "[XLIDE_PROF]|";
export const PROFILER_SUMMARY_PREFIX = "[XLIDE_PROF_SUM]|";
export const PROFILER_META_PREFIX = "[XLIDE_PROF_META]|";
export const PROFILER_DONE_PREFIX = "[XLIDE_PROF_DONE]|";
export const PROFILER_DUMP_PROC = "xlProfDump_";

/** Supported Profiler wait limits in milliseconds (`0` = wait with no timeout). */
export const PROFILER_TIMEOUT_OPTIONS_MS = [10_000, 30_000, 60_000, 300_000, 0] as const;
export type ProfilerTimeoutMs = (typeof PROFILER_TIMEOUT_OPTIONS_MS)[number];
export const DEFAULT_PROFILER_TIMEOUT_MS: ProfilerTimeoutMs = 30_000;

export function normalizeProfilerTimeoutMs(raw: unknown): ProfilerTimeoutMs {
  const num = typeof raw === "number" ? raw : Number(String(raw ?? "").trim());
  if (Number.isFinite(num) && (PROFILER_TIMEOUT_OPTIONS_MS as readonly number[]).includes(num)) {
    return num as ProfilerTimeoutMs;
  }
  return DEFAULT_PROFILER_TIMEOUT_MS;
}

export function profilerTimeoutLabelKey(ms: ProfilerTimeoutMs): string {
  switch (ms) {
    case 10_000:
      return "ui.vbide.profiler.timeout.10s";
    case 30_000:
      return "ui.vbide.profiler.timeout.30s";
    case 60_000:
      return "ui.vbide.profiler.timeout.1m";
    case 300_000:
      return "ui.vbide.profiler.timeout.5m";
    case 0:
      return "ui.vbide.profiler.timeout.none";
  }
}

/**
 * Builds the Immediate evaluation line that invokes the procedure, flushes its in-VBA
 * per-procedure summary counters, and emits a completion sentinel.
 */
export function buildProfilerEvalCommand(
  moduleName: string,
  procName: string,
  runId: string,
): string {
  return `${moduleName}.${procName} : ${moduleName}.${PROFILER_DUMP_PROC} : Debug.Print "${PROFILER_DONE_PREFIX}${runId}"`;
}

/** Parses a `[XLIDE_PROF_DONE]|<runId>` sentinel line and returns the run id (or null). */
export function parseProfilerDoneLine(line: string): string | null {
  const idx = line.indexOf(PROFILER_DONE_PREFIX);
  if (idx < 0) return null;
  const runId = line.slice(idx + PROFILER_DONE_PREFIX.length).trim();
  return runId.length > 0 ? runId : null;
}

/** Parses a `[XLIDE_PROF_META]|<emittedCount>` trailer line and returns the emitted count (or null). */
export function parseProfilerMetaLine(line: string): number | null {
  const idx = line.indexOf(PROFILER_META_PREFIX);
  if (idx < 0) return null;
  const count = Number(line.slice(idx + PROFILER_META_PREFIX.length).trim());
  return Number.isInteger(count) && count >= 0 ? count : null;
}

/** True when an Immediate output line is an internal profiler control or data record. */
export function isProfilerControlLine(line: string): boolean {
  return (
    line.includes(PROFILER_DONE_PREFIX) ||
    line.includes(PROFILER_META_PREFIX) ||
    line.includes(PROFILER_SUMMARY_PREFIX) ||
    line.includes(PROFILER_PREFIX)
  );
}

export interface ProfilerSample {
  module: string;
  procedure: string;
  /** Elapsed milliseconds (total elapsed across `calls` when summarized). */
  ms: number;
  /** Number of calls represented by this sample (defaults to 1). */
  calls?: number;
  /** Maximum single-call elapsed milliseconds (defaults to `ms`). */
  maxMs?: number;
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

interface ScannedProcedure {
  index: number;
  name: string;
  kind: "Sub" | "Function" | "Property";
}

function recordLines(slot: number): string[] {
  return [
    "    xlProfDt_ = (Timer - xlProfT0_ + IIf(Timer < xlProfT0_, 86400#, 0#)) * 1000#",
    `    xlProfCalls_(${slot}) = xlProfCalls_(${slot}) + 1`,
    `    xlProfTotal_(${slot}) = xlProfTotal_(${slot}) + xlProfDt_`,
    `    If xlProfDt_ > xlProfMax_(${slot}) Then xlProfMax_(${slot}) = xlProfDt_`,
  ];
}

function isSingleLineProc(cleaned: string): boolean {
  return /:\s*End\s+(?:Sub|Function|Property)\b\s*$/i.test(cleaned);
}

function findDeclarationsInsertIndex(lines: readonly string[]): number {
  let ifDepth = 0;
  let inBlockDecl = false;
  let inContinuation = false;
  let safeInsertAt = 0;

  for (let i = 0; i < lines.length; i++) {
    const raw = lines[i] ?? "";
    const cleaned = stripVbaLineStringsAndComments(raw);
    const trimmed = cleaned.trim();

    if (inContinuation) {
      if (!/_\s*$/.test(cleaned)) {
        inContinuation = false;
        if (ifDepth === 0 && !inBlockDecl) {
          safeInsertAt = i + 1;
        }
      }
      continue;
    }

    if (VBA_PROC_START_RE.test(raw)) {
      return safeInsertAt;
    }

    if (/^#\s*If\b/i.test(trimmed)) {
      ifDepth++;
    } else if (/^#\s*End\s*If\b/i.test(trimmed)) {
      ifDepth = Math.max(0, ifDepth - 1);
    } else if (/^(?:(?:Public|Private|Global)\s+)*(?:Type|Enum)\s+[\p{L}_]/iu.test(trimmed)) {
      inBlockDecl = true;
    } else if (/^End\s+(?:Type|Enum)\b/i.test(trimmed)) {
      inBlockDecl = false;
    }

    if (/_\s*$/.test(cleaned)) {
      inContinuation = true;
      continue;
    }

    if (ifDepth === 0 && !inBlockDecl) {
      safeInsertAt = i + 1;
    }
  }

  return safeInsertAt;
}

/**
 * Returns an instrumented copy of a VBA module that accumulates per-procedure timings in
 * module-level arrays and prints one summary line per called procedure at the end of the run (#547).
 */
export function instrumentModuleForProfiling(source: string, moduleName: string): string {
  const eol = source.includes("\r\n") ? "\r\n" : "\n";
  const lines = source.split(/\r?\n/);

  const declInsertAt = findDeclarationsInsertIndex(lines);
  const procedures: ScannedProcedure[] = [];
  const bodyOut: string[] = [];

  let currentProc: ScannedProcedure | null = null;
  let inContinuationHeader = false;

  for (let i = 0; i < lines.length; i++) {
    const raw = lines[i] ?? "";
    const cleaned = stripVbaLineStringsAndComments(raw);

    if (inContinuationHeader) {
      bodyOut.push(raw);
      if (!/_\s*$/.test(cleaned)) {
        inContinuationHeader = false;
        bodyOut.push("    Dim xlProfT0_ As Double, xlProfDt_ As Double: xlProfT0_ = Timer");
      }
      continue;
    }

    if (!currentProc) {
      const m = raw.match(VBA_PROC_START_RE);
      bodyOut.push(raw);
      if (m && !isSingleLineProc(cleaned)) {
        const kindRaw = m[2] ?? "Sub";
        const kind: "Sub" | "Function" | "Property" = kindRaw.toLowerCase().startsWith("property")
          ? "Property"
          : kindRaw.toLowerCase() === "function"
            ? "Function"
            : "Sub";
        const proc: ScannedProcedure = {
          index: procedures.length,
          name: m[3] ?? "",
          kind,
        };
        procedures.push(proc);
        currentProc = proc;
        if (/_\s*$/.test(cleaned)) {
          inContinuationHeader = true;
        } else {
          bodyOut.push("    Dim xlProfT0_ As Double, xlProfDt_ As Double: xlProfT0_ = Timer");
        }
      }
      continue;
    }

    if (VBA_PROC_END_RE.test(cleaned)) {
      bodyOut.push(...recordLines(currentProc.index));
      bodyOut.push(raw);
      currentProc = null;
      continue;
    }

    // Handle Exit Sub / Exit Function / Exit Property (standalone, labeled, and single-line If).
    const exitKindRe = new RegExp(`^(\\s*)Exit\\s+${currentProc.kind}\\b`, "i");
    const labeledExitRe = new RegExp(
      `^(\\s*[\\p{L}_][\\p{L}\\p{M}\\p{N}_]*:)\\s*(Exit\\s+${currentProc.kind}\\b.*)$`,
      "iu",
    );
    const singleIfExitRe = new RegExp(
      `^(\\s*If\\b.+\\bThen)\\s+(Exit\\s+${currentProc.kind}\\b.*)$`,
      "i",
    );
    const singleIfMatch = cleaned.match(singleIfExitRe);
    if (singleIfMatch && !/\bElse\b/i.test(cleaned)) {
      bodyOut.push(singleIfMatch[1] ?? "");
      bodyOut.push(...recordLines(currentProc.index));
      bodyOut.push(`    ${(singleIfMatch[2] ?? "").trim()}`);
      bodyOut.push("    End If");
      continue;
    }
    const labeledMatch = cleaned.match(labeledExitRe);
    if (labeledMatch) {
      bodyOut.push(labeledMatch[1] ?? "");
      bodyOut.push(...recordLines(currentProc.index));
      bodyOut.push(`    ${(labeledMatch[2] ?? "").trim()}`);
      continue;
    }
    if (exitKindRe.test(cleaned)) {
      bodyOut.push(...recordLines(currentProc.index));
      bodyOut.push(raw);
      continue;
    }

    bodyOut.push(raw);
  }

  if (procedures.length === 0) {
    return source;
  }

  const upper = procedures.length - 1;
  const declLines = [
    `Private xlProfCalls_(0 To ${upper}) As Long`,
    `Private xlProfTotal_(0 To ${upper}) As Double`,
    `Private xlProfMax_(0 To ${upper}) As Double`,
  ];

  // declInsertAt refers to lines before the first procedure, so indices in bodyOut up to
  // declInsertAt map 1:1 with original line indices (no lines were inserted before the first proc).
  const out = [...bodyOut.slice(0, declInsertAt), ...declLines, ...bodyOut.slice(declInsertAt)];

  const safeMod = moduleName.replace(/"/g, '""');
  const dumpLines: string[] = [
    "",
    `Public Sub ${PROFILER_DUMP_PROC}()`,
    "    Dim xlProfEmitted_ As Long",
  ];
  for (const proc of procedures) {
    const safeProc = proc.name.replace(/"/g, '""');
    dumpLines.push(
      `    If xlProfCalls_(${proc.index}) > 0 Then`,
      `        Debug.Print "${PROFILER_SUMMARY_PREFIX}${safeMod}|${safeProc}|" & CStr(xlProfCalls_(${proc.index})) & "|" & Format$(xlProfTotal_(${proc.index}), "0.000") & "|" & Format$(xlProfMax_(${proc.index}), "0.000")`,
      "        xlProfEmitted_ = xlProfEmitted_ + 1",
      "    End If",
    );
  }
  dumpLines.push(`    Debug.Print "${PROFILER_META_PREFIX}" & CStr(xlProfEmitted_)`, "End Sub");

  out.push(...dumpLines);
  return out.join(eol);
}

/**
 * Parses a single Immediate output line for either a summarized
 * `[XLIDE_PROF_SUM]|Module|Proc|calls|totalMs|maxMs` record or a legacy per-call
 * `[XLIDE_PROF]|Module|Proc|ms` record.
 */
export function parseProfilerLine(line: string): ProfilerSample | null {
  const sumIdx = line.indexOf(PROFILER_SUMMARY_PREFIX);
  if (sumIdx >= 0) {
    const payload = line.slice(sumIdx + PROFILER_SUMMARY_PREFIX.length).trim();
    const parts = payload.split("|");
    if (parts.length < 5) return null;
    const module = (parts[0] ?? "").trim();
    const procedure = (parts[1] ?? "").trim();
    const calls = Number((parts[2] ?? "").trim());
    const totalMs = Number((parts[3] ?? "").trim().replace(",", "."));
    const maxMs = Number((parts[4] ?? "").trim().replace(",", "."));
    if (
      !module ||
      !procedure ||
      !Number.isInteger(calls) ||
      calls <= 0 ||
      !Number.isFinite(totalMs) ||
      totalMs < 0 ||
      !Number.isFinite(maxMs) ||
      maxMs < 0
    ) {
      return null;
    }
    return { module, procedure, ms: totalMs, calls, maxMs };
  }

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

/** Aggregates raw or summarized profiler samples into sorted hotspot rows. */
export function aggregateProfilerSamples(samples: readonly ProfilerSample[]): ProfilerRow[] {
  const map = new Map<
    string,
    { module: string; procedure: string; calls: number; totalMs: number; maxMs: number }
  >();
  let grandTotal = 0;

  for (const s of samples) {
    const calls = s.calls ?? 1;
    const sampleMax = s.maxMs ?? s.ms;
    grandTotal += s.ms;
    const key = `${s.module.toLowerCase()}\u0000${s.procedure.toLowerCase()}`;
    const existing = map.get(key) ?? {
      module: s.module,
      procedure: s.procedure,
      calls: 0,
      totalMs: 0,
      maxMs: 0,
    };
    existing.calls += calls;
    existing.totalMs += s.ms;
    if (sampleMax > existing.maxMs) existing.maxMs = sampleMax;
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
        b.totalMs - a.totalMs ||
        b.calls - a.calls ||
        compareLocaleStrings(a.procedure, b.procedure),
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
