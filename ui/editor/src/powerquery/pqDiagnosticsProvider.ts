import { getMLibraryCatalog } from "./mCatalog";
import {
  computeUnusedStepRemovalRange,
  diagnoseMDocument,
  type MAnalyzeOptions,
  type MDiagnostic,
  type MDiagnosticFixRange,
  type MDiagnosticSeverity,
} from "./mDiagnostics";
import { offsetToPosition } from "./mLexer";
import { parseMDocument, type MDocumentAnalysis } from "./mParser";

export type PqDiagnosticsSource = "builtin" | "upstream";

export interface PqDiagnosticsResult {
  readonly diagnostics: MDiagnostic[];
  readonly source: PqDiagnosticsSource;
}

/** Diagnostic shape returned by xlide-engine.exe (`powerQuery/analyze` from upstream xlide_vscode v12+). */
export interface UpstreamPqDiagnostic {
  readonly code: string;
  readonly severity: MDiagnosticSeverity;
  readonly message: string;
  readonly start: number;
  readonly end: number;
}

/** Cross-query cycle reported by upstream `analyzePowerQueryGraph`. */
export interface UpstreamPqGraphCycle {
  readonly queryName: string;
  readonly cycle: readonly string[];
  readonly message: string;
}

function computeLineStarts(text: string): number[] {
  const starts: number[] = [0];
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    if (ch === 13) {
      if (text.charCodeAt(i + 1) === 10) i++;
      starts.push(i + 1);
    } else if (ch === 10) {
      starts.push(i + 1);
    }
  }
  return starts;
}

/**
 * Converts upstream `xlide_vscode` M diagnostics (UTF-16 offsets) into editor `MDiagnostic`
 * records with 1-based line/column positions. No local fallback analyzer is invoked.
 */
export function adaptUpstreamPqDiagnostics(
  formula: string,
  upstream: readonly UpstreamPqDiagnostic[],
  cycles: readonly UpstreamPqGraphCycle[] = [],
  queryName?: string,
): MDiagnostic[] {
  const lineStarts = computeLineStarts(formula);
  const maxOff = formula.length;
  const out: MDiagnostic[] = [];

  let parsed: MDocumentAnalysis | null = null;
  const getParsed = (): MDocumentAnalysis => (parsed ??= parseMDocument(formula));

  for (const d of upstream) {
    const start = Math.max(0, Math.min(maxOff, d.start));
    const end = Math.max(start, Math.min(maxOff, d.end));
    const sPos = offsetToPosition(lineStarts, start);
    const ePos = offsetToPosition(lineStarts, end);
    const isUnused = d.code === "pq-unused-step";

    let message = d.message;
    let fixTitle: string | undefined;
    let fixReplacement: string | undefined;
    let fixRange: MDiagnosticFixRange | undefined;

    if (d.code === "pq-trailing-comma") {
      fixTitle = "Remove trailing comma before 'in'";
      fixReplacement = "";
    } else if (d.code === "pq-unknown-stdlib-member") {
      const rawName = formula.slice(start, end).trim() || /^'([^']+)'/.exec(d.message)?.[1] || "";
      if (rawName) {
        const catalog = getMLibraryCatalog();
        // Suppress false positives when the member exists (exact case) in the full Excel Power
        // Query catalog, even if the upstream analyzer's stdlib subset omits it (#433).
        if (catalog.byName.has(rawName)) {
          continue;
        }
        const canonical = catalog.byLowerName.get(rawName.toLowerCase());
        if (canonical && canonical !== rawName) {
          fixTitle = `Replace with '${canonical}'`;
          fixReplacement = canonical;
          if (!message.includes("Did you mean")) {
            message = `'${rawName}' is not a known Excel Power Query member. Did you mean '${canonical}'?`;
          }
        }
      }
      if (fixTitle === undefined) {
        const m = /Did you mean '([^']+)'\?/.exec(d.message);
        if (m?.[1]) {
          fixTitle = `Replace with '${m[1]}'`;
          fixReplacement = m[1];
        }
      }
    } else if (isUnused) {
      const analysis = getParsed();
      for (const scope of analysis.scopes) {
        if (scope.kind !== "let") continue;
        const steps = scope.bindings.filter((b) => b.kind === "step");
        const stepIdx = steps.findIndex(
          (b) => b.token.start <= start && start <= b.token.end,
        );
        if (stepIdx >= 0) {
          const range = computeUnusedStepRemovalRange(analysis, scope, stepIdx, steps);
          if (range) {
            fixTitle = `Remove unused step '${steps[stepIdx]!.name}'`;
            fixReplacement = "";
            fixRange = range;
          }
          break;
        }
      }
    }

    out.push({
      code: d.code,
      // Keep unused steps as blue info squigglies for consistency across the editor.
      severity: isUnused ? "info" : d.severity,
      message,
      startLine: sPos.line,
      startColumn: sPos.column,
      endLine: ePos.line,
      endColumn: ePos.column,
      start,
      end,
      ...(isUnused ? { unnecessary: true } : {}),
      ...(fixTitle !== undefined ? { fixTitle } : {}),
      ...(fixReplacement !== undefined ? { fixReplacement } : {}),
      ...(fixRange !== undefined ? { fixRange } : {}),
    });
  }

  if (queryName && cycles.length > 0) {
    const lower = queryName.toLowerCase();
    // Clamp line-1 span to the actual first line length so end/endColumn never overshoot onto line 2.
    let line1End = lineStarts.length > 1 ? lineStarts[1]! : formula.length;
    while (line1End > 0 && (formula.charCodeAt(line1End - 1) === 10 || formula.charCodeAt(line1End - 1) === 13)) {
      line1End--;
    }
    const spanEnd = Math.min(line1End, 9);
    for (const c of cycles) {
      if (c.queryName.toLowerCase() !== lower) continue;
      out.push({
        code: "pq-cyclic-query",
        severity: "error",
        message: c.message,
        startLine: 1,
        startColumn: 1,
        endLine: 1,
        endColumn: Math.max(2, spanEnd + 1),
        start: 0,
        end: spanEnd,
      });
    }
  }

  return out;
}

/**
 * Pluggable Power Query static-analysis provider seam.
 *
 * Defaults to the lightweight built-in M syntax/catalog checker (`diagnoseMDocument`).
 * When upstream `xlide_vscode` ships Power Query static analysis in the bundled `engine/`
 * sidecar, a sidecar-backed provider can register here without changing the Explorer,
 * Problems pane, Monaco markers, modal workbench, or HTTP API.
 */
export interface PqDiagnosticsProvider {
  readonly id: string;
  readonly source: PqDiagnosticsSource;
  diagnose(analysis: MDocumentAnalysis, options: MAnalyzeOptions): MDiagnostic[];
}

const builtinProvider: PqDiagnosticsProvider = {
  id: "xlide-builtin-pq",
  source: "builtin",
  diagnose(analysis, options) {
    return diagnoseMDocument(analysis, options);
  },
};

let activeProvider: PqDiagnosticsProvider = builtinProvider;
let providerVersion = 1;

export function registerPqDiagnosticsProvider(provider: PqDiagnosticsProvider | null): void {
  activeProvider = provider ?? builtinProvider;
  providerVersion++;
}

export function getPqDiagnosticsProvider(): PqDiagnosticsProvider {
  return activeProvider;
}

export function getPqDiagnosticsProviderVersion(): number {
  return providerVersion;
}

export function runPqDiagnostics(
  analysis: MDocumentAnalysis,
  options: MAnalyzeOptions = {},
): PqDiagnosticsResult {
  return {
    diagnostics: activeProvider.diagnose(analysis, options),
    source: activeProvider.source,
  };
}
