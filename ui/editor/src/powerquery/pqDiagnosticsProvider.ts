import "../i18nCatalog.js";
import { uiT } from "../i18n.js";
import { suggestMStdLibMember } from "./mCatalog.js";
import { computeLineStarts, offsetToPosition } from "./mLexer.js";
import { parseMDocument, type MBinding, type MDocumentAnalysis, type MScope } from "./mParser.js";

export type MDiagnosticSeverity = "error" | "warning" | "info";

export interface MDiagnosticFixRange {
  readonly startLine: number;
  readonly startColumn: number;
  readonly endLine: number;
  readonly endColumn: number;
}

export interface MDiagnostic {
  readonly code: string;
  readonly severity: MDiagnosticSeverity;
  readonly message: string;
  readonly startLine: number;
  readonly startColumn: number;
  readonly endLine: number;
  readonly endColumn: number;
  readonly start: number;
  readonly end: number;
  readonly unnecessary?: boolean;
  /** Optional quick-fix replacement text (applied to `fixRange` when present, or the diagnostic span). */
  readonly fixTitle?: string;
  readonly fixReplacement?: string;
  readonly fixRange?: MDiagnosticFixRange;
}

/** Diagnostic shape returned by xlide-engine.exe (`powerQuery/analyze` from upstream xlide_vscode v12+). */
export interface UpstreamPqDiagnostic {
  readonly code: string;
  readonly severity: MDiagnosticSeverity;
  readonly message: string;
  readonly start: number;
  readonly end: number;
  readonly startLine?: number;
  readonly startColumn?: number;
  readonly endLine?: number;
  readonly endColumn?: number;
  readonly suggestion?: string;
}

/** Cross-query cycle reported by upstream `analyzePowerQueryGraph`. */
export interface UpstreamPqGraphCycle {
  readonly queryName: string;
  readonly cycle: readonly string[];
  readonly message: string;
}

export function computeUnusedStepRemovalRange(
  analysis: MDocumentAnalysis,
  scope: MScope,
  stepIdx: number,
  steps: readonly MBinding[],
): MDiagnosticFixRange | undefined {
  if (steps.length < 2) return undefined;
  const step = steps[stepIdx]!;
  const src = analysis.source;
  let removeStart = step.startOffset;
  let removeEnd = step.endOffset;

  if (stepIdx < steps.length - 1) {
    // Non-final step: locate the actual comma token after this step (skipping comments safely).
    const commaTok = analysis.tokens.find((t) => t.start >= removeEnd);
    if (commaTok && commaTok.kind === "punct" && commaTok.value === ",") {
      let p = commaTok.end;
      while (p < src.length && (src[p] === " " || src[p] === "\t")) p++;
      if (src[p] === "\r" && src[p + 1] === "\n") p += 2;
      else if (src[p] === "\n" || src[p] === "\r") p++;
      removeEnd = p;
      // Also strip leading indentation on the step's own line if nothing else precedes it on that line.
      let lineStart = removeStart;
      while (lineStart > 0 && src[lineStart - 1] !== "\n" && src[lineStart - 1] !== "\r") {
        lineStart--;
      }
      if (/^[ \t]*$/.test(src.slice(lineStart, removeStart))) {
        removeStart = lineStart;
      }
    } else {
      return undefined;
    }
  } else {
    // Last step before `in`: locate the actual comma token between the preceding step and this step
    // (never scanning raw comment text where a `,` inside `/* ... */` would corrupt the comment).
    const prevStep = steps[stepIdx - 1]!;
    const commaTok = analysis.tokens.find(
      (t) => t.start >= prevStep.endOffset && t.end <= removeStart,
    );
    if (commaTok && commaTok.kind === "punct" && commaTok.value === ",") {
      removeStart = commaTok.start;
    } else {
      return undefined;
    }
  }

  if (removeStart >= removeEnd || removeStart < scope.startOffset) return undefined;
  const sPos = offsetToPosition(analysis.lineStarts, removeStart);
  const ePos = offsetToPosition(analysis.lineStarts, removeEnd);
  return {
    startLine: sPos.line,
    startColumn: sPos.column,
    endLine: ePos.line,
    endColumn: ePos.column,
  };
}

/**
 * Converts upstream `xlide_vscode` M diagnostics into editor `MDiagnostic` records with
 * 1-based line/column positions. Uses precomputed upstream coordinates directly when present
 * and computes `lineStarts` lazily only when needed.
 */
export function adaptUpstreamPqDiagnostics(
  formula: string,
  upstream: readonly UpstreamPqDiagnostic[],
  cycles: readonly UpstreamPqGraphCycle[] = [],
  queryName?: string,
): MDiagnostic[] {
  const maxOff = formula.length;
  const out: MDiagnostic[] = [];

  let lineStarts: number[] | null = null;
  const getLineStarts = (): number[] => (lineStarts ??= computeLineStarts(formula));

  let parsed: MDocumentAnalysis | null = null;
  const getParsed = (): MDocumentAnalysis => (parsed ??= parseMDocument(formula));

  for (const d of upstream) {
    const start = Math.max(0, Math.min(maxOff, d.start));
    const end = Math.max(start, Math.min(maxOff, d.end));

    let startLine: number;
    let startColumn: number;
    let endLine: number;
    let endColumn: number;
    if (
      d.startLine !== undefined &&
      d.startColumn !== undefined &&
      d.endLine !== undefined &&
      d.endColumn !== undefined
    ) {
      startLine = d.startLine;
      startColumn = d.startColumn;
      endLine = d.endLine;
      endColumn = d.endColumn;
    } else {
      const starts = getLineStarts();
      const sPos = offsetToPosition(starts, start);
      const ePos = offsetToPosition(starts, end);
      startLine = d.startLine ?? sPos.line;
      startColumn = d.startColumn ?? sPos.column;
      endLine = d.endLine ?? ePos.line;
      endColumn = d.endColumn ?? ePos.column;
    }

    const isUnused = d.code === "pq-unused-step";

    let fixTitle: string | undefined;
    let fixReplacement: string | undefined;
    let fixRange: MDiagnosticFixRange | undefined;

    if (d.code === "pq-trailing-comma") {
      fixTitle = uiT("ui.vbide.pq.fix.removeTrailingComma");
      fixReplacement = "";
    } else if (d.code === "pq-unknown-stdlib-member") {
      let suggestion = d.suggestion && d.suggestion.length > 0 ? d.suggestion : undefined;
      if (!suggestion) {
        const callee = formula.slice(start, end).trim();
        const dot = callee.indexOf(".");
        if (dot > 0) {
          suggestion = suggestMStdLibMember(callee.slice(0, dot), callee.slice(dot + 1));
        }
      }
      if (suggestion) {
        fixTitle = uiT("ui.vbide.pq.fix.replaceWith", { suggestion });
        fixReplacement = suggestion;
      }
    } else if (isUnused) {
      const analysis = getParsed();
      for (const scope of analysis.scopes) {
        if (scope.kind !== "let") continue;
        const steps = scope.bindings.filter((b) => b.kind === "step");
        const stepIdx = steps.findIndex((b) => b.token.start <= start && start <= b.token.end);
        if (stepIdx >= 0) {
          const range = computeUnusedStepRemovalRange(analysis, scope, stepIdx, steps);
          if (range) {
            fixTitle = uiT("ui.vbide.pq.fix.removeUnusedStep", { name: steps[stepIdx]!.name });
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
      message: d.message,
      startLine,
      startColumn,
      endLine,
      endColumn,
      start,
      end,
      ...(isUnused ? { unnecessary: true } : {}),
      ...(fixTitle !== undefined ? { fixTitle } : {}),
      ...(fixReplacement !== undefined ? { fixReplacement } : {}),
      ...(fixRange !== undefined ? { fixRange } : {}),
    });
  }

  if (queryName && cycles.length > 0) {
    const starts = getLineStarts();
    const lower = queryName.toLowerCase();
    // Clamp line-1 span to the actual first line length so end/endColumn never overshoot onto line 2.
    let line1End = starts.length > 1 ? starts[1]! : formula.length;
    while (
      line1End > 0 &&
      (formula.charCodeAt(line1End - 1) === 10 || formula.charCodeAt(line1End - 1) === 13)
    ) {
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
