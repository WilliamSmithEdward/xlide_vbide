import { M_INTRINSIC_BY_LOWER, M_INTRINSIC_MAP, formatMIdentifier, getMLibraryCatalog } from "./mCatalog";
import { offsetToPosition } from "./mLexer";
import { resolveBindingCaseInsensitive, resolveBindingInScope, type MBinding, type MDocumentAnalysis, type MScope } from "./mParser";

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

function levenshtein(a: string, b: string): number {
  const m = a.length;
  const n = b.length;
  if (Math.abs(m - n) > 3) return 99;
  const dp: number[] = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    let prev = dp[0]!;
    dp[0] = i;
    for (let j = 1; j <= n; j++) {
      const tmp = dp[j]!;
      const cost = a.charCodeAt(i - 1) === b.charCodeAt(j - 1) ? 0 : 1;
      dp[j] = Math.min(dp[j]! + 1, dp[j - 1]! + 1, prev + cost);
      prev = tmp;
    }
  }
  return dp[n]!;
}

function closestMemberInNamespace(ns: string, member: string): string | null {
  const catalog = getMLibraryCatalog();
  const list = catalog.byNamespace.get(ns);
  if (!list || list.length === 0) return null;
  const targetLower = member.toLowerCase();
  let best: string | null = null;
  let bestDist = 3;
  for (const sym of list) {
    const d = levenshtein(targetLower, sym.member.toLowerCase());
    if (d < bestDist) {
      bestDist = d;
      best = sym.name;
    }
  }
  return best;
}

export interface MAnalyzeOptions {
  /** Names of other queries in the same workbook (case-sensitive in M). */
  readonly workbookQueries?: readonly string[];
  /** Name of the current query (so self-recursion via @Name is known). */
  readonly currentQueryName?: string;
}

function computeUnusedStepRemovalRange(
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
    const commaTok = analysis.tokens.find((t) => t.start >= prevStep.endOffset && t.end <= removeStart);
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

export function diagnoseMDocument(
  analysis: MDocumentAnalysis,
  options: MAnalyzeOptions = {},
): MDiagnostic[] {
  const diags: MDiagnostic[] = [];
  const catalog = getMLibraryCatalog();

  // 1. Lexer errors (with case-fix quick fix for mis-cased intrinsics like #Date -> #date)
  for (const err of analysis.lexErrors) {
    let message = err.message;
    let fixTitle: string | undefined;
    let fixReplacement: string | undefined;
    if (err.code === "PQ004") {
      const raw = analysis.source.slice(err.start, err.end);
      const exactIntr = M_INTRINSIC_BY_LOWER.get(raw.toLowerCase());
      if (exactIntr) {
        message = `Power Query M is case-sensitive: intrinsic '${raw}' should be '${exactIntr.name}'.`;
        fixTitle = `Change to '${exactIntr.name}'`;
        fixReplacement = exactIntr.name;
      }
    }
    diags.push({
      code: err.code,
      severity: "error",
      message,
      startLine: err.startLine,
      startColumn: err.startColumn,
      endLine: err.endLine,
      endColumn: err.endColumn,
      start: err.start,
      end: err.end,
      ...(fixTitle !== undefined && fixReplacement !== undefined ? { fixTitle, fixReplacement } : {}),
    });
  }

  // 2. Parser structural errors
  for (const err of analysis.parseErrors) {
    let fixTitle: string | undefined;
    let fixReplacement: string | undefined;
    let fixRange: MDiagnosticFixRange | undefined;
    if (err.code === "PQ104") {
      fixTitle = "Remove trailing comma before 'in'";
      fixReplacement = "";
    } else if (err.code === "PQ114") {
      fixTitle = "Remove trailing comma";
      fixReplacement = "";
    } else if (err.code === "PQ108" && err.insertLine !== undefined && err.insertColumn !== undefined) {
      fixTitle = "Insert missing ','";
      fixReplacement = ",";
      fixRange = {
        startLine: err.insertLine,
        startColumn: err.insertColumn,
        endLine: err.insertLine,
        endColumn: err.insertColumn,
      };
    } else if (err.code === "PQ111" && err.insertLine !== undefined && err.insertColumn !== undefined) {
      fixTitle = "Add 'else null'";
      fixReplacement = " else null";
      fixRange = {
        startLine: err.insertLine,
        startColumn: err.insertColumn,
        endLine: err.insertLine,
        endColumn: err.insertColumn,
      };
    }
    diags.push({
      code: err.code,
      severity: "error",
      message: err.message,
      startLine: err.startLine,
      startColumn: err.startColumn,
      endLine: err.endLine,
      endColumn: err.endColumn,
      start: err.start,
      end: err.end,
      ...(fixTitle !== undefined && fixReplacement !== undefined
        ? { fixTitle, fixReplacement, ...(fixRange ? { fixRange } : {}) }
        : {}),
    });
  }

  // Build workbook query lookup tables (exact + case-insensitive)
  const queryExact = new Set<string>(options.workbookQueries ?? []);
  if (options.currentQueryName) queryExact.add(options.currentQueryName);
  const queryByLower = new Map<string, string>();
  for (const q of queryExact) {
    queryByLower.set(q.toLowerCase(), q);
  }

  // Track which local bindings are referenced at least once
  const referencedBindingTokens = new Set<number>();

  // 3. Identifier resolution: local scope -> workbook queries -> standard library (matches M shadowing order)
  for (const ref of analysis.identifierRefs) {
    const tok = ref.token;
    const name = tok.value;
    const exclude = ref.excludeBindingStarts ?? ref.excludeBindingStart;

    // Local scope binding? (respects M non-recursive self-exclusion unless `@`)
    const local = resolveBindingInScope(analysis.scopes, ref.scopeId, name, exclude);
    if (local) {
      referencedBindingTokens.add(local.token.start);
      continue;
    }

    // Exact standard library match?
    if (catalog.byName.has(name)) {
      continue;
    }

    // Exact workbook query match?
    if (queryExact.has(name)) {
      continue;
    }

    // Case mismatch against an in-scope local binding FIRST (local steps/params shadow queries & stdlib)
    const localCaseMatch = resolveBindingCaseInsensitive(analysis.scopes, ref.scopeId, name, exclude);
    if (localCaseMatch) {
      const kindLabel =
        localCaseMatch.kind === "param"
          ? "parameter"
          : localCaseMatch.kind === "field"
            ? "field"
            : localCaseMatch.kind === "shared"
              ? "section member"
              : "step";
      const replacement = formatMIdentifier(localCaseMatch.name);
      diags.push({
        code: "PQ203",
        severity: "error",
        message: `Power Query M is case-sensitive: '${name}' does not match ${kindLabel} '${localCaseMatch.rawName}'.`,
        startLine: tok.startLine,
        startColumn: tok.startColumn,
        endLine: tok.endLine,
        endColumn: tok.endColumn,
        start: tok.start,
        end: tok.end,
        fixTitle: `Change to '${replacement}'`,
        fixReplacement: replacement,
      });
      continue;
    }

    // Case mismatch against a workbook query?
    const exactQuery = queryByLower.get(name.toLowerCase());
    if (exactQuery) {
      const replacement = formatMIdentifier(exactQuery);
      diags.push({
        code: "PQ202",
        severity: "error",
        message: `Power Query M is case-sensitive: query '${name}' should be '${exactQuery}'.`,
        startLine: tok.startLine,
        startColumn: tok.startColumn,
        endLine: tok.endLine,
        endColumn: tok.endColumn,
        start: tok.start,
        end: tok.end,
        fixTitle: `Change to '${replacement}'`,
        fixReplacement: replacement,
      });
      continue;
    }

    // Case mismatch against standard library? (M is case-sensitive!)
    const exactLib = catalog.byLowerName.get(name.toLowerCase());
    if (exactLib) {
      diags.push({
        code: "PQ201",
        severity: "error",
        message: `Power Query M is case-sensitive: '${name}' should be '${exactLib}'.`,
        startLine: tok.startLine,
        startColumn: tok.startColumn,
        endLine: tok.endLine,
        endColumn: tok.endColumn,
        start: tok.start,
        end: tok.end,
        fixTitle: `Change to '${exactLib}'`,
        fixReplacement: exactLib,
      });
      continue;
    }

    // Unknown member in a known standard library namespace (e.g. Table.SelectRow, JoinKind.Outer)
    const dot = name.indexOf(".");
    if (dot > 0 && tok.kind === "identifier") {
      const ns = name.slice(0, dot);
      const member = name.slice(dot + 1);
      if (catalog.byNamespace.has(ns)) {
        const suggestion = closestMemberInNamespace(ns, member);
        diags.push({
          code: "PQ204",
          severity: "error",
          message: suggestion
            ? `Unknown Power Query member '${name}'. Did you mean '${suggestion}'?`
            : `Unknown Power Query member '${name}' in namespace '${ns}'.`,
          startLine: tok.startLine,
          startColumn: tok.startColumn,
          endLine: tok.endLine,
          endColumn: tok.endColumn,
          start: tok.start,
          end: tok.end,
          ...(suggestion ? { fixTitle: `Replace with '${suggestion}'`, fixReplacement: suggestion } : {}),
        });
      }
    }
  }

  // 4. Deterministic argument count and enum parameter checks against intrinsics & Excel stdlib catalog
  for (const call of analysis.calls) {
    if (!call.closeParen) continue; // Don't nag while still typing an unclosed call

    // Intrinsic calls: #date(y,m,d), #table(cols,rows), or invalid calls on #shared(), #infinity(), etc.
    if (call.calleeToken.kind === "intrinsic") {
      const intr = M_INTRINSIC_MAP.get(call.callee);
      if (intr) {
        if (!intr.callable) {
          diags.push({
            code: "PQ304",
            severity: "error",
            message: `'${intr.name}' is a constant value, not a callable function.`,
            startLine: call.calleeToken.startLine,
            startColumn: call.calleeToken.startColumn,
            endLine: call.closeParen.endLine,
            endColumn: call.closeParen.endColumn,
            start: call.calleeToken.start,
            end: call.closeParen.end,
          });
        } else if (call.argCount < intr.minArgs) {
          diags.push({
            code: "PQ301",
            severity: "error",
            message: `'${intr.name}' requires ${intr.minArgs} argument${intr.minArgs === 1 ? "" : "s"}, but got ${call.argCount}.`,
            startLine: call.calleeToken.startLine,
            startColumn: call.calleeToken.startColumn,
            endLine: call.closeParen.endLine,
            endColumn: call.closeParen.endColumn,
            start: call.calleeToken.start,
            end: call.closeParen.end,
          });
        } else if (call.argCount > intr.maxArgs) {
          diags.push({
            code: "PQ302",
            severity: "error",
            message: `'${intr.name}' accepts at most ${intr.maxArgs} argument${intr.maxArgs === 1 ? "" : "s"}, but got ${call.argCount}.`,
            startLine: call.calleeToken.startLine,
            startColumn: call.calleeToken.startColumn,
            endLine: call.closeParen.endLine,
            endColumn: call.closeParen.endColumn,
            start: call.calleeToken.start,
            end: call.closeParen.end,
          });
        }
      }
      continue;
    }

    // Skip stdlib checks when a local step/parameter shadows the callee name.
    if (resolveBindingInScope(analysis.scopes, call.scopeId, call.callee, call.excludeBindingStarts)) continue;
    const sym = catalog.byName.get(call.callee);
    if (!sym || sym.kind !== "function") continue;

    if (call.argCount < sym.minArgs) {
      diags.push({
        code: "PQ301",
        severity: "error",
        message: `'${sym.name}' requires at least ${sym.minArgs} argument${sym.minArgs === 1 ? "" : "s"}, but got ${call.argCount}.`,
        startLine: call.calleeToken.startLine,
        startColumn: call.calleeToken.startColumn,
        endLine: call.closeParen.endLine,
        endColumn: call.closeParen.endColumn,
        start: call.calleeToken.start,
        end: call.closeParen.end,
      });
    } else if (call.argCount > sym.maxArgs) {
      diags.push({
        code: "PQ302",
        severity: "error",
        message: `'${sym.name}' accepts at most ${sym.maxArgs} argument${sym.maxArgs === 1 ? "" : "s"}, but got ${call.argCount}.`,
        startLine: call.calleeToken.startLine,
        startColumn: call.calleeToken.startColumn,
        endLine: call.closeParen.endLine,
        endColumn: call.closeParen.endColumn,
        start: call.calleeToken.start,
        end: call.closeParen.end,
      });
    }

    // Check enum-typed argument mismatches (e.g. passing Order.Ascending where JoinKind.Type is expected)
    for (let idx = 0; idx < Math.min(call.argRanges.length, sym.params.length); idx++) {
      const param = sym.params[idx]!;
      const arg = call.argRanges[idx]!;
      if (!param.enumNamespace || !arg.firstToken) continue;
      const argTok = arg.firstToken;
      if (argTok.kind !== "identifier") continue;
      // Only flag single-token enum arguments; compound expressions like `Order.Ascending + 1` are not plain enum literals.
      if (analysis.source.slice(argTok.end, arg.end).trim().length > 0) continue;
      const argSym = catalog.byName.get(argTok.value);
      if (argSym && argSym.kind === "enum" && argSym.namespace !== param.enumNamespace) {
        diags.push({
          code: "PQ303",
          severity: "error",
          message: `Parameter '${param.name}' of '${sym.name}' expects a '${param.enumNamespace}.*' value, but received '${argTok.value}'.`,
          startLine: argTok.startLine,
          startColumn: argTok.startColumn,
          endLine: argTok.endLine,
          endColumn: argTok.endColumn,
          start: argTok.start,
          end: argTok.end,
        });
      }
    }
  }

  // 5. Unused `let` step hints (info / blue squiggly, matching VBA unused symbols; skip when syntax errors exist)
  if (analysis.lexErrors.length === 0 && analysis.parseErrors.length === 0) {
    for (const scope of analysis.scopes) {
      if (scope.kind !== "let") continue;
      const steps = scope.bindings.filter((b) => b.kind === "step");
      for (let sIdx = 0; sIdx < steps.length; sIdx++) {
        const b = steps[sIdx]!;
        if (b.isResultStep) continue;
        if (!referencedBindingTokens.has(b.token.start)) {
          const fixRange = computeUnusedStepRemovalRange(analysis, scope, sIdx, steps);
          diags.push({
            code: "PQ401",
            severity: "info",
            message: `Step '${b.name}' is defined but never referenced.`,
            startLine: b.token.startLine,
            startColumn: b.token.startColumn,
            endLine: b.token.endLine,
            endColumn: b.token.endColumn,
            start: b.token.start,
            end: b.token.end,
            unnecessary: true,
            ...(fixRange
              ? {
                  fixTitle: `Remove unused step '${b.name}'`,
                  fixReplacement: "",
                  fixRange,
                }
              : {}),
          });
        }
      }
    }
  }

  return diags;
}
