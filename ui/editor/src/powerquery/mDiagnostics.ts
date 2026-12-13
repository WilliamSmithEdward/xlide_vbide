import { formatMIdentifier, getMLibraryCatalog } from "./mCatalog";
import { resolveBindingInScope, type MDocumentAnalysis } from "./mParser";

export type MDiagnosticSeverity = "error" | "warning" | "info";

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
  /** Optional quick-fix replacement text for this diagnostic's span. */
  readonly fixTitle?: string;
  readonly fixReplacement?: string;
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

export function diagnoseMDocument(
  analysis: MDocumentAnalysis,
  options: MAnalyzeOptions = {},
): MDiagnostic[] {
  const diags: MDiagnostic[] = [];
  const catalog = getMLibraryCatalog();

  // 1. Lexer errors
  for (const err of analysis.lexErrors) {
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
    });
  }

  // 2. Parser structural errors
  for (const err of analysis.parseErrors) {
    const isTrailingComma = err.code === "PQ104";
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
      ...(isTrailingComma ? { fixTitle: "Remove trailing comma before 'in'", fixReplacement: "" } : {}),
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

  // 3. Identifier resolution: case mismatches, unknown stdlib members, enum typos
  for (const ref of analysis.identifierRefs) {
    const tok = ref.token;
    const name = tok.value;

    // Local scope binding?
    const local = resolveBindingInScope(analysis.scopes, ref.scopeId, name);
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

    // Case mismatch against an in-scope local binding?
    const lowerName = name.toLowerCase();
    let localCaseMatch: string | null = null;
    let curScopeId: number | null = ref.scopeId;
    while (curScopeId !== null && !localCaseMatch) {
      const sc: (typeof analysis.scopes)[number] | undefined = analysis.scopes[curScopeId];
      if (!sc) break;
      for (const b of sc.bindings) {
        if (b.name.toLowerCase() === lowerName) {
          localCaseMatch = b.rawName;
          break;
        }
      }
      curScopeId = sc.parentId;
    }
    if (localCaseMatch) {
      diags.push({
        code: "PQ203",
        severity: "error",
        message: `Power Query M is case-sensitive: '${name}' does not match step '${localCaseMatch}'.`,
        startLine: tok.startLine,
        startColumn: tok.startColumn,
        endLine: tok.endLine,
        endColumn: tok.endColumn,
        start: tok.start,
        end: tok.end,
        fixTitle: `Change to '${localCaseMatch}'`,
        fixReplacement: localCaseMatch,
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

  // 4. Deterministic argument count and enum parameter checks against the Excel stdlib catalog
  for (const call of analysis.calls) {
    if (!call.closeParen) continue; // Don't nag while still typing an unclosed call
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

  // 5. Unused `let` step warnings (skip when syntax errors exist to avoid noisy false positives)
  if (analysis.lexErrors.length === 0 && analysis.parseErrors.length === 0) {
    for (const scope of analysis.scopes) {
      if (scope.kind !== "let") continue;
      for (const b of scope.bindings) {
        if (b.kind !== "step" || b.isResultStep) continue;
        if (!referencedBindingTokens.has(b.token.start)) {
          diags.push({
            code: "PQ401",
            severity: "warning",
            message: `Step '${b.name}' is defined but never referenced.`,
            startLine: b.token.startLine,
            startColumn: b.token.startColumn,
            endLine: b.token.endLine,
            endColumn: b.token.endColumn,
            start: b.token.start,
            end: b.token.end,
            unnecessary: true,
          });
        }
      }
    }
  }

  return diags;
}
