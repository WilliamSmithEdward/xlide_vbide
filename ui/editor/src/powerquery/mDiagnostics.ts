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

  // 6. Semantic & performance static analysis rules (PQ501-PQ509)
  addSemanticAndPerfDiagnostics(analysis, queryExact, diags);

  return diags;
}

const FOLDING_OPERATIONS = new Set<string>([
  "Table.SelectRows",
  "Table.Sort",
  "Table.Group",
  "Table.FirstN",
  "Table.Skip",
  "Table.Range",
  "Table.NestedJoin",
  "Table.Join",
  "Table.Distinct",
]);

function isDescendantScope(scopes: readonly MScope[], scopeId: number, ancestorId: number): boolean {
  let cur: number | null = scopeId;
  while (cur !== null) {
    if (cur === ancestorId) return true;
    cur = scopes[cur]?.parentId ?? null;
  }
  return false;
}

function addSemanticAndPerfDiagnostics(
  analysis: MDocumentAnalysis,
  queryExact: ReadonlySet<string>,
  diags: MDiagnostic[],
): void {
  const tokens = analysis.tokens;

  // PQ501: Empty `let in ...` block
  for (let i = 0; i < tokens.length - 1; i++) {
    const tok = tokens[i]!;
    const next = tokens[i + 1]!;
    if (tok.kind === "keyword" && tok.value === "let" && next.kind === "keyword" && next.value === "in") {
      diags.push({
        code: "PQ501",
        severity: "error",
        message: "Empty 'let ... in' block has no step bindings.",
        startLine: tok.startLine,
        startColumn: tok.startColumn,
        endLine: next.endLine,
        endColumn: next.endColumn,
        start: tok.start,
        end: next.end,
      });
    }
  }

  // PQ505: Literal division by zero (`/ 0`)
  for (let i = 0; i < tokens.length - 1; i++) {
    const tok = tokens[i]!;
    const next = tokens[i + 1]!;
    if (
      tok.kind === "operator" &&
      tok.text === "/" &&
      next.kind === "number" &&
      /^0+(?:\.0+)?(?:e[+-]?\d+)?$/i.test(next.text)
    ) {
      diags.push({
        code: "PQ505",
        severity: "warning",
        message: "Division by literal zero produces Infinity or NaN in Power Query M.",
        startLine: tok.startLine,
        startColumn: tok.startColumn,
        endLine: next.endLine,
        endColumn: next.endColumn,
        start: tok.start,
        end: next.end,
      });
    }
  }

  // PQ503: Duplicate record field keys in record literals
  for (const scope of analysis.scopes) {
    if (scope.kind !== "record") continue;
    const seen = new Set<string>();
    for (const b of scope.bindings) {
      if (b.kind !== "field") continue;
      if (seen.has(b.name)) {
        diags.push({
          code: "PQ503",
          severity: "error",
          message: `Duplicate record field '${b.name}'. Record field names must be unique.`,
          startLine: b.token.startLine,
          startColumn: b.token.startColumn,
          endLine: b.token.endLine,
          endColumn: b.token.endColumn,
          start: b.token.start,
          end: b.token.end,
        });
      } else {
        seen.add(b.name);
      }
    }
  }

  // PQ502 (cyclic let steps) & PQ506 (Table.Buffer before folding operations)
  for (const scope of analysis.scopes) {
    if (scope.kind !== "let") continue;
    const steps = scope.bindings.filter((b) => b.kind === "step");
    if (steps.length === 0) continue;

    const stepByName = new Map<string, MBinding>();
    for (const s of steps) stepByName.set(s.name, s);

    // Map each step -> steps in this same `let` scope referenced inside its RHS (without `@`)
    const deps = new Map<string, Set<string>>();
    const selfRefToken = new Map<string, (typeof tokens)[number]>();
    for (const s of steps) deps.set(s.name, new Set());

    for (const ref of analysis.identifierRefs) {
      if (ref.isRecursiveSelf) continue;
      if (!isDescendantScope(analysis.scopes, ref.scopeId, scope.id)) continue;
      const target = stepByName.get(ref.token.value);
      if (!target) continue;

      // Find which step in this let scope owns the RHS containing `ref`
      const owner = steps.find(
        (s) => ref.token.start > s.token.end && ref.token.start >= s.startOffset && ref.token.end <= s.endOffset,
      );
      if (!owner) continue;

      if (owner.name === target.name) {
        // Non-recursive self-shadowing is valid when an outer scope or sibling query defines the same name.
        const outerShadow =
          (scope.parentId !== null && resolveBindingInScope(analysis.scopes, scope.parentId, owner.name) !== null) ||
          queryExact.has(owner.name);
        if (!outerShadow && !selfRefToken.has(owner.name)) {
          selfRefToken.set(owner.name, ref.token);
          deps.get(owner.name)!.add(target.name);
        }
      } else {
        deps.get(owner.name)!.add(target.name);
      }
    }

    // DFS cycle detection within this let scope
    const state = new Map<string, 0 | 1 | 2>(); // 0=unvisited, 1=visiting, 2=done
    const reportedCycle = new Set<string>();
    const visit = (name: string, stack: string[]): void => {
      state.set(name, 1);
      stack.push(name);
      for (const next of deps.get(name) ?? []) {
        const st = state.get(next) ?? 0;
        if (st === 1) {
          if (!reportedCycle.has(next)) {
            reportedCycle.add(next);
            const binding = stepByName.get(next)!;
            const selfTok = next === name ? selfRefToken.get(next) : undefined;
            const cycleStart = stack.indexOf(next);
            const chain = [...stack.slice(cycleStart), next].join(" -> ");
            diags.push({
              code: "PQ502",
              severity: "error",
              message: selfTok
                ? `Cyclic reference: step '${next}' references itself without '@'. Use '@${selfTok.text}' for explicit recursion.`
                : `Cyclic step dependency detected: ${chain}.`,
              startLine: (selfTok ?? binding.token).startLine,
              startColumn: (selfTok ?? binding.token).startColumn,
              endLine: (selfTok ?? binding.token).endLine,
              endColumn: (selfTok ?? binding.token).endColumn,
              start: (selfTok ?? binding.token).start,
              end: (selfTok ?? binding.token).end,
              ...(selfTok
                ? {
                    fixTitle: `Prefix recursive reference with '@'`,
                    fixReplacement: `@${selfTok.text}`,
                    fixRange: {
                      startLine: selfTok.startLine,
                      startColumn: selfTok.startColumn,
                      endLine: selfTok.endLine,
                      endColumn: selfTok.endColumn,
                    },
                  }
                : {}),
            });
          }
        } else if (st === 0) {
          visit(next, stack);
        }
      }
      stack.pop();
      state.set(name, 2);
    };
    for (const s of steps) {
      if ((state.get(s.name) ?? 0) === 0) {
        visit(s.name, []);
      }
    }

    // PQ506: Table.Buffer called before downstream folding operations in this let scope
    const bufferedSteps = new Map<string, { call: (typeof analysis.calls)[number]; buffersSort: boolean }>();
    const foldingConsumers = new Map<string, string[]>(); // stepName -> list of folding callees in that step
    for (const call of analysis.calls) {
      if (!isDescendantScope(analysis.scopes, call.scopeId, scope.id)) continue;
      const owner = steps.find(
        (s) => call.calleeToken.start > s.token.end && call.calleeToken.start >= s.startOffset && call.calleeToken.end <= s.endOffset,
      );
      if (!owner) continue;
      if (call.callee === "Table.Buffer") {
        const arg0 = call.argRanges[0];
        const arg0Slice = arg0 ? analysis.source.slice(arg0.start, arg0.end) : "";
        const buffersSort =
          /\bTable\.Sort\b/.test(arg0Slice) ||
          [...(deps.get(owner.name) ?? [])].some((depName) => {
            const depStep = stepByName.get(depName);
            return depStep?.operation === "Table.Sort";
          });
        bufferedSteps.set(owner.name, { call, buffersSort });
      } else if (FOLDING_OPERATIONS.has(call.callee)) {
        let list = foldingConsumers.get(owner.name);
        if (!list) {
          list = [];
          foldingConsumers.set(owner.name, list);
        }
        list.push(call.callee);
      }
    }

    if (bufferedSteps.size > 0 && foldingConsumers.size > 0) {
      // Build reverse dependency map (step -> downstream dependents)
      const reverseDeps = new Map<string, Set<string>>();
      for (const [from, targets] of deps) {
        for (const t of targets) {
          let r = reverseDeps.get(t);
          if (!r) {
            r = new Set();
            reverseDeps.set(t, r);
          }
          r.add(from);
        }
      }

      for (const [bufStepName, info] of bufferedSteps) {
        const visited = new Set<string>();
        const queue = [...(reverseDeps.get(bufStepName) ?? [])];
        let foundFoldingOp: string | null = null;
        while (queue.length > 0 && !foundFoldingOp) {
          const cur = queue.shift()!;
          if (visited.has(cur)) continue;
          visited.add(cur);
          const ops = foldingConsumers.get(cur);
          if (ops) {
            for (const op of ops) {
              // Allow the idiomatic Table.Buffer(Table.Sort(...)) + Table.Distinct pattern.
              if (op === "Table.Distinct" && info.buffersSort) continue;
              foundFoldingOp = op;
              break;
            }
          }
          for (const nxt of reverseDeps.get(cur) ?? []) {
            if (!visited.has(nxt)) queue.push(nxt);
          }
        }
        if (foundFoldingOp) {
          diags.push({
            code: "PQ506",
            severity: "warning",
            message: `'Table.Buffer' in step '${bufStepName}' runs before '${foundFoldingOp}', which can break query folding.`,
            startLine: info.call.calleeToken.startLine,
            startColumn: info.call.calleeToken.startColumn,
            endLine: info.call.calleeToken.endLine,
            endColumn: info.call.calleeToken.endColumn,
            start: info.call.calleeToken.start,
            end: info.call.calleeToken.end,
          });
        }
      }
    }
  }

  // Call-based semantic/perf checks: PQ504, PQ507, PQ508, PQ509
  for (const call of analysis.calls) {
    if (!call.closeParen) continue;

    // PQ504: Duplicate table column names in #table({...}, ...) or Table.RenameColumns(t, {...})
    if (call.callee === "#table" && call.argRanges.length >= 1) {
      const arg0 = call.argRanges[0]!;
      const argTokens = tokens.filter((t) => t.start >= arg0.start && t.end <= arg0.end);
      if (argTokens.length >= 2 && argTokens[0]!.text === "{") {
        const seenCols = new Set<string>();
        let braceDepth = 0;
        for (const t of argTokens) {
          if (t.text === "{") braceDepth++;
          else if (t.text === "}") braceDepth--;
          else if (braceDepth === 1 && t.kind === "string") {
            const colName = t.value.replace(/^"|"$/g, "");
            if (seenCols.has(colName)) {
              diags.push({
                code: "PQ504",
                severity: "error",
                message: `Duplicate column name '${colName}' in '#table'.`,
                startLine: t.startLine,
                startColumn: t.startColumn,
                endLine: t.endLine,
                endColumn: t.endColumn,
                start: t.start,
                end: t.end,
              });
            } else {
              seenCols.add(colName);
            }
          }
        }
      }
    } else if (call.callee === "Table.RenameColumns" && call.argRanges.length >= 2) {
      const arg1 = call.argRanges[1]!;
      const argTokens = tokens.filter((t) => t.start >= arg1.start && t.end <= arg1.end);
      // Extract the 2nd string literal of each inner `{ "old", "new" }` pair
      const seenNew = new Set<string>();
      let depth = 0;
      let pairStrings: (typeof tokens)[number][] = [];
      for (const t of argTokens) {
        if (t.text === "{") {
          depth++;
          if (depth === 2) pairStrings = [];
        } else if (t.text === "}") {
          if (depth === 2 && pairStrings.length >= 2) {
            const targetTok = pairStrings[1]!;
            const targetName = targetTok.value.replace(/^"|"$/g, "");
            if (seenNew.has(targetName)) {
              diags.push({
                code: "PQ504",
                severity: "error",
                message: `Duplicate target column name '${targetName}' in 'Table.RenameColumns'.`,
                startLine: targetTok.startLine,
                startColumn: targetTok.startColumn,
                endLine: targetTok.endLine,
                endColumn: targetTok.endColumn,
                start: targetTok.start,
                end: targetTok.end,
              });
            } else {
              seenNew.add(targetName);
            }
          }
          depth--;
        } else if (depth === 2 && t.kind === "string") {
          pairStrings.push(t);
        }
      }
    }

    // PQ507: Table.RowCount / List.Count inside `each` (O(N^2) cliff), skipping idiomatic per-row counts
    if ((call.callee === "Table.RowCount" || call.callee === "List.Count") && call.argRanges.length >= 1) {
      let curScope: number | null = call.scopeId;
      let insideEach = false;
      while (curScope !== null) {
        const sc: MScope | undefined = analysis.scopes[curScope];
        if (!sc) break;
        if (sc.kind === "each") {
          insideEach = true;
          break;
        }
        if (sc.kind === "function") break;
        curScope = sc.parentId;
      }
      if (insideEach) {
        const arg0 = call.argRanges[0]!;
        const argText = analysis.source.slice(arg0.start, arg0.end).trim();
        // Suppress idiomatic per-row / per-group counts: `Table.RowCount(_)`, `List.Count([Col])`
        const isIdiomaticPerRow = argText === "_" || /^\[[^\]]+\]$/.test(argText);
        if (!isIdiomaticPerRow) {
          diags.push({
            code: "PQ507",
            severity: "warning",
            message: `'${call.callee}' inside 'each' re-evaluates on every row and can cause O(N^2) slowdowns. Pre-compute it in a separate step.`,
            startLine: call.calleeToken.startLine,
            startColumn: call.calleeToken.startColumn,
            endLine: call.closeParen.endLine,
            endColumn: call.closeParen.endColumn,
            start: call.calleeToken.start,
            end: call.closeParen.end,
          });
        }
      }
    }

    // PQ508: Dynamic URL concatenation (`&`) in Web.Contents 1st argument
    if (call.callee === "Web.Contents" && call.argRanges.length >= 1) {
      const arg0 = call.argRanges[0]!;
      const amp = tokens.find((t) => t.start >= arg0.start && t.end <= arg0.end && t.kind === "operator" && t.text === "&");
      if (amp) {
        diags.push({
          code: "PQ508",
          severity: "warning",
          message: "Dynamic URL concatenation in 'Web.Contents' can break scheduled refresh and privacy checks. Use a static base URL with 'RelativePath' and 'Query' options.",
          startLine: amp.startLine,
          startColumn: amp.startColumn,
          endLine: amp.endLine,
          endColumn: amp.endColumn,
          start: amp.start,
          end: amp.end,
        });
      }
    }

    // PQ509: Hardcoded local user path in File.Contents / Folder.Files / Folder.Contents
    if (
      (call.callee === "File.Contents" || call.callee === "Folder.Files" || call.callee === "Folder.Contents") &&
      call.argRanges.length >= 1
    ) {
      const firstTok = call.argRanges[0]!.firstToken;
      const unquotedPath = firstTok?.kind === "string" ? firstTok.value.replace(/^"|"$/g, "") : "";
      if (firstTok?.kind === "string" && /^[A-Za-z]:\\Users\\/i.test(unquotedPath)) {
        diags.push({
          code: "PQ509",
          severity: "info",
          message: "Hardcoded user-profile path will break on other machines. Consider using a parameter or relative workbook path.",
          startLine: firstTok.startLine,
          startColumn: firstTok.startColumn,
          endLine: firstTok.endLine,
          endColumn: firstTok.endColumn,
          start: firstTok.start,
          end: firstTok.end,
        });
      }
    }
  }
}
