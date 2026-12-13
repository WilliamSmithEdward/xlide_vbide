import { M_KEYWORD_SET, M_PRIMITIVE_TYPE_SET, getMLibraryCatalog } from "./mCatalog";
import { lexM, type MLexError, type MToken } from "./mLexer";

export type MQueryKind = "query" | "function" | "parameter" | "value";

export type MBindingKind = "step" | "param" | "shared";

export interface MBinding {
  readonly name: string;
  readonly rawName: string;
  readonly kind: MBindingKind;
  readonly token: MToken;
  readonly startOffset: number;
  readonly endOffset: number;
  readonly startLine: number;
  readonly endLine: number;
  readonly detail: string;
  readonly typeHint: string;
  readonly operation: string;
  readonly preview: string;
  readonly isOptional?: boolean;
  readonly isResultStep?: boolean;
  readonly scopeId: number;
  readonly children: MBinding[];
}

export interface MScope {
  readonly id: number;
  readonly parentId: number | null;
  readonly kind: "root" | "let" | "function" | "section";
  readonly startOffset: number;
  readonly endOffset: number;
  readonly bindings: MBinding[];
}

export interface MCallSite {
  readonly callee: string;
  readonly calleeToken: MToken;
  readonly openParen: MToken;
  readonly closeParen: MToken | null;
  readonly argCount: number;
  /** Token index ranges [start, end] for each argument, plus comma tokens. */
  readonly argRanges: readonly { start: number; end: number; firstToken: MToken | null }[];
  readonly commaOffsets: readonly number[];
  readonly scopeId: number;
}

export interface MIdentifierRef {
  readonly token: MToken;
  readonly scopeId: number;
  readonly isCallTarget: boolean;
}

export interface MParseError {
  readonly code: string;
  readonly message: string;
  readonly start: number;
  readonly end: number;
  readonly startLine: number;
  readonly startColumn: number;
  readonly endLine: number;
  readonly endColumn: number;
}

export interface MOutlineItem {
  readonly name: string;
  readonly rawName: string;
  readonly kind: "Step" | "Function" | "Parameter" | "Query" | "Record" | "List" | "Table" | "Value";
  readonly line: number;
  readonly endLine: number;
  readonly detail: string;
  readonly operation: string;
  readonly isResultStep?: boolean;
  readonly children: readonly MOutlineItem[];
}

export interface MDocumentAnalysis {
  readonly source: string;
  readonly tokens: readonly MToken[];
  readonly allTokens: readonly MToken[];
  readonly lineStarts: readonly number[];
  readonly lexErrors: readonly MLexError[];
  readonly parseErrors: readonly MParseError[];
  readonly queryKind: MQueryKind;
  readonly scopes: readonly MScope[];
  readonly topBindings: readonly MBinding[];
  readonly allBindings: readonly MBinding[];
  readonly outline: readonly MOutlineItem[];
  readonly calls: readonly MCallSite[];
  readonly identifierRefs: readonly MIdentifierRef[];
  /** Unquoted names of external identifiers that are not M stdlib symbols or local bindings. */
  readonly externalRefs: ReadonlySet<string>;
}

function isIdentToken(tok: MToken | undefined): boolean {
  return tok !== undefined && (tok.kind === "identifier" || tok.kind === "quotedIdentifier");
}

function summarizeExpression(source: string, start: number, end: number): string {
  const slice = source.slice(start, Math.min(end, start + 240)).replace(/\s+/g, " ").trim();
  return slice.length > 110 ? `${slice.slice(0, 107)}...` : slice;
}

function detectOperationAndKind(
  tokens: readonly MToken[],
  startIdx: number,
  endIdx: number,
): { operation: string; typeHint: string; outlineKind: MOutlineItem["kind"] } {
  if (startIdx > endIdx || startIdx >= tokens.length) {
    return { operation: "", typeHint: "", outlineKind: "Step" };
  }
  const first = tokens[startIdx]!;
  const second = startIdx + 1 <= endIdx ? tokens[startIdx + 1] : undefined;

  // Check for function expression: (...) => ... or each ...
  if (first.kind === "keyword" && first.value === "each") {
    return { operation: "each", typeHint: "function", outlineKind: "Function" };
  }
  if (first.kind === "punct" && first.value === "(") {
    let depth = 0;
    for (let i = startIdx; i <= endIdx; i++) {
      const t = tokens[i]!;
      if (t.kind === "punct" && t.value === "(") depth++;
      else if (t.kind === "punct" && t.value === ")") {
        depth--;
        if (depth === 0) {
          // Optional return type: (...) as nullable table =>
          for (let j = i + 1; j <= Math.min(endIdx, i + 6); j++) {
            const tj = tokens[j]!;
            if (tj.kind === "operator" && tj.value === "=>") {
              return { operation: "function", typeHint: "function", outlineKind: "Function" };
            }
          }
          break;
        }
      }
    }
  }

  if (first.kind === "keyword" && first.value === "let") {
    return { operation: "let", typeHint: "", outlineKind: "Step" };
  }
  if (first.kind === "punct" && first.value === "[") {
    return { operation: "record", typeHint: "record", outlineKind: "Record" };
  }
  if (first.kind === "punct" && first.value === "{") {
    return { operation: "list", typeHint: "list", outlineKind: "List" };
  }
  if (first.kind === "intrinsic" && first.value === "#table") {
    return { operation: "#table", typeHint: "table", outlineKind: "Table" };
  }
  if (first.kind === "intrinsic") {
    const tName = first.value.slice(1);
    return { operation: first.value, typeHint: tName, outlineKind: "Value" };
  }
  if (first.kind === "identifier" && second && second.kind === "punct" && second.value === "(") {
    const catalog = getMLibraryCatalog();
    const lib = catalog.byName.get(first.value);
    const ret = lib?.kind === "function" ? lib.returnType : "";
    const kind: MOutlineItem["kind"] =
      ret.includes("table") || first.value.startsWith("Table.") || first.value.startsWith("Excel.")
        ? "Table"
        : ret.includes("list") || first.value.startsWith("List.")
          ? "List"
          : ret.includes("record") || first.value.startsWith("Record.")
            ? "Record"
            : ret.includes("function")
              ? "Function"
              : "Step";
    return { operation: first.value, typeHint: ret, outlineKind: kind };
  }
  if (first.kind === "string") return { operation: "", typeHint: "text", outlineKind: "Value" };
  if (first.kind === "number") return { operation: "", typeHint: "number", outlineKind: "Value" };
  if (first.kind === "keyword" && (first.value === "true" || first.value === "false")) {
    return { operation: "", typeHint: "logical", outlineKind: "Value" };
  }
  return { operation: "", typeHint: "", outlineKind: "Step" };
}

function bindingToOutline(b: MBinding, tokens: readonly MToken[]): MOutlineItem {
  let kind: MOutlineItem["kind"] = "Step";
  if (b.kind === "param") {
    kind = "Parameter";
  } else if (b.kind === "shared") {
    kind = b.typeHint === "function" ? "Function" : "Query";
  } else if (b.typeHint === "function" || b.operation === "function" || b.operation === "each") {
    kind = "Function";
  } else if (b.typeHint.includes("table") || b.operation.startsWith("Table.") || b.operation.startsWith("Excel.") || b.operation === "#table") {
    kind = "Table";
  } else if (b.typeHint.includes("list") || b.operation === "list") {
    kind = "List";
  } else if (b.typeHint.includes("record") || b.operation === "record") {
    kind = "Record";
  } else if (b.typeHint && !b.operation) {
    kind = "Value";
  }

  return {
    name: b.name,
    rawName: b.rawName,
    kind,
    line: b.startLine,
    endLine: b.endLine,
    detail: b.detail,
    operation: b.operation,
    ...(b.isResultStep ? { isResultStep: true } : {}),
    children: b.children.map((c) => bindingToOutline(c, tokens)),
  };
}

/**
 * Checks whether tokens[idx] starts a function parameter list `(...) [as T] =>`.
 * Returns the closing paren index, arrow index, and parsed parameter bindings if so.
 */
function tryParseFunctionHeader(
  tokens: readonly MToken[],
  idx: number,
  source: string,
  scopeId: number,
): { closeParenIdx: number; arrowIdx: number; params: MBinding[]; returnType: string } | null {
  const open = tokens[idx];
  if (!open || open.kind !== "punct" || open.value !== "(") return null;

  let depth = 0;
  let closeIdx = -1;
  for (let i = idx; i < tokens.length; i++) {
    const t = tokens[i]!;
    if (t.kind === "punct" && t.value === "(") depth++;
    else if (t.kind === "punct" && t.value === ")") {
      depth--;
      if (depth === 0) {
        closeIdx = i;
        break;
      }
    }
  }
  if (closeIdx < 0) return null;

  // Look ahead for optional `as <type>` followed by `=>`
  let scan = closeIdx + 1;
  let returnType = "";
  if (tokens[scan]?.kind === "keyword" && tokens[scan]?.value === "as") {
    scan++;
    const rtStart = scan;
    let tDepth = 0;
    while (scan < tokens.length) {
      const t = tokens[scan]!;
      if (t.kind === "punct" && (t.value === "(" || t.value === "[" || t.value === "{")) tDepth++;
      else if (t.kind === "punct" && (t.value === ")" || t.value === "]" || t.value === "}")) {
        if (tDepth > 0) tDepth--;
        else break;
      } else if (tDepth === 0 && t.kind === "operator" && t.value === "=>") {
        break;
      }
      scan++;
    }
    if (scan > rtStart) {
      const firstRt = tokens[rtStart]!;
      const lastRt = tokens[scan - 1]!;
      returnType = source.slice(firstRt.start, lastRt.end).replace(/\s+/g, " ").trim();
    }
  }
  const arrow = tokens[scan];
  if (!arrow || arrow.kind !== "operator" || arrow.value !== "=>") return null;

  // Parse parameters between idx+1 and closeIdx-1
  const params: MBinding[] = [];
  let p = idx + 1;
  while (p < closeIdx) {
    let isOptional = false;
    if (tokens[p]?.kind === "identifier" && tokens[p]?.value === "optional") {
      isOptional = true;
      p++;
    }
    const nameTok = tokens[p];
    if (!nameTok || !isIdentToken(nameTok)) {
      // Skip to next top-level comma
      let nested = 0;
      while (p < closeIdx) {
        const t = tokens[p]!;
        if (t.kind === "punct" && (t.value === "(" || t.value === "[" || t.value === "{")) nested++;
        else if (t.kind === "punct" && (t.value === ")" || t.value === "]" || t.value === "}")) nested--;
        else if (nested === 0 && t.kind === "punct" && t.value === ",") {
          p++;
          break;
        }
        p++;
      }
      continue;
    }
    p++;
    let typeHint = "any";
    let paramEndTok = nameTok;
    if (p < closeIdx && tokens[p]?.kind === "keyword" && tokens[p]?.value === "as") {
      p++;
      const tStart = p;
      let nested = 0;
      while (p < closeIdx) {
        const t = tokens[p]!;
        if (t.kind === "punct" && (t.value === "(" || t.value === "[" || t.value === "{")) nested++;
        else if (t.kind === "punct" && (t.value === ")" || t.value === "]" || t.value === "}")) nested--;
        else if (nested === 0 && t.kind === "punct" && t.value === ",") {
          break;
        }
        p++;
      }
      if (p > tStart) {
        paramEndTok = tokens[p - 1]!;
        typeHint = source.slice(tokens[tStart]!.start, paramEndTok.end).replace(/\s+/g, " ").trim();
      }
    }
    const detail = `${isOptional ? "optional " : ""}as ${typeHint}`;
    params.push({
      name: nameTok.value,
      rawName: nameTok.text,
      kind: "param",
      token: nameTok,
      startOffset: nameTok.start,
      endOffset: paramEndTok.end,
      startLine: nameTok.startLine,
      endLine: paramEndTok.endLine,
      detail,
      typeHint,
      operation: "",
      preview: `${isOptional ? "optional " : ""}${nameTok.text} as ${typeHint}`,
      isOptional,
      scopeId,
      children: [],
    });
    if (p < closeIdx && tokens[p]?.kind === "punct" && tokens[p]?.value === ",") {
      p++;
    }
  }

  return { closeParenIdx: closeIdx, arrowIdx: scan, params, returnType };
}

export function parseMDocument(source: string): MDocumentAnalysis {
  const lex = lexM(source);
  const { tokens, allTokens, errors: lexErrors, lineStarts } = lex;
  const parseErrors: MParseError[] = [];
  const scopes: MScope[] = [];
  const allBindings: MBinding[] = [];
  const calls: MCallSite[] = [];
  const identifierRefs: MIdentifierRef[] = [];

  const rootScope: MScope = {
    id: 0,
    parentId: null,
    kind: "root",
    startOffset: 0,
    endOffset: source.length,
    bindings: [],
  };
  scopes.push(rootScope);

  // 1. Validate bracket/delimiter balance across the whole document
  const bracketStack: MToken[] = [];
  const matchOpen: Record<string, string> = { ")": "(", "]": "[", "}": "{" };
  const expectedClose: Record<string, string> = { "(": ")", "[": "]", "{": "}" };

  for (const tok of tokens) {
    if (tok.kind === "punct" && (tok.value === "(" || tok.value === "[" || tok.value === "{")) {
      bracketStack.push(tok);
    } else if (tok.kind === "punct" && (tok.value === ")" || tok.value === "]" || tok.value === "}")) {
      const top = bracketStack[bracketStack.length - 1];
      if (!top) {
        parseErrors.push({
          code: "PQ101",
          message: `Unmatched closing '${tok.value}'.`,
          start: tok.start,
          end: tok.end,
          startLine: tok.startLine,
          startColumn: tok.startColumn,
          endLine: tok.endLine,
          endColumn: tok.endColumn,
        });
      } else if (top.value !== matchOpen[tok.value]) {
        parseErrors.push({
          code: "PQ102",
          message: `Mismatched delimiter: expected '${expectedClose[top.value]}' to close '${top.value}' from line ${top.startLine}, found '${tok.value}'.`,
          start: tok.start,
          end: tok.end,
          startLine: tok.startLine,
          startColumn: tok.startColumn,
          endLine: tok.endLine,
          endColumn: tok.endColumn,
        });
        bracketStack.pop();
      } else {
        bracketStack.pop();
      }
    }
  }
  for (const unclosed of bracketStack) {
    parseErrors.push({
      code: "PQ103",
      message: `Unclosed '${unclosed.value}' (expected '${expectedClose[unclosed.value]}').`,
      start: unclosed.start,
      end: unclosed.end,
      startLine: unclosed.startLine,
      startColumn: unclosed.startColumn,
      endLine: unclosed.endLine,
      endColumn: unclosed.endColumn,
    });
  }

  // 2. Structural recursive-descent scan for let/in blocks, functions, sections, calls, and refs.
  const tokenCount = tokens.length;

  const findExpressionEnd = (startIdx: number, stopPredicate: (tok: MToken, idx: number) => boolean): number => {
    let i = startIdx;
    let pDepth = 0;
    let bDepth = 0;
    let cDepth = 0;
    let letDepth = 0;
    let ifDepth = 0;

    while (i < tokenCount) {
      const t = tokens[i]!;
      if (pDepth === 0 && bDepth === 0 && cDepth === 0 && letDepth === 0 && ifDepth === 0 && stopPredicate(t, i)) {
        return i;
      }
      if (t.kind === "punct") {
        if (t.value === "(") pDepth++;
        else if (t.value === ")" && pDepth > 0) pDepth--;
        else if (t.value === "[") bDepth++;
        else if (t.value === "]" && bDepth > 0) bDepth--;
        else if (t.value === "{") cDepth++;
        else if (t.value === "}" && cDepth > 0) cDepth--;
      } else if (t.kind === "keyword" && pDepth === 0 && bDepth === 0 && cDepth === 0) {
        if (t.value === "let") letDepth++;
        else if (t.value === "in" && letDepth > 0) letDepth--;
        else if (t.value === "if") ifDepth++;
        else if (t.value === "else" && ifDepth > 0) ifDepth--;
      }
      i++;
    }
    return tokenCount;
  };

  const scanExpressionRange = (
    startIdx: number,
    endIdx: number,
    parentScopeId: number,
    collectInto: MBinding[],
  ): void => {
    let i = startIdx;
    while (i < endIdx) {
      const tok = tokens[i]!;

      // Skip record field definitions `[Field = val, ...]` and field lookups `x[Field]`
      if (tok.kind === "punct" && tok.value === "[") {
        // Scan inside `[ ... ]` carefully: keys before `=` are field names, not variable refs;
        // values after `=` are expressions. In `x[Field]`, the identifier is a field lookup, not a var ref.
        let depth = 1;
        let j = i + 1;
        let hasEqualsAtTop = false;
        while (j < endIdx && depth > 0) {
          const tj = tokens[j]!;
          if (tj.kind === "punct" && tj.value === "[") depth++;
          else if (tj.kind === "punct" && tj.value === "]") depth--;
          else if (depth === 1 && tj.kind === "operator" && tj.value === "=") {
            hasEqualsAtTop = true;
          }
          j++;
        }
        const closeBracket = j - 1;
        if (hasEqualsAtTop) {
          // Record literal: parse each `fieldName = expr` value range
          let k = i + 1;
          while (k < closeBracket) {
            // Find `=` at top depth
            let eqIdx = -1;
            let nd = 0;
            for (let s = k; s < closeBracket; s++) {
              const ts = tokens[s]!;
              if (ts.kind === "punct" && (ts.value === "(" || ts.value === "[" || ts.value === "{")) nd++;
              else if (ts.kind === "punct" && (ts.value === ")" || ts.value === "]" || ts.value === "}")) nd--;
              else if (nd === 0 && ts.kind === "operator" && ts.value === "=") {
                eqIdx = s;
                break;
              } else if (nd === 0 && ts.kind === "punct" && ts.value === ",") {
                break;
              }
            }
            if (eqIdx < 0) {
              // Advance past comma
              while (k < closeBracket && !(tokens[k]!.kind === "punct" && tokens[k]!.value === ",")) k++;
              k++;
              continue;
            }
            // Find end of field value expression
            let valEnd = eqIdx + 1;
            let vd = 0;
            let ld = 0;
            while (valEnd < closeBracket) {
              const tv = tokens[valEnd]!;
              if (tv.kind === "punct" && (tv.value === "(" || tv.value === "[" || tv.value === "{")) vd++;
              else if (tv.kind === "punct" && (tv.value === ")" || tv.value === "]" || tv.value === "}")) vd--;
              else if (vd === 0 && tv.kind === "keyword" && tv.value === "let") ld++;
              else if (vd === 0 && tv.kind === "keyword" && tv.value === "in" && ld > 0) ld--;
              else if (vd === 0 && ld === 0 && tv.kind === "punct" && tv.value === ",") break;
              valEnd++;
            }
            scanExpressionRange(eqIdx + 1, valEnd, parentScopeId, collectInto);
            k = valEnd + 1;
          }
        }
        // If no `=` at top depth, it's field access `[Col]` or projection `[[A],[B]]`: no var refs inside.
        i = closeBracket + 1;
        continue;
      }

      // `let ... in ...` block
      if (tok.kind === "keyword" && tok.value === "let") {
        const letScopeId = scopes.length;
        const letScope: MScope = {
          id: letScopeId,
          parentId: parentScopeId,
          kind: "let",
          startOffset: tok.start,
          endOffset: tokens[endIdx - 1]?.end ?? source.length,
          bindings: [],
        };
        scopes.push(letScope);

        let cur = i + 1;
        let foundIn = false;
        const seenNames = new Map<string, MToken>();
        let lastComma: MToken | null = null;

        while (cur < endIdx) {
          const ct = tokens[cur]!;
          if (ct.kind === "keyword" && ct.value === "in") {
            if (lastComma) {
              parseErrors.push({
                code: "PQ104",
                message: "Trailing comma before 'in' is not allowed in Power Query M.",
                start: lastComma.start,
                end: lastComma.end,
                startLine: lastComma.startLine,
                startColumn: lastComma.startColumn,
                endLine: lastComma.endLine,
                endColumn: lastComma.endColumn,
              });
            }
            foundIn = true;
            cur++;
            break;
          }

          if (!isIdentToken(ct)) {
            parseErrors.push({
              code: "PQ105",
              message: `Expected step name in 'let' block, found '${ct.text}'.`,
              start: ct.start,
              end: ct.end,
              startLine: ct.startLine,
              startColumn: ct.startColumn,
              endLine: ct.endLine,
              endColumn: ct.endColumn,
            });
            cur++;
            continue;
          }

          const nameTok = ct;
          const prevDecl = seenNames.get(nameTok.value);
          if (prevDecl) {
            parseErrors.push({
              code: "PQ106",
              message: `Duplicate step name '${nameTok.value}' in the same 'let' block (previously defined on line ${prevDecl.startLine}).`,
              start: nameTok.start,
              end: nameTok.end,
              startLine: nameTok.startLine,
              startColumn: nameTok.startColumn,
              endLine: nameTok.endLine,
              endColumn: nameTok.endColumn,
            });
          } else {
            seenNames.set(nameTok.value, nameTok);
          }

          const eqTok = tokens[cur + 1];
          if (!eqTok || eqTok.kind !== "operator" || eqTok.value !== "=") {
            parseErrors.push({
              code: "PQ107",
              message: `Expected '=' after step name '${nameTok.text}'.`,
              start: nameTok.start,
              end: nameTok.end,
              startLine: nameTok.startLine,
              startColumn: nameTok.startColumn,
              endLine: nameTok.endLine,
              endColumn: nameTok.endColumn,
            });
            cur++;
            continue;
          }

          const exprStartIdx = cur + 2;
          const exprEndIdx = findExpressionEnd(exprStartIdx, (t, idx) => {
            if (idx >= endIdx) return true;
            if (t.kind === "punct" && t.value === ",") return true;
            if (t.kind === "keyword" && t.value === "in") return true;
            // Detect missing comma before a new `StepName =` on a later line
            if (
              idx > exprStartIdx &&
              isIdentToken(t) &&
              t.startLine > tokens[idx - 1]!.endLine &&
              tokens[idx + 1]?.kind === "operator" &&
              tokens[idx + 1]?.value === "="
            ) {
              return true;
            }
            return false;
          });
          const clampedEndIdx = Math.min(exprEndIdx, endIdx);
          const lastExprTok = clampedEndIdx > exprStartIdx ? tokens[clampedEndIdx - 1]! : eqTok;
          const exprStartOffset = tokens[exprStartIdx]?.start ?? eqTok.end;
          const exprEndOffset = lastExprTok.end;
          const { operation, typeHint } = detectOperationAndKind(tokens, exprStartIdx, clampedEndIdx - 1);
          const detail = operation || typeHint || "";
          const stepChildren: MBinding[] = [];

          const binding: MBinding = {
            name: nameTok.value,
            rawName: nameTok.text,
            kind: "step",
            token: nameTok,
            startOffset: nameTok.start,
            endOffset: exprEndOffset,
            startLine: nameTok.startLine,
            endLine: lastExprTok.endLine,
            detail,
            typeHint,
            operation,
            preview: summarizeExpression(source, exprStartOffset, exprEndOffset),
            scopeId: letScopeId,
            children: stepChildren,
          };
          letScope.bindings.push(binding);
          allBindings.push(binding);
          collectInto.push(binding);

          scanExpressionRange(exprStartIdx, clampedEndIdx, letScopeId, stepChildren);

          const stopTok = tokens[clampedEndIdx];
          if (stopTok && stopTok.kind === "punct" && stopTok.value === ",") {
            lastComma = stopTok;
            cur = clampedEndIdx + 1;
          } else if (stopTok && stopTok.kind === "keyword" && stopTok.value === "in") {
            lastComma = null;
            cur = clampedEndIdx;
          } else if (
            stopTok &&
            clampedEndIdx < endIdx &&
            isIdentToken(stopTok) &&
            tokens[clampedEndIdx + 1]?.kind === "operator" &&
            tokens[clampedEndIdx + 1]?.value === "="
          ) {
            parseErrors.push({
              code: "PQ108",
              message: `Missing ',' after step '${nameTok.value}' before '${stopTok.text}'.`,
              start: lastExprTok.end > lastExprTok.start ? lastExprTok.end - 1 : lastExprTok.start,
              end: lastExprTok.end,
              startLine: lastExprTok.endLine,
              startColumn: Math.max(1, lastExprTok.endColumn - 1),
              endLine: lastExprTok.endLine,
              endColumn: lastExprTok.endColumn,
            });
            lastComma = null;
            cur = clampedEndIdx;
          } else {
            lastComma = null;
            cur = clampedEndIdx;
          }
        }

        if (!foundIn) {
          parseErrors.push({
            code: "PQ109",
            message: "Missing 'in' clause for 'let' expression.",
            start: tok.start,
            end: tok.end,
            startLine: tok.startLine,
            startColumn: tok.startColumn,
            endLine: tok.endLine,
            endColumn: tok.endColumn,
          });
        } else {
          // Mark the step referenced as the sole `in` result expression
          if (cur < endIdx && isIdentToken(tokens[cur]) && cur + 1 === endIdx) {
            const outName = tokens[cur]!.value;
            for (const b of letScope.bindings) {
              if (b.name === outName) {
                (b as { isResultStep?: boolean }).isResultStep = true;
              }
            }
          }
          // Scan the `in` body expression in the let scope
          scanExpressionRange(cur, endIdx, letScopeId, collectInto);
        }

        // Update scope end offset
        (letScope as { endOffset: number }).endOffset = tokens[endIdx - 1]?.end ?? source.length;
        return;
      }

      // Function literal `(...) [as T] => body`
      if (tok.kind === "punct" && tok.value === "(") {
        const fnScopeId = scopes.length;
        const header = tryParseFunctionHeader(tokens, i, source, fnScopeId);
        if (header) {
          const fnScope: MScope = {
            id: fnScopeId,
            parentId: parentScopeId,
            kind: "function",
            startOffset: tok.start,
            endOffset: tokens[endIdx - 1]?.end ?? source.length,
            bindings: [...header.params],
          };
          scopes.push(fnScope);
          for (const p of header.params) {
            allBindings.push(p);
            collectInto.push(p);
          }
          scanExpressionRange(header.arrowIdx + 1, endIdx, fnScopeId, collectInto);
          return;
        }
      }

      // `if ... then ... else ...` basic syntax check
      if (tok.kind === "keyword" && tok.value === "if") {
        let depth = 0;
        let nestedIf = 0;
        let hasThen = false;
        let hasElse = false;
        for (let k = i + 1; k < endIdx; k++) {
          const tk = tokens[k]!;
          if (tk.kind === "punct" && (tk.value === "(" || tk.value === "[" || tk.value === "{")) depth++;
          else if (tk.kind === "punct" && (tk.value === ")" || tk.value === "]" || tk.value === "}")) {
            if (depth > 0) depth--;
          } else if (depth === 0 && tk.kind === "keyword") {
            if (tk.value === "if") nestedIf++;
            else if (tk.value === "then" && nestedIf === 0) hasThen = true;
            else if (tk.value === "else") {
              if (nestedIf === 0) {
                hasElse = true;
                break;
              }
              nestedIf--;
            }
          }
        }
        if (!hasThen) {
          parseErrors.push({
            code: "PQ110",
            message: "Missing 'then' in 'if' expression.",
            start: tok.start,
            end: tok.end,
            startLine: tok.startLine,
            startColumn: tok.startColumn,
            endLine: tok.endLine,
            endColumn: tok.endColumn,
          });
        } else if (!hasElse) {
          parseErrors.push({
            code: "PQ111",
            message: "Missing mandatory 'else' branch in 'if' expression.",
            start: tok.start,
            end: tok.end,
            startLine: tok.startLine,
            startColumn: tok.startColumn,
            endLine: tok.endLine,
            endColumn: tok.endColumn,
          });
        }
        i++;
        continue;
      }

      // Skip type annotations after `as` / `is` / `type` so primitive types aren't counted as value refs
      if (tok.kind === "keyword" && (tok.value === "as" || tok.value === "is")) {
        let next = i + 1;
        if (tokens[next]?.kind === "identifier" && tokens[next]?.value === "nullable") next++;
        if (tokens[next]?.kind === "identifier" && M_PRIMITIVE_TYPE_SET.has(tokens[next]!.value)) {
          i = next + 1;
          continue;
        }
        i++;
        continue;
      }

      // Identifier reference and possible function call `Callee(arg1, arg2, ...)`
      if (isIdentToken(tok)) {
        const nextTok = i + 1 < endIdx ? tokens[i + 1] : undefined;
        const isCall = nextTok !== undefined && nextTok.kind === "punct" && nextTok.value === "(";
        // Don't record contextual `optional`/`nullable`/`catch` or standalone primitive type after `type`
        const prevTok = i > startIdx ? tokens[i - 1] : undefined;
        const isContextual =
          tok.kind === "identifier" &&
          (tok.value === "optional" || tok.value === "nullable" || tok.value === "catch" ||
            (prevTok?.kind === "keyword" && prevTok.value === "type" && M_PRIMITIVE_TYPE_SET.has(tok.value)));
        if (!isContextual) {
          identifierRefs.push({ token: tok, scopeId: parentScopeId, isCallTarget: isCall });
        }

        if (isCall && nextTok) {
          // Find matching close paren and record call arguments
          let depth = 0;
          let closeIdx = -1;
          const commaIndices: number[] = [];
          for (let k = i + 1; k < endIdx; k++) {
            const tk = tokens[k]!;
            if (tk.kind === "punct" && (tk.value === "(" || tk.value === "[" || tk.value === "{")) {
              depth++;
            } else if (tk.kind === "punct" && (tk.value === ")" || tk.value === "]" || tk.value === "}")) {
              depth--;
              if (depth === 0 && tk.value === ")") {
                closeIdx = k;
                break;
              }
            } else if (depth === 1 && tk.kind === "punct" && tk.value === ",") {
              commaIndices.push(k);
            }
          }

          const argRanges: { start: number; end: number; firstToken: MToken | null }[] = [];
          const argEndBoundary = closeIdx >= 0 ? closeIdx : endIdx;
          if (argEndBoundary > i + 2) {
            let segStart = i + 2;
            for (const cIdx of commaIndices) {
              const firstT = segStart < cIdx ? tokens[segStart]! : null;
              const startOff = firstT ? firstT.start : nextTok.end;
              const endOff = tokens[cIdx]!.start;
              argRanges.push({ start: startOff, end: endOff, firstToken: firstT });
              segStart = cIdx + 1;
            }
            const lastFirst = segStart < argEndBoundary ? tokens[segStart]! : null;
            const lastStart = lastFirst ? lastFirst.start : (commaIndices.length > 0 ? tokens[commaIndices[commaIndices.length - 1]!]!.end : nextTok.end);
            const lastEnd = closeIdx >= 0 ? tokens[closeIdx]!.start : (tokens[argEndBoundary - 1]?.end ?? source.length);
            argRanges.push({ start: lastStart, end: lastEnd, firstToken: lastFirst });
          }

          calls.push({
            callee: tok.value,
            calleeToken: tok,
            openParen: nextTok,
            closeParen: closeIdx >= 0 ? tokens[closeIdx]! : null,
            argCount: argRanges.length,
            argRanges,
            commaOffsets: commaIndices.map((idx) => tokens[idx]!.start),
            scopeId: parentScopeId,
          });
        }
        i++;
        continue;
      }

      i++;
    }
  };

  // Handle section documents (`section Section1; shared Q1 = ...;`) vs expression documents.
  const topBindings: MBinding[] = [];
  if (tokens[0]?.kind === "keyword" && tokens[0]?.value === "section") {
    const secScopeId = scopes.length;
    const secScope: MScope = {
      id: secScopeId,
      parentId: 0,
      kind: "section",
      startOffset: 0,
      endOffset: source.length,
      bindings: [],
    };
    scopes.push(secScope);
    let cur = 1;
    while (cur < tokenCount && !(tokens[cur]!.kind === "punct" && tokens[cur]!.value === ";")) {
      cur++;
    }
    cur++;
    while (cur < tokenCount) {
      if (tokens[cur]?.kind === "keyword" && tokens[cur]?.value === "shared") cur++;
      const nameTok = tokens[cur];
      if (!nameTok || !isIdentToken(nameTok)) {
        cur++;
        continue;
      }
      if (tokens[cur + 1]?.kind === "operator" && tokens[cur + 1]?.value === "=") {
        const exprStart = cur + 2;
        const exprEnd = findExpressionEnd(exprStart, (t) => t.kind === "punct" && t.value === ";");
        const lastTok = exprEnd > exprStart ? tokens[exprEnd - 1]! : tokens[cur + 1]!;
        const { operation, typeHint } = detectOperationAndKind(tokens, exprStart, exprEnd - 1);
        const children: MBinding[] = [];
        const binding: MBinding = {
          name: nameTok.value,
          rawName: nameTok.text,
          kind: "shared",
          token: nameTok,
          startOffset: nameTok.start,
          endOffset: lastTok.end,
          startLine: nameTok.startLine,
          endLine: lastTok.endLine,
          detail: operation || typeHint || "shared",
          typeHint,
          operation,
          preview: summarizeExpression(source, tokens[exprStart]?.start ?? nameTok.end, lastTok.end),
          scopeId: secScopeId,
          children,
        };
        secScope.bindings.push(binding);
        allBindings.push(binding);
        topBindings.push(binding);
        scanExpressionRange(exprStart, exprEnd, secScopeId, children);
        cur = exprEnd + 1;
      } else {
        cur++;
      }
    }
  } else {
    scanExpressionRange(0, tokenCount, 0, topBindings);
  }

  // Classify query kind (parameter / function / query / value)
  let queryKind: MQueryKind = "query";
  if (/\bmeta\s*\[\s*[^\]]*\bIsParameterQuery\s*=\s*true\b/i.test(source)) {
    queryKind = "parameter";
  } else if (tokens[0]?.kind === "punct" && tokens[0]?.value === "(" && tryParseFunctionHeader(tokens, 0, source, 0)) {
    queryKind = "function";
  } else if (tokens[0]?.kind === "keyword" && tokens[0]?.value === "each") {
    queryKind = "function";
  } else if (
    tokens.length > 0 &&
    (tokens[0]!.kind === "number" ||
      tokens[0]!.kind === "string" ||
      (tokens[0]!.kind === "keyword" && (tokens[0]!.value === "true" || tokens[0]!.value === "false" || tokens[0]!.value === "null")))
  ) {
    queryKind = "value";
  }

  // Compute external references (identifiers not in any visible scope and not in M stdlib / keywords)
  const catalog = getMLibraryCatalog();
  const externalRefs = new Set<string>();
  for (const ref of identifierRefs) {
    const name = ref.token.value;
    if (M_KEYWORD_SET.has(name) || catalog.byName.has(name)) continue;
    if (resolveBindingInScope(scopes, ref.scopeId, name)) continue;
    externalRefs.add(name);
  }

  const outline = topBindings.map((b) => bindingToOutline(b, tokens));

  return {
    source,
    tokens,
    allTokens,
    lineStarts,
    lexErrors,
    parseErrors,
    queryKind,
    scopes,
    topBindings,
    allBindings,
    outline,
    calls,
    identifierRefs,
    externalRefs,
  };
}

export function resolveBindingInScope(
  scopes: readonly MScope[],
  scopeId: number,
  name: string,
): MBinding | null {
  let curId: number | null = scopeId;
  while (curId !== null) {
    const scope: MScope | undefined = scopes[curId];
    if (!scope) break;
    for (const b of scope.bindings) {
      if (b.name === name) return b;
    }
    curId = scope.parentId;
  }
  return null;
}

export function findInnermostScopeAtOffset(
  scopes: readonly MScope[],
  offset: number,
): MScope {
  let best = scopes[0]!;
  for (const s of scopes) {
    if (offset >= s.startOffset && offset <= s.endOffset) {
      if ((s.endOffset - s.startOffset) <= (best.endOffset - best.startOffset)) {
        best = s;
      }
    }
  }
  return best;
}

export function collectVisibleBindings(
  scopes: readonly MScope[],
  scopeId: number,
): MBinding[] {
  const seen = new Set<string>();
  const out: MBinding[] = [];
  let curId: number | null = scopeId;
  while (curId !== null) {
    const scope: MScope | undefined = scopes[curId];
    if (!scope) break;
    for (const b of scope.bindings) {
      if (!seen.has(b.name)) {
        seen.add(b.name);
        out.push(b);
      }
    }
    curId = scope.parentId;
  }
  return out;
}

/** Finds the innermost function call enclosing the given 0-based offset, plus its 0-based active parameter index. */
export function findActiveCallAtOffset(
  analysis: MDocumentAnalysis,
  offset: number,
): { call: MCallSite; activeParam: number } | null {
  let best: MCallSite | null = null;
  let bestSpan = Number.POSITIVE_INFINITY;

  for (const call of analysis.calls) {
    const openEnd = call.openParen.end;
    const closeStart = call.closeParen ? call.closeParen.start : analysis.source.length + 1;
    if (offset >= openEnd && offset <= closeStart) {
      const span = closeStart - openEnd;
      if (span <= bestSpan) {
        best = call;
        bestSpan = span;
      }
    }
  }
  if (!best) return null;

  let activeParam = 0;
  for (const commaOff of best.commaOffsets) {
    if (offset > commaOff) activeParam++;
  }
  return { call: best, activeParam };
}
