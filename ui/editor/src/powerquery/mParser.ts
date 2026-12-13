import { M_KEYWORD_SET, M_PRIMITIVE_TYPE_SET, getMLibraryCatalog } from "./mCatalog";
import { lexM, type MLexError, type MToken } from "./mLexer";

export type MQueryKind = "query" | "function" | "parameter" | "value";

export type MBindingKind = "step" | "param" | "shared" | "field";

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
  readonly kind: "root" | "let" | "function" | "section" | "each" | "record" | "catch";
  readonly startOffset: number;
  readonly endOffset: number;
  readonly bindings: MBinding[];
  readonly bindingsByName: Map<string, MBinding>;
  readonly bindingsByLowerName: Map<string, MBinding>;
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
  /** When set, this unqualified ref sits inside that binding's own RHS (M requires `@` for self-recursion). */
  readonly excludeBindingStart?: number;
  readonly isRecursiveSelf?: boolean;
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
  /** Non-record field selector / projection bracket spans `[Field]` / `[[A],[B]]`. */
  readonly fieldSelectorSpans: readonly { readonly start: number; readonly end: number }[];
  /** Unquoted names of external identifiers that are not M stdlib symbols or local bindings. */
  readonly externalRefs: ReadonlySet<string>;
}

const MAX_PARSE_CACHE = 64;
const parseCache = new Map<string, MDocumentAnalysis>();

const CONTINUATION_KEYWORDS = new Set([
  "and", "or", "not", "each", "then", "else", "if", "in", "let",
  "try", "otherwise", "meta", "as", "is", "error", "type",
]);

function isIdentToken(tok: MToken | undefined): boolean {
  return tok !== undefined && (tok.kind === "identifier" || tok.kind === "quotedIdentifier");
}

function addBindingToScope(scope: MScope, binding: MBinding): void {
  scope.bindings.push(binding);
  if (!scope.bindingsByName.has(binding.name)) {
    scope.bindingsByName.set(binding.name, binding);
  }
  const lower = binding.name.toLowerCase();
  if (!scope.bindingsByLowerName.has(lower)) {
    scope.bindingsByLowerName.set(lower, binding);
  }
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
          // Optional return type `(...) as nullable table =>`
          let scan = i + 1;
          if (scan <= endIdx && tokens[scan]?.kind === "keyword" && tokens[scan]?.value === "as") {
            let td = 0;
            scan++;
            while (scan <= endIdx) {
              const tj = tokens[scan]!;
              if (tj.kind === "punct" && (tj.value === "(" || tj.value === "[" || tj.value === "{")) td++;
              else if (tj.kind === "punct" && (tj.value === ")" || tj.value === "]" || tj.value === "}")) {
                if (td > 0) td--;
                else break;
              } else if (td === 0 && tj.kind === "operator" && tj.value === "=>") {
                return { operation: "function", typeHint: "function", outlineKind: "Function" };
              }
              scan++;
            }
          } else if (scan <= endIdx && tokens[scan]?.kind === "operator" && tokens[scan]?.value === "=>") {
            return { operation: "function", typeHint: "function", outlineKind: "Function" };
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
  endIdx: number,
  source: string,
  scopeId: number,
): { closeParenIdx: number; arrowIdx: number; params: MBinding[]; returnType: string } | null {
  const open = tokens[idx];
  if (!open || open.kind !== "punct" || open.value !== "(") return null;

  let depth = 0;
  let closeIdx = -1;
  for (let i = idx; i < endIdx; i++) {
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

  let scan = closeIdx + 1;
  let returnType = "";
  if (scan < endIdx && tokens[scan]?.kind === "keyword" && tokens[scan]?.value === "as") {
    scan++;
    const rtStart = scan;
    let tDepth = 0;
    while (scan < endIdx) {
      const t = tokens[scan]!;
      if (t.kind === "punct" && (t.value === "(" || t.value === "[" || t.value === "{")) tDepth++;
      else if (t.kind === "punct" && (t.value === ")" || t.value === "]" || t.value === "}")) {
        if (tDepth > 0) tDepth--;
        else break;
      } else if (tDepth === 0 && t.kind === "operator" && t.value === "=>") {
        break;
      } else if (tDepth === 0 && t.kind === "punct" && (t.value === "," || t.value === ";")) {
        return null;
      }
      scan++;
    }
    if (scan > rtStart) {
      const firstRt = tokens[rtStart]!;
      const lastRt = tokens[scan - 1]!;
      returnType = source.slice(firstRt.start, lastRt.end).replace(/\s+/g, " ").trim();
    }
  }
  const arrow = scan < endIdx ? tokens[scan] : undefined;
  if (!arrow || arrow.kind !== "operator" || arrow.value !== "=>") return null;

  const params: MBinding[] = [];
  let p = idx + 1;
  while (p < closeIdx) {
    let isOptional = false;
    if (
      tokens[p]?.kind === "identifier" &&
      tokens[p]?.value === "optional" &&
      p + 1 < closeIdx &&
      isIdentToken(tokens[p + 1])
    ) {
      isOptional = true;
      p++;
    }
    const nameTok = tokens[p];
    if (!nameTok || !isIdentToken(nameTok)) {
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

/**
 * Skips an M type expression starting after `type`, `as`, or `is`:
 *   nullable? (primitiveType | table [...] | [...] | {T} | function (...) as T | TypeName)
 * Returns the index immediately after the consumed type expression.
 */
function skipTypeExpression(tokens: readonly MToken[], startIdx: number, endIdx: number): number {
  let i = startIdx;
  if (i >= endIdx) return i;

  // Optional `nullable`
  if (tokens[i]?.kind === "identifier" && tokens[i]?.value === "nullable") {
    i++;
    if (i >= endIdx) return i;
  }

  const tok = tokens[i]!;

  // `type { T }` (list type)
  if (tok.kind === "punct" && tok.value === "{") {
    let depth = 0;
    while (i < endIdx) {
      const t = tokens[i]!;
      if (t.kind === "punct" && t.value === "{") depth++;
      else if (t.kind === "punct" && t.value === "}") {
        depth--;
        if (depth === 0) return i + 1;
      }
      i++;
    }
    return i;
  }

  // `type [a = number, b = text]` (record type)
  if (tok.kind === "punct" && tok.value === "[") {
    let depth = 0;
    while (i < endIdx) {
      const t = tokens[i]!;
      if (t.kind === "punct" && t.value === "[") depth++;
      else if (t.kind === "punct" && t.value === "]") {
        depth--;
        if (depth === 0) return i + 1;
      }
      i++;
    }
    return i;
  }

  // `type table [a = number, ...]` or `type table`
  if (tok.kind === "identifier" && tok.value === "table") {
    i++;
    if (i < endIdx && tokens[i]?.kind === "punct" && tokens[i]?.value === "[") {
      return skipTypeExpression(tokens, i, endIdx);
    }
    return i;
  }

  // `type function (x as number, optional y as text) as logical`
  if (tok.kind === "identifier" && tok.value === "function") {
    i++;
    if (i < endIdx && tokens[i]?.kind === "punct" && tokens[i]?.value === "(") {
      let depth = 0;
      while (i < endIdx) {
        const t = tokens[i]!;
        if (t.kind === "punct" && t.value === "(") depth++;
        else if (t.kind === "punct" && t.value === ")") {
          depth--;
          if (depth === 0) {
            i++;
            break;
          }
        }
        i++;
      }
    }
    if (i < endIdx && tokens[i]?.kind === "keyword" && tokens[i]?.value === "as") {
      return skipTypeExpression(tokens, i + 1, endIdx);
    }
    return i;
  }

  // Primitive type (`number`, `text`, `any`, `logical`, etc.) or `null`
  if (
    (tok.kind === "identifier" || tok.kind === "keyword") &&
    M_PRIMITIVE_TYPE_SET.has(tok.value)
  ) {
    return i + 1;
  }

  return startIdx;
}

function hasParameterMetadataTokens(tokens: readonly MToken[]): boolean {
  for (let i = 0; i < tokens.length - 4; i++) {
    if (tokens[i]!.kind === "keyword" && tokens[i]!.value === "meta" && tokens[i + 1]!.kind === "punct" && tokens[i + 1]!.value === "[") {
      let depth = 1;
      let j = i + 2;
      while (j < tokens.length && depth > 0) {
        const t = tokens[j]!;
        if (t.kind === "punct" && t.value === "[") depth++;
        else if (t.kind === "punct" && t.value === "]") depth--;
        else if (
          depth === 1 &&
          isIdentToken(t) &&
          t.value.toLowerCase() === "isparameterquery" &&
          tokens[j + 1]?.kind === "operator" &&
          tokens[j + 1]?.value === "=" &&
          tokens[j + 2]?.kind === "keyword" &&
          tokens[j + 2]?.value === "true"
        ) {
          return true;
        }
        j++;
      }
    }
  }
  return false;
}

export function parseMDocument(source: string): MDocumentAnalysis {
  const cached = parseCache.get(source);
  if (cached) {
    return cached;
  }

  const lex = lexM(source);
  const { tokens, allTokens, errors: lexErrors, lineStarts } = lex;
  const parseErrors: MParseError[] = [];
  const scopes: MScope[] = [];
  const allBindings: MBinding[] = [];
  const calls: MCallSite[] = [];
  const identifierRefs: MIdentifierRef[] = [];
  const fieldSelectorSpans: { start: number; end: number }[] = [];

  const createScope = (
    parentId: number | null,
    kind: MScope["kind"],
    startOffset: number,
    endOffset: number,
  ): MScope => {
    const scope: MScope = {
      id: scopes.length,
      parentId,
      kind,
      startOffset,
      endOffset,
      bindings: [],
      bindingsByName: new Map(),
      bindingsByLowerName: new Map(),
    };
    scopes.push(scope);
    return scope;
  };

  createScope(null, "root", 0, source.length);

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

  const findExpressionEnd = (
    startIdx: number,
    maxIdx: number,
    stopPredicate: (tok: MToken, idx: number) => boolean,
  ): number => {
    let i = startIdx;
    let pDepth = 0;
    let bDepth = 0;
    let cDepth = 0;
    let letDepth = 0;
    let ifDepth = 0;

    while (i < maxIdx) {
      const t = tokens[i]!;
      if (pDepth === 0 && bDepth === 0 && cDepth === 0 && letDepth === 0 && ifDepth === 0 && stopPredicate(t, i)) {
        return i;
      }
      if (t.kind === "punct") {
        if (t.value === "(") pDepth++;
        else if (t.value === ")") {
          if (pDepth > 0) pDepth--;
          else return i;
        } else if (t.value === "[") bDepth++;
        else if (t.value === "]") {
          if (bDepth > 0) bDepth--;
          else return i;
        } else if (t.value === "{") cDepth++;
        else if (t.value === "}") {
          if (cDepth > 0) cDepth--;
          else return i;
        }
      } else if (t.kind === "keyword" && pDepth === 0 && bDepth === 0 && cDepth === 0) {
        if (t.value === "let") letDepth++;
        else if (t.value === "in" && letDepth > 0) letDepth--;
        else if (t.value === "if") ifDepth++;
        else if (t.value === "else" && ifDepth > 0) ifDepth--;
      }
      i++;
    }
    return maxIdx;
  };

  const canStartMissingCommaStep = (exprStartIdx: number, idx: number): boolean => {
    if (idx <= exprStartIdx) return false;
    const t = tokens[idx]!;
    const prev = tokens[idx - 1]!;
    const next = tokens[idx + 1];
    if (!isIdentToken(t) || t.startLine <= prev.endLine) return false;
    if (!next || next.kind !== "operator" || next.value !== "=") return false;
    // Never treat multiline equality after operators, arrows, open brackets, or continuation keywords as a new step!
    if (prev.kind === "operator" && prev.value !== "?" && prev.value !== "!") return false;
    if (prev.kind === "keyword" && CONTINUATION_KEYWORDS.has(prev.value)) return false;
    if (prev.kind === "punct" && (prev.value === "(" || prev.value === "[" || prev.value === "{" || prev.value === ",")) {
      return false;
    }
    return true;
  };

  const findScopedBodyEnd = (bodyStart: number, endIdx: number): number =>
    findExpressionEnd(bodyStart, endIdx, (t, idx) => {
      if (t.kind === "punct" && (t.value === "," || t.value === ";" || t.value === ")" || t.value === "]" || t.value === "}")) {
        return true;
      }
      if (t.kind === "keyword" && (t.value === "in" || t.value === "then" || t.value === "else" || t.value === "otherwise")) {
        return true;
      }
      if (t.kind === "identifier" && t.value === "catch") {
        return true;
      }
      if (canStartMissingCommaStep(bodyStart, idx)) {
        return true;
      }
      return false;
    });

  const scanExpressionRange = (
    startIdx: number,
    endIdx: number,
    parentScopeId: number,
    collectInto: MBinding[],
    excludeSelfBindingStart?: number,
    collectFnParams = true,
  ): void => {
    let i = startIdx;
    while (i < endIdx) {
      const tok = tokens[i]!;

      // Record literals `[Field = val, ...]` vs field lookups `x[Field]` / projections `[[A],[B]]`
      if (tok.kind === "punct" && tok.value === "[") {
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
        const closeBracket = depth === 0 ? j - 1 : endIdx;
        if (hasEqualsAtTop) {
          // Record literal: sibling fields are in scope for other fields in the same record
          const recEndOffset = closeBracket < endIdx ? tokens[closeBracket]!.end : (tokens[endIdx - 1]?.end ?? source.length);
          const recScope = createScope(parentScopeId, "record", tok.start, recEndOffset);
          const fieldSpecs: { binding: MBinding; valStart: number; valEnd: number }[] = [];

          let k = i + 1;
          while (k < closeBracket) {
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
              while (k < closeBracket && !(tokens[k]!.kind === "punct" && tokens[k]!.value === ",")) k++;
              k++;
              continue;
            }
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
            const fieldTok = tokens[k]!;
            const fieldName = fieldTok.value;
            const fieldBinding: MBinding = {
              name: fieldName,
              rawName: fieldTok.text,
              kind: "field",
              token: fieldTok,
              startOffset: fieldTok.start,
              endOffset: tokens[Math.max(k, valEnd - 1)]!.end,
              startLine: fieldTok.startLine,
              endLine: tokens[Math.max(k, valEnd - 1)]!.endLine,
              detail: "field",
              typeHint: "",
              operation: "",
              preview: "",
              scopeId: recScope.id,
              children: [],
            };
            addBindingToScope(recScope, fieldBinding);
            fieldSpecs.push({ binding: fieldBinding, valStart: eqIdx + 1, valEnd });
            k = valEnd + 1;
          }

          for (const spec of fieldSpecs) {
            scanExpressionRange(
              spec.valStart,
              spec.valEnd,
              recScope.id,
              [],
              spec.binding.token.start,
              false,
            );
          }
        } else {
          // Field access `[Col]` or projection `[[A],[B]]`
          const endOff = closeBracket < endIdx ? tokens[closeBracket]!.end : (tokens[endIdx - 1]?.end ?? source.length);
          fieldSelectorSpans.push({ start: tok.start, end: endOff });
        }
        i = closeBracket + 1;
        continue;
      }

      // `let ... in ...` block
      if (tok.kind === "keyword" && tok.value === "let") {
        const letScope = createScope(parentScopeId, "let", tok.start, tokens[endIdx - 1]?.end ?? source.length);

        let cur = i + 1;
        let foundIn = false;
        const seenNames = new Map<string, MToken>();
        let lastComma: MToken | null = null;
        const stepBodies: { binding: MBinding; startIdx: number; endIdx: number }[] = [];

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
          const exprEndIdx = findExpressionEnd(exprStartIdx, endIdx, (t, idx) => {
            if (t.kind === "punct" && t.value === ",") return true;
            if (t.kind === "keyword" && t.value === "in") return true;
            if (canStartMissingCommaStep(exprStartIdx, idx)) return true;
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
            scopeId: letScope.id,
            children: stepChildren,
          };
          addBindingToScope(letScope, binding);
          allBindings.push(binding);
          collectInto.push(binding);
          stepBodies.push({ binding, startIdx: exprStartIdx, endIdx: clampedEndIdx });

          const stopTok = clampedEndIdx < endIdx ? tokens[clampedEndIdx] : undefined;
          if (stopTok && stopTok.kind === "punct" && stopTok.value === ",") {
            lastComma = stopTok;
            cur = clampedEndIdx + 1;
          } else if (stopTok && stopTok.kind === "keyword" && stopTok.value === "in") {
            lastComma = null;
            cur = clampedEndIdx;
          } else if (stopTok && canStartMissingCommaStep(exprStartIdx, clampedEndIdx)) {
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

        // Scan step bodies AFTER all sibling step names are added to letScope (M lets steps reference later steps too),
        // while excluding each step's own binding on unqualified refs (M requires `@Step` for self-recursion).
        for (const sb of stepBodies) {
          scanExpressionRange(
            sb.startIdx,
            sb.endIdx,
            letScope.id,
            sb.binding.children,
            sb.binding.token.start,
            true,
          );
        }

        let afterLet = cur;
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
          const isOuterDocumentLet = i === startIdx && parentScopeId === 0;
          const bodyEnd = isOuterDocumentLet ? endIdx : findScopedBodyEnd(cur, endIdx);
          if (cur < bodyEnd && isIdentToken(tokens[cur]) && cur + 1 === bodyEnd) {
            const outName = tokens[cur]!.value;
            const outBinding = letScope.bindingsByName.get(outName);
            if (outBinding) {
              (outBinding as { isResultStep?: boolean }).isResultStep = true;
            }
          }
          scanExpressionRange(cur, bodyEnd, letScope.id, isOuterDocumentLet ? collectInto : [], undefined, false);
          afterLet = bodyEnd;
        }

        const lastLetTok = afterLet > i ? tokens[afterLet - 1] : tok;
        (letScope as { endOffset: number }).endOffset = lastLetTok?.end ?? source.length;
        i = afterLet;
        continue;
      }

      // `each <expr>` introduces implicit `_` parameter scoped to the `each` body
      if (tok.kind === "keyword" && tok.value === "each") {
        const bodyStart = i + 1;
        const bodyEnd = findScopedBodyEnd(bodyStart, endIdx);
        const endOff = bodyEnd > i ? tokens[bodyEnd - 1]!.end : tok.end;
        const eachScope = createScope(parentScopeId, "each", tok.start, endOff);
        const implicitParam: MBinding = {
          name: "_",
          rawName: "_",
          kind: "param",
          token: tok,
          startOffset: tok.start,
          endOffset: tok.end,
          startLine: tok.startLine,
          endLine: tok.endLine,
          detail: "implicit each parameter",
          typeHint: "any",
          operation: "",
          preview: "_ as any",
          scopeId: eachScope.id,
          children: [],
        };
        addBindingToScope(eachScope, implicitParam);
        scanExpressionRange(bodyStart, bodyEnd, eachScope.id, [], excludeSelfBindingStart, false);
        i = bodyEnd;
        continue;
      }

      // Function literal `(...) [as T] => body`
      if (tok.kind === "punct" && tok.value === "(") {
        const fnScopeId = scopes.length;
        const header = tryParseFunctionHeader(tokens, i, endIdx, source, fnScopeId);
        if (header) {
          const isDirectBindingFn = collectFnParams && i === startIdx;
          const bodyStart = header.arrowIdx + 1;
          const bodyEnd = isDirectBindingFn ? endIdx : findScopedBodyEnd(bodyStart, endIdx);
          const fnEndOffset = bodyEnd > i ? tokens[bodyEnd - 1]!.end : tokens[header.arrowIdx]!.end;
          const fnScope = createScope(parentScopeId, "function", tok.start, fnEndOffset);
          for (const p of header.params) {
            addBindingToScope(fnScope, p);
            allBindings.push(p);
            if (isDirectBindingFn) {
              collectInto.push(p);
            }
          }
          scanExpressionRange(
            bodyStart,
            bodyEnd,
            fnScope.id,
            isDirectBindingFn ? collectInto : [],
            excludeSelfBindingStart,
            false,
          );
          i = bodyEnd;
          continue;
        }
      }

      // `catch (e) => body` or `catch () => body`
      if (
        tok.kind === "identifier" &&
        tok.value === "catch" &&
        i + 1 < endIdx &&
        tokens[i + 1]?.kind === "punct" &&
        tokens[i + 1]?.value === "("
      ) {
        const catchScopeId = scopes.length;
        const header = tryParseFunctionHeader(tokens, i + 1, endIdx, source, catchScopeId);
        if (header) {
          const bodyStart = header.arrowIdx + 1;
          const bodyEnd = findScopedBodyEnd(bodyStart, endIdx);
          const catchEndOffset = bodyEnd > i ? tokens[bodyEnd - 1]!.end : tokens[header.arrowIdx]!.end;
          const catchScope = createScope(parentScopeId, "catch", tok.start, catchEndOffset);
          for (const p of header.params) {
            addBindingToScope(catchScope, p);
            allBindings.push(p);
          }
          scanExpressionRange(bodyStart, bodyEnd, catchScope.id, [], excludeSelfBindingStart, false);
          i = bodyEnd;
          continue;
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
            else break;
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

      // Skip full type expressions after `type`, `as`, and `is`
      if (tok.kind === "keyword" && (tok.value === "as" || tok.value === "is" || tok.value === "type")) {
        const afterType = skipTypeExpression(tokens, i + 1, endIdx);
        i = afterType > i + 1 ? afterType : i + 1;
        continue;
      }

      // Intrinsic call `#date(...)`, `#table(...)`, etc. (for signature help)
      if (tok.kind === "intrinsic") {
        const nextTok = i + 1 < endIdx ? tokens[i + 1] : undefined;
        if (nextTok && nextTok.kind === "punct" && nextTok.value === "(") {
          recordCallSite(tok, nextTok, i, endIdx, parentScopeId);
        }
        i++;
        continue;
      }

      // Identifier reference and possible function call `Callee(arg1, arg2, ...)`
      if (isIdentToken(tok)) {
        const nextTok = i + 1 < endIdx ? tokens[i + 1] : undefined;
        const prevTok = i > startIdx ? tokens[i - 1] : undefined;
        const isCall = nextTok !== undefined && nextTok.kind === "punct" && nextTok.value === "(";
        const isRecursiveSelf = prevTok?.kind === "operator" && prevTok.value === "@";

        identifierRefs.push({
          token: tok,
          scopeId: parentScopeId,
          isCallTarget: isCall,
          ...(isRecursiveSelf
            ? { isRecursiveSelf: true }
            : excludeSelfBindingStart !== undefined
              ? { excludeBindingStart: excludeSelfBindingStart }
              : {}),
        });

        if (isCall && nextTok) {
          recordCallSite(tok, nextTok, i, endIdx, parentScopeId);
        }
        i++;
        continue;
      }

      i++;
    }
  };

  const recordCallSite = (
    calleeTok: MToken,
    openParenTok: MToken,
    calleeIdx: number,
    endIdx: number,
    scopeId: number,
  ): void => {
    let depth = 0;
    let letDepth = 0;
    let closeIdx = -1;
    const commaIndices: number[] = [];
    for (let k = calleeIdx + 1; k < endIdx; k++) {
      const tk = tokens[k]!;
      if (tk.kind === "punct" && (tk.value === "(" || tk.value === "[" || tk.value === "{")) {
        depth++;
      } else if (tk.kind === "punct" && (tk.value === ")" || tk.value === "]" || tk.value === "}")) {
        depth--;
        if (depth === 0 && tk.value === ")") {
          closeIdx = k;
          break;
        }
      } else if (depth === 1 && tk.kind === "keyword") {
        if (tk.value === "let") letDepth++;
        else if (tk.value === "in" && letDepth > 0) letDepth--;
      } else if (depth === 1 && letDepth === 0 && tk.kind === "punct" && tk.value === ",") {
        commaIndices.push(k);
      }
    }

    const argRanges: { start: number; end: number; firstToken: MToken | null }[] = [];
    const argEndBoundary = closeIdx >= 0 ? closeIdx : endIdx;
    if (argEndBoundary > calleeIdx + 2) {
      let segStart = calleeIdx + 2;
      for (const cIdx of commaIndices) {
        const firstT = segStart < cIdx ? tokens[segStart]! : null;
        const startOff = firstT ? firstT.start : openParenTok.end;
        const endOff = tokens[cIdx]!.start;
        argRanges.push({ start: startOff, end: endOff, firstToken: firstT });
        segStart = cIdx + 1;
      }
      const lastFirst = segStart < argEndBoundary ? tokens[segStart]! : null;
      const lastStart = lastFirst
        ? lastFirst.start
        : (commaIndices.length > 0 ? tokens[commaIndices[commaIndices.length - 1]!]!.end : openParenTok.end);
      const lastEnd = closeIdx >= 0 ? tokens[closeIdx]!.start : (tokens[argEndBoundary - 1]?.end ?? source.length);
      argRanges.push({ start: lastStart, end: lastEnd, firstToken: lastFirst });
    }

    calls.push({
      callee: calleeTok.value,
      calleeToken: calleeTok,
      openParen: openParenTok,
      closeParen: closeIdx >= 0 ? tokens[closeIdx]! : null,
      argCount: argRanges.length,
      argRanges,
      commaOffsets: commaIndices.map((idx) => tokens[idx]!.start),
      scopeId,
    });
  };

  // Skip optional leading `[Attribute = ...]` section header metadata
  let docStart = 0;
  if (tokens[0]?.kind === "punct" && tokens[0]?.value === "[") {
    let d = 0;
    let j = 0;
    while (j < tokenCount) {
      if (tokens[j]!.kind === "punct" && tokens[j]!.value === "[") d++;
      else if (tokens[j]!.kind === "punct" && tokens[j]!.value === "]") {
        d--;
        if (d === 0) {
          j++;
          break;
        }
      }
      j++;
    }
    if (tokens[j]?.kind === "keyword" && tokens[j]?.value === "section") {
      docStart = j;
    }
  }

  // Handle section documents (`[Attr=...] section Section1; shared Q1 = ...;`) vs expression documents.
  const topBindings: MBinding[] = [];
  if (tokens[docStart]?.kind === "keyword" && tokens[docStart]?.value === "section") {
    const secScope = createScope(0, "section", 0, source.length);
    let cur = docStart + 1;
    while (cur < tokenCount && !(tokens[cur]!.kind === "punct" && tokens[cur]!.value === ";")) {
      cur++;
    }
    cur++;
    while (cur < tokenCount) {
      // Skip optional member attribute `[Attr = ...]`
      if (tokens[cur]?.kind === "punct" && tokens[cur]?.value === "[") {
        let d = 0;
        while (cur < tokenCount) {
          if (tokens[cur]!.kind === "punct" && tokens[cur]!.value === "[") d++;
          else if (tokens[cur]!.kind === "punct" && tokens[cur]!.value === "]") {
            d--;
            if (d === 0) {
              cur++;
              break;
            }
          }
          cur++;
        }
      }
      if (tokens[cur]?.kind === "keyword" && tokens[cur]?.value === "shared") cur++;
      const nameTok = tokens[cur];
      if (!nameTok || !isIdentToken(nameTok)) {
        cur++;
        continue;
      }
      if (tokens[cur + 1]?.kind === "operator" && tokens[cur + 1]?.value === "=") {
        const exprStart = cur + 2;
        const exprEnd = findExpressionEnd(exprStart, tokenCount, (t) => t.kind === "punct" && t.value === ";");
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
          scopeId: secScope.id,
          children,
        };
        addBindingToScope(secScope, binding);
        allBindings.push(binding);
        topBindings.push(binding);
        scanExpressionRange(exprStart, exprEnd, secScope.id, children, binding.token.start, true);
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
  if (hasParameterMetadataTokens(tokens)) {
    queryKind = "parameter";
  } else if (tokens[0]?.kind === "punct" && tokens[0]?.value === "(" && tryParseFunctionHeader(tokens, 0, tokenCount, source, 0)) {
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
    if (resolveBindingInScope(scopes, ref.scopeId, name, ref.excludeBindingStart)) continue;
    externalRefs.add(name);
  }

  const outline = topBindings.map((b) => bindingToOutline(b, tokens));

  const analysis: MDocumentAnalysis = {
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
    fieldSelectorSpans,
    externalRefs,
  };

  if (parseCache.size >= MAX_PARSE_CACHE) {
    const oldest = parseCache.keys().next().value;
    if (oldest !== undefined) parseCache.delete(oldest);
  }
  parseCache.set(source, analysis);
  return analysis;
}

export function resolveBindingInScope(
  scopes: readonly MScope[],
  scopeId: number,
  name: string,
  excludeBindingStart?: number,
): MBinding | null {
  let curId: number | null = scopeId;
  while (curId !== null) {
    const scope: MScope | undefined = scopes[curId];
    if (!scope) break;
    const hit = scope.bindingsByName.get(name);
    if (hit && hit.token.start !== excludeBindingStart) {
      return hit;
    }
    curId = scope.parentId;
  }
  return null;
}

export function resolveBindingCaseInsensitive(
  scopes: readonly MScope[],
  scopeId: number,
  name: string,
  excludeBindingStart?: number,
): MBinding | null {
  const lower = name.toLowerCase();
  let curId: number | null = scopeId;
  while (curId !== null) {
    const scope: MScope | undefined = scopes[curId];
    if (!scope) break;
    const hit = scope.bindingsByLowerName.get(lower);
    if (hit && hit.token.start !== excludeBindingStart) {
      return hit;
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
      if (b.kind === "field") continue;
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
