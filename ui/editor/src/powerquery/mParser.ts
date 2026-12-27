import "../i18nCatalog.js";
import { getActiveUiLanguage, uiT } from "../i18n.js";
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
  readonly excludeBindingStarts?: ReadonlySet<number>;
}

export interface MIdentifierRef {
  readonly token: MToken;
  readonly scopeId: number;
  readonly isCallTarget: boolean;
  /** Full set of enclosing binding start offsets whose RHS contains this ref (M requires `@` for self-recursion). */
  readonly excludeBindingStarts?: ReadonlySet<number>;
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
  /** Optional zero-width quick-fix insertion position (e.g. missing `,` or `else null`). */
  readonly insertLine?: number;
  readonly insertColumn?: number;
}

export interface MOutlineItem {
  readonly name: string;
  readonly rawName: string;
  readonly kind:
    "Step" | "Function" | "Parameter" | "Query" | "Record" | "List" | "Table" | "Value";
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

const MAX_PARSE_CACHE = 256;
const parseCache = new Map<string, MDocumentAnalysis>();

const CONTINUATION_KEYWORDS = new Set([
  "and",
  "or",
  "not",
  "each",
  "then",
  "else",
  "if",
  "in",
  "let",
  "try",
  "otherwise",
  "meta",
  "as",
  "is",
  "error",
  "type",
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
  const slice = source
    .slice(start, Math.min(end, start + 240))
    .replace(/\s+/g, " ")
    .trim();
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
          const scan = i + 1;
          if (scan <= endIdx && tokens[scan]?.kind === "keyword" && tokens[scan]?.value === "as") {
            const afterType = skipTypeExpression(tokens, scan + 1, endIdx + 1);
            if (
              afterType > scan + 1 &&
              afterType <= endIdx &&
              tokens[afterType]?.kind === "operator" &&
              tokens[afterType]?.value === "=>"
            ) {
              return { operation: "function", typeHint: "function", outlineKind: "Function" };
            }
          } else if (
            scan <= endIdx &&
            tokens[scan]?.kind === "operator" &&
            tokens[scan]?.value === "=>"
          ) {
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
  } else if (
    b.typeHint.includes("table") ||
    b.operation.startsWith("Table.") ||
    b.operation.startsWith("Excel.") ||
    b.operation === "#table"
  ) {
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
): {
  closeParenIdx: number;
  arrowIdx: number;
  params: MBinding[];
  returnType: string;
  typeRanges: { start: number; end: number }[];
} | null {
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

  const typeRanges: { start: number; end: number }[] = [];
  let scan = closeIdx + 1;
  let returnType = "";
  if (scan < endIdx && tokens[scan]?.kind === "keyword" && tokens[scan]?.value === "as") {
    const rtStart = scan + 1;
    let afterType = skipTypeExpression(tokens, rtStart, endIdx);
    if (afterType <= rtStart) {
      // Allow `as nullable CustomType =>` or `as CustomType =>`
      let probe = rtStart;
      if (
        probe < endIdx &&
        tokens[probe]?.kind === "identifier" &&
        tokens[probe]?.value === "nullable"
      ) {
        probe++;
      }
      if (probe < endIdx && isIdentToken(tokens[probe])) {
        afterType = probe + 1;
      }
    }
    if (afterType <= rtStart) return null;
    const firstRt = tokens[rtStart]!;
    const lastRt = tokens[afterType - 1]!;
    returnType = source.slice(firstRt.start, lastRt.end).replace(/\s+/g, " ").trim();
    typeRanges.push({ start: rtStart, end: afterType });
    scan = afterType;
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
        else if (t.kind === "punct" && (t.value === ")" || t.value === "]" || t.value === "}"))
          nested--;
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
        else if (t.kind === "punct" && (t.value === ")" || t.value === "]" || t.value === "}"))
          nested--;
        else if (nested === 0 && t.kind === "punct" && t.value === ",") {
          break;
        }
        p++;
      }
      if (p > tStart) {
        paramEndTok = tokens[p - 1]!;
        typeHint = source.slice(tokens[tStart]!.start, paramEndTok.end).replace(/\s+/g, " ").trim();
        typeRanges.push({ start: tStart, end: p });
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

  return { closeParenIdx: closeIdx, arrowIdx: scan, params, returnType, typeRanges };
}

/**
 * Skips an M type expression starting after `type`, `as`, or `is`:
 *   nullable? (primitiveType | table [...] | [...] | {T} | function (...) as T | TypeName)
 * Returns the index immediately after the consumed type expression.
 */
function skipTypeExpression(tokens: readonly MToken[], startIdx: number, endIdx: number): number {
  let i = startIdx;
  if (i >= endIdx) return startIdx;

  // Optional `nullable` (only consumed when followed by a valid type)
  if (tokens[i]?.kind === "identifier" && tokens[i]?.value === "nullable") {
    const afterInner = skipTypeExpression(tokens, i + 1, endIdx);
    return afterInner > i + 1 ? afterInner : startIdx;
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
      const afterRet = skipTypeExpression(tokens, i + 1, endIdx);
      return afterRet > i + 1 ? afterRet : i;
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
    if (
      tokens[i]!.kind === "keyword" &&
      tokens[i]!.value === "meta" &&
      tokens[i + 1]!.kind === "punct" &&
      tokens[i + 1]!.value === "["
    ) {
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
  const cacheKey = `${getActiveUiLanguage()}\0${source}`;
  const cached = parseCache.get(cacheKey);
  if (cached) {
    // True LRU promotion
    parseCache.delete(cacheKey);
    parseCache.set(cacheKey, cached);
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

  // 1. Single-pass validation for bracket balance, trailing commas in ()/[]/{}, and if/then/else structure
  const bracketStack: { tok: MToken; isFieldSelector: boolean; inRecordKey: boolean }[] = [];
  const matchOpen: Record<string, string> = { ")": "(", "]": "[", "}": "{" };
  const expectedClose: Record<string, string> = { "(": ")", "[": "]", "{": "}" };

  const isFieldSelectorAt = (openIdx: number): boolean => {
    let d = 0;
    for (let j = openIdx; j < tokens.length; j++) {
      const tj = tokens[j]!;
      if (tj.kind === "punct" && tj.value === "[") d++;
      else if (tj.kind === "punct" && tj.value === "]") {
        d--;
        if (d === 0) return true;
      } else if (d === 1 && tj.kind === "operator" && tj.value === "=") {
        return false;
      }
    }
    return true;
  };

  interface PendingIf {
    readonly tok: MToken;
    readonly delimDepth: number;
    readonly letDepth: number;
    hasThen: boolean;
  }
  const ifStack: PendingIf[] = [];
  const letDepthByDelim: number[] = [0];
  let fieldSelectorDepth = 0;

  const currentLetDepth = (): number => letDepthByDelim[letDepthByDelim.length - 1] ?? 0;

  const flushIfsAt = (
    minDelimDepth: number,
    targetLetDepth: number | null,
    prevTok: MToken | undefined,
  ): void => {
    while (ifStack.length > 0) {
      const top = ifStack[ifStack.length - 1]!;
      if (top.delimDepth < minDelimDepth) break;
      if (
        targetLetDepth !== null &&
        top.delimDepth === minDelimDepth &&
        top.letDepth !== targetLetDepth
      )
        break;
      ifStack.pop();
      if (!top.hasThen) {
        parseErrors.push({
          code: "PQ110",
          message: uiT("ui.vbide.pq.parse.missingThen"),
          start: top.tok.start,
          end: top.tok.end,
          startLine: top.tok.startLine,
          startColumn: top.tok.startColumn,
          endLine: top.tok.endLine,
          endColumn: top.tok.endColumn,
        });
      } else {
        const insTok = prevTok ?? top.tok;
        parseErrors.push({
          code: "PQ111",
          message: uiT("ui.vbide.pq.parse.missingElse"),
          start: top.tok.start,
          end: top.tok.end,
          startLine: top.tok.startLine,
          startColumn: top.tok.startColumn,
          endLine: top.tok.endLine,
          endColumn: top.tok.endColumn,
          insertLine: insTok.endLine,
          insertColumn: insTok.endColumn,
        });
      }
    }
  };

  for (let ti = 0; ti < tokens.length; ti++) {
    const tok = tokens[ti]!;
    const prevTok = ti > 0 ? tokens[ti - 1] : undefined;
    const nextTok = ti + 1 < tokens.length ? tokens[ti + 1] : undefined;

    if (tok.kind === "punct" && (tok.value === "(" || tok.value === "[" || tok.value === "{")) {
      const sel = tok.value === "[" && isFieldSelectorAt(ti);
      bracketStack.push({ tok, isFieldSelector: sel, inRecordKey: tok.value === "[" && !sel });
      if (sel) fieldSelectorDepth++;
      letDepthByDelim.push(0);
    } else if (
      tok.kind === "punct" &&
      (tok.value === ")" || tok.value === "]" || tok.value === "}")
    ) {
      flushIfsAt(bracketStack.length, null, prevTok);
      const top = bracketStack[bracketStack.length - 1];
      if (!top) {
        parseErrors.push({
          code: "PQ101",
          message: uiT("ui.vbide.pq.parse.unmatchedClosing", { token: tok.value }),
          start: tok.start,
          end: tok.end,
          startLine: tok.startLine,
          startColumn: tok.startColumn,
          endLine: tok.endLine,
          endColumn: tok.endColumn,
        });
      } else if (top.tok.value !== matchOpen[tok.value]) {
        parseErrors.push({
          code: "PQ102",
          message: uiT("ui.vbide.pq.parse.mismatchedDelimiter", {
            expected: expectedClose[top.tok.value]!,
            open: top.tok.value,
            line: top.tok.startLine,
            found: tok.value,
          }),
          start: tok.start,
          end: tok.end,
          startLine: tok.startLine,
          startColumn: tok.startColumn,
          endLine: tok.endLine,
          endColumn: tok.endColumn,
        });
        if (top.isFieldSelector && fieldSelectorDepth > 0) fieldSelectorDepth--;
        bracketStack.pop();
        if (letDepthByDelim.length > 1) letDepthByDelim.pop();
      } else {
        if (top.isFieldSelector && fieldSelectorDepth > 0) fieldSelectorDepth--;
        bracketStack.pop();
        if (letDepthByDelim.length > 1) letDepthByDelim.pop();
      }
    } else if (fieldSelectorDepth === 0) {
      const topBracket = bracketStack[bracketStack.length - 1];
      if (tok.kind === "punct" && tok.value === ",") {
        flushIfsAt(bracketStack.length, currentLetDepth(), prevTok);
        if (
          topBracket &&
          topBracket.tok.value === "[" &&
          !topBracket.isFieldSelector &&
          currentLetDepth() === 0
        ) {
          topBracket.inRecordKey = true;
        }
        if (
          nextTok &&
          nextTok.kind === "punct" &&
          (nextTok.value === ")" || nextTok.value === "]" || nextTok.value === "}")
        ) {
          parseErrors.push({
            code: "PQ114",
            message: uiT("ui.vbide.pq.parse.trailingCommaBefore", { token: nextTok.value }),
            start: tok.start,
            end: tok.end,
            startLine: tok.startLine,
            startColumn: tok.startColumn,
            endLine: tok.endLine,
            endColumn: tok.endColumn,
          });
        }
      } else if (tok.kind === "operator" && tok.value === "=") {
        if (topBracket && topBracket.inRecordKey && currentLetDepth() === 0) {
          topBracket.inRecordKey = false;
        }
      } else if (tok.kind === "punct" && tok.value === ";") {
        flushIfsAt(bracketStack.length, currentLetDepth(), prevTok);
      } else if (tok.kind === "keyword" && !(topBracket?.inRecordKey && currentLetDepth() === 0)) {
        if (tok.value === "let") {
          letDepthByDelim[letDepthByDelim.length - 1] = currentLetDepth() + 1;
        } else if (tok.value === "in") {
          const ld = currentLetDepth();
          flushIfsAt(bracketStack.length, ld, prevTok);
          if (ld > 0) {
            letDepthByDelim[letDepthByDelim.length - 1] = ld - 1;
          }
        } else if (tok.value === "if") {
          ifStack.push({
            tok,
            delimDepth: bracketStack.length,
            letDepth: currentLetDepth(),
            hasThen: false,
          });
        } else if (tok.value === "then") {
          const top = ifStack[ifStack.length - 1];
          if (
            top &&
            top.delimDepth === bracketStack.length &&
            top.letDepth === currentLetDepth() &&
            !top.hasThen
          ) {
            top.hasThen = true;
          }
        } else if (tok.value === "else") {
          const d = bracketStack.length;
          const ld = currentLetDepth();
          while (ifStack.length > 0) {
            const top = ifStack[ifStack.length - 1]!;
            if (top.delimDepth !== d || top.letDepth !== ld) break;
            ifStack.pop();
            if (top.hasThen) {
              break;
            }
            parseErrors.push({
              code: "PQ110",
              message: uiT("ui.vbide.pq.parse.missingThen"),
              start: top.tok.start,
              end: top.tok.end,
              startLine: top.tok.startLine,
              startColumn: top.tok.startColumn,
              endLine: top.tok.endLine,
              endColumn: top.tok.endColumn,
            });
          }
        }
      }
    }
  }
  flushIfsAt(0, null, tokens[tokens.length - 1]);
  for (const unclosed of bracketStack) {
    parseErrors.push({
      code: "PQ103",
      message: uiT("ui.vbide.pq.parse.unclosedDelimiter", {
        open: unclosed.tok.value,
        expected: expectedClose[unclosed.tok.value]!,
      }),
      start: unclosed.tok.start,
      end: unclosed.tok.end,
      startLine: unclosed.tok.startLine,
      startColumn: unclosed.tok.startColumn,
      endLine: unclosed.tok.endLine,
      endColumn: unclosed.tok.endColumn,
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
    let tryDepth = 0;

    while (i < maxIdx) {
      const t = tokens[i]!;
      const atTop = pDepth === 0 && bDepth === 0 && cDepth === 0 && letDepth === 0 && ifDepth === 0;
      if (atTop) {
        // An inner `try` consumes matching `otherwise` or `catch (...)`, but bare `try expr` still ends at `,`, `;`, `in`, `)`, etc.
        if (tryDepth > 0 && t.kind === "keyword" && t.value === "otherwise") {
          tryDepth--;
          i++;
          continue;
        }
        if (
          tryDepth > 0 &&
          t.kind === "identifier" &&
          t.value === "catch" &&
          i + 1 < maxIdx &&
          tokens[i + 1]?.kind === "punct" &&
          tokens[i + 1]?.value === "("
        ) {
          tryDepth--;
          i++;
          continue;
        }
        if (stopPredicate(t, i)) {
          return i;
        }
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
        else if (t.value === "try" && letDepth === 0 && ifDepth === 0) tryDepth++;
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
    if (
      prev.kind === "punct" &&
      (prev.value === "(" || prev.value === "[" || prev.value === "{" || prev.value === ",")
    ) {
      return false;
    }
    return true;
  };

  const findScopedBodyEnd = (bodyStart: number, endIdx: number): number =>
    findExpressionEnd(bodyStart, endIdx, (t, idx) => {
      if (
        t.kind === "punct" &&
        (t.value === "," ||
          t.value === ";" ||
          t.value === ")" ||
          t.value === "]" ||
          t.value === "}")
      ) {
        return true;
      }
      if (
        t.kind === "keyword" &&
        (t.value === "in" || t.value === "then" || t.value === "else" || t.value === "otherwise")
      ) {
        return true;
      }
      if (
        t.kind === "identifier" &&
        t.value === "catch" &&
        idx + 1 < endIdx &&
        tokens[idx + 1]?.kind === "punct" &&
        tokens[idx + 1]?.value === "("
      ) {
        return true;
      }
      if (canStartMissingCommaStep(bodyStart, idx)) {
        return true;
      }
      return false;
    });

  const extendExcludeSet = (
    existing: ReadonlySet<number> | undefined,
    addedStart: number,
  ): ReadonlySet<number> => {
    const next = new Set<number>(existing);
    next.add(addedStart);
    return next;
  };

  /**
   * Scans an M type expression after `type`, `as`, or `is`, consuming built-in type syntax while
   * still recording identifier references to custom/named types embedded inside `{ ... }`, `[ ... ]`,
   * `table [ ... ]`, and `function (...) as ...`.
   */
  const scanTypeExpression = (
    startIdx: number,
    endIdx: number,
    scopeId: number,
    excludeSelfStarts?: ReadonlySet<number>,
  ): number => {
    let i = startIdx;
    if (i >= endIdx) return startIdx;

    if (tokens[i]?.kind === "identifier" && tokens[i]?.value === "nullable") {
      const afterInner = scanTypeExpression(i + 1, endIdx, scopeId, excludeSelfStarts);
      if (afterInner > i + 1) return afterInner;
      // Handle `type nullable CustomType` without dropping `CustomType` or treating `nullable` as a ref.
      if (i + 1 < endIdx && isIdentToken(tokens[i + 1])) {
        return i + 1;
      }
      return startIdx;
    }

    const tok = tokens[i]!;

    // `type { T }` (list type)
    if (tok.kind === "punct" && tok.value === "{") {
      let depth = 0;
      let closeIdx = -1;
      for (let k = i; k < endIdx; k++) {
        const tk = tokens[k]!;
        if (tk.kind === "punct" && tk.value === "{") depth++;
        else if (tk.kind === "punct" && tk.value === "}") {
          depth--;
          if (depth === 0) {
            closeIdx = k;
            break;
          }
        }
      }
      const innerEnd = closeIdx >= 0 ? closeIdx : endIdx;
      const innerAfter = scanTypeExpression(i + 1, innerEnd, scopeId, excludeSelfStarts);
      if (innerAfter < innerEnd) {
        scanExpressionRange(innerAfter, innerEnd, scopeId, [], excludeSelfStarts, false);
      }
      return closeIdx >= 0 ? closeIdx + 1 : endIdx;
    }

    // `type [optional a = number, b = CustomType, ...]` (record type)
    if (tok.kind === "punct" && tok.value === "[") {
      let depth = 0;
      let closeIdx = -1;
      for (let k = i; k < endIdx; k++) {
        const tk = tokens[k]!;
        if (tk.kind === "punct" && tk.value === "[") depth++;
        else if (tk.kind === "punct" && tk.value === "]") {
          depth--;
          if (depth === 0) {
            closeIdx = k;
            break;
          }
        }
      }
      const innerEnd = closeIdx >= 0 ? closeIdx : endIdx;
      let k = i + 1;
      while (k < innerEnd) {
        if (tokens[k]?.kind === "punct" && tokens[k]?.value === "...") {
          k++;
          continue;
        }
        let eqIdx = -1;
        let nd = 0;
        for (let s = k; s < innerEnd; s++) {
          const ts = tokens[s]!;
          if (ts.kind === "punct" && (ts.value === "(" || ts.value === "[" || ts.value === "{"))
            nd++;
          else if (
            ts.kind === "punct" &&
            (ts.value === ")" || ts.value === "]" || ts.value === "}")
          )
            nd--;
          else if (nd === 0 && ts.kind === "operator" && ts.value === "=") {
            eqIdx = s;
            break;
          } else if (nd === 0 && ts.kind === "punct" && ts.value === ",") {
            break;
          }
        }
        let valEnd = eqIdx >= 0 ? eqIdx + 1 : k;
        let vd = 0;
        while (valEnd < innerEnd) {
          const tv = tokens[valEnd]!;
          if (tv.kind === "punct" && (tv.value === "(" || tv.value === "[" || tv.value === "{"))
            vd++;
          else if (
            tv.kind === "punct" &&
            (tv.value === ")" || tv.value === "]" || tv.value === "}")
          )
            vd--;
          else if (vd === 0 && tv.kind === "punct" && tv.value === ",") break;
          valEnd++;
        }
        if (eqIdx >= 0) {
          const afterFieldType = scanTypeExpression(eqIdx + 1, valEnd, scopeId, excludeSelfStarts);
          if (afterFieldType < valEnd) {
            scanExpressionRange(afterFieldType, valEnd, scopeId, [], excludeSelfStarts, false);
          }
        }
        k = valEnd + 1;
      }
      return closeIdx >= 0 ? closeIdx + 1 : endIdx;
    }

    // `type table [a = number, ...]` or `type table`
    if (tok.kind === "identifier" && tok.value === "table") {
      i++;
      if (i < endIdx && tokens[i]?.kind === "punct" && tokens[i]?.value === "[") {
        return scanTypeExpression(i, endIdx, scopeId, excludeSelfStarts);
      }
      return i;
    }

    // `type function (x as number, optional y as CustomType) as logical`
    if (tok.kind === "identifier" && tok.value === "function") {
      i++;
      if (i < endIdx && tokens[i]?.kind === "punct" && tokens[i]?.value === "(") {
        let depth = 0;
        let closeIdx = -1;
        for (let k = i; k < endIdx; k++) {
          const tk = tokens[k]!;
          if (tk.kind === "punct" && tk.value === "(") depth++;
          else if (tk.kind === "punct" && tk.value === ")") {
            depth--;
            if (depth === 0) {
              closeIdx = k;
              break;
            }
          }
        }
        const innerEnd = closeIdx >= 0 ? closeIdx : endIdx;
        let p = i + 1;
        while (p < innerEnd) {
          if (tokens[p]?.kind === "keyword" && tokens[p]?.value === "as") {
            let pEnd = p + 1;
            let pd = 0;
            while (pEnd < innerEnd) {
              const tp = tokens[pEnd]!;
              if (tp.kind === "punct" && (tp.value === "(" || tp.value === "[" || tp.value === "{"))
                pd++;
              else if (
                tp.kind === "punct" &&
                (tp.value === ")" || tp.value === "]" || tp.value === "}")
              )
                pd--;
              else if (pd === 0 && tp.kind === "punct" && tp.value === ",") break;
              pEnd++;
            }
            const afterP = scanTypeExpression(p + 1, pEnd, scopeId, excludeSelfStarts);
            if (afterP < pEnd) {
              scanExpressionRange(afterP, pEnd, scopeId, [], excludeSelfStarts, false);
            }
            p = pEnd + 1;
          } else {
            p++;
          }
        }
        i = closeIdx >= 0 ? closeIdx + 1 : endIdx;
      }
      if (i < endIdx && tokens[i]?.kind === "keyword" && tokens[i]?.value === "as") {
        const afterRet = scanTypeExpression(i + 1, endIdx, scopeId, excludeSelfStarts);
        return afterRet > i + 1 ? afterRet : i + 1;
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
  };

  const scanExpressionRange = (
    startIdx: number,
    endIdx: number,
    parentScopeId: number,
    collectInto: MBinding[],
    excludeSelfStarts?: ReadonlySet<number>,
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
          const recEndOffset =
            closeBracket < endIdx
              ? tokens[closeBracket]!.end
              : (tokens[endIdx - 1]?.end ?? source.length);
          const recScope = createScope(parentScopeId, "record", tok.start, recEndOffset);
          const fieldSpecs: { binding: MBinding; valStart: number; valEnd: number }[] = [];

          let k = i + 1;
          while (k < closeBracket) {
            let eqIdx = -1;
            let nd = 0;
            for (let s = k; s < closeBracket; s++) {
              const ts = tokens[s]!;
              if (ts.kind === "punct" && (ts.value === "(" || ts.value === "[" || ts.value === "{"))
                nd++;
              else if (
                ts.kind === "punct" &&
                (ts.value === ")" || ts.value === "]" || ts.value === "}")
              )
                nd--;
              else if (nd === 0 && ts.kind === "operator" && ts.value === "=") {
                eqIdx = s;
                break;
              } else if (nd === 0 && ts.kind === "punct" && ts.value === ",") {
                break;
              }
            }
            if (eqIdx < 0) {
              while (k < closeBracket && !(tokens[k]!.kind === "punct" && tokens[k]!.value === ","))
                k++;
              k++;
              continue;
            }
            let valEnd = eqIdx + 1;
            let vd = 0;
            let ld = 0;
            while (valEnd < closeBracket) {
              const tv = tokens[valEnd]!;
              if (tv.kind === "punct" && (tv.value === "(" || tv.value === "[" || tv.value === "{"))
                vd++;
              else if (
                tv.kind === "punct" &&
                (tv.value === ")" || tv.value === "]" || tv.value === "}")
              )
                vd--;
              else if (vd === 0 && tv.kind === "keyword" && tv.value === "let") ld++;
              else if (vd === 0 && tv.kind === "keyword" && tv.value === "in" && ld > 0) ld--;
              else if (vd === 0 && ld === 0 && tv.kind === "punct" && tv.value === ",") break;
              valEnd++;
            }
            const fieldTok = tokens[k]!;
            const lastNameTok = tokens[Math.max(k, eqIdx - 1)]!;
            const fieldName =
              eqIdx - k > 1 ? source.slice(fieldTok.start, lastNameTok.end).trim() : fieldTok.value;
            const fieldRawName =
              eqIdx - k > 1 ? source.slice(fieldTok.start, lastNameTok.end).trim() : fieldTok.text;
            const fieldBinding: MBinding = {
              name: fieldName,
              rawName: fieldRawName,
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
              extendExcludeSet(excludeSelfStarts, spec.binding.token.start),
              false,
            );
          }
        } else {
          // Field access `[Col]` or projection `[[A],[B]]`
          const endOff =
            closeBracket < endIdx
              ? tokens[closeBracket]!.end
              : (tokens[endIdx - 1]?.end ?? source.length);
          fieldSelectorSpans.push({ start: tok.start, end: endOff });
          // Also record inner `[Col]` spans inside projections `[[A], [B]]` so hover resolves individual columns.
          for (let k = i + 1; k < closeBracket; k++) {
            const inner = tokens[k]!;
            if (inner.kind === "punct" && inner.value === "[") {
              let depth = 1;
              let innerClose = k + 1;
              while (innerClose < closeBracket && depth > 0) {
                const ct = tokens[innerClose]!;
                if (ct.kind === "punct" && ct.value === "[") depth++;
                else if (ct.kind === "punct" && ct.value === "]") depth--;
                if (depth > 0) innerClose++;
              }
              if (depth === 0 && innerClose < closeBracket) {
                fieldSelectorSpans.push({ start: inner.start, end: tokens[innerClose]!.end });
                k = innerClose;
              }
            }
          }
        }
        i = closeBracket + 1;
        continue;
      }

      // `let ... in ...` block
      if (tok.kind === "keyword" && tok.value === "let") {
        const letScope = createScope(
          parentScopeId,
          "let",
          tok.start,
          tokens[endIdx - 1]?.end ?? source.length,
        );

        let cur = i + 1;
        let foundIn = false;
        let hadStepError = false;
        const seenNames = new Map<string, MToken>();
        let lastComma: MToken | null = null;
        const stepBodies: { binding: MBinding; startIdx: number; endIdx: number }[] = [];

        while (cur < endIdx) {
          const ct = tokens[cur]!;
          if (ct.kind === "keyword" && ct.value === "in") {
            if (lastComma) {
              parseErrors.push({
                code: "PQ104",
                message: uiT("ui.vbide.pq.parse.trailingCommaBeforeIn"),
                start: lastComma.start,
                end: lastComma.end,
                startLine: lastComma.startLine,
                startColumn: lastComma.startColumn,
                endLine: lastComma.endLine,
                endColumn: lastComma.endColumn,
              });
            } else if (stepBodies.length === 0 && !hadStepError) {
              parseErrors.push({
                code: "PQ112",
                message: uiT("ui.vbide.pq.parse.emptyLet"),
                start: tok.start,
                end: ct.end,
                startLine: tok.startLine,
                startColumn: tok.startColumn,
                endLine: ct.endLine,
                endColumn: ct.endColumn,
              });
            }
            foundIn = true;
            cur++;
            break;
          }

          if (!isIdentToken(ct)) {
            hadStepError = true;
            parseErrors.push({
              code: "PQ105",
              message: uiT("ui.vbide.pq.parse.expectedStepName", { found: ct.text }),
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
              message: uiT("ui.vbide.pq.parse.duplicateStepName", {
                name: nameTok.value,
                line: prevDecl.startLine,
              }),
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
            hadStepError = true;
            parseErrors.push({
              code: "PQ107",
              message: uiT("ui.vbide.pq.parse.expectedEqualsAfterStep", { name: nameTok.text }),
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
          if (clampedEndIdx === exprStartIdx) {
            hadStepError = true;
            parseErrors.push({
              code: "PQ113",
              message: uiT("ui.vbide.pq.parse.expectedExprAfterEquals", { name: nameTok.value }),
              start: eqTok.start,
              end: eqTok.end,
              startLine: eqTok.startLine,
              startColumn: eqTok.startColumn,
              endLine: eqTok.endLine,
              endColumn: eqTok.endColumn,
            });
          }
          const lastExprTok = clampedEndIdx > exprStartIdx ? tokens[clampedEndIdx - 1]! : eqTok;
          const exprStartOffset = tokens[exprStartIdx]?.start ?? eqTok.end;
          const exprEndOffset = lastExprTok.end;
          const { operation, typeHint } = detectOperationAndKind(
            tokens,
            exprStartIdx,
            clampedEndIdx - 1,
          );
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
              message: uiT("ui.vbide.pq.parse.missingCommaAfterStep", {
                name: nameTok.value,
                before: stopTok.text,
              }),
              start: lastExprTok.end > lastExprTok.start ? lastExprTok.end - 1 : lastExprTok.start,
              end: lastExprTok.end,
              startLine: lastExprTok.endLine,
              startColumn: Math.max(1, lastExprTok.endColumn - 1),
              endLine: lastExprTok.endLine,
              endColumn: lastExprTok.endColumn,
              insertLine: lastExprTok.endLine,
              insertColumn: lastExprTok.endColumn,
            });
            lastComma = null;
            cur = clampedEndIdx;
          } else {
            lastComma = null;
            cur = clampedEndIdx;
          }
        }

        // Scan step bodies AFTER all sibling step names are added to letScope (M lets steps reference later steps too),
        // while excluding each step's own binding (plus any outer step whose RHS encloses this `let`) on unqualified refs.
        for (const sb of stepBodies) {
          scanExpressionRange(
            sb.startIdx,
            sb.endIdx,
            letScope.id,
            sb.binding.children,
            extendExcludeSet(excludeSelfStarts, sb.binding.token.start),
            true,
          );
        }

        let afterLet = cur;
        if (!foundIn) {
          parseErrors.push({
            code: "PQ109",
            message: uiT("ui.vbide.pq.parse.missingIn"),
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
          // Preserve outer self-exclusions in the `in` expression of a nested `let`.
          scanExpressionRange(
            cur,
            bodyEnd,
            letScope.id,
            isOuterDocumentLet ? collectInto : [],
            excludeSelfStarts,
            false,
          );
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
          detail: uiT("ui.vbide.pq.lang.implicitEachParam"),
          typeHint: "any",
          operation: "",
          preview: "_ as any",
          scopeId: eachScope.id,
          children: [],
        };
        addBindingToScope(eachScope, implicitParam);
        scanExpressionRange(bodyStart, bodyEnd, eachScope.id, [], excludeSelfStarts, false);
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
          for (const tr of header.typeRanges) {
            const after = scanTypeExpression(tr.start, tr.end, parentScopeId, excludeSelfStarts);
            if (after < tr.end) {
              scanExpressionRange(after, tr.end, parentScopeId, [], excludeSelfStarts, false);
            }
          }
          scanExpressionRange(
            bodyStart,
            bodyEnd,
            fnScope.id,
            isDirectBindingFn ? collectInto : [],
            excludeSelfStarts,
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
          const catchEndOffset =
            bodyEnd > i ? tokens[bodyEnd - 1]!.end : tokens[header.arrowIdx]!.end;
          const catchScope = createScope(parentScopeId, "catch", tok.start, catchEndOffset);
          for (const p of header.params) {
            addBindingToScope(catchScope, p);
            allBindings.push(p);
          }
          for (const tr of header.typeRanges) {
            const after = scanTypeExpression(tr.start, tr.end, parentScopeId, excludeSelfStarts);
            if (after < tr.end) {
              scanExpressionRange(after, tr.end, parentScopeId, [], excludeSelfStarts, false);
            }
          }
          scanExpressionRange(bodyStart, bodyEnd, catchScope.id, [], excludeSelfStarts, false);
          i = bodyEnd;
          continue;
        }
      }

      // Scan type expressions after `type`, `as`, and `is` (preserving embedded custom type references)
      if (
        tok.kind === "keyword" &&
        (tok.value === "as" || tok.value === "is" || tok.value === "type")
      ) {
        const afterType = scanTypeExpression(i + 1, endIdx, parentScopeId, excludeSelfStarts);
        i = afterType > i + 1 ? afterType : i + 1;
        continue;
      }

      // Intrinsic call `#date(...)`, `#table(...)`, etc. (for signature help & arity checks)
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
            : excludeSelfStarts && excludeSelfStarts.size > 0
              ? { excludeBindingStarts: excludeSelfStarts }
              : {}),
        });

        if (isCall && nextTok) {
          recordCallSite(
            tok,
            nextTok,
            i,
            endIdx,
            parentScopeId,
            !isRecursiveSelf && excludeSelfStarts && excludeSelfStarts.size > 0
              ? excludeSelfStarts
              : undefined,
          );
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
    excludeBindingStarts?: ReadonlySet<number>,
  ): void => {
    let depth = 0;
    let letDepth = 0;
    let closeIdx = -1;
    const commaIndices: number[] = [];
    for (let k = calleeIdx + 1; k < endIdx; k++) {
      const tk = tokens[k]!;
      if (tk.kind === "punct" && (tk.value === "(" || tk.value === "[" || tk.value === "{")) {
        depth++;
      } else if (
        tk.kind === "punct" &&
        (tk.value === ")" || tk.value === "]" || tk.value === "}")
      ) {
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
        : commaIndices.length > 0
          ? tokens[commaIndices[commaIndices.length - 1]!]!.end
          : openParenTok.end;
      const lastEnd =
        closeIdx >= 0
          ? tokens[closeIdx]!.start
          : (tokens[argEndBoundary - 1]?.end ?? source.length);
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
      ...(excludeBindingStarts ? { excludeBindingStarts } : {}),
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
        const exprEnd = findExpressionEnd(
          exprStart,
          tokenCount,
          (t) => t.kind === "punct" && t.value === ";",
        );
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
          preview: summarizeExpression(
            source,
            tokens[exprStart]?.start ?? nameTok.end,
            lastTok.end,
          ),
          scopeId: secScope.id,
          children,
        };
        addBindingToScope(secScope, binding);
        allBindings.push(binding);
        topBindings.push(binding);
        scanExpressionRange(
          exprStart,
          exprEnd,
          secScope.id,
          children,
          extendExcludeSet(undefined, binding.token.start),
          true,
        );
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
  } else if (
    tokens[0]?.kind === "punct" &&
    tokens[0]?.value === "(" &&
    tryParseFunctionHeader(tokens, 0, tokenCount, source, 0)
  ) {
    queryKind = "function";
  } else if (tokens[0]?.kind === "keyword" && tokens[0]?.value === "each") {
    queryKind = "function";
  } else if (
    tokens.length > 0 &&
    (tokens[0]!.kind === "number" ||
      tokens[0]!.kind === "string" ||
      (tokens[0]!.kind === "keyword" &&
        (tokens[0]!.value === "true" ||
          tokens[0]!.value === "false" ||
          tokens[0]!.value === "null")))
  ) {
    queryKind = "value";
  }

  // Compute external references (identifiers not in any visible scope and not in M stdlib / keywords)
  const catalog = getMLibraryCatalog();
  const externalRefs = new Set<string>();
  for (const ref of identifierRefs) {
    const name = ref.token.value;
    if (M_KEYWORD_SET.has(name) || catalog.byName.has(name)) continue;
    if (resolveBindingInScope(scopes, ref.scopeId, name, ref.excludeBindingStarts)) continue;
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
  parseCache.set(cacheKey, analysis);
  return analysis;
}

function isBindingExcluded(tokenStart: number, exclude?: number | ReadonlySet<number>): boolean {
  if (exclude === undefined) return false;
  if (typeof exclude === "number") return tokenStart === exclude;
  return exclude.has(tokenStart);
}

export function resolveBindingInScope(
  scopes: readonly MScope[],
  scopeId: number,
  name: string,
  excludeBinding?: number | ReadonlySet<number>,
): MBinding | null {
  let curId: number | null = scopeId;
  while (curId !== null) {
    const scope: MScope | undefined = scopes[curId];
    if (!scope) break;
    const hit = scope.bindingsByName.get(name);
    if (hit && !isBindingExcluded(hit.token.start, excludeBinding)) {
      return hit;
    }
    curId = scope.parentId;
  }
  return null;
}

export function findInnermostScopeAtOffset(scopes: readonly MScope[], offset: number): MScope {
  let best = scopes[0]!;
  for (const s of scopes) {
    if (offset >= s.startOffset && offset <= s.endOffset) {
      if (s.endOffset - s.startOffset <= best.endOffset - best.startOffset) {
        best = s;
      }
    }
  }
  return best;
}

function findIdentifierRefAtOffset(
  refs: readonly MIdentifierRef[],
  offset: number,
): MIdentifierRef | undefined {
  let lo = 0;
  let hi = refs.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >>> 1;
    const ref = refs[mid]!;
    if (offset < ref.token.start) {
      hi = mid - 1;
    } else if (offset > ref.token.end) {
      lo = mid + 1;
    } else {
      return ref;
    }
  }
  return undefined;
}

function findIdentifierTokenAtOffset(
  tokens: readonly MToken[],
  offset: number,
): MToken | undefined {
  let lo = 0;
  let hi = tokens.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >>> 1;
    const tok = tokens[mid]!;
    if (offset < tok.start) {
      hi = mid - 1;
    } else if (offset > tok.end) {
      lo = mid + 1;
    } else {
      if (tok.kind === "identifier" || tok.kind === "quotedIdentifier") {
        return tok;
      }
      const left = mid > 0 ? tokens[mid - 1] : undefined;
      if (
        left &&
        offset === left.end &&
        (left.kind === "identifier" || left.kind === "quotedIdentifier")
      ) {
        return left;
      }
      const right = mid + 1 < tokens.length ? tokens[mid + 1] : undefined;
      if (
        right &&
        offset === right.start &&
        (right.kind === "identifier" || right.kind === "quotedIdentifier")
      ) {
        return right;
      }
      return undefined;
    }
  }
  return undefined;
}

/**
 * Resolves the local `MBinding` referenced or declared at 0-based UTF-16 `offset`
 * via binary search over `analysis.identifierRefs` + `findInnermostScopeAtOffset` + `resolveBindingInScope`.
 */
export function resolveIdentifierAtOffset(
  analysis: MDocumentAnalysis,
  offset: number,
  logicalName?: string,
): MBinding | null {
  const refAtPos = findIdentifierRefAtOffset(analysis.identifierRefs, offset);
  if (refAtPos && (logicalName === undefined || refAtPos.token.value === logicalName)) {
    return resolveBindingInScope(
      analysis.scopes,
      refAtPos.scopeId,
      refAtPos.token.value,
      refAtPos.excludeBindingStarts,
    );
  }
  const name = logicalName ?? findIdentifierTokenAtOffset(analysis.tokens, offset)?.value;
  if (!name) return null;
  const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
  return resolveBindingInScope(analysis.scopes, scope.id, name);
}

/** Collects all in-scope references to `binding` across `analysis.identifierRefs`. */
export function collectLocalBindingReferences(
  analysis: MDocumentAnalysis,
  binding: MBinding,
): MIdentifierRef[] {
  const out: MIdentifierRef[] = [];
  for (const ref of analysis.identifierRefs) {
    if (ref.token.value !== binding.name) continue;
    const resolved = resolveBindingInScope(
      analysis.scopes,
      ref.scopeId,
      binding.name,
      ref.excludeBindingStarts,
    );
    if (resolved?.token.start === binding.token.start) {
      out.push(ref);
    }
  }
  return out;
}

export function collectVisibleBindings(scopes: readonly MScope[], scopeId: number): MBinding[] {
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
