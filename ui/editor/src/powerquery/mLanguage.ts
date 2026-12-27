import * as monaco from "monaco-editor/editor/editor.api.js";
import { uiT, uiTPlural } from "../i18n.js";
import {
  M_CONTEXTUAL_KEYWORDS,
  M_INTRINSICS,
  M_INTRINSIC_MAP,
  M_KEYWORDS,
  M_KEYWORD_SET,
  M_PRIMITIVE_TYPES,
  decodeMEscapes,
  formatMFieldSelector,
  formatMIdentifier,
  getMIntrinsicSummary,
  getMLibraryCatalog,
  unquoteMIdentifier,
  type MConstantSymbol,
  type MFunctionSymbol,
} from "./mCatalog";
import { formatMDocument } from "./mFormat.js";
import {
  collectLocalBindingReferences,
  collectVisibleBindings,
  findActiveCallAtOffset,
  findInnermostScopeAtOffset,
  parseMDocument,
  resolveBindingInScope,
  resolveIdentifierAtOffset,
  type MDocumentAnalysis,
  type MOutlineItem,
  type MScope,
} from "./mParser.js";
import type { MDiagnostic } from "./pqDiagnosticsProvider.js";
import { loadTargetLabel, type PowerQueryItem, type PowerQueryPreviewColumn } from "./pqStore.js";

export const POWER_QUERY_LANGUAGE_ID = "powerquery";
export const POWER_QUERY_MARKER_OWNER = "xlide-pq";
const PQ_QUERY_URI_SCHEME = "xlide-pq";

export interface PowerQueryModelContext {
  readonly project: string;
  readonly queryName: string;
  readonly workbookQueries: readonly PowerQueryItem[];
}

export interface PowerQueryLanguageCallbacks {
  readonly resolveContext: (model: monaco.editor.ITextModel) => PowerQueryModelContext | null;
  readonly navigateToQuery?: (project: string, queryName: string) => void;
  readonly getColumnsForQuery?: (
    project: string,
    queryName: string,
  ) => readonly PowerQueryPreviewColumn[];
  readonly getEffectiveFormula?: (project: string, queryName: string) => string;
}

/**
 * Maps Table.* and Record.* functions to the exact 0-based argument indices that accept
 * existing column or field names (avoiding false suggestions in new-column or replace-value slots).
 */
const COLUMN_ARG_POSITIONS: Readonly<Record<string, readonly number[]>> = {
  "Table.SelectColumns": [1],
  "Table.RemoveColumns": [1],
  "Table.RenameColumns": [1],
  "Table.TransformColumnTypes": [1],
  "Table.TransformColumns": [1],
  "Table.Group": [1],
  "Table.Sort": [1],
  "Table.DuplicateColumn": [1],
  "Table.Pivot": [2, 3],
  "Table.Unpivot": [1],
  "Table.UnpivotOtherColumns": [1],
  "Table.ReorderColumns": [1],
  "Table.SplitColumn": [1],
  "Table.ExpandTableColumn": [1],
  "Table.ExpandRecordColumn": [1],
  "Table.Join": [1, 3],
  "Table.NestedJoin": [1, 3],
  "Table.Distinct": [1],
  "Table.Column": [1],
  "Table.ReplaceValue": [4],
  "Table.FillDown": [1],
  "Table.FillUp": [1],
  "Table.AddRankColumn": [2],
  "Table.CombineColumns": [1],
  "Table.CombineColumnsToRecord": [2],
  "Table.ExpandListColumn": [1],
  "Table.FuzzyJoin": [1, 3],
  "Table.FuzzyNestedJoin": [1, 3],
  "Table.AddFuzzyClusterColumn": [1],
  "Table.ReplaceErrorValues": [1],
  "Table.HasColumns": [1],
  "Table.AggregateTableColumn": [1],
  "Table.AddKey": [1],
  "Table.Partition": [1],
  "Record.Field": [1],
  "Record.FieldOrDefault": [1],
  "Record.HasFields": [1],
  "Record.RemoveFields": [1],
  "Record.RenameFields": [1],
  "Record.SelectFields": [1],
  "Record.TransformFields": [1],
  "Record.ReorderFields": [1],
};

export { formatMFieldSelector };

interface CachedParseData {
  readonly versionId: number;
  readonly analysis: MDocumentAnalysis;
}

interface CachedDiagData {
  readonly versionId: number;
  readonly diagnostics: MDiagnostic[];
}

const cachedParseByModel = new WeakMap<monaco.editor.ITextModel, CachedParseData>();
const cachedDiagByModel = new WeakMap<monaco.editor.ITextModel, CachedDiagData>();

let registered = false;
let languageCallbacks: PowerQueryLanguageCallbacks = {
  resolveContext: () => null,
};

export function setPowerQueryLanguageCallbacks(callbacks: PowerQueryLanguageCallbacks): void {
  languageCallbacks = callbacks;
}

/** Fast parse-only cache keyed strictly by model versionId (zero diagnostics or Levenshtein work). */
export function getModelMParse(model: monaco.editor.ITextModel): MDocumentAnalysis {
  const versionId = model.getVersionId();
  const cached = cachedParseByModel.get(model);
  if (cached && cached.versionId === versionId) {
    return cached.analysis;
  }
  const analysis = parseMDocument(model.getValue());
  cachedParseByModel.set(model, { versionId, analysis });
  return analysis;
}

/** Applies precomputed (upstream engine) Power Query diagnostics as Monaco markers and caches them for code actions. */
export function applyPowerQueryMarkers(
  model: monaco.editor.ITextModel,
  diagnostics: readonly MDiagnostic[],
): MDiagnostic[] {
  const list = [...diagnostics];
  cachedDiagByModel.set(model, {
    versionId: model.getVersionId(),
    diagnostics: list,
  });
  const markers: monaco.editor.IMarkerData[] = list.map((d) => ({
    code: d.code,
    source: "Power Query M",
    message: d.message,
    severity:
      d.severity === "error"
        ? monaco.MarkerSeverity.Error
        : d.severity === "warning"
          ? monaco.MarkerSeverity.Warning
          : monaco.MarkerSeverity.Info,
    startLineNumber: d.startLine,
    startColumn: d.startColumn,
    endLineNumber: d.endLine,
    endColumn: Math.max(d.endColumn, d.startLine === d.endLine ? d.startColumn + 1 : d.endColumn),
    ...(d.unnecessary ? { tags: [monaco.MarkerTag.Unnecessary] } : {}),
  }));
  monaco.editor.setModelMarkers(model, POWER_QUERY_MARKER_OWNER, markers);
  return list;
}

const M_LANGUAGE_CONFIGURATION: monaco.languages.LanguageConfiguration = {
  comments: {
    lineComment: "//",
    blockComment: ["/*", "*/"],
  },
  brackets: [
    ["(", ")"],
    ["[", "]"],
    ["{", "}"],
  ],
  autoClosingPairs: [
    { open: "(", close: ")" },
    { open: "[", close: "]" },
    { open: "{", close: "}" },
    { open: '"', close: '"', notIn: ["string"] },
    { open: "/*", close: " */", notIn: ["string"] },
  ],
  surroundingPairs: [
    { open: "(", close: ")" },
    { open: "[", close: "]" },
    { open: "{", close: "}" },
    { open: '"', close: '"' },
  ],
  indentationRules: {
    increaseIndentPattern: /^\s*(?:let|in)\b.*$|[[({]\s*(?:\/\/.*)?$/,
    decreaseIndentPattern: /^\s*(?:in\b|[\])}])/,
  },
  wordPattern:
    /#"(?:[^"]|"")*"|#[A-Za-z_][A-Za-z0-9_]*|[\p{L}_][\p{L}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{N}_]*)*/u,
};

function buildPowerQueryMonarch(): monaco.languages.IMonarchLanguage {
  const catalog = getMLibraryCatalog();
  const builtins = catalog.functions.map((f) => f.name);
  const constants = catalog.constants.map((c) => c.name);
  const namespaces = [...catalog.namespaces];

  return {
    defaultToken: "",
    tokenPostfix: ".pq",
    ignoreCase: false,
    keywords: [...M_KEYWORDS, ...M_CONTEXTUAL_KEYWORDS],
    types: [...M_PRIMITIVE_TYPES],
    builtins,
    constants,
    namespaces,
    intrinsics: M_INTRINSICS.map((i) => i.name),
    operators: [
      "=>",
      "??",
      "<>",
      "<=",
      ">=",
      "..",
      "...",
      "=",
      "<",
      ">",
      "+",
      "-",
      "*",
      "/",
      "&",
      "?",
      "@",
      "!",
    ],
    tokenizer: {
      root: [
        [/[ \t\r\n\u00A0]+/, ""],
        [/\/\/.*$/, "comment"],
        [/\/\*/, "comment", "@blockComment"],
        [/#"(?:[^"]|"")*"/, "variable"],
        [
          /#[A-Za-z_][A-Za-z0-9_]*/,
          {
            cases: {
              "@intrinsics": "keyword",
              "@default": "identifier",
            },
          },
        ],
        [/"/, "string", "@string"],
        [/0[xX][0-9a-fA-F]+/, "number.hex"],
        [/\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/, "number"],
        [/\.\d+(?:[eE][+-]?\d+)?/, "number"],
        [
          /[A-Za-z_\u00C0-\u024F\u0370-\u1FFF\u2C00-\uD7FF][A-Za-z0-9_\u00C0-\u024F\u0370-\u1FFF\u2C00-\uD7FF]*(?:\.[A-Za-z_\u00C0-\u024F\u0370-\u1FFF\u2C00-\uD7FF][A-Za-z0-9_\u00C0-\u024F\u0370-\u1FFF\u2C00-\uD7FF]*)*/,
          {
            cases: {
              "@keywords": "keyword",
              "@types": "type",
              "@builtins": "function",
              "@constants": "constant",
              "@namespaces": "type",
              "@default": "identifier",
            },
          },
        ],
        [/[()[\]{}]/, "@brackets"],
        [/[,;]/, "delimiter"],
        [/=>|\?\?|<>|<=|>=|\.\.\.|\.\.|[=<>+\-*/&?@!]/, "operator"],
      ],
      blockComment: [
        [/[^/*]+/, "comment"],
        [/\*\//, "comment", "@pop"],
        [/[/*]/, "comment"],
      ],
      string: [
        [/""/, "string.escape"],
        // Never cross closing quote when matching #(cr), #(lf), #(tab), #(000A), etc.
        [/#\([^)"]*\)/, "string.escape"],
        [/[^"#]+/, "string"],
        [/#/, "string"],
        [/"/, "string", "@pop"],
      ],
    },
  };
}

function functionHoverMarkdown(fn: MFunctionSymbol): string {
  const parts: string[] = [];
  parts.push(`\`\`\`powerquery\n${fn.signature}\n\`\`\``);
  parts.push(fn.summary);
  if (fn.params.length > 0) {
    const paramLines = fn.params.map((p) => {
      const opt = p.optional ? ` *(${uiT("ui.vbide.pq.lang.hoverOptional")})*` : "";
      const typeText = p.enumNamespace
        ? `${p.enumNamespace}.Type`
        : p.nullable && p.type !== "any"
          ? `nullable ${p.type}`
          : p.type;
      return `- \`${p.name}\`: \`${typeText}\`${opt}`;
    });
    parts.push(paramLines.join("\n"));
  }
  return parts.join("\n\n");
}

function constantHoverMarkdown(c: MConstantSymbol): string {
  return `\`\`\`powerquery\n${c.name} = ${c.value} /* ${c.typeName} */\n\`\`\`\n\n${c.summary}`;
}

const UNICODE_IDENT_CHAR_RE = /^[\p{L}\p{N}_]$/u;

function isIdentChar(ch: string | undefined): boolean {
  if (!ch) return false;
  const code = ch.charCodeAt(0);
  if (
    (code >= 65 && code <= 90) ||
    (code >= 97 && code <= 122) ||
    (code >= 48 && code <= 57) ||
    code === 95
  ) {
    return true;
  }
  if (code < 0x80 || code === 0xa0 || code === 0xfeff) return false;
  return UNICODE_IDENT_CHAR_RE.test(ch);
}

function tokenSpanAtPosition(
  model: monaco.editor.ITextModel,
  position: monaco.Position,
): { text: string; range: monaco.IRange } {
  const analysis = getModelMParse(model);
  const offset = model.getOffsetAt(position);
  const tokens = analysis.tokens;
  // Binary search tokens for an identifier, quotedIdentifier, or intrinsic spanning `offset`.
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
      if (
        tok.kind === "identifier" ||
        tok.kind === "quotedIdentifier" ||
        tok.kind === "intrinsic"
      ) {
        return {
          text: tok.text,
          range: {
            startLineNumber: tok.startLine,
            startColumn: tok.startColumn,
            endLineNumber: tok.endLine,
            endColumn: tok.endColumn,
          },
        };
      }
      // Cursor sits right at the boundary of a punct/operator adjacent to an identifier token.
      const left = mid > 0 ? tokens[mid - 1] : undefined;
      if (
        left &&
        offset === left.end &&
        (left.kind === "identifier" ||
          left.kind === "quotedIdentifier" ||
          left.kind === "intrinsic")
      ) {
        return {
          text: left.text,
          range: {
            startLineNumber: left.startLine,
            startColumn: left.startColumn,
            endLineNumber: left.endLine,
            endColumn: left.endColumn,
          },
        };
      }
      const right = mid + 1 < tokens.length ? tokens[mid + 1] : undefined;
      if (
        right &&
        offset === right.start &&
        (right.kind === "identifier" ||
          right.kind === "quotedIdentifier" ||
          right.kind === "intrinsic")
      ) {
        return {
          text: right.text,
          range: {
            startLineNumber: right.startLine,
            startColumn: right.startColumn,
            endLineNumber: right.endLine,
            endColumn: right.endColumn,
          },
        };
      }
      return {
        text: "",
        range: {
          startLineNumber: position.lineNumber,
          startColumn: position.column,
          endLineNumber: position.lineNumber,
          endColumn: position.column,
        },
      };
    }
  }
  return {
    text: "",
    range: {
      startLineNumber: position.lineNumber,
      startColumn: position.column,
      endLineNumber: position.lineNumber,
      endColumn: position.column,
    },
  };
}

function isTerminatedMString(text: string): boolean {
  if (text.length < 2 || !text.startsWith('"') || !text.endsWith('"')) return false;
  let trailingQuotes = 0;
  for (let i = text.length - 1; i >= 1; i--) {
    if (text[i] === '"') trailingQuotes++;
    else break;
  }
  return trailingQuotes % 2 === 1;
}

function getEnclosingTokenKind(
  analysis: MDocumentAnalysis,
  offset: number,
): "string" | "comment" | null {
  for (const tok of analysis.allTokens) {
    if (tok.start > offset) break;
    if (tok.kind === "comment") {
      if (tok.text.startsWith("//")) {
        if (offset > tok.start && offset <= tok.end) return "comment";
      } else {
        const closed = tok.text.length >= 4 && tok.text.endsWith("*/");
        if (offset > tok.start && (closed ? offset < tok.end : offset <= tok.end)) return "comment";
      }
    } else if (tok.kind === "string") {
      const closed = isTerminatedMString(tok.text);
      if (offset > tok.start && (closed ? offset < tok.end : offset <= tok.end)) return "string";
    } else if (offset > tok.start && offset < tok.end) {
      return null;
    }
  }
  return null;
}

function isInsideFieldSelector(analysis: MDocumentAnalysis, offset: number): boolean {
  for (const span of analysis.fieldSelectorSpans) {
    if (offset > span.start && offset < span.end) {
      return true;
    }
  }
  return false;
}

function unquoteMString(raw: string): string {
  if (raw.length >= 2 && raw.startsWith('"') && raw.endsWith('"')) {
    return decodeMEscapes(raw.slice(1, -1));
  }
  return raw;
}

/** Reads an M type label starting at `tokens[idx]`, unwrapping `type` and optional `nullable`. */
function readInferredTypeLabel(
  tokens: readonly MDocumentAnalysis["tokens"][number][],
  idx: number,
  endOffset: number,
): string {
  let cursor = idx;
  if (
    cursor < tokens.length &&
    tokens[cursor]!.start < endOffset &&
    tokens[cursor]!.value === "type"
  ) {
    cursor++;
  }
  if (cursor >= tokens.length || tokens[cursor]!.start >= endOffset) return "any";
  if (
    tokens[cursor]!.value === "nullable" &&
    cursor + 1 < tokens.length &&
    tokens[cursor + 1]!.start < endOffset
  ) {
    return `nullable ${tokens[cursor + 1]!.value}`;
  }
  return tokens[cursor]!.value || "any";
}

/** Statically infers column names (and types when declared) from M calls even before live preview runs. */
function inferStaticColumnsFromAnalysis(analysis: MDocumentAnalysis): PowerQueryPreviewColumn[] {
  const byLower = new Map<string, PowerQueryPreviewColumn>();
  const add = (name: string, typeName = "any"): void => {
    const clean = name.trim();
    if (!clean) return;
    const key = clean.toLowerCase();
    const existing = byLower.get(key);
    if (!existing || (existing.typeName === "any" && typeName !== "any")) {
      byLower.set(key, { name: existing?.name ?? clean, typeName, kind: typeName, nullable: true });
    }
  };

  const tokens = analysis.tokens;
  const tokIndexByStart = new Map<number, number>();
  for (let i = 0; i < tokens.length; i++) {
    tokIndexByStart.set(tokens[i]!.start, i);
  }

  for (const call of analysis.calls) {
    const fn = call.callee;
    if (fn === "#table") {
      const arg0 = call.argRanges[0];
      if (!arg0?.firstToken) continue;
      const startIdx = tokIndexByStart.get(arg0.firstToken.start);
      if (startIdx === undefined) continue;
      if (arg0.firstToken.kind === "punct" && arg0.firstToken.value === "{") {
        for (let i = startIdx + 1; i < tokens.length && tokens[i]!.start < arg0.end; i++) {
          const t = tokens[i]!;
          if (t.kind === "string") add(unquoteMString(t.text));
        }
      } else if (arg0.firstToken.kind === "keyword" && arg0.firstToken.value === "type") {
        for (let i = startIdx + 1; i + 2 < tokens.length && tokens[i]!.start < arg0.end; i++) {
          if (tokens[i + 1]?.kind === "operator" && tokens[i + 1]?.value === "=") {
            const colTok = tokens[i]!;
            if (colTok.kind === "identifier" || colTok.kind === "quotedIdentifier") {
              add(colTok.value, readInferredTypeLabel(tokens, i + 2, arg0.end));
            }
          }
        }
      }
    } else if (fn === "Table.AddColumn") {
      const nameTok = call.argRanges[1]?.firstToken;
      if (nameTok?.kind === "string") {
        const typeArg = call.argRanges[3];
        let typeLabel = "any";
        if (typeArg?.firstToken) {
          const typeIdx = tokIndexByStart.get(typeArg.firstToken.start);
          if (typeIdx !== undefined) {
            typeLabel = readInferredTypeLabel(tokens, typeIdx, typeArg.end);
          }
        }
        add(unquoteMString(nameTok.text), typeLabel);
      }
    } else if (fn === "Table.DuplicateColumn") {
      const srcTok = call.argRanges[1]?.firstToken;
      const dstTok = call.argRanges[2]?.firstToken;
      if (srcTok?.kind === "string") add(unquoteMString(srcTok.text));
      if (dstTok?.kind === "string") add(unquoteMString(dstTok.text));
    } else if (fn === "Table.TransformColumnTypes") {
      const arg1 = call.argRanges[1];
      if (!arg1?.firstToken) continue;
      const startIdx = tokIndexByStart.get(arg1.firstToken.start);
      if (startIdx === undefined) continue;
      for (let i = startIdx; i + 2 < tokens.length && tokens[i]!.start < arg1.end; i++) {
        if (
          tokens[i]!.kind === "string" &&
          tokens[i + 1]?.kind === "punct" &&
          tokens[i + 1]?.value === ","
        ) {
          const colName = unquoteMString(tokens[i]!.text);
          add(colName, readInferredTypeLabel(tokens, i + 2, arg1.end));
        }
      }
    } else if (fn === "Table.RenameColumns") {
      const arg1 = call.argRanges[1];
      if (!arg1?.firstToken) continue;
      const startIdx = tokIndexByStart.get(arg1.firstToken.start);
      if (startIdx === undefined) continue;
      for (let i = startIdx; i < tokens.length && tokens[i]!.start < arg1.end; i++) {
        if (tokens[i]!.kind === "string") add(unquoteMString(tokens[i]!.text));
      }
    } else if (fn === "Table.SelectColumns" || fn === "Table.ReorderColumns") {
      const arg1 = call.argRanges[1];
      if (!arg1?.firstToken) continue;
      const startIdx = tokIndexByStart.get(arg1.firstToken.start);
      if (startIdx === undefined) continue;
      for (let i = startIdx; i < tokens.length && tokens[i]!.start < arg1.end; i++) {
        if (tokens[i]!.kind === "string") add(unquoteMString(tokens[i]!.text));
      }
    } else if (fn === "Table.FromRecords") {
      const arg0 = call.argRanges[0];
      if (!arg0?.firstToken) continue;
      const startIdx = tokIndexByStart.get(arg0.firstToken.start);
      if (startIdx === undefined) continue;
      for (let i = startIdx; i + 1 < tokens.length && tokens[i]!.start < arg0.end; i++) {
        if (
          (tokens[i]!.kind === "identifier" || tokens[i]!.kind === "quotedIdentifier") &&
          tokens[i + 1]?.kind === "operator" &&
          tokens[i + 1]?.value === "="
        ) {
          add(tokens[i]!.value);
        }
      }
    }
  }

  return Array.from(byLower.values());
}

function collectSchemaColumnsForModel(
  ctx: PowerQueryModelContext | null,
  analysis: MDocumentAnalysis,
): { col: PowerQueryPreviewColumn; fromQuery: string }[] {
  const seen = new Set<string>();
  const out: { col: PowerQueryPreviewColumn; fromQuery: string }[] = [];

  if (ctx && languageCallbacks.getColumnsForQuery) {
    const addFrom = (queryName: string): void => {
      const cols = languageCallbacks.getColumnsForQuery?.(ctx.project, queryName) ?? [];
      for (const col of cols) {
        const k = col.name.toLowerCase();
        if (seen.has(k)) continue;
        seen.add(k);
        out.push({ col, fromQuery: queryName });
      }
    };

    // Current query's previewed/loaded columns first
    addFrom(ctx.queryName);

    // Then columns from any referenced upstream workbook queries
    const workbookNames = new Set(ctx.workbookQueries.map((q) => q.name));
    for (const ext of analysis.externalRefs) {
      if (workbookNames.has(ext) && ext !== ctx.queryName) {
        addFrom(ext);
      }
    }
  }

  // Merge statically inferred columns from the formula itself so new queries get completions immediately.
  const queryLabel = ctx?.queryName ?? "formula";
  for (const col of inferStaticColumnsFromAnalysis(analysis)) {
    const k = col.name.toLowerCase();
    if (seen.has(k)) continue;
    seen.add(k);
    out.push({ col, fromQuery: queryLabel });
  }

  return out;
}

function isInEachScope(analysis: MDocumentAnalysis, offset: number): boolean {
  let cur: number | null = findInnermostScopeAtOffset(analysis.scopes, offset).id;
  while (cur !== null) {
    const s: MScope | undefined = analysis.scopes[cur];
    if (!s) break;
    if (s.kind === "each") return true;
    cur = s.parentId;
  }
  return false;
}

/**
 * Checks whether the caret is currently typing a bracket field selector `[Col|]`
 * (and NOT a record literal `[A = 1, |]` or `Rec = [|]` or `type table [|]`).
 */
function matchFieldSelectorCompletion(
  analysis: MDocumentAnalysis,
  offset: number,
  linePrefix: string,
  lineSuffix: string,
): { partial: string; consumeCloseBracket: boolean } | null {
  const m = /\[(#"(?:[^"]|"")*|[^[\]=,"]*)$/.exec(linePrefix);
  if (!m) return null;
  const openBracketIdx = m.index;
  const beforeBracket = linePrefix.slice(0, openBracketIdx).trimEnd();

  // Never hijack `meta [`, `type [`, `type table [`
  if (/(?:^|\W)(?:meta|type|table)$/.test(beforeBracket)) {
    if (/(?:^|\W)(?:meta|type)$/.test(beforeBracket) || /\btype\s+table$/.test(beforeBracket)) {
      return null;
    }
  }

  // Outside an `each` scope, `[` is a field selector only when following a value-ending token
  // (`x[`, `#"Quoted Step"[`, `)[`, `][`, `}[`, `?[`).
  if (!isInEachScope(analysis, offset)) {
    if (beforeBracket.length === 0) return null;
    const lastCh = beforeBracket[beforeBracket.length - 1]!;
    const endsWithQuotedIdent = lastCh === '"' && /#"(?:[^"]|"")*"$/.test(beforeBracket);
    if (
      !endsWithQuotedIdent &&
      lastCh !== ")" &&
      lastCh !== "]" &&
      lastCh !== "}" &&
      lastCh !== "?" &&
      !isIdentChar(lastCh)
    ) {
      return null;
    }
    const trailingWord = endsWithQuotedIdent
      ? undefined
      : /([\p{L}_][\p{L}\p{N}_]*)$/u.exec(beforeBracket)?.[1];
    if (trailingWord && M_KEYWORD_SET.has(trailingWord) && trailingWord !== "each") {
      return null;
    }
  }

  const partial = m[1] ?? "";
  return {
    partial,
    consumeCloseBracket: lineSuffix.startsWith("]"),
  };
}

function isTypeContext(
  linePrefix: string,
  activeCall: ReturnType<typeof findActiveCallAtOffset>,
): boolean {
  if (/(?:^|\W)(?:as|is|type|nullable)\s+[A-Za-z0-9_.]*$/.test(linePrefix)) {
    return true;
  }
  if (
    activeCall &&
    activeCall.call.callee === "Table.TransformColumnTypes" &&
    activeCall.activeParam === 1
  ) {
    // Inside `{"Col", |}` type slot
    if (/,\s*[A-Za-z0-9_.]*$/.test(linePrefix)) {
      return true;
    }
  }
  return false;
}

/** Returns true when a `#"..."` prefix before the caret still has an unclosed quote. */
function isUnclosedQuotedIdentPrefix(prefix: string): boolean {
  if (!prefix.startsWith('#"')) return false;
  let i = 2;
  while (i < prefix.length) {
    if (prefix[i] === '"') {
      if (prefix[i + 1] === '"') {
        i += 2;
        continue;
      }
      return false;
    }
    i++;
  }
  return true;
}

const M_SNIPPETS: readonly {
  label: string;
  labelSuffixKey?: "ui.vbide.pq.snippet.suffixTable" | "ui.vbide.pq.snippet.suffixSnippet";
  detailKey: string;
  insertText: string;
}[] = [
  {
    label: "let ... in",
    detailKey: "ui.vbide.pq.snippet.letIn",
    insertText:
      "let\n    ${1:Source} = ${2:Excel.CurrentWorkbook()},\n    ${3:Result} = ${1:Source}\nin\n    ${3:Result}",
  },
  {
    label: "Excel.CurrentWorkbook",
    labelSuffixKey: "ui.vbide.pq.snippet.suffixTable",
    detailKey: "ui.vbide.pq.snippet.currentWorkbookTable",
    insertText: 'Excel.CurrentWorkbook(){[Name="${1:Table1}"]}[Content]',
  },
  {
    label: "try ... otherwise",
    detailKey: "ui.vbide.pq.snippet.tryOtherwise",
    insertText: "try ${1:expr} otherwise ${2:null}",
  },
  {
    label: "try ... catch",
    detailKey: "ui.vbide.pq.snippet.tryCatch",
    insertText: "try ${1:expr} catch (${2:e}) => ${3:e[Message]}",
  },
  {
    label: "if ... then ... else",
    detailKey: "ui.vbide.pq.snippet.ifThenElse",
    insertText: "if ${1:condition} then ${2:trueValue} else ${3:falseValue}",
  },
  {
    label: "Table.TransformColumnTypes",
    labelSuffixKey: "ui.vbide.pq.snippet.suffixSnippet",
    detailKey: "ui.vbide.pq.snippet.transformColumnTypes",
    insertText: 'Table.TransformColumnTypes(${1:Source}, {{"${2:Column}", ${3:type text}}})',
  },
  {
    label: "Table.AddColumn",
    labelSuffixKey: "ui.vbide.pq.snippet.suffixSnippet",
    detailKey: "ui.vbide.pq.snippet.addColumn",
    insertText: 'Table.AddColumn(${1:Source}, "${2:NewColumn}", each ${3:[Column]}, ${4:type any})',
  },
  {
    label: "Table.SelectRows",
    labelSuffixKey: "ui.vbide.pq.snippet.suffixSnippet",
    detailKey: "ui.vbide.pq.snippet.selectRows",
    insertText: "Table.SelectRows(${1:Source}, each ${2:[Column] <> null})",
  },
];

type LazyCompletionItem = monaco.languages.CompletionItem & {
  _xlideSymName?: string;
};

export function registerPowerQueryLanguage(): void {
  if (registered) return;
  registered = true;

  monaco.languages.register({
    id: POWER_QUERY_LANGUAGE_ID,
    extensions: [".pq", ".m"],
    aliases: ["Power Query M", "powerquery", "M"],
  });

  monaco.languages.setLanguageConfiguration(POWER_QUERY_LANGUAGE_ID, M_LANGUAGE_CONFIGURATION);
  monaco.languages.setMonarchTokensProvider(POWER_QUERY_LANGUAGE_ID, buildPowerQueryMonarch());

  // Handle cross-query Go to Definition clicks / F12 cleanly (NEVER on Ctrl+hover!).
  monaco.editor.registerEditorOpener({
    openCodeEditor(_source, resource) {
      if (resource.scheme !== PQ_QUERY_URI_SCHEME) return false;
      if (!languageCallbacks.navigateToQuery) return false;
      const params = new URLSearchParams(resource.query);
      const project = params.get("project");
      const queryName = params.get("query");
      if (project !== null && queryName !== null && queryName.length > 0) {
        languageCallbacks.navigateToQuery(project, queryName);
        return true;
      }
      return false;
    },
  });

  const catalog = getMLibraryCatalog();

  // Prebuild static completion templates once so provideCompletionItems avoids recreating 1,000+ objects from scratch.
  type StaticCompletionDetail =
    | { readonly detail?: string; readonly detailKey?: never }
    | { readonly detail?: never; readonly detailKey: string };

  type StaticCompletionTemplate = {
    readonly label: string | monaco.languages.CompletionItemLabel;
    readonly labelSuffixKey?: string;
    readonly lowerLabel: string;
    readonly lowerMember?: string;
    readonly kind: monaco.languages.CompletionItemKind;
    readonly insertText: string;
    readonly insertTextNoParen?: string;
    readonly insertTextRules?: monaco.languages.CompletionItemInsertTextRule;
    readonly nsName?: string;
    readonly nsCount?: number;
    readonly intrinsicName?: string;
    readonly documentation?: string;
    readonly sortText: string;
    readonly isType?: boolean;
    readonly _xlideSymName?: string;
  } & StaticCompletionDetail;

  const staticTemplates: StaticCompletionTemplate[] = [];
  for (const ns of catalog.namespaces) {
    const count = catalog.byNamespace.get(ns)?.length ?? 0;
    staticTemplates.push({
      label: ns,
      nsName: ns,
      nsCount: count,
      lowerLabel: ns.toLowerCase(),
      kind: catalog.enumsByNamespace.has(ns)
        ? monaco.languages.CompletionItemKind.Enum
        : monaco.languages.CompletionItemKind.Class,
      insertText: ns,
      sortText: `03_${ns}`,
    });
  }
  for (const fn of catalog.functions) {
    staticTemplates.push({
      label: { label: fn.name, description: fn.returnType },
      lowerLabel: fn.name.toLowerCase(),
      lowerMember: fn.member.toLowerCase(),
      kind: monaco.languages.CompletionItemKind.Function,
      insertText: fn.params.length === 0 ? `${fn.name}()` : `${fn.name}($0)`,
      insertTextNoParen: fn.name,
      insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
      detail: fn.signature,
      sortText: `04_${fn.name}`,
      _xlideSymName: fn.name,
    });
  }
  for (const c of catalog.constants) {
    staticTemplates.push({
      label: { label: c.name, description: c.kind === "enum" ? `${c.value}` : c.typeName },
      lowerLabel: c.name.toLowerCase(),
      lowerMember: c.member.toLowerCase(),
      kind:
        c.kind === "enum"
          ? monaco.languages.CompletionItemKind.EnumMember
          : c.kind === "type"
            ? monaco.languages.CompletionItemKind.TypeParameter
            : monaco.languages.CompletionItemKind.Constant,
      insertText: c.name,
      detail: `${c.name} = ${c.value}`,
      sortText: `05_${c.name}`,
      isType: c.kind === "type",
      _xlideSymName: c.name,
    });
  }
  for (const kw of M_KEYWORDS) {
    staticTemplates.push({
      label: kw,
      lowerLabel: kw.toLowerCase(),
      kind: monaco.languages.CompletionItemKind.Keyword,
      insertText: kw,
      sortText: `06_${kw}`,
    });
  }
  for (const t of M_PRIMITIVE_TYPES) {
    staticTemplates.push({
      label: t,
      lowerLabel: t.toLowerCase(),
      kind: monaco.languages.CompletionItemKind.TypeParameter,
      insertText: t,
      detailKey: "ui.vbide.pq.lang.primitiveType",
      sortText: `07_${t}`,
      isType: true,
    });
  }
  for (const intr of M_INTRINSICS) {
    staticTemplates.push({
      label: intr.name,
      lowerLabel: intr.name.toLowerCase(),
      kind: monaco.languages.CompletionItemKind.Keyword,
      insertText: intr.insertText,
      insertTextNoParen: intr.name,
      insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
      detail: intr.signature,
      intrinsicName: intr.name,
      sortText: `07_${intr.name}`,
    });
  }
  for (const snip of M_SNIPPETS) {
    staticTemplates.push({
      label: snip.label,
      ...(snip.labelSuffixKey ? { labelSuffixKey: snip.labelSuffixKey } : {}),
      lowerLabel: snip.label.toLowerCase(),
      kind: monaco.languages.CompletionItemKind.Snippet,
      insertText: snip.insertText,
      insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
      detailKey: snip.detailKey,
      sortText: `08_${snip.label}`,
    });
  }

  // 1. Completion Provider (parse-only fast path, filtered triggers, schema-aware & type-context completions)
  monaco.languages.registerCompletionItemProvider(POWER_QUERY_LANGUAGE_ID, {
    triggerCharacters: [".", "#", "(", ",", "[", '"'],
    provideCompletionItems(model, position, context) {
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      const enclosing = getEnclosingTokenKind(analysis, offset);
      if (enclosing === "comment") {
        return { suggestions: [] };
      }

      const fullLine = model.getLineContent(position.lineNumber);
      const linePrefix = fullLine.slice(0, position.column - 1);
      const lineSuffix = fullLine.slice(position.column - 1);
      const ctx = languageCallbacks.resolveContext(model);
      const isTriggerChar =
        context.triggerKind === monaco.languages.CompletionTriggerKind.TriggerCharacter;
      const trig = isTriggerChar ? context.triggerCharacter : undefined;
      const hasFollowingParen = /^\s*\(/.test(lineSuffix);

      // Inside a string literal: offer Schema-Aware Column Completions ONLY in column-name parameter slots!
      if (enclosing === "string") {
        const activeCall = findActiveCallAtOffset(analysis, offset);
        const colSlots = activeCall ? COLUMN_ARG_POSITIONS[activeCall.call.callee] : undefined;
        if (activeCall && colSlots && colSlots.includes(activeCall.activeParam)) {
          const schemaCols = collectSchemaColumnsForModel(ctx, analysis);
          if (schemaCols.length > 0) {
            const strPrefixMatch = /"([^"]*)$/.exec(linePrefix);
            const partial = strPrefixMatch ? strPrefixMatch[1]! : "";
            const strSuffixMatch = /^([^"]*)/.exec(lineSuffix);
            const suffixLen = strSuffixMatch ? strSuffixMatch[1]!.length : 0;
            const replaceRange: monaco.IRange = {
              startLineNumber: position.lineNumber,
              startColumn: position.column - partial.length,
              endLineNumber: position.lineNumber,
              endColumn: position.column + suffixLen,
            };
            const suggestions: monaco.languages.CompletionItem[] = schemaCols.map(
              ({ col, fromQuery }, idx) => ({
                label: { label: col.name, description: col.typeName },
                kind: monaco.languages.CompletionItemKind.Field,
                insertText: col.name.replace(/"/g, '""'),
                range: replaceRange,
                detail: col.nullable
                  ? uiT("ui.vbide.pq.lang.columnOfNullable", {
                      query: fromQuery,
                      type: col.typeName,
                    })
                  : uiT("ui.vbide.pq.lang.columnOf", { query: fromQuery, type: col.typeName }),
                sortText: `00_${String(idx).padStart(4, "0")}_${col.name}`,
              }),
            );
            return { suggestions };
          }
        }
        return { suggestions: [] };
      }

      if (trig === '"') {
        return { suggestions: [] };
      }

      const suggestions: LazyCompletionItem[] = [];

      // Case 0: Bracket field selector `[Col|]` -> Schema-Aware Column Completions with safe M quoting!
      const fieldSel = matchFieldSelectorCompletion(analysis, offset, linePrefix, lineSuffix);
      if (fieldSel) {
        const schemaCols = collectSchemaColumnsForModel(ctx, analysis);
        if (schemaCols.length > 0) {
          const tailMatch = isUnclosedQuotedIdentPrefix(fieldSel.partial)
            ? /^([^"]*"?)/.exec(lineSuffix)
            : /^([^[\]=,"]*)/.exec(lineSuffix);
          const tailLen = tailMatch ? tailMatch[1]!.length : 0;
          const replaceRange: monaco.IRange = {
            startLineNumber: position.lineNumber,
            startColumn: position.column - fieldSel.partial.length,
            endLineNumber: position.lineNumber,
            endColumn: position.column + tailLen,
          };
          for (let idx = 0; idx < schemaCols.length; idx++) {
            const { col, fromQuery } = schemaCols[idx]!;
            const formatted = formatMFieldSelector(col.name);
            suggestions.push({
              label: { label: col.name, description: col.typeName },
              kind: monaco.languages.CompletionItemKind.Field,
              insertText: formatted,
              filterText: `${col.name} ${formatted}`,
              range: replaceRange,
              detail: col.nullable
                ? uiT("ui.vbide.pq.lang.columnOfNullable", {
                    query: fromQuery,
                    type: col.typeName,
                  })
                : uiT("ui.vbide.pq.lang.columnOf", { query: fromQuery, type: col.typeName }),
              sortText: `00_${String(idx).padStart(4, "0")}_${col.name}`,
            });
          }
          return { suggestions };
        }
      }
      if (trig === "[") {
        return { suggestions: [] };
      }

      // Compute trailing word tail (Unicode-aware) so mid-word completions replace cleanly without leaving tail characters.
      const tailWordMatch = /^[\p{L}\p{N}_]*/u.exec(lineSuffix);
      const tailWordLen = tailWordMatch ? tailWordMatch[0]!.length : 0;

      // Case A: After `Namespace.` (anchored so `Foo.Table.` does not trigger `Table.*`)
      const nsDotMatch = /(?:^|[^\p{L}\p{N}_.])([\p{L}_][\p{L}\p{N}_]*)\.([\p{L}\p{N}_]*)$/u.exec(
        linePrefix,
      );
      if (nsDotMatch) {
        const ns = nsDotMatch[1]!;
        const partialMember = nsDotMatch[2] ?? "";
        const members = catalog.byNamespace.get(ns);
        if (members && members.length > 0) {
          const replaceRange: monaco.IRange = {
            startLineNumber: position.lineNumber,
            startColumn: position.column - partialMember.length,
            endLineNumber: position.lineNumber,
            endColumn: position.column + tailWordLen,
          };
          for (const sym of members) {
            if (sym.kind === "function") {
              suggestions.push({
                label: {
                  label: sym.member,
                  detail: `(${sym.params.map((p) => p.name).join(", ")})`,
                  description: sym.returnType,
                },
                kind: monaco.languages.CompletionItemKind.Function,
                insertText: hasFollowingParen
                  ? sym.member
                  : sym.params.length === 0
                    ? `${sym.member}()`
                    : `${sym.member}($0)`,
                ...(hasFollowingParen
                  ? {}
                  : {
                      insertTextRules:
                        monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                    }),
                range: replaceRange,
                detail: sym.signature,
                sortText: `1_${sym.member}`,
                _xlideSymName: sym.name,
              });
            } else {
              suggestions.push({
                label: {
                  label: sym.member,
                  description: sym.kind === "enum" ? `${sym.value}` : sym.typeName,
                },
                kind:
                  sym.kind === "enum"
                    ? monaco.languages.CompletionItemKind.EnumMember
                    : sym.kind === "type"
                      ? monaco.languages.CompletionItemKind.TypeParameter
                      : monaco.languages.CompletionItemKind.Constant,
                insertText: sym.member,
                range: replaceRange,
                detail: `${sym.name} = ${sym.value}`,
                sortText: `1_${sym.member}`,
                _xlideSymName: sym.name,
              });
            }
          }
          return { suggestions };
        }
      }
      if (trig === ".") {
        return { suggestions: [] };
      }

      // Compute default word replacement range (supports arbitrary chars in #"Sales (2026)" without eating unrelated suffix!)
      const quotedMatch = /(#"(?:[^"]|"")*)$/.exec(linePrefix);
      const unclosedQuoted = quotedMatch ? isUnclosedQuotedIdentPrefix(quotedMatch[1]!) : false;
      const wordMatch =
        (unclosedQuoted ? quotedMatch : null) ??
        /(#[A-Za-z_]*|[\p{L}_][\p{L}\p{N}_]*(?:\.[\p{L}\p{N}_]*)*)$/u.exec(linePrefix);
      const typed = wordMatch ? wordMatch[1]! : "";

      let endCol = position.column + tailWordLen;
      if (unclosedQuoted) {
        // Consume any trailing characters up to and including Monaco's auto-closed `"`
        const qTail = /^[^"]*"?/.exec(lineSuffix);
        endCol = position.column + (qTail ? qTail[0]!.length : 0);
      }

      const defaultRange: monaco.IRange = {
        startLineNumber: position.lineNumber,
        startColumn: position.column - typed.length,
        endLineNumber: position.lineNumber,
        endColumn: endCol,
      };

      // Case B: After `#` -> offer # intrinsics
      if (typed.startsWith("#") && !typed.startsWith('#"')) {
        for (const intr of M_INTRINSICS) {
          suggestions.push({
            label: intr.name,
            kind: monaco.languages.CompletionItemKind.Keyword,
            insertText: hasFollowingParen ? intr.name : intr.insertText,
            ...(hasFollowingParen
              ? {}
              : { insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet }),
            range: defaultRange,
            detail: intr.signature,
            documentation: getMIntrinsicSummary(intr.name),
            sortText: `0_${intr.name}`,
          });
        }
        return { suggestions };
      }
      if (trig === "#") {
        return { suggestions: [] };
      }

      // Case C: Context-aware Enum parameter completion (also gates `,` and `(` triggers!)
      const activeCall = findActiveCallAtOffset(analysis, offset);
      const inTypeCtx = isTypeContext(linePrefix, activeCall);
      let addedEnumSuggestions = false;
      if (activeCall) {
        const libFn = catalog.byName.get(activeCall.call.callee);
        if (libFn?.kind === "function") {
          const activeP = libFn.params[activeCall.activeParam];
          if (activeP?.enumNamespace) {
            const enumMembers = catalog.enumsByNamespace.get(activeP.enumNamespace);
            if (enumMembers) {
              for (const em of enumMembers) {
                suggestions.push({
                  label: { label: em.name, description: `${em.value} (${activeP.name})` },
                  kind: monaco.languages.CompletionItemKind.EnumMember,
                  insertText: em.name,
                  range: defaultRange,
                  detail: `${em.name} = ${em.value}`,
                  sortText: `00_${em.name}`,
                  preselect: suggestions.length === 0,
                  _xlideSymName: em.name,
                });
              }
              addedEnumSuggestions = enumMembers.length > 0;
            }
          }
        }
      }

      // Typing `,` or `(` should NEVER dump 1,000+ general completions (only enum params or type-slot types).
      if (trig === "," || trig === "(") {
        if (addedEnumSuggestions) {
          return { suggestions };
        }
        if (inTypeCtx) {
          for (const tmpl of staticTemplates) {
            if (!tmpl.isType) continue;
            suggestions.push({
              label: tmpl.label,
              kind: tmpl.kind,
              insertText: tmpl.insertText,
              range: defaultRange,
              ...(tmpl.detail ? { detail: tmpl.detail } : {}),
              sortText: `00_${typeof tmpl.label === "string" ? tmpl.label : tmpl.label.label}`,
              ...(tmpl._xlideSymName ? { _xlideSymName: tmpl._xlideSymName } : {}),
            });
          }
          return { suggestions };
        }
        return { suggestions: [] };
      }

      // Case D: In-scope `let` steps and function parameters
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const visible = collectVisibleBindings(analysis.scopes, scope.id);
      for (const b of visible) {
        const insert = formatMIdentifier(b.name);
        suggestions.push({
          label: { label: b.name, description: b.detail || b.kind },
          kind:
            b.kind === "param"
              ? monaco.languages.CompletionItemKind.Variable
              : monaco.languages.CompletionItemKind.Field,
          insertText: insert,
          filterText: `${b.name} ${insert}`,
          range: defaultRange,
          detail:
            b.kind === "param"
              ? uiT("ui.vbide.pq.lang.paramDetail", { preview: b.preview })
              : b.detail
                ? uiT("ui.vbide.pq.lang.stepDetailTyped", { name: b.rawName, type: b.detail })
                : uiT("ui.vbide.pq.lang.stepDetail", { name: b.rawName }),
          ...(b.preview
            ? { documentation: { value: `\`\`\`powerquery\n${b.preview}\n\`\`\`` } }
            : {}),
          sortText: `01_${b.name}`,
        });
      }

      // Case E: Other Power Queries in the same Excel workbook
      if (ctx) {
        for (const q of ctx.workbookQueries) {
          if (q.name === ctx.queryName) continue;
          const insert = formatMIdentifier(q.name);
          const load = loadTargetLabel(q.connection);
          suggestions.push({
            label: {
              label: q.name,
              description: uiT("ui.vbide.pq.lang.queryLoadDesc", { load }),
            },
            kind: monaco.languages.CompletionItemKind.Module,
            insertText: insert,
            filterText: `${q.name} ${insert}`,
            range: defaultRange,
            detail: uiT("ui.vbide.pq.lang.workbookQueryIn", { project: ctx.project }),
            sortText: `02_${q.name}`,
          });
        }
      }

      // Cases F-H: Prebuilt namespaces, functions, constants, keywords, primitive types, intrinsics, snippets
      if (!unclosedQuoted) {
        const word = model.getWordUntilPosition(position);
        const wordLower = word.word.length > 0 ? word.word.toLowerCase() : "";
        for (const tmpl of staticTemplates) {
          if (
            wordLower.length > 0 &&
            !tmpl.lowerLabel.startsWith(wordLower) &&
            !(tmpl.lowerMember !== undefined && tmpl.lowerMember.startsWith(wordLower))
          ) {
            continue;
          }
          const useNoParen = hasFollowingParen && tmpl.insertTextNoParen !== undefined;
          const resolvedLabel =
            tmpl.nsName !== undefined
              ? {
                  label: tmpl.nsName,
                  description: uiT("ui.vbide.pq.lang.namespaceMembers", {
                    count: tmpl.nsCount ?? 0,
                  }),
                }
              : tmpl.labelSuffixKey !== undefined && typeof tmpl.label === "string"
                ? `${tmpl.label} (${uiT(tmpl.labelSuffixKey)})`
                : tmpl.label;
          const item: LazyCompletionItem = {
            label: resolvedLabel,
            kind: tmpl.kind,
            insertText: useNoParen ? tmpl.insertTextNoParen! : tmpl.insertText,
            range: defaultRange,
            sortText: inTypeCtx && tmpl.isType ? `00_${tmpl.sortText}` : tmpl.sortText,
          };
          if (!useNoParen && tmpl.insertTextRules !== undefined) {
            item.insertTextRules = tmpl.insertTextRules;
          }
          if (tmpl.nsName !== undefined) {
            item.detail = uiT("ui.vbide.pq.lang.namespaceDetail", { ns: tmpl.nsName });
            item.documentation = getMLibraryCatalog().namespaceDescription(tmpl.nsName);
          } else if (tmpl.detailKey !== undefined) {
            item.detail = uiT(tmpl.detailKey);
          } else if (tmpl.detail !== undefined) {
            item.detail = tmpl.detail;
          }
          if (tmpl.intrinsicName !== undefined) {
            item.documentation = getMIntrinsicSummary(tmpl.intrinsicName);
          } else if (tmpl.documentation !== undefined) {
            item.documentation = tmpl.documentation;
          }
          if (tmpl._xlideSymName !== undefined) item._xlideSymName = tmpl._xlideSymName;
          suggestions.push(item);
        }
      }

      return { suggestions };
    },
    resolveCompletionItem(item) {
      const symName = (item as LazyCompletionItem)._xlideSymName;
      if (symName) {
        const sym = getMLibraryCatalog().byName.get(symName);
        if (sym) {
          item.documentation = {
            value:
              sym.kind === "function" ? functionHoverMarkdown(sym) : constantHoverMarkdown(sym),
          };
        }
      }
      return item;
    },
  });

  // 2. Signature Help Provider (Parameter Hints)
  monaco.languages.registerSignatureHelpProvider(POWER_QUERY_LANGUAGE_ID, {
    signatureHelpTriggerCharacters: ["(", ","],
    signatureHelpRetriggerCharacters: [","],
    provideSignatureHelp(model, position) {
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      const active = findActiveCallAtOffset(analysis, offset);
      if (!active) return null;

      const callee = active.call.callee;

      // Local user-defined function first (if it shadows a stdlib name)
      const local = resolveBindingInScope(
        analysis.scopes,
        active.call.scopeId,
        callee,
        active.call.excludeBindingStarts,
      );
      if (local) {
        const paramBindings = local.children.filter((c) => c.kind === "param");
        if (paramBindings.length > 0 || local.operation === "function") {
          const sig = `${local.rawName}(${paramBindings.map((p) => p.preview).join(", ")})`;
          return {
            value: {
              signatures: [
                {
                  label: sig,
                  parameters: paramBindings.map((p) => ({ label: p.preview })),
                },
              ],
              activeSignature: 0,
              activeParameter: active.activeParam,
            },
            dispose() {},
          };
        }
      }

      const liveCatalog = getMLibraryCatalog();
      const lib = liveCatalog.byName.get(callee);
      if (lib?.kind === "function") {
        const parameters: monaco.languages.ParameterInformation[] = lib.params.map((p) => {
          const opt = p.optional ? "optional " : "";
          const nul = p.nullable && p.type !== "any" ? "nullable " : "";
          const typeStr = p.enumNamespace ? `${p.enumNamespace}.Type` : p.type;
          const enumHint = p.enumNamespace
            ? uiT("ui.vbide.pq.lang.allowedValues", {
                values: (liveCatalog.enumsByNamespace.get(p.enumNamespace) ?? [])
                  .map((e) => `\`${e.name}\``)
                  .join(", "),
              })
            : undefined;
          return {
            label: `${opt}${p.name} as ${nul}${typeStr}`,
            ...(enumHint ? { documentation: { value: enumHint } } : {}),
          };
        });
        return {
          value: {
            signatures: [
              {
                label: lib.signature,
                documentation: { value: lib.summary },
                parameters,
              },
            ],
            activeSignature: 0,
            activeParameter: active.activeParam,
          },
          dispose() {},
        };
      }

      const intr = M_INTRINSIC_MAP.get(callee);
      if (intr && intr.callable) {
        const paramSection = /\(([^)]*)\)/.exec(intr.signature)?.[1] ?? "";
        const params = paramSection
          ? paramSection.split(",").map((p) => ({ label: p.trim() }))
          : [];
        return {
          value: {
            signatures: [
              {
                label: intr.signature,
                documentation: getMIntrinsicSummary(intr.name),
                parameters: params,
              },
            ],
            activeSignature: 0,
            activeParameter: active.activeParam,
          },
          dispose() {},
        };
      }

      const ctx = languageCallbacks.resolveContext(model);
      const targetQuery = ctx?.workbookQueries.find((q) => q.name === callee);
      if (ctx && targetQuery) {
        const effectiveFormula =
          languageCallbacks.getEffectiveFormula?.(ctx.project, targetQuery.name) ||
          targetQuery.formula;
        const qAnalysis = parseMDocument(effectiveFormula);
        const paramBindings = qAnalysis.topBindings.filter((b) => b.kind === "param");
        if (paramBindings.length > 0 || qAnalysis.queryKind === "function") {
          const sig = `${formatMIdentifier(targetQuery.name)}(${paramBindings.map((p) => p.preview).join(", ")})`;
          return {
            value: {
              signatures: [
                {
                  label: sig,
                  documentation:
                    targetQuery.description ||
                    uiT("ui.vbide.pq.lang.workbookFunctionIn", { project: ctx.project }),
                  parameters: paramBindings.map((p) => ({ label: p.preview })),
                },
              ],
              activeSignature: 0,
              activeParameter: active.activeParam,
            },
            dispose() {},
          };
        }
      }

      return null;
    },
  });

  // 3. Hover Provider (Quick Info)
  monaco.languages.registerHoverProvider(POWER_QUERY_LANGUAGE_ID, {
    provideHover(model, position) {
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      if (getEnclosingTokenKind(analysis, offset) !== null) return null;

      const ctx = languageCallbacks.resolveContext(model);

      // Inside a `[Column]` or `[#"Total (USD)"]` field selector: show cached/inferred column schema info
      if (isInsideFieldSelector(analysis, offset)) {
        // Pick the innermost enclosing fieldSelectorSpan so quoted columns containing `[` or `]` work.
        let enclosing: { readonly start: number; readonly end: number } | null = null;
        for (const span of analysis.fieldSelectorSpans) {
          if (offset >= span.start && offset <= span.end) {
            if (!enclosing || span.end - span.start < enclosing.end - enclosing.start) {
              enclosing = span;
            }
          }
        }
        if (enclosing && enclosing.end > enclosing.start + 1) {
          const rawInside = analysis.source.slice(enclosing.start + 1, enclosing.end - 1).trim();
          const colName = unquoteMIdentifier(rawInside);
          const schemaCols = collectSchemaColumnsForModel(ctx, analysis);
          const hit = schemaCols.find((c) => c.col.name === colName);
          if (hit) {
            const startPos = model.getPositionAt(enclosing.start);
            const endPos = model.getPositionAt(enclosing.end);
            const colHeader = hit.col.nullable
              ? uiT("ui.vbide.pq.lang.hoverColumnHeaderNullable", {
                  column: formatMFieldSelector(hit.col.name),
                  type: hit.col.typeName,
                })
              : uiT("ui.vbide.pq.lang.hoverColumnHeader", {
                  column: formatMFieldSelector(hit.col.name),
                  type: hit.col.typeName,
                });
            const discovered = uiT("ui.vbide.pq.lang.hoverDiscoveredFrom", {
              query: hit.fromQuery,
            });
            return {
              range: {
                startLineNumber: startPos.lineNumber,
                startColumn: startPos.column,
                endLineNumber: endPos.lineNumber,
                endColumn: endPos.column,
              },
              contents: [{ value: `${colHeader}\n\n${discovered}` }],
            };
          }
        }
        return null;
      }

      const { text, range } = tokenSpanAtPosition(model, position);
      if (!text) return null;

      // Intrinsic (#date, #table, #shared, ...)
      const intr = M_INTRINSIC_MAP.get(text);
      if (intr) {
        return {
          range,
          contents: [
            {
              value: `\`\`\`powerquery\n${intr.signature}\n\`\`\`\n\n${getMIntrinsicSummary(intr.name)}`,
            },
          ],
        };
      }

      // Check in-scope local `let` step / parameter / record field BEFORE namespace hover!
      const logicalName = unquoteMIdentifier(text);
      const binding = resolveIdentifierAtOffset(analysis, offset, logicalName);
      if (binding) {
        if (binding.kind === "field") {
          return {
            range,
            contents: [
              {
                value: uiT("ui.vbide.pq.lang.hoverRecordField", {
                  name: binding.rawName,
                  line: binding.startLine,
                }),
              },
            ],
          };
        }
        const roleLabel =
          binding.kind === "param"
            ? uiT("ui.vbide.pq.lang.roleParam")
            : binding.kind === "shared"
              ? uiT("ui.vbide.pq.lang.roleShared")
              : uiT("ui.vbide.pq.lang.roleStep");
        const heading = binding.detail
          ? uiT("ui.vbide.pq.lang.hoverBindingTyped", {
              role: roleLabel,
              name: binding.rawName,
              type: binding.detail,
              line: binding.startLine,
            })
          : uiT("ui.vbide.pq.lang.hoverBinding", {
              role: roleLabel,
              name: binding.rawName,
              line: binding.startLine,
            });
        return {
          range,
          contents: [
            {
              value: `${heading}\n\n\`\`\`powerquery\n${binding.preview}\n\`\`\``,
            },
          ],
        };
      }

      // Standard library symbol (functions, enums, types, constants)
      const liveCatalog = getMLibraryCatalog();
      const lib = liveCatalog.byName.get(text);
      if (lib) {
        return {
          range,
          contents: [
            {
              value:
                lib.kind === "function" ? functionHoverMarkdown(lib) : constantHoverMarkdown(lib),
            },
          ],
        };
      }

      // Namespace hover (`Table`, `JoinKind`, `Excel`, ...)
      const nsMembers = liveCatalog.byNamespace.get(text);
      if (nsMembers && nsMembers.length > 0) {
        const nsHeader = uiTPlural(
          "ui.vbide.pq.lang.hoverNamespaceOne",
          "ui.vbide.pq.lang.hoverNamespaceMany",
          nsMembers.length,
          { name: text },
        );
        return {
          range,
          contents: [
            {
              value: `${nsHeader}\n\n${liveCatalog.namespaceDescription(text)}`,
            },
          ],
        };
      }

      // Workbook query reference (reflects live draft formula if edited)
      const targetQuery = ctx?.workbookQueries.find((q) => q.name === logicalName);
      if (ctx && targetQuery) {
        const effectiveFormula =
          languageCallbacks.getEffectiveFormula?.(ctx.project, targetQuery.name) ||
          targetQuery.formula;
        const load = loadTargetLabel(targetQuery.connection);
        const lines: string[] = [
          uiT("ui.vbide.pq.lang.hoverWorkbookQuery", {
            name: targetQuery.name,
            project: ctx.project,
          }),
          uiT("ui.vbide.pq.lang.hoverLoadTarget", { load }),
        ];
        if (targetQuery.description) lines.push(targetQuery.description);
        lines.push(`\`\`\`powerquery\n${effectiveFormula.slice(0, 320)}\n\`\`\``);
        return {
          range,
          contents: [{ value: lines.join("\n\n") }],
        };
      }

      return null;
    },
  });

  // 4. Go to Definition Provider (pure Location return; cross-query jumps happen in registerEditorOpener on click/F12!)
  monaco.languages.registerDefinitionProvider(POWER_QUERY_LANGUAGE_ID, {
    provideDefinition(model, position) {
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      if (
        getEnclosingTokenKind(analysis, offset) !== null ||
        isInsideFieldSelector(analysis, offset)
      ) {
        return null;
      }

      const { text } = tokenSpanAtPosition(model, position);
      if (!text) return null;

      const logicalName = unquoteMIdentifier(text);
      const binding = resolveIdentifierAtOffset(analysis, offset, logicalName);
      if (binding) {
        return {
          uri: model.uri,
          range: {
            startLineNumber: binding.token.startLine,
            startColumn: binding.token.startColumn,
            endLineNumber: binding.token.endLine,
            endColumn: binding.token.endColumn,
          },
        };
      }

      const ctx = languageCallbacks.resolveContext(model);
      const targetQuery = ctx?.workbookQueries.find((q) => q.name === logicalName);
      if (ctx && targetQuery) {
        return {
          uri: monaco.Uri.from({
            scheme: PQ_QUERY_URI_SCHEME,
            authority: "query",
            path: "/open",
            query: new URLSearchParams({
              project: ctx.project,
              query: targetQuery.name,
            }).toString(),
          }),
          range: {
            startLineNumber: 1,
            startColumn: 1,
            endLineNumber: 1,
            endColumn: 1,
          },
        };
      }

      return null;
    },
  });

  // 5. Rename Provider (safely renames `let` steps and function parameters, rejecting duplicate sibling collisions)
  monaco.languages.registerRenameProvider(POWER_QUERY_LANGUAGE_ID, {
    resolveRenameLocation(model, position) {
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      const { text, range } = tokenSpanAtPosition(model, position);
      if (
        getEnclosingTokenKind(analysis, offset) !== null ||
        isInsideFieldSelector(analysis, offset)
      ) {
        return {
          range,
          text,
          rejectReason: uiT("ui.vbide.pq.lang.renameInLiteral"),
        };
      }

      const logicalName = unquoteMIdentifier(text);
      const binding = resolveIdentifierAtOffset(analysis, offset, logicalName);
      if (!binding || binding.kind === "field" || binding.name === "_") {
        return {
          range,
          text: logicalName,
          rejectReason: uiT("ui.vbide.pq.lang.renameLocalOnly"),
        };
      }
      return { range, text: binding.name };
    },
    provideRenameEdits(model, position, newName) {
      const trimmed = unquoteMIdentifier(newName.trim()).trim();
      if (!trimmed) {
        return { edits: [], rejectReason: uiT("ui.vbide.pq.lang.renameEmpty") };
      }
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      if (
        getEnclosingTokenKind(analysis, offset) !== null ||
        isInsideFieldSelector(analysis, offset)
      ) {
        return null;
      }

      const { text } = tokenSpanAtPosition(model, position);
      const logicalName = unquoteMIdentifier(text);
      const binding = resolveIdentifierAtOffset(analysis, offset, logicalName);
      if (!binding || binding.kind === "field" || binding.name === "_") return null;

      // Prevent silent duplicate step/parameter collisions in the same scope,
      // and prevent shadowing capture where a reference sits inside a child scope that already binds `trimmed`.
      const declScope = analysis.scopes[binding.scopeId];
      if (trimmed !== binding.name && declScope?.bindingsByName.has(trimmed)) {
        return {
          edits: [],
          rejectReason: uiT(
            binding.kind === "param"
              ? "ui.vbide.pq.lang.renameDuplicateParam"
              : "ui.vbide.pq.lang.renameDuplicateStep",
            { name: trimmed },
          ),
        };
      }
      const localRefs = collectLocalBindingReferences(analysis, binding);
      if (trimmed !== binding.name) {
        const isStrictDescendantScope = (candidateId: number, ancestorId: number): boolean => {
          let cur = analysis.scopes[candidateId]?.parentId ?? null;
          while (cur !== null) {
            if (cur === ancestorId) return true;
            cur = analysis.scopes[cur]?.parentId ?? null;
          }
          return false;
        };
        for (const ref of localRefs) {
          const capturedBy = resolveBindingInScope(
            analysis.scopes,
            ref.scopeId,
            trimmed,
            ref.excludeBindingStarts,
          );
          if (capturedBy && isStrictDescendantScope(capturedBy.scopeId, binding.scopeId)) {
            return {
              edits: [],
              rejectReason: uiT("ui.vbide.pq.lang.renameShadowed", {
                name: trimmed,
                line: capturedBy.token.startLine,
              }),
            };
          }
        }
      }

      const formatted = formatMIdentifier(trimmed);
      const edits: monaco.languages.IWorkspaceTextEdit[] = [
        {
          resource: model.uri,
          versionId: model.getVersionId(),
          textEdit: {
            range: {
              startLineNumber: binding.token.startLine,
              startColumn: binding.token.startColumn,
              endLineNumber: binding.token.endLine,
              endColumn: binding.token.endColumn,
            },
            text: formatted,
          },
        },
      ];

      for (const ref of localRefs) {
        edits.push({
          resource: model.uri,
          versionId: model.getVersionId(),
          textEdit: {
            range: {
              startLineNumber: ref.token.startLine,
              startColumn: ref.token.startColumn,
              endLineNumber: ref.token.endLine,
              endColumn: ref.token.endColumn,
            },
            text: formatted,
          },
        });
      }

      return { edits };
    },
  });

  // 6. Document Formatting Provider (preserves the model's line endings)
  monaco.languages.registerDocumentFormattingEditProvider(POWER_QUERY_LANGUAGE_ID, {
    provideDocumentFormattingEdits(model, options) {
      const indent = options.insertSpaces ? " ".repeat(options.tabSize) : "\t";
      const original = model.getValue();
      const formatted = formatMDocument(original, indent, model.getEOL());
      if (formatted === original) return [];
      return [
        {
          range: model.getFullModelRange(),
          text: formatted,
        },
      ];
    },
  });

  // 7. Quick-Fix Code Actions Provider (column-scoped overlap, exact fixRange, linked diagnostics)
  monaco.languages.registerCodeActionProvider(POWER_QUERY_LANGUAGE_ID, {
    provideCodeActions(model, range, context) {
      // Read only cached upstream engine diagnostics matching the current model version;
      // never fall back to running a local analyzer on a cache miss.
      const cached = cachedDiagByModel.get(model);
      const diagnostics =
        cached && cached.versionId === model.getVersionId() ? cached.diagnostics : [];
      const actions: monaco.languages.CodeAction[] = [];

      for (const d of diagnostics) {
        if (d.fixTitle === undefined || d.fixReplacement === undefined) continue;
        const overlaps =
          (d.endLine > range.startLineNumber ||
            (d.endLine === range.startLineNumber && d.endColumn >= range.startColumn)) &&
          (d.startLine < range.endLineNumber ||
            (d.startLine === range.endLineNumber && d.startColumn <= range.endColumn));
        if (!overlaps) continue;
        const target = d.fixRange ?? {
          startLine: d.startLine,
          startColumn: d.startColumn,
          endLine: d.endLine,
          endColumn: d.endColumn,
        };
        const matchingMarkers = context.markers.filter(
          (m) =>
            m.source === "Power Query M" &&
            m.code === d.code &&
            m.startLineNumber === d.startLine &&
            m.startColumn === d.startColumn,
        );
        actions.push({
          title: d.fixTitle,
          kind: "quickfix",
          isPreferred: true,
          ...(matchingMarkers.length > 0 ? { diagnostics: matchingMarkers } : {}),
          edit: {
            edits: [
              {
                resource: model.uri,
                versionId: model.getVersionId(),
                textEdit: {
                  range: {
                    startLineNumber: target.startLine,
                    startColumn: target.startColumn,
                    endLineNumber: target.endLine,
                    endColumn: target.endColumn,
                  },
                  text: d.fixReplacement,
                },
              },
            ],
          },
        });
      }

      return { actions, dispose() {} };
    },
  });

  // 8. Document Symbol Provider (enables Ctrl+Shift+O Go to Symbol in PQ editors)
  const outlineKindToSymbolKind = (kind: MOutlineItem["kind"]): monaco.languages.SymbolKind => {
    switch (kind) {
      case "Function":
        return monaco.languages.SymbolKind.Function;
      case "Parameter":
        return monaco.languages.SymbolKind.Variable;
      case "Table":
        return monaco.languages.SymbolKind.Struct;
      case "Record":
        return monaco.languages.SymbolKind.Object;
      case "List":
        return monaco.languages.SymbolKind.Array;
      case "Query":
        return monaco.languages.SymbolKind.Module;
      case "Value":
        return monaco.languages.SymbolKind.Constant;
      default:
        return monaco.languages.SymbolKind.Field;
    }
  };

  monaco.languages.registerDocumentSymbolProvider(POWER_QUERY_LANGUAGE_ID, {
    provideDocumentSymbols(model) {
      const analysis = getModelMParse(model);
      const maxLine = model.getLineCount();
      const mapItem = (item: MOutlineItem): monaco.languages.DocumentSymbol => {
        const sLine = Math.max(1, Math.min(item.line, maxLine));
        const eLine = Math.max(sLine, Math.min(item.endLine, maxLine));
        const endCol = model.getLineMaxColumn(eLine);
        const selEndCol = model.getLineMaxColumn(sLine);
        return {
          name: item.name,
          detail: item.detail || item.operation || "",
          kind: outlineKindToSymbolKind(item.kind),
          tags: [],
          range: {
            startLineNumber: sLine,
            startColumn: 1,
            endLineNumber: eLine,
            endColumn: endCol,
          },
          selectionRange: {
            startLineNumber: sLine,
            startColumn: 1,
            endLineNumber: sLine,
            endColumn: selEndCol,
          },
          children: item.children.map(mapItem),
        };
      };
      return analysis.outline.map(mapItem);
    },
  });

  // 9. Token-based Folding Range Provider (let/in, multi-line ()/[]/{}, block comments, // region markers)
  monaco.languages.registerFoldingRangeProvider(POWER_QUERY_LANGUAGE_ID, {
    provideFoldingRanges(model) {
      const analysis = getModelMParse(model);
      const ranges: monaco.languages.FoldingRange[] = [];
      const openDelims: { ch: string; line: number }[] = [];
      const openLets: number[] = [];
      const openRegions: number[] = [];
      const pairs: Record<string, string> = { ")": "(", "]": "[", "}": "{" };

      for (let i = 0; i < analysis.allTokens.length; i++) {
        const tok = analysis.allTokens[i]!;
        if (tok.kind === "comment") {
          if (tok.text.startsWith("/*") && tok.endLine > tok.startLine) {
            ranges.push({
              start: tok.startLine,
              end: tok.endLine,
              kind: monaco.languages.FoldingRangeKind.Comment,
            });
          } else if (/^\/\/\s*#?region\b/i.test(tok.text)) {
            openRegions.push(tok.startLine);
          } else if (/^\/\/\s*#?endregion\b/i.test(tok.text)) {
            const start = openRegions.pop();
            if (start !== undefined && tok.startLine > start) {
              ranges.push({
                start,
                end: tok.startLine,
                kind: monaco.languages.FoldingRangeKind.Region,
              });
            }
          }
          continue;
        }
        if (tok.kind === "keyword") {
          if (tok.value !== "let" && tok.value !== "in") continue;
          if (isInsideFieldSelector(analysis, tok.start)) continue;
          // Skip record literal keys like `[in = 1]` or `[let = 2]` in O(1) amortized time.
          let nextNonComment: (typeof analysis.allTokens)[number] | undefined;
          for (let j = i + 1; j < analysis.allTokens.length; j++) {
            const candidate = analysis.allTokens[j]!;
            if (candidate.kind !== "comment") {
              nextNonComment = candidate;
              break;
            }
          }
          if (nextNonComment?.kind === "operator" && nextNonComment.value === "=") continue;
          if (tok.value === "let") {
            openLets.push(tok.startLine);
          } else if (tok.value === "in") {
            const start = openLets.pop();
            if (start !== undefined && tok.startLine - 1 > start) {
              ranges.push({ start, end: tok.startLine - 1 });
            }
          }
          continue;
        }
        if (tok.kind === "punct") {
          if (tok.value === "(" || tok.value === "[" || tok.value === "{") {
            openDelims.push({ ch: tok.value, line: tok.startLine });
          } else if (tok.value === ")" || tok.value === "]" || tok.value === "}") {
            const expected = pairs[tok.value];
            for (let k = openDelims.length - 1; k >= 0; k--) {
              if (openDelims[k]!.ch === expected) {
                const popped = openDelims.splice(k, 1)[0]!;
                if (tok.startLine - 1 > popped.line) {
                  ranges.push({ start: popped.line, end: tok.startLine - 1 });
                }
                break;
              }
            }
          }
        }
      }
      return ranges;
    },
  });

  // 10. Document Highlight Provider (highlights declaration + in-scope references of step/param/query under cursor)
  monaco.languages.registerDocumentHighlightProvider(POWER_QUERY_LANGUAGE_ID, {
    provideDocumentHighlights(model, position) {
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      if (
        getEnclosingTokenKind(analysis, offset) !== null ||
        isInsideFieldSelector(analysis, offset)
      ) {
        return null;
      }

      const { text } = tokenSpanAtPosition(model, position);
      if (!text) return null;
      const logicalName = unquoteMIdentifier(text);
      const binding = resolveIdentifierAtOffset(analysis, offset, logicalName);

      const highlights: monaco.languages.DocumentHighlight[] = [];
      if (binding && binding.name !== "_") {
        highlights.push({
          kind: monaco.languages.DocumentHighlightKind.Write,
          range: {
            startLineNumber: binding.token.startLine,
            startColumn: binding.token.startColumn,
            endLineNumber: binding.token.endLine,
            endColumn: binding.token.endColumn,
          },
        });
        for (const ref of collectLocalBindingReferences(analysis, binding)) {
          highlights.push({
            kind: monaco.languages.DocumentHighlightKind.Read,
            range: {
              startLineNumber: ref.token.startLine,
              startColumn: ref.token.startColumn,
              endLineNumber: ref.token.endLine,
              endColumn: ref.token.endColumn,
            },
          });
        }
        return highlights;
      }

      // Highlight repeated unshadowed references to the same stdlib symbol or workbook query
      if (!M_KEYWORD_SET.has(logicalName)) {
        for (const ref of analysis.identifierRefs) {
          if (ref.token.value !== logicalName) continue;
          const resolved = resolveBindingInScope(
            analysis.scopes,
            ref.scopeId,
            ref.token.value,
            ref.excludeBindingStarts,
          );
          if (!resolved) {
            highlights.push({
              kind: monaco.languages.DocumentHighlightKind.Text,
              range: {
                startLineNumber: ref.token.startLine,
                startColumn: ref.token.startColumn,
                endLineNumber: ref.token.endLine,
                endColumn: ref.token.endColumn,
              },
            });
          }
        }
      }
      return highlights.length > 0 ? highlights : null;
    },
  });

  // 11. Reference Provider (enables Shift+F12 Find All References for local steps/parameters)
  monaco.languages.registerReferenceProvider(POWER_QUERY_LANGUAGE_ID, {
    provideReferences(model, position, context) {
      const offset = model.getOffsetAt(position);
      const analysis = getModelMParse(model);
      if (
        getEnclosingTokenKind(analysis, offset) !== null ||
        isInsideFieldSelector(analysis, offset)
      ) {
        return null;
      }

      const { text } = tokenSpanAtPosition(model, position);
      if (!text) return null;
      const logicalName = unquoteMIdentifier(text);
      const binding = resolveIdentifierAtOffset(analysis, offset, logicalName);
      if (!binding || binding.name === "_") return null;

      const locations: monaco.languages.Location[] = [];
      if (context.includeDeclaration) {
        locations.push({
          uri: model.uri,
          range: {
            startLineNumber: binding.token.startLine,
            startColumn: binding.token.startColumn,
            endLineNumber: binding.token.endLine,
            endColumn: binding.token.endColumn,
          },
        });
      }
      for (const ref of collectLocalBindingReferences(analysis, binding)) {
        locations.push({
          uri: model.uri,
          range: {
            startLineNumber: ref.token.startLine,
            startColumn: ref.token.startColumn,
            endLineNumber: ref.token.endLine,
            endColumn: ref.token.endColumn,
          },
        });
      }
      return locations;
    },
  });
}
