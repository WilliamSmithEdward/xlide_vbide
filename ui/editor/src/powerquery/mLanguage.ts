import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  M_CONTEXTUAL_KEYWORDS,
  M_INTRINSICS,
  M_INTRINSIC_MAP,
  M_KEYWORDS,
  M_PRIMITIVE_TYPES,
  formatMIdentifier,
  getMLibraryCatalog,
  unquoteMIdentifier,
  type MConstantSymbol,
  type MFunctionSymbol,
} from "./mCatalog";
import type { MDiagnostic } from "./mDiagnostics";
import { formatMDocument } from "./mFormat";
import {
  collectVisibleBindings,
  findActiveCallAtOffset,
  findInnermostScopeAtOffset,
  parseMDocument,
  resolveBindingInScope,
  type MDocumentAnalysis,
} from "./mParser";
import { getPqDiagnosticsProviderVersion, runPqDiagnostics } from "./pqDiagnosticsProvider";
import { loadTargetLabel, type PowerQueryItem, type PowerQueryPreviewColumn } from "./pqStore";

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
  readonly getColumnsForQuery?: (project: string, queryName: string) => readonly PowerQueryPreviewColumn[];
}

/** Table functions whose string-literal arguments frequently name columns of the input table. */
const TABLE_COLUMN_ARG_FUNCTIONS = new Set([
  "Table.SelectColumns",
  "Table.RemoveColumns",
  "Table.RenameColumns",
  "Table.TransformColumnTypes",
  "Table.TransformColumns",
  "Table.Group",
  "Table.Sort",
  "Table.DuplicateColumn",
  "Table.Pivot",
  "Table.Unpivot",
  "Table.UnpivotOtherColumns",
  "Table.ReorderColumns",
  "Table.SplitColumn",
  "Table.ExpandTableColumn",
  "Table.ExpandRecordColumn",
  "Table.Join",
  "Table.NestedJoin",
  "Table.Distinct",
  "Table.Column",
  "Table.ReplaceValue",
  "Table.FillDown",
  "Table.FillUp",
  "Table.AddColumn",
  "Table.AddRankColumn",
  "Table.CombineColumns",
  "Table.CombineColumnsToRecord",
  "Table.DemoteHeaders",
  "Table.HasColumns",
  "Table.PrefixColumns",
  "Table.AggregateTableColumn",
  "Table.AddKey",
  "Table.Partition",
]);

interface CachedModelData {
  readonly versionId: number;
  readonly contextSignature: string;
  readonly providerVersion: number;
  readonly analysis: MDocumentAnalysis;
  readonly diagnostics: MDiagnostic[];
}

const cachedByModel = new WeakMap<monaco.editor.ITextModel, CachedModelData>();

let registered = false;
let languageCallbacks: PowerQueryLanguageCallbacks = {
  resolveContext: () => null,
};

export function setPowerQueryLanguageCallbacks(callbacks: PowerQueryLanguageCallbacks): void {
  languageCallbacks = callbacks;
}

function buildContextSignature(ctx: PowerQueryModelContext | null): string {
  if (!ctx) return "";
  return `${ctx.project}\0${ctx.queryName}\0${ctx.workbookQueries.map((q) => q.name).join("\x1f")}`;
}

export function getModelMAnalysis(
  model: monaco.editor.ITextModel,
): { analysis: MDocumentAnalysis; diagnostics: MDiagnostic[] } {
  const versionId = model.getVersionId();
  const ctx = languageCallbacks.resolveContext(model);
  const contextSignature = buildContextSignature(ctx);
  const providerVersion = getPqDiagnosticsProviderVersion();
  const cached = cachedByModel.get(model);
  if (
    cached &&
    cached.versionId === versionId &&
    cached.contextSignature === contextSignature &&
    cached.providerVersion === providerVersion
  ) {
    return { analysis: cached.analysis, diagnostics: cached.diagnostics };
  }
  const source = model.getValue();
  const analysis = parseMDocument(source);
  const { diagnostics } = runPqDiagnostics(analysis, {
    ...(ctx ? { workbookQueries: ctx.workbookQueries.map((q) => q.name), currentQueryName: ctx.queryName } : {}),
  });
  cachedByModel.set(model, { versionId, contextSignature, providerVersion, analysis, diagnostics });
  return { analysis, diagnostics };
}

export function applyPowerQueryDiagnostics(model: monaco.editor.ITextModel): MDiagnostic[] {
  const { diagnostics } = getModelMAnalysis(model);
  const markers: monaco.editor.IMarkerData[] = diagnostics.map((d) => ({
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
  return diagnostics;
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
    { open: "\"", close: "\"", notIn: ["string"] },
    { open: "/*", close: " */", notIn: ["string"] },
  ],
  surroundingPairs: [
    { open: "(", close: ")" },
    { open: "[", close: "]" },
    { open: "{", close: "}" },
    { open: "\"", close: "\"" },
  ],
  wordPattern: /#"(?:[^"]|"")*"|#[A-Za-z_][A-Za-z0-9_]*|[A-Za-z_\u00C0-\u024F][A-Za-z0-9_\u00C0-\u024F]*(?:\.[A-Za-z_\u00C0-\u024F][A-Za-z0-9_\u00C0-\u024F]*)*/,
  folding: {
    markers: {
      start: /^\s*(?:let|\/\/\s*#?region)\b/i,
      end: /^\s*(?:in|\/\/\s*#?endregion)\b/i,
    },
  },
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
    operators: ["=>", "??", "<>", "<=", ">=", "..", "...", "=", "<", ">", "+", "-", "*", "/", "&", "?", "@", "!"],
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
      const opt = p.optional ? " *(optional)*" : "";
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

function isIdentChar(ch: string | undefined): boolean {
  if (!ch) return false;
  const code = ch.charCodeAt(0);
  return (
    (code >= 65 && code <= 90) ||
    (code >= 97 && code <= 122) ||
    (code >= 48 && code <= 57) ||
    code === 95 ||
    (code >= 0x80 && code !== 0xa0 && code !== 0xfeff)
  );
}

function tokenSpanAtPosition(
  model: monaco.editor.ITextModel,
  position: monaco.Position,
): { text: string; range: monaco.IRange } {
  const line = model.getLineContent(position.lineNumber);
  const col0 = position.column - 1;

  // Walk the line skipping regular strings so a quote before #"..." never misaligns quoted identifiers.
  let scan = 0;
  while (scan < line.length) {
    if (line[scan] === "/" && line[scan + 1] === "/") break;
    if (line[scan] === "#" && line[scan + 1] === "\"") {
      let end = scan + 2;
      while (end < line.length) {
        if (line[end] === "\"") {
          if (line[end + 1] === "\"") {
            end += 2;
            continue;
          }
          end++;
          break;
        }
        end++;
      }
      if (col0 >= scan && col0 <= end) {
        return {
          text: line.slice(scan, end),
          range: {
            startLineNumber: position.lineNumber,
            startColumn: scan + 1,
            endLineNumber: position.lineNumber,
            endColumn: end + 1,
          },
        };
      }
      scan = end;
      continue;
    }
    if (line[scan] === "\"") {
      let end = scan + 1;
      while (end < line.length) {
        if (line[end] === "\"") {
          if (line[end + 1] === "\"") {
            end += 2;
            continue;
          }
          end++;
          break;
        }
        end++;
      }
      scan = end;
      continue;
    }
    scan++;
  }

  // Otherwise match dotted identifier or #intrinsic around cursor, never crossing `..` range operators.
  let start = col0;
  while (start > 0) {
    const ch = line[start - 1]!;
    if (ch === "#") {
      start--;
      break;
    }
    if (ch === ".") {
      if (line[start - 2] === "." || line[start] === ".") break;
      start--;
      continue;
    }
    if (isIdentChar(ch)) {
      start--;
      continue;
    }
    break;
  }
  let end = col0;
  while (end < line.length) {
    const ch = line[end]!;
    if (ch === ".") {
      if (line[end + 1] === "." || line[end - 1] === ".") break;
      if (!isIdentChar(line[end + 1])) break;
      end++;
      continue;
    }
    if (isIdentChar(ch)) {
      end++;
      continue;
    }
    break;
  }
  while (start < end && line[start] === ".") start++;
  while (end > start && line[end - 1] === ".") end--;

  return {
    text: line.slice(start, end),
    range: {
      startLineNumber: position.lineNumber,
      startColumn: start + 1,
      endLineNumber: position.lineNumber,
      endColumn: end + 1,
    },
  };
}

function getEnclosingTokenKind(analysis: MDocumentAnalysis, offset: number): "string" | "comment" | null {
  for (const tok of analysis.allTokens) {
    if (offset > tok.start && offset < tok.end) {
      if (tok.kind === "string" || tok.kind === "comment") return tok.kind;
      return null;
    }
    if (tok.start > offset) break;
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

function collectSchemaColumnsForModel(
  ctx: PowerQueryModelContext | null,
  analysis: MDocumentAnalysis,
): { col: PowerQueryPreviewColumn; fromQuery: string }[] {
  if (!ctx || !languageCallbacks.getColumnsForQuery) return [];
  const seen = new Set<string>();
  const out: { col: PowerQueryPreviewColumn; fromQuery: string }[] = [];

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
  return out;
}

/**
 * Checks whether the caret is currently typing a bracket field selector `[Col|]`
 * (not after `=` in a record literal).
 */
function matchFieldSelectorCompletion(
  linePrefix: string,
  lineSuffix: string,
): { partial: string; consumeCloseBracket: boolean } | null {
  const m = /\[([^[\]=,"]*)$/.exec(linePrefix);
  if (!m) return null;
  // Make sure `[` isn't a record literal with `=` earlier on this bracket level
  const partial = m[1] ?? "";
  return {
    partial,
    consumeCloseBracket: lineSuffix.startsWith("]"),
  };
}

const M_SNIPPETS: readonly { label: string; detail: string; insertText: string }[] = [
  {
    label: "let ... in",
    detail: "Power Query let/in expression block",
    insertText: "let\n    ${1:Source} = ${2:Excel.CurrentWorkbook()},\n    ${3:Result} = ${1:Source}\nin\n    ${3:Result}",
  },
  {
    label: "Excel.CurrentWorkbook (table)",
    detail: "Load a named Excel table from the current workbook",
    insertText: "Excel.CurrentWorkbook(){[Name=\"${1:Table1}\"]}[Content]",
  },
  {
    label: "try ... otherwise",
    detail: "Error-handling fallback expression",
    insertText: "try ${1:expr} otherwise ${2:null}",
  },
  {
    label: "try ... catch",
    detail: "Error-handling expression with error handler",
    insertText: "try ${1:expr} catch (${2:e}) => ${3:e[Message]}",
  },
  {
    label: "if ... then ... else",
    detail: "Conditional expression",
    insertText: "if ${1:condition} then ${2:trueValue} else ${3:falseValue}",
  },
  {
    label: "Table.TransformColumnTypes (snippet)",
    detail: "Apply column data types to a table",
    insertText: "Table.TransformColumnTypes(${1:Source}, {{\"${2:Column}\", ${3:type text}}})",
  },
  {
    label: "Table.AddColumn (snippet)",
    detail: "Add a computed column using each",
    insertText: "Table.AddColumn(${1:Source}, \"${2:NewColumn}\", each ${3:[Column]}, ${4:type any})",
  },
  {
    label: "Table.SelectRows (snippet)",
    detail: "Filter table rows using each predicate",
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
      const parts = resource.path.replace(/^\/+/, "").split("/");
      if (parts.length >= 2 && languageCallbacks.navigateToQuery) {
        const project = decodeURIComponent(parts[0]!);
        const queryName = decodeURIComponent(parts.slice(1).join("/"));
        languageCallbacks.navigateToQuery(project, queryName);
        return true;
      }
      return false;
    },
  });

  const catalog = getMLibraryCatalog();

  // 1. Completion Provider (with lazy documentation resolution + Schema-Aware Column Completions!)
  monaco.languages.registerCompletionItemProvider(POWER_QUERY_LANGUAGE_ID, {
    triggerCharacters: [".", "#", "(", ",", "[", "\""],
    provideCompletionItems(model, position) {
      const offset = model.getOffsetAt(position);
      const { analysis } = getModelMAnalysis(model);
      const enclosing = getEnclosingTokenKind(analysis, offset);
      if (enclosing === "comment") {
        return { suggestions: [] };
      }

      const fullLine = model.getLineContent(position.lineNumber);
      const linePrefix = fullLine.slice(0, position.column - 1);
      const lineSuffix = fullLine.slice(position.column - 1);
      const ctx = languageCallbacks.resolveContext(model);

      // Inside a string literal: offer Schema-Aware Column Completions when inside Table.* column arguments!
      if (enclosing === "string") {
        const activeCall = findActiveCallAtOffset(analysis, offset);
        if (activeCall && TABLE_COLUMN_ARG_FUNCTIONS.has(activeCall.call.callee)) {
          const schemaCols = collectSchemaColumnsForModel(ctx, analysis);
          if (schemaCols.length > 0) {
            // Find the partial text typed after the opening `"` on this line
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
            const suggestions: monaco.languages.CompletionItem[] = schemaCols.map(({ col, fromQuery }, idx) => ({
              label: { label: col.name, description: col.typeName },
              kind: monaco.languages.CompletionItemKind.Field,
              insertText: col.name.replace(/"/g, "\"\""),
              range: replaceRange,
              detail: `Column of '${fromQuery}' (${col.typeName}${col.nullable ? ", nullable" : ""})`,
              sortText: `00_${String(idx).padStart(4, "0")}_${col.name}`,
            }));
            return { suggestions };
          }
        }
        return { suggestions: [] };
      }

      const suggestions: LazyCompletionItem[] = [];

      // Case 0: Bracket field selector `[Col|]` -> Schema-Aware Column Completions!
      const fieldSel = matchFieldSelectorCompletion(linePrefix, lineSuffix);
      if (fieldSel) {
        const schemaCols = collectSchemaColumnsForModel(ctx, analysis);
        if (schemaCols.length > 0) {
          const tailMatch = /^([^[\]=,"]*)/.exec(lineSuffix);
          const tailLen = tailMatch ? tailMatch[1]!.length : 0;
          const replaceRange: monaco.IRange = {
            startLineNumber: position.lineNumber,
            startColumn: position.column - fieldSel.partial.length,
            endLineNumber: position.lineNumber,
            endColumn: position.column + tailLen,
          };
          for (let idx = 0; idx < schemaCols.length; idx++) {
            const { col, fromQuery } = schemaCols[idx]!;
            suggestions.push({
              label: { label: col.name, description: col.typeName },
              kind: monaco.languages.CompletionItemKind.Field,
              insertText: col.name,
              range: replaceRange,
              detail: `Column of '${fromQuery}' (${col.typeName}${col.nullable ? ", nullable" : ""})`,
              sortText: `00_${String(idx).padStart(4, "0")}_${col.name}`,
            });
          }
          return { suggestions };
        }
      }

      // Compute trailing word tail so mid-word completions replace cleanly without leaving tail characters.
      const tailWordMatch = /^[A-Za-z0-9_\u00C0-\u024F]*/.exec(lineSuffix);
      const tailWordLen = tailWordMatch ? tailWordMatch[0]!.length : 0;

      // Case A: After `Namespace.` (anchored so `Foo.Table.` does not trigger `Table.*`)
      const nsDotMatch = /(?:^|[^A-Za-z0-9_.])([A-Za-z_][A-Za-z0-9_]*)\.([A-Za-z0-9_]*)$/.exec(linePrefix);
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
                label: { label: sym.member, detail: `(${sym.params.map((p) => p.name).join(", ")})`, description: sym.returnType },
                kind: monaco.languages.CompletionItemKind.Function,
                insertText: sym.params.length === 0 ? `${sym.member}()` : `${sym.member}($0)`,
                insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
                range: replaceRange,
                detail: sym.signature,
                sortText: `1_${sym.member}`,
                _xlideSymName: sym.name,
              });
            } else {
              suggestions.push({
                label: { label: sym.member, description: sym.kind === "enum" ? `${sym.value}` : sym.typeName },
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

      // Compute default word replacement range (supports arbitrary chars in #"Sales (2026)" and auto-closed quote!)
      const quotedMatch = /(#"(?:[^"]|"")*)$/.exec(linePrefix);
      const wordMatch = quotedMatch ?? /(#[A-Za-z_]*|[A-Za-z_\u00C0-\u024F][A-Za-z0-9_\u00C0-\u024F]*(?:\.[A-Za-z0-9_\u00C0-\u024F]*)*)$/.exec(linePrefix);
      const typed = wordMatch ? wordMatch[1]! : "";

      let endCol = position.column + tailWordLen;
      if (quotedMatch) {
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
      if (typed.startsWith("#") && !typed.startsWith("#\"")) {
        for (const intr of M_INTRINSICS) {
          suggestions.push({
            label: intr.name,
            kind: monaco.languages.CompletionItemKind.Keyword,
            insertText: intr.insertText,
            insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
            range: defaultRange,
            detail: intr.signature,
            documentation: intr.summary,
            sortText: `0_${intr.name}`,
          });
        }
        return { suggestions };
      }

      // Case C: Context-aware Enum parameter completion
      const activeCall = findActiveCallAtOffset(analysis, offset);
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
            }
          }
        }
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
          detail: b.kind === "param" ? `parameter ${b.preview}` : `step ${b.rawName}${b.detail ? ` (${b.detail})` : ""}`,
          ...(b.preview ? { documentation: { value: `\`\`\`powerquery\n${b.preview}\n\`\`\`` } } : {}),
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
            label: { label: q.name, description: `Query (${load})` },
            kind: monaco.languages.CompletionItemKind.Module,
            insertText: insert,
            filterText: `${q.name} ${insert}`,
            range: defaultRange,
            detail: `Workbook Query in ${ctx.project}`,
            sortText: `02_${q.name}`,
          });
        }
      }

      // Case F: Namespaces (`Table`, `List`, `Record`, `Text`, `Excel`, `JoinKind`, ...)
      for (const ns of catalog.namespaces) {
        const count = catalog.byNamespace.get(ns)?.length ?? 0;
        suggestions.push({
          label: { label: ns, description: `${count} members` },
          kind: catalog.enumsByNamespace.has(ns)
            ? monaco.languages.CompletionItemKind.Enum
            : monaco.languages.CompletionItemKind.Class,
          insertText: ns,
          range: defaultRange,
          detail: `${ns} namespace`,
          documentation: catalog.namespaceDescription(ns),
          sortText: `03_${ns}`,
        });
      }

      // Case G: Standard library functions & constants (docs lazily built in resolveCompletionItem!)
      for (const fn of catalog.functions) {
        suggestions.push({
          label: { label: fn.name, description: fn.returnType },
          kind: monaco.languages.CompletionItemKind.Function,
          insertText: fn.params.length === 0 ? `${fn.name}()` : `${fn.name}($0)`,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          range: defaultRange,
          detail: fn.signature,
          sortText: `04_${fn.name}`,
          _xlideSymName: fn.name,
        });
      }

      for (const c of catalog.constants) {
        suggestions.push({
          label: { label: c.name, description: c.kind === "enum" ? `${c.value}` : c.typeName },
          kind:
            c.kind === "enum"
              ? monaco.languages.CompletionItemKind.EnumMember
              : c.kind === "type"
                ? monaco.languages.CompletionItemKind.TypeParameter
                : monaco.languages.CompletionItemKind.Constant,
          insertText: c.name,
          range: defaultRange,
          detail: `${c.name} = ${c.value}`,
          sortText: `05_${c.name}`,
          _xlideSymName: c.name,
        });
      }

      // Case H: Keywords, primitive types, intrinsics, and snippets
      for (const kw of M_KEYWORDS) {
        suggestions.push({
          label: kw,
          kind: monaco.languages.CompletionItemKind.Keyword,
          insertText: kw,
          range: defaultRange,
          sortText: `06_${kw}`,
        });
      }
      for (const t of M_PRIMITIVE_TYPES) {
        suggestions.push({
          label: t,
          kind: monaco.languages.CompletionItemKind.TypeParameter,
          insertText: t,
          range: defaultRange,
          detail: "M primitive type",
          sortText: `07_${t}`,
        });
      }
      for (const intr of M_INTRINSICS) {
        suggestions.push({
          label: intr.name,
          kind: monaco.languages.CompletionItemKind.Keyword,
          insertText: intr.insertText,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          range: defaultRange,
          detail: intr.signature,
          documentation: intr.summary,
          sortText: `07_${intr.name}`,
        });
      }
      for (const snip of M_SNIPPETS) {
        suggestions.push({
          label: snip.label,
          kind: monaco.languages.CompletionItemKind.Snippet,
          insertText: snip.insertText,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          range: defaultRange,
          detail: snip.detail,
          sortText: `08_${snip.label}`,
        });
      }

      return { suggestions };
    },
    resolveCompletionItem(item) {
      const symName = (item as LazyCompletionItem)._xlideSymName;
      if (symName) {
        const sym = catalog.byName.get(symName);
        if (sym) {
          item.documentation = {
            value: sym.kind === "function" ? functionHoverMarkdown(sym) : constantHoverMarkdown(sym),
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
      const { analysis } = getModelMAnalysis(model);
      const active = findActiveCallAtOffset(analysis, offset);
      if (!active) return null;

      const callee = active.call.callee;

      // Local user-defined function first (if it shadows a stdlib name)
      const local = resolveBindingInScope(analysis.scopes, active.call.scopeId, callee);
      if (local) {
        const paramBindings = local.children.filter((c) => c.kind === "param");
        if (paramBindings.length > 0) {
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
              activeParameter: Math.min(active.activeParam, paramBindings.length - 1),
            },
            dispose() {},
          };
        }
      }

      const lib = catalog.byName.get(callee);
      if (lib?.kind === "function") {
        const parameters: monaco.languages.ParameterInformation[] = lib.params.map((p) => {
          const opt = p.optional ? "optional " : "";
          const nul = p.nullable && p.type !== "any" ? "nullable " : "";
          const typeStr = p.enumNamespace ? `${p.enumNamespace}.Type` : p.type;
          const enumHint = p.enumNamespace
            ? `Allowed values: ${(catalog.enumsByNamespace.get(p.enumNamespace) ?? []).map((e) => `\`${e.name}\``).join(", ")}`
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
            activeParameter: Math.min(active.activeParam, Math.max(0, parameters.length - 1)),
          },
          dispose() {},
        };
      }

      const intr = M_INTRINSIC_MAP.get(callee);
      if (intr) {
        const paramSection = /\(([^)]*)\)/.exec(intr.signature)?.[1] ?? "";
        const params = paramSection
          ? paramSection.split(",").map((p) => ({ label: p.trim() }))
          : [];
        return {
          value: {
            signatures: [{ label: intr.signature, documentation: intr.summary, parameters: params }],
            activeSignature: 0,
            activeParameter: Math.min(active.activeParam, Math.max(0, params.length - 1)),
          },
          dispose() {},
        };
      }

      const ctx = languageCallbacks.resolveContext(model);
      const targetQuery = ctx?.workbookQueries.find((q) => q.name === callee);
      if (targetQuery) {
        const qAnalysis = parseMDocument(targetQuery.formula);
        const paramBindings = qAnalysis.topBindings.filter((b) => b.kind === "param");
        if (paramBindings.length > 0) {
          const sig = `${formatMIdentifier(targetQuery.name)}(${paramBindings.map((p) => p.preview).join(", ")})`;
          return {
            value: {
              signatures: [
                {
                  label: sig,
                  documentation: targetQuery.description || `Workbook function query in ${ctx?.project ?? ""}`,
                  parameters: paramBindings.map((p) => ({ label: p.preview })),
                },
              ],
              activeSignature: 0,
              activeParameter: Math.min(active.activeParam, paramBindings.length - 1),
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
      const { analysis } = getModelMAnalysis(model);
      if (getEnclosingTokenKind(analysis, offset) !== null) return null;

      const ctx = languageCallbacks.resolveContext(model);

      // Inside a `[Column]` field selector: show cached preview schema info if available, otherwise return null.
      if (isInsideFieldSelector(analysis, offset)) {
        const line = model.getLineContent(position.lineNumber);
        const col0 = position.column - 1;
        const leftOpen = line.lastIndexOf("[", col0);
        const rightClose = line.indexOf("]", col0);
        if (leftOpen >= 0 && rightClose > leftOpen) {
          const colName = line.slice(leftOpen + 1, rightClose).trim();
          const schemaCols = collectSchemaColumnsForModel(ctx, analysis);
          const hit = schemaCols.find((c) => c.col.name === colName);
          if (hit) {
            return {
              range: {
                startLineNumber: position.lineNumber,
                startColumn: leftOpen + 1,
                endLineNumber: position.lineNumber,
                endColumn: rightClose + 2,
              },
              contents: [
                {
                  value: `**Column** \`[${hit.col.name}]\` : \`${hit.col.typeName}\`${hit.col.nullable ? " *(nullable)*" : ""}\n\nDiscovered from preview of \`${hit.fromQuery}\`.`,
                },
              ],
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
          contents: [{ value: `\`\`\`powerquery\n${intr.signature}\n\`\`\`\n\n${intr.summary}` }],
        };
      }

      // Check in-scope local `let` step / parameter BEFORE namespace hover so a local step named `Table` or `Date` wins!
      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const refAtPos = analysis.identifierRefs.find((r) => offset >= r.token.start && offset <= r.token.end);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName, refAtPos?.excludeBindingStart);
      if (binding && binding.kind !== "field") {
        const roleLabel = binding.kind === "param" ? "Parameter" : binding.kind === "shared" ? "Shared member" : "Applied step";
        const typeNote = binding.detail ? `: \`${binding.detail}\`` : "";
        return {
          range,
          contents: [
            {
              value: `**${roleLabel}** \`${binding.rawName}\`${typeNote} *(line ${binding.startLine})*\n\n\`\`\`powerquery\n${binding.preview}\n\`\`\``,
            },
          ],
        };
      }

      // Standard library symbol (functions, enums, types, constants)
      const lib = catalog.byName.get(text);
      if (lib) {
        return {
          range,
          contents: [{ value: lib.kind === "function" ? functionHoverMarkdown(lib) : constantHoverMarkdown(lib) }],
        };
      }

      // Namespace hover (`Table`, `JoinKind`, `Excel`, ...)
      const nsMembers = catalog.byNamespace.get(text);
      if (nsMembers && nsMembers.length > 0) {
        return {
          range,
          contents: [
            {
              value: `**${text}** *(Power Query namespace, ${nsMembers.length} members)*\n\n${catalog.namespaceDescription(text)}`,
            },
          ],
        };
      }

      // Workbook query reference
      const targetQuery = ctx?.workbookQueries.find((q) => q.name === logicalName);
      if (targetQuery) {
        const load = loadTargetLabel(targetQuery.connection);
        const lines: string[] = [
          `**Workbook Query** \`${targetQuery.name}\` *(${ctx!.project})*`,
          `**Load target:** ${load}`,
        ];
        if (targetQuery.description) lines.push(targetQuery.description);
        lines.push(`\`\`\`powerquery\n${targetQuery.formula.slice(0, 320)}\n\`\`\``);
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
      const { analysis } = getModelMAnalysis(model);
      if (getEnclosingTokenKind(analysis, offset) !== null || isInsideFieldSelector(analysis, offset)) {
        return null;
      }

      const { text } = tokenSpanAtPosition(model, position);
      if (!text) return null;

      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const refAtPos = analysis.identifierRefs.find((r) => offset >= r.token.start && offset <= r.token.end);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName, refAtPos?.excludeBindingStart);
      if (binding && binding.kind !== "field") {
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
          uri: monaco.Uri.parse(
            `${PQ_QUERY_URI_SCHEME}://query/${encodeURIComponent(ctx.project)}/${encodeURIComponent(targetQuery.name)}`,
          ),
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

  // 5. Rename Provider (safely renames `let` steps and function parameters)
  monaco.languages.registerRenameProvider(POWER_QUERY_LANGUAGE_ID, {
    resolveRenameLocation(model, position) {
      const offset = model.getOffsetAt(position);
      const { analysis } = getModelMAnalysis(model);
      const { text, range } = tokenSpanAtPosition(model, position);
      if (getEnclosingTokenKind(analysis, offset) !== null || isInsideFieldSelector(analysis, offset)) {
        return {
          range,
          text,
          rejectReason: "Cannot rename inside a string, comment, or field selector.",
        };
      }

      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const refAtPos = analysis.identifierRefs.find((r) => offset >= r.token.start && offset <= r.token.end);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName, refAtPos?.excludeBindingStart);
      if (!binding || binding.kind === "field" || binding.name === "_") {
        return {
          range,
          text: logicalName,
          rejectReason: "Only local Power Query steps and parameters can be renamed inline (use Explorer/Modal to rename a workbook query).",
        };
      }
      return { range, text: binding.name };
    },
    provideRenameEdits(model, position, newName) {
      const trimmed = unquoteMIdentifier(newName.trim()).trim();
      if (!trimmed) return null;
      const offset = model.getOffsetAt(position);
      const { analysis } = getModelMAnalysis(model);
      if (getEnclosingTokenKind(analysis, offset) !== null || isInsideFieldSelector(analysis, offset)) {
        return null;
      }

      const { text } = tokenSpanAtPosition(model, position);
      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const refAtPos = analysis.identifierRefs.find((r) => offset >= r.token.start && offset <= r.token.end);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName, refAtPos?.excludeBindingStart);
      if (!binding || binding.kind === "field" || binding.name === "_") return null;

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

      for (const ref of analysis.identifierRefs) {
        if (ref.token.value !== binding.name) continue;
        const resolved = resolveBindingInScope(analysis.scopes, ref.scopeId, ref.token.value, ref.excludeBindingStart);
        if (resolved?.token.start === binding.token.start) {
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
      }

      return { edits };
    },
  });

  // 6. Document Formatting Provider
  monaco.languages.registerDocumentFormattingEditProvider(POWER_QUERY_LANGUAGE_ID, {
    provideDocumentFormattingEdits(model, options) {
      const indent = options.insertSpaces ? " ".repeat(options.tabSize) : "\t";
      const original = model.getValue();
      const formatted = formatMDocument(original, indent);
      if (formatted === original) return [];
      return [
        {
          range: model.getFullModelRange(),
          text: formatted,
        },
      ];
    },
  });

  // 7. Quick-Fix Code Actions Provider (case mismatches, misspelled stdlib members, trailing comma before `in`)
  monaco.languages.registerCodeActionProvider(POWER_QUERY_LANGUAGE_ID, {
    provideCodeActions(model, range) {
      const { diagnostics } = getModelMAnalysis(model);
      const actions: monaco.languages.CodeAction[] = [];

      for (const d of diagnostics) {
        if (d.fixTitle === undefined || d.fixReplacement === undefined) continue;
        const overlaps =
          d.endLine >= range.startLineNumber &&
          d.startLine <= range.endLineNumber;
        if (!overlaps) continue;
        actions.push({
          title: d.fixTitle,
          kind: "quickfix",
          isPreferred: true,
          edit: {
            edits: [
              {
                resource: model.uri,
                versionId: model.getVersionId(),
                textEdit: {
                  range: {
                    startLineNumber: d.startLine,
                    startColumn: d.startColumn,
                    endLineNumber: d.endLine,
                    endColumn: d.endColumn,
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
}
