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
import { diagnoseMDocument, type MDiagnostic } from "./mDiagnostics";
import { formatMDocument } from "./mFormat";
import {
  collectVisibleBindings,
  findActiveCallAtOffset,
  findInnermostScopeAtOffset,
  parseMDocument,
  resolveBindingInScope,
  type MDocumentAnalysis,
} from "./mParser";
import { loadTargetLabel, type PowerQueryItem } from "./pqStore";

export const POWER_QUERY_LANGUAGE_ID = "powerquery";
export const POWER_QUERY_MARKER_OWNER = "xlide-pq";

export interface PowerQueryModelContext {
  readonly project: string;
  readonly queryName: string;
  readonly workbookQueries: readonly PowerQueryItem[];
}

export interface PowerQueryLanguageCallbacks {
  readonly resolveContext: (model: monaco.editor.ITextModel) => PowerQueryModelContext | null;
  readonly navigateToQuery?: (project: string, queryName: string) => void;
}

const cachedByModel = new WeakMap<
  monaco.editor.ITextModel,
  { versionId: number; analysis: MDocumentAnalysis; diagnostics: MDiagnostic[] }
>();

let registered = false;
let languageCallbacks: PowerQueryLanguageCallbacks = {
  resolveContext: () => null,
};

export function setPowerQueryLanguageCallbacks(callbacks: PowerQueryLanguageCallbacks): void {
  languageCallbacks = callbacks;
}

export function getModelMAnalysis(
  model: monaco.editor.ITextModel,
): { analysis: MDocumentAnalysis; diagnostics: MDiagnostic[] } {
  const versionId = model.getVersionId();
  const cached = cachedByModel.get(model);
  if (cached && cached.versionId === versionId) {
    return { analysis: cached.analysis, diagnostics: cached.diagnostics };
  }
  const source = model.getValue();
  const analysis = parseMDocument(source);
  const ctx = languageCallbacks.resolveContext(model);
  const diagnostics = diagnoseMDocument(analysis, {
    ...(ctx ? { workbookQueries: ctx.workbookQueries.map((q) => q.name), currentQueryName: ctx.queryName } : {}),
  });
  cachedByModel.set(model, { versionId, analysis, diagnostics });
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
  wordPattern: /#"(?:[^"]|"")*"|#[A-Za-z_][A-Za-z0-9_]*|[A-Za-z_][A-Za-z0-9_.]*/,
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
        // Whitespace
        [/[ \t\r\n]+/, ""],
        // Line comment
        [/\/\/.*$/, "comment"],
        // Block comment
        [/\/\*/, "comment", "@blockComment"],
        // Quoted identifier #"..." (supports any characters and "" escapes)
        [/#"(?:[^"]|"")*"/, "variable"],
        // Intrinsics (#date, #table, #shared, etc.)
        [
          /#[A-Za-z_][A-Za-z0-9_]*/,
          {
            cases: {
              "@intrinsics": "keyword",
              "@default": "identifier",
            },
          },
        ],
        // String literal (multiline capable, "" escapes)
        [/"/, "string", "@string"],
        // Hex numbers
        [/0[xX][0-9a-fA-F]+/, "number.hex"],
        // Decimal / floating / scientific numbers
        [/\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/, "number"],
        // Dotted or plain identifiers
        [
          /[A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)*/,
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
        // Delimiters & operators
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
        [/#\([^)]*\)/, "string.escape"],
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

function tokenSpanAtPosition(
  model: monaco.editor.ITextModel,
  position: monaco.Position,
): { text: string; range: monaco.IRange } {
  const line = model.getLineContent(position.lineNumber);
  const col0 = position.column - 1;

  // Check if cursor is inside a #"..." quoted identifier
  let scan = 0;
  while (scan < line.length) {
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
    scan++;
  }

  // Otherwise match dotted identifier or #intrinsic around cursor
  let start = col0;
  while (start > 0 && /[A-Za-z0-9_.#]/.test(line[start - 1]!)) {
    start--;
    if (line[start] === "#") break;
  }
  let end = col0;
  while (end < line.length && /[A-Za-z0-9_.]/.test(line[end]!)) {
    end++;
  }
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

function isInsideStringOrComment(analysis: MDocumentAnalysis, offset: number): boolean {
  for (const tok of analysis.allTokens) {
    if (offset > tok.start && offset < tok.end) {
      return tok.kind === "string" || tok.kind === "comment";
    }
    if (tok.start > offset) break;
  }
  return false;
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

  const catalog = getMLibraryCatalog();

  // 1. Completion Provider
  monaco.languages.registerCompletionItemProvider(POWER_QUERY_LANGUAGE_ID, {
    triggerCharacters: [".", "#", "(", ",", " "],
    provideCompletionItems(model, position) {
      const offset = model.getOffsetAt(position);
      const { analysis } = getModelMAnalysis(model);
      if (isInsideStringOrComment(analysis, offset)) {
        return { suggestions: [] };
      }

      const linePrefix = model.getLineContent(position.lineNumber).slice(0, position.column - 1);
      const suggestions: monaco.languages.CompletionItem[] = [];

      // Case A: After `Namespace.` (e.g. `Table.`, `JoinKind.`, `Excel.`)
      const nsDotMatch = /([A-Za-z_][A-Za-z0-9_]*)\.([A-Za-z0-9_]*)$/.exec(linePrefix);
      if (nsDotMatch) {
        const ns = nsDotMatch[1]!;
        const partialMember = nsDotMatch[2] ?? "";
        const members = catalog.byNamespace.get(ns);
        if (members && members.length > 0) {
          const replaceRange: monaco.IRange = {
            startLineNumber: position.lineNumber,
            startColumn: position.column - partialMember.length,
            endLineNumber: position.lineNumber,
            endColumn: position.column,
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
                documentation: { value: functionHoverMarkdown(sym) },
                sortText: `1_${sym.member}`,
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
                documentation: { value: constantHoverMarkdown(sym) },
                sortText: `1_${sym.member}`,
              });
            }
          }
          return { suggestions };
        }
      }

      // Compute default word replacement range
      const wordMatch = /(#"[A-Za-z0-9_ .\-]*|#[A-Za-z_]*|[A-Za-z_][A-Za-z0-9_.]*)$/.exec(linePrefix);
      const typed = wordMatch ? wordMatch[1]! : "";
      const defaultRange: monaco.IRange = {
        startLineNumber: position.lineNumber,
        startColumn: position.column - typed.length,
        endLineNumber: position.lineNumber,
        endColumn: position.column,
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

      // Case C: Context-aware Enum parameter completion (when inside a call argument expecting an enum!)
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
                  documentation: { value: constantHoverMarkdown(em) },
                  sortText: `00_${em.name}`,
                  preselect: suggestions.length === 0,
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
        if (b.token.start >= offset && b.kind === "step") {
          // Still valid in lazy M, keep slightly below prior steps
        }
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
      const ctx = languageCallbacks.resolveContext(model);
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
            documentation: {
              value: [
                q.description ? q.description : "",
                `**Load target:** ${load}`,
                `\`\`\`powerquery\n${q.formula.slice(0, 240)}\n\`\`\``,
              ]
                .filter(Boolean)
                .join("\n\n"),
            },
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

      // Case G: All 856 standard library functions & constants (direct fuzzy search like `Table.AddColumn`)
      for (const fn of catalog.functions) {
        suggestions.push({
          label: { label: fn.name, description: fn.returnType },
          kind: monaco.languages.CompletionItemKind.Function,
          insertText: fn.params.length === 0 ? `${fn.name}()` : `${fn.name}($0)`,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          range: defaultRange,
          detail: fn.signature,
          documentation: { value: functionHoverMarkdown(fn) },
          sortText: `04_${fn.name}`,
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
          documentation: { value: constantHoverMarkdown(c) },
          sortText: `05_${c.name}`,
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
          detail: `M primitive type`,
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

      // Check `#` intrinsics like `#date(...)`, `#table(...)`
      const intr = M_INTRINSIC_MAP.get(callee);
      if (intr) {
        return {
          value: {
            signatures: [{ label: intr.signature, documentation: intr.summary, parameters: [] }],
            activeSignature: 0,
            activeParameter: active.activeParam,
          },
          dispose() {},
        };
      }

      // Check user-defined function in local scope or another workbook query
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
      if (isInsideStringOrComment(analysis, offset)) return null;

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

      // Standard library symbol (856 functions, enums, types, constants)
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

      // In-scope `let` step or parameter
      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName);
      if (binding) {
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

      // Workbook query reference
      const ctx = languageCallbacks.resolveContext(model);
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

  // 4. Go to Definition Provider (local steps, parameters, AND cross-query jumps!)
  monaco.languages.registerDefinitionProvider(POWER_QUERY_LANGUAGE_ID, {
    provideDefinition(model, position) {
      const offset = model.getOffsetAt(position);
      const { analysis } = getModelMAnalysis(model);
      const { text } = tokenSpanAtPosition(model, position);
      if (!text) return null;

      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName);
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

      // Cross-query jump within the same workbook
      const ctx = languageCallbacks.resolveContext(model);
      const targetQuery = ctx?.workbookQueries.find((q) => q.name === logicalName);
      if (ctx && targetQuery && languageCallbacks.navigateToQuery) {
        languageCallbacks.navigateToQuery(ctx.project, targetQuery.name);
        return null;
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
      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName);
      if (!binding) {
        return {
          range,
          text: logicalName,
          rejectReason: "Only local Power Query steps and parameters can be renamed inline (use Explorer/Modal to rename a workbook query).",
        };
      }
      return { range, text: binding.name };
    },
    provideRenameEdits(model, position, newName) {
      const trimmed = newName.trim();
      if (!trimmed) return null;
      const offset = model.getOffsetAt(position);
      const { analysis } = getModelMAnalysis(model);
      const { text } = tokenSpanAtPosition(model, position);
      const logicalName = unquoteMIdentifier(text);
      const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
      const binding = resolveBindingInScope(analysis.scopes, scope.id, logicalName);
      if (!binding) return null;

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
        const resolved = resolveBindingInScope(analysis.scopes, ref.scopeId, ref.token.value);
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
