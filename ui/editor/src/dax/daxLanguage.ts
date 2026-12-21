/*
 * DAX in Monaco: colours, completion of the workbook's tables, columns and measures and of the
 * engine's own functions, hovers that say what a name is (a measure's formula, a column's type, a
 * function's parameters), signature help as a call is typed, the formatter, and squiggles from
 * the checks in daxAnalysis.
 *
 * The functions come from the engine in Excel (MDSCHEMA_FUNCTIONS), so what is offered is what
 * this Excel's Data Model can run - no more, which matters: it is an older engine than Power BI's.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  analyzeDax,
  callAt,
  completionContextAt,
  parameterIndexFor,
  referenceAt,
  signatureText,
  type DaxCheckContext,
  type DaxFunctionInfo,
  type DaxProblem,
} from "./daxAnalysis.js";
import { formatDax } from "./daxFormat.js";
import { DAX_KEYWORDS, bracketRef, tableRef } from "./daxLexer.js";

export const DAX_LANGUAGE_ID = "dax";
export const DAX_URI_SCHEME = "xlide-dax";
export const DAX_MARKER_OWNER = "xlide-dax";

let contextOf: (model: monaco.editor.ITextModel) => DaxCheckContext | null = () => null;
let formatIndent: () => number = () => 4;
let registered = false;
const timers = new WeakMap<monaco.editor.ITextModel, ReturnType<typeof setTimeout>>();

/** Tells the language which model a text is checked against, and whether it is a measure or a query. */
export function setDaxContextProvider(provider: (model: monaco.editor.ITextModel) => DaxCheckContext | null): void {
  contextOf = provider;
}

/** How far the formatter indents. */
export function setDaxFormatIndent(indent: () => number): void {
  formatIndent = indent;
}

const isDaxModel = (model: monaco.editor.ITextModel): boolean => model.uri.scheme === DAX_URI_SCHEME;

function modelContext(model: monaco.editor.ITextModel): DaxCheckContext {
  return contextOf(model) ?? { model: null, functions: null, kind: "query" };
}

/** Checks a model now and puts its problems on it; answers them. */
export function validateDaxModel(model: monaco.editor.ITextModel): readonly DaxProblem[] {
  if (model.isDisposed()) return [];
  const { problems } = analyzeDax(model.getValue(), modelContext(model));
  monaco.editor.setModelMarkers(model, DAX_MARKER_OWNER, problems.map((one) => {
    const start = model.getPositionAt(one.start);
    const end = model.getPositionAt(one.end);
    return {
      severity: one.severity === "error" ? monaco.MarkerSeverity.Error : monaco.MarkerSeverity.Warning,
      message: one.message,
      startLineNumber: start.lineNumber,
      startColumn: start.column,
      endLineNumber: end.lineNumber,
      endColumn: end.column,
      source: "DAX",
    };
  }));
  return problems;
}

/** Checks every open DAX model again: the model or the functions changed. */
export function revalidateDaxModels(): void {
  for (const model of monaco.editor.getModels()) {
    if (isDaxModel(model)) validateDaxModel(model);
  }
}

/** Puts one marker of Excel's own on a model: where it refused a measure. */
export function markExcelRefusal(model: monaco.editor.ITextModel, message: string, line: number, column: number): void {
  const lineNumber = Math.min(Math.max(1, line), model.getLineCount());
  const maxColumn = model.getLineMaxColumn(lineNumber);
  const startColumn = Math.min(Math.max(1, column), maxColumn);
  monaco.editor.setModelMarkers(model, `${DAX_MARKER_OWNER}-excel`, [{
    severity: monaco.MarkerSeverity.Error,
    message,
    startLineNumber: lineNumber,
    startColumn: Math.max(1, startColumn - (startColumn === maxColumn ? 1 : 0)),
    endLineNumber: lineNumber,
    endColumn: Math.min(maxColumn, startColumn + 1),
    source: "Excel",
  }]);
}

function watch(model: monaco.editor.ITextModel): void {
  if (!isDaxModel(model)) return;
  const schedule = (): void => {
    const pending = timers.get(model);
    if (pending) clearTimeout(pending);
    timers.set(model, setTimeout(() => validateDaxModel(model), 250));
  };
  model.onDidChangeContent(() => {
    // Excel's refusal was about the text it saw; an edit makes it stale.
    monaco.editor.setModelMarkers(model, `${DAX_MARKER_OWNER}-excel`, []);
    schedule();
  });
  schedule();
}

const KEYWORD_DOCS: Readonly<Record<string, string>> = {
  EVALUATE: "Runs a table expression and returns its rows: the statement every DAX query has.",
  DEFINE: "Starts the definitions a query makes for itself: measures, variables, tables and columns that live only while it runs.",
  MEASURE: "Defines a measure for this query only: MEASURE Table[Name] = expression.",
  VAR: "Names a value or a table once, so the expression after RETURN can use it again.",
  RETURN: "Ends the VAR definitions: what follows is the value of the whole expression.",
  ORDER: "ORDER BY sorts EVALUATE's rows: ORDER BY Table[Column] ASC|DESC.",
  START: "START AT gives the first row ORDER BY returns.",
  IN: "Whether a value is one of a list: Sales[Region] IN { \"North\", \"South\" }.",
};

/** A function's documentation as Markdown: signature, description, parameters. */
function functionDocs(fn: DaxFunctionInfo): string {
  const lines = ["```dax\n" + signatureText(fn) + "\n```"];
  if (fn.description) lines.push(fn.description);
  for (const p of fn.parameters) {
    const notes = [p.optional ? "optional" : "", p.repeatable ? "repeatable" : ""].filter(Boolean).join(", ");
    lines.push(`*${p.name}*${notes ? ` (${notes})` : ""}${p.description ? ` — ${p.description}` : ""}`);
  }
  if (fn.group) lines.push(`_${fn.group.toLowerCase()} function_`);
  return lines.join("\n\n");
}

export function registerDaxLanguage(): void {
  if (registered) return;
  registered = true;

  monaco.languages.register({ id: DAX_LANGUAGE_ID, extensions: [".dax"], aliases: ["DAX", "dax"] });

  monaco.languages.setLanguageConfiguration(DAX_LANGUAGE_ID, {
    comments: { lineComment: "//", blockComment: ["/*", "*/"] },
    brackets: [["(", ")"], ["{", "}"], ["[", "]"]],
    autoClosingPairs: [
      { open: "(", close: ")" },
      { open: "{", close: "}" },
      { open: "[", close: "]", notIn: ["string", "comment"] },
      { open: '"', close: '"', notIn: ["string", "comment"] },
      { open: "'", close: "'", notIn: ["string", "comment"] },
    ],
    surroundingPairs: [
      { open: "(", close: ")" },
      { open: "[", close: "]" },
      { open: '"', close: '"' },
      { open: "'", close: "'" },
    ],
    wordPattern: /(-?\d*\.\d\w*)|([A-Za-z_][\w.]*)/g,
    indentationRules: {
      increaseIndentPattern: /\(\s*$/,
      decreaseIndentPattern: /^\s*\)/,
    },
  });

  monaco.languages.setMonarchTokensProvider(DAX_LANGUAGE_ID, {
    ignoreCase: true,
    defaultToken: "",
    keywords: [...DAX_KEYWORDS].map((one) => one.toLowerCase()),
    tokenizer: {
      root: [
        [/\/\/.*$/, "comment"],
        [/--.*$/, "comment"],
        [/\/\*/, "comment", "@comment"],
        [/"/, "string", "@string"],
        [/'/, "type", "@table"],
        [/\[/, "variable", "@bracket"],
        [/\d*\.\d+([eE][-+]?\d+)?/, "number.float"],
        [/\d+([eE][-+]?\d+)?/, "number"],
        [/[A-Za-z_][\w.]*(?=\s*\()/, { cases: { "@keywords": "keyword", "@default": "predefined" } }],
        [/[A-Za-z_][\w.]*/, { cases: { "@keywords": "keyword", "@default": "identifier" } }],
        [/[(){}]/, "@brackets"],
        [/[,;]/, "delimiter"],
        [/&&|\|\||<=|>=|<>|==|[=<>+\-*/^&!]/, "operator"],
      ],
      comment: [
        [/[^*]+/, "comment"],
        [/\*\//, "comment", "@pop"],
        [/\*/, "comment"],
      ],
      string: [
        [/[^"]+/, "string"],
        [/""/, "string.escape"],
        [/"/, "string", "@pop"],
      ],
      table: [
        [/[^']+/, "type"],
        [/''/, "type"],
        [/'/, "type", "@pop"],
      ],
      bracket: [
        [/[^\]]+/, "variable"],
        [/\]\]/, "variable"],
        [/\]/, "variable", "@pop"],
      ],
    },
  } as monaco.languages.IMonarchLanguage);

  const K = monaco.languages.CompletionItemKind;

  monaco.languages.registerCompletionItemProvider(DAX_LANGUAGE_ID, {
    triggerCharacters: ["[", "'"],
    provideCompletionItems(model, position) {
      const context = modelContext(model);
      const text = model.getValue();
      const offset = model.getOffsetAt(position);
      const at = completionContextAt(text, offset);
      if (at.kind === "none") return { suggestions: [] };
      const a = model.getPositionAt(at.replaceStart);
      const b = model.getPositionAt(at.replaceEnd);
      const range = new monaco.Range(a.lineNumber, a.column, b.lineNumber, b.column);
      const tables = context.model?.tables ?? [];
      const measures = context.model?.measures ?? [];
      const self = context.self?.toLowerCase();
      const analysis = analyzeDax(text, context);
      const suggestions: monaco.languages.CompletionItem[] = [];
      const add = (item: Omit<monaco.languages.CompletionItem, "range">): void => {
        suggestions.push({ ...item, range, filterText: item.filterText ?? item.insertText } as monaco.languages.CompletionItem);
      };

      const addColumns = (onlyTable?: string): void => {
        for (const table of tables) {
          if (onlyTable !== undefined && table.name.toLowerCase() !== onlyTable.toLowerCase()) continue;
          for (const column of table.columns) {
            const insertText = `${tableRef(table.name)}${bracketRef(column.name)}`;
            add({ label: { label: insertText, description: column.dataType }, kind: K.Field, insertText, sortText: `2${insertText}` });
          }
        }
      };
      const addMeasures = (onTable?: string): void => {
        for (const measure of measures) {
          if (measure.name.toLowerCase() === self) continue;
          if (onTable !== undefined && measure.table.toLowerCase() !== onTable.toLowerCase()) continue;
          const insertText = bracketRef(measure.name);
          add({
            label: { label: insertText, description: `measure on ${measure.table}` },
            kind: K.Method,
            insertText,
            documentation: { value: "```dax\n" + measure.formula + "\n```" },
            sortText: `1${measure.name}`,
          });
        }
        for (const name of analysis.definedMeasures) {
          if (measures.some((one) => one.name.toUpperCase() === name)) continue;
          const insertText = `[${name}]`;
          add({ label: { label: insertText, description: "defined in this query" }, kind: K.Method, insertText, sortText: `1${name}` });
        }
      };

      if (at.kind === "bracket" && at.table !== undefined) {
        addColumns(at.table);
        addMeasures(at.table);
        return { suggestions };
      }
      if (at.kind === "bracket") {
        addMeasures();
        const seen = new Set<string>();
        for (const table of tables) {
          for (const column of table.columns) {
            if (seen.has(column.name.toLowerCase())) continue;
            seen.add(column.name.toLowerCase());
            const insertText = bracketRef(column.name);
            add({ label: { label: insertText, description: `column of ${table.name}` }, kind: K.Field, insertText, sortText: `3${column.name}` });
          }
        }
        return { suggestions };
      }
      if (at.kind === "quoted") {
        for (const table of tables) {
          const insertText = `'${table.name.replace(/'/g, "''")}'`;
          add({ label: { label: insertText, description: "table" }, kind: K.Class, insertText, sortText: `0${table.name}` });
        }
        addColumns();
        return { suggestions };
      }

      // A bare name: functions, keywords, variables, tables, measures, columns.
      for (const fn of context.functions?.values() ?? []) {
        add({
          label: fn.group ? { label: fn.name, description: fn.group.toLowerCase() } : fn.name,
          kind: K.Function,
          insertText: `${fn.name}($0)`,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          filterText: fn.name,
          documentation: { value: functionDocs(fn) },
          command: { id: "editor.action.triggerParameterHints", title: "" },
          sortText: `4${fn.name}`,
        });
      }
      for (const word of DAX_KEYWORDS) {
        add({ label: word, kind: K.Keyword, insertText: word, sortText: `5${word}`, ...(KEYWORD_DOCS[word] ? { documentation: KEYWORD_DOCS[word] } : {}) });
      }
      for (const [name, at2] of analysis.variables) {
        if (at2 >= offset) continue;
        const original = text.slice(at2, at2 + name.length);
        add({ label: { label: original, description: "variable" }, kind: K.Variable, insertText: original, sortText: `0${name}` });
      }
      for (const table of tables) {
        const insertText = tableRef(table.name);
        add({ label: { label: insertText, description: `table, ${table.columns.length} columns` }, kind: K.Class, insertText, sortText: `1${table.name}` });
      }
      addMeasures();
      addColumns();
      return { suggestions };
    },
  });

  monaco.languages.registerHoverProvider(DAX_LANGUAGE_ID, {
    provideHover(model, position) {
      const context = modelContext(model);
      const analysis = analyzeDax(model.getValue(), context);
      const ref = referenceAt(analysis, model.getOffsetAt(position));
      if (!ref) return null;
      const a = model.getPositionAt(ref.start);
      const b = model.getPositionAt(ref.end);
      const range = new monaco.Range(a.lineNumber, a.column, b.lineNumber, b.column);
      const key = ref.name.toLowerCase();
      const tables = context.model?.tables ?? [];
      const measures = context.model?.measures ?? [];

      if (ref.kind === "function") {
        const fn = context.functions?.get(ref.name.toUpperCase());
        return fn ? { range, contents: [{ value: functionDocs(fn) }] } : null;
      }
      if (ref.kind === "keyword") {
        const doc = KEYWORD_DOCS[ref.name.toUpperCase()];
        return doc ? { range, contents: [{ value: `**${ref.name.toUpperCase()}**` }, { value: doc }] } : null;
      }
      if (ref.kind === "variable") {
        return { range, contents: [{ value: `**${ref.name}** (variable)` }] };
      }
      if (ref.kind === "table" || ref.kind === "name") {
        const table = tables.find((one) => one.name.toLowerCase() === key);
        if (!table) return null;
        const rows = typeof table.rows === "number" ? `, ${table.rows.toLocaleString()} rows` : "";
        const cols = table.columns.map((one) => `- \`${one.name}\` ${one.dataType}`).join("\n");
        const onIt = measures.filter((one) => one.table.toLowerCase() === key).map((one) => `\`[${one.name}]\``).join(", ");
        return {
          range,
          contents: [
            { value: `**${tableRef(table.name)}** (table${rows})` },
            { value: cols || "_no columns_" },
            ...(onIt ? [{ value: `Measures: ${onIt}` }] : []),
          ],
        };
      }
      // A column, or a bracketed name that is a measure or a column.
      const measure = measures.find((one) => one.name.toLowerCase() === key);
      if (measure && (ref.kind === "measure" || !tables.find((one) => one.name.toLowerCase() === ref.table?.toLowerCase())?.columns.some((c) => c.name.toLowerCase() === key))) {
        return {
          range,
          contents: [
            { value: `**[${measure.name}]** (measure on ${tableRef(measure.table)}${measure.format ? `, ${measure.format}` : ""})` },
            { value: "```dax\n" + measure.formula + "\n```" },
            ...(measure.description ? [{ value: measure.description }] : []),
          ],
        };
      }
      const owners = tables.filter((one) => (ref.table === undefined || one.name.toLowerCase() === ref.table.toLowerCase())
        && one.columns.some((c) => c.name.toLowerCase() === key));
      if (owners.length === 0) return null;
      return {
        range,
        contents: owners.map((table) => ({
          value: `**${tableRef(table.name)}${bracketRef(ref.name)}** (column, ${table.columns.find((c) => c.name.toLowerCase() === key)!.dataType})`,
        })),
      };
    },
  });

  monaco.languages.registerSignatureHelpProvider(DAX_LANGUAGE_ID, {
    signatureHelpTriggerCharacters: ["(", ","],
    signatureHelpRetriggerCharacters: [","],
    provideSignatureHelp(model, position) {
      const context = modelContext(model);
      const call = callAt(model.getValue(), model.getOffsetAt(position));
      if (!call) return null;
      const fn = context.functions?.get(call.name.toUpperCase());
      if (!fn) return null;
      // The label with each parameter's place in it, as Monaco wants them marked.
      const head = `${fn.name.toUpperCase()}(`;
      let label = head;
      const parameters: monaco.languages.ParameterInformation[] = [];
      fn.parameters.forEach((p, i) => {
        if (i > 0) label += ", ";
        const shown = `${p.optional ? "[" : ""}${p.name}${p.repeatable ? ", ..." : ""}${p.optional ? "]" : ""}`;
        const start = label.length;
        label += shown;
        parameters.push(p.description ? { label: [start, start + shown.length], documentation: p.description } : { label: [start, start + shown.length] });
      });
      label += ")";
      return {
        value: {
          signatures: [fn.description ? { label, documentation: fn.description, parameters } : { label, parameters }],
          activeSignature: 0,
          activeParameter: Math.max(0, parameterIndexFor(fn, call.argument)),
        },
        dispose: () => {},
      };
    },
  });

  monaco.languages.registerDocumentFormattingEditProvider(DAX_LANGUAGE_ID, {
    displayName: "DAX",
    provideDocumentFormattingEdits(model) {
      const text = model.getValue();
      const formatted = formatDax(text, { indent: formatIndent() });
      return formatted === text ? [] : [{ range: model.getFullModelRange(), text: formatted }];
    },
  });

  for (const model of monaco.editor.getModels()) watch(model);
  monaco.editor.onDidCreateModel(watch);
}
