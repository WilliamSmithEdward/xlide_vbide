/*
 * MDX in Monaco: colours, completion of the cube's dimensions, hierarchies, levels and measures
 * as dotted paths, of the engine's functions and of the methods a path takes (.Children,
 * .CurrentMember), hovers that say what a name is, signature help with each of a function's forms,
 * the formatter, and squiggles from the checks in mdxAnalysis.
 *
 * The cube and the functions come from the engine in Excel (MDSCHEMA rowsets), so what is offered
 * is what this workbook's Data Model has and this engine runs.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  analyzeMdx,
  mdxCallAt,
  mdxCompletionContextAt,
  mdxParametersOf,
  mdxReferenceAt,
  mdxSignatureText,
  type MdxCheckContext,
  type MdxFunctionForm,
  type MdxProblem,
} from "./mdxAnalysis.js";
import { formatMdx } from "./mdxFormat.js";
import { MDX_KEYWORDS, mdxName } from "./mdxLexer.js";

export const MDX_LANGUAGE_ID = "mdx";
export const MDX_URI_SCHEME = "xlide-mdx";
export const MDX_MARKER_OWNER = "xlide-mdx";

/** Extra for the hover of a set: its formula, when it is one of the PivotTable's. */
export interface MdxSetLookup {
  (model: monaco.editor.ITextModel, name: string): string | null;
}

let contextOf: (model: monaco.editor.ITextModel) => MdxCheckContext | null = () => null;
let setFormulaOf: MdxSetLookup = () => null;
let formatIndent: () => number = () => 4;
let registered = false;
const timers = new WeakMap<monaco.editor.ITextModel, ReturnType<typeof setTimeout>>();

export function setMdxContextProvider(provider: (model: monaco.editor.ITextModel) => MdxCheckContext | null, sets?: MdxSetLookup): void {
  contextOf = provider;
  if (sets) setFormulaOf = sets;
}

export function setMdxFormatIndent(indent: () => number): void {
  formatIndent = indent;
}

const isMdxModel = (model: monaco.editor.ITextModel): boolean => model.uri.scheme === MDX_URI_SCHEME;

function modelContext(model: monaco.editor.ITextModel): MdxCheckContext {
  return contextOf(model) ?? { cube: null, functions: null, kind: "query" };
}

export function validateMdxModel(model: monaco.editor.ITextModel): readonly MdxProblem[] {
  if (model.isDisposed()) return [];
  const { problems } = analyzeMdx(model.getValue(), modelContext(model));
  monaco.editor.setModelMarkers(model, MDX_MARKER_OWNER, problems.map((one) => {
    const start = model.getPositionAt(one.start);
    const end = model.getPositionAt(one.end);
    return {
      severity: one.severity === "error" ? monaco.MarkerSeverity.Error : monaco.MarkerSeverity.Warning,
      message: one.message,
      startLineNumber: start.lineNumber,
      startColumn: start.column,
      endLineNumber: end.lineNumber,
      endColumn: end.column,
      source: "MDX",
    };
  }));
  return problems;
}

export function revalidateMdxModels(): void {
  for (const model of monaco.editor.getModels()) {
    if (isMdxModel(model)) validateMdxModel(model);
  }
}

/** Puts Excel's refusal on a model, where it said the formula went wrong. */
export function markMdxRefusal(model: monaco.editor.ITextModel, message: string, line: number, column: number): void {
  const lineNumber = Math.min(Math.max(1, line), model.getLineCount());
  const maxColumn = model.getLineMaxColumn(lineNumber);
  const startColumn = Math.min(Math.max(1, column), maxColumn);
  monaco.editor.setModelMarkers(model, `${MDX_MARKER_OWNER}-excel`, [{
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
  if (!isMdxModel(model)) return;
  const schedule = (): void => {
    const pending = timers.get(model);
    if (pending) clearTimeout(pending);
    timers.set(model, setTimeout(() => validateMdxModel(model), 250));
  };
  model.onDidChangeContent(() => {
    monaco.editor.setModelMarkers(model, `${MDX_MARKER_OWNER}-excel`, []);
    schedule();
  });
  schedule();
}

const KEYWORD_DOCS: Readonly<Record<string, string>> = {
  SELECT: "Starts a query: the sets on its axes, ON COLUMNS, ON ROWS (or ON 0, ON 1...).",
  FROM: "The cube the query reads. A workbook's Data Model is the cube [Model].",
  WHERE: "The slicer: a tuple or set that filters every cell of the query.",
  WITH: "Starts the members and sets the query defines for itself: MEMBER [Measures].[X] AS ..., SET [Y] AS ...",
  MEMBER: "Defines a calculated member for this query: MEMBER [Measures].[Twice] AS [Measures].[Total Amount] * 2.",
  SET: "Defines a named set for this query: SET [Top Two] AS TOPCOUNT(...).",
  NON: "NON EMPTY drops the axis's tuples whose cells are all empty.",
  EMPTY: "NON EMPTY drops the axis's tuples whose cells are all empty.",
  ON: "Puts a set on an axis: ON COLUMNS, ON ROWS, ON 2...",
  DIMENSION: "DIMENSION PROPERTIES asks for the members' properties as columns: MEMBER_UNIQUE_NAME, MEMBER_KEY...",
  PROPERTIES: "DIMENSION PROPERTIES asks for the members' properties as columns; CELL PROPERTIES for the cells' (VALUE, FORMATTED_VALUE).",
  CELL: "CELL PROPERTIES names the cell properties the query returns.",
  EXISTING: "Evaluates a set in the current context: EXISTING [Sales].[Region].Members.",
  SOLVE_ORDER: "Which calculated member is worked out first where two meet: the higher solves last.",
  FORMAT_STRING: "How a calculated member's values are shown: FORMAT_STRING = '#,0.00'.",
};

const AXES = ["COLUMNS", "ROWS", "PAGES"];

function formDocs(forms: readonly MdxFunctionForm[]): string {
  const parts = forms.map((form) => "```mdx\n" + mdxSignatureText(form) + "\n```");
  const described = forms.find((one) => one.description)?.description;
  if (described) parts.push(described);
  const group = forms.find((one) => one.group)?.group;
  if (group) parts.push(`_${group.toLowerCase()} function_`);
  return parts.join("\n\n");
}

export function registerMdxLanguage(): void {
  if (registered) return;
  registered = true;

  monaco.languages.register({ id: MDX_LANGUAGE_ID, extensions: [".mdx"], aliases: ["MDX", "mdx"] });

  monaco.languages.setLanguageConfiguration(MDX_LANGUAGE_ID, {
    comments: { lineComment: "--", blockComment: ["/*", "*/"] },
    brackets: [["(", ")"], ["{", "}"], ["[", "]"]],
    autoClosingPairs: [
      { open: "(", close: ")" },
      { open: "{", close: "}" },
      { open: "[", close: "]", notIn: ["string", "comment"] },
      { open: '"', close: '"', notIn: ["string", "comment"] },
    ],
    surroundingPairs: [
      { open: "(", close: ")" },
      { open: "{", close: "}" },
      { open: "[", close: "]" },
      { open: '"', close: '"' },
    ],
    wordPattern: /(-?\d*\.\d\w*)|([A-Za-z_$][\w$]*)/g,
    indentationRules: {
      increaseIndentPattern: /[({]\s*$|^\s*(WITH|SELECT)\s*$/i,
      decreaseIndentPattern: /^\s*[)}]/,
    },
  });

  monaco.languages.setMonarchTokensProvider(MDX_LANGUAGE_ID, {
    ignoreCase: true,
    defaultToken: "",
    keywords: [...MDX_KEYWORDS].map((one) => one.toLowerCase()),
    tokenizer: {
      root: [
        [/\/\/.*$/, "comment"],
        [/--.*$/, "comment"],
        [/\/\*/, "comment", "@comment"],
        [/"/, "string", "@dstring"],
        [/'/, "string", "@sstring"],
        [/&\[/, "number", "@key"],
        [/\[/, "variable", "@bracket"],
        [/\d*\.\d+([eE][-+]?\d+)?/, "number.float"],
        [/\d+([eE][-+]?\d+)?/, "number"],
        [/[A-Za-z_$][\w$]*(?=\s*\()/, { cases: { "@keywords": "keyword", "@default": "predefined" } }],
        [/[A-Za-z_$][\w$]*/, { cases: { "@keywords": "keyword", "@default": "identifier" } }],
        [/[(){}]/, "@brackets"],
        [/[,.]/, "delimiter"],
        [/<=|>=|<>|[=<>+\-*/^:|]/, "operator"],
      ],
      comment: [
        [/[^*]+/, "comment"],
        [/\*\//, "comment", "@pop"],
        [/\*/, "comment"],
      ],
      dstring: [
        [/[^"]+/, "string"],
        [/""/, "string.escape"],
        [/"/, "string", "@pop"],
      ],
      sstring: [
        [/[^']+/, "string"],
        [/''/, "string.escape"],
        [/'/, "string", "@pop"],
      ],
      key: [
        [/[^\]]+/, "number"],
        [/\]\]/, "number"],
        [/\]/, "number", "@pop"],
      ],
      bracket: [
        [/[^\]]+/, "variable"],
        [/\]\]/, "variable"],
        [/\]/, "variable", "@pop"],
      ],
    },
  } as monaco.languages.IMonarchLanguage);

  const K = monaco.languages.CompletionItemKind;

  monaco.languages.registerCompletionItemProvider(MDX_LANGUAGE_ID, {
    triggerCharacters: ["[", "."],
    provideCompletionItems(model, position) {
      const context = modelContext(model);
      const text = model.getValue();
      const offset = model.getOffsetAt(position);
      const at = mdxCompletionContextAt(text, offset);
      if (at.kind === "none") return { suggestions: [] };
      const a = model.getPositionAt(at.replaceStart);
      const b = model.getPositionAt(at.replaceEnd);
      const range = new monaco.Range(a.lineNumber, a.column, b.lineNumber, b.column);
      const cube = context.cube;
      const analysis = analyzeMdx(text, context);
      const suggestions: monaco.languages.CompletionItem[] = [];
      const add = (item: Omit<monaco.languages.CompletionItem, "range">): void => {
        suggestions.push({ ...item, range, filterText: item.filterText ?? item.insertText } as monaco.languages.CompletionItem);
      };
      const lower = (s: string): string => s.toLowerCase();
      const strip = (s: string): string => (s.startsWith("[") && s.endsWith("]") ? s.slice(1, -1).replace(/]]/g, "]") : s);
      const measures = cube?.measures ?? [];
      const visibleMeasures = measures.filter((one) => one.visible);
      const methods = (): void => {
        const seen = new Set<string>();
        for (const fn of context.functions?.values() ?? []) {
          const form = fn.find((one) => one.calledOn);
          if (!form || seen.has(form.name.toUpperCase())) continue;
          seen.add(form.name.toUpperCase());
          const takes = fn.some((one) => one.calledOn && mdxParametersOf(one).length > 0);
          add({
            label: { label: form.name, description: (form.calledOn ?? "").replace(/[«»]/g, "") },
            kind: takes ? K.Method : K.Property,
            insertText: takes ? `${form.name}($0)` : form.name,
            insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
            filterText: form.name,
            documentation: { value: formDocs(fn.filter((one) => one.calledOn)) },
            ...(takes ? { command: { id: "editor.action.triggerParameterHints", title: "" } } : {}),
            sortText: `5${form.name}`,
          });
        }
      };
      // Names after a path's dot are bracketed; typed after a "[", the bracket is already there.
      const child = (name: string, description: string, kind: monaco.languages.CompletionItemKind, sort: string, docs?: string): void => {
        const insertText = mdxName(name);
        add({ label: { label: insertText, description }, kind, insertText, filterText: insertText, sortText: `${sort}${name}`, ...(docs ? { documentation: { value: docs } } : {}) });
      };

      if (at.kind === "member") {
        const head = lower(at.path[0] ?? "");
        if (!at.afterCall && at.path.length === 1 && head === "measures") {
          for (const m of measures) child(m.name, m.visible ? (m.group ? `measure of ${m.group}` : "measure") : "hidden measure", K.Value, m.visible ? "1" : "8");
          for (const defined of analysis.definedMembers) {
            if (!defined.startsWith("measures.")) continue;
            const name = defined.slice("measures.".length);
            if (!measures.some((one) => lower(one.name) === name)) child(name, "defined in this query", K.Value, "0");
          }
        } else if (!at.afterCall && at.path.length === 1) {
          for (const h of cube?.hierarchies ?? []) {
            if (lower(strip(h.dimension)) === head) child(h.name, `hierarchy${h.folder ? ` in ${h.folder}` : ""}`, K.Class, "1", h.levels.map((l) => `- \`${l.name}\``).join("\n"));
          }
        } else if (!at.afterCall && at.path.length === 2) {
          const h = cube?.hierarchies.find((one) => lower(strip(one.dimension)) === head && lower(one.name) === lower(at.path[1]!));
          for (const l of h?.levels ?? []) child(l.name, `level ${l.name === "(All)" ? "0, all" : ""}`.trim(), K.Field, "1");
        }
        if (!(text[at.replaceStart] === "[")) methods();
        return { suggestions };
      }

      if (at.kind === "bracket") {
        for (const d of cube?.dimensions ?? []) child(strip(d.name), lower(strip(d.name)) === "measures" ? "the measures" : "dimension", K.Module, "2");
        for (const m of visibleMeasures) {
          const insertText = `[Measures].${mdxName(m.name)}`;
          add({ label: { label: insertText, description: "measure" }, kind: K.Value, insertText, filterText: `[${m.name}`, sortText: `1${m.name}` });
        }
        for (const h of cube?.hierarchies ?? []) {
          const insertText = h.uniqueName;
          add({ label: { label: insertText, description: "hierarchy" }, kind: K.Class, insertText, filterText: `[${h.name}`, sortText: `3${h.name}` });
        }
        for (const set of new Set([...(context.sets ?? []).map(strip), ...analysis.definedSets])) child(set, "named set", K.Variable, "0");
        return { suggestions };
      }

      // A bare word: functions, keywords, then the cube's names in brackets.
      const seenFunctions = new Set<string>();
      for (const fn of context.functions?.values() ?? []) {
        const forms = fn.filter((one) => !one.calledOn);
        const form = forms[0];
        if (!form || seenFunctions.has(form.name.toUpperCase())) continue;
        seenFunctions.add(form.name.toUpperCase());
        add({
          label: form.group ? { label: form.name, description: form.group.toLowerCase() } : form.name,
          kind: K.Function,
          insertText: `${form.name}($0)`,
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          filterText: form.name,
          documentation: { value: formDocs(forms) },
          command: { id: "editor.action.triggerParameterHints", title: "" },
          sortText: `4${form.name}`,
        });
      }
      for (const word of MDX_KEYWORDS) {
        add({ label: word, kind: K.Keyword, insertText: word, sortText: `${AXES.includes(word) ? "3" : "6"}${word}`, ...(KEYWORD_DOCS[word] ? { documentation: KEYWORD_DOCS[word] } : {}) });
      }
      for (const m of visibleMeasures) {
        const insertText = `[Measures].${mdxName(m.name)}`;
        add({ label: { label: insertText, description: "measure" }, kind: K.Value, insertText, filterText: m.name, sortText: `1${m.name}` });
      }
      for (const h of cube?.hierarchies ?? []) {
        add({ label: { label: h.uniqueName, description: "hierarchy" }, kind: K.Class, insertText: h.uniqueName, filterText: `${strip(h.dimension)} ${h.name}`, sortText: `2${h.name}` });
      }
      for (const set of new Set([...(context.sets ?? []).map(strip), ...analysis.definedSets])) {
        add({ label: { label: mdxName(set), description: "named set" }, kind: K.Variable, insertText: mdxName(set), filterText: set, sortText: `0${set}` });
      }
      if (cube) add({ label: { label: mdxName(cube.cube), description: "the cube" }, kind: K.Module, insertText: mdxName(cube.cube), filterText: cube.cube, sortText: `7${cube.cube}` });
      return { suggestions };
    },
  });

  monaco.languages.registerHoverProvider(MDX_LANGUAGE_ID, {
    provideHover(model, position) {
      const context = modelContext(model);
      const analysis = analyzeMdx(model.getValue(), context);
      const ref = mdxReferenceAt(analysis, model.getOffsetAt(position));
      if (!ref) return null;
      const a = model.getPositionAt(ref.start);
      const b = model.getPositionAt(ref.end);
      const range = new monaco.Range(a.lineNumber, a.column, b.lineNumber, b.column);
      const cube = context.cube;
      const lower = (s: string): string => s.toLowerCase();
      const strip = (s: string): string => (s.startsWith("[") && s.endsWith("]") ? s.slice(1, -1).replace(/]]/g, "]") : s);
      const pathText = ref.path.map(mdxName).join(".");

      switch (ref.kind) {
        case "function":
        case "method": {
          const forms = context.functions?.get(ref.name.toUpperCase())?.filter((one) => (ref.kind === "method") === !!one.calledOn);
          const shown = forms && forms.length > 0 ? forms : context.functions?.get(ref.name.toUpperCase());
          return shown && shown.length > 0 ? { range, contents: [{ value: formDocs(shown) }] } : null;
        }
        case "keyword": {
          const doc = KEYWORD_DOCS[ref.name];
          return doc ? { range, contents: [{ value: `**${ref.name}**` }, { value: doc }] } : null;
        }
        case "cube":
          return { range, contents: [{ value: `**${mdxName(ref.name)}** (cube)` }, { value: "A workbook's Data Model is one cube to MDX: its tables are the dimensions, and its measures [Measures]." }] };
        case "measure": {
          const m = cube?.measures.find((one) => lower(one.name) === lower(ref.name));
          if (!m) {
            return analysis.definedMembers.has(`measures.${lower(ref.name)}`) ? { range, contents: [{ value: `**${pathText}** (calculated member of this query)` }] } : null;
          }
          return {
            range,
            contents: [{ value: `**${pathText}** (${m.visible ? "measure" : "hidden measure"}${m.group ? ` of ${m.group}` : ""}${m.folder ? `, in ${m.folder}` : ""})` }],
          };
        }
        case "dimension": {
          if (lower(ref.name) === "measures") return { range, contents: [{ value: `**[Measures]** (${cube?.measures.filter((one) => one.visible).length ?? 0} measures)` }] };
          const own = cube?.hierarchies.filter((h) => lower(strip(h.dimension)) === lower(ref.name)) ?? [];
          return { range, contents: [{ value: `**${mdxName(ref.name)}** (dimension: the table ${ref.name})` }, ...(own.length ? [{ value: own.map((h) => `- \`${mdxName(h.name)}\``).join("\n") }] : [])] };
        }
        case "hierarchy": {
          const h = cube?.hierarchies.find((one) => lower(strip(one.dimension)) === lower(ref.path[0] ?? "") && lower(one.name) === lower(ref.name))
            ?? cube?.hierarchies.find((one) => lower(one.name) === lower(ref.name));
          if (!h) return null;
          return { range, contents: [{ value: `**${h.uniqueName}** (hierarchy${h.folder ? ` in ${h.folder}` : ""})` }, { value: `Levels: ${h.levels.map((l) => `\`${mdxName(l.name)}\``).join(", ")}` }] };
        }
        case "level":
          return { range, contents: [{ value: `**${pathText}** (level)` }, { value: "Its members: .Members; one by key: .&[key]." }] };
        case "set": {
          const formula = setFormulaOf(model, mdxName(ref.name));
          return { range, contents: [{ value: `**${mdxName(ref.name)}** (named set)` }, ...(formula ? [{ value: "```mdx\n" + formula + "\n```" }] : [])] };
        }
        case "member":
          return { range, contents: [{ value: `**${pathText}** (member)` }] };
        default:
          return null;
      }
    },
  });

  monaco.languages.registerSignatureHelpProvider(MDX_LANGUAGE_ID, {
    signatureHelpTriggerCharacters: ["(", ","],
    signatureHelpRetriggerCharacters: [","],
    provideSignatureHelp(model, position) {
      const context = modelContext(model);
      const call = mdxCallAt(model.getValue(), model.getOffsetAt(position));
      if (!call) return null;
      const all = context.functions?.get(call.name.toUpperCase()) ?? [];
      const picked = all.filter((one) => call.method === !!one.calledOn);
      const forms = picked.length > 0 ? picked : all;
      if (forms.length === 0) return null;
      const signatures = forms.map((form) => {
        const label = mdxSignatureText(form);
        const parameters: monaco.languages.ParameterInformation[] = [];
        // Each «Name» in the label is a parameter; Monaco marks it by its place.
        const open = label.indexOf("(");
        const pattern = /«[^»]+»/g;
        for (let m = pattern.exec(label); m; m = pattern.exec(label)) {
          if (m.index > open) parameters.push({ label: [m.index, m.index + m[0].length] });
        }
        return form.description ? { label, documentation: form.description, parameters } : { label, parameters };
      });
      const active = Math.max(0, signatures.findIndex((one) => one.parameters.length > call.argument));
      return {
        value: { signatures, activeSignature: active, activeParameter: call.argument },
        dispose: () => {},
      };
    },
  });

  monaco.languages.registerDocumentFormattingEditProvider(MDX_LANGUAGE_ID, {
    displayName: "MDX",
    provideDocumentFormattingEdits(model) {
      const text = model.getValue();
      const formatted = formatMdx(text, { indent: formatIndent() });
      return formatted === text ? [] : [{ range: model.getFullModelRange(), text: formatted }];
    },
  });

  for (const model of monaco.editor.getModels()) watch(model);
  monaco.editor.onDidCreateModel(watch);
}
