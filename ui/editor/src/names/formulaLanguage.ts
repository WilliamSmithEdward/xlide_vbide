/*
 * Excel formulas, as a defined name holds them: the Name Manager's "Refers to" box, grown into
 * an editor. A definition is English A1 text (what Name.RefersTo reads and writes), which is
 * what is coloured here: strings, sheet-qualified references, cells and ranges, function calls,
 * LAMBDA and LET, error values and logical constants.
 *
 * Completion offers the workbook's other defined names, the one thing a definition refers to
 * that the editor knows and the developer has to remember; LAMBDA parameters are offered inside
 * the LAMBDA that declares them.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";

export const EXCEL_FORMULA_LANGUAGE_ID = "excelformula";

/** One name the completion offers: another defined name in the workbook. */
export interface FormulaNameSuggestion {
  readonly name: string;
  readonly detail: string;
  readonly documentation?: string;
}

let suggest: ((model: monaco.editor.ITextModel) => readonly FormulaNameSuggestion[]) | null = null;

/** Tells completion where a model's workbook names come from. */
export function setFormulaNameSuggestions(
  source: (model: monaco.editor.ITextModel) => readonly FormulaNameSuggestion[],
): void {
  suggest = source;
}

const configuration: monaco.languages.LanguageConfiguration = {
  // A name may hold dots and underscores (STDEV.S, Tax_Rate); a sheet's bang ends a word.
  wordPattern: /[A-Za-z_\\][A-Za-z0-9_.?\\]*/,
  brackets: [
    ["(", ")"],
    ["{", "}"],
    ["[", "]"],
  ],
  autoClosingPairs: [
    { open: "(", close: ")" },
    { open: "{", close: "}" },
    { open: "[", close: "]" },
    { open: "\"", close: "\"", notIn: ["string"] },
  ],
  surroundingPairs: [
    { open: "(", close: ")" },
    { open: "\"", close: "\"" },
  ],
};

const monarch: monaco.languages.IMonarchLanguage = {
  ignoreCase: true,
  defaultToken: "",
  tokenPostfix: ".excelformula",
  keywords: ["LAMBDA", "LET"],
  constants: ["TRUE", "FALSE"],
  tokenizer: {
    root: [
      [/\s+/, "white"],
      [/"/, { token: "string.quote", next: "@string" }],
      // A quoted sheet before its bang: 'My Sheet'!A1.
      [/'(?:[^']|'')*'!/, "type"],
      [/#(?:REF!|NAME\?|N\/A|DIV\/0!|VALUE!|NUM!|NULL!|SPILL!|CALC!|BUSY!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!)/, "constant"],
      // An external workbook in brackets: [Book2.xlsx]Data!A1.
      [/\[[^\]]+\][A-Za-z0-9_.]*!/, "type"],
      // A plain sheet before its bang.
      [/[A-Za-z_][A-Za-z0-9_.]*!/, "type"],
      // Cells, ranges, whole columns and rows.
      [/\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?(?![A-Za-z0-9_.(])/, "variable.defaultLibrary"],
      [/\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![A-Za-z0-9_.(])/, "variable.defaultLibrary"],
      [/\$?\d+:\$?\d+/, "variable.defaultLibrary"],
      // A call: a name right before its parenthesis.
      [/[A-Za-z_][A-Za-z0-9_.]*(?=\s*\()/, {
        cases: {
          "@keywords": "keyword",
          "@default": "function",
        },
      }],
      [/[A-Za-z_\\][A-Za-z0-9_.?\\]*/, {
        cases: {
          "@constants": "constant",
          "@default": "identifier",
        },
      }],
      [/\d*\.\d+(?:[eE][+-]?\d+)?%?|\d+(?:[eE][+-]?\d+)?%?/, "number"],
      [/[{}()[\]]/, "@brackets"],
      [/<>|<=|>=|[-+*/^&=<>%:]/, "operator"],
      [/[,;]/, "delimiter"],
    ],
    string: [
      [/[^"]+/, "string"],
      [/""/, "string.escape"],
      [/"/, { token: "string.quote", next: "@pop" }],
    ],
  },
};

/** The parameters of every LAMBDA whose parenthesis is still open at the offset. */
function lambdaParametersAt(text: string, offset: number): string[] {
  const out: string[] = [];
  const pattern = /LAMBDA\s*\(/gi;
  for (let match = pattern.exec(text); match && match.index < offset; match = pattern.exec(text)) {
    // Walk to the LAMBDA's own close, skipping strings, to see whether the caret is inside it.
    let depth = 1;
    let at = match.index + match[0].length;
    let inString = false;
    let argStart = at;
    const args: string[] = [];
    for (; at < text.length && depth > 0; at++) {
      const ch = text[at];
      if (inString) {
        if (ch === "\"") inString = false;
        continue;
      }
      if (ch === "\"") inString = true;
      else if (ch === "(" || ch === "{" || ch === "[") depth++;
      else if (ch === ")" || ch === "}" || ch === "]") depth--;
      else if (ch === "," && depth === 1) {
        args.push(text.slice(argStart, at).trim());
        argStart = at + 1;
      }
    }
    const closesAfterCaret = depth > 0 || at > offset;
    if (closesAfterCaret) {
      // Every argument but the last is a parameter; the last is the body.
      for (const arg of args) {
        if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(arg)) out.push(arg);
      }
    }
  }
  return out;
}

let registered = false;

export function registerExcelFormulaLanguage(): void {
  if (registered) return;
  registered = true;

  monaco.languages.register({
    id: EXCEL_FORMULA_LANGUAGE_ID,
    aliases: ["Excel formula", "excelformula"],
  });
  monaco.languages.setLanguageConfiguration(EXCEL_FORMULA_LANGUAGE_ID, configuration);
  monaco.languages.setMonarchTokensProvider(EXCEL_FORMULA_LANGUAGE_ID, monarch);

  monaco.languages.registerCompletionItemProvider(EXCEL_FORMULA_LANGUAGE_ID, {
    provideCompletionItems(model, position) {
      const word = model.getWordUntilPosition(position);
      const range = new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn);
      const items: monaco.languages.CompletionItem[] = [];
      for (const parameter of lambdaParametersAt(model.getValue(), model.getOffsetAt(position))) {
        items.push({
          label: parameter,
          kind: monaco.languages.CompletionItemKind.Variable,
          detail: "LAMBDA parameter",
          insertText: parameter,
          range,
          sortText: `0${parameter}`,
        });
      }
      for (const one of suggest?.(model) ?? []) {
        items.push({
          label: one.name,
          kind: monaco.languages.CompletionItemKind.Reference,
          detail: one.detail,
          ...(one.documentation ? { documentation: one.documentation } : {}),
          insertText: one.name,
          range,
          sortText: `1${one.name}`,
        });
      }
      return { suggestions: items };
    },
  });
}
