/*
 * Python, for the code inside Python in Excel cells.
 *
 * The page loads Monaco's editor without its language bundle, so the grammar is Monaco's own
 * Python definition, registered here by hand. On top of it, completion offers what a Python cell
 * has that plain Python does not: xl(), which reads a range, a table or a name from the workbook,
 * and the libraries Excel imports before any cell runs.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { conf, language } from "monaco-editor/languages/definitions/python/python.js";

export const PYTHON_LANGUAGE_ID = "python";

let registered = false;

/** Names Excel imports for every Python cell (its default initialization). */
const PRELOADED: readonly { name: string; detail: string }[] = [
  { name: "pd", detail: "pandas, imported by Excel" },
  { name: "np", detail: "numpy, imported by Excel" },
  { name: "plt", detail: "matplotlib.pyplot, imported by Excel" },
  { name: "sns", detail: "seaborn, imported by Excel" },
  { name: "sm", detail: "statsmodels.api, imported by Excel" },
];

export function registerPythonLanguage(): void {
  if (registered) return;
  registered = true;

  if (!monaco.languages.getLanguages().some((one) => one.id === PYTHON_LANGUAGE_ID)) {
    monaco.languages.register({ id: PYTHON_LANGUAGE_ID, aliases: ["Python", "py"], extensions: [".py"] });
  }
  monaco.languages.setMonarchTokensProvider(PYTHON_LANGUAGE_ID, language as monaco.languages.IMonarchLanguage);
  monaco.languages.setLanguageConfiguration(PYTHON_LANGUAGE_ID, conf as monaco.languages.LanguageConfiguration);

  monaco.languages.registerCompletionItemProvider(PYTHON_LANGUAGE_ID, {
    provideCompletionItems(model, position) {
      const word = model.getWordUntilPosition(position);
      const range = new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn);
      const suggestions: monaco.languages.CompletionItem[] = [
        {
          label: "xl",
          kind: monaco.languages.CompletionItemKind.Function,
          detail: "xl(source, headers=False)",
          documentation: "Reads cells, a table or a defined name from the workbook: xl(\"A1:B10\", headers=True), "
            + "xl(\"Table1[#All]\", headers=True), xl(\"Sheet2!C3\").",
          insertText: "xl(\"${1:A1:B10}\"${2:, headers=True})",
          insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
          range,
        },
        ...PRELOADED.map((one) => ({
          label: one.name,
          kind: monaco.languages.CompletionItemKind.Module,
          detail: one.detail,
          insertText: one.name,
          range,
        })),
      ];
      return { suggestions };
    },
  });
}
