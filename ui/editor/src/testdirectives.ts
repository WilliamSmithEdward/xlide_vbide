/*
 * Completion for VBA comment directives (`'@Region`, `'@End Region`, test directives, Rubberduck
 * annotations, and XLIDE analysis suppression directives). Registered BESIDE the host completion
 * provider - Monaco merges providers - so comment lines gain directive completions without costing
 * code lines anything.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import {
  computeDirectiveCompletions,
  type DirectiveSuggestionKind,
} from "./directivecompletions.js";
import { uiT } from "./i18n.js";

function toMonacoKind(kind: DirectiveSuggestionKind): monaco.languages.CompletionItemKind {
  switch (kind) {
    case "enumMember":
      return monaco.languages.CompletionItemKind.EnumMember;
    case "property":
      return monaco.languages.CompletionItemKind.Property;
    default:
      return monaco.languages.CompletionItemKind.Keyword;
  }
}

export function registerTestDirectiveCompletion(languageId: string): void {
  monaco.languages.registerCompletionItemProvider(languageId, {
    triggerCharacters: ["@", "-", " ", ",", ":"],
    provideCompletionItems(model, position) {
      const line = model.getLineContent(position.lineNumber);
      const items = computeDirectiveCompletions(line, position.column);
      return {
        suggestions: items.map((item) => ({
          label: item.label,
          kind: toMonacoKind(item.kind),
          detail: uiT(item.detailKey),
          insertText: item.insertText,
          ...(item.isSnippet
            ? { insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet }
            : {}),
          range: new monaco.Range(
            position.lineNumber,
            item.startColumn,
            position.lineNumber,
            item.endColumn,
          ),
        })),
      };
    },
  });
}
