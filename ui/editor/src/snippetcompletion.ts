/*
 * Offers the developer's snippets in the completion list (#256).
 *
 * A provider of its own, beside the one that asks the engine: a snippet needs nothing from the
 * analyzer, so it is offered in any module on screen and while the engine is busy or down.
 * Monaco does the matching against what is typed; this only decides whether the caret is
 * somewhere a snippet makes sense, and says what each one is.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { snippets, snippetWordAt, type Snippet } from "./snippets.js";

/** What the list shows for one snippet. Exported for the api's `act snippets`, which lists them. */
export function snippetSuggestion(snippet: Snippet, range: monaco.IRange): monaco.languages.CompletionItem {
  return {
    label: { label: snippet.keyword, description: snippet.description || "Snippet" },
    kind: monaco.languages.CompletionItemKind.Snippet,
    detail: snippet.description || "Snippet",
    documentation: { value: "```vba\n" + snippet.body + "\n```" },
    insertText: snippet.body,
    insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
    filterText: snippet.keyword,
    // Ahead of a name spelled the same way: the developer chose this keyword to mean this.
    sortText: `!${snippet.keyword.toLowerCase()}`,
    range,
  };
}

/**
 * Registers the provider. `skip` names the models that take no snippets: the Immediate
 * window's entry line runs one statement and has nowhere to put a block.
 */
export function registerSnippetCompletion(
  languageId: string,
  skip: (model: monaco.editor.ITextModel) => boolean,
): void {
  monaco.languages.registerCompletionItemProvider(languageId, {
    provideCompletionItems(model, position) {
      const all = snippets();
      if (all.length === 0 || skip(model)) {
        return { suggestions: [] };
      }

      const before = model.getLineContent(position.lineNumber).slice(0, position.column - 1);
      const word = snippetWordAt(before);
      if (word === null) {
        return { suggestions: [] };
      }

      const range = new monaco.Range(
        position.lineNumber, position.column - word.length, position.lineNumber, position.column);
      return { suggestions: all.map((snippet) => snippetSuggestion(snippet, range)) };
    },
  });
}
