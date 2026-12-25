/*
 * Offers the developer's snippets in the completion list (#256).
 *
 * A provider of its own, beside the one that asks the engine: a snippet needs nothing from the
 * analyzer, so it is offered in any module on screen and while the engine is busy or down.
 * Monaco does the matching against what is typed; this only decides whether the caret is
 * somewhere a snippet makes sense, and says what each one is.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { uiT } from "./i18n.js";
import { indentSnippetBlankLines } from "./smartenteroptions.js";
import { effectiveSnippets, snippetWordAt, startsStatement, type Snippet } from "./snippets.js";

/** What the list shows for one snippet. Exported for the api's `act snippets`, which lists them. */
export function snippetSuggestion(
  snippet: Snippet,
  range: monaco.IRange,
  leads = true,
): monaco.languages.CompletionItem {
  const description = snippet.description || uiT("ui.vbide.snippets.defaultDescription");
  return {
    label: { label: snippet.keyword, description },
    kind: monaco.languages.CompletionItemKind.Snippet,
    detail: description,
    documentation: { value: "```vba\n" + snippet.body + "\n```" },
    insertText: indentSnippetBlankLines(snippet.body),
    insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
    filterText: snippet.keyword,
    // Where a statement starts, ahead of a name spelled the same way: the developer chose
    // this keyword to mean this. Inside a statement it takes its place among the names.
    sortText: leads ? `!${snippet.keyword.toLowerCase()}` : snippet.keyword.toLowerCase(),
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
      const all = effectiveSnippets();
      if (all.length === 0 || skip(model)) {
        return { suggestions: [] };
      }

      const before = model.getLineContent(position.lineNumber).slice(0, position.column - 1);
      const word = snippetWordAt(before);
      if (word === null) {
        return { suggestions: [] };
      }

      // Inside a statement with nothing typed, the list was asked for a name: a type after
      // `As`, a value after `=`. The whole snippet list at the head of that answers a question
      // nobody asked. A keyword typed there is still offered, among the names it sits beside.
      const leads = startsStatement(before);
      if (!leads && word.length === 0) {
        return { suggestions: [] };
      }

      const range = new monaco.Range(
        position.lineNumber,
        position.column - word.length,
        position.lineNumber,
        position.column,
      );
      return { suggestions: all.map((snippet) => snippetSuggestion(snippet, range, leads)) };
    },
  });
}
