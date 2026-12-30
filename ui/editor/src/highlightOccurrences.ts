import type * as monaco from "monaco-editor";

/**
 * Maps XLIDE's `highlightOccurrences` setting (#609) to Monaco editor options.
 * Turning it off disables both automatic word-under-cursor highlighting (`occurrencesHighlight`)
 * and selection-match highlighting (`selectionHighlight`) while leaving Find (Ctrl+F) untouched.
 */
export function highlightOccurrencesOptions(enabled: boolean): {
  occurrencesHighlight: "singleFile" | "off";
  selectionHighlight: boolean;
} {
  return {
    occurrencesHighlight: enabled ? "singleFile" : "off",
    selectionHighlight: enabled,
  };
}

const OCCURRENCE_HIGHLIGHT_CLASSES = new Set([
  "wordHighlight",
  "wordHighlightStrong",
  "wordHighlightText",
  "selectionHighlight",
]);

/**
 * Removes any stale Monaco occurrence or selection highlight decorations left on models
 * (including background tabs that are not currently attached to a visible editor, which
 * Monaco's `WordHighlighter._removeAllDecorations` skips) without touching Find matches or
 * other editor decorations (#609).
 */
export function clearAllModelOccurrenceHighlights(
  models: readonly Pick<monaco.editor.ITextModel, "getAllDecorations" | "deltaDecorations">[],
): void {
  for (const model of models) {
    const staleIds: string[] = [];
    for (const decoration of model.getAllDecorations()) {
      const className = decoration.options.className;
      if (className && OCCURRENCE_HIGHLIGHT_CLASSES.has(className)) {
        staleIds.push(decoration.id);
      }
    }
    if (staleIds.length > 0) {
      model.deltaDecorations(staleIds, []);
    }
  }
}

/**
 * Nudges Monaco's SelectionHighlighter and WordHighlighter after updating editor options so
 * toggling `highlightOccurrences` clears stale selection highlights immediately when disabled
 * and restores highlights immediately when enabled in a focused editor (#609).
 */
export function syncHighlightOccurrences(
  editor: monaco.editor.IStandaloneCodeEditor,
  enabled: boolean,
): void {
  const selectionHighlighter = editor.getContribution("editor.contrib.selectionHighlighter") as {
    _update?: () => void;
  } | null;
  selectionHighlighter?._update?.();

  const wordHighlighterContrib = editor.getContribution("editor.contrib.wordHighlighter") as {
    wordHighlighter?: {
      constructor?: {
        query?: unknown;
        storedDecorationIDs?: { clear?: () => void };
      };
      runDelayer?: { cancel?: () => void };
      _stopAll?: () => void;
      restore?: (delay?: number) => void;
    } | null;
  } | null;
  const wordHighlighter = wordHighlighterContrib?.wordHighlighter;

  if (!enabled) {
    // Monaco's WordHighlighter stores the last highlighted word in a static `WordHighlighter.query`
    // field and caches model decoration IDs in `WordHighlighter.storedDecorationIDs`, both of which
    // `_stopAll()` leaves partially populated when `occurrencesHighlight` switches to `"off"`.
    // Both `onDidChangeModel` (tab switches) and `new WordHighlighter(...)` (split groups) check
    // `if (WordHighlighter.query)` without checking `occurrencesHighlightEnablement === "off"`,
    // and `_stopAll()` does not cancel `runDelayer` (scheduled by `onDidFocusEditorText`), which
    // would otherwise resurrect stale highlights after turning the setting off (#609).
    wordHighlighter?.runDelayer?.cancel?.();
    if (wordHighlighter?.constructor) {
      if ("query" in wordHighlighter.constructor) {
        wordHighlighter.constructor.query = null;
      }
      wordHighlighter.constructor.storedDecorationIDs?.clear?.();
    }
    wordHighlighter?._stopAll?.();
    return;
  }

  if (editor.hasTextFocus()) {
    wordHighlighter?.restore?.(0);
  }
}
