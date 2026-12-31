import * as monaco from "monaco-editor/editor/editor.api.js";

/**
 * Manages Monaco decoration collections per editor for search matches, the active match,
 * visual scope bounds, and tracked selection ranges.
 */
export class SearchDecorations {
  private readonly decorationsBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();
  private readonly currentDecorationsBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();
  private readonly scopeDecorationsBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();
  private readonly selectionTrackersBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();
  private readonly dismissedTrackersBy = new Map<
    monaco.editor.IStandaloneCodeEditor,
    monaco.editor.IEditorDecorationsCollection
  >();

  private getCollection(
    map: Map<monaco.editor.IStandaloneCodeEditor, monaco.editor.IEditorDecorationsCollection>,
    editor: monaco.editor.IStandaloneCodeEditor,
  ): monaco.editor.IEditorDecorationsCollection {
    let collection = map.get(editor);
    if (!collection) {
      collection = editor.createDecorationsCollection([]);
      map.set(editor, collection);
    }
    return collection;
  }

  clearAll(clearTrackedSelection = false): void {
    for (const collection of this.decorationsBy.values()) {
      collection.clear();
    }
    for (const collection of this.currentDecorationsBy.values()) {
      collection.clear();
    }
    for (const collection of this.scopeDecorationsBy.values()) {
      collection.clear();
    }
    if (clearTrackedSelection) {
      for (const collection of this.selectionTrackersBy.values()) {
        collection.clear();
      }
      for (const collection of this.dismissedTrackersBy.values()) {
        collection.clear();
      }
    }
  }

  disposeEditor(editor: monaco.editor.IStandaloneCodeEditor): void {
    this.decorationsBy.get(editor)?.clear();
    this.decorationsBy.delete(editor);
    this.currentDecorationsBy.get(editor)?.clear();
    this.currentDecorationsBy.delete(editor);
    this.scopeDecorationsBy.get(editor)?.clear();
    this.scopeDecorationsBy.delete(editor);
    this.selectionTrackersBy.get(editor)?.clear();
    this.selectionTrackersBy.delete(editor);
    this.dismissedTrackersBy.get(editor)?.clear();
    this.dismissedTrackersBy.delete(editor);
  }

  clearMatches(editor: monaco.editor.IStandaloneCodeEditor): void {
    this.getCollection(this.decorationsBy, editor).clear();
    this.getCollection(this.currentDecorationsBy, editor).clear();
  }

  clearScope(editor: monaco.editor.IStandaloneCodeEditor): void {
    this.getCollection(this.scopeDecorationsBy, editor).clear();
  }

  clearSelectionTrackers(editor: monaco.editor.IStandaloneCodeEditor): void {
    this.getCollection(this.selectionTrackersBy, editor).clear();
  }

  setSelectionTrackers(
    editor: monaco.editor.IStandaloneCodeEditor,
    ranges: readonly monaco.Range[],
  ): void {
    this.getCollection(this.selectionTrackersBy, editor).set(
      ranges.map((range) => ({
        range,
        options: {
          stickiness: monaco.editor.TrackedRangeStickiness.AlwaysGrowsWhenTypingAtEdges,
        },
      })),
    );
  }

  getTrackedSelectionRanges(editor: monaco.editor.IStandaloneCodeEditor): monaco.Range[] {
    return this.getCollection(this.selectionTrackersBy, editor)
      .getRanges()
      .filter((r) => !r.isEmpty());
  }

  clearDismissed(editor: monaco.editor.IStandaloneCodeEditor): void {
    this.getCollection(this.dismissedTrackersBy, editor).clear();
  }

  addDismissedRange(editor: monaco.editor.IStandaloneCodeEditor, range: monaco.IRange): void {
    const existing = this.getDismissedRanges(editor);
    existing.push(monaco.Range.lift(range));
    this.getCollection(this.dismissedTrackersBy, editor).set(
      existing.map((r) => ({
        range: r,
        options: {
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        },
      })),
    );
  }

  getDismissedRanges(editor: monaco.editor.IStandaloneCodeEditor): monaco.Range[] {
    return this.getCollection(this.dismissedTrackersBy, editor)
      .getRanges()
      .filter((r) => !r.isEmpty());
  }

  setScopeDecorations(
    editor: monaco.editor.IStandaloneCodeEditor,
    decorations: monaco.editor.IModelDeltaDecoration[],
  ): void {
    this.getCollection(this.scopeDecorationsBy, editor).set(decorations);
  }

  getScopeRange(editor: monaco.editor.IStandaloneCodeEditor, index: number): monaco.Range | null {
    return this.getCollection(this.scopeDecorationsBy, editor).getRange(index);
  }

  setMatches(
    editor: monaco.editor.IStandaloneCodeEditor,
    matches: readonly { readonly range: monaco.Range }[],
    currentIndex: number,
  ): void {
    this.getCollection(this.decorationsBy, editor).set(
      matches.map((match) => ({
        range: match.range,
        options: {
          className: "findMatch",
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
          overviewRuler: {
            color: { id: "editorOverviewRuler.findMatchForeground" },
            position: monaco.editor.OverviewRulerLane.Center,
          },
        },
      })),
    );
    this.setCurrentMatch(editor, currentIndex >= 0 ? matches[currentIndex] : undefined);
  }

  setCurrentMatch(
    editor: monaco.editor.IStandaloneCodeEditor,
    active: { readonly range: monaco.Range } | undefined,
  ): void {
    this.getCollection(this.currentDecorationsBy, editor).set(
      active
        ? [
            {
              range: active.range,
              options: {
                className: "currentFindMatch",
                zIndex: 1,
                stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
                overviewRuler: {
                  color: { id: "editorOverviewRuler.findMatchForeground" },
                  position: monaco.editor.OverviewRulerLane.Center,
                },
              },
            },
          ]
        : [],
    );
  }
}
