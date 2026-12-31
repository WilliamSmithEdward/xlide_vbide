import * as monaco from "monaco-editor/editor/editor.api.js";

interface DismissedTrackerRecord {
  model: monaco.editor.ITextModel;
  items: Array<{ id: string; wasEmpty: boolean; token: number }>;
}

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
    DismissedTrackerRecord
  >();
  private nextDismissedToken = 0;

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
      for (const editor of [...this.dismissedTrackersBy.keys()]) {
        this.clearDismissed(editor);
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
    this.clearDismissed(editor);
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
    const record = this.dismissedTrackersBy.get(editor);
    if (!record) {
      return;
    }
    if (!record.model.isDisposed() && record.items.length > 0) {
      record.model.deltaDecorations(
        record.items.map((item) => item.id),
        [],
      );
    }
    this.dismissedTrackersBy.delete(editor);
  }

  addDismissedRange(editor: monaco.editor.IStandaloneCodeEditor, range: monaco.IRange): number {
    const model = editor.getModel();
    if (!model || model.isDisposed()) {
      return 0;
    }
    const existing = this.dismissedTrackersBy.get(editor);
    if (existing && existing.model !== model) {
      this.clearDismissed(editor);
    }
    const surviving: Array<{ range: monaco.Range; wasEmpty: boolean; token: number }> = [];
    const current = this.dismissedTrackersBy.get(editor);
    if (current && current.model === model) {
      for (const item of current.items) {
        const liveRange = model.getDecorationRange(item.id);
        if (liveRange && (item.wasEmpty || !liveRange.isEmpty())) {
          surviving.push({ range: liveRange, wasEmpty: item.wasEmpty, token: item.token });
        }
      }
    }
    const lifted = monaco.Range.lift(range);
    const token = ++this.nextDismissedToken;
    surviving.push({ range: lifted, wasEmpty: lifted.isEmpty(), token });
    const prevIds = current && current.model === model ? current.items.map((i) => i.id) : [];
    const nextIds = model.deltaDecorations(
      prevIds,
      surviving.map((s) => ({
        range: s.range,
        options: {
          stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
        },
      })),
    );
    this.dismissedTrackersBy.set(editor, {
      model,
      items: surviving.map((s, idx) => ({
        id: nextIds[idx]!,
        wasEmpty: s.wasEmpty,
        token: s.token,
      })),
    });
    return token;
  }

  getDismissedRanges(editor: monaco.editor.IStandaloneCodeEditor): monaco.Range[] {
    const model = editor.getModel();
    const record = this.dismissedTrackersBy.get(editor);
    if (!model || model.isDisposed() || !record || record.model !== model) {
      return [];
    }
    const ranges: monaco.Range[] = [];
    for (const item of record.items) {
      const r = model.getDecorationRange(item.id);
      if (r && (item.wasEmpty || !r.isEmpty())) {
        ranges.push(r);
      }
    }
    return ranges;
  }

  getDismissedRangesByToken(
    editor: monaco.editor.IStandaloneCodeEditor,
  ): Map<number, monaco.Range> {
    const out = new Map<number, monaco.Range>();
    const model = editor.getModel();
    const record = this.dismissedTrackersBy.get(editor);
    if (!model || model.isDisposed() || !record || record.model !== model) {
      return out;
    }
    for (const item of record.items) {
      const r = model.getDecorationRange(item.id);
      if (r && (item.wasEmpty || !r.isEmpty())) {
        out.set(item.token, r);
      }
    }
    return out;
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
