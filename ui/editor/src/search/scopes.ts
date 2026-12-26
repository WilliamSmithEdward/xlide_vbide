import * as monaco from "monaco-editor/editor/editor.api.js";
import { uiT } from "../i18n.js";
import "../i18nCatalog.js";
import { getModelMParse } from "../powerquery/mLanguage.js";
import {
  describeProcedure,
  procedureAt,
  scanProceduresLines,
  type ProcedureRange,
} from "../procedureat.js";
import { buildNonCodeSpans, type NonCodeSpan } from "../searchreplace.js";
import type { SearchDecorations } from "./decorations.js";
import type {
  CachedNonCodeSpans,
  CachedProcedures,
  ResolvedProcedureScope,
  SearchScope,
} from "./types.js";

export interface LocalScopeTarget {
  readonly searchScope: monaco.IRange | monaco.IRange[] | null;
  readonly emptySelectionScope: boolean;
  readonly badge: {
    readonly icon: "selection" | "symbol-method";
    readonly label: string;
    readonly ranges: readonly monaco.Range[];
  } | null;
}

/**
 * Resolves bounded sub-module search scopes (Selection and Procedure) and maintains
 * version-keyed caches for procedures and non-code spans.
 */
export class SearchScopeResolver {
  private cachedProcedures: CachedProcedures | null = null;
  private cachedNonCode: CachedNonCodeSpans | null = null;

  normalizeSelectionRanges(
    model: monaco.editor.ITextModel,
    ranges: readonly monaco.IRange[],
  ): monaco.Range[] {
    const normalized: monaco.Range[] = [];
    for (const raw of ranges) {
      const r = monaco.Range.lift(raw);
      if (r.isEmpty()) {
        continue;
      }
      // A multi-line drag ending at column 1 of line N+1 visually covers lines start..N, with zero
      // characters selected on line N+1. Trim to the end of line N so line counts, visual scope
      // tint, and edge-growth stickiness match what the developer actually highlighted.
      if (r.endLineNumber > r.startLineNumber && r.endColumn === 1) {
        const endLine = r.endLineNumber - 1;
        normalized.push(
          new monaco.Range(
            r.startLineNumber,
            r.startColumn,
            endLine,
            model.getLineMaxColumn(endLine),
          ),
        );
      } else {
        normalized.push(r);
      }
    }
    return normalized;
  }

  proceduresFor(model: monaco.editor.ITextModel): ProcedureRange[] {
    const uri = model.uri.toString();
    const versionId = model.getVersionId();
    if (
      this.cachedProcedures &&
      this.cachedProcedures.uri === uri &&
      this.cachedProcedures.versionId === versionId
    ) {
      return this.cachedProcedures.procedures;
    }
    const procedures = scanProceduresLines(model.getLineCount(), (ln) => model.getLineContent(ln));
    this.cachedProcedures = { uri, versionId, procedures };
    return procedures;
  }

  nonCodeSpansFor(model: monaco.editor.ITextModel): NonCodeSpan[] {
    const uri = model.uri.toString();
    const versionId = model.getVersionId();
    const languageId = model.getLanguageId();
    if (
      this.cachedNonCode &&
      this.cachedNonCode.uri === uri &&
      this.cachedNonCode.versionId === versionId &&
      this.cachedNonCode.languageId === languageId
    ) {
      return this.cachedNonCode.spans;
    }
    const spans = buildNonCodeSpans(model.getValue(), languageId);
    this.cachedNonCode = { uri, versionId, languageId, spans };
    return spans;
  }

  resolveProcedureScope(
    model: monaco.editor.ITextModel,
    anchorPosition: monaco.Position,
  ): ResolvedProcedureScope {
    const lineCount = Math.max(1, model.getLineCount());
    const clampedLine = Math.min(Math.max(1, anchorPosition.lineNumber), lineCount);
    const clampedPos = new monaco.Position(
      clampedLine,
      Math.min(Math.max(1, anchorPosition.column), model.getLineMaxColumn(clampedLine)),
    );

    if (model.getLanguageId() === "powerquery") {
      const analysis = getModelMParse(model);
      const offset = model.getOffsetAt(clampedPos);
      // Pick the innermost let-step / shared binding containing the caret if one exists.
      let chosen = analysis.topBindings.find(
        (b) => offset >= b.startOffset && offset <= b.endOffset,
      );
      for (const b of analysis.allBindings) {
        if (
          (b.kind === "step" || b.kind === "shared") &&
          offset >= b.startOffset &&
          offset <= b.endOffset
        ) {
          if (!chosen || b.endOffset - b.startOffset < chosen.endOffset - chosen.startOffset) {
            chosen = b;
          }
        }
      }
      if (chosen) {
        const startPos = model.getPositionAt(chosen.startOffset);
        const endPos = model.getPositionAt(chosen.endOffset);
        return {
          range: new monaco.Range(
            startPos.lineNumber,
            1,
            endPos.lineNumber,
            model.getLineMaxColumn(endPos.lineNumber),
          ),
          label: uiT("ui.vbide.search.scopeStep", { name: chosen.name }),
          isDeclarations: false,
        };
      }
      return {
        range: model.getFullModelRange(),
        label: uiT("ui.vbide.search.scopeQuery"),
        isDeclarations: true,
      };
    }

    const procedures = this.proceduresFor(model);
    const proc = procedureAt(procedures, clampedLine);
    if (proc) {
      return {
        range: new monaco.Range(proc.start, 1, proc.end, model.getLineMaxColumn(proc.end)),
        label: describeProcedure(proc),
        isDeclarations: false,
      };
    }

    const firstProc = procedures[0];
    const declEnd = firstProc ? Math.max(1, firstProc.start - 1) : lineCount;
    return {
      range: new monaco.Range(1, 1, declEnd, model.getLineMaxColumn(declEnd)),
      label: "(Declarations)",
      isDeclarations: true,
    };
  }

  buildScopeDecorations(
    model: monaco.editor.ITextModel,
    ranges: readonly monaco.Range[],
  ): monaco.editor.IModelDeltaDecoration[] {
    return ranges.map((range) => {
      const isPartialSingleLine =
        range.startLineNumber === range.endLineNumber &&
        (range.startColumn > 1 || range.endColumn < model.getLineMaxColumn(range.endLineNumber));
      return isPartialSingleLine
        ? {
            range,
            options: {
              className: "search-scope-inline",
              stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
            },
          }
        : {
            range,
            options: {
              isWholeLine: true,
              className: "search-scope-range",
              linesDecorationsClassName: "search-scope-gutter",
              stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
              overviewRuler: {
                color: { id: "editorOverviewRuler.selectionHighlightForeground" },
                position: monaco.editor.OverviewRulerLane.Left,
              },
            },
          };
    });
  }

  describeSelectionRanges(ranges: readonly monaco.Range[]): string {
    if (ranges.length === 0) {
      return uiT("ui.vbide.search.scopeNoSelectionHint");
    }
    if (ranges.length > 1) {
      return uiT("ui.vbide.search.scopeInSelections", { count: ranges.length });
    }
    const r = ranges[0]!;
    if (r.startLineNumber === r.endLineNumber) {
      return uiT("ui.vbide.search.scopeInSelectionSingleLine", {
        line: r.startLineNumber,
        startCol: r.startColumn,
        endCol: r.endColumn,
      });
    }
    const count = r.endLineNumber - r.startLineNumber + 1;
    return uiT("ui.vbide.search.scopeInSelectionLines", {
      count,
      start: r.startLineNumber,
      end: r.endLineNumber,
    });
  }

  describeProcedureBounds(proc: ResolvedProcedureScope): string {
    const start = proc.range.startLineNumber;
    const end = proc.range.endLineNumber;
    if (start === end) {
      return uiT("ui.vbide.search.scopeInProcedureSingleLine", { label: proc.label, line: start });
    }
    return uiT("ui.vbide.search.scopeInProcedureLines", { label: proc.label, start, end });
  }

  resolveLocalScopeTarget(
    scope: SearchScope,
    model: monaco.editor.ITextModel | null,
    editor: monaco.editor.IStandaloneCodeEditor,
    decorations: SearchDecorations,
    anchorPosition: monaco.Position | null,
  ): LocalScopeTarget {
    if (!model) {
      return { searchScope: null, emptySelectionScope: false, badge: null };
    }
    if (scope === "selection") {
      const selRanges = decorations.getTrackedSelectionRanges(editor);
      return {
        searchScope: selRanges.length > 0 ? selRanges : null,
        emptySelectionScope: selRanges.length === 0,
        badge: {
          icon: "selection",
          label: this.describeSelectionRanges(selRanges),
          ranges: selRanges,
        },
      };
    }
    if (scope === "procedure") {
      const anchor = anchorPosition ?? editor.getPosition() ?? new monaco.Position(1, 1);
      const procScope = this.resolveProcedureScope(model, anchor);
      return {
        searchScope: procScope.range,
        emptySelectionScope: false,
        badge: {
          icon: "symbol-method",
          label: this.describeProcedureBounds(procScope),
          ranges: [procScope.range],
        },
      };
    }
    return { searchScope: null, emptySelectionScope: false, badge: null };
  }
}
