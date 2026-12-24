import * as monaco from "monaco-editor/editor/editor.api.js";
import { uiT } from "../i18n.js";
import "../i18nCatalog.js";
import {
  expandReplacement,
  overlapsNonCodeSpan,
  positionAfterReplacement,
  type NonCodeSpan,
} from "../searchreplace.js";
import { buildPreviewMatcher } from "./results.js";
import type { SearchOptions } from "./types.js";

/**
 * Finds local matches in a Monaco text model, optionally bounded to a scope range and
 * filtered to code-only spans.
 */
export function findModelMatches(
  model: monaco.editor.ITextModel,
  query: string,
  searchScope: monaco.IRange | monaco.IRange[] | null,
  options: Pick<SearchOptions, "regex" | "matchCase" | "codeOnly">,
  separators: string | null,
  getNonCodeSpans: (model: monaco.editor.ITextModel) => NonCodeSpan[],
): monaco.editor.FindMatch[] {
  let found = searchScope
    ? model.findMatches(
        query,
        searchScope,
        options.regex,
        options.matchCase,
        separators,
        options.regex,
        10000,
      )
    : model.findMatches(
        query,
        false,
        options.regex,
        options.matchCase,
        separators,
        options.regex,
        10000,
      );
  if (options.codeOnly && found.length > 0) {
    const spans = getNonCodeSpans(model);
    if (spans.length > 0) {
      found = found.filter(
        (m) =>
          !overlapsNonCodeSpan(
            spans,
            model.getOffsetAt(m.range.getStartPosition()),
            model.getOffsetAt(m.range.getEndPosition()),
          ),
      );
    }
  }
  return found;
}

/** The first match at or after the position, wrapping to the first match. */
export function nearestMatchIndex(
  matches: readonly monaco.editor.FindMatch[],
  position: monaco.Position,
): number {
  for (let i = 0; i < matches.length; i++) {
    if (matches[i]?.range.getStartPosition().isBefore(position) === false) {
      return i;
    }
  }
  return 0;
}

export function formatLocalCounterText(params: {
  isLocalScope: boolean;
  emptySelectionScope: boolean;
  hasQuery: boolean;
  invalidPattern: boolean;
  runawayPattern: boolean;
  matchCount: number;
  currentIndex: number;
}): string {
  if (!params.isLocalScope) {
    return "";
  }
  if (params.emptySelectionScope) {
    return uiT("ui.vbide.search.noSelection");
  }
  if (!params.hasQuery) {
    return "";
  }
  if (params.invalidPattern) {
    return uiT("ui.vbide.search.invalidPattern");
  }
  if (params.runawayPattern) {
    return uiT("ui.vbide.search.patternTooSlow");
  }
  if (params.matchCount === 0) {
    return uiT("ui.vbide.search.noResults");
  }
  return uiT("ui.vbide.search.countOfTotal", {
    current: params.currentIndex + 1,
    total: params.matchCount,
  });
}

/**
 * Computes the replacement text for a local Monaco FindMatch, expanding `$1`, `$&`, `$$`,
 * named capture groups, `\n`/`\t`, and optional Preserve Case adaptation.
 */
export function computeReplacementForMatch(
  model: monaco.editor.ITextModel | null,
  match: monaco.editor.FindMatch | undefined,
  query: string,
  replacementTemplate: string,
  options: Pick<SearchOptions, "regex" | "matchCase" | "preserveCase">,
  prebuiltMatcher?: RegExp | null,
): string {
  const { regex, matchCase, preserveCase } = options;
  const groups =
    match?.matches ??
    (match && model
      ? [model.getValueInRange(match.range, monaco.editor.EndOfLinePreference.LF)]
      : []);
  let namedGroups: Readonly<Record<string, string | undefined>> | undefined;
  if (regex && match && model && query.includes("(?<")) {
    const matcher = prebuiltMatcher ?? buildPreviewMatcher(query, regex, matchCase);
    if (matcher) {
      const startLine = match.range.startLineNumber;
      const endLine = match.range.endLineNumber;
      const windowRange = new monaco.Range(startLine, 1, endLine, model.getLineMaxColumn(endLine));
      const windowText = model.getValueInRange(windowRange, monaco.editor.EndOfLinePreference.LF);
      const startOffset = Math.max(0, match.range.startColumn - 1);
      matcher.lastIndex = startOffset;
      const execResult = matcher.exec(windowText);
      if (execResult && execResult.index === startOffset) {
        namedGroups = execResult.groups;
      }
    }
  }
  return expandReplacement(replacementTemplate, groups, regex, preserveCase, namedGroups);
}

/**
 * Computes the position where the next match search should anchor after replacing a match,
 * advancing past a zero-length match so repeated Replace does not stall on the same offset.
 */
export function anchorAfterReplacement(
  model: monaco.editor.ITextModel | null,
  start: monaco.Position,
  replacement: string,
  wasZeroLength: boolean,
): monaco.Position {
  const end = positionAfterReplacement(start.lineNumber, start.column, replacement);
  const afterEnd = new monaco.Position(end.lineNumber, end.column);
  if (!wasZeroLength || !model) {
    return afterEnd;
  }
  const maxLine = model.getLineCount();
  if (
    afterEnd.lineNumber <= maxLine &&
    afterEnd.column < model.getLineMaxColumn(afterEnd.lineNumber)
  ) {
    return new monaco.Position(afterEnd.lineNumber, afterEnd.column + 1);
  }
  if (afterEnd.lineNumber < maxLine) {
    return new monaco.Position(afterEnd.lineNumber + 1, 1);
  }
  return new monaco.Position(1, 1);
}

export function applySearchEdits(
  editor: monaco.editor.IStandaloneCodeEditor,
  edits: monaco.editor.IIdentifiedSingleEditOperation[],
): boolean {
  editor.pushUndoStop();
  const applied = editor.executeEdits("xlide-search", edits);
  editor.pushUndoStop();
  return applied;
}

export function applyMultiCursorSelections(
  editor: monaco.editor.IStandaloneCodeEditor,
  matches: readonly monaco.editor.FindMatch[],
  currentIndex: number,
): void {
  const activeRange = matches[Math.max(0, currentIndex)]?.range ?? matches[0]?.range;
  const selections = matches.map(
    (m) =>
      new monaco.Selection(
        m.range.startLineNumber,
        m.range.startColumn,
        m.range.endLineNumber,
        m.range.endColumn,
      ),
  );
  editor.setSelections(selections);
  if (activeRange) {
    editor.revealRangeInCenterIfOutsideViewport(activeRange);
  }
}
