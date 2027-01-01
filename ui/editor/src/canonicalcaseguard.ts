/*
 * Pure, Monaco-free boundary helpers for VBA typing-time canonical casing (#669).
 *
 * Idle line recasing (`CANONICAL_LINE_IDLE_DELAY_MS = 200`) should canonicalize already-completed
 * tokens earlier on a line (for example `dim ` -> `Dim `), while leaving the unfinished identifier
 * currently touching a caret or selection untouched so pausing mid-word (such as typing `nextItem`,
 * switching to a CJK IME for `case数`, or pressing Left arrow inside a word to fix a typo) never
 * rewrites the prefix into a capitalized keyword (`NextItem`, `Case数`).
 */

const IDENT_PART_RE = /^[\p{L}\p{M}\p{N}_]$/u;
const IDENT_START_RE = /^[\p{L}_]$/u;

export interface ColumnSpan {
  /** 1-based inclusive start column of the identifier on the line. */
  readonly startColumn: number;
  /** 1-based exclusive end column of the identifier on the line. */
  readonly endColumn: number;
}

export interface OffsetSpan {
  /** 0-based inclusive start offset in the document. */
  readonly start: number;
  /** 0-based exclusive end offset in the document. */
  readonly end: number;
}

/** Reads the full Unicode code point ending at UTF-16 index `end`, returning its text and start index. */
function codePointBefore(text: string, end: number): { ch: string; start: number } | null {
  if (end <= 0) {
    return null;
  }
  const low = text.charCodeAt(end - 1);
  if (low >= 0xdc00 && low <= 0xdfff && end >= 2) {
    const high = text.charCodeAt(end - 2);
    if (high >= 0xd800 && high <= 0xdbff) {
      return { ch: text.slice(end - 2, end), start: end - 2 };
    }
  }
  return { ch: text[end - 1]!, start: end - 1 };
}

/** Reads the full Unicode code point starting at UTF-16 index `start`, returning its text and end index. */
function codePointAt(text: string, start: number): { ch: string; end: number } | null {
  if (start >= text.length) {
    return null;
  }
  const high = text.charCodeAt(start);
  if (high >= 0xd800 && high <= 0xdbff && start + 1 < text.length) {
    const low = text.charCodeAt(start + 1);
    if (low >= 0xdc00 && low <= 0xdfff) {
      return { ch: text.slice(start, start + 2), end: start + 2 };
    }
  }
  return { ch: text[start]!, end: start + 1 };
}

/**
 * Returns the 1-based `[startColumn, endColumn)` span of the VBA identifier touching `column` on
 * `lineText` (whether the caret sits at the start, inside, or immediately after the identifier),
 * or `null` if `column` does not touch a valid identifier.
 *
 * Excludes numeric literals (leading digit) and standalone `_` line-continuation tokens, matching
 * `vbaLanguageConfiguration.wordPattern` and the analyzer lexer.
 */
export function identifierRangeTouchingColumn(lineText: string, column: number): ColumnSpan | null {
  const idx = Math.max(0, Math.min(column - 1, lineText.length));
  const before = codePointBefore(lineText, idx);
  const after = codePointAt(lineText, idx);
  const touchesBefore = before !== null && IDENT_PART_RE.test(before.ch);
  const touchesAfter = after !== null && IDENT_PART_RE.test(after.ch);
  if (!touchesBefore && !touchesAfter) {
    return null;
  }

  let start = idx;
  while (start > 0) {
    const prev = codePointBefore(lineText, start);
    if (!prev || !IDENT_PART_RE.test(prev.ch)) {
      break;
    }
    start = prev.start;
  }

  let end = idx;
  while (end < lineText.length) {
    const next = codePointAt(lineText, end);
    if (!next || !IDENT_PART_RE.test(next.ch)) {
      break;
    }
    end = next.end;
  }

  if (start >= end) {
    return null;
  }
  const first = codePointAt(lineText, start);
  if (!first || !IDENT_START_RE.test(first.ch)) {
    return null;
  }
  if (end - start === 1 && first.ch === "_") {
    return null;
  }

  return { startColumn: start + 1, endColumn: end + 1 };
}

/**
 * True when two 1-based columns on the same line both touch the exact same identifier span (for
 * example pressing Left arrow from `next|` to `nex|t` or moving within `next|Item`).
 */
export function isSameIdentifierSpan(lineText: string, columnA: number, columnB: number): boolean {
  const spanA = identifierRangeTouchingColumn(lineText, columnA);
  const spanB = identifierRangeTouchingColumn(lineText, columnB);
  return (
    spanA !== null &&
    spanB !== null &&
    spanA.startColumn === spanB.startColumn &&
    spanA.endColumn === spanB.endColumn
  );
}

/**
 * Filters out canonical-case edits whose token is still being typed or selected by any active
 * caret/selection.
 *
 * - For an empty caret (`sel.start === sel.end`): skips edits where `edit.start <= caret <= edit.end`
 *   so an identifier touched at either edge or inside (`next|`, `nex|t`, `|next`, `nextI|` -> `next|`)
 *   stays untouched while already-delimited tokens elsewhere on the line (`dim next|` -> `Dim next|`,
 *   `dim |` -> `Dim |`) still recase normally.
 * - For a non-empty selection (`sel.start < sel.end`): skips any edit overlapping the selection.
 */
export function filterCanonicalEditsAwayFromCarets<T extends OffsetSpan>(
  edits: readonly T[],
  selections: readonly OffsetSpan[],
): T[] {
  if (edits.length === 0 || selections.length === 0) {
    return [...edits];
  }

  return edits.filter((edit) => {
    for (const sel of selections) {
      const selStart = Math.min(sel.start, sel.end);
      const selEnd = Math.max(sel.start, sel.end);
      if (selStart === selEnd) {
        if (edit.start <= selStart && selStart <= edit.end) {
          return false;
        }
      } else if (selStart < edit.end && edit.start < selEnd) {
        return false;
      }
    }
    return true;
  });
}

/**
 * Sorts canonical-case edits by document offset and drops exact duplicates or overlapping spans
 * before applying a batched multi-cursor edit in a single `pushEditOperations` call.
 */
export function mergeDisjointCanonicalEdits<T extends OffsetSpan>(edits: readonly T[]): T[] {
  if (edits.length <= 1) {
    return [...edits];
  }

  const sorted = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
  const merged: T[] = [];
  let lastEnd = -1;
  for (const edit of sorted) {
    if (edit.start < lastEnd) {
      continue;
    }
    merged.push(edit);
    lastEnd = Math.max(lastEnd, edit.end);
  }
  return merged;
}
