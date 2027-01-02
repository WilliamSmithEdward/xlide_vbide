/*
 * Pure, Monaco-free boundary helpers for VBA typing-time canonical casing (#669, #673).
 *
 * Idle line recasing (`CANONICAL_LINE_IDLE_DELAY_MS = 200`) should canonicalize already-completed
 * tokens earlier on a line (for example `dim ` -> `Dim `), while leaving the unfinished identifier
 * currently touching a caret or selection untouched so pausing mid-word (such as typing `nextItem`,
 * switching to a CJK IME for `case数`, or pressing Left arrow inside a word to fix a typo) never
 * rewrites the prefix into a capitalized keyword (`NextItem`, `Case数`).
 *
 * Live canonical casing is governed by Code Style (`enabled`, `autoStyle.onLineCommit`,
 * `autoStyle.lineCommitRules`, and rule enablement for `keyword-case` / `identifier-case`) so UI
 * state and live typing behavior never contradict each other (#673).
 */

import { resolveCodeStyleSettings, type CodeStyleConfig } from "./codestyle/config.js";
import { contextualKeywords } from "./codestyle/contextual.js";
import { Document, splitHeader } from "./codestyle/document.js";
import { canonicalKeyword } from "./codestyle/keywords.js";
import { TokenKind } from "./codestyle/lexer.js";
import { KNOWN_RULE_CODES } from "./codestyle/rules/index.js";
import { scanSuppressions, type SuppressionIndex } from "./codestyle/suppression.js";

const IDENT_PART_RE = /^[\p{L}\p{M}\p{N}_]$/u;
const IDENT_START_RE = /^[\p{L}_]$/u;

export interface LiveCanonicalCasePolicy {
  readonly keywordCase: boolean;
  readonly identifierCase: boolean;
}

/**
 * Computes which live canonical-casing categories (`keyword-case` and `identifier-case`) are
 * active for typing automation under the given Code Style configuration (#673).
 */
export function liveCanonicalCasePolicy(config: CodeStyleConfig): LiveCanonicalCasePolicy {
  if (
    config.enabled === false ||
    !config.autoStyle.onLineCommit ||
    config.autoStyle.lineCommitRules.length === 0
  ) {
    return { keywordCase: false, identifierCase: false };
  }
  const resolved = resolveCodeStyleSettings(config);
  const commitSet = new Set(config.autoStyle.lineCommitRules);
  return {
    keywordCase: resolved.rules["keyword-case"] !== undefined && commitSet.has("keyword-case"),
    identifierCase:
      resolved.rules["identifier-case"] !== undefined && commitSet.has("identifier-case"),
  };
}

function logicalLineWindow(
  source: string,
  start: number,
  end: number,
): { start: number; end: number } {
  let winStart = Math.max(0, Math.min(start, source.length));
  while (winStart > 0 && source[winStart - 1] !== "\n" && source[winStart - 1] !== "\r") {
    winStart--;
  }
  // Walk back across preceding ` _` line continuations so contextual keywords/comments stay accurate.
  while (winStart > 0) {
    const prevEnd =
      source[winStart - 1] === "\n" && winStart >= 2 && source[winStart - 2] === "\r"
        ? winStart - 2
        : winStart - 1;
    let prevStart = prevEnd;
    while (prevStart > 0 && source[prevStart - 1] !== "\n" && source[prevStart - 1] !== "\r") {
      prevStart--;
    }
    if (!/(?:^|[ \t\u3000])_[ \t\u3000]*$/.test(source.slice(prevStart, prevEnd))) {
      break;
    }
    winStart = prevStart;
  }

  let winEnd = Math.max(winStart, Math.min(end, source.length));
  while (winEnd < source.length && source[winEnd] !== "\n" && source[winEnd] !== "\r") {
    winEnd++;
  }
  while (winEnd < source.length) {
    let lineStart = winEnd;
    while (
      lineStart > winStart &&
      source[lineStart - 1] !== "\n" &&
      source[lineStart - 1] !== "\r"
    ) {
      lineStart--;
    }
    if (!/(?:^|[ \t\u3000])_[ \t\u3000]*$/.test(source.slice(lineStart, winEnd))) {
      break;
    }
    winEnd += source[winEnd] === "\r" && source[winEnd + 1] === "\n" ? 2 : 1;
    while (winEnd < source.length && source[winEnd] !== "\n" && source[winEnd] !== "\r") {
      winEnd++;
    }
  }

  return { start: winStart, end: winEnd };
}

function isDebugMemberAccess(doc: Document, j: number): boolean {
  const dot = doc.prevCode(j);
  const obj = dot !== null ? doc.prevCode(dot) : null;
  return obj !== null && doc.tokens[obj]!.lower === "debug";
}

/**
 * Filters canonical-case edits returned by the analyzer engine according to the active
 * `LiveCanonicalCasePolicy` (#673):
 * - Header paren insertions (`start === end && text === "()"`) are kept only when
 *   `options.allowHeaderCompletion` is true.
 * - Keyword recasing edits (including contextual keywords and `Rem`) are kept only when
 *   `policy.keywordCase` is true.
 * - Identifier/member/library recasing edits are kept only when `policy.identifierCase` is true.
 */
export function filterCanonicalEditsByPolicy<T extends OffsetSpan & { readonly text: string }>(
  source: string,
  edits: readonly T[],
  policy: LiveCanonicalCasePolicy,
  options: { readonly allowHeaderCompletion?: boolean } = {},
): T[] {
  if (edits.length === 0) {
    return [];
  }
  const allowHeader = options.allowHeaderCompletion === true;
  let suppressions: SuppressionIndex | null = null;
  let headerOffset = 0;
  if (source.toLowerCase().includes("@xlide-style-ignore")) {
    const [header, body] = splitHeader(source);
    headerOffset = header.length;
    const scanned = scanSuppressions(new Document(body), KNOWN_RULE_CODES);
    if (!scanned.empty) {
      suppressions = scanned;
    }
  }

  if (policy.keywordCase && policy.identifierCase && suppressions === null) {
    return allowHeader
      ? [...edits]
      : edits.filter((edit) => !(edit.start === edit.end && edit.text === "()"));
  }
  if (!policy.keywordCase && !policy.identifierCase) {
    return allowHeader ? edits.filter((edit) => edit.start === edit.end && edit.text === "()") : [];
  }

  let minStart = Number.POSITIVE_INFINITY;
  let maxEnd = -1;
  for (const edit of edits) {
    if (edit.start === edit.end && edit.text === "()") continue;
    if (edit.start < minStart) minStart = edit.start;
    if (edit.end > maxEnd) maxEnd = edit.end;
  }
  if (maxEnd < 0) {
    return allowHeader ? [...edits] : [];
  }

  const win = logicalLineWindow(source, minStart, maxEnd);
  const doc = new Document(source.slice(win.start, win.end));
  const contextual = contextualKeywords(doc);
  const tokensBySpan = new Map<string, number>();
  for (let j = 0; j < doc.tokens.length; j++) {
    const tok = doc.tokens[j]!;
    tokensBySpan.set(`${win.start + tok.start}:${win.start + tok.end}`, j);
  }

  return edits.filter((edit) => {
    if (edit.start === edit.end && edit.text === "()") {
      return allowHeader;
    }
    const tokIdx = tokensBySpan.get(`${edit.start}:${edit.end}`);
    let isKeyword: boolean;
    if (tokIdx !== undefined) {
      const tok = doc.tokens[tokIdx]!;
      if (tok.kind === TokenKind.KEYWORD) {
        isKeyword = !doc.isMemberName(tokIdx) || isDebugMemberAccess(doc, tokIdx);
      } else if (tok.kind === TokenKind.IDENTIFIER) {
        isKeyword = contextual.has(tokIdx);
      } else {
        isKeyword = false;
      }
    } else {
      // Handle `rem` prefix inside a comment token or synthetic test slices.
      const oldWord = source.slice(edit.start, edit.end);
      const isRemComment =
        edit.end - edit.start === 3 && oldWord.toLowerCase() === "rem" && edit.text === "Rem";
      const touchesDot =
        (edit.start > 0 && source[edit.start - 1] === ".") || source[edit.end] === ".";
      isKeyword = isRemComment || (!touchesDot && canonicalKeyword(oldWord) !== undefined);
    }
    const allowed = isKeyword ? policy.keywordCase : policy.identifierCase;
    if (!allowed) {
      return false;
    }
    if (suppressions !== null) {
      const bodyStart = edit.start - headerOffset;
      const bodyEnd = edit.end - headerOffset;
      if (
        bodyStart >= 0 &&
        suppressions.suppresses(isKeyword ? "keyword-case" : "identifier-case", bodyStart, bodyEnd)
      ) {
        return false;
      }
    }
    return true;
  });
}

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
