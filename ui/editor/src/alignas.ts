/*
 * Optional VBA "Align 'As' keywords" formatter (#468).
 *
 * Consecutive single-variable declarations (`Dim`, `Private`, `Public`, `Global`, `Static`,
 * `Const`, `WithEvents`, and `Type ... End Type` fields) sharing the same leading indentation
 * align their `As` keyword to column 29 (1-based visual display column, counting East Asian
 * fullwidth characters as 2 columns), shifting right in 4-column steps (33, 37, 41, ...) whenever
 * a declaration in the block is wider.
 *
 * Procedure parameter lists (`Sub`, `Function`, `Property`, `Event`, `Declare`) and `ReDim`
 * statements are intentionally excluded: VBE7's code store unconditionally collapses multiple
 * spaces before `As` in those constructs back to a single space on write, so padding them breaks
 * Monaco/VBE7 parity and causes format-on-save churn (#671).
 */

import { isWsc } from "./codestyle/chars.js";
import { visualColumnAt } from "./visualcolumn.js";

export interface AlignAsOptions {
  /** 1-based target visual column for declaration blocks in column mode (default 29). */
  declarationColumn?: number;
  /** Column increment when a declaration prefix does not fit (default 4). */
  columnStep?: number;
  /** Alignment mode: XLIDE fixed-step column (`column`, default) or tight block (`compact`). */
  style?: "column" | "compact";
  /** Minimum spaces before `As` in compact mode (default 1). */
  minGap?: number;
  /** Optional maximum column for compact alignment (0 or undefined = unlimited). */
  maxColumn?: number;
  /** Optional 1-based inclusive start line when aligning a selection. */
  startLine?: number;
  /** Optional 1-based inclusive end line when aligning a selection. */
  endLine?: number;
}

interface ParsedAsLine {
  prefix: string;
  rest: string;
  asColumn: number; // 1-based visual column where `As` currently starts
}

const DEFAULT_DECLARATION_COLUMN = 29;
const DEFAULT_COLUMN_STEP = 4;

const DECL_START_RE =
  /^[ \t\u3000]*(?:(?:Private|Public|Global)[ \t\u3000]+(?:Const|WithEvents)[ \t\u3000]+|(?:Dim)[ \t\u3000]+WithEvents[ \t\u3000]+|(?:Dim|Private|Public|Global|Static|Const)[ \t\u3000]+)/i;
const NON_VAR_AFTER_VIS_RE =
  /^[ \t\u3000]*(?:Private|Public|Global|Friend|Static)[ \t\u3000]+(?:Static[ \t\u3000]+)?(?:Sub|Function|Property|Type|Enum|Declare|Event)(?![\p{L}\p{M}\p{N}_])/iu;
const TYPE_START_RE = /^[ \t\u3000]*(?:(?:Private|Public)[ \t\u3000]+)?Type[ \t\u3000]+[\p{L}_]/iu;
const TYPE_END_RE = /^[ \t\u3000]*End[ \t\u3000]+Type(?![\p{L}\p{M}\p{N}_])/iu;

function visualWidth(text: string): number {
  return visualColumnAt(text, text.length + 1) - 1;
}

function isWordChar(ch: string | undefined): boolean {
  return ch !== undefined && /[\p{L}\p{N}\p{M}_]/u.test(ch);
}

/** Whether `line` ends with a VBA line continuation (` _`) outside strings, dates, and comments. */
function hasCodeLineContinuation(line: string): boolean {
  let inString = false;
  let inDate = false;
  let codeEnd = line.length;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') i++;
        else inString = false;
      }
      continue;
    }
    if (inDate) {
      if (ch === "#") inDate = false;
      continue;
    }
    if (ch === '"') inString = true;
    else if (ch === "#") inDate = true;
    else if (ch === "'") {
      codeEnd = i;
      break;
    }
  }
  const trimmed = line.slice(0, codeEnd).trimEnd();
  return trimmed.length >= 2 && trimmed.endsWith("_") && isWsc(trimmed[trimmed.length - 2]!);
}

function hasTopLevelComma(line: string): boolean {
  let inString = false;
  let inDate = false;
  let parenDepth = 0;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') i++;
        else inString = false;
      }
      continue;
    }
    if (inDate) {
      if (ch === "#") inDate = false;
      continue;
    }
    if (ch === '"') inString = true;
    else if (ch === "#") inDate = true;
    else if (ch === "'") break;
    else if (ch === "(") parenDepth++;
    else if (ch === ")" && parenDepth > 0) parenDepth--;
    else if (ch === "," && parenDepth === 0) return true;
  }
  return false;
}

function continuationEndIndex(lines: readonly string[], startIdx: number): number {
  let endIdx = startIdx;
  while (endIdx + 1 < lines.length && hasCodeLineContinuation(lines[endIdx]!)) {
    endIdx++;
  }
  return endIdx;
}

interface DeclBlockEntry {
  readonly lineIdx: number;
  readonly endLineIdx: number;
  readonly parsed: ParsedAsLine;
}

function parseDeclEntry(
  lines: readonly string[],
  idx: number,
  inTypeBlock: boolean,
): DeclBlockEntry | null {
  const line = lines[idx]!;
  if (!isDeclarationLine(line, inTypeBlock)) {
    return null;
  }
  const endLineIdx = continuationEndIndex(lines, idx);
  const parsed = parseAsLine(line, 0);
  if (!parsed) {
    return null;
  }
  for (let k = idx + 1; k <= endLineIdx; k++) {
    if (hasTopLevelComma(lines[k]!)) {
      return null;
    }
  }
  return { lineIdx: idx, endLineIdx, parsed };
}

/**
 * Scans `line` from `scanStart` for a single top-level `As` keyword (outside strings, date
 * literals, comments, and parentheses), rejecting lines with any top-level comma (e.g.
 * `Dim a As Long, b As String`) or multiple top-level `As` keywords.
 */
function parseAsLine(line: string, scanStart: number): ParsedAsLine | null {
  let inString = false;
  let inDate = false;
  let parenDepth = 0;
  let asIndex = -1;

  for (let i = scanStart; i < line.length; i++) {
    const ch = line[i]!;
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') i++;
        else inString = false;
      }
      continue;
    }
    if (inDate) {
      if (ch === "#") inDate = false;
      continue;
    }
    if (ch === '"') {
      inString = true;
      continue;
    }
    if (ch === "#") {
      inDate = true;
      continue;
    }
    if (ch === "'") {
      break;
    }
    if (ch === "(") {
      parenDepth++;
      continue;
    }
    if (ch === ")") {
      if (parenDepth > 0) {
        parenDepth--;
      }
      continue;
    }
    if (parenDepth > 0) {
      continue;
    }
    if (ch === ",") {
      return null;
    }
    if ((ch === "A" || ch === "a") && (line[i + 1] === "s" || line[i + 1] === "S")) {
      const prev = line[i - 1];
      const next = line[i + 2];
      if (
        !isWordChar(prev) &&
        !isWordChar(next) &&
        prev !== undefined &&
        isWsc(prev) &&
        next !== undefined &&
        isWsc(next)
      ) {
        if (asIndex !== -1) {
          return null;
        }
        asIndex = i;
        i++;
      }
    }
  }

  if (asIndex === -1) {
    return null;
  }

  const prefix = line.slice(0, asIndex).trimEnd();
  if (prefix.length === 0) {
    return null;
  }
  return {
    prefix,
    rest: line.slice(asIndex),
    asColumn: visualColumnAt(line, asIndex + 1),
  };
}

function leadingIndentOf(line: string): string {
  const match = /^[ \t\u3000]*/.exec(line);
  return match ? match[0] : "";
}

function isDeclarationLine(line: string, inTypeBlock: boolean): boolean {
  const trimmed = line.trim();
  if (trimmed.length === 0 || trimmed.startsWith("'")) {
    return false;
  }
  if (inTypeBlock) {
    return !TYPE_END_RE.test(line);
  }
  if (NON_VAR_AFTER_VIS_RE.test(line)) {
    return false;
  }
  return DECL_START_RE.test(line);
}

function computeSteppedColumn(minRequiredCol: number, baseColumn: number, step: number): number {
  if (minRequiredCol <= baseColumn) {
    return baseColumn;
  }
  return baseColumn + Math.ceil((minRequiredCol - baseColumn) / step) * step;
}

/**
 * Aligns `As` keywords in VBA variable declarations and `Type ... End Type` fields.
 * Preserves the input's line-ending style (`\r\n` or `\n`).
 */
export function alignAsKeywords(source: string, options: AlignAsOptions = {}): string {
  const baseColumn = Math.max(2, options.declarationColumn ?? DEFAULT_DECLARATION_COLUMN);
  const columnStep = Math.max(1, options.columnStep ?? DEFAULT_COLUMN_STEP);
  const eol = source.includes("\r\n") ? "\r\n" : "\n";
  const lines = source.split(/\r?\n/);

  const rangeStart = Math.max(0, (options.startLine ?? 1) - 1);
  const rangeEnd = Math.min(lines.length - 1, (options.endLine ?? lines.length) - 1);
  const inRange = (idx: number): boolean => idx >= rangeStart && idx <= rangeEnd;

  const out = lines.slice();
  let inTypeBlock = false;
  let i = 0;

  while (i < lines.length) {
    const line = lines[i]!;

    // Track `Type ... End Type` blocks so their field lines align just like `Dim` declarations.
    if (!inTypeBlock && TYPE_START_RE.test(line)) {
      inTypeBlock = true;
      i++;
      continue;
    }
    if (inTypeBlock && TYPE_END_RE.test(line)) {
      inTypeBlock = false;
      i++;
      continue;
    }

    // Consecutive single-variable declarations sharing the same leading indentation, keeping
    // line-continued declarations (`Dim x As _\n    String`) grouped with adjacent lines (#671).
    const firstEntry = parseDeclEntry(lines, i, inTypeBlock);
    if (firstEntry) {
      const blockIndent = leadingIndentOf(line);
      const block: DeclBlockEntry[] = [firstEntry];
      let j = firstEntry.endLineIdx + 1;
      while (j < lines.length) {
        const nextLine = lines[j]!;
        if (inTypeBlock && TYPE_END_RE.test(nextLine)) {
          break;
        }
        if (leadingIndentOf(nextLine) !== blockIndent) {
          break;
        }
        const nextEntry = parseDeclEntry(lines, j, inTypeBlock);
        if (!nextEntry) {
          break;
        }
        block.push(nextEntry);
        j = nextEntry.endLineIdx + 1;
      }

      if (block.some((e) => e.lineIdx <= rangeEnd && e.endLineIdx >= rangeStart)) {
        if (options.style === "compact") {
          const minGap = Math.max(1, options.minGap ?? 1);
          const maxCol = options.maxColumn ?? 0;
          if (block.length < 2) {
            for (const entry of block) {
              if (!inRange(entry.lineIdx)) continue;
              out[entry.lineIdx] =
                `${entry.parsed.prefix}${" ".repeat(minGap)}${entry.parsed.rest}`;
            }
          } else {
            let maxPrefix = 0;
            for (const entry of block) {
              const w = visualWidth(entry.parsed.prefix);
              const candidateCol = w + minGap + 1;
              if (maxCol > 0 && candidateCol > maxCol) continue;
              if (w > maxPrefix) maxPrefix = w;
            }
            const targetCol = maxPrefix + minGap + 1;
            for (const entry of block) {
              if (!inRange(entry.lineIdx)) continue;
              const w = visualWidth(entry.parsed.prefix);
              const spaces =
                maxCol > 0 && w + minGap + 1 > maxCol
                  ? minGap
                  : Math.max(minGap, targetCol - 1 - w);
              out[entry.lineIdx] =
                `${entry.parsed.prefix}${" ".repeat(spaces)}${entry.parsed.rest}`;
            }
          }
        } else {
          let maxRequiredCol = 0;
          for (const entry of block) {
            const needed = visualWidth(entry.parsed.prefix) + 2;
            if (needed > maxRequiredCol) {
              maxRequiredCol = needed;
            }
          }
          const targetCol = computeSteppedColumn(maxRequiredCol, baseColumn, columnStep);
          for (const entry of block) {
            if (!inRange(entry.lineIdx)) {
              continue;
            }
            const spaces = Math.max(1, targetCol - 1 - visualWidth(entry.parsed.prefix));
            out[entry.lineIdx] = `${entry.parsed.prefix}${" ".repeat(spaces)}${entry.parsed.rest}`;
          }
        }
      }

      i = j;
      continue;
    }

    i = continuationEndIndex(lines, i) + 1;
  }

  return out.join(eol);
}

/**
 * Aligns only the single declaration block that contains 1-based `lineNumber`. Returns the
 * minimal 1-based line span and replacement text if anything changed, or `null` if the block is
 * already aligned (or `lineNumber` is not part of one). Designed for non-intrusive auto-alignment
 * on Enter line commit (#468).
 */
export function alignAsBlockAtLine(
  source: string,
  lineNumber: number,
  options: Pick<
    AlignAsOptions,
    "declarationColumn" | "columnStep" | "style" | "minGap" | "maxColumn"
  > & {
    /**
     * Optional 1-based inclusive upper line bound: never rewrite lines past `maxEndLine`
     * (used by Enter line-commit so edits stay strictly at or above the committed line).
     */
    maxEndLine?: number;
  } = {},
): { startLine: number; endLine: number; text: string } | null {
  const eol = source.includes("\r\n") ? "\r\n" : "\n";
  const lines = source.split(/\r?\n/);
  const targetIdx = lineNumber - 1;
  if (targetIdx < 0 || targetIdx >= lines.length) {
    return null;
  }

  // Locate the exact contiguous declaration block containing `targetIdx` (respecting
  // `Type ... End Type` context). Never rewrite unrelated declarations above/below a non-
  // declaration line such as a `Sub Foo(ByVal x As Long)` header or assignment statement.
  let inTypeBlock = false;
  let blockStart = -1;
  let blockEnd = -1;
  let i = 0;
  while (i < lines.length) {
    const line = lines[i]!;
    if (!inTypeBlock && TYPE_START_RE.test(line)) {
      inTypeBlock = true;
      i++;
      continue;
    }
    if (inTypeBlock && TYPE_END_RE.test(line)) {
      inTypeBlock = false;
      i++;
      continue;
    }

    const firstEntry = parseDeclEntry(lines, i, inTypeBlock);
    if (firstEntry) {
      const blockIndent = leadingIndentOf(line);
      let j = firstEntry.endLineIdx + 1;
      let lastEndIdx = firstEntry.endLineIdx;
      while (j < lines.length) {
        const nextLine = lines[j]!;
        if (inTypeBlock && TYPE_END_RE.test(nextLine)) {
          break;
        }
        if (leadingIndentOf(nextLine) !== blockIndent) {
          break;
        }
        const nextEntry = parseDeclEntry(lines, j, inTypeBlock);
        if (!nextEntry) {
          break;
        }
        lastEndIdx = nextEntry.endLineIdx;
        j = nextEntry.endLineIdx + 1;
      }
      if (targetIdx >= i && targetIdx <= lastEndIdx) {
        blockStart = i;
        blockEnd = lastEndIdx;
        break;
      }
      i = j;
      continue;
    }

    if (i > targetIdx) {
      break;
    }
    i = continuationEndIndex(lines, i) + 1;
  }

  if (blockStart === -1) {
    return null;
  }

  const maxIdx =
    options.maxEndLine !== undefined
      ? Math.min(blockEnd, Math.max(blockStart, options.maxEndLine - 1))
      : blockEnd;

  const aligned = alignAsKeywords(source, {
    ...options,
    startLine: blockStart + 1,
    endLine: maxIdx + 1,
  });
  if (aligned === source) {
    return null;
  }

  const alignedLines = aligned.split(/\r?\n/);
  let firstChanged = -1;
  let lastChanged = -1;
  for (let idx = blockStart; idx <= maxIdx; idx++) {
    if (alignedLines[idx] !== lines[idx]) {
      if (firstChanged === -1) {
        firstChanged = idx;
      }
      lastChanged = idx;
    }
  }
  if (firstChanged === -1) {
    return null;
  }

  return {
    startLine: firstChanged + 1,
    endLine: lastChanged + 1,
    text: alignedLines.slice(firstChanged, lastChanged + 1).join(eol),
  };
}

export interface OffsetTextEdit {
  readonly start: number;
  readonly end: number;
  readonly text: string;
}

/**
 * Applies `edits` (character offsets into `source`) and, if any touched or inserted line belongs
 * to an alignable `As` declaration block, aligns that contiguous block and returns a minimal
 * offset-based edit producing the combined result in one atomic undo step (#505).
 *
 * Returns `edits` unchanged when no touched declaration block needs alignment.
 */
export function alignAsInTextEdits(
  source: string,
  edits: readonly OffsetTextEdit[],
  options: Pick<
    AlignAsOptions,
    "declarationColumn" | "columnStep" | "style" | "minGap" | "maxColumn"
  > = {},
): readonly OffsetTextEdit[] {
  if (edits.length === 0) {
    return edits;
  }

  // Sort edits in ascending offset order without mutating caller input; reject overlapping edits.
  const ordered = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
  for (let i = 1; i < ordered.length; i++) {
    if (ordered[i]!.start < ordered[i - 1]!.end) {
      return edits;
    }
  }

  let afterEdits = "";
  let cursor = 0;
  const touchedSpans: { start: number; end: number }[] = [];
  for (const edit of ordered) {
    const start = Math.max(0, Math.min(source.length, edit.start));
    const end = Math.max(start, Math.min(source.length, edit.end));
    afterEdits += source.slice(cursor, start);
    const outStart = afterEdits.length;
    afterEdits += edit.text;
    touchedSpans.push({ start: outStart, end: afterEdits.length });
    cursor = end;
  }
  afterEdits += source.slice(cursor);

  // Fast exit when neither the inserted text nor the resulting text mentions `As`.
  if (!/\bAs\b/i.test(afterEdits)) {
    return edits;
  }

  // Map each touched offset span in `afterEdits` to 1-based line numbers.
  const lineStarts: number[] = [0];
  for (let i = 0; i < afterEdits.length; i++) {
    if (afterEdits[i] === "\n") {
      lineStarts.push(i + 1);
    }
  }
  const lineAt = (offset: number): number => {
    let lo = 0;
    let hi = lineStarts.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (lineStarts[mid]! <= offset) {
        lo = mid;
      } else {
        hi = mid - 1;
      }
    }
    return lo + 1;
  };

  const touchedLines = new Set<number>();
  for (const span of touchedSpans) {
    const firstLine = lineAt(span.start);
    const lastOffset = span.end > span.start ? span.end - 1 : span.start;
    const lastLine = lineAt(lastOffset);
    for (let ln = firstLine; ln <= lastLine; ln++) {
      touchedLines.add(ln);
    }
  }

  let aligned = afterEdits;
  const eol = aligned.includes("\r\n") ? "\r\n" : "\n";
  for (const lineNumber of touchedLines) {
    const patch = alignAsBlockAtLine(aligned, lineNumber, options);
    if (!patch) {
      continue;
    }
    const lines = aligned.split(/\r?\n/);
    lines.splice(
      patch.startLine - 1,
      patch.endLine - patch.startLine + 1,
      ...patch.text.split(/\r?\n/),
    );
    aligned = lines.join(eol);
  }

  if (aligned === afterEdits) {
    return edits;
  }

  // Collapse the combined edit + alignment into a single minimal diff span against `source`.
  const maxPrefix = Math.min(source.length, aligned.length);
  let prefix = 0;
  while (prefix < maxPrefix && source.charCodeAt(prefix) === aligned.charCodeAt(prefix)) {
    prefix++;
  }
  let suffix = 0;
  const maxSuffix = Math.min(source.length - prefix, aligned.length - prefix);
  while (
    suffix < maxSuffix &&
    source.charCodeAt(source.length - 1 - suffix) ===
      aligned.charCodeAt(aligned.length - 1 - suffix)
  ) {
    suffix++;
  }

  return [
    {
      start: prefix,
      end: source.length - suffix,
      text: aligned.slice(prefix, aligned.length - suffix),
    },
  ];
}
