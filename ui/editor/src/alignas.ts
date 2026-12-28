/*
 * Optional VBA "Align 'As' keywords" formatter (#468).
 *
 * 1. Consecutive single-variable declarations (`Dim`, `Private`, `Public`, `Global`, `Static`,
 *    `Const`, `ReDim [Preserve]`, `WithEvents`, and `Type ... End Type` fields) sharing the same
 *    leading indentation align their `As` keyword to column 29 (1-based visual display column,
 *    counting East Asian fullwidth characters as 2 columns), shifting right in 4-column steps
 *    (33, 37, 41, ...) whenever a declaration in the block is wider.
 * 2. Multi-line procedure parameter lists (`Sub`, `Function`, `Property Get/Let/Set`, `Event`,
 *    `Declare`) align every parameter's `As` keyword to the first parameter's `As` column
 *    (shifting right only if a later parameter prefix would collide), without touching a
 *    Function/Property return type `As` after `)`.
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
  /^[ \t\u3000]*(?:(?:Private|Public|Global)[ \t\u3000]+(?:Const|WithEvents)[ \t\u3000]+|(?:Dim)[ \t\u3000]+WithEvents[ \t\u3000]+|(?:ReDim)[ \t\u3000]+(?:Preserve[ \t\u3000]+)?|(?:Dim|Private|Public|Global|Static|Const)[ \t\u3000]+)/i;
const NON_VAR_AFTER_VIS_RE =
  /^[ \t\u3000]*(?:Private|Public|Global|Friend|Static)[ \t\u3000]+(?:Static[ \t\u3000]+)?(?:Sub|Function|Property|Type|Enum|Declare|Event)(?![\p{L}\p{M}\p{N}_])/iu;
const TYPE_START_RE = /^[ \t\u3000]*(?:(?:Private|Public)[ \t\u3000]+)?Type[ \t\u3000]+[\p{L}_]/iu;
const TYPE_END_RE = /^[ \t\u3000]*End[ \t\u3000]+Type(?![\p{L}\p{M}\p{N}_])/iu;
const PROC_HEADER_RE =
  /^[ \t\u3000]*(?:(?:Public|Private|Friend)[ \t\u3000]+)?(?:Static[ \t\u3000]+)?(?:Declare[ \t\u3000]+(?:PtrSafe[ \t\u3000]+)?)?(?:Sub|Function|Property[ \t\u3000]+(?:Get|Let|Set)|Event)[ \t\u3000]+[\p{L}_]/iu;

function visualWidth(text: string): number {
  return visualColumnAt(text, text.length + 1) - 1;
}

function isWordChar(ch: string | undefined): boolean {
  return ch !== undefined && /[\p{L}\p{N}\p{M}_]/u.test(ch);
}

/** Whether `line` ends with a VBA line continuation (` _`) outside strings and comments. */
function hasLineContinuation(line: string): boolean {
  let inString = false;
  let inDate = false;
  let codeEnd = line.length;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') {
          i++;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (inDate) {
      if (ch === "#") {
        inDate = false;
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === "#") {
      inDate = true;
    } else if (ch === "'") {
      codeEnd = i;
      break;
    }
  }
  const trimmed = line.slice(0, codeEnd).trimEnd();
  return trimmed.length >= 2 && trimmed.endsWith("_") && /\s/.test(trimmed[trimmed.length - 2]!);
}

/**
 * Finds the index of the opening `(` of a procedure parameter list, ignoring strings/comments.
 */
function findParamListOpenParen(line: string): number {
  let inString = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') i++;
        else inString = false;
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === "'") {
      return -1;
    } else if (ch === "(") {
      return i;
    }
  }
  return -1;
}

/**
 * Scans `line` from `scanStart` for a single top-level `As` keyword (outside strings, date
 * literals, comments, and parentheses).
 * - In declaration mode (`forParam = false`), rejects lines with any top-level comma (e.g.
 *   `Dim a As Long, b As String`) or multiple top-level `As` keywords.
 * - In parameter mode (`forParam = true`), stops at the closing `)` of the parameter list so
 *   a Function/Property return type `As` is ignored, and rejects lines with multiple parameters
 *   on the same line (comma before `As` or a second `As` after a comma).
 */
function parseAsLine(line: string, scanStart: number, forParam: boolean): ParsedAsLine | null {
  let inString = false;
  let inDate = false;
  let parenDepth = 0;
  let asIndex = -1;
  let sawTopLevelComma = false;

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
      if (parenDepth === 0) {
        if (forParam) {
          break;
        }
      } else {
        parenDepth--;
      }
      continue;
    }
    if (parenDepth > 0) {
      continue;
    }
    if (ch === ",") {
      if (!forParam) {
        return null;
      }
      if (asIndex === -1) {
        // Comma before `As` means multiple parameters before this `As` on one line.
        return null;
      }
      sawTopLevelComma = true;
      continue;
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
          // Second `As` on the same line (e.g., two parameters on one line).
          return null;
        }
        if (sawTopLevelComma) {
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
 * Aligns `As` keywords in VBA variable declarations and multi-line procedure parameter lists.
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

    // 1. Multi-line procedure parameter list (`Sub` / `Function` / `Property` / `Event` / `Declare`).
    if (!inTypeBlock && PROC_HEADER_RE.test(line) && hasLineContinuation(line)) {
      const openParen = findParamListOpenParen(line);
      let endIdx = i;
      while (endIdx + 1 < lines.length && hasLineContinuation(lines[endIdx]!)) {
        endIdx++;
      }

      if (openParen !== -1 && endIdx > i) {
        const entries: { lineIdx: number; parsed: ParsedAsLine }[] = [];
        for (let k = i; k <= endIdx; k++) {
          const scanFrom = k === i ? openParen + 1 : 0;
          const parsed = parseAsLine(lines[k]!, scanFrom, true);
          if (parsed) {
            entries.push({ lineIdx: k, parsed });
          }
        }

        if (entries.length >= 2 && entries.some((e) => inRange(e.lineIdx))) {
          const anchorCol = entries[0]!.parsed.asColumn;
          let minRequiredCol = anchorCol;
          for (const entry of entries) {
            const needed = visualWidth(entry.parsed.prefix) + 2;
            if (needed > minRequiredCol) {
              minRequiredCol = needed;
            }
          }
          for (const entry of entries) {
            if (!inRange(entry.lineIdx)) {
              continue;
            }
            const spaces = Math.max(1, minRequiredCol - 1 - visualWidth(entry.parsed.prefix));
            out[entry.lineIdx] = `${entry.parsed.prefix}${" ".repeat(spaces)}${entry.parsed.rest}`;
          }
        }
      }

      i = endIdx + 1;
      continue;
    }

    // 2. Consecutive single-variable declarations sharing the same leading indentation.
    if (isDeclarationLine(line, inTypeBlock)) {
      const parsedFirst = parseAsLine(line, 0, false);
      if (parsedFirst) {
        const blockIndent = leadingIndentOf(line);
        const block: { lineIdx: number; parsed: ParsedAsLine }[] = [
          { lineIdx: i, parsed: parsedFirst },
        ];
        let j = i + 1;
        while (j < lines.length) {
          const nextLine = lines[j]!;
          if (inTypeBlock && TYPE_END_RE.test(nextLine)) {
            break;
          }
          if (
            !isDeclarationLine(nextLine, inTypeBlock) ||
            leadingIndentOf(nextLine) !== blockIndent
          ) {
            break;
          }
          const parsedNext = parseAsLine(nextLine, 0, false);
          if (!parsedNext) {
            break;
          }
          block.push({ lineIdx: j, parsed: parsedNext });
          j++;
        }

        if (block.some((e) => inRange(e.lineIdx))) {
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
              out[entry.lineIdx] =
                `${entry.parsed.prefix}${" ".repeat(spaces)}${entry.parsed.rest}`;
            }
          }
        }

        i = j;
        continue;
      }
    }

    i++;
  }

  return out.join(eol);
}

/**
 * Aligns only the single declaration block or multi-line procedure parameter list that contains
 * 1-based `lineNumber`. Returns the minimal 1-based line span and replacement text if anything
 * changed, or `null` if the block is already aligned (or `lineNumber` is not part of one).
 * Designed for non-intrusive auto-alignment on Enter line commit (#468).
 */
export function alignAsBlockAtLine(
  source: string,
  lineNumber: number,
  options: Pick<
    AlignAsOptions,
    "declarationColumn" | "columnStep" | "style" | "minGap" | "maxColumn"
  > = {},
): { startLine: number; endLine: number; text: string } | null {
  const eol = source.includes("\r\n") ? "\r\n" : "\n";
  const lines = source.split(/\r?\n/);
  const targetIdx = lineNumber - 1;
  if (targetIdx < 0 || targetIdx >= lines.length) {
    return null;
  }

  // Only consider the contiguous non-blank paragraph around `targetIdx` so we never scan or
  // rewrite unrelated lines elsewhere in the module.
  let blockStart = targetIdx;
  while (blockStart > 0 && lines[blockStart - 1]!.trim().length > 0) {
    blockStart--;
  }
  let blockEnd = targetIdx;
  while (blockEnd + 1 < lines.length && lines[blockEnd + 1]!.trim().length > 0) {
    blockEnd++;
  }

  const aligned = alignAsKeywords(source, {
    ...options,
    startLine: blockStart + 1,
    endLine: blockEnd + 1,
  });
  if (aligned === source) {
    return null;
  }

  const alignedLines = aligned.split(/\r?\n/);
  let firstChanged = -1;
  let lastChanged = -1;
  for (let idx = blockStart; idx <= blockEnd; idx++) {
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
