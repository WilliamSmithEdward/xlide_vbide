/*
 * Break-Mode Inline Variable Values & Hover Enrichment.
 *
 * Pure helpers (no Monaco or DOM imports) that compute end-of-line ghost-text variable values
 * from the active Locals snapshot while paused or stepping (F8), and format break-mode hover
 * live values with compact type summaries.
 */

import { procedureAt, scanProceduresLines } from "./procedureat.js";

export interface InlineLocalEntry {
  expression: string;
  value: string;
  kind: string;
  depth?: number;
}

export interface InlineValueDecorationSpec {
  lineNumber: number;
  text: string;
  hoverTitle: string;
}

export interface BreakFrameReference {
  module: string;
  procedure: string;
  line: number | null;
}

/**
 * Resolves the 1-based line in `lines` up to which Break-Mode inline values should render, or
 * `null` when neither the yellow `currentLine` marker nor the active Call Stack frame matches
 * `activeContext` on the displayed module. Prevents cross-frame leakage when inspecting a caller
 * frame in the Call Stack panel (#636).
 */
export function resolveInlineValuesLine(
  lines: readonly string[],
  currentLine: number | null,
  activeContext: string | null,
  modelModuleName: string | null,
  activeFrame: BreakFrameReference | null = null,
): number | null {
  if (
    currentLine !== null &&
    isLineInActiveBreakScope(lines, currentLine, currentLine, activeContext, modelModuleName)
  ) {
    return currentLine;
  }

  if (
    activeFrame &&
    activeFrame.line !== null &&
    isLineInActiveBreakScope(
      lines,
      activeFrame.line,
      activeFrame.line,
      activeContext,
      modelModuleName,
    )
  ) {
    return activeFrame.line;
  }

  return null;
}

const PROC_HEADER_RE =
  /^\s*(?:(?:Public|Private|Friend|Global|Static)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+[\p{L}_]/iu;
const PROC_FOOTER_RE = /^\s*End\s+(?:Sub|Function|Property)\b/i;
const SKIP_LINE_RE =
  /^\s*(?:$|'|Rem\b|End\s+(?:Sub|Function|Property|If|Select|With|Type|Enum)\b|Option\b|Attribute\b)/i;
const ALLOCATED_ARRAY_TYPE_RE = /\([^)]*\bto\b[^)]*\)/i;

/**
 * True when a VBE7 Locals/Watches `Type` cell names an allocated array with bounds
 * (such as `Variant(0 to 0, 0 to 1)` or `Variant/Variant(0 to 0, 0 to 1)`), excluding
 * unallocated `Variant()` and non-array types (#636).
 */
export function isAllocatedArrayType(kind: string): boolean {
  return ALLOCATED_ARRAY_TYPE_RE.test(kind.trim());
}

/**
 * True when `lineNumber` in `lines` belongs to the currently active paused module and procedure
 * frame, so client-side Locals hover fallbacks never leak a paused procedure's locals into
 * another procedure in the same module or another open module tab (#636).
 */
export function isLineInActiveBreakScope(
  lines: readonly string[],
  lineNumber: number | undefined,
  currentLine: number | null,
  activeContext: string | null,
  modelModuleName: string | null,
): boolean {
  const parts = (activeContext ?? "")
    .split(".")
    .map((part) => part.trim())
    .filter((part) => part.length > 0);
  const pausedMod = parts.length >= 2 ? parts[parts.length - 2]! : null;
  const pausedProc = parts.length >= 2 ? parts[parts.length - 1]! : null;

  if (pausedMod && modelModuleName) {
    if (pausedMod.toLowerCase() !== modelModuleName.trim().toLowerCase()) {
      return false;
    }
  } else if (currentLine === null) {
    return false;
  }

  if (lineNumber === undefined) {
    return true;
  }

  if (lines.length === 0 || lineNumber < 1 || lineNumber > lines.length) {
    return false;
  }

  if (pausedProc) {
    const ranges = scanProceduresLines(lines.length, (n) => lines[n - 1] ?? "");
    const proc = procedureAt(ranges, lineNumber);
    return proc !== null && proc.name.toLowerCase() === pausedProc.toLowerCase();
  }

  if (currentLine !== null) {
    const { startLine, endLine } = enclosingProcedureBounds(lines, currentLine);
    return lineNumber >= startLine && lineNumber <= endLine;
  }

  return false;
}

/**
 * Strips VBA double-quoted string literals and trailing apostrophe/REM comments from one source
 * line so inline-value scanning never annotates identifiers inside strings or comments.
 */
export function stripVbaStringsAndComments(line: string): string {
  let out = "";
  let inString = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if (ch === '"') {
      if (inString && line[i + 1] === '"') {
        i++;
        continue;
      }
      inString = !inString;
      out += " ";
      continue;
    }
    if (inString) {
      out += " ";
      continue;
    }
    if (ch === "'") {
      break;
    }
    // Standalone REM comment at start of statement
    if (
      (ch === "R" || ch === "r") &&
      (i === 0 || /[\s:]/.test(line[i - 1]!)) &&
      /^rem(?:\s|$)/i.test(line.slice(i))
    ) {
      break;
    }
    out += ch;
  }
  return out;
}

/**
 * Finds the 1-based [startLine, endLine] bounds of the procedure enclosing `currentLine`,
 * falling back to a small window above `currentLine` when outside any procedure header.
 */
export function enclosingProcedureBounds(
  lines: readonly string[],
  currentLine: number,
): { startLine: number; endLine: number } {
  const clamped = Math.max(1, Math.min(currentLine, lines.length));
  let startLine = Math.max(1, clamped - 25);
  for (let i = clamped - 1; i >= 0; i--) {
    const line = lines[i] ?? "";
    if (PROC_HEADER_RE.test(line)) {
      startLine = i + 1;
      break;
    }
    if (i < clamped - 1 && PROC_FOOTER_RE.test(line)) {
      startLine = i + 2;
      break;
    }
  }
  let endLine = clamped;
  for (let i = clamped - 1; i < lines.length; i++) {
    const line = lines[i] ?? "";
    if (i > clamped - 1 && PROC_HEADER_RE.test(line)) {
      endLine = i;
      break;
    }
    if (PROC_FOOTER_RE.test(line)) {
      endLine = i + 1;
      break;
    }
    endLine = i + 1;
  }
  return { startLine, endLine };
}

function truncateValue(raw: string, maxLen: number): string {
  const oneLine = raw.replace(/\r?\n/g, " ").trim();
  if (oneLine.length <= maxLen) {
    return oneLine;
  }
  return oneLine.slice(0, Math.max(1, maxLen - 1)) + "…";
}

/**
 * Formats a break-mode live value for hover tooltips, appending a compact type hint for arrays
 * or objects when the value string itself does not already carry it.
 */
export function formatHoverLiveValue(expression: string, value: string, kind: string): string {
  const cleanVal = value.trim();
  const cleanKind = kind.trim();
  if (cleanVal.length === 0 && cleanKind.length > 0) {
    return `${expression} = [${cleanKind}]`;
  }
  if (cleanKind.length > 0 && /\([^)]*\)/.test(cleanKind) && !cleanVal.includes(cleanKind)) {
    return `${expression} = ${cleanVal}  ' ${cleanKind}`;
  }
  return `${expression} = ${cleanVal}`;
}

/**
 * Computes end-of-line inline value annotations for lines from the start of the enclosing
 * procedure up to and including `currentLine`.
 */
export function computeInlineValues(
  lines: readonly string[],
  currentLine: number,
  locals: readonly InlineLocalEntry[],
  maxPerLine = 4,
  maxValueLen = 36,
): InlineValueDecorationSpec[] {
  if (lines.length === 0 || currentLine < 1 || locals.length === 0) {
    return [];
  }

  const byName = new Map<string, InlineLocalEntry>();
  for (const row of locals) {
    if ((row.depth ?? 0) !== 0) {
      continue;
    }
    const expr = row.expression.trim();
    const rawVal = row.value.trim();
    const cleanKind = row.kind.trim();
    if (!expr || !/^[\p{L}_][\p{L}\p{N}\p{M}_]*$/u.test(expr)) {
      continue;
    }
    if (expr.toLowerCase() === "me") {
      continue;
    }
    // Never render VBE status sentinels (`<Out of context>`, `<unavailable>`, etc.) as ghost text.
    if (
      rawVal === "Not read (time limit)" ||
      (rawVal.length >= 3 && rawVal.startsWith("<") && rawVal.endsWith(">"))
    ) {
      continue;
    }
    let val = rawVal;
    if (!val) {
      if (!isAllocatedArrayType(cleanKind)) {
        continue;
      }
      const compactKind = cleanKind.replace(/^Variant\/Variant\(/i, "Variant(");
      val = `[${compactKind}]`;
    }
    if (!byName.has(expr.toLowerCase())) {
      byName.set(expr.toLowerCase(), { ...row, expression: expr, value: val });
    }
  }
  if (byName.size === 0) {
    return [];
  }

  const { startLine, endLine } = enclosingProcedureBounds(lines, currentLine);
  const stopLine = Math.min(currentLine, endLine);
  const results: InlineValueDecorationSpec[] = [];

  for (let lineNo = startLine; lineNo <= stopLine; lineNo++) {
    const raw = lines[lineNo - 1] ?? "";
    if (SKIP_LINE_RE.test(raw)) {
      continue;
    }
    const stripped = stripVbaStringsAndComments(raw);
    const matches = stripped.matchAll(
      /(?<![.\p{L}\p{N}\p{M}_])([\p{L}_][\p{L}\p{N}\p{M}_]*)(?![\p{L}\p{N}\p{M}_])/gu,
    );
    const seen = new Set<string>();
    const pairs: string[] = [];
    const fullPairs: string[] = [];

    for (const m of matches) {
      const token = m[1]!;
      const lower = token.toLowerCase();
      if (seen.has(lower)) {
        continue;
      }
      const entry = byName.get(lower);
      if (!entry) {
        continue;
      }
      seen.add(lower);
      pairs.push(`${entry.expression} = ${truncateValue(entry.value, maxValueLen)}`);
      fullPairs.push(
        entry.kind
          ? `${entry.expression} (${entry.kind}) = ${entry.value}`
          : `${entry.expression} = ${entry.value}`,
      );
      if (pairs.length >= maxPerLine) {
        break;
      }
    }

    if (pairs.length > 0) {
      results.push({
        lineNumber: lineNo,
        text: "  " + pairs.join(", "),
        hoverTitle: fullPairs.join("\n"),
      });
    }
  }

  return results;
}
