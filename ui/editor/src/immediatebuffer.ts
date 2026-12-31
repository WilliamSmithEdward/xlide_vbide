/*
 * Native VBE-style single-buffer free-edit helpers for the Immediate pane (#471).
 *
 * Any line in the buffer can be edited freely. Pressing Enter runs the line at the caret and
 * inserts the result on the line directly underneath; Ctrl+Enter inserts a plain newline without
 * executing.
 */

export interface LineBounds {
  text: string;
  lineStart: number;
  lineEnd: number;
}

/** Returns the text and `[lineStart, lineEnd]` offsets of the line containing `caret`. */
export function lineAtCaret(value: string, caret: number): LineBounds {
  const clamped = Math.max(0, Math.min(value.length, caret));
  const prevNl = value.lastIndexOf("\n", clamped - 1);
  const lineStart = prevNl < 0 ? 0 : prevNl + 1;
  const nextNl = value.indexOf("\n", clamped);
  const lineEnd = nextNl < 0 ? value.length : nextNl;
  return {
    text: value.slice(lineStart, lineEnd),
    lineStart,
    lineEnd,
  };
}

/**
 * Inserts a newline at `lineEnd` when the user presses Enter on a non-empty line, returning the
 * updated text and the offset immediately below the executed line where the result will land.
 */
export function prepareLineExecution(
  value: string,
  caret: number,
): { command: string; nextValue: string; resultOffset: number } | null {
  const bounds = lineAtCaret(value, caret);
  const command = bounds.text.trim();
  if (command.length === 0) {
    return null;
  }
  const before = value.slice(0, bounds.lineEnd);
  const after = value.slice(bounds.lineEnd);
  const nextValue = `${before}\n${after}`;
  return {
    command,
    nextValue,
    resultOffset: bounds.lineEnd + 1,
  };
}

/**
 * Inserts `output` at `offset` (directly below the executed line) or appends to the end when
 * `offset` is null/out of bounds, ensuring clean newline separation.
 */
export function insertBufferResult(
  value: string,
  output: string,
  offset: number | null,
): { nextValue: string; nextCaret: number } {
  const normalized = output.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  if (offset !== null && offset >= 0 && offset <= value.length) {
    const before = value.slice(0, offset);
    const after = value.slice(offset);
    const suffix = after.startsWith("\n") || after.length === 0 ? "\n" : "\n";
    const inserted = `${normalized}${suffix}`;
    const nextValue = `${before}${inserted}${after}`;
    return {
      nextValue,
      nextCaret: offset + inserted.length,
    };
  }

  const needsLeadingNewline = value.length > 0 && !value.endsWith("\n");
  const prefix = needsLeadingNewline ? "\n" : "";
  const nextValue = `${value}${prefix}${normalized}\n`;
  return {
    nextValue,
    nextCaret: nextValue.length,
  };
}

/** Inserts a literal newline at `[selectionStart, selectionEnd]` (for Ctrl+Enter). */
export function insertPlainNewline(
  value: string,
  selectionStart: number,
  selectionEnd: number,
): { nextValue: string; nextCaret: number } {
  const start = Math.max(0, Math.min(value.length, selectionStart));
  const end = Math.max(start, Math.min(value.length, selectionEnd));
  const nextValue = `${value.slice(0, start)}\n${value.slice(end)}`;
  return {
    nextValue,
    nextCaret: start + 1,
  };
}

/**
 * Appends a single-line command (such as `? myarray(0, 0)`) on a fresh line at the end of the
 * Free-Edit buffer, leaving the caret at the end of that line ready to press Enter (#636).
 */
export function appendBufferCommand(
  value: string,
  command: string,
): { nextValue: string; nextCaret: number } {
  const clean = command.replace(/\r?\n|\r/g, " ").trim();
  if (clean.length === 0) {
    return { nextValue: value, nextCaret: value.length };
  }
  const prefix = value.length > 0 && !value.endsWith("\n") ? "\n" : "";
  const nextValue = `${value}${prefix}${clean}`;
  return {
    nextValue,
    nextCaret: nextValue.length,
  };
}
