/*
 * Which procedure a line of a module is in, for the status bar and the tree's highlight (#23).
 *
 * The answer the editor itself gives is CodeModule.ProcOfLine, and this is held to it by the
 * folders suite, line by line, against the native editor: a readout that disagreed with the
 * procedure box the developer used to have would be worse than none. The rule that matches it:
 *
 *   - a procedure runs from its header to its End line, and takes the comment and blank lines
 *     ABOVE its header as well, back to the previous procedure's End line - a comment introducing
 *     a Sub belongs to that Sub, which is how the editor's own ProcStartLine counts;
 *   - the declarations section is everything above the first procedure's own leading comments:
 *     up to and including the last line there that is code rather than a comment or a blank;
 *   - lines after the last procedure's End belong to that procedure, since there is no next one
 *     to take them.
 *
 * Scanning is per line and cheap, but a 65,000-line module is scanned once per text version,
 * not once per caret move: the caller keeps the ranges and asks `procedureAt` for each line.
 */

export interface ProcedureRange {
  name: string;
  /** "Sub", "Function", "Property Get", "Property Let" or "Property Set". */
  kind: string;
  /** The line the header is on. */
  header: number;
  /** The first line the procedure claims, its leading comments included. */
  start: number;
  /** The last line it claims: its End line, or the line before the next procedure's start. */
  end: number;
}

// A letter (or underscore) of any script, then letters, digits, marks and underscores: VBA
// names are not ASCII, and JS `\b` is ASCII-only (which truncated Japanese names like `sb試験`
// and missed `集計`, #534).
export const VBA_PROC_START_RE =
  /^\s*(?:Static\s+)?(?:(Public|Private|Friend|Global)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([\p{L}_][\p{L}\p{N}\p{M}_]*)(?![\p{L}\p{N}\p{M}_])/iu;
export const VBA_PROC_END_RE = /^\s*End\s+(Sub|Function|Property)\b/i;

const HEADER =
  /^\s*(?:Static\s+)?(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([\p{L}_][\p{L}\p{N}\p{M}_]*)(?![\p{L}\p{N}\p{M}_])/iu;
const END =
  /(?:^|:)\s*(?:(?:\d+|[\p{L}_][\p{L}\p{N}\p{M}_]*:)\s*)?End\s+(?:Sub|Function|Property)\b/iu;
const BLANK_OR_COMMENT = /^\s*(?:'|Rem\b|$)/i;

/** Strips string literals and trailing VBA comments (`'` and leading `Rem`) from a single line. */
export function stripVbaLineStringsAndComments(line: string): string {
  const cleaned = stripStringsAndComments(line);
  return /^\s*Rem\b/i.test(cleaned) ? "" : cleaned;
}

/** Strips string literals and trailing VBA comments so inline `End Sub` checks ignore them. */
function stripStringsAndComments(line: string): string {
  let out = "";
  let inString = false;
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
      out += " ";
      continue;
    }
    if (ch === '"') {
      inString = true;
      out += " ";
      continue;
    }
    if (ch === "'") {
      break;
    }
    out += ch;
  }
  return out;
}

/** Splits on any line ending, the way the editor counts lines. */
function linesOf(text: string): string[] {
  return text.split(/\r\n|\r|\n/);
}

/** "Sub", "Function", "Property Get": each word capitalised, one space between. */
function kindOf(raw: string): string {
  return raw
    .split(/\s+/)
    .map((word) => word[0]!.toUpperCase() + word.slice(1).toLowerCase())
    .join(" ");
}

/** The procedures of a module's text, in order, each with the lines it claims. */
export function scanProcedures(text: string): ProcedureRange[] {
  const lines = linesOf(text);
  return scanProceduresLines(lines.length, (lineNumber) => lines[lineNumber - 1] ?? "");
}

/**
 * Scans procedures directly from a 1-based line reader (such as Monaco's `getLineContent`) so
 * large modules do not copy and split their entire text on every edit.
 */
export function scanProceduresLines(
  lineCount: number,
  lineContent: (lineNumber: number) => string,
): ProcedureRange[] {
  const found: ProcedureRange[] = [];
  let open: ProcedureRange | null = null;

  // Assigned at the call sites rather than inside a closure, so the narrowing below holds.
  const openAt = (header: RegExpExecArray, number: number): ProcedureRange => {
    const range = {
      name: header[2]!,
      kind: kindOf(header[1]!),
      header: number,
      start: number,
      end: number,
    };
    found.push(range);
    return range;
  };

  for (let number = 1; number <= lineCount; number++) {
    const line = lineContent(number);

    if (open === null) {
      const header = HEADER.exec(line);
      if (header) {
        open = openAt(header, number);
        const tail = stripStringsAndComments(line.slice(header.index + header[0].length));
        if (END.test(tail)) {
          open.end = number;
          open = null;
        }
      }
      continue;
    }

    if (END.test(stripStringsAndComments(line))) {
      open.end = number;
      open = null;
      continue;
    }

    // A header inside an unclosed procedure: the text is mid-edit or broken. The new one takes
    // over from its own header, and the old one ends the line before.
    const header = HEADER.exec(line);
    if (header) {
      open.end = number - 1;
      open = openAt(header, number);
      const tail = stripStringsAndComments(line.slice(header.index + header[0].length));
      if (END.test(tail)) {
        open.end = number;
        open = null;
      }
    }
  }

  // An unclosed last procedure runs to the end of the text.
  if (open !== null) {
    open.end = lineCount;
  }

  // Now the leading comments. The first procedure starts after the last code line of the
  // declarations; every later one starts right after its predecessor's End.
  for (let i = 0; i < found.length; i++) {
    const procedure = found[i]!;
    if (i === 0) {
      let start = procedure.header;
      while (start > 1 && BLANK_OR_COMMENT.test(lineContent(start - 1))) {
        start -= 1;
      }
      procedure.start = start;
    } else {
      procedure.start = found[i - 1]!.end + 1;
    }
  }

  // And the trailing lines: everything up to the next procedure's start, or the end of the text.
  for (let i = 0; i < found.length; i++) {
    const procedure = found[i]!;
    const next = found[i + 1];
    procedure.end = next ? next.start - 1 : lineCount;
  }

  return found;
}

/** The procedure a 1-based line is in, or null in the declarations section. */
export function procedureAt(
  procedures: readonly ProcedureRange[],
  line: number,
): ProcedureRange | null {
  let low = 0;
  let high = procedures.length - 1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    const candidate = procedures[mid]!;
    if (line < candidate.start) {
      high = mid - 1;
    } else if (line > candidate.end) {
      low = mid + 1;
    } else {
      return candidate;
    }
  }
  return null;
}

/**
 * The 1-based column a procedure's name starts at on its header line, or null when the line is
 * not a header. Where a question about the procedure itself is asked: its references, say.
 */
export function headerNameColumn(line: string): number | null {
  const header = HEADER.exec(line);
  return header ? header[0].length - header[2]!.length + 1 : null;
}

/** The status bar's spelling: "Sub Recalculate", "Property Get Total". */
export function describeProcedure(procedure: ProcedureRange | null): string {
  return procedure ? `${procedure.kind} ${procedure.name}` : "";
}
