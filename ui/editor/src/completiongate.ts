/*
 * Pure, Monaco-free line-prefix gates shared by the VBA completion provider and snippet provider.
 *
 * Kept free of editor imports so both unit tests and language providers share the exact same
 * string, comment, bracketed-identifier, and line-continuation detection rules.
 */

const VBA_IDENT_PART = /[\p{L}\p{M}\p{N}_]/u;
const VBA_IDENT_START = /\p{L}/u;

// MS-VBAL 3.2.2 WSC: space, tab, U+0019 (EM), U+3000 (ideographic space).
function isVbaHorizontalSpace(ch: string): boolean {
  if (ch === " " || ch === "\t") {
    return true;
  }
  const code = ch.charCodeAt(0);
  return code === 0x0019 || code === 0x3000;
}

function trimTrailingVbaHorizontalSpace(value: string): string {
  let end = value.length;
  while (end > 0 && isVbaHorizontalSpace(value[end - 1]!)) {
    end -= 1;
  }
  return end === value.length ? value : value.slice(0, end);
}

interface LinePrefixState {
  readonly inString: boolean;
  readonly inComment: boolean;
  readonly inBracket: boolean;
}

function isAsciiDigit(ch: string): boolean {
  return ch >= "0" && ch <= "9";
}

function scanLinePrefixState(prefix: string): LinePrefixState {
  let inString = false;
  let inBracket = false;
  let atStatementStart = true;
  let allowLineNumber = true;
  for (let i = 0; i < prefix.length; i += 1) {
    const ch = prefix[i]!;
    if (inString) {
      if (ch === '"') {
        if (prefix[i + 1] === '"') {
          i += 1;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (inBracket) {
      if (ch === "]") {
        inBracket = false;
      }
      continue;
    }
    if (isVbaHorizontalSpace(ch)) {
      continue;
    }
    if (allowLineNumber && isAsciiDigit(ch)) {
      while (i + 1 < prefix.length && isAsciiDigit(prefix[i + 1]!)) {
        i += 1;
      }
      allowLineNumber = false;
      continue;
    }
    allowLineNumber = false;
    if (ch === ":") {
      atStatementStart = true;
      continue;
    }
    if (
      atStatementStart &&
      (ch === "R" || ch === "r") &&
      prefix.slice(i, i + 3).toLowerCase() === "rem" &&
      i + 3 < prefix.length &&
      isVbaHorizontalSpace(prefix[i + 3]!)
    ) {
      return { inString: false, inComment: true, inBracket: false };
    }
    atStatementStart = false;
    if (ch === '"') {
      inString = true;
    } else if (ch === "'") {
      return { inString: false, inComment: true, inBracket: false };
    } else if (ch === "[") {
      inBracket = true;
    }
  }
  return { inString, inComment: false, inBracket };
}

/** Fast line-local check for whether `prefix` ends inside a VBA string literal or comment. */
export function linePrefixIsInStringOrComment(prefix: string): boolean {
  const state = scanLinePrefixState(prefix);
  return state.inString || state.inComment;
}

/** True when the end of `prefix` sits inside a VBA comment (but NOT a string literal). */
export function linePrefixIsInComment(prefix: string): boolean {
  return scanLinePrefixState(prefix).inComment;
}

/**
 * True when `linePrefix` ends at a standalone unbracketed `_` (with optional trailing VBA
 * horizontal whitespace), such as `Const str As String = "text 1 " & _`.
 *
 * In VBA (MS-VBAL 3.2.2 / 3.3.5), unbracketed identifiers must start with a letter; a bare `_`
 * outside strings, comments, and `[...]` foreign names is a line-continuation token (never an
 * identifier prefix) and must not trigger completions (#650). Identifiers containing `_` such as
 * `my_` or `Ten_` start with a letter and return `false`.
 */
export function isLineContinuationCursor(linePrefix: string): boolean {
  const state = scanLinePrefixState(linePrefix);
  if (state.inString || state.inComment || state.inBracket) {
    return false;
  }

  const trimmed = trimTrailingVbaHorizontalSpace(linePrefix);
  if (!trimmed.endsWith("_")) {
    return false;
  }

  let runStart = trimmed.length;
  while (runStart > 0 && VBA_IDENT_PART.test(trimmed[runStart - 1]!)) {
    runStart -= 1;
  }
  const run = trimmed.slice(runStart);
  return !VBA_IDENT_START.test(run[0] ?? "");
}

/**
 * Cheap client-side gate for auto-triggered completions so typing spaces or punctuation in
 * comments, strings, indentation, or after already-completed literals skips IPC completely.
 */
export function shouldSkipAutoTrigger(linePrefix: string, triggerCharacter: string): boolean {
  if (linePrefixIsInStringOrComment(linePrefix) || isLineContinuationCursor(linePrefix)) {
    return true;
  }
  if (triggerCharacter === "#") {
    return !/^[ \t]*#$/.test(linePrefix);
  }
  if (triggerCharacter === "[") {
    return !/\.[ \t]*\[$/.test(linePrefix);
  }
  if (triggerCharacter === " ") {
    const trimmed = linePrefix.replace(/[ \t]+$/, "");
    if (trimmed.length === 0) {
      return true;
    }
    const last = trimmed[trimmed.length - 1]!;
    if (last === ")" || last === '"') {
      return true;
    }
  }
  return false;
}
