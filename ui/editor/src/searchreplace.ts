/*
 * What the find box does with a pattern, away from the widget so it can be tested by calling it.
 *
 * Local scopes (Selection, Procedure, Module) are matched by Monaco in the page; Project and All
 * are matched by the engine. The two must read a pattern, its replacement, preserve-case rules,
 * and code-only filtering the same way, or a replace would do one thing in the module on screen
 * and another across the project. The engine's half is engine/src/search.ts; the notation is the
 * same in both: `$1` to `$99`, `$&`, `$$`, `\n` and `\t`.
 */

/** Whether the text is a pattern the search can run, with the flags the search runs it under. */
export function isValidPattern(pattern: string): boolean {
  try {
    new RegExp(pattern, "gmu");
    return true;
  } catch {
    return false;
  }
}

/**
 * Adapts `replacement` to match the capitalization style of `matched` (ALL CAPS, all lowercase,
 * Capitalized / PascalCase, or camelCase), following VS Code and Visual Studio Preserve Case.
 */
export function preserveCaseReplacement(matched: string, replacement: string): string {
  if (matched.length === 0 || replacement.length === 0) {
    return replacement;
  }

  // Only cased characters participate in case detection.
  if (matched.toUpperCase() === matched.toLowerCase()) {
    return replacement;
  }

  if (matched === matched.toUpperCase()) {
    return replacement.toUpperCase();
  }

  if (matched === matched.toLowerCase()) {
    return replacement.toLowerCase();
  }

  const firstMatch = Array.from(matched)[0] ?? "";
  const firstRepChars = Array.from(replacement);
  const firstRep = firstRepChars[0];
  if (!firstRep) {
    return replacement;
  }
  const restMatch = matched.slice(firstMatch.length);
  const restRep = firstRepChars.slice(1).join("");

  const firstIsUpper = firstMatch === firstMatch.toUpperCase() && firstMatch !== firstMatch.toLowerCase();
  const firstIsLower = firstMatch === firstMatch.toLowerCase() && firstMatch !== firstMatch.toUpperCase();

  if (firstIsUpper) {
    // If matched is simple Titlecase ("Invoice") and replacement is ALL CAPS ("ORDER"), lower the tail ("Order").
    // If replacement carries intentional internal capitals ("orderItem"), preserve them ("OrderItem").
    const repIsAllUpper = replacement === replacement.toUpperCase() && replacement !== replacement.toLowerCase();
    const matchTailIsLower = restMatch === restMatch.toLowerCase();
    return firstRep.toUpperCase() + (repIsAllUpper && matchTailIsLower ? restRep.toLowerCase() : restRep);
  }

  if (firstIsLower) {
    const repIsAllUpper = replacement === replacement.toUpperCase() && replacement !== replacement.toLowerCase();
    return firstRep.toLowerCase() + (repIsAllUpper ? restRep.toLowerCase() : restRep);
  }

  return replacement;
}

/**
 * What one match becomes.
 *
 * `groups` is the match as a pattern captured it: the whole match first, then each group. For a
 * plain query the replacement is taken as written. When `preserveCase` is true, the expanded
 * replacement adapts to the matched text's capitalization pattern.
 */
export function expandReplacement(
  replacement: string,
  groups: readonly string[],
  regex: boolean,
  preserveCase = false,
): string {
  const text = replacement.replace(/\r\n?/g, "\n");
  const expanded = !regex
    ? text
    : text.replace(/\$(\$|&|\d{1,2})|\\([nt\\])/g, (whole, dollar: string | undefined, escaped: string | undefined) => {
      if (escaped !== undefined) {
        return escaped === "n" ? "\n" : escaped === "t" ? "\t" : "\\";
      }
      if (dollar === "$") { return "$"; }
      if (dollar === "&") { return groups[0] ?? ""; }

      // Two digits when that group exists, else the first digit and the second kept as text:
      // `$10` with nine groups is group 1 followed by a zero, as JavaScript's own replace reads it.
      const digits = dollar ?? "";
      const both = Number(digits);
      if (both >= 1 && both < groups.length) { return groups[both] ?? ""; }
      const first = Number(digits[0]);
      if (digits.length === 2 && first >= 1 && first < groups.length) { return (groups[first] ?? "") + digits[1]; }
      return whole;
    });

  return preserveCase ? preserveCaseReplacement(groups[0] ?? "", expanded) : expanded;
}

/**
 * The 1-based (line, column) immediately after inserting `replacement` at (`startLine`, `startColumn`),
 * so advancing after Replace Current skips over a replacement that contains the query itself.
 */
export function positionAfterReplacement(
  startLine: number,
  startColumn: number,
  replacement: string,
): { lineNumber: number; column: number } {
  const lines = replacement.split(/\r\n|\r|\n/);
  if (lines.length === 1) {
    return { lineNumber: startLine, column: startColumn + (lines[0]?.length ?? 0) };
  }
  return {
    lineNumber: startLine + lines.length - 1,
    column: (lines[lines.length - 1]?.length ?? 0) + 1,
  };
}

/** Half-open UTF-16 offset range `[start, end)` belonging to a comment or string literal. */
export interface NonCodeSpan {
  readonly start: number;
  readonly end: number;
}

const VBA_CONTINUATION_TAIL = /(?:^|\s)_[\t ]*$/;
const VBA_REM_AT = /^[\t ]*Rem(?:[\t ]|$)/i;

/**
 * Scans `text` for non-code spans (comments and string literals) in sorted UTF-16 offset order.
 *
 * Supports VBA (`'`, `Rem`, `' _` multi-line continued comments, `"..."` strings with `""`
 * doubled quotes) and Power Query M (`//`, block comments, and `"..."` string literals while
 * keeping `#"..."` quoted identifiers searchable as code).
 */
export function buildNonCodeSpans(text: string, languageId = "vba"): NonCodeSpan[] {
  if (languageId === "powerquery") {
    return buildPowerQueryNonCodeSpans(text);
  }
  return buildVbaNonCodeSpans(text);
}

function buildVbaNonCodeSpans(text: string): NonCodeSpan[] {
  const spans: NonCodeSpan[] = [];
  const len = text.length;
  let lineStart = 0;
  let inContinuedComment = false;

  while (lineStart <= len) {
    let lineEnd = lineStart;
    while (lineEnd < len && text.charCodeAt(lineEnd) !== 10 && text.charCodeAt(lineEnd) !== 13) {
      lineEnd++;
    }
    const lineText = text.slice(lineStart, lineEnd);

    if (inContinuedComment) {
      if (lineEnd > lineStart) {
        spans.push({ start: lineStart, end: lineEnd });
      }
      inContinuedComment = lineText.trim().length > 0 && VBA_CONTINUATION_TAIL.test(lineText);
    } else {
      let i = 0;
      let atStatementStart = true;
      while (i < lineText.length) {
        if (atStatementStart) {
          const remMatch = VBA_REM_AT.exec(lineText.slice(i));
          if (remMatch) {
            const leadingWs = /^[\t ]*/.exec(remMatch[0])?.[0].length ?? 0;
            spans.push({ start: lineStart + i + leadingWs, end: lineEnd });
            inContinuedComment = VBA_CONTINUATION_TAIL.test(lineText);
            break;
          }
          atStatementStart = false;
        }

        const ch = lineText.charCodeAt(i);
        if (ch === 34) { // '"'
          const strStart = lineStart + i;
          i++;
          while (i < lineText.length) {
            if (lineText.charCodeAt(i) === 34) {
              if (lineText.charCodeAt(i + 1) === 34) {
                i += 2;
                continue;
              }
              i++;
              break;
            }
            i++;
          }
          spans.push({ start: strStart, end: lineStart + i });
          continue;
        }

        if (ch === 39) { // '\''
          spans.push({ start: lineStart + i, end: lineEnd });
          inContinuedComment = VBA_CONTINUATION_TAIL.test(lineText);
          break;
        }

        if (ch === 58 && lineText.charCodeAt(i + 1) !== 61) { // ':' statement separator (not ':=')
          atStatementStart = true;
        }
        i++;
      }
    }

    if (lineEnd >= len) {
      break;
    }
    if (text.charCodeAt(lineEnd) === 13 && text.charCodeAt(lineEnd + 1) === 10) {
      lineStart = lineEnd + 2;
    } else {
      lineStart = lineEnd + 1;
    }
  }

  return spans;
}

function buildPowerQueryNonCodeSpans(text: string): NonCodeSpan[] {
  const spans: NonCodeSpan[] = [];
  const len = text.length;
  let i = 0;

  while (i < len) {
    const ch = text.charCodeAt(i);
    const next = text.charCodeAt(i + 1);

    // Line comment //...
    if (ch === 47 && next === 47) {
      const start = i;
      i += 2;
      while (i < len && text.charCodeAt(i) !== 10 && text.charCodeAt(i) !== 13) {
        i++;
      }
      spans.push({ start, end: i });
      continue;
    }

    // Block comment /* ... */
    if (ch === 47 && next === 42) {
      const start = i;
      i += 2;
      while (i < len && !(text.charCodeAt(i) === 42 && text.charCodeAt(i + 1) === 47)) {
        i++;
      }
      if (i < len) {
        i += 2;
      }
      spans.push({ start, end: i });
      continue;
    }

    // Quoted identifier #"..." is code, not a string literal: advance past it without recording a non-code span.
    if (ch === 35 && next === 34) {
      i += 2;
      while (i < len) {
        if (text.charCodeAt(i) === 34) {
          if (text.charCodeAt(i + 1) === 34) {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      continue;
    }

    // String literal "..."
    if (ch === 34) {
      const start = i;
      i++;
      while (i < len) {
        if (text.charCodeAt(i) === 34) {
          if (text.charCodeAt(i + 1) === 34) {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      spans.push({ start, end: i });
      continue;
    }

    i++;
  }

  return spans;
}

/** True when `[matchStart, matchEnd)` overlaps any comment or string span in `spans` (sorted). */
export function overlapsNonCodeSpan(
  spans: readonly NonCodeSpan[],
  matchStart: number,
  matchEnd: number,
): boolean {
  if (spans.length === 0) {
    return false;
  }

  let low = 0;
  let high = spans.length - 1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    const span = spans[mid]!;
    if (span.end <= matchStart) {
      low = mid + 1;
    } else if (span.start > matchEnd || (matchEnd > matchStart && span.start >= matchEnd)) {
      high = mid - 1;
    } else {
      return true;
    }
  }
  return false;
}
