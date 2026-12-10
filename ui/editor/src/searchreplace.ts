/*
 * What the find box does with a pattern, away from the widget so it can be tested by calling it.
 *
 * Module scope is matched by Monaco in the page; Project and All are matched by the engine. The
 * two must read a pattern and its replacement the same way, or a replace would do one thing in
 * the module on screen and another across the project. The engine's half is engine/src/search.ts;
 * the notation is the same in both: `$1` to `$99`, `$&`, `$$`, `\n` and `\t`.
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
 * What one match becomes.
 *
 * `groups` is the match as a pattern captured it: the whole match first, then each group. For a
 * plain query the replacement is taken as written.
 */
export function expandReplacement(replacement: string, groups: readonly string[], regex: boolean): string {
  const text = replacement.replace(/\r\n?/g, "\n");
  if (!regex) {
    return text;
  }

  return text.replace(/\$(\$|&|\d{1,2})|\\([nt\\])/g, (whole, dollar: string | undefined, escaped: string | undefined) => {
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
