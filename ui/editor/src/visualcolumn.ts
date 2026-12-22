/*
 * Visual display column calculation for monospace editors (#469).
 *
 * Counts East Asian Wide and Fullwidth characters (Unicode UAX #11: CJK ideographs, Hiragana,
 * Katakana, Hangul, fullwidth ASCII/punctuation, and CJK Extension B+ surrogate pairs) as 2
 * columns while keeping ASCII and halfwidth Katakana at 1 column.
 */

/** Whether a Unicode code point occupies 2 monospace columns (East Asian Wide / Fullwidth). */
export function isFullWidthCodePoint(cp: number): boolean {
  if (cp < 0x1100) {
    return false;
  }
  return (
    (cp >= 0x1100 && cp <= 0x115f)
    || cp === 0x2329
    || cp === 0x232a
    || (cp >= 0x2e80 && cp <= 0x303e)
    || (cp >= 0x3040 && cp <= 0xa4cf)
    || (cp >= 0xac00 && cp <= 0xd7a3)
    || (cp >= 0xf900 && cp <= 0xfaff)
    || (cp >= 0xfe10 && cp <= 0xfe19)
    || (cp >= 0xfe30 && cp <= 0xfe6f)
    || (cp >= 0xff01 && cp <= 0xff60)
    || (cp >= 0xffe0 && cp <= 0xffe6)
    || (cp >= 0x20000 && cp <= 0x2fffd)
    || (cp >= 0x30000 && cp <= 0x3fffd)
  );
}

/**
 * Returns the 1-based visual display column at 1-based UTF-16 `utf16Column` in `lineText`.
 * ASCII-only lines return the exact same value as `utf16Column`.
 */
export function visualColumnAt(lineText: string, utf16Column: number): number {
  const limit = Math.max(0, Math.min(lineText.length, utf16Column - 1));
  let col = 1;
  for (let i = 0; i < limit; ) {
    const cp = lineText.codePointAt(i)!;
    const step = cp > 0xffff ? 2 : 1;
    // If limit splits a surrogate pair, count it once rather than overshooting.
    if (i + step > limit) {
      col += 1;
      break;
    }
    col += isFullWidthCodePoint(cp) ? 2 : 1;
    i += step;
  }
  return col;
}
