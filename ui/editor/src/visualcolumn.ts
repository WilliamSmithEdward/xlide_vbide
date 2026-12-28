/*
 * Visual display column calculation for monospace editors (#469, #570).
 *
 * Counts East Asian Wide and Fullwidth characters (Unicode UAX #11: CJK ideographs, Hiragana,
 * Katakana, Hangul, fullwidth ASCII/punctuation, U+3000 ideographic space, and CJK Extension B+
 * surrogate pairs) as 2 columns, combining marks and zero-width joiners/variation selectors as 0
 * columns, and ASCII / halfwidth Katakana as 1 column.
 */

const COMBINING_MARK_RE = /^\p{M}$/u;

/** Whether a Unicode code point occupies 0 monospace columns (combining marks & joiners). */
export function isZeroWidthCodePoint(cp: number): boolean {
  if (cp < 0x0300) {
    return false;
  }
  if (
    (cp >= 0x200b && cp <= 0x200f) ||
    (cp >= 0xfe00 && cp <= 0xfe0f) ||
    (cp >= 0xe0100 && cp <= 0xe01ef) ||
    cp === 0xfeff
  ) {
    return true;
  }
  return COMBINING_MARK_RE.test(String.fromCodePoint(cp));
}

/** Whether a Unicode code point occupies 2 monospace columns (East Asian Wide / Fullwidth). */
export function isFullWidthCodePoint(cp: number): boolean {
  if (cp < 0x1100) {
    return false;
  }
  return (
    (cp >= 0x1100 && cp <= 0x115f) ||
    cp === 0x2329 ||
    cp === 0x232a ||
    (cp >= 0x2e80 && cp <= 0x303e) ||
    (cp >= 0x3040 && cp <= 0xa4cf) ||
    (cp >= 0xac00 && cp <= 0xd7a3) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xfe10 && cp <= 0xfe19) ||
    (cp >= 0xfe30 && cp <= 0xfe6f) ||
    (cp >= 0xff01 && cp <= 0xff60) ||
    (cp >= 0xffe0 && cp <= 0xffe6) ||
    (cp >= 0x20000 && cp <= 0x2fffd) ||
    (cp >= 0x30000 && cp <= 0x3fffd)
  );
}

/**
 * Computes visual display width of `text` starting at 0-based `startColumn`, expanding `\t` to
 * `tabWidth` stops, counting East Asian Wide/Fullwidth as 2 and combining/zero-width marks as 0.
 */
export function visualDisplayWidth(
  text: string,
  startColumn = 0,
  tabWidth = 4,
): number {
  let col = startColumn;
  const len = text.length;
  for (let i = 0; i < len; ) {
    const cu = text.charCodeAt(i);
    if (cu < 0x80) {
      if (cu === 9) {
        col += tabWidth - (col % tabWidth);
      } else {
        col += 1;
      }
      i += 1;
      continue;
    }
    const cp = text.codePointAt(i)!;
    const step = cp > 0xffff ? 2 : 1;
    if (!isZeroWidthCodePoint(cp)) {
      col += isFullWidthCodePoint(cp) ? 2 : 1;
    }
    i += step;
  }
  return col - startColumn;
}

/**
 * Returns the 1-based visual display column at 1-based UTF-16 `utf16Column` in `lineText`.
 * ASCII-only lines return the exact same value as `utf16Column`.
 */
export function visualColumnAt(lineText: string, utf16Column: number): number {
  const limit = Math.max(0, Math.min(lineText.length, utf16Column - 1));
  let col = 1;
  for (let i = 0; i < limit; ) {
    const cu = lineText.charCodeAt(i);
    if (cu < 0x80) {
      col += 1;
      i += 1;
      continue;
    }
    const cp = lineText.codePointAt(i)!;
    const step = cp > 0xffff ? 2 : 1;
    // If limit splits a surrogate pair, count it once rather than overshooting.
    if (i + step > limit) {
      col += 1;
      break;
    }
    if (!isZeroWidthCodePoint(cp)) {
      col += isFullWidthCodePoint(cp) ? 2 : 1;
    }
    i += step;
  }
  return col;
}
