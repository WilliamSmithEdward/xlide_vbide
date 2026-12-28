/*
 * Character classes shared by the Code Style lexer and literal parser.
 * Ported from pyPrettyVBA (src/pyprettyvba/chars.py) and aligned with Excel 16.0 / xlide-spec
 * (U+00A0 no-break space is NOT VBA whitespace, #132).
 */

/**
 * VBA whitespace (MS-VBAL 3.2.2 + Excel 16.0): tab, eom, space, DBCS fullwidth space U+3000,
 * and Unicode Zs spaces excluding U+00A0 (no-break space).
 * U+2028 and U+2029 count as whitespace rather than line terminators, matching XLIDE's lexer.
 */
export const WSC_CHARS: ReadonlySet<string> = new Set([
  "\u0009",
  "\u0019",
  "\u0020",
  "\u1680",
  "\u2000",
  "\u2001",
  "\u2002",
  "\u2003",
  "\u2004",
  "\u2005",
  "\u2006",
  "\u2007",
  "\u2008",
  "\u2009",
  "\u200A",
  "\u2028",
  "\u2029",
  "\u202F",
  "\u205F",
  "\u3000",
  "\uFEFF",
]);

/** Regex character class body for one VBA whitespace character (excluding U+00A0). */
export const WSC_CLASS =
  "[\\u0009\\u0019\\u0020\\u1680\\u2000-\\u200A\\u2028\\u2029\\u202F\\u205F\\u3000\\uFEFF]";

/** Sticky full-code-point Unicode VBA identifier matcher (supports astral CJK Ext B & combining marks). */
export const IDENT_UNICODE_RE = /[\p{L}][\p{L}\p{M}\p{N}_]*/yu;

const UNICODE_LETTER_RE = /^\p{L}$/u;
const UNICODE_MARK_RE = /^\p{M}$/u;

export function isWsc(ch: string): boolean {
  return WSC_CHARS.has(ch);
}

export function isAsciiDigit(ch: string): boolean {
  const c = ch.charCodeAt(0);
  return c >= 48 && c <= 57;
}

export function isAsciiAlpha(ch: string): boolean {
  const c = ch.charCodeAt(0);
  return (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
}

/** True when the full Unicode code point at `src[pos]` starts a VBA identifier. */
export function isIdentStartAt(src: string, pos: number): boolean {
  const cu = src.charCodeAt(pos);
  if ((cu >= 65 && cu <= 90) || (cu >= 97 && cu <= 122)) {
    return true;
  }
  if (cu < 0x80) return false;
  const cp = src.codePointAt(pos)!;
  return UNICODE_LETTER_RE.test(String.fromCodePoint(cp));
}

export function isIdentStart(ch: string): boolean {
  if (ch.length === 0) return false;
  return isIdentStartAt(ch, 0);
}

export function isIdentPart(ch: string): boolean {
  if (ch.length === 0) return false;
  const cu = ch.charCodeAt(0);
  if (cu === 95 || (cu >= 48 && cu <= 57) || (cu >= 65 && cu <= 90) || (cu >= 97 && cu <= 122)) {
    return true;
  }
  if (cu < 0x80) return false;
  const cp = ch.codePointAt(0)!;
  const s = String.fromCodePoint(cp);
  return UNICODE_LETTER_RE.test(s) || UNICODE_MARK_RE.test(s);
}

/**
 * Folds ONLY ASCII A-Z to a-z without regex overhead or non-ASCII collisions
 * (so U+212A Kelvin sign `K` never folds to ASCII `"k"` and never matches VBA keywords).
 */
export function asciiLower(text: string): string {
  let hasUpper = false;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c >= 65 && c <= 90) {
      hasUpper = true;
      break;
    }
  }
  if (!hasUpper) return text;
  let out = "";
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    out += c >= 65 && c <= 90 ? String.fromCharCode(c + 32) : text[i]!;
  }
  return out;
}

/**
 * Safe case-folding key for VBA identifier comparison:
 * - Fast zero-allocation path for pure lowercase ASCII.
 * - Folds ASCII A-Z -> a-z and 1-to-1 simple Unicode case (É/é, Ü/ü, С/с, Δ/δ).
 * - Excludes U+212A (Kelvin sign `K` -> `k`) and U+0130 (Turkish `İ` -> `i\u0307`) so
 *   non-ASCII names never collide with ASCII keywords or change length under case folding.
 */
export function nameKey(name: string): string {
  let needsFold = false;
  let hasNonAscii = false;
  for (let i = 0; i < name.length; i++) {
    const c = name.charCodeAt(i);
    if (c >= 65 && c <= 90) {
      needsFold = true;
    } else if (c >= 0x80) {
      hasNonAscii = true;
      needsFold = true;
      break;
    }
  }
  if (!needsFold) return name;
  if (!hasNonAscii) return asciiLower(name);

  let out = "";
  for (let i = 0; i < name.length; ) {
    const cu = name.charCodeAt(i);
    if (cu < 0x80) {
      out += cu >= 65 && cu <= 90 ? String.fromCharCode(cu + 32) : name[i]!;
      i += 1;
      continue;
    }
    const cp = name.codePointAt(i)!;
    const step = cp > 0xffff ? 2 : 1;
    const ch = name.slice(i, i + step);
    if (cp === 0x212a || cp === 0x0130) {
      out += ch;
    } else {
      const lowered = ch.toLowerCase();
      // Only fold 1-to-1 simple lowercase mappings to prevent length changes or ASCII collisions.
      out += lowered.length === ch.length && lowered.charCodeAt(0) >= 0x80 ? lowered : ch;
    }
    i += step;
  }
  return out;
}

export function stripLeadingWsc(text: string): string {
  let start = 0;
  while (start < text.length && WSC_CHARS.has(text[start]!)) {
    start++;
  }
  return text.slice(start);
}

export function stripTrailingWsc(text: string): string {
  let end = text.length;
  while (end > 0 && WSC_CHARS.has(text[end - 1]!)) {
    end--;
  }
  return text.slice(0, end);
}

export function stripWsc(text: string): string {
  return stripLeadingWsc(stripTrailingWsc(text));
}
