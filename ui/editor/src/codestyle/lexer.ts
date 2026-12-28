/*
 * Lossless VBA lexer: every character belongs to exactly one token so joining token texts
 * reproduces the source identically.
 * Ported from pyPrettyVBA (src/pyprettyvba/lexer.py).
 */

import {
  asciiLower,
  IDENT_UNICODE_RE,
  isAsciiDigit,
  isIdentStartAt,
  nameKey,
  WSC_CHARS,
  WSC_CLASS,
} from "./chars.js";
import { canonicalKeyword } from "./keywords.js";
import { parseDateBody } from "./literals.js";

export { nameKey };

export const enum TokenKind {
  NEWLINE = "newline",
  WHITESPACE = "whitespace",
  CONTINUATION = "continuation",
  COMMENT = "comment",
  KEYWORD = "keyword",
  IDENTIFIER = "identifier",
  BRACKETED = "bracketed",
  TYPE_SUFFIX = "type-suffix",
  INTEGER = "integer",
  FLOAT = "float",
  DATE = "date",
  STRING = "string",
  OPERATOR = "operator",
  PUNCTUATION = "punctuation",
  COLON = "colon",
  DIRECTIVE = "directive",
  UNKNOWN = "unknown",
}

export interface Token {
  readonly kind: TokenKind;
  readonly text: string;
  readonly lower: string;
  readonly key: string;
  readonly start: number;
  readonly end: number;
  /** 0-based physical line of the first character. */
  readonly line: number;
}

export function isWordToken(tok: Token): boolean {
  return tok.kind === TokenKind.KEYWORD || tok.kind === TokenKind.IDENTIFIER;
}

export function isTriviaToken(tok: Token): boolean {
  return tok.kind === TokenKind.WHITESPACE || tok.kind === TokenKind.CONTINUATION;
}

function makeToken(kind: TokenKind, text: string, start: number, end: number, line: number): Token {
  if (kind === TokenKind.KEYWORD || kind === TokenKind.IDENTIFIER || kind === TokenKind.BRACKETED) {
    const lower = asciiLower(text);
    return {
      kind,
      text,
      lower,
      key: nameKey(text),
      start,
      end,
      line,
    };
  }
  return {
    kind,
    text,
    lower: text,
    key: text,
    start,
    end,
    line,
  };
}

const WSC_RUN_RE = new RegExp(WSC_CLASS + "+", "y");
const CONTINUATION_RE = new RegExp("_" + WSC_CLASS + "*(?:\\r\\n|\\r|\\n)", "y");
const IDENT_ASCII_RUN_RE = /[A-Za-z0-9_]*/y;
const TO_LINE_END_RE = /[^\r\n]*/y;
const DIGITS_RE = /[0-9]*/y;
const HEX_DIGITS_RE = /[0-9A-Fa-f]*/y;
const OCT_DIGITS_RE = /[0-7]*/y;
const CONTINUED_TAIL_RE = new RegExp(WSC_CLASS + "+_" + WSC_CLASS + "*$");

const OPERATOR_CHARS = new Set(["+", "-", "*", "/", "\\", "^", "=", "&", "!", "?", "<", ">"]);
const PUNCTUATION_CHARS = new Set([".", ",", ";", "(", ")"]);
const TWO_CHAR_OPERATORS = new Set(["<=", ">=", "<>", "=>", "=<", "><"]);

function matchStickyEnd(re: RegExp, src: string, pos: number): number {
  re.lastIndex = pos;
  const m = re.exec(src);
  return m ? pos + m[0].length : pos;
}

function lineEnd(src: string, pos: number): number {
  return matchStickyEnd(TO_LINE_END_RE, src, pos);
}

function countBreaks(src: string, start: number, end: number): number {
  let breaks = 0;
  for (let i = start; i < end; i++) {
    const c = src[i]!;
    if (c === "\r") {
      breaks++;
      if (i + 1 < end && src[i + 1] === "\n") {
        i++;
      }
    } else if (c === "\n") {
      breaks++;
    }
  }
  return breaks;
}

function scanComment(src: string, pos: number): number {
  const n = src.length;
  let cur = pos;
  while (true) {
    const end = lineEnd(src, cur);
    if (end >= n || !CONTINUED_TAIL_RE.test(src.slice(cur, end))) {
      return end;
    }
    cur = end + (src[end] === "\r" && end + 1 < n && src[end + 1] === "\n" ? 2 : 1);
  }
}

function scanString(src: string, pos: number): number {
  const n = src.length;
  let p = pos + 1;
  while (p < n) {
    const c = src[p]!;
    if (c === '"') {
      if (p + 1 < n && src[p + 1] === '"') {
        p += 2;
        continue;
      }
      return p + 1;
    }
    if (c === "\r" || c === "\n") {
      break;
    }
    p++;
  }
  if (p < n) {
    const tail = CONTINUED_TAIL_RE.exec(src.slice(pos + 1, p));
    if (tail) {
      return pos + 1 + tail.index;
    }
  }
  return p;
}

function startsRadixLiteral(src: string, pos: number): boolean {
  const n = src.length;
  if (pos >= n) return false;
  const c = src[pos]!;
  if (c === "h" || c === "H") {
    return pos + 1 < n && /[0-9A-Fa-f]/.test(src[pos + 1]!);
  }
  if (c === "o" || c === "O") {
    return pos + 1 < n && src[pos + 1]! >= "0" && src[pos + 1]! <= "7";
  }
  return c >= "0" && c <= "7";
}

function exponentAt(src: string, pos: number): boolean {
  const n = src.length;
  if (pos >= n) return false;
  const c = src[pos]!;
  if (c !== "D" && c !== "d" && c !== "E" && c !== "e") return false;
  let p = pos + 1;
  if (p < n && (src[p] === "+" || src[p] === "-")) {
    p++;
  }
  return p < n && isAsciiDigit(src[p]!);
}

function scanNumber(src: string, start: number): [TokenKind, number] {
  const n = src.length;
  let pos = start;
  if (src[pos] === "&") {
    const radix = src[pos + 1] ?? "";
    if (radix === "h" || radix === "H") {
      pos = matchStickyEnd(HEX_DIGITS_RE, src, pos + 2);
    } else if (radix === "o" || radix === "O") {
      pos = matchStickyEnd(OCT_DIGITS_RE, src, pos + 2);
    } else {
      pos = matchStickyEnd(OCT_DIGITS_RE, src, pos + 1);
    }
    if (pos < n && (src[pos] === "%" || src[pos] === "&" || src[pos] === "^")) {
      pos++;
    }
    return [TokenKind.INTEGER, pos];
  }

  let isFloat = false;
  pos = matchStickyEnd(DIGITS_RE, src, pos);
  if (pos < n && src[pos] === ".") {
    const after = pos + 1 < n ? src[pos + 1]! : " ";
    if (isAsciiDigit(after) || exponentAt(src, pos + 1) || !(pos + 1 < n && isIdentStartAt(src, pos + 1))) {
      isFloat = true;
      pos = matchStickyEnd(DIGITS_RE, src, pos + 1);
    }
  }
  if (exponentAt(src, pos)) {
    isFloat = true;
    pos++;
    if (src[pos] === "+" || src[pos] === "-") {
      pos++;
    }
    pos = matchStickyEnd(DIGITS_RE, src, pos);
  }
  if (pos < n) {
    const c = src[pos]!;
    if (c === "!" || c === "#" || c === "@") {
      isFloat = true;
      pos++;
    } else if (!isFloat && (c === "%" || c === "&" || c === "^")) {
      pos++;
    }
  }
  return [isFloat ? TokenKind.FLOAT : TokenKind.INTEGER, pos];
}

export function tokenize(src: string): Token[] {
  const tokens: Token[] = [];
  const n = src.length;
  let pos = 0;
  let line = 0;
  let atLineStart = true;
  let atStatementStart = true;

  while (pos < n) {
    const ch = src[pos]!;
    const start = pos;

    if (ch === "\r" || ch === "\n") {
      pos += ch === "\r" && pos + 1 < n && src[pos + 1] === "\n" ? 2 : 1;
      tokens.push(makeToken(TokenKind.NEWLINE, src.slice(start, pos), start, pos, line));
      line++;
      atLineStart = true;
      atStatementStart = true;
      continue;
    }

    if (WSC_CHARS.has(ch)) {
      pos = matchStickyEnd(WSC_RUN_RE, src, pos);
      tokens.push(makeToken(TokenKind.WHITESPACE, src.slice(start, pos), start, pos, line));
      CONTINUATION_RE.lastIndex = pos;
      const cont = CONTINUATION_RE.exec(src);
      if (cont) {
        const end = pos + cont[0].length;
        tokens.push(makeToken(TokenKind.CONTINUATION, src.slice(pos, end), pos, end, line));
        pos = end;
        line++;
      }
      continue;
    }

    if (ch === "'") {
      pos = scanComment(src, pos);
      tokens.push(makeToken(TokenKind.COMMENT, src.slice(start, pos), start, pos, line));
      line += countBreaks(src, start, pos);
      atLineStart = false;
      atStatementStart = false;
      continue;
    }

    if (isIdentStartAt(src, pos)) {
      const cu = src.charCodeAt(pos);
      if (cu < 0x80) {
        pos = matchStickyEnd(IDENT_ASCII_RUN_RE, src, pos + 1);
        if (pos < n && src.charCodeAt(pos) >= 0x80) {
          // Non-ASCII letter, mark, or astral surrogate continues the identifier.
          IDENT_UNICODE_RE.lastIndex = start;
          const m = IDENT_UNICODE_RE.exec(src);
          if (m) pos = start + m[0].length;
        }
      } else {
        IDENT_UNICODE_RE.lastIndex = start;
        const m = IDENT_UNICODE_RE.exec(src);
        pos = m ? start + m[0].length : pos + (src.codePointAt(pos)! > 0xffff ? 2 : 1);
      }
      const word = src.slice(start, pos);
      if (atStatementStart && word.length === 3 && asciiLower(word) === "rem") {
        pos = scanComment(src, pos);
        tokens.push(makeToken(TokenKind.COMMENT, src.slice(start, pos), start, pos, line));
        line += countBreaks(src, start, pos);
        atLineStart = false;
        atStatementStart = false;
        continue;
      }
      const kind = canonicalKeyword(word) !== null ? TokenKind.KEYWORD : TokenKind.IDENTIFIER;
      tokens.push(makeToken(kind, word, start, pos, line));
      atLineStart = false;
      atStatementStart = false;
      if (pos < n && (src[pos] === "$" || src[pos] === "%" || src[pos] === "@")) {
        tokens.push(makeToken(TokenKind.TYPE_SUFFIX, src[pos]!, pos, pos + 1, line));
        pos++;
      }
      continue;
    }

    if (
      isAsciiDigit(ch) ||
      (ch === "." && pos + 1 < n && isAsciiDigit(src[pos + 1]!)) ||
      (ch === "&" && startsRadixLiteral(src, pos + 1))
    ) {
      const [kind, endPos] = scanNumber(src, pos);
      pos = endPos;
      tokens.push(makeToken(kind, src.slice(start, pos), start, pos, line));
      atStatementStart = atLineStart && kind === TokenKind.INTEGER;
      atLineStart = false;
      continue;
    }

    if (ch === '"') {
      pos = scanString(src, pos);
      tokens.push(makeToken(TokenKind.STRING, src.slice(start, pos), start, pos, line));
      atLineStart = false;
      atStatementStart = false;
      continue;
    }

    if (ch === "[") {
      const close = src.indexOf("]", pos + 1);
      const stop = lineEnd(src, pos + 1);
      pos = close >= 0 && close < stop ? close + 1 : stop;
      tokens.push(makeToken(TokenKind.BRACKETED, src.slice(start, pos), start, pos, line));
      atLineStart = false;
      atStatementStart = false;
      if (pos < n && (src[pos] === "$" || src[pos] === "%" || src[pos] === "@")) {
        tokens.push(makeToken(TokenKind.TYPE_SUFFIX, src[pos]!, pos, pos + 1, line));
        pos++;
      }
      continue;
    }

    if (ch === "#") {
      if (atLineStart) {
        pos++;
        tokens.push(makeToken(TokenKind.DIRECTIVE, "#", start, pos, line));
        atLineStart = false;
        atStatementStart = false;
        continue;
      }
      const close = src.indexOf("#", pos + 1);
      const stop = lineEnd(src, pos + 1);
      if (close >= 0 && close < stop && parseDateBody(src.slice(pos + 1, close)) !== null) {
        pos = close + 1;
        tokens.push(makeToken(TokenKind.DATE, src.slice(start, pos), start, pos, line));
      } else {
        pos++;
        tokens.push(makeToken(TokenKind.OPERATOR, "#", start, pos, line));
      }
      atLineStart = false;
      atStatementStart = false;
      continue;
    }

    if (ch === ":") {
      if (pos + 1 < n && src[pos + 1] === "=") {
        pos += 2;
        tokens.push(makeToken(TokenKind.OPERATOR, ":=", start, pos, line));
        atLineStart = false;
        atStatementStart = false;
      } else {
        pos++;
        tokens.push(makeToken(TokenKind.COLON, ":", start, pos, line));
        atLineStart = false;
        atStatementStart = true;
      }
      continue;
    }

    if (OPERATOR_CHARS.has(ch)) {
      let step = 1;
      if ((ch === "<" || ch === ">" || ch === "=") && pos + 1 < n) {
        const pair = src.slice(pos, pos + 2);
        if (TWO_CHAR_OPERATORS.has(pair)) step = 2;
      }
      pos += step;
      tokens.push(makeToken(TokenKind.OPERATOR, src.slice(start, pos), start, pos, line));
      atLineStart = false;
      atStatementStart = false;
      continue;
    }

    if (PUNCTUATION_CHARS.has(ch)) {
      pos++;
      tokens.push(makeToken(TokenKind.PUNCTUATION, ch, start, pos, line));
      atLineStart = false;
      atStatementStart = false;
      continue;
    }

    const cp = src.codePointAt(pos)!;
    const step = cp > 0xffff ? 2 : 1;
    pos += step;
    tokens.push(makeToken(TokenKind.UNKNOWN, src.slice(start, pos), start, pos, line));
    atLineStart = false;
    atStatementStart = false;
  }

  return tokens;
}
