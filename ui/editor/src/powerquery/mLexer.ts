import "../i18nCatalog.js";
import { uiT } from "../i18n.js";
import { M_INTRINSIC_MAP, M_KEYWORD_SET, unquoteMIdentifier } from "./mCatalog";

export type MTokenKind =
  | "keyword"
  | "intrinsic"
  | "identifier"
  | "quotedIdentifier"
  | "string"
  | "number"
  | "operator"
  | "punct"
  | "comment"
  | "invalid";

export interface MToken {
  readonly kind: MTokenKind;
  /** Raw source slice. */
  readonly text: string;
  /** Logical identifier name (unquoted for #"..." identifiers) or raw text. */
  readonly value: string;
  /** 0-based UTF-16 offset in source. */
  readonly start: number;
  readonly end: number;
  /** 1-based line and 1-based column. */
  readonly startLine: number;
  readonly startColumn: number;
  readonly endLine: number;
  readonly endColumn: number;
}

export interface MLexError {
  readonly message: string;
  readonly code: string;
  readonly start: number;
  readonly end: number;
  readonly startLine: number;
  readonly startColumn: number;
  readonly endLine: number;
  readonly endColumn: number;
}

export interface MLexResult {
  /** Non-comment tokens in source order. */
  readonly tokens: readonly MToken[];
  /** All tokens including comments in source order. */
  readonly allTokens: readonly MToken[];
  readonly errors: readonly MLexError[];
  /** 0-based start offset of each 1-based line (lineStarts[0] === 0). */
  readonly lineStarts: readonly number[];
}

const UNICODE_IDENT_START_RE = /^[\p{L}\p{Nl}]$/u;
const UNICODE_IDENT_PART_RE = /^[\p{L}\p{Nl}\p{Nd}\p{Mn}\p{Mc}\p{Pc}]$/u;

function isIdentStart(ch: number): boolean {
  if ((ch >= 65 && ch <= 90) || (ch >= 97 && ch <= 122) || ch === 95) {
    return true;
  }
  if (ch < 0x80 || ch === 0xa0 || ch === 0xfeff || ch === 0x2028 || ch === 0x2029) {
    return false;
  }
  return UNICODE_IDENT_START_RE.test(String.fromCharCode(ch));
}

function isIdentPart(ch: number): boolean {
  if ((ch >= 65 && ch <= 90) || (ch >= 97 && ch <= 122) || (ch >= 48 && ch <= 57) || ch === 95) {
    return true;
  }
  if (ch < 0x80 || ch === 0xa0 || ch === 0xfeff || ch === 0x2028 || ch === 0x2029) {
    return false;
  }
  return UNICODE_IDENT_PART_RE.test(String.fromCharCode(ch));
}

function isDigit(ch: number): boolean {
  return ch >= 48 && ch <= 57;
}

function isHexDigit(ch: number): boolean {
  return (ch >= 48 && ch <= 57) || (ch >= 65 && ch <= 70) || (ch >= 97 && ch <= 102);
}

export function lexM(source: string): MLexResult {
  const tokens: MToken[] = [];
  const allTokens: MToken[] = [];
  const errors: MLexError[] = [];
  const lineStarts: number[] = [0];

  const len = source.length;
  let pos = 0;
  let line = 1;
  let col = 1;

  const advance = (): number => {
    const code = source.charCodeAt(pos);
    pos++;
    if (code === 13) {
      if (pos < len && source.charCodeAt(pos) === 10) {
        pos++;
      }
      line++;
      col = 1;
      lineStarts.push(pos);
    } else if (code === 10) {
      line++;
      col = 1;
      lineStarts.push(pos);
    } else {
      col++;
    }
    return code;
  };

  const pushTok = (
    kind: MTokenKind,
    start: number,
    startLine: number,
    startColumn: number,
    value?: string,
  ): void => {
    const text = source.slice(start, pos);
    const tok: MToken = {
      kind,
      text,
      value: value ?? text,
      start,
      end: pos,
      startLine,
      startColumn,
      endLine: line,
      endColumn: col,
    };
    allTokens.push(tok);
    if (kind !== "comment") {
      tokens.push(tok);
    }
  };

  while (pos < len) {
    const ch = source.charCodeAt(pos);

    // Whitespace (space, tab, LF, VT, FF, CR, NBSP, BOM, Unicode line/paragraph separators)
    if (
      ch === 32 ||
      ch === 9 ||
      ch === 10 ||
      ch === 11 ||
      ch === 12 ||
      ch === 13 ||
      ch === 0xa0 ||
      ch === 0xfeff ||
      ch === 0x2028 ||
      ch === 0x2029
    ) {
      advance();
      continue;
    }

    const start = pos;
    const startLine = line;
    const startCol = col;

    // Single-line comment //
    if (ch === 47 && pos + 1 < len && source.charCodeAt(pos + 1) === 47) {
      advance();
      advance();
      while (pos < len) {
        const c = source.charCodeAt(pos);
        if (c === 13 || c === 10 || c === 0x2028 || c === 0x2029) break;
        advance();
      }
      pushTok("comment", start, startLine, startCol);
      continue;
    }

    // Multi-line comment /* ... */
    if (ch === 47 && pos + 1 < len && source.charCodeAt(pos + 1) === 42) {
      advance();
      advance();
      let closed = false;
      while (pos < len) {
        if (source.charCodeAt(pos) === 42 && pos + 1 < len && source.charCodeAt(pos + 1) === 47) {
          advance();
          advance();
          closed = true;
          break;
        }
        advance();
      }
      if (!closed) {
        errors.push({
          code: "PQ001",
          message: uiT("ui.vbide.pq.lex.unterminatedBlockComment"),
          start,
          end: pos,
          startLine,
          startColumn: startCol,
          endLine: line,
          endColumn: col,
        });
      }
      pushTok("comment", start, startLine, startCol);
      continue;
    }

    // String literal "..." (supports "" escape and multiline)
    if (ch === 34) {
      advance();
      let closed = false;
      while (pos < len) {
        if (source.charCodeAt(pos) === 34) {
          advance();
          if (pos < len && source.charCodeAt(pos) === 34) {
            advance();
            continue;
          }
          closed = true;
          break;
        }
        advance();
      }
      if (!closed) {
        errors.push({
          code: "PQ002",
          message: uiT("ui.vbide.pq.lex.unterminatedString"),
          start,
          end: pos,
          startLine,
          startColumn: startCol,
          endLine: line,
          endColumn: col,
        });
      }
      pushTok("string", start, startLine, startCol);
      continue;
    }

    // Quoted identifier #"..." or intrinsic #date, #table, #shared, etc.
    if (ch === 35) {
      if (pos + 1 < len && source.charCodeAt(pos + 1) === 34) {
        advance();
        advance();
        let closed = false;
        while (pos < len) {
          if (source.charCodeAt(pos) === 34) {
            advance();
            if (pos < len && source.charCodeAt(pos) === 34) {
              advance();
              continue;
            }
            closed = true;
            break;
          }
          advance();
        }
        if (!closed) {
          errors.push({
            code: "PQ003",
            message: uiT("ui.vbide.pq.lex.unterminatedQuotedIdent"),
            start,
            end: pos,
            startLine,
            startColumn: startCol,
            endLine: line,
            endColumn: col,
          });
        }
        const raw = source.slice(start, pos);
        pushTok("quotedIdentifier", start, startLine, startCol, unquoteMIdentifier(raw));
        continue;
      }
      if (pos + 1 < len && isIdentStart(source.charCodeAt(pos + 1))) {
        advance();
        while (pos < len && isIdentPart(source.charCodeAt(pos))) {
          advance();
        }
        const word = source.slice(start, pos);
        if (M_INTRINSIC_MAP.has(word)) {
          pushTok("intrinsic", start, startLine, startCol, word);
        } else {
          errors.push({
            code: "PQ004",
            message: uiT("ui.vbide.pq.lex.unknownIntrinsic", { word }),
            start,
            end: pos,
            startLine,
            startColumn: startCol,
            endLine: line,
            endColumn: col,
          });
          pushTok("invalid", start, startLine, startCol, word);
        }
        continue;
      }
      advance();
      errors.push({
        code: "PQ005",
        message:
          "Unexpected '#' (expected quoted identifier '#\"...\"' or intrinsic such as '#date').",
        start,
        end: pos,
        startLine,
        startColumn: startCol,
        endLine: line,
        endColumn: col,
      });
      pushTok("invalid", start, startLine, startCol);
      continue;
    }

    // Number literal (hex 0x... or decimal/float/exponent)
    if (isDigit(ch) || (ch === 46 && pos + 1 < len && isDigit(source.charCodeAt(pos + 1)))) {
      if (
        ch === 48 &&
        pos + 1 < len &&
        (source.charCodeAt(pos + 1) === 120 || source.charCodeAt(pos + 1) === 88)
      ) {
        advance();
        advance();
        let hexDigits = 0;
        while (pos < len && isHexDigit(source.charCodeAt(pos))) {
          advance();
          hexDigits++;
        }
        if (hexDigits === 0) {
          errors.push({
            code: "PQ005",
            message:
              "Invalid hexadecimal number literal: expected at least one hex digit after '0x'.",
            start,
            end: pos,
            startLine,
            startColumn: startCol,
            endLine: line,
            endColumn: col,
          });
          pushTok("invalid", start, startLine, startCol);
        } else {
          pushTok("number", start, startLine, startCol);
        }
        continue;
      }
      while (pos < len && isDigit(source.charCodeAt(pos))) {
        advance();
      }
      if (
        pos < len &&
        source.charCodeAt(pos) === 46 &&
        pos + 1 < len &&
        isDigit(source.charCodeAt(pos + 1))
      ) {
        advance();
        while (pos < len && isDigit(source.charCodeAt(pos))) {
          advance();
        }
      }
      if (pos < len && (source.charCodeAt(pos) === 101 || source.charCodeAt(pos) === 69)) {
        const next = pos + 1 < len ? source.charCodeAt(pos + 1) : 0;
        const afterSign = pos + 2 < len ? source.charCodeAt(pos + 2) : 0;
        if (isDigit(next) || ((next === 43 || next === 45) && isDigit(afterSign))) {
          advance();
          if (next === 43 || next === 45) advance();
          while (pos < len && isDigit(source.charCodeAt(pos))) {
            advance();
          }
        }
      }
      pushTok("number", start, startLine, startCol);
      continue;
    }

    // Identifiers and keywords (M generalized identifiers allow single internal dots, e.g. Table.AddColumn)
    if (isIdentStart(ch)) {
      while (pos < len) {
        while (pos < len && isIdentPart(source.charCodeAt(pos))) {
          advance();
        }
        if (
          pos < len &&
          source.charCodeAt(pos) === 46 &&
          pos + 1 < len &&
          isIdentStart(source.charCodeAt(pos + 1))
        ) {
          advance();
          continue;
        }
        break;
      }
      const word = source.slice(start, pos);
      if (M_KEYWORD_SET.has(word)) {
        pushTok("keyword", start, startLine, startCol, word);
      } else {
        pushTok("identifier", start, startLine, startCol, word);
      }
      continue;
    }

    // Multi-character operators and ellipsis
    if (ch === 46) {
      if (pos + 2 < len && source.charCodeAt(pos + 1) === 46 && source.charCodeAt(pos + 2) === 46) {
        advance();
        advance();
        advance();
        pushTok("punct", start, startLine, startCol);
        continue;
      }
      if (pos + 1 < len && source.charCodeAt(pos + 1) === 46) {
        advance();
        advance();
        pushTok("operator", start, startLine, startCol);
        continue;
      }
      advance();
      pushTok("punct", start, startLine, startCol);
      continue;
    }

    if (ch === 61 && pos + 1 < len && source.charCodeAt(pos + 1) === 62) {
      advance();
      advance();
      pushTok("operator", start, startLine, startCol);
      continue;
    }
    if (
      ch === 60 &&
      pos + 1 < len &&
      (source.charCodeAt(pos + 1) === 62 || source.charCodeAt(pos + 1) === 61)
    ) {
      advance();
      advance();
      pushTok("operator", start, startLine, startCol);
      continue;
    }
    if (ch === 62 && pos + 1 < len && source.charCodeAt(pos + 1) === 61) {
      advance();
      advance();
      pushTok("operator", start, startLine, startCol);
      continue;
    }
    if (ch === 63 && pos + 1 < len && source.charCodeAt(pos + 1) === 63) {
      advance();
      advance();
      pushTok("operator", start, startLine, startCol);
      continue;
    }

    // Single-character punctuation
    if (
      ch === 40 ||
      ch === 41 || // ( )
      ch === 91 ||
      ch === 93 || // [ ]
      ch === 123 ||
      ch === 125 || // { }
      ch === 44 ||
      ch === 59 // , ;
    ) {
      advance();
      pushTok("punct", start, startLine, startCol);
      continue;
    }

    // Single-character operators
    if (
      ch === 61 ||
      ch === 43 ||
      ch === 45 ||
      ch === 42 ||
      ch === 47 ||
      ch === 38 ||
      ch === 60 ||
      ch === 62 ||
      ch === 63 ||
      ch === 64 ||
      ch === 33
    ) {
      advance();
      pushTok("operator", start, startLine, startCol);
      continue;
    }

    // Unknown character
    advance();
    errors.push({
      code: "PQ005",
      message: uiT("ui.vbide.pq.lex.unexpectedChar", { ch: source.slice(start, pos) }),
      start,
      end: pos,
      startLine,
      startColumn: startCol,
      endLine: line,
      endColumn: col,
    });
    pushTok("invalid", start, startLine, startCol);
  }

  return { tokens, allTokens, errors, lineStarts };
}

export function computeLineStarts(source: string): number[] {
  const starts: number[] = [0];
  for (let i = 0; i < source.length; i++) {
    const ch = source.charCodeAt(i);
    if (ch === 13) {
      if (source.charCodeAt(i + 1) === 10) i++;
      starts.push(i + 1);
    } else if (ch === 10) {
      starts.push(i + 1);
    }
  }
  return starts;
}

export function offsetToPosition(
  lineStarts: readonly number[],
  offset: number,
): { line: number; column: number } {
  let lo = 0;
  let hi = lineStarts.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >>> 1;
    if ((lineStarts[mid] ?? 0) <= offset) {
      lo = mid + 1;
    } else {
      hi = mid - 1;
    }
  }
  const lineIdx = Math.max(0, hi);
  const start = lineStarts[lineIdx] ?? 0;
  return { line: lineIdx + 1, column: offset - start + 1 };
}

export function positionToOffset(
  lineStarts: readonly number[],
  line: number,
  column: number,
  maxOffset?: number,
): number {
  if (lineStarts.length === 0) return 0;
  const lineIdx = Math.max(0, Math.min(lineStarts.length - 1, line - 1));
  const raw = (lineStarts[lineIdx] ?? 0) + Math.max(0, column - 1);
  return maxOffset !== undefined ? Math.max(0, Math.min(maxOffset, raw)) : Math.max(0, raw);
}
