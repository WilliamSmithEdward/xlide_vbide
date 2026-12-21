/*
 * DAX, cut into tokens with their offsets: what the checks, completion, hover and the formatter
 * all read. DAX's names come three ways - bare (Sales, CALCULATE), quoted ('Sales Data', where ''
 * is a quote) and bracketed ([Total Amount], where ]] is a bracket) - and a name left open at the
 * end of the text is still a token, marked unterminated, so completion can work inside one.
 */

export type DaxTokenKind =
  | "space"
  | "comment"
  | "string"
  | "number"
  | "quoted" // 'Table Name'
  | "bracket" // [Column or Measure]
  | "ident" // a function, keyword, variable or bare table name
  | "operator"
  | "open" // (
  | "close" // )
  | "comma"
  | "braceOpen" // {
  | "braceClose" // }
  | "unknown";

export interface DaxToken {
  readonly kind: DaxTokenKind;
  readonly start: number;
  readonly end: number;
  readonly text: string;
  /** The name a quoted or bracketed token holds, with its doubled quotes or brackets undone; a string's text. */
  readonly value?: string;
  /** True for a string, quoted name, bracketed name or block comment the text ends inside. */
  readonly unterminated?: boolean;
}

const OPERATORS = ["&&", "||", "<=", ">=", "<>", "==", "=", "<", ">", "+", "-", "*", "/", "^", "&", "!"];

/** Every token of a text, spaces and comments included, end to end. */
export function lexDax(text: string): DaxToken[] {
  const tokens: DaxToken[] = [];
  let i = 0;
  const n = text.length;
  const push = (kind: DaxTokenKind, start: number, end: number, extra?: { value?: string; unterminated?: boolean }): void => {
    tokens.push({ kind, start, end, text: text.slice(start, end), ...(extra ?? {}) });
  };

  while (i < n) {
    const c = text[i]!;
    const start = i;

    if (c === " " || c === "\t" || c === "\r" || c === "\n" || c === "\u00a0") {
      while (i < n && /[\s\u00a0]/.test(text[i]!)) i++;
      push("space", start, i);
      continue;
    }

    if ((c === "/" && text[i + 1] === "/") || (c === "-" && text[i + 1] === "-")) {
      while (i < n && text[i] !== "\n" && text[i] !== "\r") i++;
      push("comment", start, i);
      continue;
    }

    if (c === "/" && text[i + 1] === "*") {
      const close = text.indexOf("*/", i + 2);
      i = close < 0 ? n : close + 2;
      push("comment", start, i, close < 0 ? { unterminated: true } : undefined);
      continue;
    }

    if (c === '"' || c === "'" || c === "[") {
      const closer = c === "[" ? "]" : c;
      const kind: DaxTokenKind = c === '"' ? "string" : c === "'" ? "quoted" : "bracket";
      let value = "";
      i++;
      let closed = false;
      while (i < n) {
        const ch = text[i]!;
        if (ch === closer) {
          if (text[i + 1] === closer) {
            value += closer;
            i += 2;
            continue;
          }
          i++;
          closed = true;
          break;
        }
        // A name does not run over a line end: an unclosed one ends there, so the rest still reads.
        if ((ch === "\n" || ch === "\r") && kind !== "string") break;
        value += ch;
        i++;
      }
      push(kind, start, i, closed ? { value } : { value, unterminated: true });
      continue;
    }

    if (/[0-9]/.test(c) || (c === "." && /[0-9]/.test(text[i + 1] ?? ""))) {
      while (i < n && /[0-9]/.test(text[i]!)) i++;
      if (text[i] === "." && /[0-9]/.test(text[i + 1] ?? "")) {
        i++;
        while (i < n && /[0-9]/.test(text[i]!)) i++;
      } else if (text[i] === ".") {
        i++;
      }
      if ((text[i] === "e" || text[i] === "E") && /[0-9+-]/.test(text[i + 1] ?? "")) {
        i += 2;
        while (i < n && /[0-9]/.test(text[i]!)) i++;
      }
      push("number", start, i);
      continue;
    }

    if (/[A-Za-z_\u00c0-\uffff]/.test(c)) {
      while (i < n && /[A-Za-z0-9_.\u00c0-\uffff]/.test(text[i]!)) i++;
      // A trailing dot is not part of a name (PERCENTILE.INC is; "x." is x and a dot).
      while (i > start + 1 && text[i - 1] === ".") i--;
      push("ident", start, i);
      continue;
    }

    if (c === "(") { i++; push("open", start, i); continue; }
    if (c === ")") { i++; push("close", start, i); continue; }
    if (c === "," || c === ";") { i++; push("comma", start, i); continue; }
    if (c === "{") { i++; push("braceOpen", start, i); continue; }
    if (c === "}") { i++; push("braceClose", start, i); continue; }

    const op = OPERATORS.find((one) => text.startsWith(one, i));
    if (op) {
      i += op.length;
      push("operator", start, i);
      continue;
    }

    i++;
    push("unknown", start, i);
  }

  return tokens;
}

/** The tokens that mean something: no spaces, no comments. */
export function significant(tokens: readonly DaxToken[]): DaxToken[] {
  return tokens.filter((one) => one.kind !== "space" && one.kind !== "comment");
}

/** A table's name as DAX writes it: bare when it can be, quoted otherwise. */
export function tableRef(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) && !DAX_KEYWORDS.has(name.toUpperCase())
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

/** A column's or measure's name in brackets, ] doubled. */
export function bracketRef(name: string): string {
  return `[${name.replace(/]/g, "]]")}]`;
}

/** The words a query is built from, which are not functions and cannot be bare table names. */
export const DAX_KEYWORDS: ReadonlySet<string> = new Set([
  "EVALUATE", "DEFINE", "MEASURE", "VAR", "RETURN", "ORDER", "BY", "ASC", "DESC", "START", "AT",
  "IN", "NOT", "TRUE", "FALSE", "COLUMN", "TABLE", "FUNCTION", "CALCULATION", "MPARAMETER",
]);
