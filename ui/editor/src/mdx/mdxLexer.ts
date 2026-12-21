/*
 * MDX, cut into tokens with their offsets: what the checks, completion, hover and the formatter
 * read. MDX names are bracketed ([Sales], where ]] is a bracket) or bare (Measures, Members), and
 * are joined into paths by dots: [Sales].[Region].&[North].Children. A key is & and a bracket.
 * Strings take either quote (the old calculated member syntax quotes a whole expression in '').
 * A bracket or string left open at the end of the text is still a token, marked unterminated, so
 * completion can work inside one.
 */

export type MdxTokenKind =
  | "space"
  | "comment"
  | "string"
  | "number"
  | "bracket" // [Name]
  | "ident" // a function, keyword or bare name
  | "dot"
  | "amp" // & before a key: &[North]
  | "operator"
  | "open"
  | "close"
  | "comma"
  | "braceOpen"
  | "braceClose"
  | "unknown";

export interface MdxToken {
  readonly kind: MdxTokenKind;
  readonly start: number;
  readonly end: number;
  readonly text: string;
  /** A bracket's name with ]] undone; a string's text with its doubled quotes undone. */
  readonly value?: string;
  readonly unterminated?: boolean;
}

const OPERATORS = ["<=", ">=", "<>", "=", "<", ">", "+", "-", "*", "/", "^", ":", "|"];

export function lexMdx(text: string): MdxToken[] {
  const tokens: MdxToken[] = [];
  let i = 0;
  const n = text.length;
  const push = (kind: MdxTokenKind, start: number, end: number, extra?: { value?: string; unterminated?: boolean }): void => {
    tokens.push({ kind, start, end, text: text.slice(start, end), ...(extra ?? {}) });
  };

  while (i < n) {
    const c = text[i]!;
    const start = i;

    if (/[\s\u00a0]/.test(c)) {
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
      const kind: MdxTokenKind = c === "[" ? "bracket" : "string";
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
        // A name does not run over a line end, so an unclosed one leaves the rest readable.
        if ((ch === "\n" || ch === "\r") && kind === "bracket") break;
        value += ch;
        i++;
      }
      push(kind, start, i, closed ? { value } : { value, unterminated: true });
      continue;
    }

    if (/[0-9]/.test(c) || (c === "." && /[0-9]/.test(text[i + 1] ?? "") && !isPathEnd(tokens))) {
      while (i < n && /[0-9]/.test(text[i]!)) i++;
      if (text[i] === "." && /[0-9]/.test(text[i + 1] ?? "")) {
        i++;
        while (i < n && /[0-9]/.test(text[i]!)) i++;
      }
      if ((text[i] === "e" || text[i] === "E") && /[0-9+-]/.test(text[i + 1] ?? "")) {
        i += 2;
        while (i < n && /[0-9]/.test(text[i]!)) i++;
      }
      push("number", start, i);
      continue;
    }

    if (/[A-Za-z_$\u00c0-\uffff]/.test(c)) {
      while (i < n && /[A-Za-z0-9_$\u00c0-\uffff]/.test(text[i]!)) i++;
      push("ident", start, i);
      continue;
    }

    if (c === ".") { i++; push("dot", start, i); continue; }
    if (c === "&") { i++; push("amp", start, i); continue; }
    if (c === "(") { i++; push("open", start, i); continue; }
    if (c === ")") { i++; push("close", start, i); continue; }
    if (c === ",") { i++; push("comma", start, i); continue; }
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

/** Whether the last token ends a name, so a following ".5" is a dot and a number, not 0.5. */
function isPathEnd(tokens: readonly MdxToken[]): boolean {
  const last = tokens[tokens.length - 1];
  return last !== undefined && (last.kind === "bracket" || last.kind === "ident" || last.kind === "close");
}

/** The tokens that mean something: no spaces, no comments. */
export function significantMdx(tokens: readonly MdxToken[]): MdxToken[] {
  return tokens.filter((one) => one.kind !== "space" && one.kind !== "comment");
}

/** A name in brackets, ] doubled. */
export function mdxName(name: string): string {
  return `[${name.replace(/]/g, "]]")}]`;
}

/** The words MDX statements are built from: not functions, and not names. */
export const MDX_KEYWORDS: ReadonlySet<string> = new Set([
  "SELECT", "FROM", "WHERE", "WITH", "MEMBER", "SET", "AS", "ON", "COLUMNS", "ROWS", "PAGES",
  "SECTIONS", "CHAPTERS", "AXIS", "NON", "EMPTY", "DIMENSION", "PROPERTIES", "CELL", "AND", "OR",
  "NOT", "XOR", "IS", "NULL", "CASE", "WHEN", "THEN", "ELSE", "END", "SOLVE_ORDER",
  "FORMAT_STRING", "VISIBLE", "DESC", "ASC", "BASC", "BDESC", "TRUE", "FALSE", "EXISTING",
  "HAVING", "DRILLTHROUGH", "MAXROWS", "FIRSTROWSET", "RETURN", "CURRENTCUBE", "SESSION",
  "CREATE", "DYNAMIC", "STATIC", "HIDDEN", "BEFORE", "AFTER", "SELF", "SELF_AND_AFTER",
  "SELF_AND_BEFORE", "SELF_BEFORE_AFTER", "LEAVES", "POST", "RECURSIVE", "INCLUDE_CALC_MEMBERS",
  "EXCLUDEEMPTY", "INCLUDEEMPTY", "MATCHING",
]);

/** The words that place an axis: ON COLUMNS, ON ROWS... (or ON 0, ON 1). */
export const MDX_AXES: ReadonlySet<string> = new Set(["COLUMNS", "ROWS", "PAGES", "SECTIONS", "CHAPTERS"]);
