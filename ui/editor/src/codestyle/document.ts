/*
 * The module model the rules read: export headers, logical lines, and statements.
 */

import { isWordToken, tokenize, TokenKind, type Token } from "./lexer.js";

const VERSION_RE = /^VERSION\s+\d/i;
const OBJECT_RE = /^Object\s*=/i;
const BEGIN_RE = /^(?:BEGIN|BeginProperty)(?:\s|$)/i;
const END_RE = /^(?:END|EndProperty)\s*$/i;
const ATTRIBUTE_RE = /^Attribute\s+VB_/i;
const LINE_RE = /[^\r\n]*(?:\r\n|\r|\n)|[^\r\n]+$/g;

/**
 * Splits an exported VBA module into `[header, body]` so `header + body === text`.
 * Export headers (VERSION / Object / BEGIN..END / leading Attribute VB_*) are never formatted.
 */
export function splitHeader(text: string): [string, string] {
  // O(1) fast path: 99.9% of live VBE modules do not begin with an export header (`VERSION` or
  // `Attribute VB_`). Check the first non-blank line before scanning the full file.
  let scan = 0;
  const len = text.length;
  while (scan < len) {
    let eol = text.indexOf("\n", scan);
    const cr = text.indexOf("\r", scan);
    if (cr !== -1 && (eol === -1 || cr < eol)) eol = cr;
    const lineEnd = eol === -1 ? len : eol;
    const line = text.slice(scan, lineEnd);
    const trimmed = line.trim();
    if (trimmed.length === 0) {
      scan = eol === -1 ? len : eol + (text[eol] === "\r" && text[eol + 1] === "\n" ? 2 : 1);
      continue;
    }
    if (scan === 0 && VERSION_RE.test(line)) break;
    if (ATTRIBUTE_RE.test(line)) break;
    return ["", text];
  }
  if (scan >= len) return ["", text];

  const lines: string[] = [];
  LINE_RE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = LINE_RE.exec(text)) !== null) {
    if (match[0].length === 0) break;
    lines.push(match[0]);
  }
  let i = 0;
  if (lines.length > 0 && VERSION_RE.test(lines[0]!)) {
    i = 1;
    while (i < lines.length && OBJECT_RE.test(lines[i]!.trim())) {
      i++;
    }
    if (i < lines.length && BEGIN_RE.test(lines[i]!.trim())) {
      let depth = 0;
      while (i < lines.length) {
        const stripped = lines[i]!.trim();
        if (BEGIN_RE.test(stripped)) depth++;
        else if (END_RE.test(stripped)) depth--;
        i++;
        if (depth <= 0) break;
      }
    }
  }
  while (i < lines.length) {
    if (ATTRIBUTE_RE.test(lines[i]!)) {
      i++;
      continue;
    }
    let afterBlanks = i;
    while (afterBlanks < lines.length && lines[afterBlanks]!.trim().length === 0) {
      afterBlanks++;
    }
    if (afterBlanks > i && afterBlanks < lines.length && ATTRIBUTE_RE.test(lines[afterBlanks]!)) {
      i = afterBlanks;
      continue;
    }
    break;
  }
  let cut = 0;
  for (let k = 0; k < i; k++) {
    cut += lines[k]!.length;
  }
  return [text.slice(0, cut), text.slice(cut)];
}

export const enum LineKind {
  BLANK = "blank",
  COMMENT = "comment",
  CODE = "code",
  DIRECTIVE = "directive",
  ATTRIBUTE = "attribute",
}

export const enum StatementKind {
  OTHER = "other",
  PROC_START = "proc-start",
  PROC_END = "proc-end",
  DECLARE = "declare",
  TYPE_START = "type-start",
  TYPE_END = "type-end",
  ENUM_START = "enum-start",
  ENUM_END = "enum-end",
  IF_BLOCK = "if-block",
  IF_SINGLE = "if-single",
  ELSEIF = "elseif",
  ELSE = "else",
  END_IF = "end-if",
  SELECT = "select",
  CASE = "case",
  END_SELECT = "end-select",
  FOR = "for",
  NEXT = "next",
  DO = "do",
  LOOP = "loop",
  WHILE = "while",
  WEND = "wend",
  WITH = "with",
  END_WITH = "end-with",
  VARIABLES = "variables",
  OPTION = "option",
  DEFTYPE = "deftype",
  EVENT = "event",
  IMPLEMENTS = "implements",
  ATTRIBUTE = "attribute",
  CC_IF = "cc-if",
  CC_ELSEIF = "cc-elseif",
  CC_ELSE = "cc-else",
  CC_END_IF = "cc-end-if",
  CC_CONST = "cc-const",
  CC_OTHER = "cc-other",
}

export interface Statement {
  tokens: number[];
  kind: StatementKind;
  count: number;
  name: number | null;
  procKind: string | null;
  colonAfter: boolean;
}

export interface LogicalLine {
  index: number;
  first: number;
  stop: number;
  start: number;
  end: number;
  firstPhysical: number;
  lastPhysical: number;
  kind: LineKind;
  statements: Statement[];
  label: number | null;
  labelColon: number | null;
  comment: number | null;
  head: number | null;
}

const NON_SIGNIFICANT = new Set<TokenKind>([
  TokenKind.WHITESPACE,
  TokenKind.CONTINUATION,
  TokenKind.NEWLINE,
]);

function breaksIn(tok: Token): number[] {
  const out: number[] = [];
  const text = tok.text;
  let k = 0;
  while (k < text.length) {
    const c = text[k]!;
    if (c === "\r") {
      k += k + 1 < text.length && text[k + 1] === "\n" ? 2 : 1;
      out.push(tok.start + k);
      continue;
    }
    if (c === "\n") {
      k++;
      out.push(tok.start + k);
      continue;
    }
    k++;
  }
  return out;
}

function breakCount(tok: Token): number {
  if (tok.kind === TokenKind.CONTINUATION) return 1;
  if (tok.kind === TokenKind.COMMENT) return breaksIn(tok).length;
  return 0;
}

function leadingWsOffset(tokens: readonly Token[], line: LogicalLine): number {
  return line.first < line.stop && tokens[line.first]!.kind === TokenKind.WHITESPACE ? 1 : 0;
}

function findThen(
  tokens: readonly Token[],
  indices: readonly number[],
  startK: number,
): number | null {
  let depth = 0;
  for (let k = startK; k < indices.length; k++) {
    const tok = tokens[indices[k]!]!;
    if (tok.kind === TokenKind.PUNCTUATION) {
      if (tok.text === "(") depth++;
      else if (tok.text === ")") depth--;
    } else if (depth <= 0 && tok.kind === TokenKind.KEYWORD && tok.lower === "then") {
      return k;
    }
  }
  return null;
}

function makeStatement(
  tokens: number[],
  colonAfter = false,
  kind = StatementKind.OTHER,
): Statement {
  return {
    tokens,
    kind,
    count: 1,
    name: null,
    procKind: null,
    colonAfter,
  };
}

function splitStatements(tokens: readonly Token[], indices: readonly number[]): Statement[] {
  const statements: Statement[] = [];
  let current: number[] = [];
  let k = 0;
  while (k < indices.length) {
    const j = indices[k]!;
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.COLON) {
      if (current.length > 0) {
        statements.push(makeStatement(current, true));
      } else if (statements.length > 0) {
        statements[statements.length - 1]!.colonAfter = true;
      }
      current = [];
      k++;
      continue;
    }
    if (current.length === 0 && tok.kind === TokenKind.KEYWORD) {
      const word = tok.lower;
      if (word === "if") {
        const thenAt = findThen(tokens, indices, k + 1);
        if (thenAt !== null && thenAt + 1 < indices.length) {
          statements.push(makeStatement(indices.slice(k)));
          return statements;
        }
      } else if (
        word === "else" &&
        k + 1 < indices.length &&
        tokens[indices[k + 1]!]!.kind !== TokenKind.COLON
      ) {
        statements.push(makeStatement([j]));
        k++;
        continue;
      } else if (word === "elseif") {
        const thenAt = findThen(tokens, indices, k + 1);
        if (thenAt !== null && thenAt + 1 < indices.length) {
          statements.push(makeStatement(indices.slice(k, thenAt + 1)));
          k = thenAt + 1;
          continue;
        }
      }
    }
    current.push(j);
    k++;
  }
  if (current.length > 0) {
    statements.push(makeStatement(current));
  }
  return statements;
}

const PROC_MODIFIERS = new Set(["public", "private", "friend", "global", "static"]);
const TYPE_MODIFIERS = new Set(["public", "private", "global"]);
const VARIABLE_WORDS = new Set(["dim", "static", "const", "redim", "private", "public", "global"]);
const DECLARATION_KEYWORDS = new Set([
  "dim",
  "static",
  "const",
  "private",
  "public",
  "global",
  "shared",
]);
const DEFTYPE_WORDS = new Set([
  "defbool",
  "defbyte",
  "defcur",
  "defdate",
  "defdbl",
  "defint",
  "deflng",
  "deflnglng",
  "deflngptr",
  "defobj",
  "defsng",
  "defstr",
  "defvar",
  "defdec",
]);

function wordAt(tokens: readonly Token[], statement: Statement, k: number): string {
  if (k >= 0 && k < statement.tokens.length) {
    const tok = tokens[statement.tokens[k]!]!;
    if (isWordToken(tok)) return tok.lower;
  }
  return "";
}

function classifyStatement(tokens: readonly Token[], statement: Statement): void {
  const w0 = wordAt(tokens, statement, 0);
  const w1 = wordAt(tokens, statement, 1);
  const first = tokens[statement.tokens[0]!]!;
  if (first.kind !== TokenKind.KEYWORD && first.kind !== TokenKind.IDENTIFIER) {
    return;
  }
  if (w0 === "end" || w0 === "endif") {
    if (w0 === "endif") {
      statement.kind = StatementKind.END_IF;
      return;
    }
    const closers: Record<string, StatementKind> = {
      sub: StatementKind.PROC_END,
      function: StatementKind.PROC_END,
      property: StatementKind.PROC_END,
      if: StatementKind.END_IF,
      select: StatementKind.END_SELECT,
      with: StatementKind.END_WITH,
      type: StatementKind.TYPE_END,
      enum: StatementKind.ENUM_END,
    };
    const closed = closers[w1];
    if (closed !== undefined) {
      statement.kind = closed;
      if (closed === StatementKind.PROC_END) {
        statement.procKind = w1;
      }
    }
    return;
  }
  if (w0 === "if") {
    const thenAt = findThen(tokens, statement.tokens, 1);
    if (thenAt !== null && thenAt + 1 < statement.tokens.length) {
      statement.kind = StatementKind.IF_SINGLE;
    } else if (thenAt !== null && statement.colonAfter) {
      statement.kind = StatementKind.IF_SINGLE;
    } else {
      statement.kind = StatementKind.IF_BLOCK;
    }
    return;
  }
  if (w0 === "elseif") {
    statement.kind = StatementKind.ELSEIF;
    return;
  }
  if (w0 === "else") {
    statement.kind = StatementKind.ELSE;
    return;
  }
  if (w0 === "select" && w1 === "case") {
    statement.kind = StatementKind.SELECT;
    return;
  }
  if (w0 === "case") {
    statement.kind = StatementKind.CASE;
    return;
  }
  if (w0 === "for") {
    statement.kind = StatementKind.FOR;
    return;
  }
  if (w0 === "next") {
    statement.kind = StatementKind.NEXT;
    let commas = 0;
    for (let i = 1; i < statement.tokens.length; i++) {
      const tok = tokens[statement.tokens[i]!]!;
      if (tok.kind === TokenKind.PUNCTUATION && tok.text === ",") commas++;
    }
    statement.count = 1 + commas;
    return;
  }
  if (w0 === "do") {
    statement.kind = StatementKind.DO;
    return;
  }
  if (w0 === "loop") {
    statement.kind = StatementKind.LOOP;
    return;
  }
  if (w0 === "while") {
    statement.kind = StatementKind.WHILE;
    return;
  }
  if (w0 === "wend") {
    statement.kind = StatementKind.WEND;
    return;
  }
  if (w0 === "with") {
    statement.kind = StatementKind.WITH;
    return;
  }
  if (w0 === "option") {
    statement.kind = StatementKind.OPTION;
    return;
  }
  if (DEFTYPE_WORDS.has(w0)) {
    statement.kind = StatementKind.DEFTYPE;
    return;
  }
  if (w0 === "implements") {
    statement.kind = StatementKind.IMPLEMENTS;
    return;
  }

  let k = 0;
  while (PROC_MODIFIERS.has(wordAt(tokens, statement, k))) {
    k++;
  }
  const declared = wordAt(tokens, statement, k);
  if (declared === "sub" || declared === "function") {
    statement.kind = StatementKind.PROC_START;
    statement.procKind = declared;
    statement.name = k + 1 < statement.tokens.length ? k + 1 : null;
    return;
  }
  if (declared === "property") {
    const nextW = wordAt(tokens, statement, k + 1);
    if (nextW === "get" || nextW === "let" || nextW === "set") {
      statement.kind = StatementKind.PROC_START;
      statement.procKind = "property";
      statement.name = k + 2 < statement.tokens.length ? k + 2 : null;
      return;
    }
  }
  if (declared === "declare") {
    statement.kind = StatementKind.DECLARE;
    let m = k + 1;
    if (wordAt(tokens, statement, m) === "ptrsafe") m++;
    const kindW = wordAt(tokens, statement, m);
    if (kindW === "sub" || kindW === "function") {
      statement.name = m + 1 < statement.tokens.length ? m + 1 : null;
    }
    return;
  }
  if (declared === "event") {
    statement.kind = StatementKind.EVENT;
    statement.name = k + 1 < statement.tokens.length ? k + 1 : null;
    return;
  }
  if (declared === "type" || declared === "enum") {
    let allTypeMods = true;
    for (let m = 0; m < k; m++) {
      if (!TYPE_MODIFIERS.has(wordAt(tokens, statement, m))) {
        allTypeMods = false;
        break;
      }
    }
    if (allTypeMods) {
      const nameAt = k + 1;
      if (nameAt < statement.tokens.length) {
        const nameTok = tokens[statement.tokens[nameAt]!]!;
        if (
          nameTok.kind === TokenKind.IDENTIFIER ||
          nameTok.kind === TokenKind.KEYWORD ||
          nameTok.kind === TokenKind.BRACKETED
        ) {
          statement.kind =
            declared === "type" ? StatementKind.TYPE_START : StatementKind.ENUM_START;
          statement.name = nameAt;
          return;
        }
      }
    }
  }
  if (VARIABLE_WORDS.has(w0)) {
    statement.kind = StatementKind.VARIABLES;
  }
}

function classifyDirective(tokens: readonly Token[], indices: readonly number[]): StatementKind {
  const w1 =
    indices.length > 1 && isWordToken(tokens[indices[1]!]!) ? tokens[indices[1]!]!.lower : "";
  const w2 =
    indices.length > 2 && isWordToken(tokens[indices[2]!]!) ? tokens[indices[2]!]!.lower : "";
  if (w1 === "if") return StatementKind.CC_IF;
  if (w1 === "elseif") return StatementKind.CC_ELSEIF;
  if (w1 === "else") return StatementKind.CC_ELSE;
  if (w1 === "endif" || (w1 === "end" && w2 === "if")) return StatementKind.CC_END_IF;
  if (w1 === "const") return StatementKind.CC_CONST;
  return StatementKind.CC_OTHER;
}

export function declarationItems(
  tokens: readonly Token[],
  statement: Statement,
): [number[], number[][]] | null {
  if (statement.kind !== StatementKind.VARIABLES) return null;
  const indices = statement.tokens;
  const keywords: number[] = [];
  let k = 0;
  while (
    k < indices.length &&
    isWordToken(tokens[indices[k]!]!) &&
    DECLARATION_KEYWORDS.has(tokens[indices[k]!]!.lower)
  ) {
    keywords.push(indices[k]!);
    k++;
  }
  if (keywords.length === 0 || k >= indices.length || tokens[keywords[0]!]!.lower === "redim") {
    return null;
  }
  const items: number[][] = [[]];
  let depth = 0;
  for (let idx = k; idx < indices.length; idx++) {
    const j = indices[idx]!;
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.PUNCTUATION) {
      if (tok.text === "(") depth++;
      else if (tok.text === ")") depth--;
      else if (tok.text === "," && depth === 0) {
        items.push([]);
        continue;
      }
    }
    items[items.length - 1]!.push(j);
  }
  if (depth !== 0 || items.some((item) => item.length === 0)) {
    return null;
  }
  return [keywords, items];
}

export function bisectRight(arr: readonly number[], value: number): number {
  let lo = 0;
  let hi = arr.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (arr[mid]! <= value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export class Document {
  readonly tokens: Token[];
  readonly lines: LogicalLine[] = [];
  readonly physicalStarts: number[] = [0];

  constructor(readonly text: string) {
    this.tokens = tokenize(text);
    for (const tok of this.tokens) {
      if (tok.kind === TokenKind.NEWLINE || tok.kind === TokenKind.CONTINUATION) {
        this.physicalStarts.push(tok.end);
      } else if (
        tok.kind === TokenKind.COMMENT &&
        (tok.text.includes("\n") || tok.text.includes("\r"))
      ) {
        this.physicalStarts.push(...breaksIn(tok));
      }
    }
    if (
      this.physicalStarts.length > 1 &&
      text.length > 0 &&
      this.physicalStarts[this.physicalStarts.length - 1] === text.length
    ) {
      this.physicalStarts.pop();
    }
    this.buildLines();
  }

  prevCode(j: number): number | null {
    for (let k = j - 1; k >= 0; k--) {
      const kind = this.tokens[k]!.kind;
      if (kind === TokenKind.NEWLINE) return null;
      if (kind !== TokenKind.WHITESPACE && kind !== TokenKind.CONTINUATION) return k;
    }
    return null;
  }

  nextCode(j: number): number | null {
    for (let k = j + 1; k < this.tokens.length; k++) {
      const kind = this.tokens[k]!.kind;
      if (kind === TokenKind.NEWLINE) return null;
      if (kind !== TokenKind.WHITESPACE && kind !== TokenKind.CONTINUATION) return k;
    }
    return null;
  }

  isMemberName(j: number): boolean {
    const k = this.prevCode(j);
    if (k === null) return false;
    const prev = this.tokens[k]!;
    return (
      (prev.kind === TokenKind.PUNCTUATION && prev.text === ".") ||
      (prev.kind === TokenKind.OPERATOR && prev.text === "!")
    );
  }

  lineText(line: LogicalLine): string {
    return this.text.slice(line.start, line.end);
  }

  physicalLineOf(offset: number): number {
    return Math.max(0, bisectRight(this.physicalStarts, offset) - 1);
  }

  significant(line: LogicalLine): number[] {
    const out: number[] = [];
    for (let j = line.first; j < line.stop; j++) {
      if (!NON_SIGNIFICANT.has(this.tokens[j]!.kind)) {
        out.push(j);
      }
    }
    return out;
  }

  indentOf(line: LogicalLine): string {
    const first = line.first < this.tokens.length ? this.tokens[line.first] : undefined;
    return first && first.kind === TokenKind.WHITESPACE ? first.text : "";
  }

  private buildLines(): void {
    const tokens = this.tokens;
    const count = tokens.length;
    let i = 0;
    while (i < count || this.lines.length === 0) {
      const first = i;
      while (i < count && tokens[i]!.kind !== TokenKind.NEWLINE) {
        i++;
      }
      const stop = i < count ? i + 1 : i;
      const start = first < count ? tokens[first]!.start : this.text.length;
      const end = stop > first ? tokens[stop - 1]!.end : start;
      const firstPhysical = first < count ? tokens[first]!.line : this.physicalStarts.length - 1;
      let lastPhysical = firstPhysical;
      for (let j = first; j < stop; j++) {
        const tok = tokens[j]!;
        lastPhysical = Math.max(lastPhysical, tok.line + breakCount(tok));
      }
      if (stop > first && tokens[stop - 1]!.kind === TokenKind.NEWLINE) {
        lastPhysical = tokens[stop - 1]!.line;
      }
      const line: LogicalLine = {
        index: this.lines.length,
        first,
        stop,
        start,
        end,
        firstPhysical,
        lastPhysical,
        kind: LineKind.BLANK,
        statements: [],
        label: null,
        labelColon: null,
        comment: null,
        head: null,
      };
      this.analyzeLine(line);
      this.lines.push(line);
      i = stop;
      if (i >= count) break;
    }
  }

  private analyzeLine(line: LogicalLine): void {
    const tokens = this.tokens;
    const significant: number[] = [];
    for (let j = line.first; j < line.stop; j++) {
      if (!NON_SIGNIFICANT.has(tokens[j]!.kind)) {
        significant.push(j);
      }
    }
    if (significant.length === 0) {
      line.kind = LineKind.BLANK;
      return;
    }
    line.head = significant[0]!;
    if (tokens[significant[significant.length - 1]!]!.kind === TokenKind.COMMENT) {
      line.comment = significant.pop()!;
    }
    if (significant.length === 0) {
      line.kind = LineKind.COMMENT;
      return;
    }
    const head = tokens[significant[0]!]!;
    if (head.kind === TokenKind.DIRECTIVE) {
      line.kind = LineKind.DIRECTIVE;
      const statement = makeStatement(significant, false, classifyDirective(tokens, significant));
      line.statements = [statement];
      return;
    }
    if (
      (head.kind === TokenKind.IDENTIFIER || head.kind === TokenKind.KEYWORD) &&
      head.lower === "attribute"
    ) {
      line.kind = LineKind.ATTRIBUTE;
      line.statements = [makeStatement(significant, false, StatementKind.ATTRIBUTE)];
      return;
    }
    line.kind = LineKind.CODE;
    let rest = significant;
    if (
      head.kind === TokenKind.INTEGER &&
      /^[0-9]+$/.test(head.text) &&
      significant[0] === line.first + leadingWsOffset(tokens, line)
    ) {
      line.label = significant[0]!;
      rest = significant.slice(1);
      if (rest.length > 0 && tokens[rest[0]!]!.kind === TokenKind.COLON) {
        line.labelColon = rest[0]!;
        rest = rest.slice(1);
      }
    } else if (
      head.kind === TokenKind.IDENTIFIER &&
      significant.length > 1 &&
      tokens[significant[1]!]!.kind === TokenKind.COLON
    ) {
      line.label = significant[0]!;
      line.labelColon = significant[1]!;
      rest = significant.slice(2);
    }
    line.statements = splitStatements(tokens, rest);
    for (const statement of line.statements) {
      classifyStatement(tokens, statement);
    }
  }
}
