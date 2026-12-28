/*
 * Spacing inside a line: VBE-canonical token spacing with optional insert-only mode.
 * Ported from pyPrettyVBA (src/pyprettyvba/rules/spacing.py).
 */

import { bisectRight, Document, LineKind, StatementKind, type LogicalLine, type Statement } from "../document.js";
import {
  BINARY_OPERATOR_WORDS,
  FUNCTION_WORDS,
  OPERAND_WORDS,
  RESERVED_TYPE_IDENTIFIERS,
  UNARY_OPERATOR_WORDS,
} from "../keywords.js";
import { TokenKind, type Token } from "../lexer.js";
import {
  displayWidth,
  FormatContext,
  Rule,
  type Finding,
  type OptionValue,
  type RuleDescriptor,
} from "./base.js";

const NONE = "none";
const ONE = "one";
const KEEP = "keep";
const KEEP_COLUMN = "keep-column";
type GapPolicy = typeof NONE | typeof ONE | typeof KEEP | typeof KEEP_COLUMN;

const OPERATOR_SPELLING: Readonly<Record<string, string>> = {
  "=>": ">=",
  "=<": "<=",
  "><": "<>",
};

const SUFFIX_LIKE = new Set(["&", "!", "#", "^"]);
const TYPE_WORDS = new Set([
  ...RESERVED_TYPE_IDENTIFIERS.map((w) => w.toLowerCase()),
  "any",
]);

export function isNameLike(tok: Token): boolean {
  if (
    tok.kind === TokenKind.IDENTIFIER ||
    tok.kind === TokenKind.BRACKETED ||
    tok.kind === TokenKind.TYPE_SUFFIX
  ) {
    return true;
  }
  return tok.kind === TokenKind.KEYWORD && OPERAND_WORDS.has(tok.lower);
}

function takesTypeCharacter(tok: Token): boolean {
  return tok.kind !== TokenKind.TYPE_SUFFIX && isNameLike(tok);
}

function isTok(tok: Token, kind: TokenKind, text: string): boolean {
  return tok.kind === kind && tok.text === text;
}

function isMemberJoint(tok: Token): boolean {
  return isTok(tok, TokenKind.PUNCTUATION, ".") || isTok(tok, TokenKind.OPERATOR, "!");
}

function matchingParen(tokens: readonly Token[], indices: readonly number[], k: number): number | null {
  let depth = 0;
  for (let m = k; m < indices.length; m++) {
    const tok = tokens[indices[m]!]!;
    if (tok.kind === TokenKind.PUNCTUATION) {
      if (tok.text === "(") depth++;
      else if (tok.text === ")") {
        depth--;
        if (depth === 0) return m;
      }
    }
  }
  return null;
}

function singleIfSegments(tokens: readonly Token[], indices: readonly number[]): number[][] {
  const segments: number[][] = [];
  let current: number[] = [];
  let depth = 0;
  let started = false;
  for (const j of indices) {
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.PUNCTUATION && (tok.text === "(" || tok.text === ")")) {
      depth += tok.text === "(" ? 1 : -1;
    }
    if (depth === 0 && tok.kind === TokenKind.KEYWORD && tok.lower === "then" && !started) {
      started = true;
      continue;
    }
    if (!started) continue;
    if (
      depth === 0 &&
      (tok.kind === TokenKind.COLON || (tok.kind === TokenKind.KEYWORD && tok.lower === "else"))
    ) {
      if (current.length > 0) segments.push(current);
      current = [];
      continue;
    }
    current.push(j);
  }
  if (current.length > 0) segments.push(current);
  return segments;
}

export class LineAnalysis {
  readonly memberLine: boolean;
  readonly statementOf = new Map<number, Statement>();
  readonly order: number[];
  readonly memberKeywords = new Set<number>();
  readonly unary = new Set<number>();
  readonly callParen = new Set<number>();
  readonly callComma = new Set<number>();
  readonly suffixOps = new Set<number>();
  readonly keepColumn = new Set<number>();

  constructor(
    readonly doc: Document,
    line: LogicalLine,
    opts: { typeMember?: boolean; enumMember?: boolean } = {},
  ) {
    const typeMember = opts.typeMember === true;
    const enumMember = opts.enumMember === true;
    this.memberLine = typeMember || enumMember;
    const tokens = doc.tokens;
    const members: number[] = [];

    for (const statement of line.statements) {
      for (const j of statement.tokens) {
        members.push(j);
        this.statementOf.set(j, statement);
      }
    }
    for (let j = line.first; j < line.stop; j++) {
      if (
        tokens[j]!.kind === TokenKind.COLON &&
        j !== line.labelColon &&
        !this.statementOf.has(j)
      ) {
        members.push(j);
      }
    }
    members.sort((a, b) => a - b);
    this.order = members;

    for (const j of this.order) {
      if (tokens[j]!.kind === TokenKind.KEYWORD && doc.isMemberName(j)) {
        this.memberKeywords.add(j);
      }
    }

    for (let k = 1; k < this.order.length; k++) {
      const j = this.order[k]!;
      const tok = tokens[j]!;
      if (tok.kind === TokenKind.OPERATOR && SUFFIX_LIKE.has(tok.text)) {
        const prevIndex = this.order[k - 1]!;
        if (prevIndex === j - 1 && takesTypeCharacter(tokens[prevIndex]!)) {
          this.suffixOps.add(j);
        }
      }
    }

    for (const statement of line.statements) {
      this.analyzeStatement(statement);
    }
    if (typeMember && line.statements.length > 0) {
      this.markAsColumns(line.statements[0]!.tokens);
    }
  }

  private analyzeStatement(statement: Statement): void {
    const tokens = this.doc.tokens;
    const indices = statement.tokens;
    if (statement.kind === StatementKind.OTHER && !this.memberLine) {
      this.callStatement(indices);
    } else if (statement.kind === StatementKind.IF_SINGLE) {
      for (const segment of singleIfSegments(tokens, indices)) {
        this.callStatement(segment);
      }
    }
    for (let k = 0; k < indices.length; k++) {
      const j = indices[k]!;
      const tok = tokens[j]!;
      if (
        tok.kind === TokenKind.OPERATOR &&
        (tok.text === "-" || tok.text === "+") &&
        !this.unary.has(j)
      ) {
        if (k === 0 || this.startsOperand(indices[k - 1]!)) {
          this.unary.add(j);
        } else if (statement.kind === StatementKind.FOR && tokens[indices[k - 1]!]!.lower === "step") {
          this.unary.add(j);
        }
      }
    }
    if (
      statement.kind === StatementKind.VARIABLES &&
      indices.length > 0 &&
      tokens[indices[0]!]!.lower !== "redim"
    ) {
      this.markAsColumns(indices);
    }
  }

  private callStatement(indices: readonly number[]): void {
    const tokens = this.doc.tokens;
    const headEnd = this.callHeadEnd(indices);
    if (headEnd === null || headEnd + 1 >= indices.length) return;
    const nxt = indices[headEnd + 1]!;
    const ntok = tokens[nxt]!;
    if (ntok.kind === TokenKind.OPERATOR && (ntok.text === "-" || ntok.text === "+")) {
      this.unary.add(nxt);
    } else if (isTok(ntok, TokenKind.PUNCTUATION, ",")) {
      this.callComma.add(nxt);
    } else if (isTok(ntok, TokenKind.PUNCTUATION, "(")) {
      const close = matchingParen(tokens, indices, headEnd + 1);
      const after = close !== null && close + 1 < indices.length ? tokens[indices[close + 1]!]! : null;
      const continues =
        after !== null &&
        ((after.kind === TokenKind.OPERATOR && (after.text === "=" || after.text === "!")) ||
          (after.kind === TokenKind.PUNCTUATION && (after.text === "." || after.text === "(")));
      if (close !== null && !continues) {
        this.callParen.add(nxt);
      }
    }
  }

  private markAsColumns(indices: readonly number[]): void {
    const tokens = this.doc.tokens;
    let depth = 0;
    for (const j of indices) {
      const tok = tokens[j]!;
      if (tok.kind === TokenKind.PUNCTUATION && tok.text === "(") depth++;
      else if (tok.kind === TokenKind.PUNCTUATION && tok.text === ")") depth--;
      else if (depth === 0 && tok.kind === TokenKind.KEYWORD && tok.lower === "as") {
        this.keepColumn.add(j);
      }
    }
  }

  private startsOperand(prevIndex: number): boolean {
    const prev = this.doc.tokens[prevIndex]!;
    if (prev.kind === TokenKind.OPERATOR) return !this.suffixOps.has(prevIndex);
    if (prev.kind === TokenKind.PUNCTUATION) {
      return prev.text === "(" || prev.text === "," || prev.text === ";";
    }
    if (prev.kind === TokenKind.COLON || prev.kind === TokenKind.DIRECTIVE) return true;
    if (prev.kind === TokenKind.KEYWORD) return !OPERAND_WORDS.has(prev.lower);
    return false;
  }

  private callHeadEnd(indices: readonly number[]): number | null {
    const tokens = this.doc.tokens;
    const n = indices.length;
    if (n === 0) return null;
    let k = 0;
    if (isTok(tokens[indices[0]!]!, TokenKind.PUNCTUATION, ".")) {
      k = 1;
    } else if (!isNameLike(tokens[indices[0]!]!)) {
      return null;
    }
    let end: number | null = null;
    while (k < n) {
      const tok = tokens[indices[k]!]!;
      const member =
        k > 0 && indices[k]! === indices[k - 1]! + 1 && isMemberJoint(tokens[indices[k - 1]!]!);
      if (!(isNameLike(tok) || (member && tok.kind === TokenKind.KEYWORD))) break;
      end = k;
      k++;
      if (k < n && tokens[indices[k]!]!.kind === TokenKind.TYPE_SUFFIX) {
        end = k;
        k++;
      }
      if (k < n && indices[k]! === indices[k - 1]! + 1 && isMemberJoint(tokens[indices[k]!]!)) {
        k++;
        continue;
      }
      break;
    }
    return end;
  }
}

function beforeParen(ana: LineAnalysis, a: Token, aIndex: number, bIndex: number): GapPolicy {
  if (ana.callParen.has(bIndex)) return ONE;
  if (
    a.kind === TokenKind.IDENTIFIER ||
    a.kind === TokenKind.BRACKETED ||
    a.kind === TokenKind.TYPE_SUFFIX ||
    ana.memberKeywords.has(aIndex)
  ) {
    return NONE;
  }
  if (isTok(a, TokenKind.PUNCTUATION, ")")) return NONE;
  if (a.kind === TokenKind.KEYWORD) {
    if (FUNCTION_WORDS.has(a.lower) || TYPE_WORDS.has(a.lower) || a.lower === "me") {
      return NONE;
    }
    if (UNARY_OPERATOR_WORDS.has(a.lower) || BINARY_OPERATOR_WORDS.has(a.lower)) {
      return ONE;
    }
    return ONE;
  }
  if (
    a.kind === TokenKind.OPERATOR &&
    (a.text === "-" || a.text === "+") &&
    ana.unary.has(aIndex)
  ) {
    return NONE;
  }
  if (ana.suffixOps.has(aIndex)) return NONE;
  return ONE;
}

export function gapPolicy(ana: LineAnalysis, aIndex: number, bIndex: number): GapPolicy {
  const tokens = ana.doc.tokens;
  const a = tokens[aIndex]!;
  const b = tokens[bIndex]!;
  const glued = bIndex === aIndex + 1;

  if (a.kind === TokenKind.UNKNOWN || b.kind === TokenKind.UNKNOWN) return KEEP;
  if (b.kind === TokenKind.TYPE_SUFFIX || ana.suffixOps.has(bIndex)) return KEEP;
  if (
    ana.suffixOps.has(aIndex) &&
    !(
      b.kind === TokenKind.OPERATOR ||
      b.kind === TokenKind.COLON ||
      (b.kind === TokenKind.PUNCTUATION && (b.text === "," || b.text === ";" || b.text === ")"))
    )
  ) {
    return KEEP;
  }
  if (isTok(a, TokenKind.OPERATOR, "!") && !ana.suffixOps.has(aIndex)) return KEEP;
  if (isTok(b, TokenKind.OPERATOR, "!")) return KEEP;
  if (isTok(a, TokenKind.PUNCTUATION, ".")) return KEEP;
  if (
    isTok(b, TokenKind.PUNCTUATION, ".") &&
    (isNameLike(a) || ana.memberKeywords.has(aIndex) || isTok(a, TokenKind.PUNCTUATION, ")"))
  ) {
    return glued ? NONE : ONE;
  }
  if (a.kind === TokenKind.DIRECTIVE) return glued ? NONE : KEEP;
  if (isTok(a, TokenKind.OPERATOR, "#") && !ana.suffixOps.has(aIndex)) return KEEP;

  if (a.kind === TokenKind.COLON) return KEEP_COLUMN;
  if (b.kind === TokenKind.COLON) return NONE;
  if (ana.callComma.has(bIndex)) return ONE;
  if (a.kind === TokenKind.PUNCTUATION && (a.text === "," || a.text === ";")) {
    return isTok(b, TokenKind.PUNCTUATION, ")") ? NONE : ONE;
  }
  if (
    b.kind === TokenKind.PUNCTUATION &&
    (b.text === "," || b.text === ";" || b.text === ")")
  ) {
    return NONE;
  }
  if (isTok(a, TokenKind.PUNCTUATION, "(")) return NONE;
  if (isTok(a, TokenKind.OPERATOR, ":=") || isTok(b, TokenKind.OPERATOR, ":=")) return NONE;

  const statement = ana.statementOf.get(bIndex) ?? ana.statementOf.get(aIndex);
  if (
    statement !== undefined &&
    statement.kind === StatementKind.DEFTYPE &&
    (a.text === "-" || b.text === "-")
  ) {
    return NONE;
  }

  if (ana.keepColumn.has(bIndex)) return KEEP_COLUMN;
  if (isTok(b, TokenKind.PUNCTUATION, "(")) return beforeParen(ana, a, aIndex, bIndex);
  if (isTok(b, TokenKind.PUNCTUATION, ".")) {
    return a.kind !== TokenKind.PUNCTUATION ? ONE : NONE;
  }
  if (isTok(a, TokenKind.OPERATOR, "-") || isTok(a, TokenKind.OPERATOR, "+")) {
    return ana.unary.has(aIndex) ? NONE : ONE;
  }
  return ONE;
}

function spacingMessage(a: Token, b: Token, wanted: string): string {
  if (wanted === "") return `Remove the space between '${a.text}' and '${b.text}'.`;
  if (wanted === " ") return `Use one space between '${a.text}' and '${b.text}'.`;
  return `Keep '${b.text}' in its column.`;
}

class SpacingRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const collapse = Boolean(this.settings["collapse"]);
    let block: StatementKind | null = null;
    for (const line of doc.lines) {
      if (line.kind === LineKind.CODE && line.statements.length > 0) {
        const first = line.statements[0]!.kind;
        if (first === StatementKind.TYPE_START || first === StatementKind.ENUM_START) {
          block = first;
        } else if (first === StatementKind.TYPE_END || first === StatementKind.ENUM_END) {
          block = null;
        }
      }
      if (line.kind !== LineKind.CODE && line.kind !== LineKind.DIRECTIVE) continue;
      const member =
        block !== null &&
        line.kind === LineKind.CODE &&
        line.statements.length > 0 &&
        line.statements[0]!.kind === StatementKind.OTHER;
      const ana = new LineAnalysis(doc, line, {
        typeMember: member && block === StatementKind.TYPE_START,
        enumMember: member && block === StatementKind.ENUM_START,
      });
      yield* this.checkLine(doc, ana, collapse);
      if (collapse) {
        for (const j of ana.order) {
          const tok = doc.tokens[j]!;
          if (tok.kind === TokenKind.OPERATOR && OPERATOR_SPELLING[tok.text] !== undefined) {
            const wanted = OPERATOR_SPELLING[tok.text]!;
            yield {
              start: tok.start,
              end: tok.end,
              replacement: wanted,
              message: `The VBE writes ${tok.text} as ${wanted}.`,
            };
          }
        }
      }
    }
  }

  private *checkLine(doc: Document, ana: LineAnalysis, collapse: boolean): Iterable<Finding> {
    const tokens = doc.tokens;
    const order = ana.order;
    if (order.length < 2) return;
    const tab = this.context.tabWidth;
    const first = tokens[order[0]!]!;
    const lineStart = doc.physicalStarts[bisectRight(doc.physicalStarts, first.start) - 1]!;
    const oldCol = displayWidth(doc.text.slice(lineStart, first.start), 0, tab);
    const newCol = oldCol;
    let oldAfter = oldCol + displayWidth(first.text, oldCol, tab);
    let newAfter = newCol + displayWidth(first.text, newCol, tab);

    for (let k = 1; k < order.length; k++) {
      const aIndex = order[k - 1]!;
      const bIndex = order[k]!;
      const b = tokens[bIndex]!;
      let continuation: Token | null = null;
      for (let t = aIndex + 1; t < bIndex; t++) {
        if (tokens[t]!.kind === TokenKind.CONTINUATION) {
          continuation = tokens[t]!;
          break;
        }
      }
      if (continuation !== null) {
        const beforeTok =
          aIndex + 1 < bIndex && tokens[aIndex + 1]!.kind === TokenKind.WHITESPACE
            ? tokens[aIndex + 1]!
            : null;
        if (collapse && beforeTok !== null && beforeTok.text !== " ") {
          yield {
            start: beforeTok.start,
            end: beforeTok.end,
            replacement: " ",
            message: "Use one space before a line continuation.",
          };
        }
        const col = displayWidth(doc.text.slice(continuation.end, b.start), 0, tab);
        oldAfter = col + displayWidth(b.text, col, tab);
        newAfter = oldAfter;
        continue;
      }

      const start = tokens[aIndex]!.end;
      const end = b.start;
      const current = doc.text.slice(start, end);
      const oldB = oldAfter + displayWidth(current, oldAfter, tab);
      const policy = gapPolicy(ana, aIndex, bIndex);
      const width = oldB - oldAfter;
      let wanted: string;
      if (!collapse) {
        wanted = (policy === ONE || policy === KEEP_COLUMN) && current === "" ? " " : current;
      } else if (policy === KEEP) {
        wanted = current;
      } else if (policy === NONE) {
        wanted = "";
      } else if (policy === ONE || width <= 1) {
        wanted = " ";
      } else {
        wanted = " ".repeat(Math.max(1, oldB - newAfter));
      }
      if (wanted !== current) {
        yield {
          start,
          end,
          replacement: wanted,
          message: spacingMessage(tokens[aIndex]!, b, wanted),
        };
      }
      const newB = newAfter + displayWidth(wanted, newAfter, tab);
      oldAfter = oldB + displayWidth(b.text, oldB, tab);
      newAfter = newB + displayWidth(b.text, newB, tab);
    }
  }
}

export const SPACING_RULE: RuleDescriptor = {
  code: "spacing",
  summary: "Space tokens the way the VBE writes them.",
  category: "spacing",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [
    {
      name: "collapse",
      kind: "boolean",
      default: true,
      doc: "Collapse runs of spaces the way the VBE does. When false, only insert missing spaces and never remove one.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new SpacingRuleImpl(this, settings, context);
  },
};
