/*
 * Wrap long lines with VBA line continuations (` _`).
 */

import { stripTrailingWsc } from "../chars.js";
import { Document, LineKind, StatementKind, type LogicalLine } from "../document.js";
import { TokenKind, type Token } from "../lexer.js";
import {
  displayWidth,
  FormatContext,
  Rule,
  type Finding,
  type OptionValue,
  type RuleDescriptor,
} from "./base.js";

const OPERATORS = new Set(["&", "+", "-", "*", "/"]);
const OPERATOR_WORDS = new Set(["and", "or", "xor"]);

interface Piece {
  readonly text: string;
  readonly space: boolean;
  readonly breakable: boolean;
  readonly comment: boolean;
}

function tooLong(doc: Document, line: LogicalLine, limit: number, tab: number): boolean {
  const starts = doc.physicalStarts;
  const text = doc.text;
  const last = Math.min(line.lastPhysical, starts.length - 1);
  for (let physical = line.firstPhysical; physical <= last; physical++) {
    const start = starts[physical]!;
    const end = physical + 1 < starts.length ? starts[physical + 1]! : text.length;
    const content = text.slice(start, end).replace(/[\r\n]+$/, "");
    if (displayWidth(content, 0, tab) > limit) return true;
  }
  return false;
}

function thenOfSingleIf(doc: Document, line: LogicalLine): number | null {
  const statement = line.statements[0]!;
  if (statement.kind !== StatementKind.IF_SINGLE) return null;
  let depth = 0;
  for (const j of statement.tokens) {
    const tok = doc.tokens[j]!;
    if (tok.kind === TokenKind.PUNCTUATION && (tok.text === "(" || tok.text === ")")) {
      depth += tok.text === "(" ? 1 : -1;
    } else if (depth === 0 && tok.kind === TokenKind.KEYWORD && tok.lower === "then") {
      return j;
    }
  }
  return null;
}

function isBreakable(tokens: readonly Token[], j: number, thenAt: number | null): boolean {
  const tok = tokens[j]!;
  if (j === thenAt) return true;
  if (tok.kind === TokenKind.PUNCTUATION && tok.text === ",") return true;
  const spaced =
    j > 0 &&
    j + 1 < tokens.length &&
    tokens[j - 1]!.kind === TokenKind.WHITESPACE &&
    tokens[j + 1]!.kind === TokenKind.WHITESPACE;
  if (tok.kind === TokenKind.OPERATOR && OPERATORS.has(tok.text)) return spaced;
  return tok.kind === TokenKind.KEYWORD && OPERATOR_WORDS.has(tok.lower);
}

function collectPieces(doc: Document, line: LogicalLine): Piece[] {
  const tokens = doc.tokens;
  const thenAt = thenOfSingleIf(doc, line);
  const pieces: Piece[] = [];
  let k = line.first;
  if (k < line.stop && tokens[k]!.kind === TokenKind.WHITESPACE) k++;
  let pendingSpace = false;
  for (let j = k; j < line.stop; j++) {
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.NEWLINE) break;
    if (tok.kind === TokenKind.WHITESPACE) {
      if (pendingSpace) continue;
      pieces.push({ text: tok.text, space: true, breakable: false, comment: false });
      continue;
    }
    if (tok.kind === TokenKind.CONTINUATION) {
      if (pieces.length > 0 && pieces[pieces.length - 1]!.space) {
        pieces[pieces.length - 1] = { text: " ", space: true, breakable: false, comment: false };
      } else if (pieces.length > 0) {
        pieces.push({ text: " ", space: true, breakable: false, comment: false });
      }
      pendingSpace = true;
      continue;
    }
    pendingSpace = false;
    pieces.push({
      text: tok.text,
      space: false,
      breakable: isBreakable(tokens, j, thenAt),
      comment: tok.kind === TokenKind.COMMENT,
    });
  }
  while (pieces.length > 0 && pieces[pieces.length - 1]!.space) {
    pieces.pop();
  }
  return pieces;
}

function lastBreak(
  taken: readonly Piece[],
  colAfter: readonly number[],
  limit: number,
): number | null {
  let seenNonCommentAfter = false;
  for (let index = taken.length - 1; index >= 0; index--) {
    const piece = taken[index]!;
    if (piece.breakable && seenNonCommentAfter) {
      // colAfter[index] is the visual column right after taken[index] (before trailing spaces).
      // Since breakable pieces are never spaces, colAfter[index] + 2 (" _") is exact!
      if (colAfter[index]! + 2 <= limit) {
        return index;
      }
    }
    if (!piece.space && !piece.comment) {
      seenNonCommentAfter = true;
    }
  }
  return null;
}

function layOut(
  pieces: readonly Piece[],
  indent: string,
  continuation: string,
  limit: number,
  tab: number,
): string[] | null {
  const lines: string[] = [];
  let prefix = indent;
  let restStart = 0;
  let broke = false;

  while (restStart < pieces.length) {
    const taken: Piece[] = [];
    const colAfter: number[] = [];
    let col = displayWidth(prefix, 0, tab);
    let splitAt: number | null = null;
    let exceeded = false;
    for (let idx = restStart; idx < pieces.length; idx++) {
      const piece = pieces[idx]!;
      taken.push(piece);
      col += displayWidth(piece.text, col, tab);
      colAfter.push(col);
      if (col <= limit) continue;
      exceeded = true;
      splitAt = lastBreak(taken, colAfter, limit);
      if (splitAt === null) break;
      let head = prefix;
      for (let k = 0; k <= splitAt; k++) head += taken[k]!.text;
      lines.push(stripTrailingWsc(head) + " _");
      restStart += splitAt + 1;
      while (restStart < pieces.length && pieces[restStart]!.space) {
        restStart++;
      }
      prefix = continuation;
      broke = true;
      break;
    }
    if (!exceeded) {
      let tail = prefix;
      for (let k = 0; k < taken.length; k++) tail += taken[k]!.text;
      lines.push(tail);
      restStart = pieces.length;
    } else if (splitAt === null && restStart < pieces.length) {
      let tail = prefix;
      for (let k = restStart; k < pieces.length; k++) tail += pieces[k]!.text;
      lines.push(tail);
      restStart = pieces.length;
    }
  }

  return broke ? lines : null;
}

class WrapLinesRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const limit = Number(this.settings["max"]);
    const tab = this.context.tabWidth;
    for (const line of doc.lines) {
      if (line.kind !== LineKind.CODE || line.label !== null || line.statements.length === 0) {
        continue;
      }
      if (!tooLong(doc, line, limit, tab)) continue;
      const lineTokens = doc.tokens.slice(line.first, line.stop);
      if (
        lineTokens.some((t) => t.kind === TokenKind.UNKNOWN) ||
        lineTokens.some(
          (t) => t.kind === TokenKind.COMMENT && (t.text.includes("\n") || t.text.includes("\r")),
        ) ||
        lineTokens.some(
          (t) => t.kind === TokenKind.STRING && (t.text.length < 2 || !t.text.endsWith('"')),
        ) ||
        lineTokens.some(
          (t) => t.kind === TokenKind.DATE && (t.text.length < 2 || !t.text.endsWith("#")),
        )
      ) {
        continue;
      }
      const indent =
        lineTokens.length > 0 && lineTokens[0]!.kind === TokenKind.WHITESPACE
          ? lineTokens[0]!.text
          : "";
      const pieces = collectPieces(doc, line);
      if (pieces.length === 0) continue;
      const lastTok = lineTokens[lineTokens.length - 1];
      const newline =
        lastTok && lastTok.kind === TokenKind.NEWLINE ? lastTok.text : this.context.newline;
      const continuation = this.context.indentText(
        displayWidth(indent, 0, tab) + this.context.indentWidth,
      );
      const laidOut = layOut(pieces, indent, continuation, limit, tab);
      if (laidOut === null) continue;
      const text = laidOut.join(newline);
      const end =
        lastTok && lastTok.kind === TokenKind.NEWLINE ? line.end - newline.length : line.end;
      if (text !== doc.text.slice(line.start, end)) {
        yield {
          start: line.start,
          end,
          replacement: text,
          message: `Wrap the line within ${limit} columns.`,
        };
      }
    }
  }
}

export const WRAP_LINES_RULE: RuleDescriptor = {
  code: "wrap-lines",
  summary: "Wrap lines longer than a limit.",
  category: "layout",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [
    {
      name: "max",
      kind: "number",
      default: 120,
      minimum: 20,
      maximum: 400,
      doc: "The longest a line may be, in columns.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new WrapLinesRuleImpl(this, settings, context);
  },
};
