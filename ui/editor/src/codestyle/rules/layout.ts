/*
 * Layout rules: indent, continuation-indent, blank-lines, trailing-whitespace,
 * end-of-file, and line-endings.
 */

import { stripTrailingWsc } from "../chars.js";
import { Document, LineKind, StatementKind, type LogicalLine } from "../document.js";
import { tokenize, TokenKind, type Token } from "../lexer.js";
import { analyzeStructure } from "../structure.js";
import {
  displayWidth,
  FormatContext,
  Rule,
  type Finding,
  type OptionValue,
  type RuleDescriptor,
} from "./base.js";

function leadingWs(doc: Document, line: LogicalLine): [number, number, string] {
  const tokens = doc.tokens;
  if (line.first < line.stop && tokens[line.first]!.kind === TokenKind.WHITESPACE) {
    const tok = tokens[line.first]!;
    return [tok.start, tok.end, tok.text];
  }
  return [line.start, line.start, ""];
}

function opensWithContinuation(doc: Document, line: LogicalLine): boolean {
  const tokens = doc.tokens;
  let k = line.first;
  if (k < line.stop && tokens[k]!.kind === TokenKind.WHITESPACE) k++;
  return k < line.stop && tokens[k]!.kind === TokenKind.CONTINUATION;
}

function statementHead(doc: Document, line: LogicalLine): Token | null {
  if (line.statements.length > 0) {
    return doc.tokens[line.statements[0]!.tokens[0]!]!;
  }
  const after = line.labelColon !== null ? line.labelColon : line.label;
  if (after !== null) {
    let k = doc.nextCode(after);
    while (k !== null && doc.tokens[k]!.kind === TokenKind.COLON) {
      k = doc.nextCode(k);
    }
    return k !== null ? doc.tokens[k]! : null;
  }
  return null;
}

function* continuationGaps(
  doc: Document,
  line: LogicalLine,
): Iterable<[number, number, string, Token | null]> {
  const tokens = doc.tokens;
  for (let j = line.first; j < line.stop; j++) {
    if (tokens[j]!.kind !== TokenKind.CONTINUATION) continue;
    const k = j + 1;
    if (k < line.stop && tokens[k]!.kind === TokenKind.WHITESPACE) {
      const ws = tokens[k]!;
      const nxt = k + 1 < line.stop ? tokens[k + 1]! : null;
      if (nxt !== null && (nxt.kind === TokenKind.CONTINUATION || nxt.kind === TokenKind.UNKNOWN)) {
        continue;
      }
      yield [ws.start, ws.end, ws.text, nxt];
    } else {
      const nxt = k < line.stop ? tokens[k]! : null;
      if (nxt !== null && nxt.kind === TokenKind.UNKNOWN) continue;
      yield [tokens[j]!.end, tokens[j]!.end, "", nxt];
    }
  }
}

function indentMessage(columns: number, old: number): string {
  return `Indent to column ${columns + 1} (found column ${old + 1}).`;
}

function assignsStatement(tokens: readonly Token[], indices: readonly number[]): boolean {
  let depth = 0;
  for (let i = 1; i < indices.length; i++) {
    const tok = tokens[indices[i]!]!;
    if (tok.kind === TokenKind.PUNCTUATION && (tok.text === "(" || tok.text === ")")) {
      depth += tok.text === "(" ? 1 : -1;
    } else if (depth === 0 && tok.kind === TokenKind.OPERATOR) {
      if (tok.text === "=") return true;
      if (tok.text === ":=") return false;
    }
  }
  return false;
}

function frameKind(doc: Document, line: LogicalLine): string | null {
  if (line.label !== null || line.statements.length === 0) return null;
  const tokens = doc.tokens;
  const indices = line.statements[0]!.tokens;
  const words = indices.slice(0, 4).map((j) => tokens[j]!.lower);
  if (words[0] === "on" && words[1] === "error" && words[2] === "goto" && indices.length >= 4) {
    const target = tokens[indices[3]!]!;
    return target.kind === TokenKind.IDENTIFIER ? "on-error-goto" : null;
  }
  if (words[0] === "application" && words[1] === "." && assignsStatement(tokens, indices)) {
    return "application-assignments";
  }
  return null;
}

function isDebugStatement(doc: Document, line: LogicalLine): boolean {
  if (line.statements.length === 0) return false;
  const indices = line.statements[0]!.tokens;
  if (indices.length < 3) return false;
  const a = doc.tokens[indices[0]!]!;
  const b = doc.tokens[indices[1]!]!;
  const c = doc.tokens[indices[2]!]!;
  return a.lower === "debug" && b.text === "." && (c.lower === "print" || c.lower === "assert");
}

class IndentRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const s = this.settings;
    if (!s["reindent"]) {
      yield* this.runKeep(doc);
      return;
    }
    const structure = analyzeStructure(doc, {
      procedureBody: Boolean(s["procedure-body"]),
      caseArms: Boolean(s["case"]),
      typeMembers: Boolean(s["type-members"]),
      directiveArms: s["directives"] === "indent",
    });
    const width = this.context.indentWidth;
    const levels = structure.levels;
    const nextLevel = [...levels];
    let upcoming: number | null = null;
    for (let index = doc.lines.length - 1; index >= 0; index--) {
      const kind = doc.lines[index]!.kind;
      if (kind === LineKind.CODE || kind === LineKind.DIRECTIVE) {
        upcoming = levels[index]!;
      } else if (kind === LineKind.COMMENT && upcoming !== null) {
        nextLevel[index] = upcoming;
      }
    }

    for (const [lineIndex, message] of structure.problems) {
      const line = doc.lines[lineIndex]!;
      const head = line.head !== null ? line.head : line.first;
      const tok = head < doc.tokens.length ? doc.tokens[head]! : null;
      const start = tok ? tok.start : line.start;
      yield {
        start,
        end: start,
        replacement: null,
        message: `${message} Indentation here is left as written.`,
      };
    }

    const colZeroList = Array.isArray(s["column-zero"])
      ? (s["column-zero"] as readonly string[])
      : [];

    for (const line of doc.lines) {
      if (line.kind === LineKind.BLANK || line.kind === LineKind.ATTRIBUTE || line.head === null) {
        continue;
      }
      if (structure.isBroken(line.index) || opensWithContinuation(doc, line)) continue;
      if (doc.tokens[line.head]!.kind === TokenKind.UNKNOWN) continue;
      const level = levels[line.index]!;
      let columns: number;
      if (line.kind === LineKind.DIRECTIVE) {
        const mode = String(s["directives"]);
        if (mode === "preserve") continue;
        columns = mode === "column-zero" ? 0 : level * width;
      } else if (line.kind === LineKind.COMMENT) {
        const mode = String(s["comments"]);
        if (mode === "preserve") continue;
        columns = (mode === "next" ? nextLevel[line.index]! : level) * width;
      } else {
        columns = level * width;
        if (Boolean(s["debug-column-zero"]) && isDebugStatement(doc, line)) {
          columns = 0;
        } else if (level === 1) {
          const fk = frameKind(doc, line);
          if (fk !== null && colZeroList.includes(fk)) {
            columns = 0;
          }
        }
      }
      yield* this.place(doc, line, columns);
    }
  }

  private *runKeep(doc: Document): Iterable<Finding> {
    const ctx = this.context;
    const tab = ctx.tabWidth;
    for (const line of doc.lines) {
      if (line.kind === LineKind.BLANK || line.kind === LineKind.ATTRIBUTE || line.head === null) {
        continue;
      }
      if (opensWithContinuation(doc, line) || doc.tokens[line.head]!.kind === TokenKind.UNKNOWN) {
        continue;
      }
      const [start, end, text] = leadingWs(doc, line);
      if (line.label === null) {
        const wanted = ctx.indentText(ctx.width(text));
        if (wanted !== text) {
          yield {
            start,
            end,
            replacement: wanted,
            message: "Write the indentation in the configured style.",
          };
        }
        for (const [cStart, cEnd, cText] of continuationGaps(doc, line)) {
          const cWanted = ctx.indentText(ctx.width(cText));
          if (cWanted !== cText) {
            yield {
              start: cStart,
              end: cEnd,
              replacement: cWanted,
              message: "Write the indentation in the configured style.",
            };
          }
        }
        continue;
      }
      if (!text) continue;
      yield {
        start,
        end,
        replacement: "",
        message: "Put the line label in column 1, as the VBE does.",
      };
      const head = statementHead(doc, line);
      if (head === null || head.kind === TokenKind.COMMENT || head.kind === TokenKind.UNKNOWN) {
        continue;
      }
      const labelEnd = line.labelColon !== null ? line.labelColon : line.label;
      const gapStart = doc.tokens[labelEnd]!.end;
      const gap = doc.text.slice(gapStart, head.start);
      if (gap.includes("\n") || gap.includes("\r")) continue;
      const oldHead = displayWidth(doc.text.slice(start, head.start), 0, tab);
      const labelWidth = displayWidth(doc.text.slice(end, gapStart), 0, tab);
      const wanted = " ".repeat(Math.max(1, oldHead - labelWidth));
      if (wanted !== gap) {
        yield {
          start: gapStart,
          end: head.start,
          replacement: wanted,
          message: "Keep the statement after the label in its column.",
        };
      }
    }
  }

  private *place(doc: Document, line: LogicalLine, columns: number): Iterable<Finding> {
    const ctx = this.context;
    const tab = ctx.tabWidth;
    const [start, end, text] = leadingWs(doc, line);
    const oldCol = ctx.width(text);
    let delta: number;
    if (line.label === null) {
      const wanted = ctx.indentText(columns);
      if (wanted !== text) {
        yield { start, end, replacement: wanted, message: indentMessage(columns, oldCol) };
      }
      delta = columns - oldCol;
    } else {
      const label = doc.tokens[line.label]!;
      if (text) {
        yield {
          start,
          end,
          replacement: "",
          message: "Put the line label in column 1, as the VBE does.",
        };
      }
      const labelEnd = line.labelColon !== null ? line.labelColon : line.label;
      const head = statementHead(doc, line);
      if (head === null || head.kind === TokenKind.COMMENT || head.kind === TokenKind.UNKNOWN) {
        return;
      }
      const gapStart = doc.tokens[labelEnd]!.end;
      const gap = doc.text.slice(gapStart, head.start);
      if (gap.includes("\n") || gap.includes("\r")) return;
      const labelWidth = displayWidth(doc.text.slice(label.start, gapStart), 0, tab);
      const oldHead = oldCol + labelWidth + displayWidth(gap, oldCol + labelWidth, tab);
      const target = Math.max(columns, labelWidth + 1);
      const wanted = " ".repeat(target - labelWidth);
      if (wanted !== gap) {
        yield {
          start: gapStart,
          end: head.start,
          replacement: wanted,
          message: indentMessage(target, oldHead),
        };
      }
      delta = target - oldHead;
    }
    if (delta !== 0) {
      for (const [cStart, cEnd, cText] of continuationGaps(doc, line)) {
        const old = ctx.width(cText);
        const next = Math.max(0, old + delta);
        const wanted = ctx.indentText(next);
        if (wanted !== cText) {
          yield {
            start: cStart,
            end: cEnd,
            replacement: wanted,
            message: "Move the continuation line with the line it continues.",
          };
        }
      }
    }
  }
}

export const INDENT_RULE: RuleDescriptor = {
  code: "indent",
  summary: "Indent lines by block structure.",
  category: "layout",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [
    {
      name: "reindent",
      kind: "boolean",
      default: true,
      doc: "Indent by block structure. When false, keeps existing indent levels and moves labels to column 1 like the VBE.",
    },
    {
      name: "procedure-body",
      kind: "boolean",
      default: true,
      doc: "Indent procedure bodies one level.",
    },
    {
      name: "case",
      kind: "boolean",
      default: true,
      doc: "Indent Case arms one level inside Select Case (their statements one more).",
    },
    {
      name: "type-members",
      kind: "boolean",
      default: true,
      doc: "Indent the members of Type and Enum blocks.",
    },
    {
      name: "directives",
      kind: "choice",
      default: "indent",
      choices: ["indent", "flat", "column-zero", "preserve"],
      doc: "How to indent #If / #ElseIf / #Else / #End If preprocessor directives.",
    },
    {
      name: "comments",
      kind: "choice",
      default: "code",
      choices: ["code", "next", "preserve"],
      doc: "Place comment-only lines at surrounding code level, next code line level, or keep as written.",
    },
    {
      name: "debug-column-zero",
      kind: "boolean",
      default: false,
      doc: "Put Debug.Print and Debug.Assert lines at column 1.",
    },
    {
      name: "column-zero",
      kind: "enum-list",
      default: [],
      choices: ["on-error-goto", "application-assignments"],
      doc: "Procedure top-level statements to place at column 1 (on-error-goto, application-assignments).",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new IndentRuleImpl(this, settings, context);
  },
};

class ContinuationIndentRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const style = String(this.settings["style"]);
    const alignClosers = this.settings["closing-paren"] === "align";
    if (style === "preserve") return;
    const ctx = this.context;
    const step = ctx.indentWidth * Number(this.settings["hanging"]);

    for (const line of doc.lines) {
      if ((line.kind !== LineKind.CODE && line.kind !== LineKind.DIRECTIVE) || line.head === null) {
        continue;
      }
      if (opensWithContinuation(doc, line)) continue;
      const gaps = [...continuationGaps(doc, line)];
      if (gaps.length === 0) continue;
      const head = line.label !== null ? statementHead(doc, line) : doc.tokens[line.head]!;
      if (head === null) continue;
      let startsOnCont = false;
      for (let k = line.first; k < line.stop; k++) {
        if (doc.tokens[k]!.kind === TokenKind.CONTINUATION && doc.tokens[k]!.end <= head.start) {
          startsOnCont = true;
          break;
        }
      }
      if (startsOnCont) continue;
      const firstStart = doc.physicalStarts[doc.physicalLineOf(head.start)]!;
      const firstCol = displayWidth(doc.text.slice(firstStart, head.start), 0, ctx.tabWidth);

      if (style === "hanging") {
        for (const [cStart, cEnd, cText, first] of gaps) {
          if (first === null || first.kind === TokenKind.NEWLINE) continue;
          const col = ctx.width(cText);
          const closer = alignClosers && first.kind === TokenKind.PUNCTUATION && first.text === ")";
          if (closer && col === firstCol) continue;
          const target = firstCol + step;
          const wanted = ctx.indentText(target);
          if (wanted !== cText) {
            yield {
              start: cStart,
              end: cEnd,
              replacement: wanted,
              message: `Indent the continuation line to column ${target + 1}.`,
            };
          }
        }
        continue;
      }

      // `relative` mode: fix under-indented continuations, preserve intentional extra alignment
      // (such as paren-aligned arguments or indented SQL strings), and normalize staircased sibling
      // list items separated by `,` within the same parenthesized frame (or top-level comma list)
      // to that frame's first continuation column (#671).
      const tokens = doc.tokens;
      const parenStack: number[] = [];
      const frameAnchor = new Map<number, number>();
      let lastCodeTok: Token | null = null;

      for (let j = line.first; j < line.stop; j++) {
        const tok = tokens[j]!;
        if (tok.kind === TokenKind.CONTINUATION) {
          const k = j + 1;
          let cStart: number;
          let cEnd: number;
          let cText: string;
          let first: Token | null;
          if (k < line.stop && tokens[k]!.kind === TokenKind.WHITESPACE) {
            const ws = tokens[k]!;
            first = k + 1 < line.stop ? tokens[k + 1]! : null;
            if (
              first !== null &&
              (first.kind === TokenKind.CONTINUATION || first.kind === TokenKind.UNKNOWN)
            ) {
              continue;
            }
            cStart = ws.start;
            cEnd = ws.end;
            cText = ws.text;
          } else {
            first = k < line.stop ? tokens[k]! : null;
            if (first !== null && first.kind === TokenKind.UNKNOWN) continue;
            cStart = tok.end;
            cEnd = tok.end;
            cText = "";
          }
          if (first === null || first.kind === TokenKind.NEWLINE) continue;

          const col = ctx.width(cText);
          const isClosingParen = first.kind === TokenKind.PUNCTUATION && first.text === ")";
          if (alignClosers && isClosingParen && col === firstCol) continue;

          const frameId = parenStack.length > 0 ? parenStack[parenStack.length - 1]! : -1;
          const afterComma =
            lastCodeTok !== null &&
            lastCodeTok.kind === TokenKind.PUNCTUATION &&
            lastCodeTok.text === ",";
          const afterOpenParen =
            parenStack.length > 0 &&
            lastCodeTok !== null &&
            lastCodeTok.kind === TokenKind.PUNCTUATION &&
            lastCodeTok.text === "(";
          const isListItem = !isClosingParen && (afterComma || afterOpenParen);

          let target: number;
          if (col <= firstCol) {
            target = firstCol + Math.max(step, ctx.indentWidth);
          } else if (isListItem && frameAnchor.has(frameId)) {
            target = frameAnchor.get(frameId)!;
          } else {
            target = col;
          }

          if (isListItem && !frameAnchor.has(frameId)) {
            frameAnchor.set(frameId, target);
          }

          if (target === col && col > firstCol) continue;
          const wanted = ctx.indentText(target);
          if (wanted !== cText) {
            yield {
              start: cStart,
              end: cEnd,
              replacement: wanted,
              message: `Indent the continuation line to column ${target + 1}.`,
            };
          }
          continue;
        }

        if (tok.kind === TokenKind.WHITESPACE || tok.kind === TokenKind.NEWLINE) continue;
        if (tok.kind === TokenKind.COMMENT) continue;
        if (tok.kind === TokenKind.PUNCTUATION) {
          if (tok.text === "(") {
            parenStack.push(j);
          } else if (tok.text === ")" && parenStack.length > 0) {
            parenStack.pop();
          }
        } else if (tok.kind === TokenKind.COLON && parenStack.length === 0) {
          frameAnchor.delete(-1);
        }
        lastCodeTok = tok;
      }
    }
  }
}

export const CONTINUATION_INDENT_RULE: RuleDescriptor = {
  code: "continuation-indent",
  summary: "Indent continuation lines consistently.",
  category: "layout",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [
    {
      name: "style",
      kind: "choice",
      default: "relative",
      choices: ["relative", "hanging", "preserve"],
      doc: "relative preserves extra alignment and fixes under-indented continuations; hanging indents every continuation by a fixed level count; preserve leaves them untouched.",
    },
    {
      name: "hanging",
      kind: "number",
      default: 1,
      minimum: 0,
      maximum: 8,
      doc: "Levels a hanging continuation line sits in from its first line.",
    },
    {
      name: "closing-paren",
      kind: "choice",
      default: "align",
      choices: ["align", "indent"],
      doc: "align allows a continuation starting with ) to sit at the declaration column; indent treats it like any other continuation.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new ContinuationIndentRuleImpl(this, settings, context);
  },
};

const OPENING_KINDS = new Set<StatementKind>([
  StatementKind.PROC_START,
  StatementKind.TYPE_START,
  StatementKind.ENUM_START,
  StatementKind.IF_BLOCK,
  StatementKind.SELECT,
  StatementKind.FOR,
  StatementKind.DO,
  StatementKind.WHILE,
  StatementKind.WITH,
  StatementKind.CC_IF,
]);

const ARM_KINDS = new Set<StatementKind>([
  StatementKind.ELSEIF,
  StatementKind.ELSE,
  StatementKind.CASE,
  StatementKind.CC_ELSEIF,
  StatementKind.CC_ELSE,
]);

const CLOSING_KINDS = new Set<StatementKind>([
  StatementKind.PROC_END,
  StatementKind.TYPE_END,
  StatementKind.ENUM_END,
  StatementKind.END_IF,
  StatementKind.END_SELECT,
  StatementKind.NEXT,
  StatementKind.LOOP,
  StatementKind.WEND,
  StatementKind.END_WITH,
  StatementKind.CC_END_IF,
]);

const INNER_OPENING_KINDS = new Set<StatementKind>([
  StatementKind.IF_BLOCK,
  StatementKind.SELECT,
  StatementKind.FOR,
  StatementKind.DO,
  StatementKind.WHILE,
  StatementKind.WITH,
  StatementKind.CC_IF,
]);

function paddedKind(
  line: LogicalLine,
  statementIndex: number,
  padded: ReadonlySet<number>,
): StatementKind | null {
  if (line.statements.length === 0) return null;
  if (line.kind === LineKind.DIRECTIVE && !padded.has(line.index)) return null;
  const idx = statementIndex < 0 ? line.statements.length + statementIndex : statementIndex;
  return line.statements[idx]?.kind ?? null;
}

function endsBlockLine(line: LogicalLine, padded: ReadonlySet<number>): boolean {
  const kind = paddedKind(line, -1, padded);
  return (
    kind !== null && (OPENING_KINDS.has(kind) || ARM_KINDS.has(kind) || CLOSING_KINDS.has(kind))
  );
}

function startsBlockLine(line: LogicalLine, padded: ReadonlySet<number>): boolean {
  const kind = paddedKind(line, 0, padded);
  return kind !== null && (CLOSING_KINDS.has(kind) || ARM_KINDS.has(kind));
}

function opensInner(line: LogicalLine, padded: ReadonlySet<number>): boolean {
  const kind = paddedKind(line, 0, padded);
  return kind !== null && INNER_OPENING_KINDS.has(kind);
}

function standInLine(
  lines: readonly LogicalLine[],
  span: readonly number[],
  start: boolean,
): LogicalLine {
  const arm: number[] = [];
  for (let k = span[0]! + 1; k < span[1]!; k++) {
    if (lines[k]!.kind === LineKind.CODE || lines[k]!.kind === LineKind.DIRECTIVE) {
      arm.push(k);
    }
  }
  if (arm.length === 0) {
    return lines[start ? span[0]! : span[span.length - 1]!]!;
  }
  return lines[start ? arm[0]! : arm[arm.length - 1]!]!;
}

function commentTop(lines: readonly LogicalLine[], index: number): number {
  let cur = index;
  while (cur - 1 >= 0 && lines[cur - 1]!.kind === LineKind.COMMENT) {
    cur--;
  }
  return cur;
}

function frameGroup(doc: Document, levels: readonly number[], line: LogicalLine): string | null {
  if (line.kind !== LineKind.CODE || levels[line.index]! < 1 || doc.indentOf(line).length > 0) {
    return null;
  }
  if (line.label !== null) return "label";
  if (line.statements.length === 0) return null;
  return doc.tokens[line.statements[0]!.tokens[0]!]!.lower;
}

function onErrorKind(doc: Document, line: LogicalLine): string | null {
  if (line.kind !== LineKind.CODE || line.label !== null || line.statements.length === 0) {
    return null;
  }
  const words = line.statements[0]!.tokens.slice(0, 4).map((j) => doc.tokens[j]!.lower);
  if (words.length < 4 || words[0] !== "on" || words[1] !== "error") return null;
  return `${words[2]} ${words[3]}`;
}

function spansLines(line: LogicalLine): boolean {
  return line.kind === LineKind.CODE && line.lastPhysical > line.firstPhysical;
}

function isOptionLine(line: LogicalLine): boolean {
  return (
    line.kind === LineKind.CODE &&
    line.statements.length > 0 &&
    line.statements[0]!.kind === StatementKind.OPTION
  );
}

class BlankLinesRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const s = this.settings;
    const maxRun = Number(s["max-consecutive"]);
    const between = Number(s["between-procedures"]);
    const pad = Boolean(s["pad-blocks"]);
    const trim = Boolean(s["trim-procedures"]) && !pad;
    const leadingAllowed = Number(s["leading"]);
    const lines = doc.lines;
    const structure = analyzeStructure(doc);

    const headers = new Set<number>();
    const closers = new Set<number>();
    for (const [first, last] of structure.procedures) {
      if (
        last > first &&
        lines[last]!.statements.some((st) => st.kind === StatementKind.PROC_END)
      ) {
        headers.add(first);
        closers.add(last);
      }
    }

    const starts: number[] = structure.procedures.map(([first]) => first);
    if (pad) {
      for (const line of lines) {
        if (
          line.kind === LineKind.CODE &&
          line.statements.length > 0 &&
          (line.statements[0]!.kind === StatementKind.TYPE_START ||
            line.statements[0]!.kind === StatementKind.ENUM_START)
        ) {
          starts.push(line.index);
        }
      }
    }
    const blockStart = new Map<number, number>();
    for (const first of starts) {
      blockStart.set(commentTop(lines, first), first);
    }

    const padded = new Set<number>(structure.balancedDirectives);
    const spliceOf = new Map<number, number[]>();
    for (const span of structure.splicedDirectives) {
      for (let idx = span[0]!; idx <= span[span.length - 1]!; idx++) {
        spliceOf.set(idx, span);
      }
    }

    const innerTop = new Set<number>();
    if (pad) {
      for (const line of lines) {
        if (!spliceOf.has(line.index) && opensInner(line, padded)) {
          innerTop.add(commentTop(lines, line.index));
        }
      }
      for (const span of structure.splicedDirectives) {
        if (opensInner(standInLine(lines, span, true), padded)) {
          innerTop.add(commentTop(lines, span[0]!));
        }
      }
    }

    const plural = maxRun !== 1 ? "s" : "";
    let index = 0;
    const count = lines.length;
    while (index < count) {
      const runStart = index;
      while (index < count && lines[index]!.kind === LineKind.BLANK) {
        index++;
      }
      const runEnd = index;
      if (runEnd >= count) break;
      const have = runEnd - runStart;
      const prevIndex = runStart - 1;
      let reason = `Use at most ${maxRun} blank line${plural} in a row.`;
      let wanted = Math.min(have, maxRun);

      if (prevIndex < 0) {
        wanted = Math.min(have, leadingAllowed);
        reason = "Remove blank lines at the start of the module.";
      } else if (trim && headers.has(prevIndex)) {
        wanted = 0;
        reason = "Remove blank lines after a procedure header.";
      } else if (trim && closers.has(runEnd)) {
        wanted = 0;
        reason = "Remove blank lines before the end of a procedure.";
      } else if (between >= 0 && blockStart.has(runEnd) && this.separates(doc, prevIndex)) {
        wanted = between;
        reason = `Separate procedures with ${between} blank line${between !== 1 ? "s" : ""}.`;
      } else if (
        pad &&
        !structure.isBroken(prevIndex) &&
        !structure.isBroken(runEnd) &&
        !(spliceOf.has(prevIndex) && spliceOf.get(prevIndex) === spliceOf.get(runEnd))
      ) {
        let prev = lines[prevIndex]!;
        let nxt = lines[runEnd]!;
        if (spliceOf.has(prevIndex)) prev = standInLine(lines, spliceOf.get(prevIndex)!, false);
        if (spliceOf.has(runEnd)) nxt = standInLine(lines, spliceOf.get(runEnd)!, true);
        const prevFrame = frameGroup(doc, structure.levels, prev);
        const nextFrame = frameGroup(doc, structure.levels, nxt);
        if (prevFrame !== null || nextFrame !== null) {
          if (prevFrame !== nextFrame) {
            wanted = 1;
            reason = "Set a line at column 1 apart with one blank line.";
          }
        } else if (
          endsBlockLine(prev, padded) ||
          startsBlockLine(nxt, padded) ||
          innerTop.has(runEnd)
        ) {
          wanted = 1;
          reason = "Set a block's body apart with one blank line.";
        } else if (onErrorKind(doc, nxt) === "resume next" || onErrorKind(doc, prev) === "goto 0") {
          wanted = 1;
          reason = "Set an On Error Resume Next bracket apart with one blank line.";
        } else if (spansLines(prev) || spansLines(nxt)) {
          wanted = 1;
          reason = "Set a statement that spans lines apart with one blank line.";
        } else if (isOptionLine(prev) && nxt.kind === LineKind.CODE && !isOptionLine(nxt)) {
          wanted = 1;
          reason = "Put one blank line after the Option statements.";
        }
      }

      if (have > wanted) {
        const firstRemoved = lines[runStart + wanted]!;
        const lastRemoved = lines[runEnd - 1]!;
        yield { start: firstRemoved.start, end: lastRemoved.end, replacement: "", message: reason };
      } else if (have < wanted) {
        const at = lines[runEnd]!.start;
        const nl = this.lineNewline(doc, lines[runEnd - 1]!);
        yield { start: at, end: at, replacement: nl.repeat(wanted - have), message: reason };
      }
      index = runEnd + 1;
    }
  }

  private separates(doc: Document, prevIndex: number): boolean {
    const prev = doc.lines[prevIndex]!;
    return (
      prev.kind === LineKind.CODE ||
      prev.kind === LineKind.COMMENT ||
      prev.kind === LineKind.ATTRIBUTE ||
      (prev.kind === LineKind.DIRECTIVE &&
        prev.statements.length > 0 &&
        prev.statements[0]!.kind === StatementKind.CC_END_IF)
    );
  }

  private lineNewline(doc: Document, line: LogicalLine): string {
    if (line.stop > line.first && doc.tokens[line.stop - 1]!.kind === TokenKind.NEWLINE) {
      return doc.tokens[line.stop - 1]!.text;
    }
    return this.context.newline;
  }
}

export const BLANK_LINES_RULE: RuleDescriptor = {
  code: "blank-lines",
  summary: "Keep blank lines consistent.",
  category: "layout",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [
    {
      name: "max-consecutive",
      kind: "number",
      default: 2,
      minimum: 0,
      maximum: 20,
      doc: "The most blank lines allowed in a row.",
    },
    {
      name: "between-procedures",
      kind: "number",
      default: 1,
      minimum: -1,
      maximum: 10,
      doc: "Blank lines before each procedure and its comment block (-1 leaves untouched).",
    },
    {
      name: "trim-procedures",
      kind: "boolean",
      default: true,
      doc: "Remove blank lines right after a procedure header and right before its End.",
    },
    {
      name: "pad-blocks",
      kind: "boolean",
      default: false,
      doc: "Set every block body apart with one blank line (ignores trim-procedures).",
    },
    {
      name: "leading",
      kind: "number",
      default: 0,
      minimum: 0,
      maximum: 10,
      doc: "Blank lines allowed at the start of the module body.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new BlankLinesRuleImpl(this, settings, context);
  },
};

function wouldJoinCrlf(text: string, start: number, end: number, replacement: string): boolean {
  return (
    replacement === "" &&
    start > 0 &&
    text[start - 1] === "\r" &&
    end < text.length &&
    text[end] === "\n"
  );
}

function* commentTrailing(tok: Token): Iterable<Finding> {
  const text = tok.text;
  let pos = 0;
  while (pos <= text.length) {
    let brk = text.length;
    const r = text.indexOf("\r", pos);
    const n = text.indexOf("\n", pos);
    if (r !== -1) brk = Math.min(brk, r);
    if (n !== -1) brk = Math.min(brk, n);
    const segment = text.slice(pos, brk);
    const stripped = stripTrailingWsc(segment);
    if (stripped.length !== segment.length) {
      yield {
        start: tok.start + pos + stripped.length,
        end: tok.start + brk,
        replacement: "",
        message: "Remove trailing whitespace.",
      };
    }
    if (brk >= text.length) break;
    pos = brk + (text.startsWith("\r\n", brk) ? 2 : 1);
  }
}

class TrailingWhitespaceRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const mode = String(this.settings["blank-lines"]);
    const tokens = doc.tokens;
    const count = tokens.length;
    let levels: number[] | null = null;
    if (mode === "indent") {
      const indent = this.context.ruleSettings["indent"] ?? {};
      levels = analyzeStructure(doc, {
        procedureBody: indent["procedure-body"] !== false,
        caseArms: indent["case"] !== false,
        typeMembers: indent["type-members"] !== false,
        directiveArms: (indent["directives"] ?? "indent") === "indent",
      }).levels;
    }

    for (const line of doc.lines) {
      let continued = false;
      for (let j = line.first; j < line.stop; j++) {
        if (tokens[j]!.kind === TokenKind.CONTINUATION) {
          continued = true;
          break;
        }
      }
      if (line.kind === LineKind.BLANK && levels !== null && !continued) {
        const wanted = this.context.indentText(levels[line.index]! * this.context.indentWidth);
        const [start, end, text] = leadingWs(doc, line);
        const atEnd = line.stop === line.first || tokens[line.stop - 1]!.kind !== TokenKind.NEWLINE;
        if (
          text !== wanted &&
          !(atEnd && text === "") &&
          !wouldJoinCrlf(doc.text, start, end, wanted)
        ) {
          yield {
            start,
            end,
            replacement: wanted,
            message: "Indent the blank line to the code around it.",
          };
        }
        continue;
      }

      for (let j = line.first; j < line.stop; j++) {
        const tok = tokens[j]!;
        if (tok.kind === TokenKind.WHITESPACE) {
          const nxt = j + 1 < count ? tokens[j + 1]! : null;
          if (nxt === null || nxt.kind === TokenKind.NEWLINE) {
            if (mode === "keep" && line.kind === LineKind.BLANK) continue;
            if (wouldJoinCrlf(doc.text, tok.start, tok.end, "")) continue;
            yield {
              start: tok.start,
              end: tok.end,
              replacement: "",
              message: "Remove trailing whitespace.",
            };
          }
        } else if (tok.kind === TokenKind.CONTINUATION) {
          const body = tok.text.replace(/[\r\n]+$/, "");
          if (body !== "_") {
            yield {
              start: tok.start + 1,
              end: tok.start + body.length,
              replacement: "",
              message: "Remove trailing whitespace.",
            };
          }
        } else if (tok.kind === TokenKind.COMMENT) {
          yield* commentTrailing(tok);
        }
      }
    }
  }
}

export const TRAILING_WHITESPACE_RULE: RuleDescriptor = {
  code: "trailing-whitespace",
  summary: "Remove whitespace at the end of lines.",
  category: "layout",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [
    {
      name: "blank-lines",
      kind: "choice",
      default: "remove",
      choices: ["remove", "keep", "indent"],
      doc: "Whitespace on blank lines: remove it, keep it as written, or indent blank lines to match surrounding code (XLIDE/VBE default).",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new TrailingWhitespaceRuleImpl(this, settings, context);
  },
};

function endsTheSame(line: string, newline: string): boolean {
  const before = tokenize(line);
  const after = tokenize(line + newline);
  if (after.length !== before.length + 1) return false;
  for (let i = 0; i < before.length; i++) {
    if (after[i]!.kind !== before[i]!.kind || after[i]!.text !== before[i]!.text) {
      return false;
    }
  }
  return after[after.length - 1]!.kind === TokenKind.NEWLINE;
}

class EndOfFileRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const text = doc.text;
    if (text.trim().length === 0) return;
    const lines = doc.lines;
    let last = lines.length - 1;
    while (last >= 0 && lines[last]!.kind === LineKind.BLANK) {
      last--;
    }
    if (last < 0) return;
    if (this.settings["trailing-blank-lines"] === "keep") {
      last = lines.length - 1;
    }
    const final = lines[last]!;
    const tokens = doc.tokens;
    const hasBreak = final.stop > final.first && tokens[final.stop - 1]!.kind === TokenKind.NEWLINE;
    if (final.end < text.length) {
      yield {
        start: final.end,
        end: text.length,
        replacement: "",
        message: "Remove blank lines at the end of the file.",
      };
    }
    if (!hasBreak && Boolean(this.settings["final-newline"])) {
      const newline = this.context.newline;
      if (endsTheSame(text.slice(final.start, final.end), newline)) {
        yield {
          start: final.end,
          end: final.end,
          replacement: newline,
          message: "End the file with a line break.",
        };
      } else {
        yield {
          start: final.end,
          end: final.end,
          replacement: null,
          message: "End the file with a line break.",
        };
      }
    }
  }
}

export const END_OF_FILE_RULE: RuleDescriptor = {
  code: "end-of-file",
  summary: "End the file with one line break.",
  category: "layout",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [
    {
      name: "final-newline",
      kind: "boolean",
      default: true,
      doc: "Require a line break after the last line.",
    },
    {
      name: "trailing-blank-lines",
      kind: "choice",
      default: "remove",
      choices: ["remove", "keep"],
      doc: "Blank lines after the last line of code: remove them, or keep them as the VBE does.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new EndOfFileRuleImpl(this, settings, context);
  },
};

export function detectNewline(text: string, setting: string): string {
  if (setting === "crlf") return "\r\n";
  if (setting === "lf") return "\n";
  let crlf = 0;
  let lf = 0;
  let cr = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text[i]!;
    if (c === "\r") {
      if (text[i + 1] === "\n") {
        crlf++;
        i++;
      } else {
        cr++;
      }
    } else if (c === "\n") {
      lf++;
    }
  }
  if (lf > crlf && lf >= cr) return "\n";
  if (cr > crlf && cr > lf) return "\r";
  return "\r\n";
}

function endingName(newline: string): string {
  if (newline === "\r\n") return "CRLF";
  if (newline === "\n") return "LF";
  return "CR";
}

class LineEndingsRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const target = this.context.newline;
    const message = `Use ${endingName(target)} line endings throughout.`;
    for (const tok of doc.tokens) {
      if (tok.kind === TokenKind.NEWLINE) {
        if (tok.text !== target) {
          yield {
            start: tok.start,
            end: tok.end,
            replacement: target,
            message,
            group: "line-endings",
          };
        }
      } else if (tok.kind === TokenKind.CONTINUATION) {
        const body = tok.text.replace(/[\r\n]+$/, "");
        if (tok.text.slice(body.length) !== target) {
          yield {
            start: tok.start + body.length,
            end: tok.end,
            replacement: target,
            message,
            group: "line-endings",
          };
        }
      } else if (
        tok.kind === TokenKind.COMMENT &&
        (tok.text.includes("\r") || tok.text.includes("\n"))
      ) {
        let pos = 0;
        const text = tok.text;
        while (pos < text.length) {
          const c = text[pos]!;
          if (c === "\r" || c === "\n") {
            const size = text.startsWith("\r\n", pos) ? 2 : 1;
            if (text.slice(pos, pos + size) !== target) {
              yield {
                start: tok.start + pos,
                end: tok.start + pos + size,
                replacement: target,
                message,
                group: "line-endings",
              };
            }
            pos += size;
            continue;
          }
          pos++;
        }
      }
    }
  }
}

export const LINE_ENDINGS_RULE: RuleDescriptor = {
  code: "line-endings",
  summary: "Use one line ending throughout.",
  category: "layout",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [
    {
      name: "style",
      kind: "choice",
      default: "auto",
      choices: ["auto", "crlf", "lf"],
      doc: "Target line ending (auto detects the dominant ending in the module).",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new LineEndingsRuleImpl(this, settings, context);
  },
};
