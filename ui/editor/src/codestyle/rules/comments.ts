/*
 * Comment rules: trailing-comments, comment-space, and rem-comments.
 * Ported from pyPrettyVBA (src/pyprettyvba/rules/comments.py).
 */

import { stripTrailingWsc, WSC_CHARS } from "../chars.js";
import { Document, LineKind, type LogicalLine } from "../document.js";
import { TokenKind, type Token } from "../lexer.js";
import {
  displayWidth,
  FormatContext,
  Rule,
  type Finding,
  type OptionValue,
  type RuleDescriptor,
} from "./base.js";

function* trailingComments(doc: Document): Iterable<[LogicalLine, Token, Token]> {
  for (const line of doc.lines) {
    if (line.comment === null || (line.kind !== LineKind.CODE && line.kind !== LineKind.DIRECTIVE)) {
      continue;
    }
    const comment = doc.tokens[line.comment]!;
    const before = doc.prevCode(line.comment);
    if (before === null) continue;
    let hasCont = false;
    for (let j = before + 1; j < line.comment; j++) {
      if (doc.tokens[j]!.kind === TokenKind.CONTINUATION) {
        hasCont = true;
        break;
      }
    }
    if (hasCont) continue;
    yield [line, doc.tokens[before]!, comment];
  }
}

function trailingMsg(wanted: string, codeEnd: number): string {
  if (wanted.length === 1) return "Put one space before the comment.";
  return `Keep the comment at column ${codeEnd + wanted.length + 1}.`;
}

function* flushAlignedComments(
  doc: Document,
  group: [Token, Token, number][],
  minGap: number,
): Iterable<Finding> {
  if (group.length > 1) {
    let maxEnd = 0;
    for (const [, , end] of group) {
      if (end > maxEnd) maxEnd = end;
    }
    const target = maxEnd + minGap;
    for (const [before, comment, end] of group) {
      const wanted = " ".repeat(target - end);
      if (doc.text.slice(before.end, comment.start) !== wanted) {
        yield {
          start: before.end,
          end: comment.start,
          replacement: wanted,
          message: `Align the comment at column ${target + 1}.`,
        };
      }
    }
  } else if (group.length === 1) {
    const [before, comment, end] = group[0]!;
    const wanted = " ".repeat(minGap);
    if (doc.text.slice(before.end, comment.start) !== wanted) {
      yield {
        start: before.end,
        end: comment.start,
        replacement: wanted,
        message: trailingMsg(wanted, end),
      };
    }
  }
}

class TrailingCommentsRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const position = String(this.settings["position"]);
    if (position === "align") {
      yield* this.runAlign(doc);
      return;
    }
    const tab = this.context.tabWidth;
    const minGap = Number(this.settings["min-gap"]);
    const origin = this.context.origin;

    for (const [, before, comment] of trailingComments(doc)) {
      const gap = doc.text.slice(before.end, comment.start);
      const codeEnd = this.columnOf(doc, before.end);
      let wanted: string;
      if (position === "one-space") {
        wanted = " ".repeat(minGap);
      } else {
        const originalCol = origin.column(comment.start, tab);
        const originalText = origin.text;
        const originalStart = origin.offset(comment.start);
        const lastN = originalText.lastIndexOf("\n", originalStart - 1);
        const lastR = originalText.lastIndexOf("\r", originalStart - 1);
        const lineStart = Math.max(lastN, lastR) + 1;
        const codeText = stripTrailingWsc(originalText.slice(lineStart, originalStart));
        const originalCodeEnd = displayWidth(codeText, 0, tab);
        if (originalCol - originalCodeEnd <= 1) {
          wanted = " ".repeat(minGap);
        } else {
          wanted = " ".repeat(Math.max(minGap, originalCol - codeEnd));
        }
      }
      if (wanted !== gap) {
        yield {
          start: before.end,
          end: comment.start,
          replacement: wanted,
          message: trailingMsg(wanted, codeEnd),
        };
      }
    }
  }

  private *runAlign(doc: Document): Iterable<Finding> {
    const minGap = Number(this.settings["min-gap"]);
    let group: [Token, Token, number][] = [];
    let lastLine = -2;
    for (const [line, before, comment] of trailingComments(doc)) {
      if (line.index !== lastLine + 1) {
        yield* flushAlignedComments(doc, group, minGap);
        group = [];
      }
      group.push([before, comment, this.columnOf(doc, before.end)]);
      lastLine = line.index;
    }
    yield* flushAlignedComments(doc, group, minGap);
  }

  private columnOf(doc: Document, offset: number): number {
    const start = doc.physicalStarts[doc.physicalLineOf(offset)]!;
    return displayWidth(doc.text.slice(start, offset), 0, this.context.tabWidth);
  }
}

export const TRAILING_COMMENTS_RULE: RuleDescriptor = {
  code: "trailing-comments",
  summary: "Place end-of-line comments consistently.",
  category: "spacing",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [
    {
      name: "position",
      kind: "choice",
      default: "keep-column",
      choices: ["keep-column", "one-space", "align"],
      doc: "keep-column keeps widened comments in their column; one-space puts every comment min-gap spaces after code; align lines up consecutive end-of-line comments.",
    },
    {
      name: "min-gap",
      kind: "number",
      default: 1,
      minimum: 1,
      maximum: 40,
      doc: "Fewest spaces between code and its comment.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new TrailingCommentsRuleImpl(this, settings, context);
  },
};

class CommentSpaceRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const rawIgnore = this.settings["ignore"];
    const ignore = Array.isArray(rawIgnore) ? rawIgnore.map(String) : [];
    for (const line of doc.lines) {
      if (line.kind === LineKind.ATTRIBUTE || line.comment === null) continue;
      const tok = doc.tokens[line.comment]!;
      if (!tok.text.startsWith("'")) continue;
      const body = tok.text.slice(1);
      if (body.length === 0 || WSC_CHARS.has(body[0]!)) continue;
      if (
        ignore.some(
          (prefix) =>
            prefix.length > 0 &&
            (body.startsWith(prefix) ||
              (prefix.length > 1 && prefix.startsWith("'") && tok.text.startsWith(prefix))),
        )
      ) {
        continue;
      }
      yield {
        start: tok.start + 1,
        end: tok.start + 1,
        replacement: " ",
        message: "Put a space after the apostrophe.",
      };
    }
  }
}

export const COMMENT_SPACE_RULE: RuleDescriptor = {
  code: "comment-space",
  summary: "Put a space after the apostrophe of a comment.",
  category: "comments",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [
    {
      name: "ignore",
      kind: "string-list",
      default: ["'", "@", "!", "#", "-", "=", "*", "~", "/", "<", ">", "|", "+", "_", "."],
      doc: "Comments whose text starts with one of these prefixes are left alone.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new CommentSpaceRuleImpl(this, settings, context);
  },
};

class RemCommentsRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    for (const line of doc.lines) {
      if (line.comment === null) continue;
      const tok = doc.tokens[line.comment]!;
      if (tok.text.length >= 3 && tok.text.slice(0, 3).toLowerCase() === "rem") {
        yield {
          start: tok.start,
          end: tok.start + 3,
          replacement: "'",
          message: "Write the comment with an apostrophe.",
        };
      }
    }
  }
}

export const REM_COMMENTS_RULE: RuleDescriptor = {
  code: "rem-comments",
  summary: "Write Rem comments with an apostrophe.",
  category: "comments",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new RemCommentsRuleImpl(this, settings, context);
  },
};
