/*
 * Aligning `As` in runs of consecutive declarations.
 * Declaration alignment with compact block mode and optional XLIDE column-29
 * stepped alignment mode for seamless migration of legacy `format.autoAlignAsKeywords`.
 */

import { alignAsKeywords } from "../../alignas.js";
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

type AlignCandidate = [Token, Token, number, number];

class AlignDeclarationsRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    if (String(this.settings["style"]) === "column") {
      const aligned = alignAsKeywords(doc.text);
      if (aligned === doc.text) return;
      const origLines = doc.text.split(/\r\n|\r|\n/);
      const alignedLines = aligned.split(/\r\n|\r|\n/);
      if (origLines.length !== alignedLines.length) return;
      // Never rewrite physical lines belonging to comments (including carried `_` comments)
      // or attributes, so safety.ts never sees altered comment bodies.
      const codePhysical = new Set<number>();
      for (const line of doc.lines) {
        if (line.kind !== LineKind.CODE) continue;
        for (let p = line.firstPhysical; p <= line.lastPhysical; p++) {
          codePhysical.add(p);
        }
      }
      for (let i = 0; i < origLines.length; i++) {
        if (origLines[i] !== alignedLines[i] && codePhysical.has(i)) {
          const lineStart = doc.physicalStarts[i]!;
          const lineEnd = lineStart + origLines[i]!.length;
          yield {
            start: lineStart,
            end: lineEnd,
            replacement: alignedLines[i]!,
            message: "Align As to column grid.",
          };
        }
      }
      return;
    }

    let run: AlignCandidate[] = [];
    let indent: string | null = null;
    let lastIndex = -2;
    let inType = false;

    for (const line of doc.lines) {
      if (line.kind === LineKind.CODE && line.statements.length > 0) {
        const kind = line.statements[0]!.kind;
        if (kind === StatementKind.TYPE_START) inType = true;
        else if (kind === StatementKind.TYPE_END) inType = false;
      }
      const item = this.candidate(doc, line, inType);
      const thisIndent = item !== null ? doc.indentOf(line) : null;
      if (item !== null && line.index === lastIndex + 1 && thisIndent === indent) {
        run.push(item);
      } else {
        yield* this.flush(doc, run);
        run = item !== null ? [item] : [];
        indent = thisIndent;
      }
      lastIndex = item !== null ? line.index : -2;
    }
    yield* this.flush(doc, run);
  }

  private candidate(doc: Document, line: LogicalLine, inType: boolean): AlignCandidate | null {
    if (line.kind !== LineKind.CODE || line.statements.length !== 1 || line.label !== null) {
      return null;
    }
    const statement = line.statements[0]!;
    const tokens = doc.tokens;
    for (let j = line.first; j < line.stop; j++) {
      if (tokens[j]!.kind === TokenKind.UNKNOWN) return null;
    }
    if (statement.kind === StatementKind.VARIABLES) {
      if (tokens[statement.tokens[0]!]!.lower === "redim") return null;
    } else if (!(inType && statement.kind === StatementKind.OTHER)) {
      return null;
    }

    let depth = 0;
    let asAt: number | null = null;
    for (let position = 0; position < statement.tokens.length; position++) {
      const tok = tokens[statement.tokens[position]!]!;
      if (tok.kind === TokenKind.PUNCTUATION) {
        if (tok.text === "(") depth++;
        else if (tok.text === ")") depth--;
        else if (tok.text === "," && depth === 0) return null;
      } else if (
        depth === 0 &&
        tok.kind === TokenKind.KEYWORD &&
        tok.lower === "as" &&
        asAt === null
      ) {
        asAt = position;
      }
    }
    if (asAt === null || asAt === 0) return null;
    const before = tokens[statement.tokens[asAt - 1]!]!;
    if (
      before.kind !== TokenKind.IDENTIFIER &&
      before.kind !== TokenKind.BRACKETED &&
      before.kind !== TokenKind.KEYWORD &&
      !(before.kind === TokenKind.PUNCTUATION && before.text === ")")
    ) {
      return null;
    }
    const asToken = tokens[statement.tokens[asAt]!]!;
    const gap = doc.text.slice(before.end, asToken.start);
    if (gap.includes("\n") || gap.includes("\r")) return null;
    const start = doc.physicalStarts[doc.physicalLineOf(before.end)]!;
    const tab = this.context.tabWidth;
    const endCol = displayWidth(doc.text.slice(start, before.end), 0, tab);
    if (endCol >= Number(this.settings["max-column"])) return null;
    return [before, asToken, endCol, endCol + displayWidth(gap, endCol, tab)];
  }

  private *flush(doc: Document, run: readonly AlignCandidate[]): Iterable<Finding> {
    if (run.length < 2) return;
    let maxEnd = 0;
    for (const [, , end] of run) {
      if (end > maxEnd) maxEnd = end;
    }
    const target = maxEnd + Number(this.settings["min-gap"]);
    for (const [before, asToken, end] of run) {
      const wanted = " ".repeat(target - end);
      if (doc.text.slice(before.end, asToken.start) !== wanted) {
        yield {
          start: before.end,
          end: asToken.start,
          replacement: wanted,
          message: `Align As at column ${target + 1}.`,
        };
      }
    }
  }
}

export const ALIGN_DECLARATIONS_RULE: RuleDescriptor = {
  code: "align-declarations",
  summary: "Align As in runs of declarations.",
  category: "spacing",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [
    {
      name: "style",
      kind: "choice",
      default: "compact",
      choices: ["compact", "column"],
      doc: "compact aligns each consecutive block tightly after its longest name; column aligns declarations to column 29 in 4-column steps plus multi-line parameter lists.",
    },
    {
      name: "min-gap",
      kind: "number",
      default: 1,
      minimum: 1,
      maximum: 40,
      doc: "Fewest spaces before the aligned As (compact mode).",
    },
    {
      name: "max-column",
      kind: "number",
      default: 60,
      minimum: 10,
      maximum: 200,
      doc: "Leave a line out of compact alignment when its name reaches past this column.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new AlignDeclarationsRuleImpl(this, settings, context);
  },
};
