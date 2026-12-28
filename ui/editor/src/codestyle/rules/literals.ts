/*
 * Numeric and date literal rules.
 * Ported from pyPrettyVBA (src/pyprettyvba/rules/literals.py).
 */

import { Document, LineKind, type LogicalLine } from "../document.js";
import { tokenize, TokenKind } from "../lexer.js";
import { canonicalDate, canonicalNumber, precisionLoss } from "../literals.js";
import { FormatContext, Rule, type Finding, type OptionValue, type RuleDescriptor } from "./base.js";

const GLUE_RISK = new Set<TokenKind>([
  TokenKind.INTEGER,
  TokenKind.FLOAT,
  TokenKind.DATE,
  TokenKind.IDENTIFIER,
  TokenKind.KEYWORD,
  TokenKind.BRACKETED,
  TokenKind.TYPE_SUFFIX,
  TokenKind.UNKNOWN,
]);

function* literalTokens(
  doc: Document,
  kinds: ReadonlySet<TokenKind>,
): Iterable<[LogicalLine, number]> {
  for (const line of doc.lines) {
    if (line.kind !== LineKind.CODE && line.kind !== LineKind.DIRECTIVE) continue;
    for (let j = line.first; j < line.stop; j++) {
      if (kinds.has(doc.tokens[j]!.kind)) {
        yield [line, j];
      }
    }
  }
}

function staysOneToken(
  doc: Document,
  _line: LogicalLine,
  j: number,
  replacement: string,
  _accepted: Map<number, [number, number, string][]>,
): boolean {
  const tokens = doc.tokens;
  // Adjacent token glue risk check (O(1)).
  const prev = j > 0 ? tokens[j - 1]! : null;
  const next = j + 1 < tokens.length ? tokens[j + 1]! : null;
  if (
    (prev !== null && GLUE_RISK.has(prev.kind)) ||
    (next !== null && GLUE_RISK.has(next.kind))
  ) {
    return false;
  }
  // Verify the replacement itself lexes back as one token matching the surrounding single-token window
  // (O(1) per literal instead of re-tokenizing the entire line twice per literal -> avoids O(K^2)).
  const prevText =
    prev !== null && prev.kind !== TokenKind.NEWLINE && prev.kind !== TokenKind.CONTINUATION
      ? prev.text
      : "";
  const nextText =
    next !== null && next.kind !== TokenKind.NEWLINE && next.kind !== TokenKind.CONTINUATION
      ? next.text
      : "";
  const expectedCount = (prevText ? 1 : 0) + 1 + (nextText ? 1 : 0);
  const actual = tokenize(prevText + replacement + nextText);
  if (actual.length !== expectedCount) return false;
  const mid = prevText ? 1 : 0;
  return (
    actual[mid]!.text === replacement &&
    (!prevText || actual[0]!.text === prevText) &&
    (!nextText || actual[mid + 1]!.text === nextText)
  );
}

const NUMBER_KINDS = new Set<TokenKind>([TokenKind.INTEGER, TokenKind.FLOAT]);
const DATE_KINDS = new Set<TokenKind>([TokenKind.DATE]);

class NumericLiteralRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const report = Boolean(this.settings["report-precision-loss"]);
    const heads = new Set<number>();
    for (const line of doc.lines) {
      if (line.kind === LineKind.CODE && line.head !== null) {
        heads.add(doc.tokens[line.head]!.start);
      }
    }
    const accepted = new Map<number, [number, number, string][]>();
    for (const [line, j] of literalTokens(doc, NUMBER_KINDS)) {
      const tok = doc.tokens[j]!;
      if (heads.has(tok.start)) continue;
      const canonical = canonicalNumber(tok.text);
      if (canonical !== null && canonical !== tok.text) {
        if (staysOneToken(doc, line, j, canonical, accepted)) {
          yield {
            start: tok.start,
            end: tok.end,
            replacement: canonical,
            message: `The VBE writes ${tok.text} as ${canonical}.`,
          };
        }
      } else if (canonical === null && report) {
        const lost = precisionLoss(tok.text);
        if (lost !== null) {
          yield {
            start: tok.start,
            end: tok.end,
            replacement: null,
            message: `The VBE keeps fewer digits than ${tok.text} has and stores ${lost}, a different value.`,
          };
        }
      }
    }
  }
}

export const NUMERIC_LITERAL_RULE: RuleDescriptor = {
  code: "numeric-literals",
  summary: "Spell numbers the way the VBE does.",
  category: "literals",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [
    {
      name: "report-precision-loss",
      kind: "boolean",
      default: true,
      doc: "Report a literal with more digits than the VBE keeps, which the VBE silently replaces with a different value.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new NumericLiteralRuleImpl(this, settings, context);
  },
};

class DateLiteralRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    for (const [, j] of literalTokens(doc, DATE_KINDS)) {
      const tok = doc.tokens[j]!;
      const canonical = canonicalDate(tok.text);
      if (canonical !== null && canonical !== tok.text) {
        yield {
          start: tok.start,
          end: tok.end,
          replacement: canonical,
          message: `The VBE writes ${tok.text} as ${canonical}.`,
        };
      }
    }
  }
}

export const DATE_LITERAL_RULE: RuleDescriptor = {
  code: "date-literals",
  summary: "Spell dates the way the VBE does.",
  category: "literals",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new DateLiteralRuleImpl(this, settings, context);
  },
};
