/*
 * Report-only rules: max-line-length and suppression-directive.
 * Ported from pyPrettyVBA (src/pyprettyvba/rules/reporting.py).
 */

import { Document, LineKind } from "../document.js";
import { DIRECTIVE_CODE, scanSuppressions } from "../suppression.js";
import {
  displayWidth,
  FormatContext,
  Rule,
  type Finding,
  type OptionValue,
  type RuleDescriptor,
} from "./base.js";

class MaxLineLengthRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const limit = Number(this.settings["max"]);
    const skipComments = Boolean(this.settings["ignore-comment-lines"]);
    const tab = this.context.tabWidth;
    const text = doc.text;
    const starts = doc.physicalStarts;
    const kinds = new Map<number, LineKind>();
    for (const line of doc.lines) {
      for (let physical = line.firstPhysical; physical <= line.lastPhysical; physical++) {
        kinds.set(physical, line.kind);
      }
    }
    for (let physical = 0; physical < starts.length; physical++) {
      const start = starts[physical]!;
      const end = physical + 1 < starts.length ? starts[physical + 1]! : text.length;
      const content = text.slice(start, end).replace(/[\r\n]+$/, "");
      const kind = kinds.get(physical);
      if (kind === LineKind.ATTRIBUTE || (skipComments && kind === LineKind.COMMENT)) {
        continue;
      }
      const width = displayWidth(content, 0, tab);
      if (width > limit) {
        yield {
          start,
          end: start + content.length,
          replacement: null,
          message: `Line is ${width} columns long; the limit is ${limit}.`,
        };
      }
    }
  }
}

export const MAX_LINE_LENGTH_RULE: RuleDescriptor = {
  code: "max-line-length",
  summary: "Report lines longer than a limit.",
  category: "layout",
  defaultEnabled: false,
  fixable: false,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [
    {
      name: "max",
      kind: "number",
      default: 120,
      minimum: 20,
      maximum: 400,
      doc: "The longest a line may be, in columns.",
    },
    {
      name: "ignore-comment-lines",
      kind: "boolean",
      default: false,
      doc: "Do not report lines that hold only a comment.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new MaxLineLengthRuleImpl(this, settings, context);
  },
};

class SuppressionDirectiveRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const index = scanSuppressions(doc, this.context.knownCodes);
    for (const [start, end, message] of index.issues) {
      yield {
        start,
        end,
        replacement: null,
        message,
      };
    }
  }
}

export const SUPPRESSION_DIRECTIVE_RULE: RuleDescriptor = {
  code: DIRECTIVE_CODE,
  summary: "Report suppression directives that cannot be read.",
  category: "meta",
  defaultEnabled: true,
  fixable: false,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new SuppressionDirectiveRuleImpl(this, settings, context);
  },
};
