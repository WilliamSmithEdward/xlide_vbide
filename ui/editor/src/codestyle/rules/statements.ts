/*
 * Statement-level rules: split-statements, statement-form, one-declaration-per-line,
 * collapse-if, call-keyword, let-keyword, option-explicit, declaration-placement,
 * and next-variable.
 */

import {
  declarationItems,
  Document,
  LineKind,
  StatementKind,
  type LogicalLine,
  type Statement,
} from "../document.js";
import { TokenKind } from "../lexer.js";
import { callArgumentParens, callsAName } from "../safety.js";
import { scanSuppressions } from "../suppression.js";
import {
  FormatContext,
  Rule,
  type Finding,
  type OptionValue,
  type RuleDescriptor,
} from "./base.js";

function lineNewline(doc: Document, line: LogicalLine, fallback: string): string {
  const tokens = doc.tokens;
  if (line.stop > line.first && tokens[line.stop - 1]!.kind === TokenKind.NEWLINE) {
    return tokens[line.stop - 1]!.text;
  }
  return fallback;
}

function readsDifferentlyAtLineStart(doc: Document, statement: Statement): boolean {
  const first = doc.tokens[statement.tokens[0]!]!;
  if (first.kind === TokenKind.INTEGER && /^[0-9]+$/.test(first.text)) return true;
  if (first.text.startsWith("#") || first.lower === "attribute") return true;
  return (
    statement.tokens.length === 1 && first.kind === TokenKind.IDENTIFIER && statement.colonAfter
  );
}

class SplitStatementsRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const tokens = doc.tokens;
    for (const line of doc.lines) {
      if (line.kind !== LineKind.CODE) continue;
      let hasUnknown = false;
      for (let j = line.first; j < line.stop; j++) {
        if (tokens[j]!.kind === TokenKind.UNKNOWN) {
          hasUnknown = true;
          break;
        }
      }
      if (hasUnknown) continue;
      const newline = lineNewline(doc, line, this.context.newline);
      const indent = doc.indentOf(line);
      const statements = line.statements;
      if (
        this.settings["case"] === "keep" &&
        statements.length > 0 &&
        statements[0]!.kind === StatementKind.CASE
      ) {
        continue;
      }
      if (
        this.settings["labels"] === "split" &&
        line.label !== null &&
        statements.length > 0 &&
        !readsDifferentlyAtLineStart(doc, statements[0]!)
      ) {
        const afterLabel = line.labelColon !== null ? line.labelColon : line.label;
        const first = statements[0]!.tokens[0]!;
        yield {
          start: tokens[afterLabel]!.end,
          end: tokens[first]!.start,
          replacement: newline + indent,
          message: "Put the statement after the label on its own line.",
        };
      }
      for (let index = 0; index < statements.length; index++) {
        const statement = statements[index]!;
        if (!statement.colonAfter) continue;
        const last = statement.tokens[statement.tokens.length - 1]!;
        const colon = doc.nextCode(last);
        if (colon === null || tokens[colon]!.kind !== TokenKind.COLON) continue;
        if (index + 1 < statements.length) {
          if (readsDifferentlyAtLineStart(doc, statements[index + 1]!)) continue;
          const nxt = statements[index + 1]!.tokens[0]!;
          yield {
            start: tokens[last]!.end,
            end: tokens[nxt]!.start,
            replacement: newline + indent,
            message: "Put each statement on a line of its own.",
          };
        } else if (
          line.comment !== null &&
          tokens[line.comment]!.text.slice(0, 3).toLowerCase() === "rem"
        ) {
          continue;
        } else {
          let end = colon;
          let after = doc.nextCode(end);
          while (after !== null && tokens[after]!.kind === TokenKind.COLON) {
            end = after;
            after = doc.nextCode(end);
          }
          yield {
            start: tokens[last]!.end,
            end: tokens[end]!.end,
            replacement: "",
            message: "Remove the colon at the end of the line.",
          };
        }
      }
    }
  }
}

export const SPLIT_STATEMENTS_RULE: RuleDescriptor = {
  code: "split-statements",
  summary: "Put each statement on a line of its own.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [
    {
      name: "case",
      kind: "choice",
      default: "split",
      choices: ["split", "keep"],
      doc: "split moves statements after Case x: to their own lines; keep leaves one-line Case arms intact.",
    },
    {
      name: "labels",
      kind: "choice",
      default: "keep",
      choices: ["keep", "split"],
      doc: "keep leaves Label: statement on one line; split moves the statement below the label.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new SplitStatementsRuleImpl(this, settings, context);
  },
};

function callTargetEndsBefore(
  doc: Document,
  indices: readonly number[],
  position: number,
): boolean {
  const tokens = doc.tokens;
  let expectName = true;
  for (let i = 1; i < position; i++) {
    const tok = tokens[indices[i]!]!;
    if (expectName) {
      if (
        tok.kind !== TokenKind.IDENTIFIER &&
        tok.kind !== TokenKind.KEYWORD &&
        tok.kind !== TokenKind.BRACKETED
      ) {
        return false;
      }
      expectName = false;
    } else if (tok.kind === TokenKind.TYPE_SUFFIX) {
      continue;
    } else if (
      (tok.kind === TokenKind.PUNCTUATION && tok.text === ".") ||
      (tok.kind === TokenKind.OPERATOR && tok.text === "!")
    ) {
      expectName = true;
    } else {
      return false;
    }
  }
  return !expectName;
}

class StatementFormRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const tokens = doc.tokens;
    for (const line of doc.lines) {
      if (line.kind !== LineKind.CODE) continue;
      for (let index = 0; index < line.statements.length; index++) {
        const statement = line.statements[index]!;
        const indices = statement.tokens;
        const first = tokens[indices[0]!]!;
        if (statement.kind === StatementKind.ELSE && !statement.colonAfter) {
          if (index + 1 < line.statements.length) {
            const nxt = tokens[line.statements[index + 1]!.tokens[0]!]!;
            if (
              nxt.start > first.end &&
              (nxt.kind === TokenKind.IDENTIFIER ||
                nxt.kind === TokenKind.KEYWORD ||
                nxt.kind === TokenKind.BRACKETED ||
                (nxt.kind === TokenKind.PUNCTUATION && nxt.text === "."))
            ) {
              yield {
                start: first.end,
                end: first.end,
                replacement: ":",
                message: "The VBE writes a colon after Else here.",
              };
            }
          }
          continue;
        }
        if (
          first.kind === TokenKind.KEYWORD &&
          first.lower === "call" &&
          indices.length >= 4 &&
          tokens[indices[indices.length - 2]!]!.text === "(" &&
          tokens[indices[indices.length - 1]!]!.text === ")" &&
          callTargetEndsBefore(doc, indices, indices.length - 2)
        ) {
          yield {
            start: tokens[indices[indices.length - 3]!]!.end,
            end: tokens[indices[indices.length - 1]!]!.end,
            replacement: "",
            message: "The VBE drops the empty parentheses after Call.",
          };
        }
      }
    }
  }
}

export const STATEMENT_FORM_RULE: RuleDescriptor = {
  code: "statement-form",
  summary: "Write Call Foo() and Else x the way the VBE does.",
  category: "statements",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new StatementFormRuleImpl(this, settings, context);
  },
};

class OneDeclarationPerLineRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const tokens = doc.tokens;
    for (const line of doc.lines) {
      if (line.kind !== LineKind.CODE) continue;
      let hasUnknown = false;
      for (let j = line.first; j < line.stop; j++) {
        if (tokens[j]!.kind === TokenKind.UNKNOWN) {
          hasUnknown = true;
          break;
        }
      }
      if (hasUnknown) continue;
      const newline = lineNewline(doc, line, this.context.newline);
      const indent = doc.indentOf(line);
      for (const statement of line.statements) {
        const decl = declarationItems(tokens, statement);
        if (decl === null || decl[1].length < 2) continue;
        const [keywords, items] = decl;
        const prefix = keywords.map((j) => tokens[j]!.text).join(" ");
        for (let i = 0; i < items.length - 1; i++) {
          const previous = items[i]!;
          const item = items[i + 1]!;
          const comma = doc.nextCode(previous[previous.length - 1]!);
          if (comma === null || tokens[comma]!.text !== ",") break;
          yield {
            start: tokens[previous[previous.length - 1]!]!.end,
            end: tokens[item[0]!]!.start,
            replacement: `${newline}${indent}${prefix} `,
            message: "Declare one variable per statement.",
          };
        }
      }
    }
  }
}

export const ONE_DECLARATION_PER_LINE_RULE: RuleDescriptor = {
  code: "one-declaration-per-line",
  summary: "Declare one variable per statement.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new OneDeclarationPerLineRuleImpl(this, settings, context);
  },
};

function isOnlyStatement(line: LogicalLine, kind: StatementKind): boolean {
  return (
    line.kind === LineKind.CODE &&
    line.label === null &&
    line.comment === null &&
    line.statements.length === 1 &&
    line.statements[0]!.kind === kind &&
    !line.statements[0]!.colonAfter &&
    line.firstPhysical === line.lastPhysical
  );
}

function nextCodeLine(lines: readonly LogicalLine[], index: number): number | null {
  let k = index + 1;
  while (k < lines.length && lines[k]!.kind === LineKind.BLANK) {
    k++;
  }
  return k < lines.length && lines[k]!.kind === LineKind.CODE ? k : null;
}

function singleBodyIndex(doc: Document, index: number): number | null {
  const lines = doc.lines;
  const header = lines[index]!;
  if (!isOnlyStatement(header, StatementKind.IF_BLOCK)) return null;
  const bodyIdx = nextCodeLine(lines, index);
  if (bodyIdx === null) return null;
  const body = lines[bodyIdx]!;
  if (body.kind !== LineKind.CODE || body.label !== null || body.comment !== null) return null;
  if (body.statements.length !== 1 || body.firstPhysical !== body.lastPhysical) return null;
  const st = body.statements[0]!;
  if ((st.kind !== StatementKind.OTHER && st.kind !== StatementKind.VARIABLES) || st.colonAfter) {
    return null;
  }
  if (doc.tokens[st.tokens[0]!]!.lower === "if") return null;
  return bodyIdx;
}

class CollapseIfRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const lines = doc.lines;
    const tokens = doc.tokens;
    let index = 0;
    while (index < lines.length) {
      const header = lines[index]!;
      const bodyIdx = singleBodyIndex(doc, index);
      if (bodyIdx === null) {
        index++;
        continue;
      }
      const body = lines[bodyIdx]!;
      const closerIdx = nextCodeLine(lines, bodyIdx);
      if (closerIdx === null || !isOnlyStatement(lines[closerIdx]!, StatementKind.END_IF)) {
        index++;
        continue;
      }
      const closer = lines[closerIdx]!;
      const newline = lineNewline(doc, closer, this.context.newline);
      const headerSt = header.statements[0]!;
      const head = doc.text.slice(
        tokens[headerSt.tokens[0]!]!.start,
        tokens[headerSt.tokens[headerSt.tokens.length - 1]!]!.end,
      );
      const bodySt = body.statements[0]!;
      const code = doc.text.slice(
        tokens[bodySt.tokens[0]!]!.start,
        tokens[bodySt.tokens[bodySt.tokens.length - 1]!]!.end,
      );
      const closerSlice = doc.text.slice(closer.start, closer.end);
      const end = closerSlice.endsWith(newline) ? closer.end - newline.length : closer.end;
      yield {
        start: header.start,
        end,
        replacement: `${doc.indentOf(header)}${head} ${code}`,
        message: "Write the one-statement If on one line.",
      };
      index = closerIdx + 1;
    }
  }
}

export const COLLAPSE_IF_RULE: RuleDescriptor = {
  code: "collapse-if",
  summary: "Write a one-statement If block on one line.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new CollapseIfRuleImpl(this, settings, context);
  },
};

function becomesLabel(doc: Document, line: LogicalLine, statement: Statement): boolean {
  const indices = statement.tokens;
  return (
    statement === line.statements[0] &&
    line.label === null &&
    indices.length === 2 &&
    doc.tokens[indices[1]!]!.kind === TokenKind.IDENTIFIER &&
    statement.colonAfter
  );
}

class CallKeywordRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const tokens = doc.tokens;
    for (const line of doc.lines) {
      if (line.kind !== LineKind.CODE) continue;
      let hasUnknown = false;
      for (let j = line.first; j < line.stop; j++) {
        if (tokens[j]!.kind === TokenKind.UNKNOWN) {
          hasUnknown = true;
          break;
        }
      }
      if (hasUnknown) continue;
      for (const statement of line.statements) {
        const indices = statement.tokens;
        if (!callsAName(tokens, indices)) continue;
        if (becomesLabel(doc, line, statement)) continue;
        const first = tokens[indices[0]!]!;
        yield {
          start: first.start,
          end: tokens[indices[1]!]!.start,
          replacement: "",
          message: "Drop Call.",
        };
        const rest = indices.slice(1);
        const opening = callArgumentParens(tokens, rest);
        if (opening === null) continue;
        const openToken = tokens[rest[opening]!]!;
        const closeToken = tokens[rest[rest.length - 1]!]!;
        const empty = opening === rest.length - 2;
        yield {
          start: tokens[rest[opening - 1]!]!.end,
          end: openToken.end,
          replacement: empty ? "" : " ",
          message: "Drop the parentheses Call needed around the arguments.",
        };
        yield {
          start: closeToken.start,
          end: closeToken.end,
          replacement: "",
          message: "Drop the parentheses Call needed around the arguments.",
        };
      }
    }
  }
}

export const CALL_KEYWORD_RULE: RuleDescriptor = {
  code: "call-keyword",
  summary: "Drop Call from procedure calls.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new CallKeywordRuleImpl(this, settings, context);
  },
};

function isLetAssignment(doc: Document, statement: Statement): boolean {
  const tokens = doc.tokens;
  const target = tokens[statement.tokens[1]!]!;
  if (
    target.kind !== TokenKind.IDENTIFIER &&
    target.kind !== TokenKind.BRACKETED &&
    target.lower !== "me"
  ) {
    return false;
  }
  let depth = 0;
  for (let i = 2; i < statement.tokens.length; i++) {
    const tok = tokens[statement.tokens[i]!]!;
    if (tok.kind === TokenKind.PUNCTUATION && (tok.text === "(" || tok.text === ")")) {
      depth += tok.text === "(" ? 1 : -1;
    } else if (depth === 0 && tok.kind === TokenKind.OPERATOR && tok.text === "=") {
      return true;
    }
  }
  return false;
}

class LetKeywordRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const tokens = doc.tokens;
    for (const line of doc.lines) {
      if (line.kind !== LineKind.CODE) continue;
      for (const statement of line.statements) {
        if (statement.tokens.length < 2) continue;
        const first = tokens[statement.tokens[0]!]!;
        if (
          first.kind === TokenKind.KEYWORD &&
          first.lower === "let" &&
          isLetAssignment(doc, statement)
        ) {
          const nxt = tokens[statement.tokens[1]!]!;
          yield {
            start: first.start,
            end: nxt.start,
            replacement: "",
            message: "Drop the optional Let.",
          };
        }
      }
    }
  }
}

export const LET_KEYWORD_RULE: RuleDescriptor = {
  code: "let-keyword",
  summary: "Drop the optional Let from assignments.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new LetKeywordRuleImpl(this, settings, context);
  },
};

class OptionExplicitRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    if (this.settings["apply"] !== "all-modules") return;
    const tokens = doc.tokens;
    let hasCode = false;
    let insertAt = 0;
    let foundInsertAnchor = false;
    for (const line of doc.lines) {
      if (line.kind === LineKind.CODE || line.kind === LineKind.DIRECTIVE) {
        hasCode = true;
      }
      if (line.kind === LineKind.CODE) {
        for (const st of line.statements) {
          if (st.kind === StatementKind.PROC_START) {
            if (!foundInsertAnchor) {
              insertAt = line.start;
              foundInsertAnchor = true;
            }
            break;
          }
          if (
            st.kind === StatementKind.OPTION &&
            st.tokens.length >= 2 &&
            tokens[st.tokens[0]!]!.lower === "option" &&
            tokens[st.tokens[1]!]!.lower === "explicit"
          ) {
            return;
          }
        }
        if (foundInsertAnchor) break;
        const firstSt = line.statements[0];
        if (firstSt && firstSt.kind === StatementKind.OPTION) {
          const lineEnd =
            line.stop > line.first && tokens[line.stop - 1]!.kind === TokenKind.NEWLINE
              ? tokens[line.stop - 1]!.end
              : line.end;
          insertAt = lineEnd;
          continue;
        }
        if (!foundInsertAnchor) {
          insertAt = line.start;
          foundInsertAnchor = true;
        }
      } else if (line.kind === LineKind.ATTRIBUTE && !foundInsertAnchor) {
        const lineEnd =
          line.stop > line.first && tokens[line.stop - 1]!.kind === TokenKind.NEWLINE
            ? tokens[line.stop - 1]!.end
            : line.end;
        insertAt = lineEnd;
      } else if (line.kind === LineKind.COMMENT && !foundInsertAnchor && line.comment !== null) {
        const commentText = tokens[line.comment]!.text;
        const body = commentText.startsWith("'") ? commentText.slice(1).trimStart() : "";
        if (body.startsWith("@")) {
          const lineEnd =
            line.stop > line.first && tokens[line.stop - 1]!.kind === TokenKind.NEWLINE
              ? tokens[line.stop - 1]!.end
              : line.end;
          insertAt = lineEnd;
        }
      }
    }
    if (!hasCode) return;
    const newline = this.context.newline;
    const needsLeadingNewline =
      insertAt > 0 && doc.text[insertAt - 1] !== "\n" && doc.text[insertAt - 1] !== "\r";
    yield {
      start: insertAt,
      end: insertAt,
      replacement: `${needsLeadingNewline ? newline : ""}Option Explicit${newline}`,
      message: "Insert Option Explicit at the top of the module.",
    };
  }
}

export const OPTION_EXPLICIT_RULE: RuleDescriptor = {
  code: "option-explicit",
  summary: "Require Option Explicit at the top of modules and insert it in new modules.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  // Already reported by the analyzer's built-in option-explicit-missing lint rule (#673).
  problemsEligible: false,
  options: [
    {
      name: "apply",
      kind: "choice",
      default: "new-modules",
      choices: ["new-modules", "all-modules"],
      doc: "new-modules inserts Option Explicit when creating new modules; all-modules also adds it during Format Document.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new OptionExplicitRuleImpl(this, settings, context);
  },
};

function isLeadingProcedureDeclLine(doc: Document, line: LogicalLine): boolean {
  if (line.kind !== LineKind.CODE || line.label !== null || line.statements.length !== 1) {
    return false;
  }
  const st = line.statements[0]!;
  if (st.kind !== StatementKind.VARIABLES || st.tokens.length === 0) return false;
  const head = doc.tokens[st.tokens[0]!]!.lower;
  return head === "dim" || head === "const" || head === "static";
}

function isHoistableDimLine(doc: Document, line: LogicalLine): boolean {
  if (line.kind !== LineKind.CODE || line.label !== null || line.statements.length !== 1) {
    return false;
  }
  const st = line.statements[0]!;
  if (st.kind !== StatementKind.VARIABLES || st.tokens.length === 0) return false;
  if (doc.tokens[st.tokens[0]!]!.lower !== "dim") return false;
  for (let j = line.first; j < line.stop; j++) {
    if (doc.tokens[j]!.kind === TokenKind.UNKNOWN) return false;
  }
  return true;
}

class DeclarationPlacementRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    if (this.settings["position"] !== "top" || !this.settings["hoist"]) return;
    const tokens = doc.tokens;
    const newline = this.context.newline;
    const suppressions = scanSuppressions(doc, this.context.knownCodes);
    const lines = doc.lines;

    let i = 0;
    while (i < lines.length) {
      const startLine = lines[i]!;
      const opensProc =
        startLine.kind === LineKind.CODE &&
        startLine.statements.some((s) => s.kind === StatementKind.PROC_START);
      if (!opensProc) {
        i++;
        continue;
      }

      let endIdx = i + 1;
      while (endIdx < lines.length) {
        const cur = lines[endIdx]!;
        if (
          cur.kind === LineKind.CODE &&
          cur.statements.some((s) => s.kind === StatementKind.PROC_END)
        ) {
          break;
        }
        endIdx++;
      }
      if (endIdx >= lines.length) break;

      const lineEndWithEol = (ln: LogicalLine): number =>
        ln.stop > ln.first && tokens[ln.stop - 1]!.kind === TokenKind.NEWLINE
          ? tokens[ln.stop - 1]!.end
          : ln.end;

      // Locate the end of the procedure's leading declaration block.
      let headerEndIdx = i;
      let cursor = i + 1;
      while (cursor < endIdx) {
        const ln = lines[cursor]!;
        if (ln.kind === LineKind.BLANK || ln.kind === LineKind.COMMENT) {
          cursor++;
          continue;
        }
        if (isLeadingProcedureDeclLine(doc, ln)) {
          headerEndIdx = cursor;
          cursor++;
          continue;
        }
        break;
      }

      const insertOffset = lineEndWithEol(lines[headerEndIdx]!);
      const bodyIndent =
        headerEndIdx > i
          ? doc.indentOf(lines[headerEndIdx]!)
          : this.context.indentText(this.context.indentWidth);

      const hoisted: LogicalLine[] = [];
      let condDepth = 0;
      for (let k = Math.max(headerEndIdx + 1, cursor); k < endIdx; k++) {
        const ln = lines[k]!;
        if (ln.kind === LineKind.DIRECTIVE) {
          for (const st of ln.statements) {
            if (st.kind === StatementKind.CC_IF) condDepth++;
            else if (st.kind === StatementKind.CC_END_IF && condDepth > 0) condDepth--;
          }
          continue;
        }
        if (condDepth !== 0) continue;
        if (!isHoistableDimLine(doc, ln)) continue;
        if (suppressions.suppresses("declaration-placement", ln.start, ln.end)) continue;
        hoisted.push(ln);
      }

      if (hoisted.length > 0) {
        const insertText = hoisted
          .map((ln) => {
            const raw = doc.text
              .slice(ln.start, ln.end)
              .replace(/^[ \t\u3000]+/, "")
              .replace(/[\r\n]+$/, "");
            return `${bodyIndent}${raw}${newline}`;
          })
          .join("");
        yield {
          start: insertOffset,
          end: insertOffset,
          replacement: insertText,
          message: "Move Dim declaration to the top of the procedure.",
        };
        for (const ln of hoisted) {
          yield {
            start: ln.start,
            end: lineEndWithEol(ln),
            replacement: "",
            message: "Move Dim declaration to the top of the procedure.",
          };
        }
      }

      i = endIdx + 1;
    }
  }
}

export const DECLARATION_PLACEMENT_RULE: RuleDescriptor = {
  code: "declaration-placement",
  summary:
    "Group Dim declarations at the top of procedures or place Quick Fix declarations above use.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: false,
  options: [
    {
      name: "position",
      kind: "choice",
      default: "top",
      choices: ["top", "aboveUsage"],
      doc: "top places declarations below existing declarations; aboveUsage places Quick Fix declarations directly above first use.",
    },
    {
      name: "hoist",
      kind: "boolean",
      default: false,
      doc: "Move mid-procedure Dim lines to the top of the procedure on Format Document (when position is top).",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new DeclarationPlacementRuleImpl(this, settings, context);
  },
};

function forLoopVariable(doc: Document, statement: Statement): string | null {
  const tokens = doc.tokens;
  const indices = statement.tokens;
  if (indices.length < 3) return null;
  const second = tokens[indices[1]!]!;
  if (second.kind === TokenKind.KEYWORD && second.lower === "each") {
    if (indices.length < 4) return null;
    const varTok = tokens[indices[2]!]!;
    return varTok.kind === TokenKind.IDENTIFIER || varTok.kind === TokenKind.BRACKETED
      ? varTok.text
      : null;
  }
  return second.kind === TokenKind.IDENTIFIER || second.kind === TokenKind.BRACKETED
    ? second.text
    : null;
}

class NextVariableRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const style = this.settings["style"] === "explicit" ? "explicit" : "omit";
    const tokens = doc.tokens;
    const stack: (string | null)[] = [];
    let condDepth = 0;
    let condTainted = false;

    for (const line of doc.lines) {
      if (line.kind === LineKind.DIRECTIVE) {
        for (const st of line.statements) {
          if (st.kind === StatementKind.CC_IF) condDepth++;
          else if (st.kind === StatementKind.CC_END_IF && condDepth > 0) condDepth--;
        }
        continue;
      }
      if (line.kind !== LineKind.CODE) continue;
      for (const st of line.statements) {
        if (st.kind === StatementKind.PROC_START) {
          stack.length = 0;
          condTainted = false;
        } else if (st.kind === StatementKind.PROC_END) {
          stack.length = 0;
          condTainted = false;
        } else if (st.kind === StatementKind.FOR) {
          if (condDepth > 0) condTainted = true;
          stack.push(forLoopVariable(doc, st));
        } else if (st.kind === StatementKind.NEXT) {
          if (condDepth > 0) condTainted = true;
          let commaCount = 0;
          for (let k = 1; k < st.tokens.length; k++) {
            const t = tokens[st.tokens[k]!]!;
            if (t.kind === TokenKind.PUNCTUATION && t.text === ",") commaCount++;
          }
          if (commaCount > 0) {
            for (let p = 0; p < commaCount + 1 && stack.length > 0; p++) {
              stack.pop();
            }
            continue;
          }
          const loopVar = stack.length > 0 ? stack.pop()! : null;
          const nextTok = tokens[st.tokens[0]!]!;
          if (style === "omit") {
            if (st.tokens.length >= 2) {
              const lastTok = tokens[st.tokens[st.tokens.length - 1]!]!;
              yield {
                start: nextTok.end,
                end: lastTok.end,
                replacement: "",
                message: "Omit the loop variable on Next.",
              };
            }
          } else if (st.tokens.length === 1 && loopVar !== null && !condTainted) {
            yield {
              start: nextTok.end,
              end: nextTok.end,
              replacement: ` ${loopVar}`,
              message: `Include the loop variable '${loopVar}' on Next.`,
            };
          }
        }
      }
    }
  }
}

export const NEXT_VARIABLE_RULE: RuleDescriptor = {
  code: "next-variable",
  summary: "Omit or include the loop variable on Next statements and Smart Enter.",
  category: "statements",
  defaultEnabled: false,
  fixable: true,
  vbeCanonical: false,
  lineCommitSafe: true,
  options: [
    {
      name: "style",
      kind: "choice",
      default: "omit",
      choices: ["omit", "explicit"],
      doc: "omit writes bare Next; explicit writes Next <var> matching the enclosing For loop.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new NextVariableRuleImpl(this, settings, context);
  },
};
