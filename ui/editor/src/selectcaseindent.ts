/*
 * Pure, Monaco-free indentation helper for VBA `Select Case` / `Case` / `End Select` blocks (#652).
 *
 * Monaco's static two-line `indentationRules` (`increaseIndentPattern` / `decreaseIndentPattern`)
 * only represents a single indent step per block. When Code Style's `indent.case` option is enabled
 * (`Case` arms indented one level inside `Select Case` and their bodies one level deeper), static
 * rules cannot both keep the first `Case` indented under `Select Case` AND outdent subsequent
 * `Case` arms from a preceding arm's body AND align `End Select` two levels back to `Select Case`.
 *
 * This module derives the exact target indent structurally from the enclosing `Select Case` opener
 * and the active Code Style configuration.
 */

import { lexerStrippedLines } from "xlide-spec/analyzer/lexer/strippedLines";
import { resolveCodeStyleSettings, type CodeStyleConfig } from "./codestyle/config.js";

const CASE_CLAUSE_RE = /^case(?![\p{L}\p{M}\p{N}_])/iu;
const CASE_IDENT_CONTINUATION_RE = /^case[\p{L}\p{M}\p{N}_]/iu;
const SELECT_CASE_RE = /^select[ \t]+case(?![\p{L}\p{M}\p{N}_])/iu;
const END_SELECT_RE = /^end[ \t]+select(?![\p{L}\p{M}\p{N}_])/iu;
const PROC_BOUNDARY_RE =
  /^(?:(?:(?:public|private|friend|global|static)[ \t]+)*(?:sub|function|property[ \t]+(?:get|let|set))|end[ \t]+(?:sub|function|property))(?![\p{L}\p{M}\p{N}_])/iu;

export interface SelectCaseIndentResolution {
  /** Whether the target line begins a `Case` arm or closes with `End Select`. */
  readonly kind: "case" | "endSelect";
  /** Expected leading whitespace for the line, based on its enclosing `Select Case`. */
  readonly expectedIndent: string;
  /** 0-based line index of the enclosing `Select Case` opener. */
  readonly selectLineIndex: number;
  /** 1-based end column (exclusive) of the leading `Case` or `End Select` keyword. */
  readonly keywordEndColumn: number;
}

/**
 * Whether the active Code Style configuration indents `Case` arms one level inside `Select Case`
 * (`indent` rule enabled with `case: true`).
 */
export function shouldIndentCaseArms(config: CodeStyleConfig): boolean {
  const resolved = resolveCodeStyleSettings(config);
  const indentRule = resolved.rules["indent"];
  return Boolean(indentRule && indentRule["case"] === true);
}

/**
 * True when `lineText` starts with an identifier whose prefix is `case` (such as `caseCount`),
 * indicating the developer kept typing an identifier after `case` rather than a `Case` clause.
 */
export function isCaseIdentifierContinuation(lineText: string): boolean {
  return CASE_IDENT_CONTINUATION_RE.test(lineText.trimStart());
}

/**
 * Adapts the engine's `Select Case` block snippet to match Code Style's `indent.case` setting so
 * accepting the block snippet produces the same `Case` arm indentation as typing or formatting (#652).
 */
export function alignSelectCaseSnippetToCodeStyle(
  insertText: string,
  indentCaseArms: boolean,
): string {
  if (indentCaseArms || !/^Select Case \$\{1:/i.test(insertText)) {
    return insertText;
  }
  return insertText
    .replace(/^(\t| {1,8})(Case \$\{2:[^\r\n]*)$/m, "$2")
    .replace(/^(\t| {4})\1(\$0)$/m, "$1$2");
}

interface StrippedLogicalLine {
  readonly startLine: number;
  readonly text: string;
}

interface ConditionalArm {
  readonly chain: number;
  arm: number;
}

function armsDiverge(a: readonly ConditionalArm[], b: readonly ConditionalArm[]): boolean {
  for (const outer of a) {
    for (const inner of b) {
      if (outer.chain === inner.chain) {
        return outer.arm !== inner.arm;
      }
    }
  }
  return false;
}

function commonBranchPrefix(
  a: readonly ConditionalArm[],
  b: readonly ConditionalArm[],
): ConditionalArm[] {
  const shared: ConditionalArm[] = [];
  const len = Math.min(a.length, b.length);
  for (let i = 0; i < len; i += 1) {
    if (a[i]!.chain !== b[i]!.chain || a[i]!.arm !== b[i]!.arm) {
      break;
    }
    shared.push({ chain: a[i]!.chain, arm: a[i]!.arm });
  }
  return shared;
}

function snapshotArms(arms: readonly ConditionalArm[]): ConditionalArm[] {
  return arms.map((a) => ({ chain: a.chain, arm: a.arm }));
}

function buildLogicalStrippedLines(
  stripped: readonly string[],
  endExclusive: number,
): StrippedLogicalLine[] {
  const out: StrippedLogicalLine[] = [];
  let i = 0;
  while (i < endExclusive) {
    const startLine = i;
    let combined = stripped[i] ?? "";
    while (i + 1 < endExclusive && /(?:^|[ \t])_[ \t]*$/.test(combined)) {
      combined = combined.replace(/_[ \t]*$/, " ") + (stripped[i + 1] ?? "");
      i += 1;
    }
    out.push({ startLine, text: combined });
    i += 1;
  }
  return out;
}

function peelStatementPrefixes(rawStmt: string): string[] {
  const stmt = rawStmt
    .trim()
    .replace(/^\d+[ \t]+/, "")
    .trim();
  if (stmt.length === 0) {
    return [];
  }
  if (
    /^(?:if|elseif)(?![\p{L}\p{M}\p{N}_])/iu.test(stmt) &&
    !/(?<![.!])\bthen[ \t]*$/i.test(stmt)
  ) {
    const branches = stmt.split(/(?<![.!])\b(?:then|else)\b/i);
    if (branches.length > 1) {
      return branches.slice(1).flatMap((b) => peelStatementPrefixes(b));
    }
  }
  if (/^else(?![\p{L}\p{M}\p{N}_])/iu.test(stmt)) {
    const rest = stmt.slice(4).trim();
    return rest.length > 0 ? peelStatementPrefixes(rest) : [];
  }
  return [stmt];
}

/**
 * Resolves the structural indentation for a `Case` or `End Select` line from its enclosing
 * `Select Case` opener within the same procedure, or returns `null` if the line is neither or has
 * no enclosing `Select Case`.
 */
export function resolveSelectCaseLineIndent(
  lines: readonly string[],
  lineIndex: number,
  indentUnit: string,
  indentCaseArms: boolean,
): SelectCaseIndentResolution | null {
  if (lineIndex < 0 || lineIndex >= lines.length) {
    return null;
  }

  const rawTarget = lines[lineIndex] ?? "";
  const leadingWs = /^[ \t]*/.exec(rawTarget)?.[0] ?? "";
  // Lex up through the target line so multi-line continued comments (`' note _`) and strings above
  // are accurately blanked without scanning the rest of the module below the caret.
  const stripped = lexerStrippedLines(lines.slice(0, lineIndex + 1).join("\n"));
  const targetStripped = (stripped[lineIndex] ?? "")
    .trim()
    .replace(/^\d+[ \t]+/, "")
    .trim();
  const targetLeadWsLen =
    (stripped[lineIndex] ?? "").length -
    (stripped[lineIndex] ?? "").replace(/^[ \t]*(?:\d+[ \t]+)?/, "").length;

  let kind: "case" | "endSelect";
  let keywordLen: number;
  const caseMatch = CASE_CLAUSE_RE.exec(targetStripped);
  if (caseMatch) {
    kind = "case";
    keywordLen = caseMatch[0].length;
  } else {
    const endMatch = END_SELECT_RE.exec(targetStripped);
    if (!endMatch) {
      return null;
    }
    kind = "endSelect";
    keywordLen = endMatch[0].length;
  }

  const logical = buildLogicalStrippedLines(stripped, lineIndex);
  const openSelects: { selectLineIndex: number; branch: ConditionalArm[] }[] = [];
  const closedSelects: {
    openerBranch: readonly ConditionalArm[];
    seenArms: ConditionalArm[][];
  }[] = [];
  const activeArms: ConditionalArm[] = [];
  let nextChain = 0;

  for (const ll of logical) {
    const row = ll.text.trim();
    if (row.length === 0) {
      continue;
    }

    if (row.startsWith("#")) {
      if (/^#[ \t]*if(?![\p{L}\p{M}\p{N}_])/iu.test(row)) {
        activeArms.push({ chain: nextChain++, arm: 0 });
      } else if (/^#[ \t]*(?:elseif|else)(?![\p{L}\p{M}\p{N}_])/iu.test(row)) {
        const cur = activeArms[activeArms.length - 1];
        if (cur) {
          cur.arm += 1;
        }
      } else if (/^#[ \t]*end[ \t]*if(?![\p{L}\p{M}\p{N}_])/iu.test(row)) {
        const popped = activeArms.pop();
        if (popped) {
          for (let c = closedSelects.length - 1; c >= 0; c -= 1) {
            const touches = closedSelects[c]!.seenArms.some((al) =>
              al.some((a) => a.chain === popped.chain),
            );
            const stillNested =
              activeArms.length > 0 &&
              closedSelects[c]!.seenArms.some((al) =>
                al.some((a) => activeArms.some((live) => live.chain === a.chain)),
              );
            if (touches && !stillNested) {
              closedSelects.splice(c, 1);
            }
          }
        }
      }
      continue;
    }

    // Strings and comments are already blanked by `lexerStrippedLines`; split on `:` (not `:=`).
    const statements = row.split(/:(?!=)/);
    for (const rawStmt of statements) {
      for (const stmt of peelStatementPrefixes(rawStmt)) {
        if (PROC_BOUNDARY_RE.test(stmt)) {
          openSelects.length = 0;
          closedSelects.length = 0;
        } else if (SELECT_CASE_RE.test(stmt)) {
          const branch = snapshotArms(activeArms);
          const top = openSelects[openSelects.length - 1];
          if (top && armsDiverge(top.branch, branch)) {
            openSelects[openSelects.length - 1] = {
              selectLineIndex: ll.startLine,
              branch: commonBranchPrefix(top.branch, branch),
            };
          } else {
            openSelects.push({ selectLineIndex: ll.startLine, branch });
          }
        } else if (END_SELECT_RE.test(stmt)) {
          const branch = snapshotArms(activeArms);
          let alreadyClosedBySiblingArm = false;
          if (branch.length > 0) {
            for (const entry of closedSelects) {
              if (
                !armsDiverge(entry.openerBranch, branch) &&
                entry.seenArms.every((prev) => armsDiverge(prev, branch))
              ) {
                entry.seenArms.push(branch);
                alreadyClosedBySiblingArm = true;
                break;
              }
            }
          }
          if (!alreadyClosedBySiblingArm && openSelects.length > 0) {
            const popped = openSelects.pop()!;
            if (branch.length > 0 && !armsDiverge(popped.branch, branch)) {
              closedSelects.push({ openerBranch: popped.branch, seenArms: [branch] });
            }
          }
        }
      }
    }
  }

  const enclosing = openSelects[openSelects.length - 1];
  if (!enclosing) {
    return null;
  }

  const selectIndent = /^[ \t]*/.exec(lines[enclosing.selectLineIndex] ?? "")?.[0] ?? "";
  const expectedIndent =
    kind === "case" && indentCaseArms ? `${selectIndent}${indentUnit}` : selectIndent;
  return {
    kind,
    expectedIndent,
    selectLineIndex: enclosing.selectLineIndex,
    keywordEndColumn: Math.max(leadingWs.length, targetLeadWsLen) + keywordLen + 1,
  };
}

/**
 * Whether a single-line edit on `lineText` touched the leading `Case` or `End Select` keyword
 * itself (typing its characters, accepting a completion, or auto-indent rewriting the line) rather
 * than manually adjusting whitespace (`Tab`/`Shift+Tab`/`Backspace`) or editing expressions later
 * on the line.
 */
export function editTouchesSelectCaseKeyword(
  changeStartColumn: number,
  changeText: string,
  resolution: SelectCaseIndentResolution,
): boolean {
  if (changeText.trim().length === 0 || /[\r\n]/.test(changeText)) {
    return false;
  }
  return changeStartColumn <= resolution.keywordEndColumn;
}
