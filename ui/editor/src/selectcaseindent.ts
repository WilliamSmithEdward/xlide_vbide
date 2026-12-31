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
  const targetStripped = (stripped[lineIndex] ?? "").trim();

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

  let nestedSelectDepth = 0;
  for (let at = lineIndex - 1; at >= 0; at -= 1) {
    const row = (stripped[at] ?? "").trim();
    if (row.length === 0) {
      continue;
    }

    // Strings and comments are already blanked by `lexerStrippedLines`; split on `:` (not `:=`).
    const statements = row.split(/:(?!=)/);
    for (let s = statements.length - 1; s >= 0; s -= 1) {
      const stmt = statements[s]!.trim();
      if (stmt.length === 0) {
        continue;
      }
      if (END_SELECT_RE.test(stmt)) {
        nestedSelectDepth += 1;
      } else if (SELECT_CASE_RE.test(stmt)) {
        if (nestedSelectDepth > 0) {
          nestedSelectDepth -= 1;
        } else {
          const selectIndent = /^[ \t]*/.exec(lines[at] ?? "")?.[0] ?? "";
          const expectedIndent =
            kind === "case" && indentCaseArms ? `${selectIndent}${indentUnit}` : selectIndent;
          return {
            kind,
            expectedIndent,
            selectLineIndex: at,
            keywordEndColumn: leadingWs.length + keywordLen + 1,
          };
        }
      } else if (PROC_BOUNDARY_RE.test(stmt)) {
        return null;
      }
    }
  }

  return null;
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
