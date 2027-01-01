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
const FOR_OPENER_RE = /^for[ \t]+(?:each[ \t]+[\p{L}_]|[\p{L}_][\p{L}\p{M}\p{N}_]*[ \t]*=)/iu;
const NEXT_CLOSER_RE = /^next(?![\p{L}\p{M}\p{N}_])/iu;
const DO_OPENER_RE = /^do(?![\p{L}\p{M}\p{N}_])/iu;
const LOOP_CLOSER_RE = /^loop(?![\p{L}\p{M}\p{N}_])/iu;
const WHILE_OPENER_RE = /^while(?![\p{L}\p{M}\p{N}_])/iu;
const WEND_CLOSER_RE = /^wend(?![\p{L}\p{M}\p{N}_])/iu;
const BLOCK_IF_OPENER_RE =
  /^if(?![\p{L}\p{M}\p{N}_]).*(?<![.!])(?<![\p{L}\p{M}\p{N}_])then[ \t]*$/iu;
const END_IF_CLOSER_RE = /^end[ \t]*if(?![\p{L}\p{M}\p{N}_])/iu;
const PROC_BOUNDARY_RE =
  /^(?:(?:(?:public|private|friend|global|static)[ \t]+)*(?:sub|function|property[ \t]+(?:get|let|set))|end[ \t]+(?:sub|function|property))(?![\p{L}\p{M}\p{N}_])/iu;

export type AutoOutdentKeyword =
  "case" | "endSelect" | "next" | "loop" | "wend" | "else" | "elseIf" | "endIf";

export interface DetectedAutoOutdentKeyword {
  readonly keyword: AutoOutdentKeyword;
  /** 1-based column immediately after the keyword token (and before any trailing space/expr). */
  readonly keywordEndColumn: number;
  /** Whether the keyword requires a trailing horizontal space in `decreaseIndentPattern`. */
  readonly requiresTrailingSpace: boolean;
}

const AUTO_OUTDENT_PATTERNS: readonly {
  readonly keyword: AutoOutdentKeyword;
  readonly re: RegExp;
  readonly requiresTrailingSpace: boolean;
}[] = [
  { keyword: "case", re: /^case(?=[ \t])/iu, requiresTrailingSpace: true },
  {
    keyword: "endSelect",
    re: /^end[ \t]+select(?![\p{L}\p{M}\p{N}_])/iu,
    requiresTrailingSpace: false,
  },
  { keyword: "elseIf", re: /^elseif(?=[ \t])/iu, requiresTrailingSpace: true },
  { keyword: "else", re: /^else(?![\p{L}\p{M}\p{N}_])/iu, requiresTrailingSpace: false },
  { keyword: "endIf", re: /^endif(?![\p{L}\p{M}\p{N}_])/iu, requiresTrailingSpace: false },
  { keyword: "next", re: /^next(?![\p{L}\p{M}\p{N}_])/iu, requiresTrailingSpace: false },
  { keyword: "loop", re: /^loop(?![\p{L}\p{M}\p{N}_])/iu, requiresTrailingSpace: false },
  { keyword: "wend", re: /^wend(?![\p{L}\p{M}\p{N}_])/iu, requiresTrailingSpace: false },
];

const KEYWORD_CONTINUATION_PATTERNS: Readonly<Record<AutoOutdentKeyword, RegExp | null>> = {
  case: /^case[\p{L}\p{M}\p{N}_]/iu,
  endSelect: null,
  next: /^next[\p{L}\p{M}\p{N}_]/iu,
  loop: /^loop[\p{L}\p{M}\p{N}_]/iu,
  wend: /^wend[\p{L}\p{M}\p{N}_]/iu,
  else: /^else[\p{L}\p{M}\p{N}_]/iu,
  elseIf: /^elseif[\p{L}\p{M}\p{N}_]/iu,
  endIf: /^endif[\p{L}\p{M}\p{N}_]/iu,
};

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
 * True when `lineText` begins with an identifier that continues `keyword` (such as `nextItem`,
 * `loopCount`, `wendy`, `elseValue`, `elseIfCount`, `endIfCount`, `caseCount`, or Unicode
 * identifiers like `case数` / `next数`), indicating a variable name rather than a block keyword (#667).
 */
export function isKeywordIdentifierContinuation(
  lineText: string,
  keyword: AutoOutdentKeyword,
): boolean {
  const re = KEYWORD_CONTINUATION_PATTERNS[keyword];
  if (!re) {
    return false;
  }
  const body = lineText.replace(/^[ \t]*(?:\d+[ \t]+)?/, "");
  return re.test(body);
}

/**
 * Detects whether `lineText` currently starts with one of the VBA block keywords that can trigger
 * eager auto-outdenting while typing (`Case `, `End Select`, `Next`, `Loop`, `Wend`, `Else`,
 * `ElseIf `, `EndIf`) (#667).
 */
export function detectAutoOutdentKeyword(lineText: string): DetectedAutoOutdentKeyword | null {
  const prefixMatch = /^[ \t]*(?:\d+[ \t]+)?/.exec(lineText);
  const prefixLen = prefixMatch?.[0].length ?? 0;
  const body = lineText.slice(prefixLen);
  for (const entry of AUTO_OUTDENT_PATTERNS) {
    const match = entry.re.exec(body);
    if (match) {
      return {
        keyword: entry.keyword,
        keywordEndColumn: prefixLen + match[0].length + 1,
        requiresTrailingSpace: entry.requiresTrailingSpace,
      };
    }
  }
  return null;
}

/**
 * Whether a single-line edit touched the detected auto-outdent keyword itself (typing its
 * characters, typing the space right after `Case`/`ElseIf`, accepting a completion, or Monaco's
 * auto-indent rewriting the line) rather than manually adjusting leading whitespace or editing
 * expressions later on the line (#667).
 */
export function editTouchesAutoOutdentKeyword(
  changeStartColumn: number,
  changeText: string,
  detected: DetectedAutoOutdentKeyword,
): boolean {
  if (/[\r\n]/.test(changeText)) {
    return false;
  }
  if (changeText.trim().length > 0) {
    return changeStartColumn <= detected.keywordEndColumn;
  }
  // Typing the space right after `Case` or `ElseIf` (`case|` -> `case |`) completes the keyword
  // even when Monaco did not emit an auto-indent rewrite of the line prefix.
  if (
    detected.requiresTrailingSpace &&
    (changeText === " " || changeText === "\t") &&
    changeStartColumn === detected.keywordEndColumn
  ) {
    return true;
  }
  return false;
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

function resolveBlockStepIndent(
  lines: readonly string[],
  openerLineIndex: number,
  openerIndent: string,
  fallbackUnit: string,
  targetLineIndex: number,
): string {
  if (openerIndent.length > 0 && /^\t+$/.test(openerIndent)) {
    return "\t";
  }
  if (openerIndent.length === 0) {
    for (let i = openerLineIndex + 1; i < targetLineIndex; i += 1) {
      const ws = /^[ \t]+/.exec(lines[i] ?? "")?.[0] ?? "";
      if (ws.length > 0) {
        return /^\t+$/.test(ws) ? "\t" : fallbackUnit;
      }
    }
  }
  return fallbackUnit;
}

function countNextClosers(nextStmt: string): number {
  const rest = nextStmt.slice(4).trim();
  if (rest.length === 0) {
    return 1;
  }
  let count = 1;
  let depth = 0;
  for (let i = 0; i < rest.length; i += 1) {
    const ch = rest[i];
    if (ch === "(") {
      depth += 1;
    } else if (ch === ")" && depth > 0) {
      depth -= 1;
    } else if (ch === "," && depth === 0) {
      count += 1;
    }
  }
  return count;
}

type StructuralBlockKind = "select" | "for" | "do" | "while" | "if";

interface OpenBlockEntry {
  readonly lineIndex: number;
  readonly branch: ConditionalArm[];
}

interface ClosedBlockEntry {
  readonly openerBranch: readonly ConditionalArm[];
  readonly seenArms: ConditionalArm[][];
}

function keywordToBlockKind(keyword: AutoOutdentKeyword): StructuralBlockKind {
  switch (keyword) {
    case "case":
    case "endSelect":
      return "select";
    case "next":
      return "for";
    case "loop":
      return "do";
    case "wend":
      return "while";
    case "else":
    case "elseIf":
    case "endIf":
      return "if";
  }
}

function scanOpenEnclosingBlock(
  stripped: readonly string[],
  lineIndex: number,
  targetKind: StructuralBlockKind,
): OpenBlockEntry | null {
  const logical = buildLogicalStrippedLines(stripped, lineIndex);
  const openBlocks: OpenBlockEntry[] = [];
  const closedBlocks: ClosedBlockEntry[] = [];
  const activeArms: ConditionalArm[] = [];
  let nextChain = 0;

  const pushOpener = (startLine: number): void => {
    const branch = snapshotArms(activeArms);
    const top = openBlocks[openBlocks.length - 1];
    if (top && armsDiverge(top.branch, branch)) {
      openBlocks[openBlocks.length - 1] = {
        lineIndex: startLine,
        branch: commonBranchPrefix(top.branch, branch),
      };
    } else {
      openBlocks.push({ lineIndex: startLine, branch });
    }
  };

  const popCloser = (): void => {
    const branch = snapshotArms(activeArms);
    let alreadyClosedBySiblingArm = false;
    if (branch.length > 0) {
      for (const entry of closedBlocks) {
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
    if (!alreadyClosedBySiblingArm && openBlocks.length > 0) {
      const popped = openBlocks.pop()!;
      if (branch.length > 0 && !armsDiverge(popped.branch, branch)) {
        closedBlocks.push({ openerBranch: popped.branch, seenArms: [branch] });
      }
    }
  };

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
          for (let c = closedBlocks.length - 1; c >= 0; c -= 1) {
            const touches = closedBlocks[c]!.seenArms.some((al) =>
              al.some((a) => a.chain === popped.chain),
            );
            const stillNested =
              activeArms.length > 0 &&
              closedBlocks[c]!.seenArms.some((al) =>
                al.some((a) => activeArms.some((live) => live.chain === a.chain)),
              );
            if (touches && !stillNested) {
              closedBlocks.splice(c, 1);
            }
          }
        }
      }
      continue;
    }

    // Strings and comments are already blanked by `lexerStrippedLines`; split on `:` (not `:=`).
    const statements = row.split(/:(?!=)/);
    for (let sIdx = 0; sIdx < statements.length; sIdx += 1) {
      const rawStmt = statements[sIdx]!;
      const isLastStatementOnLine = sIdx === statements.length - 1;
      for (const stmt of peelStatementPrefixes(rawStmt)) {
        if (PROC_BOUNDARY_RE.test(stmt)) {
          openBlocks.length = 0;
          closedBlocks.length = 0;
        } else if (targetKind === "select") {
          if (SELECT_CASE_RE.test(stmt)) {
            pushOpener(ll.startLine);
          } else if (END_SELECT_RE.test(stmt)) {
            popCloser();
          }
        } else if (targetKind === "for") {
          if (FOR_OPENER_RE.test(stmt)) {
            pushOpener(ll.startLine);
          } else if (NEXT_CLOSER_RE.test(stmt)) {
            const closeCount = countNextClosers(stmt);
            for (let k = 0; k < closeCount; k += 1) {
              popCloser();
            }
          }
        } else if (targetKind === "do") {
          if (DO_OPENER_RE.test(stmt)) {
            pushOpener(ll.startLine);
          } else if (LOOP_CLOSER_RE.test(stmt)) {
            popCloser();
          }
        } else if (targetKind === "while") {
          if (WHILE_OPENER_RE.test(stmt)) {
            pushOpener(ll.startLine);
          } else if (WEND_CLOSER_RE.test(stmt)) {
            popCloser();
          }
        } else if (targetKind === "if") {
          // A multi-line block `If` only opens when `Then` ends the logical line (no trailing
          // `: stmt` after `Then`, which is a single-line `If ... Then: stmt`).
          if (isLastStatementOnLine && BLOCK_IF_OPENER_RE.test(stmt)) {
            pushOpener(ll.startLine);
          } else if (END_IF_CLOSER_RE.test(stmt)) {
            popCloser();
          }
        }
      }
    }
  }

  return openBlocks[openBlocks.length - 1] ?? null;
}

/**
 * True when `lineIndex` sits inside an open enclosing VBA block matching `keyword` within the
 * current procedure (handling comments, strings, continuations, single-line blocks, and `#If`
 * conditional branches) (#667).
 */
export function hasEnclosingBlockForKeyword(
  lines: readonly string[],
  lineIndex: number,
  keyword: AutoOutdentKeyword,
): boolean {
  if (lineIndex < 0 || lineIndex >= lines.length) {
    return false;
  }
  const stripped = lexerStrippedLines(lines.slice(0, lineIndex + 1).join("\n"));
  return scanOpenEnclosingBlock(stripped, lineIndex, keywordToBlockKind(keyword)) !== null;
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

  const enclosing = scanOpenEnclosingBlock(stripped, lineIndex, "select");
  if (!enclosing) {
    return null;
  }

  const selectIndent = /^[ \t]*/.exec(lines[enclosing.lineIndex] ?? "")?.[0] ?? "";
  const effectiveUnit = resolveBlockStepIndent(
    lines,
    enclosing.lineIndex,
    selectIndent,
    indentUnit,
    lineIndex,
  );
  const expectedIndent =
    kind === "case" && indentCaseArms ? `${selectIndent}${effectiveUnit}` : selectIndent;
  return {
    kind,
    expectedIndent,
    selectLineIndex: enclosing.lineIndex,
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
