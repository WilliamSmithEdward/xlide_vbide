import { lexerStrippedLines } from "xlide-spec/analyzer/lexer/strippedLines";
import {
  resolveLoopIteratorSyncEdit,
  type VbaLoopIteratorSyncEdit,
  type VbaSmartBlockInsertion,
  type VbaSmartBlockOpener,
} from "xlide-spec/vbaSmartEnter";

/** Lines that open a `For` / `For Each` loop, checked before scanning the whole document (#574). */
const FOR_LOOP_OPENER_LINE = /^[ \t\u3000]*For(?![\p{L}\p{M}\p{N}_])/iu;

/**
 * Returns true when `line` starts with a `For` / `For Each` loop opener (never a `Next` closer or
 * an identifier that merely starts with `For`, such as `FormatValue`).
 */
export function isForLoopOpenerLine(line: string): boolean {
  return FOR_LOOP_OPENER_LINE.test(line);
}

/**
 * One-way `For` -> `Next` loop iterator sync (#574).
 *
 * Editing the iterator on a `For` / `For Each` header keeps a matching explicit `Next <var>`
 * closer in sync (and leaves a bare `Next` untouched). Editing or deleting the variable name on
 * `Next <var>` never rewrites the `For` / `For Each` opener.
 */
export function resolveForLoopIteratorSyncEdit(
  source: string,
  offset: number,
): VbaLoopIteratorSyncEdit | undefined {
  const safeOffset = Math.max(0, Math.min(offset, source.length));
  const prevNl = safeOffset > 0 ? source.lastIndexOf("\n", safeOffset - 1) : -1;
  const lineStart = prevNl === -1 ? 0 : prevNl + 1;
  const nextNl = source.indexOf("\n", safeOffset);
  const lineEnd =
    nextNl === -1
      ? source.length
      : nextNl > lineStart && source[nextNl - 1] === "\r"
        ? nextNl - 1
        : nextNl;
  const lineText = source.slice(lineStart, lineEnd);
  if (!isForLoopOpenerLine(lineText)) {
    return undefined;
  }

  const edit = resolveLoopIteratorSyncEdit(source, safeOffset);
  if (!edit || edit.span.start <= lineEnd) {
    return undefined;
  }
  return edit;
}

/**
 * Optionally strips the loop iterator variable from an auto-inserted `Next <var>` closer (#472).
 */
export function applyNextVariableOption(
  opener: VbaSmartBlockOpener,
  omitNextVariable: boolean,
): VbaSmartBlockOpener {
  if (omitNextVariable && /^next\s+\S/i.test(opener.endKeyword)) {
    return { ...opener, endKeyword: "Next" };
  }
  return opener;
}

/**
 * Returns true when a comment- and string-stripped VBA line is a standalone `On Error Resume Next`.
 */
export function isOnErrorResumeNextLine(strippedLine: string): boolean {
  return /^on\s+error\s+resume\s+next$/i.test(strippedLine.trim());
}

/**
 * Returns true when a matching `On Error GoTo 0` already appears below `openerIndex` in the same
 * procedure before any subsequent `On Error Resume Next`.
 */
export function isOnErrorGoto0Ahead(
  strippedLines: readonly string[],
  openerIndex: number,
): boolean {
  for (let i = openerIndex + 1; i < strippedLines.length; i++) {
    const trimmed = strippedLines[i]!.trim();
    if (trimmed.length === 0) {
      continue;
    }
    if (/^end\s+(?:sub|function|property)\b/i.test(trimmed)) {
      return false;
    }
    if (
      /^(?:(?:public|private|friend)\s+)?(?:static\s+)?(?:sub|function|property\s+(?:get|let|set))\b/i.test(
        trimmed,
      )
    ) {
      return false;
    }
    if (/^on\s+error\s+goto\s+0(?:\s*$|\s*:)/i.test(trimmed)) {
      return true;
    }
    if (/^on\s+error\s+resume\s+next\b/i.test(trimmed)) {
      return false;
    }
  }
  return false;
}

/**
 * Builds the Smart Enter insertion for `On Error Resume Next`: one blank editable line at the same
 * indentation followed by `On Error GoTo 0`.
 */
export function buildOnErrorGoto0Insertion(
  openerLine: string,
  eol: string,
): { replacementText: string; bodyText: string; bodyLineOffset: number } {
  const indent = /^[ \t]*/.exec(openerLine)?.[0] ?? "";
  return {
    replacementText: `${indent}${eol}${indent}On Error GoTo 0`,
    bodyText: indent,
    bodyLineOffset: 0,
  };
}

/**
 * Keeps empty padding lines inside a "comfy" Smart Enter block indented to the body indentation
 * so navigating up/down inside the block does not strand the caret at column 1 (#524).
 */
export function indentComfyPaddingLines(
  insertion: VbaSmartBlockInsertion,
  eol: string,
): VbaSmartBlockInsertion {
  const bodyIndent = /^[ \t]*/.exec(insertion.bodyText)?.[0] ?? "";
  if (bodyIndent.length === 0 || insertion.bodyLineOffset <= 0) {
    return insertion;
  }
  const lines = insertion.replacementText.split(eol);
  let changed = false;
  for (let i = 0; i < lines.length; i++) {
    if (lines[i] === "") {
      lines[i] = bodyIndent;
      changed = true;
    }
  }
  return changed ? { ...insertion, replacementText: lines.join(eol) } : insertion;
}

/**
 * Indents interior empty padding lines inside a multi-line completion snippet so they match the
 * surrounding block's indentation, consistent with Smart Enter (#524, #537).
 *
 * Monaco's `SnippetSession.adjustWhitespace` prepends the active line's leading whitespace to
 * every snippet line after line 0, so each interior blank line only needs its snippet-relative
 * block indent (for example `"    "` inside `If ... Then\n\n    $0\n\nEnd If` or
 * `Sub ...\n\n    $0\n\nEnd Sub`).
 */
export function indentSnippetBlankLines(insertText: string): string {
  if (!insertText.includes("\n")) {
    return insertText;
  }
  const eol = insertText.includes("\r\n") ? "\r\n" : "\n";
  const lines = insertText.split(eol);
  if (lines.length < 3) {
    return insertText;
  }

  const indentOf = (line: string): string => /^[ \t]*/.exec(line)?.[0] ?? "";
  let changed = false;

  for (let i = 1; i < lines.length - 1; i++) {
    if (lines[i] !== "") {
      continue;
    }

    let prevIndent = "";
    for (let p = i - 1; p >= 0; p--) {
      if (lines[p]!.trim().length > 0) {
        prevIndent = indentOf(lines[p]!);
        break;
      }
    }

    let nextIndent = "";
    let nextNonEmpty = "";
    for (let n = i + 1; n < lines.length; n++) {
      const trimmed = lines[n]!.trim();
      if (trimmed.length > 0) {
        nextIndent = indentOf(lines[n]!);
        nextNonEmpty = trimmed;
        break;
      }
    }

    // Separate sibling procedure/property blocks or top-level label sections (like `ErrHandler:`)
    // at the shallower sibling indent; otherwise use the deeper enclosing block indent.
    const isSectionBoundary =
      nextIndent.length < prevIndent.length &&
      (/^(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\b/i.test(
        nextNonEmpty,
      ) ||
        /^[\p{L}_][\p{L}\p{N}\p{M}_]*:\s*$/u.test(nextNonEmpty));

    const target = isSectionBoundary
      ? nextIndent
      : prevIndent.length >= nextIndent.length
        ? prevIndent
        : nextIndent;
    if (target.length > 0) {
      lines[i] = target;
      changed = true;
    }
  }

  return changed ? lines.join(eol) : insertText;
}

const RAW_CONTINUATION_END_RE = /(?:^|[ \t\u3000])_[ \t\u3000]*$/;

function isCodeContinuationLine(strippedLine: string): boolean {
  const trimmed = strippedLine.replace(/[ \t\u3000]+$/, "");
  return trimmed.length > 0 && /(?:^|[ \t\u3000])_$/.test(trimmed);
}

export type ContinuationEnterPlan =
  | {
      readonly kind: "continue";
      /** Leading whitespace for the newly created continuation line. */
      readonly targetIndent: string;
      /** True when the opener line was already a continuation line (line 2+ of a logical statement). */
      readonly alreadyContinuing: boolean;
    }
  | {
      readonly kind: "finish";
      /** 0-based line index of the first physical line in the continued logical statement. */
      readonly logicalStartIndex: number;
      /** Leading whitespace of the first physical line in the logical statement. */
      readonly baseIndent: string;
      /** Joined comment- and string-stripped logical statement across logicalStartIndex..openerLineIndex. */
      readonly logicalStripped: string;
    };

/**
 * Computes structural Enter indentation and logical-opener reconstruction for VBA line
 * continuations (` _`) without staircasing multi-line parameter lists or statements (#671).
 *
 * - First line ending in code ` _`: indents the next line one `indentUnit` deeper than the opener.
 * - Line 2+ ending in code ` _`: preserves the current continuation line's indent (never +1/line).
 * - Final line closing a multi-line continuation: returns the joined logical statement and base
 *   indent so Smart Enter can complete multi-line block openers (`Function`, `Sub`, `If`, `For`,
 *   etc.) or step back cleanly from continuation indent to the statement's base indent.
 * - Carried comments (`' note _`) and strings containing `_` are ignored via `lexerStrippedLines`.
 */
export function resolveContinuationEnterPlan(
  lines: readonly string[],
  openerLineIndex: number,
  indentUnit: string,
): ContinuationEnterPlan | null {
  if (openerLineIndex < 0 || openerLineIndex >= lines.length) {
    return null;
  }

  const openerRaw = lines[openerLineIndex] ?? "";
  const prevRaw = openerLineIndex > 0 ? (lines[openerLineIndex - 1] ?? "") : "";
  if (!RAW_CONTINUATION_END_RE.test(openerRaw) && !RAW_CONTINUATION_END_RE.test(prevRaw)) {
    return null;
  }

  // Only lex the minimal contiguous ` _` chain ending at `openerLineIndex` (O(1) on large files).
  let windowStart = openerLineIndex;
  while (windowStart > 0 && RAW_CONTINUATION_END_RE.test(lines[windowStart - 1] ?? "")) {
    windowStart -= 1;
  }

  const strippedWindow = lexerStrippedLines(
    lines.slice(windowStart, openerLineIndex + 1).join("\n"),
  );
  const openerContinues = isCodeContinuationLine(
    strippedWindow[openerLineIndex - windowStart] ?? "",
  );

  let logicalStartIndex = openerLineIndex;
  while (
    logicalStartIndex > windowStart &&
    isCodeContinuationLine(strippedWindow[logicalStartIndex - 1 - windowStart] ?? "")
  ) {
    logicalStartIndex -= 1;
  }

  const alreadyContinuing = logicalStartIndex < openerLineIndex;
  const baseIndent = /^[ \t]*/.exec(lines[logicalStartIndex] ?? "")?.[0] ?? "";

  if (openerContinues) {
    const openerIndent = /^[ \t]*/.exec(openerRaw)?.[0] ?? "";
    const targetIndent = alreadyContinuing ? openerIndent : `${baseIndent}${indentUnit}`;
    return {
      kind: "continue",
      targetIndent,
      alreadyContinuing,
    };
  }

  if (!alreadyContinuing) {
    return null;
  }

  const parts: string[] = [];
  for (let i = logicalStartIndex; i <= openerLineIndex; i++) {
    const stripped = strippedWindow[i - windowStart] ?? "";
    parts.push(i < openerLineIndex ? stripped.replace(/[ \t\u3000]*_[ \t\u3000]*$/, "") : stripped);
  }
  return {
    kind: "finish",
    logicalStartIndex,
    baseIndent,
    logicalStripped: parts.join(" "),
  };
}
