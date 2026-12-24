import type { VbaSmartBlockInsertion, VbaSmartBlockOpener } from "xlide-spec/vbaSmartEnter";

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
