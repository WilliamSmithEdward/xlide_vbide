/*
 * One-click VBA Procedure Doc-Comment Generator.
 *
 * Pure parser and formatter (no Monaco or DOM imports) that inspects the VBA Sub, Function, or
 * Property header at or enclosing a given 1-based line and builds a structured `' @doc` /
 * `@param` / `@returns` comment block compatible with XLIDE's hover documentation parser.
 */

export interface ParsedVbaParam {
  name: string;
  typeName: string;
  optional: boolean;
  byVal: boolean;
  paramArray: boolean;
}

export interface ParsedVbaProcedure {
  headerStartLine: number;
  indent: string;
  kind: "Sub" | "Function" | "Property Get" | "Property Let" | "Property Set";
  name: string;
  params: ParsedVbaParam[];
  returnType: string | null;
}

const HEADER_START_RE =
  /^([ \t]*)(?:(?:Public|Private|Friend|Global|Static)[ \t]+)*(Sub|Function|Property[ \t]+(?:Get|Let|Set))[ \t]+([\p{L}_][\p{L}\p{N}\p{M}_]*)\s*\(/iu;
const END_PROC_RE = /^\s*End\s+(?:Sub|Function|Property)\b/i;

/** Joins VBA line continuations (` _`) starting at `startIndex` (0-based). */
function joinContinuedHeader(lines: readonly string[], startIndex: number): string {
  let combined = lines[startIndex] ?? "";
  let idx = startIndex;
  while (/[ \t]_$/.test(combined.trimEnd()) && idx + 1 < lines.length) {
    combined = combined.trimEnd().slice(0, -1).trimEnd() + " " + (lines[idx + 1] ?? "").trim();
    idx++;
  }
  return combined;
}

/** Splits a VBA parameter list on top-level commas (ignoring commas inside strings or parens). */
function splitParams(raw: string): string[] {
  const parts: string[] = [];
  let current = "";
  let depth = 0;
  let inString = false;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i]!;
    if (ch === '"') {
      inString = !inString;
      current += ch;
      continue;
    }
    if (!inString) {
      if (ch === "(") depth++;
      else if (ch === ")" && depth > 0) depth--;
      else if (ch === "," && depth === 0) {
        parts.push(current.trim());
        current = "";
        continue;
      }
    }
    current += ch;
  }
  if (current.trim().length > 0) {
    parts.push(current.trim());
  }
  return parts;
}

function parseSingleParam(raw: string): ParsedVbaParam | null {
  // Strip default value (`= ...`) outside strings
  let withoutDefault = raw;
  let inString = false;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i]!;
    if (ch === '"') inString = !inString;
    else if (ch === "=" && !inString) {
      withoutDefault = raw.slice(0, i).trim();
      break;
    }
  }

  let rest = withoutDefault.trim();
  let optional = false;
  let byVal = false;
  let paramArray = false;

  while (true) {
    const mod = /^(Optional|ByVal|ByRef|ParamArray)\s+/i.exec(rest);
    if (!mod) break;
    const kw = mod[1]!.toLowerCase();
    if (kw === "optional") optional = true;
    else if (kw === "byval") byVal = true;
    else if (kw === "paramarray") paramArray = true;
    rest = rest.slice(mod[0].length).trim();
  }

  const nameMatch = /^([\p{L}_][\p{L}\p{N}\p{M}_]*)(?:\s*\(\s*\))?/u.exec(rest);
  if (!nameMatch) {
    return null;
  }
  const name = nameMatch[1]!;
  const afterName = rest.slice(nameMatch[0].length).trim();
  const typeMatch = /^As\s+(.+)$/i.exec(afterName);
  const typeName = typeMatch ? typeMatch[1]!.trim() : "Variant";

  return { name, typeName, optional, byVal, paramArray };
}

/**
 * Finds and parses the VBA procedure header at or enclosing `lineNumber` (1-based).
 * Returns null if the caret is outside any procedure header/body.
 */
export function parseProcedureAtLine(
  lines: readonly string[],
  lineNumber: number,
): ParsedVbaProcedure | null {
  if (lines.length === 0 || lineNumber < 1) {
    return null;
  }
  const clamped = Math.min(lineNumber, lines.length);
  let headerIdx = -1;
  for (let i = clamped - 1; i >= 0; i--) {
    const line = lines[i] ?? "";
    if (HEADER_START_RE.test(line)) {
      headerIdx = i;
      break;
    }
    if (i < clamped - 1 && END_PROC_RE.test(line)) {
      return null;
    }
  }
  if (headerIdx < 0) {
    return null;
  }

  const full = joinContinuedHeader(lines, headerIdx);
  // Strip trailing inline comment outside strings
  let clean = full;
  let inStr = false;
  for (let i = 0; i < full.length; i++) {
    const ch = full[i]!;
    if (ch === '"') inStr = !inStr;
    else if (ch === "'" && !inStr) {
      clean = full.slice(0, i).trimEnd();
      break;
    }
  }

  const m = HEADER_START_RE.exec(clean);
  if (!m) {
    return null;
  }
  const indent = m[1] ?? "";
  const rawKind = m[2]!.replace(/\s+/g, " ");
  const kindLower = rawKind.toLowerCase();
  const kind: ParsedVbaProcedure["kind"] =
    kindLower === "sub"
      ? "Sub"
      : kindLower === "function"
        ? "Function"
        : kindLower === "property get"
          ? "Property Get"
          : kindLower === "property let"
            ? "Property Let"
            : "Property Set";
  const name = m[3]!;

  // Find matching closing paren for parameter list
  const openIdx = clean.indexOf("(", m.index + m[0].length - 1);
  let depth = 0;
  let closeIdx = -1;
  inStr = false;
  for (let i = openIdx; i < clean.length; i++) {
    const ch = clean[i]!;
    if (ch === '"') inStr = !inStr;
    else if (!inStr) {
      if (ch === "(") depth++;
      else if (ch === ")") {
        depth--;
        if (depth === 0) {
          closeIdx = i;
          break;
        }
      }
    }
  }
  if (closeIdx < 0) {
    return null;
  }

  const paramsRaw = clean.slice(openIdx + 1, closeIdx).trim();
  const params = paramsRaw.length
    ? splitParams(paramsRaw)
        .map(parseSingleParam)
        .filter((p): p is ParsedVbaParam => p !== null)
    : [];

  let returnType: string | null = null;
  if (kind === "Function" || kind === "Property Get") {
    const tail = clean.slice(closeIdx + 1).trim();
    const retMatch = /^As\s+(.+)$/i.exec(tail);
    returnType = retMatch ? retMatch[1]!.trim() : "Variant";
  }

  return {
    headerStartLine: headerIdx + 1,
    indent,
    kind,
    name,
    params,
    returnType,
  };
}

/** Returns true if a doc comment already sits immediately above `headerStartLine` (1-based). */
export function hasDocCommentAbove(lines: readonly string[], headerStartLine: number): boolean {
  for (let i = headerStartLine - 2; i >= 0; i--) {
    const trimmed = (lines[i] ?? "").trim();
    if (trimmed.length === 0) {
      return false;
    }
    if (trimmed.startsWith("'")) {
      if (/^'\s*(?:@doc|@param|@returns?|Summary:)/i.test(trimmed)) {
        return true;
      }
      continue;
    }
    return false;
  }
  return false;
}

/** Builds a clean VBA doc-comment block for the parsed procedure. */
export function buildProcedureDocComment(proc: ParsedVbaProcedure, eol = "\r\n"): string {
  const p = proc.indent;
  const out: string[] = [`${p}' Summary: ${proc.name}`];
  for (const param of proc.params) {
    const opt = param.optional ? ", Optional" : param.paramArray ? ", ParamArray" : "";
    out.push(`${p}' @param ${param.name} (${param.typeName}${opt})`);
  }
  if (proc.returnType !== null) {
    out.push(`${p}' @returns (${proc.returnType})`);
  }
  return out.join(eol) + eol;
}
