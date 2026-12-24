/*
 * Smart VBA Refactorings & Code Generators (pure, no Monaco/DOM):
 *   1. Wrap Procedure in Error Handler (with optional Excel Application state guard).
 *   2. Generate Property Get / Let / Set accessors from Private class fields.
 *   3. Ensure Option Explicit (project-wide or single-module fix).
 */

function stripStringsAndComments(line: string): string {
  let out = "";
  let inString = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inString) {
      if (ch === '"') {
        if (line[i + 1] === '"') i++;
        else inString = false;
      }
      out += " ";
    } else if (ch === '"') {
      inString = true;
      out += " ";
    } else if (ch === "'") {
      break;
    } else {
      out += ch;
    }
  }
  return /^\s*Rem\b/i.test(out) ? "" : out;
}

export interface RefactorTextResult {
  changed: boolean;
  source: string;
  reason?: string;
}

export interface WrapErrorHandlerOptions {
  guardExcelState?: boolean;
}

const PROC_HEADER_RE =
  /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)\b/i;

const PROC_END_RE = /^\s*End\s+(Sub|Function|Property)\b/i;

const VALUE_TYPES = new Set([
  "boolean",
  "byte",
  "currency",
  "date",
  "decimal",
  "double",
  "integer",
  "long",
  "longlong",
  "longptr",
  "single",
  "string",
  "variant",
]);

function detectEol(source: string): string {
  return source.includes("\r\n") ? "\r\n" : "\n";
}

function findEnclosingProcedure(
  lines: readonly string[],
  line1Based: number,
): { startIdx: number; headerEndIdx: number; endIdx: number; kind: string; name: string } | null {
  let startIdx = -1;
  let kind = "";
  let name = "";
  for (let i = Math.min(lines.length - 1, Math.max(0, line1Based - 1)); i >= 0; i--) {
    const line = lines[i] ?? "";
    if (i < line1Based - 1 && PROC_END_RE.test(line)) {
      return null;
    }
    const m = line.match(PROC_HEADER_RE);
    if (m) {
      startIdx = i;
      const k = m[1] ?? "Sub";
      kind = k.toLowerCase().startsWith("property")
        ? "Property"
        : k.toLowerCase() === "function"
          ? "Function"
          : "Sub";
      name = m[2] ?? "";
      break;
    }
  }
  if (startIdx < 0) return null;

  // Walk past multiline `_` signature continuations.
  let headerEndIdx = startIdx;
  while (
    headerEndIdx + 1 < lines.length &&
    /_\s*$/.test(stripStringsAndComments(lines[headerEndIdx] ?? ""))
  ) {
    headerEndIdx++;
  }

  let endIdx = -1;
  for (let i = headerEndIdx + 1; i < lines.length; i++) {
    if (PROC_END_RE.test(lines[i] ?? "")) {
      endIdx = i;
      break;
    }
  }
  if (endIdx < 0) return null;

  return { startIdx, headerEndIdx, endIdx, kind, name };
}

/** Wraps the procedure enclosing `line` (1-based) in a structured On Error GoTo ErrHandler block. */
export function wrapProcedureInErrorHandler(
  source: string,
  line: number,
  options: WrapErrorHandlerOptions = {},
): RefactorTextResult {
  const eol = detectEol(source);
  const lines = source.split(/\r?\n/);
  const proc = findEnclosingProcedure(lines, line);
  if (!proc) {
    return { changed: false, source, reason: "no-procedure" };
  }

  const bodyLines = lines.slice(proc.headerEndIdx + 1, proc.endIdx);
  // Idempotent: skip if an On Error GoTo handler already exists.
  if (bodyLines.some((l) => /\bOn\s+Error\s+GoTo\s+[A-Za-z_]/i.test(stripStringsAndComments(l)))) {
    return { changed: false, source, reason: "already-handled" };
  }

  const exitStmtRe = new RegExp(`\\bExit\\s+${proc.kind}\\b`, "i");
  const rewrittenBody = bodyLines.map((raw) => {
    const cleaned = stripStringsAndComments(raw);
    if (!exitStmtRe.test(cleaned)) return raw;
    return raw.replace(exitStmtRe, "GoTo CleanExit");
  });

  const indent = "    ";
  const prologue: string[] = [];
  if (options.guardExcelState) {
    prologue.push(
      `${indent}Dim prevScreenUpdating As Boolean: prevScreenUpdating = Application.ScreenUpdating`,
      `${indent}Dim prevEnableEvents As Boolean: prevEnableEvents = Application.EnableEvents`,
      `${indent}Dim prevCalc As XlCalculation: prevCalc = Application.Calculation`,
      `${indent}On Error GoTo ErrHandler`,
      `${indent}Application.ScreenUpdating = False`,
      `${indent}Application.EnableEvents = False`,
      `${indent}Application.Calculation = xlCalculationManual`,
    );
  } else {
    prologue.push(`${indent}On Error GoTo ErrHandler`);
  }

  const epilogue: string[] = ["", "CleanExit:"];
  if (options.guardExcelState) {
    epilogue.push(
      `${indent}Application.Calculation = prevCalc`,
      `${indent}Application.EnableEvents = prevEnableEvents`,
      `${indent}Application.ScreenUpdating = prevScreenUpdating`,
    );
  }
  epilogue.push(
    `${indent}Exit ${proc.kind}`,
    "",
    "ErrHandler:",
    `${indent}MsgBox "Error " & Err.Number & " in ${proc.name}: " & Err.Description, vbExclamation`,
    `${indent}Resume CleanExit`,
  );

  const next = [
    ...lines.slice(0, proc.headerEndIdx + 1),
    ...prologue,
    ...rewrittenBody,
    ...epilogue,
    ...lines.slice(proc.endIdx),
  ];

  return { changed: true, source: next.join(eol) };
}

function derivePropertyName(fieldName: string): string {
  const stripped = fieldName.replace(/^(?:m_|p_|_|m(?=[A-Z]))/, "");
  if (!stripped) return fieldName;
  return (stripped[0] ?? "").toUpperCase() + stripped.slice(1);
}

/** Generates Property Get/Let/Set accessors for Private/Dim fields in lines [startLine..endLine] (1-based). */
export function generateClassProperties(
  source: string,
  startLine: number,
  endLine: number,
): RefactorTextResult {
  const eol = detectEol(source);
  const lines = source.split(/\r?\n/);
  const lo = Math.max(0, Math.min(startLine, endLine) - 1);
  const hi = Math.min(lines.length - 1, Math.max(startLine, endLine) - 1);

  // Collect existing property names so we don't duplicate.
  const existingProps = new Set<string>();
  for (const l of lines) {
    const pm = l.match(
      /^\s*(?:(?:Public|Private|Friend)\s+)?Property\s+(?:Get|Let|Set)\s+([A-Za-z_][A-Za-z0-9_]*)\b/i,
    );
    if (pm?.[1]) existingProps.add(pm[1].toLowerCase());
  }

  const fieldRe =
    /^\s*(?:Private|Dim)\s+([A-Za-z_][A-Za-z0-9_]*)(?:\s+As\s+(?:New\s+)?([A-Za-z_][A-Za-z0-9_.]*))?/i;
  const blocks: string[] = [];

  for (let i = lo; i <= hi; i++) {
    const cleaned = stripStringsAndComments(lines[i] ?? "");
    const m = cleaned.match(fieldRe);
    if (!m?.[1]) continue;
    const field = m[1];
    const typeName = m[2] ?? "Variant";
    const propName = derivePropertyName(field);
    if (propName.toLowerCase() === field.toLowerCase()) continue;
    if (existingProps.has(propName.toLowerCase())) continue;
    existingProps.add(propName.toLowerCase());

    const isValue = VALUE_TYPES.has(typeName.toLowerCase());
    if (isValue) {
      blocks.push(
        [
          `Public Property Get ${propName}() As ${typeName}`,
          `    ${propName} = ${field}`,
          `End Property`,
          ``,
          `Public Property Let ${propName}(ByVal value As ${typeName})`,
          `    ${field} = value`,
          `End Property`,
        ].join(eol),
      );
    } else {
      blocks.push(
        [
          `Public Property Get ${propName}() As ${typeName}`,
          `    Set ${propName} = ${field}`,
          `End Property`,
          ``,
          `Public Property Set ${propName}(ByVal value As ${typeName})`,
          `    Set ${field} = value`,
          `End Property`,
        ].join(eol),
      );
    }
  }

  if (blocks.length === 0) {
    return { changed: false, source, reason: "no-fields" };
  }

  const trimmedEnd = source.replace(/\s+$/, "");
  const next = `${trimmedEnd}${eol}${eol}${blocks.join(`${eol}${eol}`)}${eol}`;
  return { changed: true, source: next };
}

/** Ensures a VBA module declares `Option Explicit` (idempotent; preserves leading Attribute VB_* lines). */
export function ensureOptionExplicit(source: string): RefactorTextResult {
  const eol = detectEol(source);
  const lines = source.split(/\r?\n/);

  for (const raw of lines) {
    const cleaned = stripStringsAndComments(raw);
    if (/^\s*Option\s+Explicit\b/i.test(cleaned)) {
      return { changed: false, source, reason: "already-present" };
    }
  }

  // Insert after any leading `Attribute VB_*` lines (or at line 0).
  let insertAt = 0;
  while (insertAt < lines.length && /^\s*Attribute\s+VB_/i.test(lines[insertAt] ?? "")) {
    insertAt++;
  }

  const next = [...lines.slice(0, insertAt), "Option Explicit", ...lines.slice(insertAt)];
  return { changed: true, source: next.join(eol) };
}
