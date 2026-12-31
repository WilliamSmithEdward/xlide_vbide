/*
 * Pure helpers for inline variable value editing in the Locals pane during Break Mode (#549).
 * Kept DOM-free so expression qualification, editability rules, and input validation are
 * directly unit-testable across ASCII, Unicode/Japanese, UDT, array, and object rows.
 */

export interface EditableLocalRowLike {
  expression: string;
  value: string;
  kind: string;
  depth?: number;
  expandable?: boolean;
  expanded?: boolean;
}

const IDENTIFIER_RE = /^[\p{L}_][\p{L}\p{N}\p{M}_]*$/u;
const SUBSCRIPT_ARG_RE =
  /^(?:[+-]?\d+|[\p{L}_][\p{L}\p{N}\p{M}_]*(?:\.[\p{L}_][\p{L}\p{N}\p{M}_]*)*)$/u;
const COLLECTION_ITEM_RE = /^item\s+(\d+)$/i;
const PLACEHOLDER_NAMES = new Set(["Loading members…", "More members", "Members"]);
const NON_ASSIGNABLE_ROOTS = new Set([
  "nothing",
  "empty",
  "null",
  "true",
  "false",
  "err",
  "and",
  "or",
  "not",
  "xor",
  "eqv",
  "imp",
  "mod",
  "is",
  "like",
  "typeof",
  "new",
  "addressof",
]);

function hasControlChar(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code <= 0x1f || code === 0x7f) {
      return true;
    }
  }
  return false;
}

function arrayBaseName(segment: string): string {
  const paren = segment.indexOf("(");
  return (paren > 0 ? segment.slice(0, paren) : segment).trim();
}

/**
 * Qualifies a Locals or Watch tree path (joined with `\0` from root to leaf) into a valid VBA
 * expression suitable for assignment or Immediate evaluation (`? expr`).
 *
 * Handles:
 *  - Simple scalars & Unicode/Japanese identifiers (`["合計"]` -> `"合計"`)
 *  - Local arrays (`["arr", "arr(1)"]` -> `"arr(1)"`, `["arr", "arr(1)", "arr(1, 2)"]` -> `"arr(1, 2)"`)
 *  - Multi-dimensional arrays inside UDTs or modules (`["rec", "Items", "Items(0)", "Items(0, 1)"]` -> `"rec.Items(0, 1)"`,
 *    `["Module1", "mArr", "mArr(0)", "mArr(0, 1)"]` -> `"Module1.mArr(0, 1)"`)
 *  - UDT fields (`["pt", "X"]` -> `"pt.X"`)
 *  - Arrays of UDTs (`["pts", "pts(1)", "X"]` -> `"pts(1).X"`)
 *  - Expanded user-class fields/properties (`["obj", "Count"]` -> `"obj.Count"`)
 *  - Expanded VBA Collection items (`["coll", "Item 1"]` -> `"coll.Item(1)"`, #636)
 */
export function buildLocalExpression(
  localPath: string | undefined,
  fallbackExpression: string,
): string {
  const fallback = fallbackExpression.trim();
  if (!localPath) {
    return fallback;
  }

  const parts = localPath
    .split("\0")
    .map((part) => part.trim())
    .filter((part) => part.length > 0);
  if (parts.length === 0) {
    return fallback;
  }

  let qualified = parts[0]!;
  let prevSegment = qualified;

  for (let i = 1; i < parts.length; i++) {
    const seg = parts[i]!;
    const segLower = seg.toLowerCase();
    const qualLower = qualified.toLowerCase();
    const prevBase = arrayBaseName(prevSegment);
    const prevBaseLower = prevBase.toLowerCase();
    const prevLower = prevSegment.toLowerCase();
    const itemMatch = COLLECTION_ITEM_RE.exec(seg);

    if (segLower.startsWith(`${qualLower}(`)) {
      // VBE often repeats the full indexed root (`arr` -> `arr(1)` -> `arr(1, 2)`).
      qualified = seg;
    } else if (
      prevBaseLower.length > 0 &&
      segLower.startsWith(`${prevBaseLower}(`) &&
      qualLower.endsWith(prevLower)
    ) {
      // Nested 1D/2D+ array inside a UDT or module (`rec` -> `Items` -> `Items(0)` -> `Items(0, 1)`).
      qualified = qualified.slice(0, qualified.length - prevSegment.length) + seg;
    } else if (seg.startsWith("(")) {
      qualified += seg;
    } else if (itemMatch) {
      qualified += `.Item(${itemMatch[1]})`;
    } else if (IDENTIFIER_RE.test(seg)) {
      qualified += `.${seg}`;
    } else {
      qualified = seg;
    }

    prevSegment = seg;
  }

  return qualified;
}

/**
 * True when a Locals or Watch value cell carries a VBE status sentinel (such as `<Out of context>`,
 * `<Expression not defined in context>`, `<No Variables>`, or `<unavailable>`) rather than a live value.
 */
export function isSentinelDebuggerValue(value: string): boolean {
  const trimmed = value.trim();
  return (
    trimmed === "Not read (time limit)" ||
    (trimmed.length >= 3 && trimmed.startsWith("<") && trimmed.endsWith(">"))
  );
}

function isWildcardWatchContextSegment(segment: string): boolean {
  const trimmed = segment.trim();
  return (
    (trimmed.startsWith("(") && trimmed.endsWith(")")) ||
    (trimmed.startsWith("（") && trimmed.endsWith("）"))
  );
}

function trailingModuleAndProcedure(context: string): [string, string] | null {
  const parts = context
    .split(".")
    .map((part) => part.trim())
    .filter((part) => part.length > 0);
  if (parts.length < 2) {
    return null;
  }
  return [parts[parts.length - 2]!, parts[parts.length - 1]!];
}

/**
 * True while paused in Break Mode when a top-level Watch row's `Module.Procedure` (or VBE7's
 * 1-segment `Module` / `(All Modules)` when Procedure is `(All Procedures)`) context targets a
 * different module or procedure than the currently paused frame (#636).
 *
 * Handles dotted workbook project prefixes (`Bank_7_1.xlsm.ReadSQLData.test999`) as well as
 * localized VBE wildcard scopes (`(All Procedures)`, `(All Modules)`, `(すべてのプロシージャ)`).
 */
export function isWatchOutOfActiveContext(
  watchContext: string,
  activeLocalsContext: string | null | undefined,
  stopped: boolean,
): boolean {
  if (!stopped) {
    return false;
  }

  const activePair = trailingModuleAndProcedure(activeLocalsContext ?? "");
  if (!activePair) {
    return false;
  }

  const watchParts = watchContext
    .split(".")
    .map((part) => part.trim())
    .filter((part) => part.length > 0);
  if (watchParts.length === 0) {
    return false;
  }

  const [activeMod, activeProc] = activePair;
  if (watchParts.length === 1) {
    const watchMod = watchParts[0]!;
    const moduleMatches =
      isWildcardWatchContextSegment(watchMod) || watchMod.toLowerCase() === activeMod.toLowerCase();
    return !moduleMatches;
  }

  const watchMod = watchParts[watchParts.length - 2]!;
  const watchProc = watchParts[watchParts.length - 1]!;
  const moduleMatches =
    isWildcardWatchContextSegment(watchMod) || watchMod.toLowerCase() === activeMod.toLowerCase();
  const procedureMatches =
    isWildcardWatchContextSegment(watchProc) ||
    watchProc.toLowerCase() === activeProc.toLowerCase();
  return !(moduleMatches && procedureMatches);
}

/**
 * Determines whether a Locals row can be edited inline during Break Mode.
 *
 * Editable: non-expandable scalar values (Long, Integer, Double, Currency, Byte, Single,
 * Boolean, Date, String, Variant holding a scalar, Enum values, array elements, UDT fields,
 * and simple expanded class properties).
 * Non-editable: design/run mode (`!stopped`), expandable containers (arrays, UDTs, objects,
 * module nodes), object references (`Nothing`, `Object`, `Declared/Runtime` object types,
 * `Variant/Object...`), synthetic placeholder rows, and VBE error/sentinel values (`<...>`).
 */
export function isLocalRowEditable(row: EditableLocalRowLike, stopped: boolean): boolean {
  if (!stopped) {
    return false;
  }

  if (row.expandable) {
    return false;
  }

  const expr = row.expression.trim();
  const value = row.value.trim();
  const kind = row.kind.trim();

  if (!expr || !value) {
    return false;
  }

  // Synthetic rows injected while loading/truncating expanded user-class members.
  if ((row.depth ?? 0) > 0 && kind === "" && PLACEHOLDER_NAMES.has(expr)) {
    return false;
  }

  // Expanded VBA Collection items (`Item 1`) have no Property Let in VBA (#636).
  if ((row.depth ?? 0) > 0 && COLLECTION_ITEM_RE.test(expr)) {
    return false;
  }

  // Error or sentinel values reported by VBE7 (`<No Variables>`, `<Out of context>`, `<unavailable>`, etc.).
  if (value === "Not read (time limit)" || (value.startsWith("<") && value.endsWith(">"))) {
    return false;
  }

  // Object references require `Set` and cannot be edited as plain scalar values.
  if (value.toLowerCase() === "nothing") {
    return false;
  }

  const kindLower = kind.toLowerCase();
  if (kindLower === "object" || kindLower === "unknown" || kindLower.startsWith("variant/object")) {
    return false;
  }

  // VBE7 formats object types as `DeclaredType/RuntimeType` (e.g. `Class1/Class1`, `Workbook/Workbook`),
  // whereas scalar Variants use `Variant/<ScalarType>` (e.g. `Variant/Long`, `Variant/String`).
  if (kindLower.includes("/") && !kindLower.startsWith("variant/")) {
    return false;
  }

  return true;
}

/**
 * True when `expression` is a pure VBA assignment target (lvalue): a 1..8 segment dotted chain
 * of identifiers with optional non-empty literal or identifier subscript lists (such as `counter`,
 * `Module1.total`, `pt.X`, `pts(1).X`, or `myarray(0, 1)`), rejecting formulas (`counter > 40`),
 * string literals, empty-arg calls (`GetTotal()`), and non-assignable roots (`Me`, `Err`, etc.).
 */
export function isAssignableVbaLvalue(expression: string): boolean {
  const trimmed = expression.trim();
  if (trimmed.length === 0 || trimmed.length > 160 || hasControlChar(trimmed)) {
    return false;
  }
  if (trimmed.includes('"')) {
    return false;
  }

  const segments: string[] = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i]!;
    if (ch === "(") {
      depth++;
    } else if (ch === ")") {
      if (depth <= 0) {
        return false;
      }
      depth--;
    } else if (ch === "." && depth === 0) {
      segments.push(trimmed.slice(start, i));
      start = i + 1;
    }
  }
  if (depth !== 0) {
    return false;
  }
  segments.push(trimmed.slice(start));

  if (segments.length === 0 || segments.length > 8) {
    return false;
  }

  for (let segIdx = 0; segIdx < segments.length; segIdx++) {
    const seg = segments[segIdx]!.trim();
    if (seg.length === 0) {
      return false;
    }
    const openParen = seg.indexOf("(");
    const head = (openParen >= 0 ? seg.slice(0, openParen) : seg).trim();
    if (!IDENTIFIER_RE.test(head)) {
      return false;
    }
    if (segIdx === 0) {
      const headLower = head.toLowerCase();
      if (NON_ASSIGNABLE_ROOTS.has(headLower)) {
        return false;
      }
      // Bare `Me` or `Me(...)` is read-only, while `Me.Prop` / `Me.Field` is assignable inside a
      // class module or UserForm (#636).
      if (headLower === "me" && (segments.length === 1 || openParen >= 0)) {
        return false;
      }
    }
    if (openParen >= 0) {
      let pos = openParen;
      while (pos < seg.length) {
        if (seg[pos] !== "(") {
          return false;
        }
        let innerDepth = 0;
        let closePos = -1;
        for (let j = pos; j < seg.length; j++) {
          if (seg[j] === "(") {
            innerDepth++;
          } else if (seg[j] === ")") {
            innerDepth--;
            if (innerDepth === 0) {
              closePos = j;
              break;
            }
          }
        }
        if (closePos < 0) {
          return false;
        }
        const inside = seg.slice(pos + 1, closePos).trim();
        if (inside.length === 0) {
          return false;
        }
        for (const rawArg of inside.split(",")) {
          const arg = rawArg.trim();
          if (!SUBSCRIPT_ARG_RE.test(arg)) {
            return false;
          }
        }
        pos = closePos + 1;
      }
    }
  }

  return true;
}

/**
 * Determines whether a Watch row's runtime Value cell can be edited inline during Break Mode (#636).
 * Requires the row to be in active scope, scalar-editable by `isLocalRowEditable`, and backed by
 * an assignable VBA lvalue expression (`counter`, `pt.X`, `myarray(0, 0)`), excluding computed
 * watch formulas (`counter > 40`, `a + b`) and out-of-scope watches.
 */
export function isWatchRowEditable(
  row: EditableLocalRowLike,
  stopped: boolean,
  qualifiedExpression: string,
  outOfActiveContext = false,
): boolean {
  if (outOfActiveContext || !isLocalRowEditable(row, stopped)) {
    return false;
  }
  return isAssignableVbaLvalue(qualifiedExpression);
}

const NUMERIC_FLOAT_KINDS = new Set([
  "single",
  "double",
  "currency",
  "decimal",
  "variant/single",
  "variant/double",
  "variant/currency",
  "variant/decimal",
]);

function isStringDebuggerKind(kind: string | undefined): boolean {
  if (!kind) {
    return false;
  }
  const low = kind.trim().toLowerCase();
  return low === "string" || low === "variant/string" || low.endsWith(".string");
}

function normalizeVbeDisplayedStringLiteral(trimmed: string): string {
  if (trimmed.length < 2 || !trimmed.startsWith('"') || !trimmed.endsWith('"')) {
    return trimmed;
  }
  // Scan from index 0 as a standard VBA string literal (`""` escapes interior quotes).
  let pos = 1;
  let closedAt = -1;
  while (pos < trimmed.length) {
    if (trimmed[pos] === '"') {
      if (pos + 1 < trimmed.length && trimmed[pos + 1] === '"') {
        pos += 2;
        continue;
      }
      closedAt = pos;
      break;
    }
    pos += 1;
  }
  if (closedAt === trimmed.length - 1) {
    return trimmed;
  }
  if (closedAt > 0) {
    const afterFirstLiteral = trimmed.slice(closedAt + 1).trimStart();
    if (afterFirstLiteral.startsWith("&") || afterFirstLiteral.startsWith("+")) {
      return trimmed;
    }
  }
  // VBE7 Locals/Watch renders interior quotes unescaped (`"say "hi""`); double odd interior runs.
  const inner = trimmed.slice(1, -1);
  const escapedInner = inner.replace(/"+/g, (run) => (run.length % 2 === 1 ? `${run}"` : run));
  return `"${escapedInner}"`;
}

/**
 * Validates and normalizes user input for an inline Locals/Watch value edit.
 * Returns the trimmed single-line VBA RHS expression, or `null` when empty or invalid.
 */
export function normalizeLocalEditInput(raw: string, kind?: string): string | null {
  if (hasControlChar(raw)) {
    return null;
  }
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    return null;
  }
  if (isStringDebuggerKind(kind)) {
    return normalizeVbeDisplayedStringLiteral(trimmed);
  }
  if (kind && NUMERIC_FLOAT_KINDS.has(kind.trim().toLowerCase())) {
    if (/^[-+]?\d+,\d+(?:[eE][-+]?\d+)?$/.test(trimmed)) {
      return trimmed.replace(",", ".");
    }
  }
  return trimmed;
}
