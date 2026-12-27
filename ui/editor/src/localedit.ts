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
const PLACEHOLDER_NAMES = new Set(["Loading members…", "More members", "Members"]);

function hasControlChar(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code <= 0x1f || code === 0x7f) {
      return true;
    }
  }
  return false;
}

/**
 * Qualifies a Locals tree path (joined with `\0` from root to leaf) into a valid VBA l-value
 * expression suitable for assignment or Immediate evaluation (`? expr`).
 *
 * Handles:
 *  - Simple scalars & Unicode/Japanese identifiers (`["合計"]` -> `"合計"`)
 *  - Local arrays (`["arr", "arr(1)"]` -> `"arr(1)"`, `["arr", "arr(1)", "arr(1, 2)"]` -> `"arr(1, 2)"`)
 *  - UDT fields (`["pt", "X"]` -> `"pt.X"`)
 *  - Arrays inside UDTs or modules (`["rec", "Items", "Items(1)"]` -> `"rec.Items(1)"`,
 *    `["Module1", "mArr", "mArr(1)"]` -> `"Module1.mArr(1)"`)
 *  - Arrays of UDTs (`["pts", "pts(1)", "X"]` -> `"pts(1).X"`)
 *  - Expanded user-class fields/properties (`["obj", "Count"]` -> `"obj.Count"`)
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
    const prevLower = prevSegment.toLowerCase();

    if (segLower.startsWith(`${qualLower}(`)) {
      // VBE often repeats the full indexed root (`arr` -> `arr(1)` -> `arr(1, 2)`).
      qualified = seg;
    } else if (segLower.startsWith(`${prevLower}(`)) {
      // Nested array inside a UDT or module (`rec` -> `Items` -> `Items(1)` => `rec.Items(1)`).
      qualified += seg.slice(prevSegment.length);
    } else if (seg.startsWith("(")) {
      qualified += seg;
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
 * Validates and normalizes user input for an inline Locals value edit.
 * Returns the trimmed single-line VBA RHS expression, or `null` when empty or invalid.
 */
export function normalizeLocalEditInput(raw: string): string | null {
  if (hasControlChar(raw)) {
    return null;
  }
  const trimmed = raw.trim();
  return trimmed.length > 0 ? trimmed : null;
}
