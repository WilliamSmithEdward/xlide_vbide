/*
 * VBA Folding Range & Region Extraction (pure, no Monaco/DOM dependency):
 *   - Custom foldable regions: `'@Region [Label]` / `'@End Region` (plus `'#region` / `'#endregion`,
 *     `'@EndRegion`, and `Rem` comment equivalents, case-insensitive, nested, inside or across
 *     procedures) with `kind: "region"` (#550).
 *   - Named region extraction (`extractVbaRegions`) for the Regions pane and Outline tree.
 *   - Outline tree grouping (`nestOutlineSymbolsInRegions`) placing symbols inside their enclosing
 *     regions and placing procedure-internal regions inside their enclosing procedures.
 *   - Procedures (`Sub`, `Function`, `Property Get|Let|Set` -> `End Sub|Function|Property`).
 *   - Type / Enum blocks (`Type` / `Enum` -> `End Type` / `End Enum`).
 *   - Conditional compilation blocks (`#If ... Then` -> `#End If` / `#EndIf`).
 *   - Contiguous multi-line pure comment blocks (excluding region markers) with `kind: "comment"`.
 */

import {
  stripVbaLineStringsAndComments,
  VBA_PROC_END_RE,
  VBA_PROC_START_RE,
} from "./procedureat.js";

export type VbaFoldingKind = "region" | "comment";

export interface VbaFoldingRange {
  /** 1-based inclusive start line number. */
  start: number;
  /** 1-based inclusive end line number. */
  end: number;
  kind?: VbaFoldingKind;
}

export interface VbaRegion {
  /** Display label written after `'@Region` / `'#region`, or empty string when unnamed. */
  label: string;
  /** 1-based inclusive start line number. */
  startLine: number;
  /** 1-based inclusive end line number. */
  endLine: number;
  /** 0-based nesting depth within other regions. */
  depth: number;
}

export interface OutlineNodeLike {
  name: string;
  kind: string;
  line: number;
  endLine?: number;
  visibility?: string;
  detail?: string;
  children?: OutlineNodeLike[];
}

const REGION_START_RE =
  /^[ \t]*(?:'(?!'')|Rem(?=[ \t]))[ \t]*(?:@Region|#region)(?=$|[^A-Za-z0-9_])(.*)$/i;
const REGION_END_RE =
  /^[ \t]*(?:'(?!'')|Rem(?=[ \t]))[ \t]*(?:@End[ \t]*Region|#end[ \t]*region)(?=$|[^A-Za-z0-9_])/i;
const PURE_COMMENT_RE = /^[ \t]*(?:'|Rem(?=$|[ \t]))/i;
const SINGLE_LINE_PROC_RE = /:\s*End\s+(?:Sub|Function|Property)\b\s*$/i;
const DECL_START_RE = /^[ \t]*(?:(?:Public|Private|Global)[ \t]+)*(Type|Enum)[ \t]+[\p{L}_]/iu;
const DECL_END_RE = /^[ \t]*End[ \t]+(Type|Enum)\b/i;
const COND_START_RE = /^[ \t]*#[ \t]*If\b/i;
const COND_END_RE = /^[ \t]*#[ \t]*End[ \t]*If\b/i;

/** True when `line` opens a custom VBA foldable region (`'@Region`, `'#region`, etc.). */
export function isVbaRegionStart(line: string): boolean {
  return REGION_START_RE.test(line);
}

/** True when `line` closes a custom VBA foldable region (`'@End Region`, `'#endregion`, etc.). */
export function isVbaRegionEnd(line: string): boolean {
  return REGION_END_RE.test(line);
}

function parseRegionStartLabel(line: string): string | null {
  const match = REGION_START_RE.exec(line);
  if (!match) {
    return null;
  }
  const rest = (match[1] ?? "").trim();
  // Strip an optional leading colon/quotes only when used as a bare delimiter (`'@Region: Name`).
  const cleaned = rest.startsWith(":") ? rest.slice(1).trim() : rest;
  return cleaned;
}

/**
 * Extracts all closed custom VBA regions in source order with their label, 1-based line span,
 * and 0-based nesting depth. Unclosed regions are ignored so they never produce bogus ranges.
 */
export function extractVbaRegions(lines: readonly string[]): VbaRegion[] {
  const stack: { label: string; startLine: number }[] = [];
  const completed: VbaRegion[] = [];

  for (let i = 0; i < lines.length; i++) {
    const lineNumber = i + 1;
    const raw = lines[i] ?? "";
    const label = parseRegionStartLabel(raw);
    if (label !== null) {
      stack.push({ label, startLine: lineNumber });
      continue;
    }

    if (REGION_END_RE.test(raw)) {
      const opened = stack.pop();
      if (opened && lineNumber > opened.startLine) {
        completed.push({
          label: opened.label,
          startLine: opened.startLine,
          endLine: lineNumber,
          depth: stack.length,
        });
      }
    }
  }

  // Re-compute depth strictly against closed enclosing regions (an unclosed outer region should not
  // artificially indent closed inner regions).
  completed.sort((a, b) => a.startLine - b.startLine || b.endLine - a.endLine);
  const openAncestors: VbaRegion[] = [];
  for (const region of completed) {
    while (
      openAncestors.length > 0 &&
      openAncestors[openAncestors.length - 1]!.endLine < region.startLine
    ) {
      openAncestors.pop();
    }
    region.depth = openAncestors.length;
    openAncestors.push(region);
  }

  return completed;
}

/**
 * Nests a VBA module's Outline symbols with its custom `'@Region` / `'#region` blocks.
 *
 * - Regions spanning module declarations or procedures become collapsible `kind: "Region"` group
 *   nodes containing the symbols defined inside them (as well as nested sub-regions).
 * - Regions defined entirely inside a procedure become child `kind: "Region"` nodes inside that
 *   procedure (grouping any locals/sub-regions declared inside them).
 * - Returns `symbols` unchanged when the module has no closed regions.
 */
export function nestOutlineSymbolsInRegions<T extends OutlineNodeLike>(
  symbols: readonly T[],
  lines: readonly string[],
  untitledLabel: string,
): T[] {
  const regions = extractVbaRegions(lines);
  if (regions.length === 0) {
    return [...symbols];
  }

  interface TreeSlot {
    node: OutlineNodeLike;
    start: number;
    end: number;
    children: TreeSlot[];
  }

  const cloneNode = (sym: OutlineNodeLike): TreeSlot => {
    const { children: symChildren, ...rest } = sym;
    return {
      node: rest,
      start: sym.line,
      end: sym.endLine ?? sym.line,
      children: (symChildren ?? []).map(cloneNode),
    };
  };

  const roots: TreeSlot[] = [];

  const insertInto = (container: TreeSlot[], slot: TreeSlot): void => {
    // Check if `slot` fits strictly inside an existing container slot (prefer the narrowest).
    let bestParent: TreeSlot | null = null;
    let bestSpan = Number.POSITIVE_INFINITY;
    for (const candidate of container) {
      if (
        candidate.start < slot.start &&
        slot.end <= candidate.end &&
        !(candidate.start === slot.start && candidate.end === slot.end)
      ) {
        const span = candidate.end - candidate.start;
        if (span < bestSpan) {
          bestSpan = span;
          bestParent = candidate;
        }
      }
    }

    if (bestParent) {
      insertInto(bestParent.children, slot);
      return;
    }

    // Conversely, absorb any existing siblings that sit strictly inside `slot` (for example,
    // a region added after or before a procedure it wraps, or a sub-region inside a procedure).
    const remaining: TreeSlot[] = [];
    for (const existing of container) {
      if (
        slot.start < existing.start &&
        existing.end <= slot.end &&
        !(slot.start === existing.start && slot.end === existing.end)
      ) {
        insertInto(slot.children, existing);
      } else {
        remaining.push(existing);
      }
    }
    container.length = 0;
    container.push(...remaining, slot);
  };

  // Insert all regions outermost-first (wider spans first so parent regions exist before inner ones).
  const orderedRegions = [...regions].sort(
    (a, b) => a.startLine - b.startLine || b.endLine - a.endLine,
  );
  const symbolSlots = symbols.map(cloneNode);

  // Merge regions and top-level symbols by span width descending (outer containers first),
  // breaking ties by start line ascending so module-level regions wrap procedures AND procedures
  // wrap procedure-internal regions naturally!
  const combined: TreeSlot[] = [
    ...orderedRegions.map((r): TreeSlot => ({
      node: {
        name: r.label.length > 0 ? r.label : untitledLabel,
        kind: "Region",
        line: r.startLine,
        endLine: r.endLine,
      },
      start: r.startLine,
      end: r.endLine,
      children: [],
    })),
    ...symbolSlots,
  ];

  combined.sort((a, b) => b.end - b.start - (a.end - a.start) || a.start - b.start);

  for (const slot of combined) {
    insertInto(roots, slot);
  }

  const finalize = (slots: TreeSlot[]): OutlineNodeLike[] => {
    slots.sort((a, b) => a.start - b.start || (a.node.kind === "Region" ? -1 : 1));
    return slots.map((slot) => {
      const children = slot.children.length > 0 ? finalize(slot.children) : undefined;
      return children ? { ...slot.node, children } : { ...slot.node };
    });
  };

  return finalize(roots) as T[];
}

/**
 * Computes 1-based folding ranges for a VBA module's lines. Separate stacks for regions,
 * procedures, declarations, and conditional compilation blocks guarantee that an unclosed region
 * never interferes with procedure folding and that regions may span multiple procedures.
 */
export function computeVbaFoldingRanges(lines: readonly string[]): VbaFoldingRange[] {
  const ranges: VbaFoldingRange[] = [];
  const regionStack: number[] = [];
  const procStack: { kind: string; start: number }[] = [];
  const declStack: { kind: string; start: number }[] = [];
  const condStack: number[] = [];

  let commentStart: number | null = null;
  let commentLast: number | null = null;

  const flushCommentBlock = (): void => {
    if (commentStart !== null && commentLast !== null && commentLast > commentStart) {
      ranges.push({ start: commentStart, end: commentLast, kind: "comment" });
    }
    commentStart = null;
    commentLast = null;
  };

  for (let i = 0; i < lines.length; i++) {
    const lineNumber = i + 1;
    const raw = lines[i] ?? "";

    if (REGION_START_RE.test(raw)) {
      flushCommentBlock();
      regionStack.push(lineNumber);
      continue;
    }

    if (REGION_END_RE.test(raw)) {
      flushCommentBlock();
      const start = regionStack.pop();
      if (start !== undefined && lineNumber > start) {
        ranges.push({ start, end: lineNumber, kind: "region" });
      }
      continue;
    }

    if (PURE_COMMENT_RE.test(raw)) {
      if (commentStart === null) {
        commentStart = lineNumber;
      }
      commentLast = lineNumber;
      continue;
    }

    flushCommentBlock();

    if (COND_START_RE.test(raw)) {
      condStack.push(lineNumber);
      continue;
    }

    if (COND_END_RE.test(raw)) {
      const start = condStack.pop();
      if (start !== undefined && lineNumber > start) {
        ranges.push({ start, end: lineNumber });
      }
      continue;
    }

    const cleaned = stripVbaLineStringsAndComments(raw);
    if (!cleaned.trim()) {
      continue;
    }

    const procStart = raw.match(VBA_PROC_START_RE);
    if (procStart) {
      if (!SINGLE_LINE_PROC_RE.test(cleaned)) {
        const rawKind = (procStart[2] ?? "sub").toLowerCase();
        const kind = rawKind.startsWith("property")
          ? "property"
          : rawKind === "function"
            ? "function"
            : "sub";
        procStack.push({ kind, start: lineNumber });
      }
      continue;
    }

    const procEnd = cleaned.match(VBA_PROC_END_RE);
    if (procEnd) {
      const kind = (procEnd[1] ?? "").toLowerCase();
      for (let s = procStack.length - 1; s >= 0; s--) {
        if (procStack[s]?.kind === kind) {
          const [matched] = procStack.splice(s, 1);
          if (matched && lineNumber > matched.start) {
            ranges.push({ start: matched.start, end: lineNumber });
          }
          break;
        }
      }
      continue;
    }

    const declStart = cleaned.match(DECL_START_RE);
    if (declStart) {
      declStack.push({ kind: (declStart[1] ?? "").toLowerCase(), start: lineNumber });
      continue;
    }

    const declEnd = cleaned.match(DECL_END_RE);
    if (declEnd) {
      const kind = (declEnd[1] ?? "").toLowerCase();
      for (let s = declStack.length - 1; s >= 0; s--) {
        if (declStack[s]?.kind === kind) {
          const [matched] = declStack.splice(s, 1);
          if (matched && lineNumber > matched.start) {
            ranges.push({ start: matched.start, end: lineNumber });
          }
          break;
        }
      }
    }
  }

  flushCommentBlock();

  ranges.sort((a, b) => a.start - b.start || b.end - a.end);
  return ranges;
}
