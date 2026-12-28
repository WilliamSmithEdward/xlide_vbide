/*
 * Suppression directives (`'@prettyvba-ignore`, `-next-line`, `-file`, `-start`, `-end`).
 * Ported from pyPrettyVBA (src/pyprettyvba/suppression.py).
 */

import { Document, LineKind } from "./document.js";
import { TokenKind } from "./lexer.js";

export const DIRECTIVE_CODE = "suppression-directive";

const CANDIDATE_RE = /^@prettyvba-ignore(?=$|[-\s:])/i;
const DIRECTIVE_RE = /^@prettyvba-ignore(-next-line|-file|-start|-end)?(?=$|[\s:])([\s\S]*)$/i;
const ALL = "all";

export interface Directive {
  readonly verb: "" | "next-line" | "file" | "start" | "end";
  /** Null means every rule. */
  readonly codes: ReadonlySet<string> | null;
  readonly line: number;
  readonly start: number;
  readonly end: number;
}

export class SuppressionIndex {
  readonly fileCodes = new Set<string>();
  fileAll = false;
  readonly ranges: [number, number, ReadonlySet<string> | null][] = [];
  readonly issues: [number, number, string][] = [];
  readonly directives: Directive[] = [];

  suppresses(code: string, start: number, end: number): boolean {
    if (code === DIRECTIVE_CODE) return false;
    if (this.fileAll || this.fileCodes.has(code)) return true;
    const stop = end > start ? end : start + 1;
    for (const [rStart, rEnd, codes] of this.ranges) {
      if (rStart < stop && start < rEnd && (codes === null || codes.has(code))) {
        return true;
      }
    }
    return false;
  }

  get empty(): boolean {
    return !this.fileAll && this.fileCodes.size === 0 && this.ranges.length === 0;
  }
}

function nextTargetLine(doc: Document, after: number, directiveLines: ReadonlySet<number>): number | null {
  for (let i = after + 1; i < doc.lines.length; i++) {
    const line = doc.lines[i]!;
    if (line.kind === LineKind.BLANK || directiveLines.has(line.index)) continue;
    return line.index;
  }
  return null;
}

function parseCodes(
  rawRest: string,
  known: ReadonlySet<string>,
): [ReadonlySet<string> | null, string[]] {
  const problems: string[] = [];
  let rest = rawRest.trim();
  if (rest.startsWith(":")) {
    rest = rest.slice(1).trim();
  }
  const reasonIdx = rest.indexOf("--");
  if (reasonIdx >= 0) {
    rest = rest.slice(0, reasonIdx).trim();
  }
  if (rest === "" || rest.toLowerCase() === ALL) {
    return [null, problems];
  }
  const codes = new Set<string>();
  for (const part of rest.split(",")) {
    const code = part.trim().toLowerCase();
    if (!code) {
      problems.push("Empty rule name in suppression directive.");
    } else if (code === ALL) {
      problems.push("'all' cannot be combined with rule names.");
    } else if (!known.has(code)) {
      problems.push(`Unknown rule '${code}' in suppression directive.`);
    } else {
      codes.add(code);
    }
  }
  if (problems.length > 0 && codes.size === 0) {
    return [new Set(), problems];
  }
  return [codes, problems];
}

const EMPTY_SUPPRESSION_INDEX = new SuppressionIndex();
const suppressionCache = new WeakMap<Document, SuppressionIndex>();

export function scanSuppressions(doc: Document, knownCodes: ReadonlySet<string>): SuppressionIndex {
  const cached = suppressionCache.get(doc);
  if (cached) return cached;
  if (!doc.text.includes("@prettyvba") && !doc.text.toLowerCase().includes("@prettyvba")) {
    suppressionCache.set(doc, EMPTY_SUPPRESSION_INDEX);
    return EMPTY_SUPPRESSION_INDEX;
  }
  const index = new SuppressionIndex();
  suppressionCache.set(doc, index);
  let firstCodeLine: number | null = null;
  for (const line of doc.lines) {
    if (line.kind === LineKind.CODE || line.kind === LineKind.DIRECTIVE) {
      firstCodeLine = line.index;
      break;
    }
  }

  const openRegions: Directive[] = [];
  const directiveLines = new Set<number>();
  const pendingNext: Directive[] = [];

  for (const line of doc.lines) {
    if (line.comment === null) continue;
    const token = doc.tokens[line.comment]!;
    if (token.kind !== TokenKind.COMMENT) continue;
    const text = token.text;
    if (!text.startsWith("'") || text.startsWith("'''")) continue;
    const body = text.slice(1).trimStart();
    if (!CANDIDATE_RE.test(body)) continue;
    const match = DIRECTIVE_RE.exec(body);
    if (!match) {
      const word = body.split(/\s+/)[0] ?? body;
      index.issues.push([token.start, token.end, `Unknown suppression directive '${word}'.`]);
      continue;
    }
    const rawVerb = (match[1] ?? "").replace(/^-/, "").toLowerCase();
    const verb = rawVerb as Directive["verb"];
    const [codes, problems] = parseCodes(match[2] ?? "", knownCodes);
    for (const problem of problems) {
      index.issues.push([token.start, token.end, problem]);
    }
    const directive: Directive = {
      verb,
      codes,
      line: line.index,
      start: token.start,
      end: token.end,
    };
    index.directives.push(directive);
    if (line.kind === LineKind.COMMENT) {
      directiveLines.add(line.index);
    }
    if (verb === "") {
      index.ranges.push([line.start, line.end, codes]);
    } else if (verb === "next-line") {
      pendingNext.push(directive);
    } else if (verb === "file") {
      if (firstCodeLine !== null && line.index > firstCodeLine) {
        index.issues.push([
          token.start,
          token.end,
          "'@prettyvba-ignore-file must come before the first line of code.",
        ]);
        continue;
      }
      if (codes === null) {
        index.fileAll = true;
      } else {
        for (const c of codes) index.fileCodes.add(c);
      }
    } else if (verb === "start") {
      openRegions.push(directive);
    } else {
      if (openRegions.length === 0) {
        index.issues.push([
          token.start,
          token.end,
          "'@prettyvba-ignore-end has no matching -start.",
        ]);
        continue;
      }
      const opened = openRegions.pop()!;
      index.ranges.push([doc.lines[opened.line]!.start, line.end, opened.codes]);
    }
  }

  for (const directive of pendingNext) {
    const target = nextTargetLine(doc, directive.line, directiveLines);
    if (target === null) {
      index.issues.push([
        directive.start,
        directive.end,
        "'@prettyvba-ignore-next-line has no line after it.",
      ]);
      continue;
    }
    index.ranges.push([doc.lines[target]!.start, doc.lines[target]!.end, directive.codes]);
  }

  for (const opened of openRegions) {
    index.issues.push([
      opened.start,
      opened.end,
      "'@prettyvba-ignore-start is never closed with -end.",
    ]);
    index.ranges.push([doc.lines[opened.line]!.start, doc.text.length, opened.codes]);
  }

  return index;
}
