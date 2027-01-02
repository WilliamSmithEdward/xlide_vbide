/*
 * Fixed-point Code Style formatting pipeline, safety verification, selection formatting,
 * and surgical line-commit auto-styling.
 */

import { alignAsBlockAtLine } from "../alignas.js";
import { instantiateRules, resolveCodeStyleSettings, type CodeStyleConfig } from "./config.js";
import { bisectRight, Document, splitHeader } from "./document.js";
import {
  detectNewline,
  FormatContext,
  KNOWN_RULE_CODES,
  Origin,
  type Finding,
  type Rule,
} from "./rules/index.js";
import { firstDifferenceDocs, SafetyError } from "./safety.js";
import { DIRECTIVE_CODE, scanSuppressions } from "./suppression.js";

export { SafetyError };

export const MAX_PASSES = 4;

export class UnstableFormattingError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "UnstableFormattingError";
  }
}

export interface Violation {
  readonly line: number;
  readonly column: number;
  readonly endLine: number;
  readonly endColumn: number;
  readonly rule: string;
  readonly message: string;
  readonly fixable: boolean;
}

export interface FormatResult {
  readonly source: string;
  readonly output: string;
  readonly violations: readonly Violation[];
  readonly changed: boolean;
  readonly appliedRules: readonly string[];
  readonly safetyRefused?: string;
}

class Stage {
  private readonly oldStarts: number[] = [];
  private readonly oldEnds: number[] = [];
  private readonly newStarts: number[] = [];
  private readonly newEnds: number[] = [];

  constructor(fixes: readonly Finding[]) {
    let delta = 0;
    for (const fix of fixes) {
      const repl = fix.replacement ?? "";
      const newStart = fix.start + delta;
      this.oldStarts.push(fix.start);
      this.oldEnds.push(fix.end);
      this.newStarts.push(newStart);
      this.newEnds.push(newStart + repl.length);
      delta += repl.length - (fix.end - fix.start);
    }
  }

  back(pos: number): number {
    const i = bisectRight(this.newStarts, pos) - 1;
    if (i < 0) return pos;
    if (pos < this.newEnds[i]! || pos === this.newStarts[i]!) {
      const inside = pos - this.newStarts[i]!;
      return this.oldStarts[i]! + Math.min(inside, this.oldEnds[i]! - this.oldStarts[i]!);
    }
    return this.oldEnds[i]! + (pos - this.newEnds[i]!);
  }
}

function applyFixes(text: string, fixes: readonly Finding[]): string {
  const parts: string[] = [];
  let cursor = 0;
  for (const fix of fixes) {
    parts.push(text.slice(cursor, fix.start));
    parts.push(fix.replacement ?? "");
    cursor = fix.end;
  }
  parts.push(text.slice(cursor));
  return parts.join("");
}

function nonOverlapping(fixes: Finding[]): Finding[] {
  fixes.sort((a, b) => a.start - b.start || a.end - b.end);
  const kept: Finding[] = [];
  let lastEnd = -1;
  for (const fix of fixes) {
    if (kept.length > 0 && fix.start < lastEnd) continue;
    const prev = kept[kept.length - 1];
    if (prev && fix.start === lastEnd && fix.end === lastEnd && prev.start === prev.end) {
      continue;
    }
    kept.push(fix);
    lastEnd = fix.end;
  }
  return kept;
}

interface PendingViolation {
  readonly rule: string;
  readonly message: string;
  readonly start: number;
  readonly end: number;
  readonly stage: number;
  readonly fixable: boolean;
  readonly group: string | undefined;
}

function toOriginal(pos: number, stages: readonly Stage[], count: number = stages.length): number {
  let cur = pos;
  for (let i = count - 1; i >= 0; i--) {
    cur = stages[i]!.back(cur);
  }
  return cur;
}

function computeLineStarts(text: string): number[] {
  const starts: number[] = [0];
  let i = 0;
  const n = text.length;
  while (i < n) {
    const c = text[i]!;
    if (c === "\r") {
      i += i + 1 < n && text[i + 1] === "\n" ? 2 : 1;
      starts.push(i);
      continue;
    }
    if (c === "\n") {
      i++;
      starts.push(i);
      continue;
    }
    i++;
  }
  return starts;
}

function lineCol(starts: readonly number[], pos: number): [number, number] {
  const index = Math.max(0, bisectRight(starts, pos) - 1);
  return [index + 1, pos - starts[index]! + 1];
}

function convertNewlines(text: string, newline: string): string {
  return text.replace(/\r\n|\r|\n/g, newline);
}

export interface PipelineOptions {
  checkSafety?: boolean;
  /** When false, skips violation offset mapping and sorting (faster for live formatting/Enter). */
  collectViolations?: boolean;
  headerNewline?: string | null;
  /** Optional predicate restricting fixable edits to a specific offset span in current text. */
  allowFix?: (finding: Finding, doc: Document) => boolean;
  /** Optional hook notified with the exact non-overlapping fixes applied in a rule step. */
  onAppliedFixes?: (fixes: readonly Finding[], doc: Document) => void;
}

export function runPipeline(
  text: string,
  rules: readonly Rule[],
  context: FormatContext,
  knownCodes: ReadonlySet<string> = KNOWN_RULE_CODES,
  options: PipelineOptions = {},
): FormatResult {
  const checkSafety = options.checkSafety !== false;
  const collectViolations = options.collectViolations !== false;
  const headerNewline = options.headerNewline ?? null;
  const allowFix = options.allowFix;

  const [header, body] = splitHeader(text);
  let headerChanged = false;
  let newHeader = header;
  if (headerNewline !== null && header.length > 0) {
    const converted = convertNewlines(header, headerNewline);
    headerChanged = converted !== header;
    newHeader = converted;
  }

  const stages: Stage[] = [];
  const pending: PendingViolation[] = [];
  const appliedRulesSet = new Set<string>();
  let current = body;
  const initialDoc = new Document(current);
  let doc = initialDoc;
  let suppressions = scanSuppressions(doc, knownCodes);

  const back = (pos: number): number => toOriginal(pos, stages, stages.length);

  let settled = false;
  for (let passNumber = 0; passNumber < MAX_PASSES; passNumber++) {
    let changed = false;
    for (const rule of rules) {
      context.origin = new Origin(body, stages.length > 0 ? back : null);
      const findings = [...rule.run(doc)];
      const fixes: Finding[] = [];
      for (const finding of findings) {
        if (
          rule.code !== DIRECTIVE_CODE &&
          suppressions.suppresses(rule.code, finding.start, finding.end)
        ) {
          continue;
        }
        if (finding.replacement === null) {
          if (collectViolations && passNumber === 0) {
            pending.push({
              rule: rule.code,
              message: finding.message,
              start: finding.start,
              end: finding.end,
              stage: stages.length,
              fixable: false,
              group: finding.group,
            });
          }
          continue;
        }
        if (allowFix && !allowFix(finding, doc)) {
          continue;
        }
        if (current.slice(finding.start, finding.end) === finding.replacement) {
          continue;
        }
        fixes.push(finding);
      }
      const kept = nonOverlapping(fixes);
      if (kept.length === 0) continue;
      options.onAppliedFixes?.(kept, doc);
      appliedRulesSet.add(rule.code);
      if (collectViolations) {
        for (const fix of kept) {
          pending.push({
            rule: rule.code,
            message: fix.message,
            start: fix.start,
            end: fix.end,
            stage: stages.length,
            fixable: true,
            group: fix.group,
          });
        }
      }
      current = applyFixes(current, kept);
      stages.push(new Stage(kept));
      doc = new Document(current);
      suppressions = scanSuppressions(doc, knownCodes);
      changed = true;
    }
    if (!changed) {
      settled = true;
      break;
    }
  }

  if (!settled) {
    throw new UnstableFormattingError(
      `the rules did not settle after ${MAX_PASSES} passes; the last pass still changed the text`,
    );
  }

  if (checkSafety && current !== body) {
    const difference = firstDifferenceDocs(initialDoc, doc, {
      allowOptionExplicit: appliedRulesSet.has("option-explicit"),
      allowNextVariable: appliedRulesSet.has("next-variable"),
      allowDeclarationHoisting: appliedRulesSet.has("declaration-placement"),
    });
    if (difference !== null) {
      throw new SafetyError(`formatting would change the code's meaning (${difference})`);
    }
  }

  const violations: Violation[] = [];
  if (collectViolations) {
    const lineStarts = computeLineStarts(text);
    const offset = header.length;
    const reportedGroups = new Set<string>();

    if (headerChanged && headerNewline !== null) {
      const name = headerNewline === "\r\n" ? "CRLF" : headerNewline === "\n" ? "LF" : "CR";
      appliedRulesSet.add("line-endings");
      pending.unshift({
        rule: "line-endings",
        message: `Use ${name} line endings throughout.`,
        start: -header.length,
        end: -header.length,
        stage: 0,
        fixable: true,
        group: "line-endings",
      });
    }

    for (const item of pending) {
      if (item.group !== undefined) {
        const key = `${item.rule}\0${item.group}`;
        if (reportedGroups.has(key)) continue;
        reportedGroups.add(key);
      }
      const start = toOriginal(item.start, stages, item.stage);
      let end = toOriginal(item.end, stages, item.stage);
      if (end < start) end = start;
      const [line, column] = lineCol(lineStarts, offset + start);
      const [endLine, endColumn] = lineCol(lineStarts, offset + end);
      violations.push({
        line,
        column,
        endLine,
        endColumn,
        rule: item.rule,
        message: item.message,
        fixable: item.fixable,
      });
    }

    violations.sort(
      (a, b) =>
        a.line - b.line ||
        a.column - b.column ||
        a.endLine - b.endLine ||
        a.endColumn - b.endColumn ||
        (a.rule < b.rule ? -1 : a.rule > b.rule ? 1 : 0),
    );
  } else if (headerChanged && headerNewline !== null) {
    appliedRulesSet.add("line-endings");
  }

  const output = newHeader + current;
  return {
    source: text,
    output,
    violations,
    changed: output !== text,
    appliedRules: [...appliedRulesSet],
  };
}

export interface FormatSourceOptions {
  /** Force spaces (required for live VBE modules because VBE expands tabs on write). */
  forceSpaces?: boolean;
  /** Module kind for declaration scoping ("standard" | "class" | "form" | "document"). */
  moduleKind?: string | null;
  /** Throw on SafetyError / UnstableFormattingError instead of returning safe fallback. */
  throwOnError?: boolean;
  /** Restrict formatting to only this subset of rule codes. */
  onlyRules?: ReadonlySet<string>;
  /** Set false when caller does not inspect `result.violations` (faster). */
  collectViolations?: boolean;
}

/**
 * Formats a VBA module using the given CodeStyleConfig.
 * By default catches SafetyError / UnstableFormattingError and returns the input untouched with
 * `safetyRefused` populated so user code is never lost.
 */
export function formatVbaCodeStyle(
  source: string,
  config: CodeStyleConfig,
  options: FormatSourceOptions = {},
): FormatResult {
  if (config.enabled === false) {
    return {
      source,
      output: source,
      violations: [],
      changed: false,
      appliedRules: [],
    };
  }
  const resolved = resolveCodeStyleSettings(config);
  const newline = detectNewline(source, resolved.lineEnding);
  const context = new FormatContext({
    indentWidth: resolved.indentWidth,
    indentStyle: options.forceSpaces ? "space" : resolved.indentStyle,
    tabWidth: resolved.tabWidth,
    lineEnding: resolved.lineEnding,
    moduleKind: options.moduleKind ?? null,
    hosts: resolved.hosts,
    knownCodes: KNOWN_RULE_CODES,
    ruleSettings: resolved.rules,
    newline,
  });
  const rules = instantiateRules(resolved, context, options.onlyRules);
  const headerNewline =
    resolved.rules["line-endings"] !== undefined &&
    (!options.onlyRules || options.onlyRules.has("line-endings"))
      ? newline
      : null;

  try {
    return runPipeline(source, rules, context, KNOWN_RULE_CODES, {
      checkSafety: true,
      collectViolations: options.collectViolations !== false,
      headerNewline,
    });
  } catch (err) {
    if (options.throwOnError) throw err;
    const message = err instanceof Error ? err.message : String(err);
    return {
      source,
      output: source,
      violations: [],
      changed: false,
      appliedRules: [],
      safetyRefused: message,
    };
  }
}

/**
 * Formats 1-based inclusive line range `[startLine..endLine]` within `source` in full module context.
 * Returns the replacement text for those lines, or `null` if unchanged or refused.
 */
export function formatVbaSelectionCodeStyle(
  source: string,
  startLine: number,
  endLine: number,
  config: CodeStyleConfig,
  options: FormatSourceOptions = {},
): string | null {
  if (config.enabled === false) {
    return null;
  }
  const eol = source.includes("\r\n") ? "\r\n" : "\n";
  const lines = source.split(/\r?\n/);
  if (startLine < 1 || endLine < startLine || endLine > lines.length) {
    return null;
  }

  // Format in module context using selection-safe rules (excluding whole-file/cross-procedure structural rules).
  const resolved = resolveCodeStyleSettings(config);
  const selectionExcluded = new Set([
    "blank-lines",
    "end-of-file",
    "line-endings",
    "option-explicit",
    "declaration-placement",
  ]);
  const allowed = new Set<string>();
  for (const code of Object.keys(resolved.rules)) {
    if (!selectionExcluded.has(code)) {
      if (!options.onlyRules || options.onlyRules.has(code)) {
        allowed.add(code);
      }
    }
  }
  if (allowed.size === 0) return null;

  const newline = detectNewline(source, resolved.lineEnding);
  const context = new FormatContext({
    indentWidth: resolved.indentWidth,
    indentStyle: options.forceSpaces ? "space" : resolved.indentStyle,
    tabWidth: resolved.tabWidth,
    lineEnding: resolved.lineEnding,
    moduleKind: options.moduleKind ?? null,
    hosts: resolved.hosts,
    knownCodes: KNOWN_RULE_CODES,
    ruleSettings: resolved.rules,
    newline,
  });

  // Restrict every fix strictly to physical lines inside [startLine..endLine] (0-based [startLine-1..endLine-1]).
  const [header] = splitHeader(source);
  const headerLines = header.length > 0 ? header.split(/\r\n|\r|\n/).length - 1 : 0;
  const targetStart0 = startLine - 1 - headerLines;
  const targetEnd0 = endLine - 1 - headerLines;
  if (targetEnd0 < 0) return null;
  let currentEnd0 = targetEnd0;

  const rules = instantiateRules(resolved, context, allowed);
  try {
    const result = runPipeline(source, rules, context, KNOWN_RULE_CODES, {
      checkSafety: true,
      collectViolations: false,
      headerNewline: null,
      allowFix: (finding, doc) => {
        const sLine = doc.physicalLineOf(finding.start);
        const eLine = doc.physicalLineOf(Math.max(finding.start, finding.end - 1));
        return sLine >= Math.max(0, targetStart0) && eLine <= currentEnd0;
      },
      onAppliedFixes: (kept, doc) => {
        // Update selection end once per rule step from the fixes actually applied, never mid-pass.
        for (const fix of kept) {
          const oldText = doc.text.slice(fix.start, fix.end);
          const newText = fix.replacement ?? "";
          const oldBreaks = (oldText.match(/\r\n|\r|\n/g) ?? []).length;
          const newBreaks = (newText.match(/\r\n|\r|\n/g) ?? []).length;
          currentEnd0 += newBreaks - oldBreaks;
        }
      },
    });
    if (!result.changed) return null;
    const outLines = result.output.split(/\r?\n/);
    const sliceEnd = Math.min(outLines.length, currentEnd0 + headerLines + 1);
    return outLines.slice(startLine - 1, sliceEnd).join(eol);
  } catch {
    return null;
  }
}

export interface LineCommitPatch {
  readonly startLine: number;
  readonly endLine: number;
  readonly text: string;
}

const PROC_HEADER_LINE_RE =
  /^[ \t\u3000]*(?:(?:public|private|friend|static)[ \t\u3000]+)*(?:sub|function|property[ \t\u3000]+(?:get|let|set))(?![\p{L}\p{M}\p{N}_])/iu;
const PROC_END_LINE_RE =
  /^[ \t\u3000]*end[ \t\u3000]+(?:sub|function|property)(?![\p{L}\p{M}\p{N}_])/iu;
const TYPE_HEADER_LINE_RE =
  /^[ \t\u3000]*(?:(?:public|private)[ \t\u3000]+)?type(?![\p{L}\p{M}\p{N}_])/iu;
const TYPE_END_LINE_RE = /^[ \t\u3000]*end[ \t\u3000]+type(?![\p{L}\p{M}\p{N}_])/iu;
const AS_KEYWORD_LINE_RE = /(?<![\p{L}\p{M}\p{N}_])as(?![\p{L}\p{M}\p{N}_])/iu;
const LINE_CONT_END_RE = /[ \t\u3000]_[ \t\u3000]*$/;
const MODULE_DECL_HEADER_RE =
  /^[ \t\u3000]*(?:public|private|friend|global|static|dim|const|declare|event|enum|type|#const)(?![\p{L}\p{M}\p{N}_])/iu;
const ENUM_START_LINE_RE =
  /^[ \t\u3000]*(?:(?:public|private)[ \t\u3000]+)?enum(?![\p{L}\p{M}\p{N}_])/iu;
const ENUM_END_LINE_RE = /^[ \t\u3000]*end[ \t\u3000]+enum(?![\p{L}\p{M}\p{N}_])/iu;
const PROC_SYNTHETIC_HEADER_RE =
  /^[ \t\u3000]*((?:(?:public|private|friend|static)[ \t\u3000]+)*(?:sub|function|property[ \t\u3000]+(?:get|let|set))[ \t\u3000]+[\p{L}_][\p{L}\p{M}\p{N}_]*[%&^!#@$]?)/iu;
const INLINE_PROC_END_RE =
  /:[ \t\u3000]*end[ \t\u3000]+(?:sub|function|property)(?![\p{L}\p{M}\p{N}_])/iu;

/**
 * Extracts compact module-level declarations and sibling procedure/type/enum headers outside
 * `[sliceStart0..sliceEnd0]` so procedure-scoped `identifier-case` on Enter sees module variables,
 * constants, `#Const`, and sibling procedures with exact Format-on-Save parity while keeping
 * Enter latency near ~1-2ms even on 10,000-line modules (#673).
 */
function buildAmbientDeclarationsPreamble(
  lines: readonly string[],
  sliceStart0: number,
  sliceEnd0: number,
): string[] {
  const preamble: string[] = [];
  let inProc = false;
  let inTypeOrEnum = false;
  let inContinuation = false;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!;
    const insideSlice = i >= sliceStart0 && i <= sliceEnd0;

    if (inContinuation) {
      if (!insideSlice && !inProc) {
        preamble.push(line);
      }
      inContinuation = LINE_CONT_END_RE.test(line);
      continue;
    }

    if (PROC_HEADER_LINE_RE.test(line)) {
      const closedOnSameLine = INLINE_PROC_END_RE.test(line);
      inProc = !closedOnSameLine;
      if (!insideSlice) {
        // Emit a minimal closed synthetic procedure signature (`Public Sub Name()` + `End Sub`)
        // so collectDeclarations records the procedure's canonical spelling even when the real
        // header spans multiple `_`-continued parameter lines or closes inline on the same line.
        const endKw = /\bfunction\b/i.test(line)
          ? "End Function"
          : /\bproperty\b/i.test(line)
            ? "End Property"
            : "End Sub";
        const sigMatch = PROC_SYNTHETIC_HEADER_RE.exec(line);
        if (sigMatch) {
          preamble.push(`${sigMatch[1]}()`, endKw);
        }
      }
      inContinuation = !closedOnSameLine && LINE_CONT_END_RE.test(line);
      continue;
    }
    if (PROC_END_LINE_RE.test(line)) {
      inProc = false;
      continue;
    }
    if (inProc) {
      continue;
    }

    if (TYPE_HEADER_LINE_RE.test(line) || ENUM_START_LINE_RE.test(line)) {
      inTypeOrEnum = true;
      if (!insideSlice) preamble.push(line);
      continue;
    }
    if (TYPE_END_LINE_RE.test(line) || ENUM_END_LINE_RE.test(line)) {
      if (!insideSlice && inTypeOrEnum) preamble.push(line);
      inTypeOrEnum = false;
      continue;
    }

    if (!insideSlice && (inTypeOrEnum || MODULE_DECL_HEADER_RE.test(line))) {
      preamble.push(line);
      inContinuation = LINE_CONT_END_RE.test(line);
    }
  }

  return preamble;
}

/**
 * Walks backward from `startIdx` across any stacked `'@xlide-style-ignore*` directives and
 * intervening blank lines so `scanSuppressions`'s `nextTargetLine` semantics match whole-file
 * formatting on Enter (#673).
 */
function expandLeadingSuppressions(lines: readonly string[], startIdx: number): number {
  let cur = startIdx;
  while (cur > 0) {
    let probe = cur - 1;
    while (probe > 0 && lines[probe]!.trim().length === 0) {
      probe--;
    }
    if (lines[probe]!.toLowerCase().includes("@xlide-style-ignore")) {
      cur = probe;
    } else {
      break;
    }
  }
  return cur;
}

/**
 * Finds the 0-based inclusive `[sliceStart, sliceEnd]` window for the enclosing procedure (or
 * module declarations block / Type / Enum block) containing `targetIdx`, keeping Enter-keystroke
 * work strictly proportional to a single procedure instead of the whole module.
 */
function findLocalScopeSlice(lines: readonly string[], targetIdx: number): [number, number] {
  let start = 0;
  for (let i = targetIdx; i >= 0; i--) {
    const line = lines[i]!;
    if (
      PROC_HEADER_LINE_RE.test(line) ||
      TYPE_HEADER_LINE_RE.test(line) ||
      ENUM_START_LINE_RE.test(line)
    ) {
      start = i;
      break;
    }
    if (
      i < targetIdx &&
      (PROC_END_LINE_RE.test(line) || TYPE_END_LINE_RE.test(line) || ENUM_END_LINE_RE.test(line))
    ) {
      start = i + 1;
      break;
    }
  }
  let end = lines.length - 1;
  for (let i = targetIdx; i < lines.length; i++) {
    const line = lines[i]!;
    if (PROC_END_LINE_RE.test(line) || TYPE_END_LINE_RE.test(line) || ENUM_END_LINE_RE.test(line)) {
      end = i;
      break;
    }
    if (
      i > targetIdx &&
      (PROC_HEADER_LINE_RE.test(line) ||
        TYPE_HEADER_LINE_RE.test(line) ||
        ENUM_START_LINE_RE.test(line))
    ) {
      end = i - 1;
      break;
    }
  }
  start = expandLeadingSuppressions(lines, start);
  return [start, end];
}

/**
 * Surgically auto-styles the line just committed with Enter (and its contiguous declaration
 * block if `align-declarations` is selectively active for line commit), running ONLY rules
 * that are both enabled in `config` AND opted into `config.autoStyle.lineCommitRules`.
 *
 * Scopes formatting to the local enclosing procedure / logical line window whenever module-wide
 * identifier scoping is not required so Enter stays under ~1-2ms even in 10,000-line modules.
 */
export function autoStyleCommittedLine(
  source: string,
  committedLine: number,
  config: CodeStyleConfig,
): LineCommitPatch | null {
  if (
    config.enabled === false ||
    !config.autoStyle.onLineCommit ||
    config.autoStyle.lineCommitRules.length === 0
  ) {
    return null;
  }
  const eol = source.includes("\r\n") ? "\r\n" : "\n";
  const lines = source.split(/\r?\n/);
  if (committedLine < 1 || committedLine > lines.length) {
    return null;
  }

  const resolved = resolveCodeStyleSettings(config);
  const activeCommitRules = new Set<string>();
  for (const code of config.autoStyle.lineCommitRules) {
    if (resolved.rules[code] !== undefined) {
      activeCommitRules.add(code);
    }
  }
  if (activeCommitRules.size === 0) {
    return null;
  }

  const committedText = lines[committedLine - 1]!;
  // Never strip whitespace-only blank lines on Enter: XLIDE keeps trimAutoWhitespace disabled
  // so pressing Enter twice inside an indented block preserves the blank line's indent like
  // VBE7. Whole-document Format / Format on Save still applies trailing-whitespace blank-lines.
  if (committedText.trim().length === 0) {
    return null;
  }

  const lineRules = new Set<string>();
  for (const code of activeCommitRules) {
    if (code !== "align-declarations") {
      lineRules.add(code);
    }
  }
  // Only run align-declarations on Enter when the committed line itself contains an `As` keyword
  // (avoids scanning and accidentally rewriting unrelated Dim blocks above ordinary statements).
  const runAlign =
    activeCommitRules.has("align-declarations") && AS_KEYWORD_LINE_RE.test(committedText);

  if (lineRules.size === 0 && !runAlign) {
    return null;
  }

  // Decide minimal window: full module ONLY when identifier-case with scope="module" is active
  // or a file-level/block suppression directive exists outside the local window.
  const lowerSource = source.toLowerCase();
  const hasSuppressionDirective = lowerSource.includes("@xlide-style-ignore");
  const needsModuleScope =
    (lineRules.has("identifier-case") &&
      resolved.rules["identifier-case"]?.["scope"] === "module") ||
    lowerSource.includes("@xlide-style-ignore-start") ||
    lowerSource.includes("@xlide-style-ignore-file");

  let sliceStart0 = 0;
  let sliceEnd0 = lines.length - 1;
  if (!needsModuleScope) {
    const needsProcedureScope =
      runAlign ||
      lineRules.has("indent") ||
      lineRules.has("continuation-indent") ||
      lineRules.has("identifier-case") ||
      lineRules.has("trailing-comments");
    if (needsProcedureScope) {
      [sliceStart0, sliceEnd0] = findLocalScopeSlice(lines, committedLine - 1);
    } else {
      // Pure single-line rules: expand only across immediate `_` continuations and leading ignore directives.
      sliceStart0 = committedLine - 1;
      sliceEnd0 = committedLine - 1;
      while (sliceStart0 > 0 && LINE_CONT_END_RE.test(lines[sliceStart0 - 1]!)) {
        sliceStart0--;
      }
      sliceStart0 = expandLeadingSuppressions(lines, sliceStart0);
      while (sliceEnd0 + 1 < lines.length && LINE_CONT_END_RE.test(lines[sliceEnd0]!)) {
        sliceEnd0++;
      }
    }
  }

  const origSlice = lines.slice(sliceStart0, sliceEnd0 + 1);
  const workLines = [...origSlice];
  const localCommitted = committedLine - sliceStart0; // 1-based inside slice
  let minTouched = localCommitted;
  let maxTouched = localCommitted;

  // 1. Run non-alignment line-commit rules strictly on `localCommitted`.
  if (lineRules.size > 0) {
    const ambientPreamble =
      !needsModuleScope && lineRules.has("identifier-case")
        ? buildAmbientDeclarationsPreamble(lines, sliceStart0, sliceEnd0)
        : [];
    const evalText =
      ambientPreamble.length > 0
        ? [...ambientPreamble, ...workLines].join(eol)
        : workLines.join(eol);
    const evalLine = localCommitted + ambientPreamble.length;
    const formattedLine = formatVbaSelectionCodeStyle(evalText, evalLine, evalLine, config, {
      forceSpaces: true,
      onlyRules: lineRules,
    });
    if (formattedLine !== null) {
      const replacementLines = formattedLine.split(/\r?\n/);
      workLines.splice(localCommitted - 1, 1, ...replacementLines);
      maxTouched = localCommitted + replacementLines.length - 1;
    }
  }

  // 2. If `align-declarations` is active for line commit and line holds `As`, align contiguous block.
  if (runAlign) {
    const alignOpts = resolved.rules["align-declarations"]!;
    const style = String(alignOpts["style"] ?? "compact");
    if (style === "column") {
      let alignSuppressed = false;
      let columnSuppressions: ReturnType<typeof scanSuppressions> | null = null;
      let fullDocForAlign: Document | null = null;
      let hdrLinesForAlign = 0;
      if (hasSuppressionDirective) {
        const [hdr, body] = splitHeader(source);
        hdrLinesForAlign = hdr.length > 0 ? hdr.split(/\r\n|\r|\n/).length - 1 : 0;
        fullDocForAlign = new Document(body);
        columnSuppressions = scanSuppressions(fullDocForAlign, KNOWN_RULE_CODES);
        const targetDocLine = fullDocForAlign.lines[committedLine - 1 - hdrLinesForAlign];
        if (
          targetDocLine &&
          columnSuppressions.suppresses(
            "align-declarations",
            targetDocLine.start,
            targetDocLine.end,
          )
        ) {
          alignSuppressed = true;
        }
      }
      const patch = alignSuppressed
        ? null
        : alignAsBlockAtLine(workLines.join(eol), maxTouched, {
            style: "column",
            maxEndLine: maxTouched,
          });
      if (patch) {
        const patchLines = patch.text.split(/\r?\n/);
        // Preserve any suppressed sibling Dim line above the committed line verbatim (#673).
        if (columnSuppressions && !columnSuppressions.empty && fullDocForAlign) {
          for (let idx = 0; idx < patchLines.length; idx++) {
            const sliceLine1 = patch.startLine + idx;
            const origDocLineIdx =
              sliceLine1 < localCommitted
                ? sliceStart0 + (sliceLine1 - 1) - hdrLinesForAlign
                : committedLine - 1 - hdrLinesForAlign;
            const docLine = fullDocForAlign.lines[origDocLineIdx];
            if (
              docLine &&
              columnSuppressions.suppresses("align-declarations", docLine.start, docLine.end)
            ) {
              patchLines[idx] = workLines[sliceLine1 - 1]!;
            }
          }
        }
        workLines.splice(patch.startLine - 1, patch.endLine - patch.startLine + 1, ...patchLines);
        minTouched = Math.min(minTouched, patch.startLine);
        maxTouched = Math.max(maxTouched, patch.endLine);
      }
    } else {
      // Bound compact alignment strictly to the contiguous declaration run ending at `maxTouched`
      // so pressing Enter on a non-declaration line (e.g. a Sub header) never touches unrelated Dims.
      const declTargetIndent = /^[ \t\u3000]*/.exec(workLines[maxTouched - 1] ?? "")?.[0] ?? "";
      let blockStart = maxTouched - 1;
      while (
        blockStart > 0 &&
        workLines[blockStart - 1]!.trim().length > 0 &&
        (/^[ \t\u3000]*/.exec(workLines[blockStart - 1]!)?.[0] ?? "") === declTargetIndent &&
        AS_KEYWORD_LINE_RE.test(workLines[blockStart - 1]!)
      ) {
        blockStart--;
      }
      const scopedEnd = maxTouched;
      const alignedBlock = formatVbaSelectionCodeStyle(
        workLines.join(eol),
        blockStart + 1,
        scopedEnd,
        config,
        { forceSpaces: true, onlyRules: new Set(["align-declarations"]) },
      );
      if (alignedBlock !== null) {
        workLines.splice(blockStart, scopedEnd - blockStart, ...alignedBlock.split(/\r?\n/));
        minTouched = Math.min(minTouched, blockStart + 1);
        maxTouched = Math.max(maxTouched, scopedEnd);
      }
    }
  }

  const lineDelta = workLines.length - origSlice.length;
  const origEnd = Math.min(origSlice.length, maxTouched - lineDelta);

  // Trim unchanged leading/trailing lines inside [minTouched..origEnd].
  let firstDiff = minTouched - 1;
  let lastOrigDiff = origEnd - 1;
  let lastNewDiff = maxTouched - 1;
  while (
    firstDiff <= lastOrigDiff &&
    firstDiff <= lastNewDiff &&
    origSlice[firstDiff] === workLines[firstDiff]
  ) {
    firstDiff++;
  }
  while (
    lastOrigDiff >= firstDiff &&
    lastNewDiff >= firstDiff &&
    origSlice[lastOrigDiff] === workLines[lastNewDiff]
  ) {
    lastOrigDiff--;
    lastNewDiff--;
  }
  if (firstDiff > lastOrigDiff && firstDiff > lastNewDiff) {
    return null;
  }

  return {
    startLine: sliceStart0 + firstDiff + 1,
    endLine: sliceStart0 + Math.max(firstDiff + 1, lastOrigDiff + 1),
    text: workLines.slice(firstDiff, lastNewDiff + 1).join(eol),
  };
}
