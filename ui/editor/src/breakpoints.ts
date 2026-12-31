/*
 * Project-wide breakpoint store tracking known breakpoints across modules visited in the session.
 *
 * Pure data structure (no Monaco or DOM imports) so it can be unit-tested directly. Updated by
 * BridgeDebugger whenever the host pushes `setBreakpoints` for the active module, and pruned when
 * projects or modules close.
 */

import { compareLocaleStrings } from "./i18n.js";

export type HitCountMode = "gte" | "eq" | "mod";

export interface BreakpointRule {
  condition?: string;
  hitCount?: number;
  hitCountMode?: HitCountMode;
  logMessage?: string;
}

export interface BreakpointEntry {
  project: string | null;
  module: string;
  line: number;
  text: string;
  enabled?: boolean;
  condition?: string;
  hitCount?: number;
  hitCountMode?: HitCountMode;
  logMessage?: string;
  hits?: number;
}

export interface PersistedBreakpointRecord {
  project: string | null;
  module: string;
  line: number;
  text: string;
  enabled?: boolean;
  condition?: string;
  hitCount?: number;
  hitCountMode?: HitCountMode;
  logMessage?: string;
}

export type PersistedBreakpointsMap = Record<string, PersistedBreakpointRecord[]>;

export type BreakpointRuleValidationResult =
  | { readonly ok: true; readonly rule: BreakpointRule }
  | {
      readonly ok: false;
      readonly field: "condition" | "hitCount" | "logMessage";
      readonly errorKey: string;
    };

function checkVbaQuotesAndParens(
  expr: string,
  forbidBracesOutsideQuotes: boolean,
):
  | "ui.vbide.breakpoints.errUnbalancedQuotes"
  | "ui.vbide.breakpoints.errUnbalancedParens"
  | "ui.vbide.breakpoints.errConditionBraces"
  | null {
  let inString = false;
  let parenDepth = 0;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i]!;
    if (inString) {
      if (ch === '"') {
        if (i + 1 < expr.length && expr[i + 1] === '"') {
          i++;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === "'") {
      break;
    } else if (ch === "(") {
      parenDepth++;
    } else if (ch === ")") {
      parenDepth--;
      if (parenDepth < 0) {
        return "ui.vbide.breakpoints.errUnbalancedParens";
      }
    } else if (forbidBracesOutsideQuotes && (ch === "{" || ch === "}")) {
      return "ui.vbide.breakpoints.errConditionBraces";
    }
  }
  if (inString) {
    return "ui.vbide.breakpoints.errUnbalancedQuotes";
  }
  if (parenDepth !== 0) {
    return "ui.vbide.breakpoints.errUnbalancedParens";
  }
  return null;
}

/**
 * Parses a Hit Count input string (`"10"`, `">= 10"`, `"> 9"`, `"= 3"`, `"== 3"`, `"% 5"`, `"mod 5"`).
 */
export function parseHitCountInput(
  raw: string,
): { ok: true; hitCount?: number; hitCountMode?: HitCountMode } | { ok: false } {
  const trimmed = raw.trim();
  if (!trimmed) {
    return { ok: true };
  }
  const match = /^(>=|==|=|>|%|mod\b)\s*([1-9]\d{0,8}|\d+)$/i.exec(trimmed);
  if (match) {
    const op = match[1]!.toLowerCase();
    const num = Number.parseInt(match[2]!, 10);
    if (!Number.isSafeInteger(num)) {
      return { ok: false };
    }
    if (op === ">") {
      return num >= 0 ? { ok: true, hitCount: num + 1 } : { ok: false };
    }
    if (num < 1) {
      return { ok: false };
    }
    if (op === "=" || op === "==") {
      return { ok: true, hitCount: num, hitCountMode: "eq" };
    }
    if (op === "%" || op === "mod") {
      return { ok: true, hitCount: num, hitCountMode: "mod" };
    }
    return { ok: true, hitCount: num };
  }
  if (/^[1-9]\d{0,8}$/.test(trimmed)) {
    return { ok: true, hitCount: Number.parseInt(trimmed, 10) };
  }
  return { ok: false };
}

/** Formats a stored `(hitCount, hitCountMode)` pair back into `#bp-rule-hitcount` input text. */
export function formatHitCountInput(hitCount?: number, mode?: HitCountMode): string {
  if (!hitCount || hitCount < 1) {
    return "";
  }
  if (mode === "eq") {
    return `= ${hitCount}`;
  }
  if (mode === "mod") {
    return `% ${hitCount}`;
  }
  return String(hitCount);
}

/** Evaluates whether current runtime `hits` satisfies `(hitCount, hitCountMode)`. */
export function isHitCountSatisfied(hits: number, hitCount?: number, mode?: HitCountMode): boolean {
  if (!hitCount || hitCount < 1) {
    return true;
  }
  if (mode === "eq") {
    return hits === hitCount;
  }
  if (mode === "mod") {
    return hits > 0 && hits % hitCount === 0;
  }
  return hits >= hitCount;
}

/** Formats a list of breakpoints into a concise human/Markdown-friendly summary for clipboard copy. */
export function formatBreakpointListText(entries: readonly BreakpointEntry[]): string {
  if (entries.length === 0) {
    return "";
  }
  const multiProject =
    new Set(entries.map((e) => (e.project ?? "").trim().toLowerCase()).filter(Boolean)).size > 1;
  return entries
    .map((entry) => {
      const box = entry.enabled === false ? "[ ]" : "[x]";
      const loc =
        multiProject && entry.project
          ? `${entry.project}!${entry.module}:${entry.line}`
          : `${entry.module}:${entry.line}`;
      const rules: string[] = [];
      if (entry.condition) {
        rules.push(`if: ${entry.condition}`);
      }
      if (entry.hitCount !== undefined) {
        const op = entry.hitCountMode === "eq" ? "=" : entry.hitCountMode === "mod" ? "%" : ">=";
        rules.push(`hit ${op} ${entry.hitCount}`);
      }
      if (entry.logMessage) {
        rules.push(`log: ${entry.logMessage}`);
      }
      const stmt = entry.text.trim();
      const parts = [`${box} ${loc}`];
      if (stmt) {
        parts.push(stmt);
      }
      if (rules.length > 0) {
        parts.push(`[${rules.join(", ")}]`);
      }
      return parts.join("  ");
    })
    .join("\n");
}

/**
 * Pre-validates Condition, Hit Count, and Logpoint inputs before saving so syntax typos are
 * caught inline instead of failing silently during Break-Mode Immediate evaluation.
 */
export function validateBreakpointRule(input: {
  condition?: string;
  hitCountRaw?: string;
  logMessage?: string;
}): BreakpointRuleValidationResult {
  const parsedHits = parseHitCountInput(input.hitCountRaw ?? "");
  if (!parsedHits.ok) {
    return {
      ok: false,
      field: "hitCount",
      errorKey: "ui.vbide.breakpoints.errInvalidHitCount",
    };
  }
  const hitCount = parsedHits.hitCount;
  const hitCountMode =
    hitCount !== undefined && parsedHits.hitCountMode && parsedHits.hitCountMode !== "gte"
      ? parsedHits.hitCountMode
      : undefined;

  let cond = (input.condition ?? "").trim();
  if (cond.startsWith("?")) {
    cond = cond.slice(1).trimStart();
  }
  if (cond.length > 0) {
    const condErr = checkVbaQuotesAndParens(cond, true);
    if (condErr) {
      return { ok: false, field: "condition", errorKey: condErr };
    }
  }

  let logMsg = (input.logMessage ?? "").trim();
  if (/^debug\.print\s+/i.test(logMsg)) {
    logMsg = logMsg.replace(/^debug\.print\s+/i, "").trimStart();
  }
  if (logMsg.length > 0) {
    if (logMsg.startsWith('"')) {
      // Quoted VBA expression (possibly containing `& {expr}` outside quotes).
      let inStr = false;
      let parens = 0;
      for (let i = 0; i < logMsg.length; i++) {
        const ch = logMsg[i]!;
        if (inStr) {
          if (ch === '"') {
            if (logMsg[i + 1] === '"') i++;
            else inStr = false;
          }
          continue;
        }
        if (ch === '"') {
          inStr = true;
        } else if (ch === "'") {
          break;
        } else if (ch === "(") {
          parens++;
        } else if (ch === ")") {
          parens--;
          if (parens < 0) {
            return {
              ok: false,
              field: "logMessage",
              errorKey: "ui.vbide.breakpoints.errUnbalancedParens",
            };
          }
        } else if (ch === "{") {
          const close = logMsg.indexOf("}", i + 1);
          if (close < 0) {
            return {
              ok: false,
              field: "logMessage",
              errorKey: "ui.vbide.breakpoints.errUnbalancedBraces",
            };
          }
          const inner = logMsg.slice(i + 1, close).trim();
          if (!inner || inner.includes("{")) {
            return {
              ok: false,
              field: "logMessage",
              errorKey: "ui.vbide.breakpoints.errUnbalancedBraces",
            };
          }
          const innerErr = checkVbaQuotesAndParens(inner, true);
          if (innerErr) {
            return { ok: false, field: "logMessage", errorKey: innerErr };
          }
          i = close;
        } else if (ch === "}") {
          return {
            ok: false,
            field: "logMessage",
            errorKey: "ui.vbide.breakpoints.errUnbalancedBraces",
          };
        }
      }
      if (inStr) {
        return {
          ok: false,
          field: "logMessage",
          errorKey: "ui.vbide.breakpoints.errUnbalancedQuotes",
        };
      }
      if (parens !== 0) {
        return {
          ok: false,
          field: "logMessage",
          errorKey: "ui.vbide.breakpoints.errUnbalancedParens",
        };
      }
    } else if (logMsg.includes("{") || logMsg.includes("}")) {
      // IDE brace template (`Row {r}: {total + 1}`).
      for (let i = 0; i < logMsg.length; i++) {
        const ch = logMsg[i]!;
        if (ch === "{" && logMsg[i + 1] === "{") {
          i++;
          continue;
        }
        if (ch === "}" && logMsg[i + 1] === "}") {
          i++;
          continue;
        }
        if (ch === "}") {
          return {
            ok: false,
            field: "logMessage",
            errorKey: "ui.vbide.breakpoints.errUnbalancedBraces",
          };
        }
        if (ch === "{") {
          const close = logMsg.indexOf("}", i + 1);
          if (close < 0) {
            return {
              ok: false,
              field: "logMessage",
              errorKey: "ui.vbide.breakpoints.errUnbalancedBraces",
            };
          }
          const inner = logMsg.slice(i + 1, close).trim();
          if (!inner || inner.includes("{")) {
            return {
              ok: false,
              field: "logMessage",
              errorKey: "ui.vbide.breakpoints.errUnbalancedBraces",
            };
          }
          const innerErr = checkVbaQuotesAndParens(inner, true);
          if (innerErr) {
            return { ok: false, field: "logMessage", errorKey: innerErr };
          }
          i = close;
        }
      }
    } else {
      const plainErr = checkVbaQuotesAndParens(logMsg, false);
      if (plainErr) {
        return { ok: false, field: "logMessage", errorKey: plainErr };
      }
    }
  }

  return {
    ok: true,
    rule: {
      ...(cond ? { condition: cond } : {}),
      ...(hitCount !== undefined ? { hitCount } : {}),
      ...(hitCountMode ? { hitCountMode } : {}),
      ...(logMsg ? { logMessage: logMsg } : {}),
    },
  };
}

/** Resolves a persisted breakpoint's line against current module lines using statement-text anchoring. */
export function resolvePersistedBreakpointLine(
  modelLines: readonly string[],
  savedLine: number,
  savedText: string,
): number | null {
  if (modelLines.length === 0) {
    return null;
  }
  const flags = scanBreakableLines(modelLines);
  const trimmedSaved = savedText.trim();
  if (
    savedLine >= 1 &&
    savedLine <= modelLines.length &&
    flags[savedLine] === 1 &&
    (!trimmedSaved || modelLines[savedLine - 1]!.trim() === trimmedSaved)
  ) {
    return savedLine;
  }
  if (!trimmedSaved) {
    return null;
  }
  const lo = Math.max(1, savedLine - 15);
  const hi = Math.min(modelLines.length, savedLine + 15);
  const matches: number[] = [];
  for (let l = lo; l <= hi; l++) {
    if (flags[l] === 1 && modelLines[l - 1]!.trim() === trimmedSaved) {
      matches.push(l);
    }
  }
  return matches.length === 1 ? matches[0]! : null;
}

/** Finds the next (`direction = 1`) or previous (`direction = -1`) breakpoint around `current`, wrapping around. */
export function findAdjacentBreakpoint(
  entries: readonly BreakpointEntry[],
  current: { project: string | null; module: string; line: number } | null,
  direction: 1 | -1,
): BreakpointEntry | null {
  if (entries.length === 0) {
    return null;
  }
  if (!current) {
    return direction === 1 ? entries[0]! : entries[entries.length - 1]!;
  }

  const comparePos = (entry: BreakpointEntry): number => {
    const sameProj =
      !current.project || !entry.project
        ? (entry.project ?? "").toLowerCase() === (current.project ?? "").toLowerCase()
        : sameBreakpointProject(entry.project, current.project);
    if (!sameProj) {
      return compareLocaleStrings(entry.project ?? "", current.project ?? "");
    }
    const m = compareLocaleStrings(entry.module, current.module);
    if (m !== 0) {
      return m;
    }
    return entry.line - current.line;
  };

  if (direction === 1) {
    for (const entry of entries) {
      if (comparePos(entry) > 0) {
        return entry;
      }
    }
    return entries[0]!;
  }

  for (let i = entries.length - 1; i >= 0; i--) {
    const entry = entries[i]!;
    if (comparePos(entry) < 0) {
      return entry;
    }
  }
  return entries[entries.length - 1]!;
}

const FALSE_VBA_LITERALS = new Set([
  "false",
  "#false#",
  "falsch",
  "faux",
  "falso",
  "ложь",
  "いいえ",
  "伪",
  "거짓",
  "empty",
  "null",
]);

/** Evaluates a VBA Immediate `? <expr>` result string as a boolean truth value. */
export function isTruthyVbaResult(raw: string): boolean {
  const trimmed = raw.trim().toLowerCase();
  if (!trimmed || FALSE_VBA_LITERALS.has(trimmed)) {
    return false;
  }
  if (/^[-+]?0+(?:[.,]0+)?(?:e[-+]?\d+)?$/.test(trimmed)) {
    return false;
  }
  if (trimmed === "true" || trimmed === "#true#") {
    return true;
  }
  const normalizedNum = /^[-+]?\d+,\d+(?:e[-+]?\d+)?$/.test(trimmed)
    ? trimmed.replace(",", ".")
    : trimmed;
  const num = Number(normalizedNum);
  if (Number.isFinite(num)) {
    return num !== 0;
  }
  return true;
}

const PENDING_RULE_DEFAULT_TTL_MS = 5000;

function projectBasenameKey(project: string | null | undefined): string {
  const raw = (project ?? "").trim().toLowerCase();
  if (!raw) {
    return "";
  }
  const slash = Math.max(raw.lastIndexOf("\\"), raw.lastIndexOf("/"));
  return slash >= 0 ? raw.slice(slash + 1) : raw;
}

/**
 * True when two project identifiers name the same workbook (matching full projectId paths
 * against display basenames such as `Book1.xlsm`, case-insensitively).
 */
export function sameBreakpointProject(
  left: string | null | undefined,
  right: string | null | undefined,
): boolean {
  const a = (left ?? "").trim().toLowerCase();
  const b = (right ?? "").trim().toLowerCase();
  if (a === b) {
    return true;
  }
  if (!a || !b) {
    return false;
  }
  return projectBasenameKey(a) === projectBasenameKey(b);
}

/**
 * Compiles a logpoint input into a valid VBA `Debug.Print` argument list.
 *
 * Raw VBA expressions (`"Row " & r`, `total`, `r, total`) pass through untouched. Unquoted
 * brace templates (`total={total}`, `Row {r}: {total + 1}`) are compiled into safe `&`-joined
 * VBA expressions (`"total=" & (total)`) with `{{` / `}}` unescaped as literal braces.
 */
export function compileVbaLogpointExpression(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) {
    return "";
  }

  // Detect whether any unescaped `{expr}` placeholder sits outside VBA string literals.
  let inString = false;
  let hasOutsidePlaceholder = false;
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i]!;
    if (inString) {
      if (ch === '"') {
        if (i + 1 < trimmed.length && trimmed[i + 1] === '"') {
          i++;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
      continue;
    }
    if (ch === "{") {
      if (trimmed[i + 1] === "{") {
        i++;
        continue;
      }
      const close = trimmed.indexOf("}", i + 1);
      if (close > i + 1 && trimmed.slice(i + 1, close).trim().length > 0) {
        hasOutsidePlaceholder = true;
        break;
      }
    }
  }

  if (!hasOutsidePlaceholder) {
    return trimmed;
  }

  // If the user already started a quoted VBA expression (e.g. `"x=" & {x}`), only unwrap `{expr}`
  // tokens outside quotes; otherwise treat the full string as an IDE logpoint template.
  if (trimmed.startsWith('"')) {
    let out = "";
    let quoted = false;
    for (let i = 0; i < trimmed.length; i++) {
      const ch = trimmed[i]!;
      if (quoted) {
        out += ch;
        if (ch === '"') {
          if (trimmed[i + 1] === '"') {
            out += '"';
            i++;
          } else {
            quoted = false;
          }
        }
        continue;
      }
      if (ch === '"') {
        quoted = true;
        out += ch;
        continue;
      }
      if (ch === "{" && trimmed[i + 1] !== "{") {
        const close = trimmed.indexOf("}", i + 1);
        if (close > i + 1) {
          const expr = trimmed.slice(i + 1, close).trim();
          if (expr.length > 0) {
            out += `(${expr})`;
            i = close;
            continue;
          }
        }
      }
      out += ch;
    }
    return out;
  }

  const parts: string[] = [];
  let literal = "";
  const flushLiteral = (): void => {
    if (literal.length > 0) {
      parts.push(`"${literal.replace(/"/g, '""')}"`);
      literal = "";
    }
  };

  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i]!;
    if (ch === "{" && trimmed[i + 1] === "{") {
      literal += "{";
      i++;
      continue;
    }
    if (ch === "}" && trimmed[i + 1] === "}") {
      literal += "}";
      i++;
      continue;
    }
    if (ch === "{") {
      const close = trimmed.indexOf("}", i + 1);
      if (close > i + 1) {
        const expr = trimmed.slice(i + 1, close).trim();
        if (expr.length > 0) {
          flushLiteral();
          parts.push(`(${expr})`);
          i = close;
          continue;
        }
      }
    }
    literal += ch;
  }
  flushLiteral();

  return parts.join(" & ");
}

export class BreakpointStore {
  private readonly byModule = new Map<string, BreakpointEntry[]>();
  private readonly pendingRules = new Map<string, { rule: BreakpointRule; stagedAt: number }>();
  private readonly unrestoredPersisted = new Map<string, PersistedBreakpointRecord[]>();
  private readonly restoredSessionModules = new Set<string>();
  private readonly listeners = new Set<() => void>();
  private readonly now: () => number;
  private readonly pendingRuleTtlMs: number;

  constructor(options?: { now?: () => number; pendingRuleTtlMs?: number }) {
    this.now = options?.now ?? Date.now;
    this.pendingRuleTtlMs = options?.pendingRuleTtlMs ?? PENDING_RULE_DEFAULT_TTL_MS;
  }

  private static keyOf(project: string | null, module: string): string {
    return `${projectBasenameKey(project)}\u0000${module.toLowerCase()}`;
  }

  private static lineKeyOf(project: string | null, module: string, line: number): string {
    return `${BreakpointStore.keyOf(project, module)}\u0000${line}`;
  }

  private readFreshPendingRule(key: string): BreakpointRule | undefined {
    const entry = this.pendingRules.get(key);
    if (!entry) {
      return undefined;
    }
    if (this.now() - entry.stagedAt > this.pendingRuleTtlMs) {
      this.pendingRules.delete(key);
      return undefined;
    }
    return entry.rule;
  }

  private purgePendingForModule(project: string | null, module: string): void {
    const scopedPrefix = `${BreakpointStore.keyOf(project, module)}\u0000`;
    const unscopedPrefix = `${BreakpointStore.keyOf(null, module)}\u0000`;
    for (const key of [...this.pendingRules.keys()]) {
      if (key.startsWith(scopedPrefix) || (!project && key.startsWith(unscopedPrefix))) {
        this.pendingRules.delete(key);
      }
    }
  }

  onDidChange(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private emit(): void {
    for (const listener of this.listeners) {
      listener();
    }
  }

  /**
   * Replaces the breakpoint list for one (project, module) pair with the sorted unique lines
   * reported by the host, attaching trimmed source previews and preserving any condition/hit/log
   * rules configured on existing or shifted lines (`lineShifts` maps `newLine -> oldLine`).
   */
  setForModule(
    project: string | null,
    module: string,
    lines: readonly number[],
    lineText?: (line: number) => string,
    lineShifts?: ReadonlyMap<number, number>,
  ): void {
    const key = BreakpointStore.keyOf(project, module);
    const prev = this.byModule.get(key) ?? [];
    const prevByLine = new Map<number, BreakpointEntry>();
    for (const entry of prev) {
      prevByLine.set(entry.line, entry);
    }

    const claimedOldLines = new Set<number>();
    const shiftedTargets = new Set<number>();
    if (lineShifts) {
      for (const oldLine of lineShifts.values()) {
        shiftedTargets.add(oldLine);
      }
    }

    const unique = [...new Set(lines.filter((n) => Number.isInteger(n) && n >= 1))].sort(
      (a, b) => a - b,
    );

    const textsByLine = new Map<number, string>();
    for (const line of unique) {
      textsByLine.set(line, (lineText?.(line) ?? "").trim());
    }

    // Pass 1: exact shifted-decoration mapping and unshifted exact-line matches.
    const matchedOld = new Map<number, BreakpointEntry>();
    for (const line of unique) {
      const shiftedFrom = lineShifts?.get(line);
      if (shiftedFrom !== undefined) {
        const candidate = prevByLine.get(shiftedFrom);
        if (candidate && !claimedOldLines.has(shiftedFrom)) {
          matchedOld.set(line, candidate);
          claimedOldLines.add(shiftedFrom);
          continue;
        }
      }
      if (!shiftedTargets.has(line)) {
        const same = prevByLine.get(line);
        if (same && !claimedOldLines.has(line)) {
          matchedOld.set(line, same);
          claimedOldLines.add(line);
        }
      }
    }

    // Pass 2: fallback for external/full-sync edits where decorations were not mounted - match
    // any remaining rule-bearing breakpoint whose non-empty trimmed statement text is unique.
    for (const line of unique) {
      if (matchedOld.has(line)) {
        continue;
      }
      const text = textsByLine.get(line) ?? "";
      if (!text) {
        continue;
      }
      const candidates = prev.filter(
        (e) =>
          !claimedOldLines.has(e.line) &&
          e.text === text &&
          Boolean(e.condition || e.hitCount !== undefined || e.logMessage || e.hits),
      );
      if (candidates.length === 1) {
        matchedOld.set(line, candidates[0]!);
        claimedOldLines.add(candidates[0]!.line);
      }
    }

    const nextEnabled: BreakpointEntry[] = unique.map((line) => {
      const old = matchedOld.get(line);
      const pendingKey = BreakpointStore.lineKeyOf(project, module, line);
      const unscopedKey = BreakpointStore.lineKeyOf(null, module, line);
      const pending =
        this.readFreshPendingRule(pendingKey) ?? this.readFreshPendingRule(unscopedKey);
      this.pendingRules.delete(pendingKey);
      this.pendingRules.delete(unscopedKey);
      const condition = old?.condition ?? pending?.condition;
      const hitCount = old?.hitCount ?? pending?.hitCount;
      const rawMode = old?.hitCount !== undefined ? old.hitCountMode : pending?.hitCountMode;
      const hitCountMode =
        hitCount !== undefined && rawMode && rawMode !== "gte" ? rawMode : undefined;
      const logMessage = old?.logMessage ?? pending?.logMessage;
      const displayProject = project ?? old?.project ?? null;
      return {
        project: displayProject,
        module,
        line,
        text: textsByLine.get(line) ?? "",
        ...(condition ? { condition } : {}),
        ...(hitCount !== undefined ? { hitCount } : {}),
        ...(hitCountMode ? { hitCountMode } : {}),
        ...(logMessage ? { logMessage } : {}),
        ...(old?.hits !== undefined ? { hits: old.hits } : {}),
      };
    });

    // Preserve disabled (`enabled: false`) breakpoints that live in the store while disarmed in VBE,
    // advancing their line numbers when live decoration lineShifts moved them.
    const reverseShift = new Map<number, number>();
    if (lineShifts) {
      for (const [newLine, oldLine] of lineShifts) {
        if (!reverseShift.has(oldLine)) {
          reverseShift.set(oldLine, newLine);
        }
      }
    }
    const armedSet = new Set(unique);
    const preservedDisabled: BreakpointEntry[] = [];
    for (const old of prev) {
      if (old.enabled !== false || claimedOldLines.has(old.line)) {
        continue;
      }
      const landedLine = reverseShift.get(old.line) ?? old.line;
      if (armedSet.has(landedLine) || landedLine < 1) {
        continue;
      }
      const updatedText = lineText ? lineText(landedLine).trim() : old.text;
      if (lineText && updatedText.length === 0 && old.text.length > 0) {
        continue;
      }
      preservedDisabled.push({
        ...old,
        project: project ?? old.project ?? null,
        line: landedLine,
        text: updatedText || old.text,
        enabled: false,
      });
    }

    const next = [...nextEnabled, ...preservedDisabled].sort((a, b) => a.line - b.line);

    // Any remaining pending rules for this module whose line was NOT confirmed by the host are
    // dropped so rejected toggles never leave ghost rules behind.
    this.purgePendingForModule(project, module);

    if (
      prev.length === next.length &&
      prev.every(
        (p, i) =>
          p.line === next[i]!.line &&
          p.text === next[i]!.text &&
          p.project === next[i]!.project &&
          p.module === next[i]!.module &&
          (p.enabled !== false) === (next[i]!.enabled !== false) &&
          p.condition === next[i]!.condition &&
          p.hitCount === next[i]!.hitCount &&
          p.hitCountMode === next[i]!.hitCountMode &&
          p.logMessage === next[i]!.logMessage,
      )
    ) {
      return;
    }

    if (next.length === 0) {
      this.byModule.delete(key);
    } else {
      this.byModule.set(key, next);
    }
    this.emit();
  }

  /** Attaches or clears condition, hit-count, and logpoint rules on a tracked (or in-flight) breakpoint. */
  setRule(project: string | null, module: string, line: number, rule: BreakpointRule): boolean {
    const cond = rule.condition?.trim() ?? "";
    const logMsg = rule.logMessage?.trim() ?? "";
    const hitCount =
      typeof rule.hitCount === "number" && Number.isInteger(rule.hitCount) && rule.hitCount >= 1
        ? rule.hitCount
        : undefined;
    const hitCountMode: HitCountMode | undefined =
      hitCount !== undefined && (rule.hitCountMode === "eq" || rule.hitCountMode === "mod")
        ? rule.hitCountMode
        : undefined;

    const entry = this.getAt(project, module, line);
    const pendingKey = BreakpointStore.lineKeyOf(project, module, line);
    if (!entry) {
      if (!cond && hitCount === undefined && !logMsg) {
        if (this.pendingRules.delete(pendingKey)) {
          this.emit();
        }
        return false;
      }
      this.pendingRules.set(pendingKey, {
        rule: {
          ...(cond ? { condition: cond } : {}),
          ...(hitCount !== undefined ? { hitCount } : {}),
          ...(hitCountMode ? { hitCountMode } : {}),
          ...(logMsg ? { logMessage: logMsg } : {}),
        },
        stagedAt: this.now(),
      });
      this.emit();
      return true;
    }

    this.pendingRules.delete(pendingKey);
    if (cond) entry.condition = cond;
    else delete entry.condition;

    if (hitCount !== undefined) entry.hitCount = hitCount;
    else delete entry.hitCount;

    if (hitCountMode) entry.hitCountMode = hitCountMode;
    else delete entry.hitCountMode;

    if (logMsg) entry.logMessage = logMsg;
    else delete entry.logMessage;

    this.emit();
    return true;
  }

  /** Looks up any active or staged rule on `(project, module, line)`. */
  getRuleAt(project: string | null, module: string, line: number): BreakpointRule | null {
    const entry = this.getAt(project, module, line);
    if (entry) {
      if (!entry.condition && entry.hitCount === undefined && !entry.logMessage) {
        return null;
      }
      return {
        ...(entry.condition ? { condition: entry.condition } : {}),
        ...(entry.hitCount !== undefined ? { hitCount: entry.hitCount } : {}),
        ...(entry.hitCount !== undefined && entry.hitCountMode
          ? { hitCountMode: entry.hitCountMode }
          : {}),
        ...(entry.logMessage ? { logMessage: entry.logMessage } : {}),
      };
    }
    return (
      this.readFreshPendingRule(BreakpointStore.lineKeyOf(project, module, line)) ??
      this.readFreshPendingRule(BreakpointStore.lineKeyOf(null, module, line)) ??
      null
    );
  }

  /** Returns the sorted breakpoint lines tracked for `(project, module)`. */
  linesForModule(project: string | null, module: string): number[] {
    return this.entriesForModule(project, module).map((e) => e.line);
  }

  /** Returns all tracked breakpoint entries (enabled and disabled) for `(project, module)`. */
  entriesForModule(project: string | null, module: string): BreakpointEntry[] {
    const key = BreakpointStore.keyOf(project, module);
    const exact = this.byModule.get(key);
    if (exact) {
      return [...exact];
    }
    const unrestored = this.unrestoredPersisted.get(key);
    if (unrestored) {
      return unrestored.map((r) => ({ ...r }));
    }
    if (!project) {
      const lowMod = module.toLowerCase();
      for (const list of this.byModule.values()) {
        if (list[0]?.module.toLowerCase() === lowMod) {
          return [...list];
        }
      }
    }
    return [];
  }

  /** Enables or disables (mutes) an existing breakpoint without losing its line or rules. */
  setEnabled(project: string | null, module: string, line: number, enabled: boolean): boolean {
    const entry = this.getAt(project, module, line);
    if (!entry) {
      const key = BreakpointStore.keyOf(project, module);
      const pendingList = this.unrestoredPersisted.get(key);
      const pendingHit = pendingList?.find((r) => r.line === line);
      if (pendingHit && (pendingHit.enabled !== false) !== enabled) {
        if (enabled) delete pendingHit.enabled;
        else pendingHit.enabled = false;
        this.emit();
        return true;
      }
      return false;
    }
    const wasEnabled = entry.enabled !== false;
    if (wasEnabled === enabled) {
      return false;
    }
    if (enabled) {
      delete entry.enabled;
    } else {
      entry.enabled = false;
    }
    this.emit();
    return true;
  }

  isEnabledAt(project: string | null, module: string, line: number): boolean {
    const entry = this.getAt(project, module, line);
    if (entry) {
      return entry.enabled !== false;
    }
    const key = BreakpointStore.keyOf(project, module);
    const pendingHit = this.unrestoredPersisted.get(key)?.find((r) => r.line === line);
    return pendingHit ? pendingHit.enabled !== false : false;
  }

  isArmedInHostAt(project: string | null, module: string, line: number): boolean {
    const entry = this.getAt(project, module, line);
    return entry ? entry.enabled !== false : false;
  }

  hasAnyEnabled(projectFilter?: string | null, openProjects?: readonly string[]): boolean {
    const list = projectFilter
      ? this.all([projectFilter])
      : openProjects !== undefined
        ? this.all(openProjects)
        : this.all();
    return list.some((e) => e.enabled !== false);
  }

  /**
   * Sets `enabled` across tracked breakpoints (optionally scoped to `projectFilter` or `openProjects`)
   * and returns flipped entries along with whether each entry was already restored into `byModule`.
   */
  setAllEnabled(
    enabled: boolean,
    projectFilter?: string | null,
    openProjects?: readonly string[],
  ): Array<BreakpointEntry & { wasRestoredInHost?: boolean }> {
    const matchesProj = (proj: string | null): boolean => {
      if (projectFilter) {
        return !proj || sameBreakpointProject(proj, projectFilter);
      }
      if (openProjects !== undefined) {
        return !proj || openProjects.some((op) => sameBreakpointProject(proj, op));
      }
      return true;
    };
    const flipped: Array<BreakpointEntry & { wasRestoredInHost?: boolean }> = [];
    for (const list of this.byModule.values()) {
      for (const entry of list) {
        if (!matchesProj(entry.project)) continue;
        const wasEnabled = entry.enabled !== false;
        if (wasEnabled !== enabled) {
          if (enabled) delete entry.enabled;
          else entry.enabled = false;
          flipped.push({ ...entry, wasRestoredInHost: true });
        }
      }
    }
    for (const list of this.unrestoredPersisted.values()) {
      for (const rec of list) {
        if (!matchesProj(rec.project)) continue;
        const wasEnabled = rec.enabled !== false;
        if (wasEnabled !== enabled) {
          if (enabled) delete rec.enabled;
          else rec.enabled = false;
          flipped.push({ ...rec, wasRestoredInHost: false });
        }
      }
    }
    if (flipped.length > 0) {
      this.emit();
    }
    return flipped;
  }

  /** Hydrates saved per-workbook breakpoints from `uiState` without clobbering modules already active. */
  hydratePersisted(raw: unknown): void {
    if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
      return;
    }
    let changed = false;
    for (const [, records] of Object.entries(raw as Record<string, unknown>)) {
      if (!Array.isArray(records)) {
        continue;
      }
      for (const item of records) {
        if (!item || typeof item !== "object") continue;
        const rec = item as Partial<PersistedBreakpointRecord>;
        const mod = typeof rec.module === "string" ? rec.module.trim() : "";
        const line = typeof rec.line === "number" && Number.isInteger(rec.line) ? rec.line : 0;
        if (!mod || line < 1) continue;
        const proj =
          typeof rec.project === "string" && rec.project.trim() ? rec.project.trim() : null;
        const key = BreakpointStore.keyOf(proj, mod);
        if (this.byModule.has(key) || this.restoredSessionModules.has(key)) {
          continue;
        }
        let bucket = this.unrestoredPersisted.get(key);
        if (!bucket) {
          bucket = [];
          this.unrestoredPersisted.set(key, bucket);
        }
        if (bucket.some((b) => b.line === line)) {
          continue;
        }
        const validHitCount =
          typeof rec.hitCount === "number" && Number.isInteger(rec.hitCount) && rec.hitCount >= 1
            ? rec.hitCount
            : undefined;
        const validHitMode: HitCountMode | undefined =
          validHitCount !== undefined && (rec.hitCountMode === "eq" || rec.hitCountMode === "mod")
            ? rec.hitCountMode
            : undefined;
        bucket.push({
          project: proj,
          module: mod,
          line,
          text: typeof rec.text === "string" ? rec.text.trim() : "",
          ...(rec.enabled === false ? { enabled: false } : {}),
          ...(typeof rec.condition === "string" && rec.condition.trim()
            ? { condition: rec.condition.trim() }
            : {}),
          ...(validHitCount !== undefined ? { hitCount: validHitCount } : {}),
          ...(validHitMode ? { hitCountMode: validHitMode } : {}),
          ...(typeof rec.logMessage === "string" && rec.logMessage.trim()
            ? { logMessage: rec.logMessage.trim() }
            : {}),
        });
        bucket.sort((a, b) => a.line - b.line);
        changed = true;
      }
    }
    if (changed) {
      this.emit();
    }
  }

  hasUnrestoredPersistedForModule(project: string | null, module: string): boolean {
    return this.unrestoredPersisted.has(BreakpointStore.keyOf(project, module));
  }

  /**
   * Consumes any unrestored persisted breakpoints for `(project, module)` once per session,
   * anchoring them against `modelLines`, restoring disabled entries and rules immediately, and
   * returning enabled line numbers that need to be armed in the VBE host.
   */
  reconcilePersistedForModule(
    project: string | null,
    module: string,
    modelLines: readonly string[],
    activeHostLines: readonly number[],
  ): { linesToArm: number[] } {
    const key = BreakpointStore.keyOf(project, module);
    const saved = this.unrestoredPersisted.get(key);
    this.unrestoredPersisted.delete(key);
    this.restoredSessionModules.add(key);
    if (!saved || saved.length === 0) {
      return { linesToArm: [] };
    }

    const activeSet = new Set(activeHostLines);
    const linesToArm: number[] = [];
    const disabledEntries: BreakpointEntry[] = [];
    let mutated = false;

    for (const rec of saved) {
      const resolvedLine = resolvePersistedBreakpointLine(modelLines, rec.line, rec.text);
      if (resolvedLine === null) {
        mutated = true;
        continue;
      }
      const resolvedText = (modelLines[resolvedLine - 1] ?? "").trim();
      if (rec.enabled === false) {
        disabledEntries.push({
          project: project ?? rec.project ?? null,
          module,
          line: resolvedLine,
          text: resolvedText,
          enabled: false,
          ...(rec.condition ? { condition: rec.condition } : {}),
          ...(rec.hitCount !== undefined ? { hitCount: rec.hitCount } : {}),
          ...(rec.hitCount !== undefined && rec.hitCountMode
            ? { hitCountMode: rec.hitCountMode }
            : {}),
          ...(rec.logMessage ? { logMessage: rec.logMessage } : {}),
        });
        mutated = true;
        continue;
      }

      if (rec.condition || rec.hitCount !== undefined || rec.logMessage) {
        this.setRule(project ?? rec.project ?? null, module, resolvedLine, {
          ...(rec.condition ? { condition: rec.condition } : {}),
          ...(rec.hitCount !== undefined ? { hitCount: rec.hitCount } : {}),
          ...(rec.hitCount !== undefined && rec.hitCountMode
            ? { hitCountMode: rec.hitCountMode }
            : {}),
          ...(rec.logMessage ? { logMessage: rec.logMessage } : {}),
        });
      }
      if (!activeSet.has(resolvedLine) && !linesToArm.includes(resolvedLine)) {
        linesToArm.push(resolvedLine);
      }
      mutated = true;
    }

    if (disabledEntries.length > 0) {
      const current = this.byModule.get(key) ?? [];
      const merged = [...current];
      for (const dis of disabledEntries) {
        if (!merged.some((e) => e.line === dis.line)) {
          merged.push(dis);
        }
      }
      merged.sort((a, b) => a.line - b.line);
      this.byModule.set(key, merged);
    }

    if (mutated) {
      this.emit();
    }
    return { linesToArm: linesToArm.sort((a, b) => a - b) };
  }

  /** Serializes tracked and still-unrestored breakpoints per workbook for cross-session persistence. */
  toPersistedObject(): PersistedBreakpointsMap {
    const out: PersistedBreakpointsMap = {};
    const addEntry = (entry: BreakpointEntry | PersistedBreakpointRecord): void => {
      const pKey = projectBasenameKey(entry.project) || "_default";
      let list = out[pKey];
      if (!list) {
        if (Object.keys(out).length >= 30) return;
        list = [];
        out[pKey] = list;
      }
      if (list.length >= 200) return;
      if (
        list.some(
          (r) => r.module.toLowerCase() === entry.module.toLowerCase() && r.line === entry.line,
        )
      ) {
        return;
      }
      list.push({
        project: entry.project ?? null,
        module: entry.module,
        line: entry.line,
        text: entry.text,
        ...(entry.enabled === false ? { enabled: false } : {}),
        ...(entry.condition ? { condition: entry.condition } : {}),
        ...(entry.hitCount !== undefined ? { hitCount: entry.hitCount } : {}),
        ...(entry.hitCount !== undefined && entry.hitCountMode
          ? { hitCountMode: entry.hitCountMode }
          : {}),
        ...(entry.logMessage ? { logMessage: entry.logMessage } : {}),
      });
    };

    for (const entries of this.byModule.values()) {
      for (const entry of entries) {
        addEntry(entry);
      }
    }
    for (const entries of this.unrestoredPersisted.values()) {
      for (const entry of entries) {
        addEntry(entry);
      }
    }
    return out;
  }

  /** Looks up a tracked breakpoint by module and line (matching project when known). */
  getAt(project: string | null, module: string, line: number): BreakpointEntry | null {
    const exact = this.byModule.get(BreakpointStore.keyOf(project, module));
    const exactHit = exact?.find((e) => e.line === line);
    if (exactHit) return exactHit;
    const lowMod = module.toLowerCase();
    for (const list of this.byModule.values()) {
      const hit = list.find(
        (e) =>
          e.module.toLowerCase() === lowMod &&
          e.line === line &&
          (!project || !e.project || sameBreakpointProject(e.project, project)),
      );
      if (hit) return hit;
    }
    return null;
  }

  /** Increments and returns the runtime hit counter for a tracked breakpoint. */
  recordHit(project: string | null, module: string, line: number): number {
    const entry = this.getAt(project, module, line);
    if (!entry) return 0;
    entry.hits = (entry.hits ?? 0) + 1;
    this.emit();
    return entry.hits;
  }

  /** Resets runtime hit counters across all breakpoints (called when leaving debug session). */
  resetHitCounts(): void {
    let changed = false;
    for (const list of this.byModule.values()) {
      for (const e of list) {
        if (e.hits) {
          delete e.hits;
          changed = true;
        }
      }
    }
    if (changed) this.emit();
  }

  /** Removes a single breakpoint entry from the local store. */
  removeOne(project: string | null, module: string, line: number): void {
    const key = BreakpointStore.keyOf(project, module);
    let changed = false;
    const prev = this.byModule.get(key);
    if (prev) {
      const next = prev.filter((entry) => entry.line !== line);
      if (next.length !== prev.length) {
        if (next.length === 0) {
          this.byModule.delete(key);
        } else {
          this.byModule.set(key, next);
        }
        changed = true;
      }
    }
    const pendingPersisted = this.unrestoredPersisted.get(key);
    if (pendingPersisted) {
      const nextP = pendingPersisted.filter((entry) => entry.line !== line);
      if (nextP.length !== pendingPersisted.length) {
        if (nextP.length === 0) this.unrestoredPersisted.delete(key);
        else this.unrestoredPersisted.set(key, nextP);
        changed = true;
      }
    }
    if (changed) {
      this.emit();
    }
  }

  /**
   * Advances tracked breakpoint lines in `byModule` when live Monaco decorations shift during
   * editing (essential for muted `enabled: false` breakpoints that receive no VBE echo, #637).
   */
  syncLineShiftsForModule(
    project: string | null,
    module: string,
    lineShifts: ReadonlyMap<number, number>,
    lineText?: (line: number) => string,
  ): boolean {
    const key = BreakpointStore.keyOf(project, module);
    const prev = this.byModule.get(key);
    if (!prev || prev.length === 0 || lineShifts.size === 0) {
      return false;
    }
    const reverseShift = new Map<number, number>();
    for (const [newLine, oldLine] of lineShifts) {
      if (!reverseShift.has(oldLine)) {
        reverseShift.set(oldLine, newLine);
      }
    }
    let changed = false;
    const seenLines = new Set<number>();
    const next: BreakpointEntry[] = [];
    for (const entry of prev) {
      const landedLine = reverseShift.get(entry.line) ?? entry.line;
      if (landedLine < 1 || seenLines.has(landedLine)) {
        changed = true;
        continue;
      }
      const nextText = lineText ? lineText(landedLine).trim() || entry.text : entry.text;
      if (landedLine !== entry.line || nextText !== entry.text) {
        changed = true;
      }
      seenLines.add(landedLine);
      next.push({
        ...entry,
        line: landedLine,
        text: nextText,
      });
    }
    if (!changed) {
      return false;
    }
    next.sort((a, b) => a.line - b.line);
    if (next.length === 0) {
      this.byModule.delete(key);
    } else {
      this.byModule.set(key, next);
    }
    this.emit();
    return true;
  }

  /** Re-keys tracked, unrestored, and session-restored breakpoint entries on Save As (#658). */
  renameProject(oldProject: string, newProject: string): void {
    const oldKey = projectBasenameKey(oldProject);
    const nextTrimmed = newProject.trim();
    const nextKey = projectBasenameKey(nextTrimmed);
    if (!oldKey || !nextKey || oldKey === nextKey) {
      return;
    }
    const prefix = `${oldKey}\u0000`;
    let changed = false;
    for (const [k, list] of [...this.byModule]) {
      if (k.startsWith(prefix)) {
        this.byModule.delete(k);
        const modPart = k.slice(prefix.length);
        this.byModule.set(
          `${nextKey}\u0000${modPart}`,
          list.map((e) => ({ ...e, project: nextTrimmed })),
        );
        changed = true;
      }
    }
    for (const [k, list] of [...this.unrestoredPersisted]) {
      if (k.startsWith(prefix)) {
        this.unrestoredPersisted.delete(k);
        const modPart = k.slice(prefix.length);
        this.unrestoredPersisted.set(
          `${nextKey}\u0000${modPart}`,
          list.map((r) => ({ ...r, project: nextTrimmed })),
        );
        changed = true;
      }
    }
    for (const k of [...this.restoredSessionModules]) {
      if (k.startsWith(prefix)) {
        this.restoredSessionModules.delete(k);
        this.restoredSessionModules.add(`${nextKey}\u0000${k.slice(prefix.length)}`);
      }
    }
    for (const [k, pending] of [...this.pendingRules]) {
      if (k.startsWith(prefix)) {
        this.pendingRules.delete(k);
        this.pendingRules.set(`${nextKey}\u0000${k.slice(prefix.length)}`, pending);
      }
    }
    if (changed) {
      this.emit();
    }
  }

  /** Clears tracked breakpoints (scoped to `openProjects` when provided, or all when omitted). */
  clearAll(openProjects?: readonly string[]): void {
    if (openProjects !== undefined && openProjects.length === 0) {
      return;
    }
    let changed = false;
    if (openProjects === undefined) {
      if (
        this.byModule.size > 0 ||
        this.pendingRules.size > 0 ||
        this.unrestoredPersisted.size > 0
      ) {
        this.byModule.clear();
        this.pendingRules.clear();
        this.unrestoredPersisted.clear();
        changed = true;
      }
    } else {
      const matchesScope = (proj: string | null): boolean =>
        !proj || openProjects.some((op) => sameBreakpointProject(proj, op));
      for (const [k, list] of [...this.byModule]) {
        if (matchesScope(list[0]?.project ?? null)) {
          this.byModule.delete(k);
          changed = true;
        }
      }
      for (const [k, list] of [...this.unrestoredPersisted]) {
        if (matchesScope(list[0]?.project ?? null)) {
          this.unrestoredPersisted.delete(k);
          changed = true;
        }
      }
      for (const k of [...this.pendingRules.keys()]) {
        const [projKey] = k.split("\u0000");
        if (!projKey || openProjects.some((op) => sameBreakpointProject(projKey, op))) {
          this.pendingRules.delete(k);
        }
      }
    }
    if (changed) {
      this.emit();
    }
  }

  /**
   * Reconciles `byModule` against open projects: when a workbook closes, parks its breakpoints
   * back into `unrestoredPersisted` (and resets `restoredSessionModules` so reopening the workbook
   * in the same session re-hydrates and re-arms them, #637). Only prunes modules missing from an
   * open, unlocked project.
   */
  reconcileOpenProjects(
    isProjectOpen: (project: string | null) => boolean,
    moduleExistsInOpenProject: (project: string | null, module: string) => boolean,
  ): void {
    let changed = false;
    for (const [key, entries] of [...this.byModule]) {
      const sample = entries[0];
      if (!sample) {
        this.byModule.delete(key);
        changed = true;
        continue;
      }
      if (!isProjectOpen(sample.project)) {
        this.byModule.delete(key);
        this.restoredSessionModules.delete(key);
        this.unrestoredPersisted.set(
          key,
          entries.map((e) => ({
            project: e.project,
            module: e.module,
            line: e.line,
            text: e.text,
            ...(e.enabled === false ? { enabled: false } : {}),
            ...(e.condition ? { condition: e.condition } : {}),
            ...(e.hitCount !== undefined ? { hitCount: e.hitCount } : {}),
            ...(e.hitCount !== undefined && e.hitCountMode ? { hitCountMode: e.hitCountMode } : {}),
            ...(e.logMessage ? { logMessage: e.logMessage } : {}),
          })),
        );
        changed = true;
      } else if (!moduleExistsInOpenProject(sample.project, sample.module)) {
        this.byModule.delete(key);
        changed = true;
      }
    }
    for (const key of [...this.restoredSessionModules]) {
      const [projKey] = key.split("\u0000");
      if (projKey && !isProjectOpen(projKey)) {
        this.restoredSessionModules.delete(key);
      }
    }
    for (const [key, records] of [...this.unrestoredPersisted]) {
      const sample = records[0];
      if (
        sample &&
        sample.project &&
        isProjectOpen(sample.project) &&
        !moduleExistsInOpenProject(sample.project, sample.module)
      ) {
        this.unrestoredPersisted.delete(key);
        changed = true;
      }
    }
    if (changed) {
      this.emit();
    }
  }

  /** Drops entries belonging to modules that are no longer open in the host. */
  prune(exists: (project: string | null, module: string) => boolean): void {
    let changed = false;
    for (const [key, entries] of [...this.byModule]) {
      const sample = entries[0];
      if (!sample || !exists(sample.project, sample.module)) {
        this.byModule.delete(key);
        changed = true;
      }
    }
    if (changed) {
      this.emit();
    }
  }

  /** Returns all tracked breakpoints ordered by project, module, then ascending line number. */
  all(openProjects?: readonly string[]): BreakpointEntry[] {
    const rows: BreakpointEntry[] = [];
    const filterByProjects = openProjects !== undefined;
    for (const entries of this.byModule.values()) {
      const proj = entries[0]?.project ?? null;
      if (filterByProjects && proj && !openProjects.some((op) => sameBreakpointProject(proj, op))) {
        continue;
      }
      rows.push(...entries);
    }
    for (const [key, entries] of this.unrestoredPersisted) {
      if (this.byModule.has(key)) continue;
      const proj = entries[0]?.project ?? null;
      if (filterByProjects && proj && !openProjects.some((op) => sameBreakpointProject(proj, op))) {
        continue;
      }
      for (const rec of entries) {
        rows.push({ ...rec });
      }
    }
    rows.sort((a, b) => {
      const p = compareLocaleStrings(a.project ?? "", b.project ?? "");
      if (p !== 0) return p;
      const m = compareLocaleStrings(a.module, b.module);
      if (m !== 0) return m;
      return a.line - b.line;
    });
    return rows;
  }

  count(openProjects?: readonly string[]): number {
    return this.all(openProjects).length;
  }
}

export interface GutterPreviewInput {
  isHostActiveModel: boolean;
  isPowerQuery: boolean;
  arrowDragFrom: number | null;
  pointerTargetLine: number | undefined;
  pointerGutterLine: number | undefined;
  lineCount: number;
  hasBreakpoint: boolean;
  breakable: boolean;
}

export type GutterPreviewState =
  | { readonly kind: "none" }
  | { readonly kind: "drag"; readonly line: number }
  | { readonly kind: "hover"; readonly line: number }
  | { readonly kind: "refused"; readonly line: number };

/**
 * Pure state machine mapping pointer location, active breakpoint set, and line breakability to
 * the gutter preview decoration (#637). Separating pointer state from preview decoration ensures
 * clicking a margin line immediately swaps dim <-> bright (and restores dim on removal) without
 * requiring a 1-pixel mouse move.
 */
export function computeGutterPreview(input: GutterPreviewInput): GutterPreviewState {
  if (!input.isHostActiveModel) {
    return { kind: "none" };
  }
  if (input.arrowDragFrom !== null) {
    if (
      input.pointerTargetLine === undefined ||
      input.pointerTargetLine < 1 ||
      input.pointerTargetLine > input.lineCount ||
      input.pointerTargetLine === input.arrowDragFrom
    ) {
      return { kind: "none" };
    }
    return { kind: "drag", line: input.pointerTargetLine };
  }
  if (
    input.isPowerQuery ||
    input.pointerGutterLine === undefined ||
    input.pointerGutterLine < 1 ||
    input.pointerGutterLine > input.lineCount ||
    input.hasBreakpoint
  ) {
    return { kind: "none" };
  }
  return input.breakable
    ? { kind: "hover", line: input.pointerGutterLine }
    : { kind: "refused", line: input.pointerGutterLine };
}

/** Returns the glyph-margin CSS class list for an active or disabled breakpoint with optional rules. */
export function breakpointGlyphClassForRule(
  rule: BreakpointRule | null | undefined,
  enabled = true,
): string {
  const base = enabled
    ? "xlide-breakpoint-glyph"
    : "xlide-breakpoint-glyph xlide-breakpoint-disabled";
  if (rule?.logMessage) {
    return `${base} xlide-breakpoint-logpoint`;
  }
  if (rule?.condition || rule?.hitCount !== undefined) {
    return `${base} xlide-breakpoint-conditional`;
  }
  return base;
}

function inlineCodeSpan(raw: string): string {
  let maxTicks = 0;
  let current = 0;
  for (const ch of raw) {
    if (ch === "`") {
      current++;
      if (current > maxTicks) maxTicks = current;
    } else {
      current = 0;
    }
  }
  const fence = "`".repeat(maxTicks + 1);
  const pad = raw.startsWith("`") || raw.endsWith("`") ? " " : "";
  return `${fence}${pad}${raw}${pad}${fence}`;
}

/** Minimal shape of Monaco's internal GlyphHoverWidget inspected for stationary hover recovery. */
export interface MarginHoverWidgetState {
  readonly _isVisible?: boolean;
  readonly _hoverComputerOptions?: { readonly lineNumber?: number } | undefined;
  readonly _hoverOperation?: { readonly _state?: number } | undefined;
}

/**
 * True when Monaco's GlyphHoverWidget is already visible for `lineNumber` or has a non-idle
 * hover operation actively scheduled for `lineNumber`. Used by `BridgeDebugger`'s post-frame
 * hover guard so a slow-but-running hover timer is never reset while a dropped hover recovers.
 */
export function isMarginHoverActiveOrScheduled(
  widget: MarginHoverWidgetState | null | undefined,
  lineNumber: number,
): boolean {
  if (!widget || widget._hoverComputerOptions?.lineNumber !== lineNumber) {
    return false;
  }
  if (widget._isVisible) {
    return true;
  }
  return (widget._hoverOperation?._state ?? 0) !== 0;
}

/** Formats the Monaco glyph-margin Markdown hover tooltip for an active breakpoint. */
export function formatBreakpointHoverMarkdown(title: string, pills: readonly string[]): string {
  if (pills.length === 0) {
    return title;
  }
  const lines = pills.map((pill) => `- ${inlineCodeSpan(pill)}`);
  return `**${title}**\n\n${lines.join("\n")}`;
}

/**
 * Precomputes 1-based breakability flags (`Uint8Array` of length `lines.length + 1`, `1` when
 * breakable) matching C# `Xlide.Vbe.Core.Editor.Breakpoints.CanCarry` 1:1:
 *   - Rejects `Type` / `Enum` blocks (including their `End Type` / `End Enum` closers).
 *   - Rejects physical continuation lines following a ` _` line continuation.
 *   - Rejects `#` conditional compilation directives (`#Const`, `#If`, `#ElseIf`, `#Else`, `#End If`).
 *   - Rejects standalone line labels (`Done:`, `100:`), allowing `Done: Exit Sub`.
 *   - Rejects standalone `Else` and `Case` / `Case Else` headers unless followed by `: <stmt>`.
 *   - Rejects `Option`, `Attribute`, `Declare`, `Dim`, `Const`, `Implements`, `Event`, and `Def*`.
 */
export function scanBreakableLines(lines: readonly string[]): Uint8Array {
  const flags = new Uint8Array(lines.length + 1);
  let insideBlock = false;
  let continued = false;

  for (let at = 0; at < lines.length; at++) {
    const raw = lines[at]!;
    const code = raw.trim();
    const isContinued = continued;
    const isCommentOrBlank = code.length === 0 || isVbaCommentLine(code);
    continued = !isCommentOrBlank && hasVbaLineContinuation(raw);

    if (insideBlock) {
      if (!isContinued && startsWithWord(code, "End")) {
        const rest = code.slice(3).trimStart();
        if (startsWithWord(rest, "Type", "Enum")) {
          insideBlock = false;
        }
      }
      continue;
    }

    if (isContinued) {
      continue;
    }

    if (opensDeclarationBlock(code)) {
      insideBlock = true;
      continue;
    }

    if (lineCanCarryBreakpointAlone(code)) {
      flags[at + 1] = 1;
    }
  }

  return flags;
}

/** True when `code` begins with a VBA apostrophe or `Rem` comment (matching `DeclarationSyntax.IsCommentLine`). */
export function isVbaCommentLine(code: string): boolean {
  const trimmed = code.trimStart();
  if (trimmed.length === 0) {
    return false;
  }
  if (trimmed[0] === "'") {
    return true;
  }
  return /^rem(?:\s|$)/i.test(trimmed);
}

/** True when the code portion of `rawLine` (outside strings and trailing comments) ends in ` _`. */
export function hasVbaLineContinuation(rawLine: string): boolean {
  let inString = false;
  let codeEnd = rawLine.length;

  for (let i = 0; i < rawLine.length; i++) {
    const ch = rawLine[i]!;
    if (inString) {
      if (ch === '"') {
        if (i + 1 < rawLine.length && rawLine[i + 1] === '"') {
          i++;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === "'") {
      codeEnd = i;
      break;
    }
  }

  let end = codeEnd;
  while (end > 0 && /\s/.test(rawLine[end - 1]!)) {
    end--;
  }
  return end >= 2 && rawLine[end - 1] === "_" && /\s/.test(rawLine[end - 2]!);
}

const NON_LABEL_WORDS = new Set([
  "else",
  "do",
  "loop",
  "next",
  "wend",
  "end",
  "stop",
  "beep",
  "resume",
  "return",
]);

function tryStripVbaLineLabel(code: string): string | null {
  if (code.length < 2) {
    return null;
  }
  const match = /^(?:\d+|[\p{L}_][\p{L}\p{M}\p{N}_]*):(?!=)/u.exec(code);
  if (!match) {
    return null;
  }
  const label = match[0].slice(0, -1).toLowerCase();
  if (NON_LABEL_WORDS.has(label)) {
    return null;
  }
  return code.slice(match[0].length).trimStart();
}

function hasStatementAfterColon(text: string, from: number): boolean {
  let inString = false;
  for (let i = from; i < text.length; i++) {
    const ch = text[i]!;
    if (inString) {
      if (ch === '"') {
        if (i + 1 < text.length && text[i + 1] === '"') {
          i++;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === "'") {
      return false;
    } else if (ch === ":") {
      if (i + 1 < text.length && text[i + 1] === "=") {
        i++;
        continue;
      }
      const after = text.slice(i + 1).trimStart();
      return after.length > 0 && !isVbaCommentLine(after);
    }
  }
  return false;
}

const PROCEDURE_HEADER_RE =
  /^\s*(?:(?:public|private|friend|global)\s+(?:static\s+)?|static\s+(?:(?:public|private|friend|global)\s+)?)?(?:sub|function|property)\b/i;

/** True when a trimmed line can hold a VBA breakpoint on its own (outside a Type/Enum block or continuation). */
export function lineCanCarryBreakpointAlone(code: string): boolean {
  if (code.length === 0 || code.startsWith("#") || isVbaCommentLine(code)) {
    return false;
  }

  let current = code;
  for (;;) {
    const stripped = tryStripVbaLineLabel(current);
    if (stripped === null) {
      break;
    }
    current = stripped;
    if (current.length === 0 || isVbaCommentLine(current)) {
      return false;
    }
  }

  if (
    startsWithWord(
      current,
      "Option",
      "Attribute",
      "Declare",
      "Dim",
      "Const",
      "Type",
      "Enum",
      "Implements",
      "Event",
      "DefBool",
      "DefByte",
      "DefInt",
      "DefLng",
      "DefCur",
      "DefSng",
      "DefDbl",
      "DefDec",
      "DefDate",
      "DefStr",
      "DefObj",
      "DefVar",
      "DefLngLng",
      "DefLngPtr",
    )
  ) {
    return false;
  }

  if (startsWithWord(current, "Else", "Case")) {
    return hasStatementAfterColon(current, 4);
  }

  if (startsWithWord(current, "End")) {
    const afterEnd = current.slice(3).trimStart();
    if (startsWithWord(afterEnd, "Type", "Enum")) {
      return false;
    }
  }

  if (startsWithWord(current, "Public", "Private", "Friend", "Static", "Global")) {
    return PROCEDURE_HEADER_RE.test(current);
  }

  return true;
}

/** True when 1-based `line` in `lines` can carry a VBA breakpoint (1:1 with C# `Breakpoints.CanCarry`). */
export function linesCanCarryBreakpoint(lines: readonly string[], line: number): boolean {
  if (line < 1 || line > lines.length) {
    return false;
  }
  return scanBreakableLines(lines)[line] === 1;
}

function opensDeclarationBlock(code: string): boolean {
  let rest = code;
  for (const modifier of ["Public", "Private", "Friend", "Global"]) {
    if (startsWithWord(rest, modifier)) {
      rest = rest.slice(modifier.length).trimStart();
      break;
    }
  }
  return startsWithWord(rest, "Type", "Enum");
}

function startsWithWord(text: string, ...words: string[]): boolean {
  for (const word of words) {
    if (!text.toLowerCase().startsWith(word.toLowerCase())) {
      continue;
    }
    const next = text[word.length];
    if (next === undefined || !/[\p{L}\p{M}\p{N}_]/u.test(next)) {
      return true;
    }
  }
  return false;
}
