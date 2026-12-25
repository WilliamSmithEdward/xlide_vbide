/*
 * Project-wide breakpoint store tracking known breakpoints across modules visited in the session.
 *
 * Pure data structure (no Monaco or DOM imports) so it can be unit-tested directly. Updated by
 * BridgeDebugger whenever the host pushes `setBreakpoints` for the active module, and pruned when
 * projects or modules close.
 */

export interface BreakpointRule {
  condition?: string;
  hitCount?: number;
  logMessage?: string;
}

export interface BreakpointEntry {
  project: string | null;
  module: string;
  line: number;
  text: string;
  condition?: string;
  hitCount?: number;
  logMessage?: string;
  hits?: number;
}

/** Evaluates a VBA Immediate `? <expr>` result string as a boolean truth value. */
export function isTruthyVbaResult(raw: string): boolean {
  const trimmed = raw.trim().toLowerCase();
  if (
    !trimmed ||
    trimmed === "false" ||
    trimmed === "0" ||
    trimmed === "empty" ||
    trimmed === "null"
  ) {
    return false;
  }
  if (trimmed === "true") {
    return true;
  }
  const num = Number(trimmed);
  if (Number.isFinite(num)) {
    return num !== 0;
  }
  return true;
}

export class BreakpointStore {
  private readonly byModule = new Map<string, BreakpointEntry[]>();
  private readonly listeners = new Set<() => void>();

  private static keyOf(project: string | null, module: string): string {
    return `${(project ?? "").toLowerCase()}\u0000${module.toLowerCase()}`;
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
   * rules configured on existing lines.
   */
  setForModule(
    project: string | null,
    module: string,
    lines: readonly number[],
    lineText?: (line: number) => string,
  ): void {
    const key = BreakpointStore.keyOf(project, module);
    const prev = this.byModule.get(key) ?? [];
    const prevByLine = new Map<number, BreakpointEntry>();
    for (const entry of prev) {
      prevByLine.set(entry.line, entry);
    }

    const unique = [...new Set(lines.filter((n) => Number.isInteger(n) && n >= 1))].sort(
      (a, b) => a - b,
    );
    const next: BreakpointEntry[] = unique.map((line) => {
      const old = prevByLine.get(line);
      return {
        project,
        module,
        line,
        text: (lineText?.(line) ?? "").trim(),
        ...(old?.condition ? { condition: old.condition } : {}),
        ...(old?.hitCount !== undefined ? { hitCount: old.hitCount } : {}),
        ...(old?.logMessage ? { logMessage: old.logMessage } : {}),
        ...(old?.hits !== undefined ? { hits: old.hits } : {}),
      };
    });

    if (
      prev.length === next.length &&
      prev.every(
        (p, i) =>
          p.line === next[i]!.line &&
          p.text === next[i]!.text &&
          p.project === next[i]!.project &&
          p.module === next[i]!.module &&
          p.condition === next[i]!.condition &&
          p.hitCount === next[i]!.hitCount &&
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

  /** Attaches or clears condition, hit-count, and logpoint rules on a tracked breakpoint. */
  setRule(project: string | null, module: string, line: number, rule: BreakpointRule): boolean {
    const key = BreakpointStore.keyOf(project, module);
    const list = this.byModule.get(key);
    if (!list) return false;
    const entry = list.find((e) => e.line === line);
    if (!entry) return false;

    const cond = rule.condition?.trim() ?? "";
    const logMsg = rule.logMessage?.trim() ?? "";
    const hitCount =
      typeof rule.hitCount === "number" && Number.isInteger(rule.hitCount) && rule.hitCount >= 1
        ? rule.hitCount
        : undefined;

    if (cond) entry.condition = cond;
    else delete entry.condition;

    if (hitCount !== undefined) entry.hitCount = hitCount;
    else delete entry.hitCount;

    if (logMsg) entry.logMessage = logMsg;
    else delete entry.logMessage;

    this.emit();
    return true;
  }

  /** Looks up a tracked breakpoint by module and line (matching project when known). */
  getAt(project: string | null, module: string, line: number): BreakpointEntry | null {
    const exact = this.byModule.get(BreakpointStore.keyOf(project, module));
    const exactHit = exact?.find((e) => e.line === line);
    if (exactHit) return exactHit;
    const lowMod = module.toLowerCase();
    for (const list of this.byModule.values()) {
      const hit = list.find((e) => e.module.toLowerCase() === lowMod && e.line === line);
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
    const prev = this.byModule.get(key);
    if (!prev) {
      return;
    }
    const next = prev.filter((entry) => entry.line !== line);
    if (next.length === prev.length) {
      return;
    }
    if (next.length === 0) {
      this.byModule.delete(key);
    } else {
      this.byModule.set(key, next);
    }
    this.emit();
  }

  /** Clears all tracked breakpoints across every module. */
  clearAll(): void {
    if (this.byModule.size === 0) {
      return;
    }
    this.byModule.clear();
    this.emit();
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
  all(): BreakpointEntry[] {
    const rows: BreakpointEntry[] = [];
    for (const entries of this.byModule.values()) {
      rows.push(...entries);
    }
    rows.sort((a, b) => {
      const p = (a.project ?? "").localeCompare(b.project ?? "", undefined, {
        sensitivity: "base",
      });
      if (p !== 0) return p;
      const m = a.module.localeCompare(b.module, undefined, { sensitivity: "base" });
      if (m !== 0) return m;
      return a.line - b.line;
    });
    return rows;
  }

  count(): number {
    let total = 0;
    for (const entries of this.byModule.values()) {
      total += entries.length;
    }
    return total;
  }
}
