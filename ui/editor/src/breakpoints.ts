/*
 * Project-wide breakpoint store tracking known breakpoints across modules visited in the session.
 *
 * Pure data structure (no Monaco or DOM imports) so it can be unit-tested directly. Updated by
 * BridgeDebugger whenever the host pushes `setBreakpoints` for the active module, and pruned when
 * projects or modules close.
 */

export interface BreakpointEntry {
  project: string | null;
  module: string;
  line: number;
  text: string;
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
   * reported by the host, attaching trimmed source previews when available.
   */
  setForModule(
    project: string | null,
    module: string,
    lines: readonly number[],
    lineText?: (line: number) => string,
  ): void {
    const key = BreakpointStore.keyOf(project, module);
    const unique = [...new Set(lines.filter((n) => Number.isInteger(n) && n >= 1))].sort(
      (a, b) => a - b,
    );
    const next: BreakpointEntry[] = unique.map((line) => ({
      project,
      module,
      line,
      text: (lineText?.(line) ?? "").trim(),
    }));

    const prev = this.byModule.get(key) ?? [];
    if (
      prev.length === next.length &&
      prev.every(
        (p, i) =>
          p.line === next[i]!.line &&
          p.text === next[i]!.text &&
          p.project === next[i]!.project &&
          p.module === next[i]!.module,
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
