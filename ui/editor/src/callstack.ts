/*
 * Break-Mode Call Stack frame model and parser (no Monaco or DOM imports).
 *
 * Parses VBE frame contexts (`Project.Module.Procedure` or `Module.Procedure`) and maintains
 * the active break-mode stack frame list for the docked Call Stack pane.
 */

export interface CallStackFrame {
  project: string | null;
  module: string;
  procedure: string;
  line: number | null;
  raw: string;
}

/**
 * Parses a VBE context or stack-frame string such as `"VBAProject.Module1.Calculate"` or
 * `"Helper.DemoV110"` into structured fields.
 */
export function parseCallStackFrame(
  raw: string,
  line: number | null = null,
): CallStackFrame | null {
  const trimmed = raw.trim();
  if (!trimmed) {
    return null;
  }
  const parts = trimmed
    .split(".")
    .map((p) => p.trim())
    .filter(Boolean);
  if (parts.length >= 3) {
    return {
      project: parts[0]!,
      module: parts[1]!,
      procedure: parts.slice(2).join("."),
      line,
      raw: trimmed,
    };
  }
  if (parts.length === 2) {
    return {
      project: null,
      module: parts[0]!,
      procedure: parts[1]!,
      line,
      raw: trimmed,
    };
  }
  return {
    project: null,
    module: parts[0]!,
    procedure: "",
    line,
    raw: trimmed,
  };
}

export class CallStackStore {
  private stopped = false;
  private frames: CallStackFrame[] = [];
  private readonly listeners = new Set<() => void>();

  onDidChange(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private emit(): void {
    for (const listener of this.listeners) {
      listener();
    }
  }

  isStopped(): boolean {
    return this.stopped;
  }

  all(): readonly CallStackFrame[] {
    return this.frames;
  }

  /** Replaces the stack with an explicit list of frames (e.g., from a host call-stack push). */
  setFrames(stopped: boolean, frames: readonly CallStackFrame[]): void {
    const nextFrames = stopped ? [...frames] : [];
    const same =
      this.stopped === stopped &&
      this.frames.length === nextFrames.length &&
      this.frames.every(
        (f, i) =>
          f.raw === nextFrames[i]!.raw &&
          f.line === nextFrames[i]!.line &&
          f.project === nextFrames[i]!.project,
      );
    if (same) {
      return;
    }
    this.stopped = stopped;
    this.frames = nextFrames;
    this.emit();
  }

  /** Updates the top active frame from the Locals context string and current execution line. */
  setFromBreakContext(stopped: boolean, context: string | null, line: number | null): void {
    if (!stopped) {
      this.setFrames(false, []);
      return;
    }
    const top = context ? parseCallStackFrame(context, line) : null;
    this.setFrames(true, top ? [top] : []);
  }
}
