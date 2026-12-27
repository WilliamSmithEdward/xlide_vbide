/*
 * Break-Mode Call Stack frame model and parser (no Monaco or DOM imports).
 *
 * Parses VBE frame contexts (`Project.Module.Procedure` or `Module.Procedure`) and maintains
 * the active break-mode stack frame list for the docked Call Stack pane. Supports both single
 * stopped-procedure mode and full native VBE call-chain mode (#560).
 */

export interface CallStackFrame {
  index?: number;
  project: string | null;
  module: string;
  procedure: string;
  line: number | null;
  raw: string;
  navigable?: boolean;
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
  if (
    (trimmed.startsWith("[") && trimmed.endsWith("]")) ||
    (trimmed.startsWith("<") && trimmed.endsWith(">"))
  ) {
    return {
      project: null,
      module: "",
      procedure: trimmed,
      line: null,
      raw: trimmed,
      navigable: false,
    };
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
      navigable: true,
    };
  }
  if (parts.length === 2) {
    return {
      project: null,
      module: parts[0]!,
      procedure: parts[1]!,
      line,
      raw: trimmed,
      navigable: true,
    };
  }
  return {
    project: null,
    module: parts[0]!,
    procedure: "",
    line,
    raw: trimmed,
    navigable: true,
  };
}

export class CallStackStore {
  private stopped = false;
  private frames: CallStackFrame[] = [];
  private activeIndex = 0;
  private fullChain = false;
  private hostProvided = false;
  private lastBreakContext: { context: string | null; line: number | null } | null = null;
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

  isFullChain(): boolean {
    return this.fullChain;
  }

  activeFrameIndex(): number {
    return this.activeIndex;
  }

  all(): readonly CallStackFrame[] {
    return this.frames;
  }

  /** Replaces the stack with an explicit list of frames (e.g., from a host call-stack push). */
  setFrames(
    stopped: boolean,
    frames: readonly CallStackFrame[],
    activeIndex = 0,
    fullChain = false,
  ): void {
    const nextFrames = stopped ? [...frames] : [];
    const nextFullChain = stopped && fullChain && nextFrames.length > 0;
    const nextActiveIndex =
      nextFrames.length === 0 ? 0 : Math.min(Math.max(0, activeIndex), nextFrames.length - 1);
    const same =
      this.stopped === stopped &&
      this.fullChain === nextFullChain &&
      this.activeIndex === nextActiveIndex &&
      this.frames.length === nextFrames.length &&
      this.frames.every(
        (f, i) =>
          f.raw === nextFrames[i]!.raw &&
          f.line === nextFrames[i]!.line &&
          f.project === nextFrames[i]!.project &&
          f.index === nextFrames[i]!.index &&
          f.navigable === nextFrames[i]!.navigable,
      );
    if (same) {
      return;
    }
    this.stopped = stopped;
    this.frames = nextFrames;
    this.activeIndex = nextActiveIndex;
    this.fullChain = nextFullChain;
    this.emit();
  }

  /**
   * Applies a host-probed native Call Stack snapshot (#560). When `fullChain` is false while
   * still stopped (for example after switching back to "current" mode), falls back to the
   * latest Break-Mode context frame.
   */
  setHostFrames(
    stopped: boolean,
    frames: readonly CallStackFrame[],
    activeIndex = 0,
    fullChain = false,
  ): void {
    if (!stopped) {
      this.hostProvided = false;
      this.lastBreakContext = null;
      this.setFrames(false, [], 0, false);
      return;
    }
    if (frames.length > 0) {
      this.hostProvided = true;
      this.setFrames(true, frames, activeIndex, fullChain);
      return;
    }
    this.hostProvided = false;
    const top = this.lastBreakContext?.context
      ? parseCallStackFrame(this.lastBreakContext.context, this.lastBreakContext.line)
      : null;
    this.setFrames(true, top ? [top] : [], 0, false);
  }

  /** Updates the top active frame from the Locals context string and current execution line. */
  setFromBreakContext(stopped: boolean, context: string | null, line: number | null): void {
    if (!stopped) {
      this.hostProvided = false;
      this.lastBreakContext = null;
      this.setFrames(false, [], 0, false);
      return;
    }
    this.lastBreakContext = { context, line };
    // Preserve host-pushed frames (full native call chain, or host-supplied current frame when
    // the Locals window reports no context) across routine Locals refreshes.
    if (this.hostProvided && this.frames.length > 0 && (this.fullChain || !context)) {
      return;
    }
    const top = context ? parseCallStackFrame(context, line) : null;
    this.setFrames(true, top ? [top] : [], 0, false);
  }
}
