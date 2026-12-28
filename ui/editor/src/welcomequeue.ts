/*
 * Sequential Startup Welcome Queue.
 *
 * Ensures multiple startup announcements (such as the Language picker and the Code Style
 * introduction) never stack modal backdrops on top of one another, never fight over focus or
 * Escape handling, wait for any async language switch between steps, and show a concise step
 * indicator (e.g. "1 / 2") only when more than one announcement is queued for this session.
 */

export interface WelcomeStepIndicator {
  readonly current: number;
  readonly total: number;
}

export interface WelcomeStepDoneOptions {
  /** Optional promise to await before opening the next step (for example a locale pack load). */
  waitBeforeNext?: Promise<unknown> | null;
  /** Stop advancing remaining queued announcements for this session. */
  stopQueue?: boolean;
}

export interface WelcomeStepContext {
  /** Populated only when 2+ startup announcements are queued; undefined for a single popup. */
  readonly step: WelcomeStepIndicator | undefined;
  /** Invoke once the current step (and any modal it directly launched) has finished closing. */
  readonly done: (options?: WelcomeStepDoneOptions) => void;
}

export interface StartupWelcomeStep {
  readonly id: string;
  readonly open: (ctx: WelcomeStepContext) => void;
}

export interface StartupWelcomeQueueOptions {
  /** Optional predicate returning true when another modal is standing and should not be clobbered. */
  hasBlockingModal?: () => boolean;
  /** Optional promise awaited before opening the first queued step (for example initial locale load). */
  waitBeforeFirst?: Promise<unknown> | null;
  /** Invoked once the entire queue finishes (or stops) without cancellation. */
  onComplete?: () => void;
}

export interface StartupWelcomeQueue {
  start(): void;
  cancel(): void;
  active(): boolean;
  pendingCount(): number;
}

let activeStartupQueue: StartupWelcomeQueue | null = null;

/** Cancels any currently running startup welcome queue (used by harness closeDialogs). */
export function cancelActiveWelcomeQueue(): void {
  activeStartupQueue?.cancel();
  activeStartupQueue = null;
}

export function createStartupWelcomeQueue(
  steps: readonly StartupWelcomeStep[],
  options: StartupWelcomeQueueOptions = {},
): StartupWelcomeQueue {
  const queue = [...steps];
  const total = queue.length;
  let started = false;
  let cancelled = false;
  let running = false;
  let nextIndex = 0;

  const finish = (): void => {
    running = false;
    if (activeStartupQueue === handle) {
      activeStartupQueue = null;
    }
    if (!cancelled) {
      options.onComplete?.();
    }
  };

  const openStepAt = (index: number): void => {
    if (cancelled) {
      running = false;
      return;
    }
    if (index >= total) {
      finish();
      return;
    }
    if (options.hasBlockingModal?.()) {
      // Respect a modal the user explicitly opened during an async transition rather than stacking.
      finish();
      return;
    }

    const stepDef = queue[index]!;
    nextIndex = index + 1;
    let settled = false;

    const done = (doneOpts?: WelcomeStepDoneOptions): void => {
      if (settled) {
        return;
      }
      settled = true;
      if (cancelled) {
        running = false;
        return;
      }
      if (doneOpts?.stopQueue || nextIndex >= total) {
        finish();
        return;
      }
      const barrier = doneOpts?.waitBeforeNext ?? null;
      const advance = (): void => {
        if (cancelled) {
          running = false;
          return;
        }
        openStepAt(nextIndex);
      };
      if (barrier) {
        void Promise.resolve(barrier)
          .catch(() => {})
          .then(() => Promise.resolve())
          .then(advance);
      } else {
        void Promise.resolve().then(advance);
      }
    };

    stepDef.open({
      step: total > 1 ? { current: index + 1, total } : undefined,
      done,
    });
  };

  const handle: StartupWelcomeQueue = {
    start(): void {
      if (started || cancelled) {
        return;
      }
      started = true;
      if (total === 0) {
        options.onComplete?.();
        return;
      }
      running = true;
      activeStartupQueue = handle;
      if (options.waitBeforeFirst) {
        void Promise.resolve(options.waitBeforeFirst)
          .catch(() => {})
          .then(() => openStepAt(0));
      } else {
        openStepAt(0);
      }
    },
    cancel(): void {
      cancelled = true;
      running = false;
      nextIndex = total;
      if (activeStartupQueue === handle) {
        activeStartupQueue = null;
      }
    },
    active(): boolean {
      return running && !cancelled;
    },
    pendingCount(): number {
      return cancelled ? 0 : Math.max(0, total - nextIndex);
    },
  };

  return handle;
}
