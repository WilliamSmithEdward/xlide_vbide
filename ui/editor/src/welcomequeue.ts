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
  /**
   * Whether this step counts toward the onboarding step indicator (e.g. "1 / 2").
   * Defaults to true for initial onboarding steps; set to false for dynamically appended
   * trailing popups (such as delayed automatic update notifications) so the onboarding
   * counter stays stable while the user reads step 1.
   */
  readonly counted?: boolean;
  readonly open: (ctx: WelcomeStepContext) => void;
}

export interface StartupWelcomeQueueOptions {
  /** Optional predicate returning true when another modal is standing and should not be clobbered. */
  hasBlockingModal?: () => boolean;
  /**
   * Optional subscription notifying when all standing modals have closed. When provided and
   * `hasBlockingModal()` returns true, the queue waits cleanly for modals to drain instead of
   * dropping remaining welcome steps.
   */
  waitForModalsClosed?: (callback: () => void) => () => void;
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
  /**
   * Appends a step onto the tail of a running queue (deduplicated by `step.id` against the
   * currently open step and all pending steps). Returns true when accepted or already present,
   * and false if the queue is not running or has been cancelled.
   */
  enqueue(step: StartupWelcomeStep): boolean;
}

let activeStartupQueue: StartupWelcomeQueue | null = null;
const cancelListeners = new Set<() => void>();

/** Returns true while a startup welcome queue is actively coordinating popups. */
export function isStartupWelcomeQueueActive(): boolean {
  return activeStartupQueue?.active() === true;
}

/**
 * Appends a step onto the active startup welcome queue, if one is running.
 * Returns true if the step was accepted or already queued/running; false otherwise.
 */
export function enqueueActiveWelcomeStep(step: StartupWelcomeStep): boolean {
  return activeStartupQueue?.enqueue(step) === true;
}

/**
 * Registers a callback invoked whenever `cancelActiveWelcomeQueue()` runs (for example when
 * `closeDialogs` aborts startup automation), even if the startup queue itself is already idle.
 */
export function registerWelcomeQueueCancelListener(callback: () => void): () => void {
  cancelListeners.add(callback);
  return () => {
    cancelListeners.delete(callback);
  };
}

/** Cancels any currently running startup welcome queue and notifies registered cancel listeners. */
export function cancelActiveWelcomeQueue(): void {
  activeStartupQueue?.cancel();
  activeStartupQueue = null;
  for (const listener of [...cancelListeners]) {
    listener();
  }
}

export function createStartupWelcomeQueue(
  steps: readonly StartupWelcomeStep[],
  options: StartupWelcomeQueueOptions = {},
): StartupWelcomeQueue {
  const queue: StartupWelcomeStep[] = [...steps];
  let started = false;
  let cancelled = false;
  let running = false;
  let nextIndex = 0;
  let currentStepId: string | null = null;
  let waitForModalsDispose: (() => void) | null = null;

  const disposeModalWait = (): void => {
    waitForModalsDispose?.();
    waitForModalsDispose = null;
  };

  const stepIndicatorFor = (index: number): WelcomeStepIndicator | undefined => {
    const target = queue[index];
    if (!target || target.counted === false) {
      return undefined;
    }
    let countedTotal = 0;
    let current = 0;
    for (let i = 0; i < queue.length; i += 1) {
      if (queue[i]!.counted !== false) {
        countedTotal += 1;
        if (i <= index) {
          current = countedTotal;
        }
      }
    }
    return countedTotal > 1 ? { current, total: countedTotal } : undefined;
  };

  const finish = (): void => {
    disposeModalWait();
    running = false;
    currentStepId = null;
    if (activeStartupQueue === handle) {
      activeStartupQueue = null;
    }
    if (!cancelled) {
      options.onComplete?.();
    }
  };

  const openStepAt = (index: number): void => {
    if (cancelled) {
      disposeModalWait();
      running = false;
      currentStepId = null;
      return;
    }
    if (index >= queue.length) {
      finish();
      return;
    }
    if (options.hasBlockingModal?.()) {
      if (options.waitForModalsClosed) {
        if (!waitForModalsDispose) {
          waitForModalsDispose = options.waitForModalsClosed(() => {
            if (cancelled) {
              disposeModalWait();
              return;
            }
            if (options.hasBlockingModal?.()) {
              return;
            }
            disposeModalWait();
            openStepAt(index);
          });
        }
        return;
      }
      // Without a modal-idle subscription, respect the standing modal rather than stacking.
      finish();
      return;
    }

    const stepDef = queue[index]!;
    nextIndex = index + 1;
    currentStepId = stepDef.id;
    let settled = false;

    const done = (doneOpts?: WelcomeStepDoneOptions): void => {
      if (settled) {
        return;
      }
      settled = true;
      currentStepId = null;
      if (cancelled) {
        disposeModalWait();
        running = false;
        return;
      }
      if (doneOpts?.stopQueue || nextIndex >= queue.length) {
        finish();
        return;
      }
      const barrier = doneOpts?.waitBeforeNext ?? null;
      const advance = (): void => {
        if (cancelled) {
          disposeModalWait();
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
      step: stepIndicatorFor(index),
      done,
    });
  };

  const handle: StartupWelcomeQueue = {
    start(): void {
      if (started || cancelled) {
        return;
      }
      started = true;
      if (queue.length === 0) {
        options.onComplete?.();
        return;
      }
      if (activeStartupQueue && activeStartupQueue !== handle) {
        activeStartupQueue.cancel();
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
      currentStepId = null;
      nextIndex = queue.length;
      disposeModalWait();
      if (activeStartupQueue === handle) {
        activeStartupQueue = null;
      }
    },
    active(): boolean {
      return running && !cancelled;
    },
    pendingCount(): number {
      return cancelled ? 0 : Math.max(0, queue.length - nextIndex);
    },
    enqueue(step: StartupWelcomeStep): boolean {
      if (!running || cancelled) {
        return false;
      }
      if (currentStepId === step.id || queue.slice(nextIndex).some((s) => s.id === step.id)) {
        return true;
      }
      queue.push({ ...step, counted: step.counted ?? false });
      return true;
    },
  };

  return handle;
}
