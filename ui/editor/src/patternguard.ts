/*
 * Keeps a regular expression that never comes back from freezing the page.
 *
 * A pattern can backtrack without end: `(.*)*x` over a line with no x in it. The find box
 * searches the module as it is typed, on the page's one thread, so a pattern half written is
 * run there, and one that runs away takes the editor with it: nothing draws, nothing answers,
 * and the only way back is to close the application. Nothing can stop a match from the thread
 * it runs on.
 *
 * So a pattern is run somewhere else first. A worker is handed the pattern and the module's
 * text; if it answers, the pattern is safe to run here; if it has not answered inside the
 * budget, it is ended and the pattern is refused. The engine does the same for Project and
 * All (engine/src/search.ts), with the vm's timeout where this has a worker's.
 *
 * `verdict` answers at once: "safe" or "runaway" when it knows, "pending" while the worker is
 * asked, and it calls `settled` when a pending answer arrives. The caller keeps what it is
 * showing while one is pending, which is a few milliseconds for any ordinary pattern.
 */

export type PatternVerdict = "safe" | "runaway" | "pending";

/** How long a pattern may take over the module before it is refused. */
const BUDGET_MS = 1000;

// The worker's whole program. It walks every match as the search will, up to the search's own
// limit, and says it finished.
const PROGRAM = `
  onmessage = ({ data }) => {
    const expression = new RegExp(data.pattern, data.flags);
    let seen = 0;
    for (let found = expression.exec(data.text); found !== null && seen < 10000; found = expression.exec(data.text)) {
      seen++;
      if (found[0].length === 0) { expression.lastIndex++; }
    }
    postMessage(data.ticket);
  };
`;

export class PatternGuard {
  private worker: Worker | null = null;
  private ticket = 0;
  private timer: number | undefined;

  /** The last question answered "safe": the same one asked again needs no worker. */
  private safeFor: string | null = null;

  /** Patterns refused, by pattern and flags. Text may change under one; a runaway stays one. */
  private readonly runaways = new Set<string>();

  /** The question the worker has now, if any. */
  private asking: string | null = null;

  verdict(
    pattern: string,
    flags: string,
    text: string,
    textKey: string,
    settled: () => void,
  ): PatternVerdict {
    const shape = `${flags}\u0000${pattern}`;
    const question = `${shape}\u0000${textKey}`;
    if (this.runaways.has(shape)) {
      return "runaway";
    }
    if (this.safeFor === question) {
      return "safe";
    }
    if (this.asking === question) {
      return "pending";
    }

    const worker = this.start();
    if (!worker) {
      // No worker to ask. The search runs as it did before there was a guard.
      return "safe";
    }

    const ticket = ++this.ticket;
    this.asking = question;
    window.clearTimeout(this.timer);

    worker.onmessage = ({ data }: MessageEvent<number>) => {
      if (data !== ticket) {
        return;
      }

      window.clearTimeout(this.timer);
      this.asking = null;
      this.safeFor = question;
      settled();
    };

    // An error is a pattern the worker could not build. The caller has already checked that it
    // parses, so leave the verdict to the search itself.
    worker.onerror = () => {
      window.clearTimeout(this.timer);
      this.asking = null;
      this.safeFor = question;
      settled();
    };

    this.timer = window.setTimeout(() => {
      if (ticket !== this.ticket) {
        return;
      }

      // Still matching. It cannot be told to stop, so it is ended, and the next question
      // gets a new one.
      worker.terminate();
      this.worker = null;
      this.asking = null;
      this.runaways.add(shape);
      if (this.runaways.size > 128) {
        const oldest = this.runaways.values().next().value;
        if (oldest !== undefined) {
          this.runaways.delete(oldest);
        }
      }
      settled();
    }, BUDGET_MS);

    worker.postMessage({ pattern, flags, text, ticket });
    return "pending";
  }

  /**
   * Takes a pattern as safe over a text without asking. For the text a replace has just
   * made: the pattern was run over the text before it, and the caller reads the matches
   * back in the same breath, which an answer a few milliseconds later would be too late for.
   */
  vouch(pattern: string, flags: string, textKey: string): void {
    this.safeFor = `${flags}\u0000${pattern}\u0000${textKey}`;
  }

  private start(): Worker | null {
    // One that is busy with an older question may be busy for ever. End it and ask a new one.
    if (this.worker && this.asking !== null) {
      this.worker.terminate();
      this.worker = null;
    }

    if (!this.worker) {
      try {
        const source = URL.createObjectURL(new Blob([PROGRAM], { type: "text/javascript" }));
        this.worker = new Worker(source);
        URL.revokeObjectURL(source);
      } catch {
        return null;
      }
    }

    return this.worker;
  }
}
