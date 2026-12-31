/*
 * The Source Control pane: the project's modules against the branch head, the folder against
 * the project, and the history behind both - with commit, import, export, the remotes, a
 * past-version tab and restore. docs/source-control.md is the design.
 *
 * IT PULLS RATHER THAN BEING PUSHED, the Changes pane's rule for the Changes pane's reason and
 * a heavier one: every answer here runs git.exe, which is seconds rather than milliseconds. So
 * the host is asked when the pane is opened, when a button is pressed, and a quiet moment after
 * the host taps it to say the folder or the repository moved - never on the write path.
 *
 * ONE BRAIN, TWO DOORS. Every request here is the xlide api's `scm` route in the same words,
 * and every action leaves the state the route's would: the pane redraws from the status the
 * host embeds in each action's reply, so what it shows after Commit is what `GET scm` answers.
 */

import type { OpenFiles } from "./changespane.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import { isImeComposing, onDidChangeUiLanguage, uiT } from "./i18n.js";
import { ScmListSplitter, installBranchSelect } from "./scm/controls.js";
import { ScmDiffController } from "./scm/diff.js";
import { ScmModals } from "./scm/modals.js";
import {
  LOG_LIMIT,
  asString,
  commitsOf,
  focusKeyOf,
  selectionOf,
  statusOf,
  type BlameControl,
  type ScmCommit,
  type ScmPaneProbe,
  type ScmRequest,
  type ScmStatus,
} from "./scm/model.js";
import { createScmPaneProbe } from "./scm/probe.js";
import {
  renderBranches,
  renderCommit,
  renderEmptyList,
  renderOutsideRow,
  renderRemote,
  renderRow,
  renderSection,
  renderState,
} from "./scm/renderers.js";

export type {
  BlameControl,
  ScmBranch,
  ScmCommit,
  ScmCommitFile,
  ScmOutsideRow,
  ScmPaneProbe,
  ScmRequest,
  ScmRow,
  ScmStatus,
} from "./scm/model.js";

let livePane: ScmPaneProbe | null = null;

/** The Source Control pane's probe, or null before one has been built. */
export const scmPaneProbe = (): ScmPaneProbe | null => livePane;

export class ScmPane {
  private readonly list: HTMLElement;
  private readonly diff: HTMLElement;
  private readonly notice: HTMLElement;
  private readonly message: HTMLTextAreaElement;
  private readonly title: HTMLElement;
  private readonly refresh: HTMLButtonElement;
  private readonly commit: HTMLButtonElement;
  private readonly exportButton: HTMLButtonElement;
  private readonly importButton: HTMLButtonElement;
  private readonly fetch: HTMLButtonElement;
  private readonly pull: HTMLButtonElement;
  private readonly push: HTMLButtonElement;
  private readonly blameButton: HTMLButtonElement;
  private readonly branch: HTMLSelectElement;
  private readonly file: HTMLSelectElement;
  private readonly body: HTMLElement;
  private readonly splitter: ScmListSplitter;
  private readonly modals: ScmModals;
  private readonly diffView: ScmDiffController;

  /** The stamp the rows were read at, against the newest the host has sent - see stamped(). */
  private drawnStamp = 0;
  private hostStamp = 0;

  /** Whether the remote line shows its input over an attached remote: Change was pressed. */
  private remoteEditing = false;
  private followTimer: ReturnType<typeof setTimeout> | undefined;

  private state: ScmStatus | null = null;
  private commits: ScmCommit[] = [];
  private busy = false;
  private inFlightRun: Promise<unknown> | null = null;

  /** Whether a read has been asked for at all: before the first, the pane offers Refresh. */
  private asked = false;

  /**
   * Rows the developer UNTICKED, by module. Kept as the inverse so a row arriving in a later
   * read is ticked by default - a change the developer has not seen is one they most likely
   * mean to commit, and the tick is where they say otherwise.
   */
  private readonly unticked = new Set<string>();

  /** Commits unfolded in the history, by short hash. */
  private readonly opened = new Set<string>();

  /** The suggestion the message box was last filled from, so a fresh one may replace it. */
  private lastSuggested = "";

  /** What the select was last built from, so an unchanged session leaves an open popup alone. */
  private fileSignature = "";

  private lastDrawnProject = "";

  constructor(
    private readonly root: HTMLElement,
    private readonly ask: ScmRequest,
    private readonly files: OpenFiles,
    private readonly blame: BlameControl,
    private readonly focusEditor?: () => void,
  ) {
    this.list = root.querySelector("#scm-list") as HTMLElement;
    this.diff = root.querySelector("#scm-diff") as HTMLElement;
    this.notice = root.querySelector("#scm-notice") as HTMLElement;
    this.message = root.querySelector("#scm-message") as HTMLTextAreaElement;
    this.title = root.querySelector("#scm-project") as HTMLElement;
    this.refresh = root.querySelector("#scm-refresh") as HTMLButtonElement;
    this.commit = root.querySelector("#scm-commit") as HTMLButtonElement;
    this.exportButton = root.querySelector("#scm-export") as HTMLButtonElement;
    this.importButton = root.querySelector("#scm-import") as HTMLButtonElement;
    this.fetch = root.querySelector("#scm-fetch") as HTMLButtonElement;
    this.pull = root.querySelector("#scm-pull") as HTMLButtonElement;
    this.push = root.querySelector("#scm-push") as HTMLButtonElement;
    this.blameButton = root.querySelector("#scm-blame") as HTMLButtonElement;
    this.branch = root.querySelector("#scm-branch") as HTMLSelectElement;
    this.file = root.querySelector("#scm-file") as HTMLSelectElement;
    this.body = root.querySelector("#scm-body") as HTMLElement;
    const splitterEl = root.querySelector("#scm-splitter") as HTMLElement;

    this.splitter = new ScmListSplitter(this.body, this.list, splitterEl);
    this.modals = new ScmModals({
      isBusy: () => this.busy,
      hasInFlightRun: () => this.inFlightRun !== null,
      waitForInFlight: async () => {
        if (this.inFlightRun) {
          await this.inFlightRun;
        }
      },
      getState: () => this.state,
      getProject: () => this.file.value,
      getHostStamp: () => this.hostStamp,
      runExclusiveTask: (fn) => this.runExclusiveTask(fn),
      askProject: (project, args) => this.ask(project ? { project, ...args } : args),
      onBranchCreated: (status, asOf, detail) => {
        if (status) {
          this.adopt(status);
          this.drawnStamp = asOf;
        }
        this.setNotice(detail, false);
        this.draw();
      },
      refreshLogAfterBranch: async (askedProject) => {
        if (this.state?.state === "ready") {
          try {
            const commits = await this.readLog(askedProject);
            if (this.file.value === askedProject) {
              this.commits = commits;
              this.draw();
            }
          } catch {
            // Branch switch succeeded; leave history as-is if the follow-up log read fails.
          }
        }
      },
      refreshAfterRestore: async () => {
        await this.run();
      },
    });
    this.diffView = new ScmDiffController({
      diff: this.diff,
      getProject: () => this.file.value,
      getState: () => this.state,
      getCommitCount: () => this.commits.length,
      askWithProject: (args) => this.ask(this.withProject(args)),
      setNotice: (text, error) => this.setNotice(text, error),
      redrawPane: () => this.draw(),
      confirmRestore: (showing) => this.modals.confirmRestore(showing),
    });

    livePane = this.probe();
    this.splitter.install();

    // A FILE CHOICE IS A DIFFERENT REPOSITORY, not a filter over one: every project remembers
    // its own folder. What is on screen is dropped first, so a comparison from the old file's
    // rows is never read as the new one's.
    this.file.addEventListener("change", () => {
      this.forgetProject();
      void this.run();
    });

    this.filesChanged();

    this.refresh.addEventListener("click", () => void this.run());
    this.commit.addEventListener("click", () => void this.runCommit());
    this.exportButton.addEventListener("click", () => void this.run({ action: "export" }));
    this.importButton.addEventListener("click", () => void this.run({ action: "import" }));
    this.fetch.addEventListener("click", () => void this.run({ action: "fetch" }));
    this.pull.addEventListener("click", () => void this.run({ action: "pull" }));
    this.push.addEventListener("click", () => void this.run({ action: "push" }));
    this.blameButton.addEventListener("click", () => {
      this.blame.toggle();
      this.drawBlameButton();
    });

    installBranchSelect(this.branch, {
      getCurrentBranch: () => this.state?.branch ?? "",
      onNewBranch: () => this.modals.askNewBranch(),
      onCheckout: (ref) => void this.run({ action: "checkout", ref }),
    });

    this.message.addEventListener("input", () => this.enable());
    this.message.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        this.focusEditor?.();
        return;
      }
      if (event.key === "Enter" && (event.ctrlKey || event.metaKey) && !this.commit.disabled) {
        event.preventDefault();
        this.commit.click();
      }
    });

    this.list.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      const target = event.target as HTMLElement | null;
      if (target instanceof HTMLInputElement && target.type !== "checkbox") {
        if (event.key === "Escape") {
          event.preventDefault();
          this.focusEditor?.();
        }
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        this.focusEditor?.();
        return;
      }
      if (
        event.key !== "ArrowDown" &&
        event.key !== "ArrowUp" &&
        event.key !== "Home" &&
        event.key !== "End"
      ) {
        return;
      }
      const items = [
        ...this.list.querySelectorAll<HTMLElement>(
          '.scm-entry[tabindex="0"], .scm-commit-head, .scm-commit-file',
        ),
      ];
      if (items.length === 0) {
        return;
      }
      const current = target?.closest<HTMLElement>(
        '.scm-entry[tabindex="0"], .scm-commit-head, .scm-commit-file',
      );
      const idx = current ? items.indexOf(current) : -1;
      event.preventDefault();
      const next =
        event.key === "Home"
          ? items[0]
          : event.key === "End"
            ? items[items.length - 1]
            : idx < 0
              ? items[0]
              : items[
                  Math.max(
                    0,
                    Math.min(items.length - 1, idx + (event.key === "ArrowDown" ? 1 : -1)),
                  )
                ];
      next?.focus();
    });

    this.draw();
    onDidChangeUiLanguage(() => {
      this.draw();
      this.diffView.draw();
    });
  }

  /**
   * The host saw the folder or the repository move. The pane follows a quiet moment later, once
   * it has been read at all: a burst of exports is one re-read, and a pane nobody has opened
   * stays free. The DOM is not touched here; `behind` is read by the probe.
   */
  stamped(stamp: number): void {
    if (stamp <= this.hostStamp) {
      return;
    }

    this.hostStamp = stamp;
    this.followLater();
  }

  /**
   * Schedules the re-read a stamp asks for: a quiet moment later, only once the pane has been
   * asked at all, and only while it is showing. A hidden pane runs no git - it is behind, and
   * shown() reads it when it comes forward. A pane still busy with an action when the moment
   * comes is re-armed rather than dropped: a commit or a push takes seconds, and the stamp its
   * own export raised, or an outside edit that landed meanwhile, is still owed a read.
   */
  private followLater(): void {
    clearTimeout(this.followTimer);
    if (!this.asked || this.root.hidden) {
      return;
    }

    this.followTimer = setTimeout(() => {
      this.followTimer = undefined;
      if (this.root.hidden || this.hostStamp <= this.drawnStamp) {
        return;
      }
      if (this.busy) {
        this.followLater();
        return;
      }

      void this.run();
    }, 1500);
  }

  /** Asked for when the pane is opened, which is the only time any of this costs anything. */
  shown(): void {
    this.filesChanged();
    void this.run();
  }

  /** The blame layer moved on its own (the editor's action or the api); the button follows. */
  blameChanged(): void {
    this.drawBlameButton();
  }

  /** The blame layer asked the host and was refused: the words go where every refusal goes. */
  blameFailed(message: string): void {
    this.setNotice(message, true);
    this.drawBlameButton();
  }

  /**
   * Rebuilds the file list from the session as it stands. A closed file drops out, and if it
   * was the one being shown the pane falls back to the file the developer is actually in.
   */
  filesChanged(): void {
    const { names, current } = this.files();
    const signature = JSON.stringify([names, current]);
    if (signature === this.fileSignature) {
      return;
    }

    this.fileSignature = signature;
    const chosen = this.file.value;
    const kept = names.find((name) => name.toLowerCase() === chosen.toLowerCase());

    this.file.replaceChildren();
    for (const name of names) {
      const option = document.createElement("option");
      option.value = name;
      option.textContent = name;
      this.file.appendChild(option);
    }

    // One file is not a choice; the name beside it goes the other way, so the project is said
    // exactly once either way.
    this.file.hidden = names.length < 2;
    this.title.hidden = !this.file.hidden;
    const validCurrent = current
      ? names.find((name) => name.toLowerCase() === current.toLowerCase())
      : undefined;
    this.file.value = kept ?? validCurrent ?? names[0] ?? "";

    if (this.file.value !== chosen) {
      this.forgetProject();
      if (this.asked && !this.root.hidden) {
        void this.run();
      } else {
        this.draw();
      }
    }
  }

  /** Migrates the selected workbook option and standing status when an unsaved workbook is saved under a new name. */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }

    const wasChosen = this.file.value.toLowerCase() === oldLow;
    let oldOpt: HTMLOptionElement | null = null;
    let existingNext: HTMLOptionElement | null = null;
    for (const opt of [...this.file.options]) {
      const low = opt.value.toLowerCase();
      if (low === oldLow) {
        oldOpt = opt;
      } else if (low === nextLow) {
        existingNext = opt;
      }
    }
    if (oldOpt) {
      if (existingNext) {
        oldOpt.remove();
      } else {
        oldOpt.value = nextTrimmed;
        oldOpt.textContent = nextTrimmed;
      }
    }
    if (wasChosen) {
      this.file.value = nextTrimmed;
    }
    if (this.lastDrawnProject.toLowerCase() === oldLow) {
      this.lastDrawnProject = nextTrimmed;
    }
    if (this.state && this.state.project.toLowerCase() === oldLow) {
      this.state = { ...this.state, project: nextTrimmed };
      if (!this.title.hidden) {
        this.title.textContent = nextTrimmed;
      }
    }
    this.fileSignature = "";
  }

  private forgetProject(): void {
    this.diffView.reset();
    this.remoteEditing = false;
    this.state = null;
    this.commits = [];
    this.unticked.clear();
    this.opened.clear();
    this.lastSuggested = "";
    this.message.value = "";
    this.setNotice("", false);
  }

  private withProject(args: Record<string, string>): Record<string, string> {
    return this.file.value ? { project: this.file.value, ...args } : args;
  }

  private async runExclusiveTask(
    fn: () => Promise<Record<string, unknown>>,
  ): Promise<Record<string, unknown>> {
    const task = (async (): Promise<Record<string, unknown>> => {
      this.busy = true;
      this.enable();
      try {
        return await fn();
      } catch (failed) {
        return { error: failed instanceof Error ? failed.message : String(failed) };
      } finally {
        this.busy = false;
        this.enable();
      }
    })();
    this.inFlightRun = task;
    try {
      return await task;
    } finally {
      if (this.inFlightRun === task) {
        this.inFlightRun = null;
      }
    }
  }

  /**
   * One round trip: the status, or an action whose reply embeds the status. Then, when there
   * is a repository, the history. Busy-gated, so two presses are one ask.
   */
  private run(
    args: Record<string, string> = {},
    body = "",
  ): Promise<Record<string, unknown> | null> {
    if (this.busy) {
      return Promise.resolve(null);
    }

    const task = this.runCore(args, body);
    this.inFlightRun = task;
    void task.finally(() => {
      if (this.inFlightRun === task) {
        this.inFlightRun = null;
      }
    });
    return task;
  }

  private async runCore(
    args: Record<string, string> = {},
    body = "",
  ): Promise<Record<string, unknown> | null> {
    this.busy = true;
    this.asked = true;
    this.enable();
    if (!this.state) {
      this.draw();
    }

    // Stamped BEFORE the ask: a move recorded while the request is in flight may or may not be
    // in this answer, and "there is newer" is the safe direction to err in.
    const asOf = this.hostStamp;
    // And the project it is asked of. The file select stays live while a read is in flight, and
    // this gate swallows the read its change asks for: without the check below the first
    // project's rows, branch and remote were drawn under the second one's name, and Commit sent
    // the first's module names to the second.
    const askedOf = this.file.value;
    let moved = false;
    let answer: Record<string, unknown> | null = null;
    try {
      answer = await this.ask(this.withProject(args), body);
      moved = this.file.value !== askedOf;

      if (moved) {
        // Nobody's answer now. The read the change asked for goes out below.
      } else if (typeof answer.error === "string") {
        this.setNotice(answer.error, true);
      } else {
        const status = statusOf(answer.status ?? answer);
        if (status) {
          this.adopt(status);
          this.drawnStamp = asOf;
        }

        // The input folds away once the remote it typed is the one the status shows.
        if (args.action === "remote") {
          this.remoteEditing = false;
        }

        // An undone commit's message returns to the box - over an empty box or the suggestion
        // the status just put there; a message the developer typed is theirs and stays. Held as
        // typed from then on, so a later suggestion does not replace it either.
        if (args.action === "undo" && typeof answer.message === "string") {
          this.fillMessage(answer.message);
          this.lastSuggested = "";

          // A comparison of a file at the undone commit, and the commit's unfolded state, are
          // about a commit the branch no longer has.
          const gone = asString(answer.short);
          this.opened.delete(gone);
          this.diffView.clearIfCommitGone(gone);
        }

        // An action's own words are worth showing; a bare read's "ready" is not.
        this.setNotice(args.action ? asString(answer.detail) : "", false);
        const commits = this.state?.state === "ready" ? await this.readLog(askedOf) : [];
        if (this.file.value === askedOf) {
          this.commits = commits;
        } else {
          moved = true;
          this.forgetProject();
        }
      }
    } catch (failed) {
      moved = this.file.value !== askedOf;
      if (!moved) {
        this.setNotice(failed instanceof Error ? failed.message : String(failed), true);
      }
    } finally {
      this.busy = false;
      moved = moved || this.file.value !== askedOf;
      if (moved) {
        answer = null;
        void this.run();
      } else {
        this.draw();

        // The comparison on screen is asked again, because its rows may have moved with the
        // status; and a stamp that landed while this read was in flight is still owed one.
        if (this.diffView.getShowing()) {
          void this.diffView.refresh();
        }
        if (this.hostStamp > this.drawnStamp) {
          this.followLater();
        }
      }
    }

    return answer;
  }

  private async readLog(project: string): Promise<ScmCommit[]> {
    const args: Record<string, string> = { action: "log", limit: String(LOG_LIMIT) };
    const answer = await this.ask(project ? { project, ...args } : args);
    return typeof answer.error === "string" ? [] : commitsOf(answer.commits);
  }

  private adopt(status: ScmStatus): void {
    this.state = status;

    // A row that left the rows leaves the untick set too, so a module that comes back later
    // arrives ticked like any newcomer.
    const named = new Set(status.rows.map((row) => row.module.toLowerCase()));
    for (const held of [...this.unticked]) {
      if (!named.has(held)) {
        this.unticked.delete(held);
      }
    }

    // A comparison of a row that is no longer a row is history, not a lie: it stays until the
    // developer clicks elsewhere, and the read that brought this status asks it again once it
    // has drawn (run's finally), because the rows it lined up may have moved.
    this.fillMessage(status.suggestedMessage);
  }

  /**
   * The message box comes pre-filled from the change-log rounds since the last commit, which is
   * where an agent's work becomes a reviewable commit. Only over an EMPTY box or the previous
   * suggestion: a message the developer typed is theirs.
   */
  private fillMessage(suggested: string): void {
    const current = this.message.value;
    if (current.trim() === "" || current === this.lastSuggested) {
      this.message.value = suggested;
    }
    this.lastSuggested = suggested;
  }

  private async runCommit(): Promise<void> {
    const message = this.message.value.trim();
    const ticked = this.tickedModules();
    if (!message) {
      this.setNotice(uiT("ui.vbide.scm.commitMessageRequired"), true);
      this.message.focus();
      return;
    }

    if (ticked.length === 0) {
      this.setNotice(uiT("ui.vbide.scm.commitRowRequired"), true);
      return;
    }

    const answer = await this.run({ action: "commit", message }, ticked.join("\n"));
    if (answer && typeof answer.error !== "string") {
      // The message is spent. The box refills from the next suggestion, which after a commit
      // of everything is empty.
      this.message.value = "";
      this.lastSuggested = "";
      this.fillMessage(this.state?.suggestedMessage ?? "");
      this.enable();
    }
  }

  private tickedModules(): string[] {
    return (this.state?.rows ?? [])
      .filter((row) => !this.unticked.has(row.module.toLowerCase()))
      .map((row) => row.module);
  }

  private setNotice(text: string, error: boolean): void {
    const shown = text.length > 0 ? localizeHostMessage(text, uiT) : "";
    this.notice.textContent = shown;
    this.notice.classList.toggle("scm-notice-error", error && shown.length > 0);
  }

  /** Which controls mean anything in this state. */
  private enable(): void {
    const ready = this.state?.state === "ready" && !this.busy;
    this.refresh.disabled = this.busy;
    this.commit.disabled =
      !ready || this.tickedModules().length === 0 || this.message.value.trim() === "";
    this.exportButton.disabled = !ready;
    this.importButton.disabled = !ready || (this.state?.outside.length ?? 0) === 0;
    // The remote verbs need a remote, and without one a press would only be refused; the remote
    // line above the rows is where one is attached.
    const attached = ready && (this.state?.remoteUrl ?? "") !== "";
    this.fetch.disabled = !attached;
    this.pull.disabled = !attached;
    this.push.disabled = !attached;
    this.branch.disabled = !ready;
    // Shown with no branch at all, because its last entry is how the first one is made.
    this.branch.hidden = !this.state || this.state.state !== "ready";
    this.message.hidden = !this.state || this.state.state !== "ready";

    // Blame reads the repository the pane is showing; with none there is nothing to paint from,
    // and a press would only be refused.
    this.blameButton.disabled = !this.state || this.state.state !== "ready";
  }

  private drawBlameButton(): void {
    this.blameButton.setAttribute("aria-pressed", this.blame.on() ? "true" : "false");
  }

  /**
   * Draws the pane, and puts back what a redraw has no business taking.
   *
   * The list is rebuilt whole on every status, every busy flip and every commit opened, and a
   * rebuild made of new elements drops two things the user was holding: the keyboard focus, which
   * fell to the page so the next Tab started from the top, and whatever was typed into the remote
   * URL or the identity boxes and not yet saved, which went back to what the repository says.
   * Both are carried across by what the element IS (its id, or its row), not by the element.
   */
  private draw(): void {
    const at = document.activeElement;
    const focused = at instanceof HTMLElement && this.list.contains(at) ? focusKeyOf(at) : null;
    const typed = new Map<string, { value: string; start: number | null; end: number | null }>();
    for (const input of this.list.querySelectorAll<HTMLInputElement>(
      "input[id]:not([type=checkbox])",
    )) {
      if (input.value !== input.dataset.drawn) {
        typed.set(input.id, { value: input.value, ...selectionOf(input) });
      }
    }

    this.drawNow();

    for (const input of this.list.querySelectorAll<HTMLInputElement>(
      "input[id]:not([type=checkbox])",
    )) {
      input.dataset.drawn = input.value;
      const held = typed.get(input.id);
      if (held) {
        input.value = held.value;
        if (held.start !== null) {
          try {
            input.setSelectionRange(held.start, held.end ?? held.start);
          } catch {
            // An input type that has no selection to set: the text is back, which is the point.
          }
        }
      }
    }

    if (focused !== null && !this.list.contains(document.activeElement)) {
      for (const one of this.list.querySelectorAll<HTMLElement>("button, input, [tabindex]")) {
        if (focusKeyOf(one) === focused) {
          one.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  private drawNow(): void {
    const state = this.state;
    const projectName = state?.project ?? "";
    const scrollTop =
      projectName !== "" && projectName === this.lastDrawnProject ? this.list.scrollTop : 0;
    this.lastDrawnProject = projectName;

    this.title.textContent = projectName;
    renderBranches(this.branch, state);
    this.enable();
    this.drawBlameButton();

    if (!state) {
      this.list.replaceChildren(
        renderEmptyList(this.busy, this.asked, this.notice.textContent ?? "", () => {
          void this.run();
        }),
      );
      this.diffView.draw();
      return;
    }

    if (state.state !== "ready") {
      this.list.replaceChildren(
        renderState(state, {
          busy: this.busy,
          onRun: (args) => void this.run(args),
          onNotice: (text, error) => this.setNotice(text, error),
        }),
      );
      this.diffView.draw();
      return;
    }

    const fragment = document.createDocumentFragment();
    fragment.appendChild(
      renderRemote(state, {
        busy: this.busy,
        remoteEditing: this.remoteEditing,
        onStartEdit: () => {
          this.remoteEditing = true;
          this.draw();
          const input = this.root.querySelector<HTMLInputElement>("#scm-remote-url");
          input?.focus();
          input?.select();
        },
        onCancelEdit: () => {
          this.remoteEditing = false;
          this.draw();
        },
        onSubmitUrl: (url) => void this.run({ action: "remote", url }),
        onNotice: (text, error) => this.setNotice(text, error),
      }),
    );

    const toggleAction =
      state.rows.length > 1
        ? {
            allSelected: this.allChangesSelected(),
            onToggle: () => {
              if (!this.state) {
                return;
              }
              if (this.allChangesSelected()) {
                for (const row of this.state.rows) {
                  this.unticked.add(row.module.toLowerCase());
                }
              } else {
                this.unticked.clear();
              }
              this.enable();
              this.draw();
            },
          }
        : undefined;
    fragment.appendChild(
      renderSection(
        uiT("ui.vbide.scm.sectionChanges"),
        state.rows.length,
        state.covers ? localizeHostMessage(state.covers, uiT) : "",
        toggleAction,
        "changes",
      ),
    );

    if (state.rows.length === 0) {
      const clean = document.createElement("div");
      clean.className = "scm-empty";
      clean.textContent = state.lastCommit
        ? uiT("ui.vbide.scm.nothingToCommitLast", {
            short: state.lastCommit.short,
            subject: state.lastCommit.subject,
          })
        : uiT("ui.vbide.scm.nothingToCommit");
      fragment.appendChild(clean);
    }
    for (const row of state.rows) {
      fragment.appendChild(
        renderRow(row, {
          showing: this.diffView.getShowing(),
          unticked: this.unticked,
          listRoot: this.list,
          onToggleTick: (module, checked) => {
            if (checked) {
              this.unticked.delete(module.toLowerCase());
            } else {
              this.unticked.add(module.toLowerCase());
            }
            this.enable();
            this.syncChangesToggleButton();
          },
          onOpenRow: (module) => void this.diffView.openRow(module),
        }),
      );
    }

    if (state.outside.length > 0) {
      fragment.appendChild(
        renderSection(
          uiT("ui.vbide.scm.sectionFolder"),
          state.outside.length,
          uiT("ui.vbide.scm.sectionFolderHint"),
          undefined,
          "folder",
        ),
      );
      for (const row of state.outside) {
        fragment.appendChild(renderOutsideRow(row));
      }
    }

    fragment.appendChild(
      renderSection(
        uiT("ui.vbide.scm.sectionHistory"),
        this.commits.length,
        "",
        undefined,
        "history",
      ),
    );
    if (this.commits.length === 0) {
      const none = document.createElement("div");
      none.className = "scm-empty";
      none.textContent = uiT("ui.vbide.scm.noCommitsYet");
      fragment.appendChild(none);
    }
    for (const commit of this.commits) {
      fragment.appendChild(
        renderCommit(commit, {
          state,
          busy: this.busy,
          opened: this.opened,
          showing: this.diffView.getShowing(),
          onToggleOpen: (short) => {
            if (this.opened.has(short)) {
              this.opened.delete(short);
            } else {
              this.opened.add(short);
            }
            this.draw();
          },
          onUndo: () => void this.run({ action: "undo" }),
          onOpenFile: (entryCommit, module) => void this.diffView.openFile(entryCommit, module),
        }),
      );
    }
    if (this.commits.length >= LOG_LIMIT) {
      const more = document.createElement("div");
      more.className = "scm-empty";
      more.textContent = uiT("ui.vbide.scm.showingNewestCommits", { limit: LOG_LIMIT });
      fragment.appendChild(more);
    }

    this.list.replaceChildren(fragment);
    if (scrollTop !== 0) {
      this.list.scrollTop = scrollTop;
    }

    this.diffView.draw();
  }

  private allChangesSelected(): boolean {
    return (
      this.state !== null &&
      this.state.rows.length > 0 &&
      this.state.rows.every((row) => !this.unticked.has(row.module.toLowerCase()))
    );
  }

  private syncChangesToggleButton(): void {
    const toggle = this.list.querySelector<HTMLButtonElement>(".scm-section-act");
    if (!toggle) {
      return;
    }
    const allSelected = this.allChangesSelected();
    toggle.textContent = allSelected
      ? uiT("ui.vbide.scm.selectNone")
      : uiT("ui.vbide.scm.selectAll");
    toggle.title = allSelected
      ? uiT("ui.vbide.scm.uncheckAllTitle")
      : uiT("ui.vbide.scm.checkAllTitle");
  }

  /** The pane as the dev surface reads and drives it. */
  probe(): ScmPaneProbe {
    return createScmPaneProbe({
      list: this.list,
      diff: this.diff,
      notice: this.notice,
      message: this.message,
      refresh: this.refresh,
      commit: this.commit,
      exportButton: this.exportButton,
      importButton: this.importButton,
      fetch: this.fetch,
      pull: this.pull,
      push: this.push,
      blameButton: this.blameButton,
      branch: this.branch,
      file: this.file,
      body: this.body,
      getState: () => this.state,
      getCommits: () => this.commits,
      getShowing: () => this.diffView.getShowing(),
      getOpened: () => this.opened,
      tickedModules: () => this.tickedModules(),
      isBusy: () => this.busy,
      isBehind: () => this.hostStamp > this.drawnStamp,
      isBlameOn: () => this.blame.on(),
      enableRemoteEditing: () => {
        this.remoteEditing = true;
        this.draw();
      },
      resizeList: (width) => {
        this.splitter.resize(width);
      },
    });
  }
}
