/*
 * The Changes pane: what happened to this project's module code, by whom, in rounds - and, since
 * 2026-08-30, the way back.
 *
 * IT SHOWED ONLY, AND THE OWNER REVERSED THAT ("full ability to restore from any arbitrary
 * snapshot, and revert to last accepted"). The principle the show-only rule protected - a pane
 * that writes is a pane that can lose work - survives in the shape of the restore: every restore
 * lands as a ROUND, recorded like any other write, so the pane can always take back its own
 * restores. Restore to any round, restore one module to a round, or Reject everything since the
 * accept mark; each asks first, each reports what it did module by module, and the host refuses
 * the ones it must (a stopped debugger, unwritten edits, a form whose design was never recorded).
 *
 * IT PULLS RATHER THAN BEING PUSHED. Every count in here is a comparison of two whole texts, and
 * this product has learned twice what that costs when it happens per keystroke. So the host is
 * asked when the pane is opened and when the developer asks again - never on the write path.
 */

import { showContextMenu } from "./contextmenu.js";
import { drawDiffRows, formatUnifiedDiff, type SyncDiffLine } from "./diffview.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import {
  formatLocaleDateTime,
  formatLocaleTime,
  onDidChangeUiLanguage,
  uiT,
  uiTPlural,
} from "./i18n.js";
import { installSplitterDrag } from "./livedrag.js";
import { createModalCloseButton, openModal } from "./modal.js";
import { sf } from "./sf.js";

/** One module's before and after within a round, as the host reports it. */
export interface ChangeEntry {
  module: string;
  kind: string;
  added: number;
  removed: number;
  /** What it was called when the round began, when a rename moved it. */
  from: string | null;
  held: boolean;
}

/** One round, as the host reports it. */
export interface ChangeRound {
  round: number;
  started: string;
  ended: string;
  by: string;
  label: string | null;
  open: boolean;
  accepted: boolean;
  entries: ChangeEntry[];
}

/** One module's share of the changes since the accept mark. */
export interface ChangeSinceEntry {
  module: string;
  added: number;
  removed: number;
}

/** Everything since the accept mark, summed - what Reject would take back, as a number. */
export interface ChangeSince {
  files: number;
  added: number;
  removed: number;
  entries: ChangeSinceEntry[];
}

/** The change log's whole answer. */
export interface ChangeLogState {
  detail: string;
  project: string;
  acceptedAt: number;
  covers: string;
  rounds: ChangeRound[];
  /** How many rounds the log holds, which is not always how many are in `rounds`. */
  total: number;
  /** The changes since the accept mark, or null when nothing has changed. */
  sinceAccept?: ChangeSince | null;
}

/** How the pane reaches the host. One function, because there is only one kind of request. */
export type ChangesRequest = (args: Record<string, string>) => Promise<Record<string, unknown>>;

/** The files this session has open, and the one the developer is looking at. */
export type OpenFiles = () => { names: string[]; current: string | null };

/**
 * Opens a module in the EDITOR and paints its since-accept changes as line highlights - green
 * where lines arrived or changed, red edges where lines left. Lives with the workspace, which
 * owns monaco; the pane only asks. Answers the counts painted, or null when nothing could be.
 */
export type HighlightChanges = (
  module: string,
  project: string | null,
  reveal: boolean,
) => Promise<{ added: number; removed: number } | null>;

/** What the pane can be driven and read through, for the dev surface. */
export interface ChangesPaneProbe {
  state(): {
    project: string;
    files: string[];
    acceptedAt: number;
    busy: boolean;
    rounds: {
      round: number;
      by: string;
      label: string | null;
      open: boolean;
      accepted: boolean;
      modules: { module: string; added: number; removed: number; held: boolean }[];
    }[];
    showing: string | null;
    /** Whether the comparison is up full size. */
    full: boolean;
    /** Snapshots the full-size card's own rail offers. Zero only when the card is down. */
    fullChoices: number;
    /** Whether the rail is up, and how wide it was left. */
    railUp: boolean;
    railWidth: number;
    /** Whether the host has recorded changes since these counts were read. */
    behind: boolean;
    /** Rounds in the log, against the rounds on screen. */
    total: number;
    /** The summary button's numbers, or null while it has nothing to say. */
    sinceAccept: { files: number; added: number; removed: number } | null;
    /** Whether the diff strip is showing the summary's module list. */
    summaryShowing: boolean;
    /** What the last editor highlight painted, or null before any did. */
    highlighted: { module: string; added: number; removed: number } | null;
  };
  /** Presses a named control: refresh, snapshot, accept, reject. False when unknown. */
  press(control: string): boolean;
  /**
   * Presses a row's own Restore control - the round's, or one module's in the full-size card -
   * and then the confirm the modal raises, which is the whole gesture a hand makes. False when
   * no such control is on screen.
   */
  restore(round: number, module?: string): boolean;
  /** Clicks a module row in the summary list, as a hand does. False when no such row shows. */
  summaryRow(module: string): boolean;
  /**
   * Opens one round's module diff, as clicking its row does. `where` says WHICH row: the pane's
   * list, or the full-size card's rail - two controls onto the same comparison, and a harness
   * proving one has not proved the other.
   */
  show(
    round: number,
    module: string,
    where?: "pane" | "full",
    gesture?: "click" | "double",
  ): boolean;
  /** Points the pane at another open file, through the select's own change event. */
  chooseFile(name: string): boolean;
  /** Opens the comparison on screen full size, or closes it. */
  expand(open: boolean): boolean;
}

const KIND_KEY: Readonly<Record<string, string>> = {
  written: "ui.vbide.changes.kindChanged",
  added: "ui.vbide.changes.kindAdded",
  removed: "ui.vbide.changes.kindRemoved",
  renamed: "ui.vbide.changes.kindRenamed",
};

function kindWord(kind: string): string {
  const key = Object.prototype.hasOwnProperty.call(KIND_KEY, kind) ? KIND_KEY[kind] : undefined;
  return key ? uiT(key) : kind;
}

function actorLabel(by: string): string {
  const lower = by.toLowerCase();
  if (lower === "developer") {
    return uiT("ui.vbide.changes.actorDeveloper");
  }
  if (lower === "agent") {
    return uiT("ui.vbide.changes.actorAgent");
  }
  if (lower === "unattributed") {
    return uiT("ui.vbide.changes.actorUnattributed");
  }
  return by;
}

const RESTORE_OUTCOME_KEY: Readonly<Record<string, string>> = {
  restored: "ui.vbide.changes.outcomeRestored",
  deleted: "ui.vbide.changes.outcomeDeleted",
  skipped: "ui.vbide.changes.outcomeSkipped",
  failed: "ui.vbide.changes.outcomeFailed",
  added: "ui.vbide.changes.outcomeAdded",
  unchanged: "ui.vbide.changes.outcomeUnchanged",
};

function restoreOutcomeLabel(did: string): string {
  const lower = did.toLowerCase();
  const key = Object.prototype.hasOwnProperty.call(RESTORE_OUTCOME_KEY, lower)
    ? RESTORE_OUTCOME_KEY[lower]
    : undefined;
  return key ? uiT(key) : did;
}

function moduleCountLabel(count: number): string {
  return count === 1
    ? uiT("ui.vbide.changes.moduleCountOne")
    : uiT("ui.vbide.changes.moduleCountMany", { count });
}

/** "2:04 PM", or the date as well once it is not today. */
function when(iso: string): string {
  const at = new Date(iso);
  if (Number.isNaN(at.getTime())) {
    return "";
  }

  const today = new Date();
  const sameDay = at.toDateString() === today.toDateString();
  return sameDay
    ? formatLocaleTime(at, { hour: "numeric", minute: "2-digit" })
    : formatLocaleDateTime(at, {
        month: "short",
        day: "numeric",
        hour: "numeric",
        minute: "2-digit",
      });
}

let livePane: ChangesPaneProbe | null = null;

/** The Changes pane's probe, or null before one has been built. */
export const changesPaneProbe = (): ChangesPaneProbe | null => livePane;

export class ChangesPane {
  private readonly list: HTMLElement;
  private readonly diff: HTMLElement;
  private readonly title: HTMLElement;
  private readonly snapshot: HTMLButtonElement;
  private readonly accept: HTMLButtonElement;
  private readonly reject: HTMLButtonElement;
  private readonly summary: HTMLButtonElement;

  private readonly file: HTMLSelectElement;

  /*
   * WHAT THE COUNTS ARE, AND WHAT THEY ARE NOT.
   *
   * Every number in this pane is a comparison of two whole module texts, so it is worked out when
   * the pane is opened and when the developer asks again - never on the write path. That rule is
   * not negotiable; it is why this pane exists in the shape it does.
   *
   * The cost of it is that the numbers age, and they aged silently: a reading of +54 sat beside a
   * module the editor had already grown to 61 lines, with nothing on screen saying which of the
   * two was current (the owner, 2026-08-22: "shouldn't + number align with number of lines?").
   * They did align - with the module as it was when the pane last looked.
   *
   * So the host taps the pane on the shoulder with a bare integer whenever it records a change,
   * and the pane says "newer changes" if that integer has moved past the one it drew. No counting,
   * no re-read, no text: the pull-only rule holds, and the pane stops implying it is live.
   */
  private drawnStamp = 0;
  private hostStamp = 0;

  private state: ChangeLogState | null = null;
  private showing: { round: number; module: string } | null = null;
  private busy = false;

  /** The diff strip is showing the summary's module list rather than one round's comparison. */
  private summaryShowing = false;

  /** What the last editor highlight painted, kept for the probe and for repainting the right project. */
  private highlighted: {
    module: string;
    project: string | null;
    added: number;
    removed: number;
  } | null = null;

  /** What the select was last built from, so an unchanged session leaves an open popup alone. */
  private fileSignature = "";

  /** The comparison on screen, kept so it can be shown full size without asking again. */
  private showingRows: SyncDiffLine[] = [];
  private showingTitle = "";

  /** Which row those rows answered, so a redraw of the list can put them back. */
  private drawn: { round: number; module: string; detail: string } | null = null;

  /** A re-read asked for while one was in flight, preserving any queued action args. */
  private reloadWanted = false;
  private pendingReloadArgs: Record<string, string> | null = null;
  private full: {
    card: HTMLElement;
    dismiss: () => void;
    title: HTMLElement;
    split: HTMLElement;
    rail: HTMLElement;
    splitter: HTMLElement;
    toggle: HTMLButtonElement;
    restoreOne: HTMLButtonElement;
    copyFull: HTMLButtonElement;
    body: HTMLElement;
    diffDivider: HTMLElement;
    syncDiffDivider: () => void;
  } | null = null;

  /** How wide the rail was left, and whether it was left up. Kept across opens in this session. */
  private railWidth = 200;
  private railHidden = false;
  /** Left/right split ratios for the docked and expanded side-by-side diff columns. */
  private dockedDiffRatio = 0.5;
  private fullDiffRatio = 0.5;
  private cancelDockedDiffDrag: (() => void) | null = null;
  private renderedDockedDiff: { rows: SyncDiffLine[]; title: string; detail: string } | null = null;
  private renderedFullDiff: { rows: SyncDiffLine[]; title: string; detail: string } | null = null;

  constructor(
    private readonly root: HTMLElement,
    private readonly ask: ChangesRequest,
    private readonly files: OpenFiles,
    private readonly highlight: HighlightChanges,
    private readonly focusEditor?: () => void,
  ) {
    this.list = root.querySelector("#changes-list") as HTMLElement;
    this.diff = root.querySelector("#changes-diff") as HTMLElement;
    this.title = root.querySelector("#changes-project") as HTMLElement;
    this.snapshot = root.querySelector("#changes-snapshot") as HTMLButtonElement;
    this.accept = root.querySelector("#changes-accept") as HTMLButtonElement;
    this.reject = root.querySelector("#changes-reject") as HTMLButtonElement;
    this.summary = root.querySelector("#changes-summary") as HTMLButtonElement;

    this.file = root.querySelector("#changes-file") as HTMLSelectElement;

    livePane = this.probe();

    // A FILE CHOICE IS A DIFFERENT LOG, not a filter over one: every project keeps its own. So
    // what is on screen is dropped first - a comparison from the old file's round would be read
    // as belonging to the new one.
    this.file.addEventListener("change", () => {
      this.resetProjectView();
      void this.reload();
    });

    this.updateFiles(false);

    this.snapshot.addEventListener("click", () => void this.reload({ action: "snapshot" }));
    this.accept.addEventListener("click", () => void this.reload({ action: "accept" }));
    // ALWAYS INTO THE PREVIEW, never a toggle (the owner, 2026-08-30: "click always shows
    // preview, even if it's already showing") - and through a reload, so the click that means
    // "show me" also means "as it stands now" rather than as it stood at the last read.
    this.summary.addEventListener("click", () => {
      this.summaryShowing = true;
      this.showing = null;
      void this.reload();
    });

    this.reject.addEventListener("click", () =>
      this.confirmRestore(
        { action: "reject" },
        uiT("ui.vbide.changes.rejectQuestion"),
        uiT("ui.vbide.changes.rejectConsequence"),
      ),
    );

    this.list.addEventListener("keydown", (event) => {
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
      const entries = [...this.list.querySelectorAll<HTMLElement>(".changes-entry")];
      const current = (event.target as HTMLElement).closest<HTMLElement>(".changes-entry");
      const idx = current ? entries.indexOf(current) : -1;
      if (entries.length === 0) {
        return;
      }
      event.preventDefault();
      const next =
        event.key === "Home"
          ? entries[0]
          : event.key === "End"
            ? entries[entries.length - 1]
            : idx < 0
              ? entries[0]
              : entries[
                  Math.max(
                    0,
                    Math.min(entries.length - 1, idx + (event.key === "ArrowDown" ? 1 : -1)),
                  )
                ];
      next?.focus();
    });

    this.draw();
    onDidChangeUiLanguage(() => {
      if (this.showing) {
        this.showingTitle = uiT("ui.vbide.changes.diffTitle", {
          module: this.showing.module,
          round: this.showing.round,
        });
      }
      if (this.full) {
        const restoreLabel = this.full.restoreOne.querySelector(".changes-label-text");
        if (restoreLabel) {
          restoreLabel.textContent = uiT("ui.vbide.changes.restoreThisModule");
        }
        const copyLabel = this.full.copyFull.querySelector(".changes-label-text");
        if (copyLabel) {
          copyLabel.textContent = uiT("ui.vbide.changes.copyDiff");
        }
        this.full.copyFull.title = uiT("ui.vbide.changes.copyUnifiedDiff");
        this.full.rail.setAttribute("aria-label", uiT("ui.vbide.changes.snapshotsAria"));
        this.full.splitter.setAttribute("aria-label", uiT("ui.vbide.changes.resizeSnapshotsAria"));
        this.full.splitter.title = uiT("ui.vbide.changes.resizeSnapshotsTitle");
        this.full.diffDivider.setAttribute(
          "aria-label",
          uiT("ui.vbide.changes.resizeDiffColumnsAria"),
        );
        this.full.diffDivider.title = uiT("ui.vbide.changes.resizeDiffColumnsTitle");
        this.showRail(!this.railHidden);
      }
      this.renderedDockedDiff = null;
      this.renderedFullDiff = null;
      this.draw();
    });
  }

  /**
   * The host recorded a change. Nothing is re-read - see the note by `drawnStamp`.
   *
   * The DOM is touched only on the edge, when the pane goes from current to behind, because this
   * arrives on every write and a class set on every one of them is work for no change on screen.
   */
  stamped(stamp: number): void {
    if (stamp <= this.hostStamp) {
      return;
    }

    this.hostStamp = stamp;

    // THE PANE FOLLOWS, a quiet moment later (the owner, 2026-08-30: "possible for this to
    // auto update with changes?"). The pull-only rule was about COST - never a whole-text
    // comparison per keystroke - and it holds: stamps arrive when writes flush, on pauses in
    // typing, and this waits a further beat after the last of them, so a burst of writes is one
    // re-read. Nothing is re-read before the first look; a pane nobody has opened stays free.
    // The refresh button and its "newer changes" chip left when this arrived - a pane that
    // follows the log needs neither the reminder nor the hand-crank (the owner: "duplicative").
    if (this.state && (!this.root.hidden || this.full !== null)) {
      clearTimeout(this.followTimer);
      this.followTimer = setTimeout(() => {
        this.followTimer = undefined;
        if ((!this.root.hidden || this.full !== null) && this.hostStamp > this.drawnStamp) {
          void this.reload();
        }
      }, 1500);
    }
  }

  /** The debounced follow-up to a host stamp, so a burst of writes is one re-read. */
  private followTimer: ReturnType<typeof setTimeout> | undefined;

  /** Error message when the most recent change-log load failed, cleared on success. */
  private loadError: string | null = null;

  /** Asked for when the pane is opened, which is the only time any of this costs anything. */
  shown(): void {
    this.updateFiles(false);
    void this.reload();
  }

  /**
   * Rebuilds the file list from the session as it stands.
   *
   * A CLOSED FILE DROPS OUT. A project nobody has open is not something this pane offers, and if
   * it was the one being shown the pane falls back to the file the developer is actually in rather
   * than going on answering about a file that is not there. The session lets go of its log at the
   * same moment, so opening the project again starts fresh.
   */
  filesChanged(): void {
    this.updateFiles(true);
  }

  /** Migrates the selected workbook option and standing log view when an unsaved workbook is saved under a new name. */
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
    if (this.state && this.state.project.toLowerCase() === oldLow) {
      this.state = { ...this.state, project: nextTrimmed };
      if (!this.title.hidden) {
        this.title.textContent = nextTrimmed;
      }
    }
    if (this.highlighted?.project && this.highlighted.project.toLowerCase() === oldLow) {
      this.highlighted = { ...this.highlighted, project: nextTrimmed };
    }
    this.fileSignature = "";
  }

  private updateFiles(allowReload: boolean): void {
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

    // One file is not a choice, the same rule the list panes' file select follows - and the
    // name beside it goes the other way, so the project is said exactly once either way.
    this.file.hidden = names.length < 2;
    this.title.hidden = !this.file.hidden;
    const validCurrent = current
      ? names.find((name) => name.toLowerCase() === current.toLowerCase())
      : undefined;
    this.file.value = kept ?? validCurrent ?? names[0] ?? "";

    // Read back, so what is drawn and what is sent cannot disagree: assigning a value the list
    // does not hold leaves a select showing its first option and reports nothing about it.
    if (this.file.value !== chosen) {
      this.resetProjectView();
      if (allowReload && (!this.root.hidden || this.full !== null)) {
        void this.reload();
      }
    }
  }

  private resetProjectView(): void {
    clearTimeout(this.followTimer);
    this.followTimer = undefined;
    this.diffSeq++;
    this.showing = null;
    this.state = null;
    this.loadError = null;
    this.drawn = null;
    this.showingRows = [];
    this.showingTitle = "";
    this.growWhenDrawn = null;
    if (this.full) {
      this.drawFullDiff();
    }
  }

  private reload(args: Record<string, string> = {}): Promise<void> {
    if (this.busy) {
      // Remembered, not dropped: the one in flight may be for the file just left, and its
      // answer would be listed under the new file's name with Restore aimed at the new file.
      this.reloadWanted = true;
      if (Object.keys(args).length > 0) {
        this.pendingReloadArgs = { ...(this.pendingReloadArgs ?? {}), ...args };
      }
      return Promise.resolve();
    }

    const task = this.reloadCore(args);
    this.inFlightReload = task;
    void task.finally(() => {
      if (this.inFlightReload === task) {
        this.inFlightReload = null;
      }
    });
    return task;
  }

  private inFlightReload: Promise<void> | null = null;

  private async reloadCore(args: Record<string, string> = {}): Promise<void> {
    clearTimeout(this.followTimer);
    this.followTimer = undefined;
    this.busy = true;
    this.setBusy(true);
    this.reloadWanted = false;
    this.pendingReloadArgs = null;

    // Stamped BEFORE the ask, not after: a change recorded while the request is in flight is one
    // this answer may or may not carry, and claiming it was included would be the pane going
    // quiet about something it might have missed. Erring towards "there is newer" is the safe
    // direction - the cost of a needless refresh is one read, and the cost of a missed one is a
    // number the developer trusts.
    const asOf = this.hostStamp;
    const asked = this.file.value;
    try {
      const answer = await this.ask(asked ? { project: asked, ...args } : args);
      if (this.file.value === asked) {
        if (typeof answer.error === "string") {
          this.loadError = localizeHostMessage(answer.error, uiT);
        } else if (Array.isArray(answer.rounds)) {
          this.state = answer as unknown as ChangeLogState;
          this.loadError = null;
          this.drawnStamp = asOf;
          // A round the developer just closed is gone from the list as a running one, so a diff
          // opened from it would be pointing at a row that has moved.
          if (args.action) {
            this.showing = null;
          }
        } else {
          this.loadError = uiT("ui.vbide.changes.loadError");
        }
      }
    } catch (failed) {
      if (this.file.value === asked) {
        this.loadError = failed instanceof Error ? failed.message : String(failed);
      }
    } finally {
      this.busy = false;
      this.setBusy(false);
      this.draw();
      void this.repaintHighlight();
      if (this.reloadWanted) {
        const queuedArgs = this.pendingReloadArgs ?? {};
        this.pendingReloadArgs = null;
        void this.reload(queuedArgs);
      }
    }
  }

  private setBusy(on: boolean): void {
    this.snapshot.disabled = on;
    this.accept.disabled = on;
    this.reject.disabled = on;
    this.summary.disabled = on;
  }

  private lastDrawnProject = "";

  private draw(): void {
    const state = this.state;
    const projectName = state?.project ?? "";
    const scrollTop =
      projectName !== "" && projectName === this.lastDrawnProject ? this.list.scrollTop : 0;
    this.lastDrawnProject = projectName;

    this.title.textContent = projectName;
    this.drawSummaryButton();

    const makeErrorBanner = (text: string): HTMLElement => {
      const box = document.createElement("div");
      box.className = "changes-empty";
      const message = document.createElement("div");
      message.textContent = text;
      const retry = document.createElement("button");
      retry.type = "button";
      retry.dataset.sf = sf("xl-btn");
      retry.textContent = uiT("ui.vbide.changes.retry");
      retry.addEventListener("click", () => void this.reload());
      box.append(message, retry);
      return box;
    };

    if (!state || state.rounds.length === 0) {
      if (this.loadError) {
        this.list.replaceChildren(makeErrorBanner(this.loadError));
      } else {
        const empty = document.createElement("div");
        empty.className = "changes-empty";
        empty.textContent = state
          ? uiT("ui.vbide.changes.emptyNothingWritten")
          : uiT("ui.vbide.changes.readingLog");
        this.list.replaceChildren(empty);
      }
      this.drawFullList();
      this.drawDiff();
      return;
    }

    const fragment = document.createDocumentFragment();
    if (this.loadError) {
      fragment.appendChild(makeErrorBanner(this.loadError));
    }

    // ABOVE THE NEWEST REVIEWED ROUND, not under it. The list runs newest first and `acceptedAt`
    // names the newest round that WAS reviewed, so the mark belongs in front of it: everything
    // below the line has been seen, everything above it has not. Drawn after that round instead,
    // the round itself sat on the unreviewed side - so pressing Accept, which reviews everything,
    // left the mark one row down from the top rather than at it (the owner spotted it, 2026-08-22).
    let marked = state.acceptedAt <= 0;
    for (const round of state.rounds) {
      if (!marked && round.round <= state.acceptedAt) {
        marked = true;
        const line = document.createElement("div");
        line.className = "changes-accepted";
        line.textContent = uiT("ui.vbide.changes.accepted");
        fragment.appendChild(line);
      }

      fragment.appendChild(this.drawRound(round));
    }

    // AND IT SAYS WHEN THERE ARE MORE. The answer stops at a limit, so a list of two hundred and a
    // complete history look identical - which matters to a developer hunting an edit they remember
    // making, and to an agent told to review what it changed. This pane's stance everywhere else
    // is to say what it cannot show (a round whose text has gone reports it rather than drawing an
    // empty comparison); the list quietly stopping was the one place it did not.
    const held = state.total ?? state.rounds.length;
    if (held > state.rounds.length) {
      const more = document.createElement("div");
      more.className = "changes-empty changes-more";
      more.textContent = uiT("ui.vbide.changes.showingNewestRounds", {
        shown: state.rounds.length,
        total: held,
      });
      fragment.appendChild(more);
    }

    const active =
      document.activeElement instanceof HTMLElement && this.list.contains(document.activeElement)
        ? document.activeElement
        : null;
    const focusedEntry = active?.closest<HTMLElement>(".changes-entry");
    const focusedRestore = active?.closest<HTMLElement>(".changes-restore");
    const focusKey = focusedEntry
      ? {
          kind: "entry" as const,
          round: focusedEntry.closest<HTMLElement>(".changes-round")?.dataset.round ?? "",
          module: focusedEntry.dataset.module ?? "",
        }
      : focusedRestore
        ? { kind: "restore" as const, round: focusedRestore.dataset.round ?? "" }
        : null;

    this.list.replaceChildren(fragment);
    if (scrollTop !== 0) {
      this.list.scrollTop = scrollTop;
    }
    if (focusKey) {
      const target =
        focusKey.kind === "entry"
          ? [...this.list.querySelectorAll<HTMLElement>(".changes-entry")].find(
              (el) =>
                (el.closest<HTMLElement>(".changes-round")?.dataset.round ?? "") ===
                  focusKey.round && (el.dataset.module ?? "") === focusKey.module,
            )
          : [...this.list.querySelectorAll<HTMLElement>(".changes-restore")].find(
              (el) => (el.dataset.round ?? "") === focusKey.round,
            );
      target?.focus({ preventScroll: true });
    }

    // The rail is the same list said shorter, so it is rebuilt from the same pass. One list drawn
    // twice by one rule cannot drift; two lists maintained separately always do.
    this.drawFullList();

    // THE COMPARISON BEING READ STAYS. The list is redrawn after every re-read, and a re-read
    // follows every recorded write, so drawing the idle strip here took the comparison away
    // from under the developer while its row was still marked as the one showing.
    const drawn = this.drawn;
    if (drawn && this.showing?.round === drawn.round && this.showing.module === drawn.module) {
      this.drawDiff(this.showingRows, this.showingTitle, drawn.detail);
    } else {
      this.drawDiff();
    }
  }

  private drawRound(round: ChangeRound): HTMLElement {
    const box = document.createElement("div");
    box.className = "changes-round";
    box.dataset.round = String(round.round);

    const head = document.createElement("div");
    head.className = "changes-round-head";

    // The round's own number, because everything else names it by that: the api's `round=`, the
    // label a driver reads back, and a developer asking an agent to look at "round 4".
    const number = document.createElement("span");
    number.className = "changes-number";
    number.textContent = String(round.round);

    const who = document.createElement("span");
    who.className = `changes-by changes-by-${round.by.toLowerCase() === "developer" ? "developer" : "agent"}`;
    who.textContent = actorLabel(round.by);

    const said = document.createElement("span");
    said.className = "changes-label";
    said.textContent =
      round.label ??
      (round.open
        ? uiT("ui.vbide.changes.inProgress")
        : uiTPlural(
            "ui.vbide.changes.moduleCountOne",
            "ui.vbide.changes.moduleCountMany",
            round.entries.length,
          ));

    const clock = document.createElement("span");
    clock.className = "changes-when";
    clock.textContent = when(round.ended || round.started);
    clock.title = uiT("ui.vbide.changes.roundTimeTitle", {
      round: round.round,
      started: formatLocaleDateTime(new Date(round.started)),
    });

    head.append(number, who, said, clock);

    // The way back, on every CLOSED round: put the whole project where it stood when this round
    // ended. The running round has no end to stand at yet.
    if (!round.open) {
      const back = document.createElement("button");
      back.type = "button";
      back.className = "changes-restore";
      back.dataset.round = String(round.round);
      back.title = uiT("ui.vbide.changes.restoreRoundTitle", { round: round.round });
      back.setAttribute(
        "aria-label",
        uiT("ui.vbide.changes.restoreRoundAria", { round: round.round }),
      );
      back.innerHTML = '<span class="codicon codicon-history" aria-hidden="true"></span>';
      back.addEventListener("click", (event) => {
        // The row behind this opens a comparison on click; this press is not that.
        event.stopPropagation();
        this.confirmRestore(
          { action: "restore", round: String(round.round) },
          uiT("ui.vbide.changes.restoreRoundQuestion", { round: round.round }),
          uiT("ui.vbide.changes.restoreRoundConsequence"),
        );
      });
      head.appendChild(back);
    }

    box.appendChild(head);

    for (const entry of round.entries) {
      box.appendChild(this.drawEntry(round, entry));
    }

    return box;
  }

  private drawEntry(round: ChangeRound, entry: ChangeEntry): HTMLElement {
    const row = document.createElement("button");
    row.type = "button";
    row.className = "changes-entry";
    row.dataset.module = entry.module;
    if (this.showing?.round === round.round && this.showing.module === entry.module) {
      row.classList.add("changes-entry-showing");
    }

    const name = document.createElement("span");
    name.className = "changes-module";
    name.textContent = entry.module;

    const what = document.createElement("span");
    what.className = "changes-kind";
    // A rename says what it was, because "renamed" on its own leaves the reader looking for a
    // module under a name that is no longer in the tree.
    what.textContent = entry.from
      ? uiT("ui.vbide.changes.renamedFrom", { from: entry.from })
      : kindWord(entry.kind);

    const counts = document.createElement("span");
    counts.className = "changes-counts";
    if (entry.held) {
      const added = document.createElement("span");
      added.className = "changes-added";
      added.textContent = `+${entry.added}`;
      const removed = document.createElement("span");
      removed.className = "changes-removed";
      removed.textContent = `-${entry.removed}`;
      counts.append(added, removed);
    } else {
      // A text the log has let go. Saying so is the difference between a log that ages and one
      // that quietly lies about what it can still show.
      counts.textContent = uiT("ui.vbide.changes.textNoLongerKept");
      counts.classList.add("changes-gone");
    }

    row.append(name, what, counts);
    // A row is a thing you open, and opening a thing properly is a double-click - the same
    // gesture the tree uses to open a module (the owner, 2026-08-22: "double click on row should
    // open popout"). Single click still puts it in the strip, which is the cheap look.
    row.title = uiT("ui.vbide.changes.entryRowTitle", { module: entry.module, round: round.round });
    row.addEventListener("click", () => void this.open(round.round, entry.module));
    row.addEventListener("dblclick", () => this.openFull(round.round, entry.module));
    row.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      showContextMenu(event.clientX, event.clientY, [
        {
          label: uiT("ui.vbide.changes.menuOpenFullSize"),
          run: () => this.openFull(round.round, entry.module),
        },
        {
          label: uiT("ui.vbide.explorer.copyModuleName"),
          run: () => {
            void navigator.clipboard?.writeText(entry.module).catch(() => {});
          },
        },
        {},
        {
          label: uiT("ui.vbide.changes.menuRestoreModule", {
            module: entry.module,
            round: round.round,
          }),
          enabled: entry.held && !round.open,
          run: () =>
            this.confirmRestore(
              { action: "restore", round: String(round.round), module: entry.module },
              uiT("ui.vbide.changes.restoreModuleQuestion", {
                module: entry.module,
                round: round.round,
              }),
              uiT("ui.vbide.changes.restoreModuleConsequence"),
            ),
        },
      ]);
    });
    return row;
  }

  /**
   * Asks the host to line one module's change up, and draws it.
   *
   * The comparison is the HOST's, which is the same one the import dialog uses and the same one
   * that knows to answer a hopelessly different middle as a block instead of building a table
   * nothing can afford. A second implementation in the page would not know that.
   */
  /**
   * The double-click: this row, full size.
   *
   * The first click of the double has already asked for the row, so when its rows are here this
   * is just the expand. When they are not - a double-click on a row nobody had opened yet - the
   * request is in flight, and asking again would be a second round trip over a whole-module
   * comparison to get an answer already on its way. So the intent is REMEMBERED instead, and the
   * draw that lands the rows honours it.
   */
  private openFull(round: number, module: string): void {
    if (
      this.showing?.round === round &&
      this.showing.module === module &&
      this.showingRows.length > 0
    ) {
      this.expand();
      return;
    }

    this.growWhenDrawn = { round, module };
    if (this.showing?.round !== round || this.showing.module !== module) {
      void this.open(round, module);
    }
  }

  /** A row asked for full size before its comparison had arrived. */
  private growWhenDrawn: { round: number; module: string } | null = null;
  private diffSeq = 0;

  private async open(round: number, module: string): Promise<void> {
    this.summaryShowing = false;
    // A pending full-size intent belongs to ONE row. Opening a different one is the developer
    // having moved on, and a flag left standing would pop that later row open by itself.
    if (
      this.growWhenDrawn &&
      (this.growWhenDrawn.round !== round || this.growWhenDrawn.module !== module)
    ) {
      this.growWhenDrawn = null;
    }

    const seq = ++this.diffSeq;
    this.showing = { round, module };
    this.draw();

    const askedProject = this.file.value;
    const asking = { action: "diff", round: String(round), module };
    let answer: Record<string, unknown>;
    try {
      answer = await this.ask(askedProject ? { project: askedProject, ...asking } : asking);
    } catch (failed) {
      if (
        seq !== this.diffSeq ||
        this.file.value !== askedProject ||
        this.showing?.round !== round ||
        this.showing.module !== module
      ) {
        return;
      }
      const message = failed instanceof Error ? failed.message : String(failed);
      this.drawn = { round, module, detail: message };
      this.drawDiff([], uiT("ui.vbide.changes.diffTitle", { module, round }), message);
      return;
    }

    if (
      seq !== this.diffSeq ||
      this.file.value !== askedProject ||
      this.showing?.round !== round ||
      this.showing.module !== module
    ) {
      return;
    }

    const rawDetail =
      typeof answer.error === "string"
        ? answer.error
        : ((answer.detail as string | undefined) ?? "");
    const detail = rawDetail ? localizeHostMessage(rawDetail, uiT) : "";
    const rows = Array.isArray(answer.rows) ? (answer.rows as SyncDiffLine[]) : [];
    this.drawn = { round, module, detail };
    this.drawDiff(rows, uiT("ui.vbide.changes.diffTitle", { module, round }), detail);
  }

  private drawDiff(rows?: SyncDiffLine[], title?: string, detail?: string): void {
    if (this.summaryShowing) {
      this.cancelDockedDiffDrag?.();
      this.cancelDockedDiffDrag = null;
      this.renderedDockedDiff = null;
      this.drawSummaryList();
      return;
    }

    if (
      rows !== undefined &&
      this.renderedDockedDiff &&
      this.renderedDockedDiff.rows === rows &&
      this.renderedDockedDiff.title === (title ?? "") &&
      this.renderedDockedDiff.detail === (detail ?? "")
    ) {
      this.drawFullDiff();
      return;
    }

    this.cancelDockedDiffDrag?.();
    this.cancelDockedDiffDrag = null;
    this.renderedDockedDiff = null;

    this.diff.replaceChildren();

    if (rows === undefined) {
      if (this.showing !== null) {
        const loading = document.createElement("div");
        loading.className = "changes-empty";
        loading.textContent = uiT("ui.vbide.changes.comparing");
        this.diff.appendChild(loading);
        return;
      }
      // The idle strip says what is actually on offer, and nothing when nothing is (the owner,
      // 2026-08-30: "this is misleading, if there's nothing to show"). A log whose rounds hold
      // no clickable change gets silence, not an instruction pointing at rows that cannot answer.
      const clickable = (this.state?.rounds ?? []).some((round) => round.entries.length > 0);
      const since = this.state?.sinceAccept;
      const hint = document.createElement("div");
      hint.className = "changes-empty";
      hint.textContent = !clickable
        ? ""
        : since && since.files > 0
          ? uiT("ui.vbide.changes.pickChangeWithSummary")
          : uiT("ui.vbide.changes.pickChange");
      this.diff.appendChild(hint);
      return;
    }

    const head = document.createElement("div");
    head.className = "changes-diff-head";

    const named = document.createElement("span");
    named.textContent = title ?? "";
    head.appendChild(named);

    // FULL SIZE, because the pane is a strip along the bottom and a comparison is two columns of
    // code. Anything past a few lines is read three words at a time down there.
    if (rows.length > 0) {
      const copyBtn = document.createElement("button");
      copyBtn.type = "button";
      copyBtn.dataset.sf = sf("xl-icon-btn");
      copyBtn.className = "changes-grow";
      const copyDiffLabel = uiT("ui.vbide.changes.copyUnifiedDiff");
      copyBtn.title = copyDiffLabel;
      copyBtn.setAttribute("aria-label", copyDiffLabel);
      copyBtn.innerHTML = '<span class="codicon codicon-copy" aria-hidden="true"></span>';
      copyBtn.addEventListener("click", () => {
        void navigator.clipboard
          ?.writeText(formatUnifiedDiff(title ?? "diff", rows))
          .catch(() => {});
      });
      head.appendChild(copyBtn);

      const grow = document.createElement("button");
      grow.type = "button";
      grow.id = "changes-expand";
      grow.dataset.sf = sf("xl-icon-btn");
      grow.className = "changes-grow";
      const fullSizeLabel = uiT("ui.vbide.changes.showFullSize");
      grow.title = fullSizeLabel;
      grow.setAttribute("aria-label", fullSizeLabel);
      grow.innerHTML = '<span class="codicon codicon-screen-full" aria-hidden="true"></span>';
      grow.addEventListener("click", () => this.expand());
      head.appendChild(grow);
    }

    this.diff.appendChild(head);

    this.showingRows = rows;
    this.showingTitle = title ?? "";

    const wrap = document.createElement("div");
    wrap.className = "changes-diff-wrap";

    const body = document.createElement("div");
    body.className = "changes-diff-body";
    if (rows.length === 0) {
      const hint = document.createElement("div");
      hint.className = "changes-empty";
      hint.textContent =
        detail && detail !== "held"
          ? localizeHostMessage(detail, uiT)
          : uiT("ui.vbide.changes.nothingOnEitherSide");
      body.appendChild(hint);
      wrap.appendChild(body);
    } else {
      drawDiffRows(body, rows, "sync", (raw) => localizeHostMessage(raw, uiT));
      const divider = this.createDiffDivider("changes-diff-divider");
      wrap.append(body, divider);
      const handle = this.attachDiffSplitter(
        body,
        divider,
        () => this.dockedDiffRatio,
        (ratio) => {
          this.dockedDiffRatio = ratio;
        },
      );
      this.cancelDockedDiffDrag = handle.dispose;
    }

    this.diff.appendChild(wrap);
    this.renderedDockedDiff = { rows, title: title ?? "", detail: detail ?? "" };

    // And the card, when one is up, from the rows the strip was just given.
    this.drawFullDiff();

    // A double-click that landed before its comparison did. Honoured only for the row that was
    // actually asked for: a second click elsewhere while the first was in flight has moved on,
    // and popping open whatever arrived next would be the pane answering a question nobody asked.
    const waiting = this.growWhenDrawn;
    if (
      waiting &&
      this.showing?.round === waiting.round &&
      this.showing.module === waiting.module
    ) {
      this.growWhenDrawn = null;
      if (rows.length > 0) {
        this.expand();
      }
    }
  }

  /**
   * Shows the comparison on screen full size, over everything.
   *
   * The pane is a strip along the bottom and a comparison is two columns of code, so anything
   * past a few lines is read three words at a time down there. This is the same rows, drawn by
   * the same renderer, in a card that fills the window.
   *
   * IT CARRIES THE SNAPSHOTS WITH IT. Opening one comparison full size and having to close it to
   * reach the next one is the dialog asking the reader to hold the list in their head; the rail
   * down the left is that list, kept where it can be pointed at (the owner, 2026-08-22: "inside
   * the modal, I'd like a way to change the various snapshots too"). Compact, because the code is
   * what came here to be read.
   */
  expand(): void {
    if (this.full || this.showingRows.length === 0) {
      return;
    }

    let cancelDrag: (() => void) | null = null;
    let cancelDiffDrag: (() => void) | null = null;
    const { card, dismiss } = openModal({
      backdropId: "changes-full-backdrop",
      cardId: "changes-full-card",
      label: uiT("ui.vbide.changes.whatChangedIn", { title: this.showingTitle }),
      closed: () => {
        cancelDrag?.();
        cancelDrag = null;
        cancelDiffDrag?.();
        cancelDiffDrag = null;
        this.renderedFullDiff = null;
        this.full = null;
      },
    });

    const head = document.createElement("div");
    head.id = "changes-full-head";
    head.className = "modal-head";

    // TOP LEFT, where a panel toggle lives - not out on the divider, where it was a 15px target
    // hunting for a chevron (the owner, 2026-08-22: "I'd prefer a button at the top left").
    const toggle = document.createElement("button");
    toggle.type = "button";
    toggle.id = "changes-full-toggle";
    toggle.className = "toolbar-button";
    toggle.dataset.sf = sf("xl-toolbar-btn");
    toggle.setAttribute("aria-controls", "changes-full-list");
    toggle.innerHTML = '<span class="codicon codicon-list-flat" aria-hidden="true"></span>';
    toggle.addEventListener("click", () => this.showRail(this.railHidden));

    const named = document.createElement("span");
    named.id = "changes-full-title";

    // One module, back to this round - the surgical version of the row's whole-project restore,
    // offered where the reader is already looking at exactly what would change.
    const restoreOne = document.createElement("button");
    restoreOne.type = "button";
    restoreOne.id = "changes-full-restore";
    restoreOne.className = "toolbar-button changes-full-action";
    restoreOne.dataset.sf = sf("xl-toolbar-btn");
    const restoreIcon = document.createElement("span");
    restoreIcon.className = "codicon codicon-history";
    restoreIcon.setAttribute("aria-hidden", "true");
    const restoreText = document.createElement("span");
    restoreText.className = "changes-label-text";
    restoreText.textContent = uiT("ui.vbide.changes.restoreThisModule");
    restoreOne.append(restoreIcon, restoreText);
    restoreOne.addEventListener("click", () => {
      const showing = this.showing;
      if (!showing) {
        return;
      }

      this.confirmRestore(
        { action: "restore", round: String(showing.round), module: showing.module },
        uiT("ui.vbide.changes.restoreModuleQuestion", {
          module: showing.module,
          round: showing.round,
        }),
        uiT("ui.vbide.changes.restoreModuleConsequence"),
      );
    });

    const copyFull = document.createElement("button");
    copyFull.type = "button";
    copyFull.className = "toolbar-button changes-full-action";
    copyFull.dataset.sf = sf("xl-toolbar-btn");
    copyFull.title = uiT("ui.vbide.changes.copyUnifiedDiff");
    const copyIcon = document.createElement("span");
    copyIcon.className = "codicon codicon-copy";
    copyIcon.setAttribute("aria-hidden", "true");
    const copyText = document.createElement("span");
    copyText.className = "changes-label-text";
    copyText.textContent = uiT("ui.vbide.changes.copyDiff");
    copyFull.append(copyIcon, copyText);
    copyFull.addEventListener("click", () => {
      if (this.showingRows.length > 0) {
        void navigator.clipboard
          ?.writeText(formatUnifiedDiff(this.showingTitle || "diff", this.showingRows))
          .catch(() => {});
      }
    });

    const close = createModalCloseButton({
      id: "changes-full-close",
      ariaLabel: uiT("ui.vbide.changes.close"),
      onClose: () => dismiss(),
    });

    head.append(toggle, named, copyFull, restoreOne, close);

    const split = document.createElement("div");
    split.id = "changes-full-split";

    const rail = document.createElement("div");
    rail.id = "changes-full-list";
    rail.setAttribute("role", "listbox");
    rail.setAttribute("aria-label", uiT("ui.vbide.changes.snapshotsAria"));
    rail.style.flex = `0 0 ${this.railWidth}px`;
    rail.addEventListener("keydown", (event) => this.railKey(event));

    // The divider between them, the same one the designer's two halves are separated by: a grip to
    // say it can be dragged, and the arrow keys for anyone who cannot drag. It resizes and nothing
    // else now - what put the rail away moved to the head, where a panel toggle belongs.
    const splitter = document.createElement("div");
    splitter.id = "changes-full-splitter";
    splitter.setAttribute("role", "separator");
    splitter.setAttribute("aria-orientation", "vertical");
    splitter.setAttribute("aria-label", uiT("ui.vbide.changes.resizeSnapshotsAria"));
    splitter.title = uiT("ui.vbide.changes.resizeSnapshotsTitle");
    splitter.tabIndex = 0;

    const grip = document.createElement("div");
    grip.id = "changes-full-grip";
    splitter.appendChild(grip);

    const diffWrap = document.createElement("div");
    diffWrap.id = "changes-full-diff-wrap";
    diffWrap.className = "changes-diff-wrap";

    const body = document.createElement("div");
    body.id = "changes-full-diff";

    const diffDivider = this.createDiffDivider("changes-full-diff-divider");
    diffWrap.append(body, diffDivider);

    split.append(rail, splitter, diffWrap);
    card.append(head, split);

    const diffSplit = this.attachDiffSplitter(
      body,
      diffDivider,
      () => this.fullDiffRatio,
      (ratio) => {
        this.fullDiffRatio = ratio;
      },
    );
    cancelDiffDrag = diffSplit.dispose;

    this.full = {
      card,
      dismiss,
      title: named,
      split,
      rail,
      splitter,
      toggle,
      restoreOne,
      copyFull,
      body,
      diffDivider,
      syncDiffDivider: diffSplit.sync,
    };
    cancelDrag = this.dragRail(splitter);
    this.showRail(!this.railHidden);
    this.drawFullList();
    this.drawFullDiff();
    (rail.querySelector<HTMLElement>(".changes-full-showing") ?? toggle).focus();
  }

  private createDiffDivider(id: string): HTMLElement {
    const divider = document.createElement("div");
    divider.id = id;
    divider.className = "changes-diff-divider";
    divider.setAttribute("role", "separator");
    divider.setAttribute("aria-orientation", "vertical");
    divider.setAttribute("aria-label", uiT("ui.vbide.changes.resizeDiffColumnsAria"));
    divider.setAttribute("aria-valuemin", "15");
    divider.setAttribute("aria-valuemax", "85");
    divider.title = uiT("ui.vbide.changes.resizeDiffColumnsTitle");
    divider.tabIndex = 0;

    const grip = document.createElement("div");
    grip.className = "changes-diff-divider-grip";
    divider.appendChild(grip);
    return divider;
  }

  private attachDiffSplitter(
    body: HTMLElement,
    divider: HTMLElement,
    getRatio: () => number,
    setRatio: (ratio: number) => void,
  ): { sync: () => void; dispose: () => void } {
    const GUTTER_WIDTH = 44;

    const clampRatio = (raw: number): number => {
      const codeWidth = Math.max(1, body.clientWidth - GUTTER_WIDTH * 2);
      const minCodeWidth = Math.min(120, Math.floor(codeWidth * 0.25));
      const minRatio = Math.max(0.15, Math.min(0.45, minCodeWidth / codeWidth));
      return Math.min(1 - minRatio, Math.max(minRatio, raw));
    };

    const sync = (): void => {
      const ratio = clampRatio(getRatio());
      body.style.setProperty("--diff-left", `${(ratio * 100).toFixed(3)}fr`);
      body.style.setProperty("--diff-right", `${((1 - ratio) * 100).toFixed(3)}fr`);
      divider.setAttribute("aria-valuenow", String(Math.round(ratio * 100)));

      const width = body.clientWidth;
      if (width > GUTTER_WIDTH * 2) {
        const seam = GUTTER_WIDTH + (width - GUTTER_WIDTH * 2) * ratio;
        divider.style.left = `${seam.toFixed(1)}px`;
      } else {
        divider.style.left = `${(ratio * 100).toFixed(2)}%`;
      }
    };

    const apply = (raw: number): void => {
      const clamped = clampRatio(raw);
      setRatio(clamped);
      sync();
    };

    const abortDrag = installSplitterDrag(divider, {
      positionOf: (event) => event.clientX,
      onStart: () => {
        divider.classList.add("dragging");
      },
      apply: (_delta, moved) => {
        const rect = body.getBoundingClientRect();
        const codeWidth = Math.max(1, body.clientWidth - GUTTER_WIDTH * 2);
        const nextRatio = (moved.clientX - rect.left - GUTTER_WIDTH) / codeWidth;
        apply(nextRatio);
      },
      settle: () => {
        divider.classList.remove("dragging");
      },
    });

    divider.addEventListener("dblclick", (event) => {
      event.preventDefault();
      apply(0.5);
    });

    divider.addEventListener("keydown", (event) => {
      if (event.key === "ArrowLeft") {
        event.preventDefault();
        apply(getRatio() - 0.05);
      } else if (event.key === "ArrowRight") {
        event.preventDefault();
        apply(getRatio() + 0.05);
      } else if (event.key === "Home" || event.key === "0") {
        event.preventDefault();
        apply(0.5);
      }
    });

    let observer: ResizeObserver | null = null;
    if (typeof ResizeObserver === "function") {
      observer = new ResizeObserver(() => sync());
      observer.observe(body);
    }

    sync();
    requestAnimationFrame(() => sync());

    return {
      sync,
      dispose: () => {
        abortDrag();
        observer?.disconnect();
      },
    };
  }

  /**
   * Puts the rail away, or brings it back.
   *
   * The button STAYS either way, in the corner it was pressed in - it is the way home, and a
   * control that removes the only thing which could undo it is a trapdoor. Pressed while the rail
   * is up, which is how a toggle in this product says it is on.
   */
  private showRail(up: boolean): void {
    this.railHidden = !up;
    if (!this.full) {
      return;
    }

    this.full.split.classList.toggle("changes-rail-away", !up);
    this.full.toggle.setAttribute("aria-pressed", up ? "true" : "false");
    this.full.toggle.title = up
      ? uiT("ui.vbide.changes.hideSnapshots")
      : uiT("ui.vbide.changes.showSnapshots");
    this.full.toggle.setAttribute("aria-label", this.full.toggle.title);
    this.full.splitter.setAttribute("aria-valuenow", String(up ? Math.round(this.railWidth) : 0));

    if (up) {
      this.full.rail.style.flex = `0 0 ${this.railWidth}px`;
    }
  }

  /** Drag, or the arrow keys, to say how much of the card the snapshots are worth. */
  private dragRail(splitter: HTMLElement): () => void {
    const widest = (): number => Math.max(240, (this.full?.card.clientWidth ?? 800) * 0.4);
    const settle = (width: number): void => {
      // Rounded AFTER the clamp, not before: the ceiling is a fraction of the card's width, so
      // rounding first left the pinned width - and the `aria-valuenow` read off it - as
      // 596.8000000000001, which is what a screen reader would then say out loud.
      this.railWidth = Math.round(Math.min(Math.max(140, width), widest()));
      if (this.full) {
        this.full.rail.style.flex = `0 0 ${this.railWidth}px`;
        splitter.setAttribute("aria-valuenow", String(this.railWidth));
        splitter.setAttribute("aria-valuemax", String(Math.round(widest())));
      }
    };

    splitter.setAttribute("aria-valuemin", "140");

    let dragWidth = 0;
    const abortDrag = installSplitterDrag(splitter, {
      positionOf: (event) => event.clientX,
      canStart: () => !this.railHidden,
      onStart: () => {
        splitter.classList.add("dragging");
        dragWidth = this.full?.rail.getBoundingClientRect().width ?? this.railWidth;
      },
      apply: (delta) => {
        dragWidth += delta;
        settle(dragWidth);
      },
      settle: () => {
        splitter.classList.remove("dragging");
      },
    });

    // Arrows only. The divider resizes; putting the rail away is the head's button, and one job
    // per control beats a divider that quietly does two.
    splitter.addEventListener("keydown", (event) => {
      if ((event.key !== "ArrowLeft" && event.key !== "ArrowRight") || this.railHidden) {
        return;
      }

      event.preventDefault();
      settle(this.railWidth + (event.key === "ArrowRight" ? 24 : -24));
    });

    return () => {
      abortDrag();
    };
  }

  /**
   * The rail: every snapshot this file's log holds, newest first, as one line each.
   *
   * Rebuilt rather than patched, because the list behind it is rebuilt on every refresh and two
   * lists maintained by different rules is how they come to disagree. It is the SAME rows the
   * pane draws, said shorter - a round's number and who wrote it over its modules.
   */
  private drawFullList(): void {
    if (!this.full) {
      return;
    }

    const rail = this.full.rail;

    // The rebuild throws away the element the arrows are standing on, so whether they were
    // standing on one is remembered and given back below. Without it, walking the list with the
    // keyboard drops focus on the first step and the next arrow jumps to the top.
    const had = document.activeElement instanceof Node && rail.contains(document.activeElement);
    const railScrollTop = rail.scrollTop;

    const state = this.state;
    const rounds = (state?.rounds ?? []).filter((round) => round.entries.length > 0);

    // ALWAYS THERE (the owner, 2026-08-22: "please always show the button / sidebar here").
    //
    // This used to fold itself away below two snapshots, on the reasoning that a list offering the
    // single thing already on screen is chrome charging rent - the rule the file select follows.
    // It is the wrong rule HERE. The file select sits in a strip that is there either way; this
    // rail and its button are the card's own furniture, so hiding them moves the title, moves the
    // code, and takes away the control you would use to bring them back - and it does it exactly
    // when a log is new, which is the first time anybody opens this card. A stable frame is worth
    // more than the width, and one row is a perfectly honest list of one.
    rail.hidden = false;
    this.full.splitter.hidden = false;
    this.full.toggle.hidden = false;

    const fragment = document.createDocumentFragment();
    let marked = (state?.acceptedAt ?? 0) <= 0;
    for (const round of rounds) {
      if (!marked && state && round.round <= state.acceptedAt) {
        marked = true;
        const line = document.createElement("div");
        line.className = "changes-accepted changes-full-accepted";
        line.textContent = uiT("ui.vbide.changes.accepted");
        fragment.appendChild(line);
      }

      const group = document.createElement("div");
      group.className = "changes-full-group";
      group.setAttribute("role", "group");
      group.setAttribute(
        "aria-label",
        uiT("ui.vbide.changes.roundGroupAria", { round: round.round, by: actorLabel(round.by) }),
      );
      group.dataset.round = String(round.round);

      const head = document.createElement("div");
      head.className = "changes-full-round";

      const number = document.createElement("span");
      number.className = "changes-number";
      number.textContent = String(round.round);

      const who = document.createElement("span");
      who.className = `changes-by changes-by-${round.by.toLowerCase() === "developer" ? "developer" : "agent"}`;
      who.textContent = actorLabel(round.by);

      head.append(number, who);
      group.appendChild(head);

      for (const entry of round.entries) {
        group.appendChild(this.drawRailEntry(round, entry));
      }

      fragment.appendChild(group);
    }

    rail.replaceChildren(fragment);
    if (railScrollTop !== 0) {
      rail.scrollTop = railScrollTop;
    }

    const here = rail.querySelector<HTMLElement>(".changes-full-showing");
    if (!here) {
      const firstOption = rail.querySelector<HTMLElement>('[role="option"]');
      if (firstOption) {
        firstOption.tabIndex = 0;
      }
    }
    if (had && here) {
      here.focus();
    }

    here?.scrollIntoView({ block: "nearest" });
  }

  private drawRailEntry(round: ChangeRound, entry: ChangeEntry): HTMLElement {
    const showing = this.showing?.round === round.round && this.showing.module === entry.module;

    const option = document.createElement("div");
    option.className = "changes-full-entry";
    option.dataset.module = entry.module;
    option.dataset.round = String(round.round);
    option.setAttribute("role", "option");
    option.setAttribute("aria-selected", showing ? "true" : "false");

    // Roving tabindex: the rail is ONE stop on the way round the card, and the arrows move within
    // it. Tabbing through forty snapshots to reach the close button is not keyboard support.
    option.tabIndex = showing ? 0 : -1;
    if (showing) {
      option.classList.add("changes-full-showing");
    }

    const name = document.createElement("span");
    name.className = "changes-module";
    name.textContent = entry.module;

    const counts = document.createElement("span");
    counts.className = "changes-counts";
    if (entry.held) {
      const added = document.createElement("span");
      added.className = "changes-added";
      added.textContent = `+${entry.added}`;
      const removed = document.createElement("span");
      removed.className = "changes-removed";
      removed.textContent = `-${entry.removed}`;
      counts.append(added, removed);
    } else {
      counts.textContent = uiT("ui.vbide.changes.notKept");
      counts.classList.add("changes-gone");
    }

    // The whole line, because a name and its counts are one thing to point at.
    option.title = entry.from
      ? uiT("ui.vbide.changes.railEntryRenamedTitle", {
          module: entry.module,
          round: round.round,
          from: entry.from,
        })
      : uiT("ui.vbide.changes.railEntryTitle", {
          module: entry.module,
          round: round.round,
          kind: kindWord(entry.kind),
        });

    option.append(name, counts);
    option.addEventListener("click", () => void this.open(round.round, entry.module));
    return option;
  }

  /**
   * The arrows, and what they select.
   *
   * SELECTION FOLLOWS FOCUS, because selecting here only draws a comparison - nothing is written,
   * nothing is spent, and a reader walking the list wants to SEE each one, not press Enter forty
   * times to find out what they are looking at.
   */
  private railKey(event: KeyboardEvent): void {
    const rail = this.full?.rail;
    if (!rail) {
      return;
    }

    const options = [...rail.querySelectorAll<HTMLElement>('[role="option"]')];
    if (options.length === 0) {
      return;
    }

    const at = options.findIndex((one) => one === document.activeElement);
    const going =
      event.key === "ArrowDown"
        ? Math.min(options.length - 1, at + 1)
        : event.key === "ArrowUp"
          ? Math.max(0, at - 1)
          : event.key === "Home"
            ? 0
            : event.key === "End"
              ? options.length - 1
              : event.key === "Enter" || event.key === " "
                ? Math.max(at, 0)
                : -1;

    if (going < 0) {
      return;
    }

    event.preventDefault();
    const next = options[going];
    if (!next) {
      return;
    }

    next.focus();
    next.scrollIntoView({ block: "nearest" });
    const round = Number(next.dataset.round ?? 0);
    const module = next.dataset.module ?? "";
    if (round > 0 && module && !(this.showing?.round === round && this.showing.module === module)) {
      void this.open(round, module);
    }
  }

  /** The comparison in the card: the rows the pane already has, drawn by the same renderer. */
  private drawFullDiff(): void {
    if (!this.full) {
      return;
    }

    const detail = this.drawn?.detail ?? "";
    const activeRound = this.showing
      ? this.state?.rounds.find((r) => r.round === this.showing!.round)
      : undefined;
    const activeEntry =
      activeRound && this.showing
        ? activeRound.entries.find((e) => e.module === this.showing!.module)
        : undefined;
    this.full.restoreOne.disabled = !activeRound || activeRound.open || !activeEntry?.held;
    this.full.copyFull.disabled = this.showingRows.length === 0;

    if (
      this.renderedFullDiff &&
      this.renderedFullDiff.rows === this.showingRows &&
      this.renderedFullDiff.title === this.showingTitle &&
      this.renderedFullDiff.detail === detail
    ) {
      return;
    }

    this.full.title.textContent = this.showingTitle;
    this.full.card.setAttribute(
      "aria-label",
      uiT("ui.vbide.changes.whatChangedIn", { title: this.showingTitle }),
    );
    this.full.body.replaceChildren();
    if (this.showingRows.length === 0) {
      const empty = document.createElement("div");
      empty.className = "changes-empty";
      empty.textContent =
        detail && detail !== "held"
          ? localizeHostMessage(detail, uiT)
          : uiT("ui.vbide.changes.nothingOnEitherSide");
      this.full.body.appendChild(empty);
    } else {
      drawDiffRows(this.full.body, this.showingRows, "sync", (raw) =>
        localizeHostMessage(raw, uiT),
      );
    }
    this.renderedFullDiff = { rows: this.showingRows, title: this.showingTitle, detail };
    this.full.diffDivider.hidden = this.showingRows.length === 0;
    this.full.body.scrollTop = 0;
    this.full.syncDiffDivider();
  }

  /**
   * The hybrid button's face: the whole story since the accept mark in one glance, or nothing
   * at all - a "+0 -0 / 0 files" would be furniture, so the button leaves when it has nothing
   * to say.
   */
  private drawSummaryButton(): void {
    const since = this.state?.sinceAccept ?? null;
    if (!since || since.files === 0) {
      this.summary.hidden = true;
      if (this.summaryShowing) {
        this.summaryShowing = false;
      }
      return;
    }

    this.summary.hidden = false;
    this.summary.replaceChildren();

    const added = document.createElement("span");
    added.className = "changes-added";
    added.textContent = `+${since.added}`;
    const removed = document.createElement("span");
    removed.className = "changes-removed";
    removed.textContent = `-${since.removed}`;
    const files = document.createElement("span");
    files.className = "changes-summary-files";
    files.textContent = moduleCountLabel(since.files);
    this.summary.append(added, removed, files);
    this.summary.setAttribute(
      "aria-label",
      since.files === 1
        ? uiT("ui.vbide.changes.summaryAriaOne", {
            added: since.added,
            removed: since.removed,
          })
        : uiT("ui.vbide.changes.summaryAriaMany", {
            added: since.added,
            removed: since.removed,
            files: since.files,
          }),
    );
    this.summary.classList.toggle("changes-summary-open", this.summaryShowing);
  }

  /**
   * The summary's own view in the diff strip: every module changed since the accept mark, one
   * row each, counts beside the name. A row is the way INTO the editor - clicking one opens the
   * module with its changes highlighted in place, green where lines arrived, red edges where
   * they left, which is where a change is actually read.
   */
  private drawSummaryList(): void {
    this.diff.replaceChildren();

    const head = document.createElement("div");
    head.className = "changes-diff-head";
    const named = document.createElement("span");
    named.textContent = uiT("ui.vbide.changes.changedSinceAccept");
    head.appendChild(named);
    this.diff.appendChild(head);

    const body = document.createElement("div");
    body.className = "changes-diff-body changes-summary-list";

    for (const entry of this.state?.sinceAccept?.entries ?? []) {
      const row = document.createElement("button");
      row.type = "button";
      row.className = "changes-entry changes-summary-row";
      row.dataset.module = entry.module;
      row.title = uiT("ui.vbide.changes.openHighlightedTitle", { module: entry.module });

      const name = document.createElement("span");
      name.className = "changes-module";
      name.textContent = entry.module;

      const counts = document.createElement("span");
      counts.className = "changes-counts";
      const added = document.createElement("span");
      added.className = "changes-added";
      added.textContent = `+${entry.added}`;
      const removed = document.createElement("span");
      removed.className = "changes-removed";
      removed.textContent = `-${entry.removed}`;
      counts.append(added, removed);

      row.append(name, counts);
      row.addEventListener("click", () => void this.openHighlighted(entry.module));
      body.appendChild(row);
    }

    this.diff.appendChild(body);
  }

  /** A summary row's click: the module in the editor, its changes painted on the lines. */
  private async openHighlighted(module: string): Promise<void> {
    const project = this.file.value || null;
    const painted = await this.highlight(module, project, true);
    if (painted) {
      this.highlighted = { module, project, ...painted };
    }
  }

  /**
   * The paint follows the truth it was painted from. An accept moves the mark, a reject or a
   * restore moves the text, a write moves both - and a tab still wearing yesterday's green over
   * today's mark is the pane lying in the editor's own margins. So after every re-read the
   * highlighted module is repainted IN PLACE - no navigation, no focus stolen - and a module
   * with nothing left to show takes its paint down (the owner, 2026-08-30, three times over:
   * the tab, the button, and the summary view all follow).
   */
  private async repaintHighlight(): Promise<void> {
    const held = this.highlighted;
    if (!held) {
      return;
    }

    const painted = await this.highlight(held.module, held.project, false);
    if (this.highlighted !== held) {
      return;
    }
    this.highlighted =
      painted && painted.added + painted.removed > 0
        ? { module: held.module, project: held.project, ...painted }
        : null;
  }

  /**
   * Asks first, does it, and says what happened - one modal for the whole conversation.
   *
   * The question and the outcome share a card because they are one exchange: a confirm that
   * vanishes into silence leaves the developer reading the round list for clues about what just
   * happened, and several modules can be skipped for reasons worth reading (unwritten edits, a
   * form's unrecorded design, text the log aged out). The outcome list is those reasons, module
   * by module, exactly as the host answered them.
   */
  private restoreModal: { dismiss: () => void } | null = null;

  private confirmRestore(
    args: Record<string, string>,
    question: string,
    consequence: string,
  ): void {
    if (this.busy && !this.inFlightReload) {
      return;
    }
    if (document.getElementById("changes-restore-backdrop")) {
      if (!document.getElementById("changes-restore-done")) {
        return;
      }
      this.restoreModal?.dismiss();
    }

    const modal = openModal({
      backdropId: "changes-restore-backdrop",
      cardId: "changes-restore-card",
      label: question,
      role: "alertdialog",
      closed: () => {
        if (this.restoreModal === modal) {
          this.restoreModal = null;
        }
      },
    });
    this.restoreModal = modal;
    const { card, dismiss } = modal;

    const asked = document.createElement("div");
    asked.id = "changes-restore-question";
    asked.className = "modal-title";
    asked.textContent = question;

    const said = document.createElement("div");
    said.id = "changes-restore-consequence";
    said.className = "modal-detail";
    said.textContent = consequence;
    card.setAttribute("aria-describedby", said.id);

    const buttons = document.createElement("div");
    buttons.id = "changes-restore-buttons";
    buttons.className = "modal-buttons";

    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.id = "changes-restore-cancel";
    cancel.className = "modal-button";
    cancel.textContent = uiT("ui.vbide.common.cancel");
    cancel.addEventListener("click", () => dismiss());

    const go = document.createElement("button");
    go.type = "button";
    go.id = "changes-restore-confirm";
    // Primary rather than danger: a restore is recoverable by design - it lands as a round the
    // next restore can take back - and danger is reserved for the unrecoverable.
    go.className = "modal-button primary";
    go.textContent = uiT("ui.vbide.changes.restore");
    const askedProject = this.file.value;
    go.addEventListener("click", () => {
      go.disabled = true;
      cancel.disabled = true;
      // The card stays up while the host works, so the button says so instead of going quiet.
      go.textContent = uiT("ui.vbide.changes.restoring");
      void this.runRestore(args, askedProject, card, dismiss);
    });

    // Cancel is what focus lands on, the same stance the tree's remove takes: the destructive
    // answer is a deliberate reach, never the default press.
    buttons.append(go, cancel);
    card.append(asked, said, buttons);
    cancel.focus();
  }

  private async runRestore(
    args: Record<string, string>,
    askedProject: string,
    card: HTMLElement,
    dismiss: () => void,
  ): Promise<void> {
    while (this.busy && this.inFlightReload) {
      await this.inFlightReload;
    }
    if (!card.isConnected || this.file.value !== askedProject) {
      if (card.isConnected) {
        dismiss();
      }
      return;
    }

    this.busy = true;
    this.setBusy(true);
    let outcome: Record<string, unknown>;
    try {
      outcome = await this.ask(askedProject ? { project: askedProject, ...args } : args);
    } catch (failed) {
      outcome = { detail: failed instanceof Error ? failed.message : String(failed), outcomes: [] };
    } finally {
      this.busy = false;
      this.setBusy(false);
    }

    // The listing is stale the moment the restore lands - it is a new round - so it is re-read
    // before the outcome is shown, and the card the developer reads sits over a list that
    // already agrees with it. `showing` is KEPT: a round's comparison is history and history
    // does not move, and nulling it here orphaned the card's own Restore-this-module control -
    // whose handler reads `showing` - so the button went silent after its first use (the owner,
    // 2026-08-30: "after clicking restore... the button no longer fires").
    await this.reload();

    if (!card.isConnected) {
      return;
    }

    card.replaceChildren();

    const summary = document.createElement("div");
    summary.id = "changes-restore-summary";
    summary.className = "modal-title";
    summary.setAttribute("role", "status");
    const rawOutcomeSummary =
      typeof outcome.error === "string" && outcome.error
        ? outcome.error
        : typeof outcome.detail === "string" && outcome.detail
          ? outcome.detail
          : "";
    summary.textContent = rawOutcomeSummary
      ? localizeHostMessage(rawOutcomeSummary, uiT)
      : uiT("ui.vbide.changes.done");

    const list = document.createElement("div");
    list.id = "changes-restore-outcomes";
    const rows =
      (outcome.outcomes as { module: string; did: string; why: string | null }[] | undefined) ?? [];
    for (const row of rows) {
      const line = document.createElement("div");
      line.className = `changes-restore-outcome changes-restore-${row.did}`;
      const didLabel = restoreOutcomeLabel(row.did);
      line.textContent = row.why
        ? `${row.module}: ${didLabel} - ${localizeHostMessage(row.why, uiT)}`
        : `${row.module}: ${didLabel}`;
      list.appendChild(line);
    }

    const done = document.createElement("button");
    done.type = "button";
    done.id = "changes-restore-done";
    done.className = "modal-button primary";
    done.textContent = uiT("ui.vbide.changes.close");
    done.addEventListener("click", () => dismiss());

    // The same row the question's buttons sat in, so the card keeps its shape between its two
    // faces - and the button stops sitting flush against the outcome list (the owner, live:
    // "needs padding").
    const closing = document.createElement("div");
    closing.className = "modal-buttons";
    closing.appendChild(done);

    card.append(summary, list, closing);
    done.focus();
  }

  /** The pane as the dev surface reads and drives it. */
  probe(): ChangesPaneProbe {
    return {
      state: () => ({
        project: this.state?.project ?? "",
        files: [...this.file.options].map((one) => one.value),
        acceptedAt: this.state?.acceptedAt ?? 0,
        busy: this.busy,
        rounds: (this.state?.rounds ?? []).map((round) => ({
          round: round.round,
          by: round.by,
          label: round.label,
          open: round.open,
          accepted: round.accepted,
          modules: round.entries.map((entry) => ({
            module: entry.module,
            added: entry.added,
            removed: entry.removed,
            held: entry.held,
          })),
        })),
        showing: this.showing ? `${this.showing.module}@${this.showing.round}` : null,
        full: this.full !== null,
        fullChoices: this.full ? this.full.rail.querySelectorAll('[role="option"]').length : 0,
        railUp: this.full !== null && !this.railHidden && !this.full.rail.hidden,
        railWidth: Math.round(
          this.full && !this.railHidden ? this.full.rail.getBoundingClientRect().width : 0,
        ),
        behind: this.hostStamp > this.drawnStamp, // a follow-up read is pending
        total: this.state?.total ?? 0,
        sinceAccept: this.state?.sinceAccept
          ? {
              files: this.state.sinceAccept.files,
              added: this.state.sinceAccept.added,
              removed: this.state.sinceAccept.removed,
            }
          : null,
        summaryShowing: this.summaryShowing,
        highlighted: this.highlighted,
      }),
      press: (control) => {
        // "refresh" outlived its button: with the pane following the log there is nothing for a
        // HAND to crank, but a driver mid-check wants a read NOW rather than after the debounce.
        if (control === "refresh") {
          void this.reload();
          return true;
        }

        const button =
          control === "snapshot"
            ? this.snapshot
            : control === "accept"
              ? this.accept
              : control === "reject"
                ? this.reject
                : control === "summary"
                  ? this.summary
                  : // The card's own control, so a driver can put the snapshots away and bring them back.
                    control === "rail"
                    ? (this.full?.toggle ?? null)
                    : null;
        button?.click();
        return button !== null;
      },
      summaryRow: (module) => {
        const row = this.diff.querySelector<HTMLButtonElement>(
          `.changes-summary-row[data-module="${CSS.escape(module)}"]`,
        );
        row?.click();
        return row !== null;
      },
      restore: (round, module) => {
        // The real controls, pressed in the order a hand presses them: the row's button (or the
        // card's, for one module), then the confirm the modal raises. Reaching past them to the
        // request would prove the route and skip the pane, which is the half being tested.
        const button =
          module !== undefined
            ? document.querySelector<HTMLButtonElement>("#changes-full-restore")
            : this.list.querySelector<HTMLButtonElement>(`.changes-restore[data-round="${round}"]`);
        if (!button) {
          return false;
        }

        button.click();
        const confirm = document.querySelector<HTMLButtonElement>("#changes-restore-confirm");
        confirm?.click();
        return confirm !== null;
      },
      expand: (open) => {
        if (open) {
          this.expand();
          return this.full !== null;
        }

        const was = this.full !== null;
        this.full?.dismiss();
        return was;
      },
      chooseFile: (name) => {
        const option = [...this.file.options].find(
          (one) => one.value.toLowerCase() === name.toLowerCase(),
        );
        if (!option) {
          return false;
        }

        this.file.value = option.value;
        this.file.dispatchEvent(new Event("change"));
        return true;
      },
      show: (round, module, where, gesture) => {
        const row =
          where === "full"
            ? (this.full?.rail.querySelector<HTMLElement>(
                `.changes-full-entry[data-round="${round}"][data-module="${CSS.escape(module)}"]`,
              ) ?? null)
            : this.list.querySelector<HTMLElement>(
                `.changes-round[data-round="${round}"] .changes-entry[data-module="${CSS.escape(module)}"]`,
              );

        if (!row) {
          return false;
        }

        // The REAL gesture: a double-click is a click and then a dblclick, in that order, which
        // is what the row's own two listeners see from a mouse. Dispatching only the dblclick
        // would test a path no developer can take.
        row.click();
        if (gesture === "double") {
          row.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
        }

        return true;
      },
    };
  }
}
