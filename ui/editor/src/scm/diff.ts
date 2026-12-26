import { drawDiffRows, formatUnifiedDiff, type SyncDiffLine } from "../diffview.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { uiT } from "../i18n.js";
import { asString, type ScmCommit, type ScmStatus, type Showing } from "./model.js";

export interface ScmDiffHost {
  diff: HTMLElement;
  getProject(): string;
  getState(): ScmStatus | null;
  getCommitCount(): number;
  askWithProject(args: Record<string, string>): Promise<Record<string, unknown>>;
  setNotice(text: string, error: boolean): void;
  redrawPane(): void;
  confirmRestore(showing: Showing & { kind: "file" }): void;
}

/**
 * Manages the comparison strip on the right half of the Source Control pane:
 * requesting diffs for live rows or past commit files, caching the last rendered
 * diff across status redraws, and rendering the diff header and body.
 */
export class ScmDiffController {
  private showing: Showing | null = null;
  private renderedDiffKey = "";
  private renderedDiffRows: SyncDiffLine[] | null = null;

  /**
   * The comparison on screen, kept so a redraw after a read does not take it away: every read
   * ends in draw(), and a developer reading a diff while the folder exports behind them would
   * otherwise be left with "Comparing..." and nothing asking again.
   */
  private shownRows: SyncDiffLine[] | null = null;
  private shownTitle = "";
  private shownDetail = "";
  private diffSeq = 0;

  constructor(private readonly host: ScmDiffHost) {}

  getShowing(): Showing | null {
    return this.showing;
  }

  reset(): void {
    this.diffSeq++;
    this.showing = null;
    this.shownRows = null;
    this.renderedDiffKey = "";
    this.renderedDiffRows = null;
  }

  clearIfCommitGone(short: string): void {
    if (this.showing?.kind === "file" && this.showing.short === short) {
      this.showing = null;
      this.shownRows = null;
    }
  }

  /** Re-asks the comparison on screen, without taking it down while the answer is on its way. */
  async refresh(): Promise<void> {
    const showing = this.showing;
    if (!showing) {
      return;
    }

    if (showing.kind === "row") {
      await this.openRow(showing.module, true);
    } else {
      await this.openFileAt(showing.short, showing.hash, showing.module, true);
    }
  }

  /**
   * A Changes row: the live module against the branch head, in the sync dialog's rows. Quiet
   * when it is a re-ask of what is already on screen, which stays up until the answer replaces it.
   */
  async openRow(module: string, quiet = false): Promise<void> {
    if (!quiet) {
      this.showing = { kind: "row", module };
      this.shownRows = null;
      this.host.redrawPane();
    }

    const seq = ++this.diffSeq;
    const askedProject = this.host.getProject();
    let answer: Record<string, unknown>;
    try {
      answer = await this.host.askWithProject({ action: "diff", module });
    } catch (failed) {
      if (
        seq !== this.diffSeq ||
        this.host.getProject() !== askedProject ||
        this.showing?.kind !== "row" ||
        this.showing.module !== module
      ) {
        return;
      }
      this.draw(
        [],
        uiT("ui.vbide.scm.diffAgainstBranch", {
          module,
          branch: this.host.getState()?.branch || "HEAD",
        }),
        failed instanceof Error ? failed.message : String(failed),
      );
      return;
    }
    if (
      seq !== this.diffSeq ||
      this.host.getProject() !== askedProject ||
      this.showing?.kind !== "row" ||
      this.showing.module !== module
    ) {
      return;
    }

    this.draw(
      (answer.rows as SyncDiffLine[] | undefined) ?? [],
      uiT("ui.vbide.scm.diffAgainstBranch", {
        module,
        branch: this.host.getState()?.branch || "HEAD",
      }),
      asString(answer.error) || asString(answer.detail),
    );
  }

  /** A commit's file: the text at that commit against the live module, with the ways out. */
  openFile(commit: ScmCommit, module: string): Promise<void> {
    return this.openFileAt(commit.short, commit.hash, module);
  }

  private async openFileAt(
    short: string,
    hash: string,
    module: string,
    quiet = false,
  ): Promise<void> {
    if (!quiet) {
      this.showing = { kind: "file", short, hash, module };
      this.shownRows = null;
      this.host.redrawPane();
    }

    const seq = ++this.diffSeq;
    const askedProject = this.host.getProject();
    let answer: Record<string, unknown>;
    try {
      answer = await this.host.askWithProject({ action: "show", module, ref: hash });
    } catch (failed) {
      if (
        seq !== this.diffSeq ||
        this.host.getProject() !== askedProject ||
        this.showing?.kind !== "file" ||
        this.showing.short !== short ||
        this.showing.module !== module
      ) {
        return;
      }
      this.draw(
        [],
        uiT("ui.vbide.scm.diffAgainstLive", { module, short }),
        failed instanceof Error ? failed.message : String(failed),
      );
      return;
    }
    if (
      seq !== this.diffSeq ||
      this.host.getProject() !== askedProject ||
      this.showing?.kind !== "file" ||
      this.showing.short !== short ||
      this.showing.module !== module
    ) {
      return;
    }

    this.draw(
      (answer.rows as SyncDiffLine[] | undefined) ?? [],
      uiT("ui.vbide.scm.diffAgainstLive", { module, short }),
      asString(answer.error) || asString(answer.detail),
    );
  }

  draw(rows?: SyncDiffLine[], title?: string, detail?: string): void {
    // A redraw with nothing new to show keeps what is on screen: the rows last answered for the
    // comparison being shown, until a click elsewhere or a fresh answer replaces them.
    if (rows === undefined && this.showing && this.shownRows) {
      rows = this.shownRows;
      title = this.shownTitle;
      detail = this.shownDetail;
    }

    const showingKey = this.showing
      ? this.showing.kind === "file"
        ? `file:${this.showing.hash}:${this.showing.module}`
        : `row:${this.showing.module}`
      : "";

    if (rows === undefined) {
      const state = this.host.getState();
      const hintText =
        !state || state.state !== "ready"
          ? ""
          : this.showing
            ? uiT("ui.vbide.scm.comparing")
            : state.rows.length > 0 || this.host.getCommitCount() > 0
              ? uiT("ui.vbide.scm.diffPickHint")
              : "";
      const emptyKey = `empty:${hintText}`;
      if (
        this.renderedDiffRows === null &&
        this.renderedDiffKey === emptyKey &&
        this.host.diff.children.length > 0
      ) {
        return;
      }
      this.renderedDiffRows = null;
      this.renderedDiffKey = emptyKey;
      this.host.diff.replaceChildren();
      const hint = document.createElement("div");
      hint.className = "scm-empty";
      hint.textContent = hintText;
      this.host.diff.appendChild(hint);
      return;
    }

    const nextTitle = title ?? "";
    const nextDetail = detail ?? "";
    const diffKey = `rows:${showingKey}:${nextTitle}:${nextDetail}`;
    if (
      this.renderedDiffRows === rows &&
      this.renderedDiffKey === diffKey &&
      this.host.diff.children.length > 0
    ) {
      return;
    }

    this.renderedDiffRows = rows;
    this.renderedDiffKey = diffKey;
    this.shownRows = rows;
    this.shownTitle = nextTitle;
    this.shownDetail = nextDetail;

    this.renderDiffContent(rows, nextTitle, nextDetail);
  }

  private renderDiffContent(rows: SyncDiffLine[], title: string, detail: string): void {
    this.host.diff.replaceChildren();

    const head = document.createElement("div");
    head.className = "scm-diff-head";

    const named = document.createElement("span");
    named.className = "scm-diff-title";
    named.textContent = title;
    head.appendChild(named);

    if (rows.length > 0) {
      const copyBtn = document.createElement("button");
      copyBtn.type = "button";
      copyBtn.className = "scm-diff-copy";
      copyBtn.title = uiT("ui.vbide.scm.copyUnifiedDiff");
      copyBtn.setAttribute("aria-label", uiT("ui.vbide.scm.copyUnifiedDiff"));
      copyBtn.innerHTML = '<span class="codicon codicon-copy" aria-hidden="true"></span>';
      copyBtn.addEventListener("click", () => {
        void navigator.clipboard
          ?.writeText(formatUnifiedDiff(title || "diff", rows))
          .catch(() => {});
      });
      head.appendChild(copyBtn);
    }

    const showing = this.showing;
    if (showing?.kind === "file") {
      // The two ways out of a past version: read it whole in a tab of its own, or put it back.
      const open = document.createElement("button");
      open.type = "button";
      open.id = "scm-open-version";
      open.textContent = uiT("ui.vbide.scm.openThisVersion");
      open.title = uiT("ui.vbide.scm.openVersionTitle", {
        module: showing.module,
        short: showing.short,
      });
      open.addEventListener("click", () => {
        void this.host
          .askWithProject({ action: "open", module: showing.module, ref: showing.hash })
          .then((answer) => {
            if (answer && typeof answer.error === "string" && answer.error.length > 0) {
              this.host.setNotice(answer.error, true);
            }
          })
          .catch((error: unknown) => {
            this.host.setNotice(error instanceof Error ? error.message : String(error), true);
          });
      });

      const restore = document.createElement("button");
      restore.type = "button";
      restore.id = "scm-restore";
      restore.textContent = uiT("ui.vbide.scm.restore");
      restore.title = uiT("ui.vbide.scm.restoreTitle", {
        module: showing.module,
        short: showing.short,
      });
      restore.addEventListener("click", () => this.host.confirmRestore(showing));

      head.append(open, restore);
    }

    this.host.diff.appendChild(head);

    const body = document.createElement("div");
    if (rows.length === 0) {
      const hint = document.createElement("div");
      hint.className = "scm-empty";
      hint.textContent = detail
        ? localizeHostMessage(detail, uiT)
        : uiT("ui.vbide.scm.nothingDiffers");
      body.appendChild(hint);
    } else {
      drawDiffRows(body, rows, "sync", (raw) => localizeHostMessage(raw, uiT));
    }

    this.host.diff.appendChild(body);
  }
}
