import { openModal } from "../modal.js";
import { asString, statusOf, type ScmStatus, type Showing } from "./model.js";

export interface ScmModalHost {
  isBusy(): boolean;
  hasInFlightRun(): boolean;
  waitForInFlight(): Promise<void>;
  getState(): ScmStatus | null;
  getProject(): string;
  getHostStamp(): number;
  runExclusiveTask(task: () => Promise<Record<string, unknown>>): Promise<Record<string, unknown>>;
  askProject(project: string, args: Record<string, string>): Promise<Record<string, unknown>>;
  onBranchCreated(status: ScmStatus | null, asOf: number, detail: string): void;
  refreshLogAfterBranch(project: string): Promise<void>;
  refreshAfterRestore(): Promise<void>;
}

/**
 * Owns the Source Control pane's modal flows: creating a new branch and confirming/running a
 * past-version restore.
 */
export class ScmModals {
  private restoreModal: { dismiss: () => void } | null = null;

  constructor(private readonly host: ScmModalHost) {}

  /**
   * The card behind New branch...: a name, and Create. The branch is cut from the head and stays
   * on its commit, so nothing is imported and a dirty project is no bar; the card says so. A
   * refusal - a name git will not take, a name already taken - is shown in the card, with the
   * input live again for another go.
   */
  askNewBranch(): void {
    const state = this.host.getState();
    if (this.host.isBusy() || state?.state !== "ready") {
      return;
    }

    const from = state.branch || "the current commit";
    const at = state.head ? "at the same commit" : "before any commit";
    const { card, dismiss } = openModal({
      backdropId: "scm-branch-backdrop",
      cardId: "scm-branch-card",
      label: "New branch",
    });

    const title = document.createElement("div");
    title.id = "scm-branch-title";
    title.className = "modal-title";
    title.textContent = "New branch";

    const said = document.createElement("div");
    said.id = "scm-branch-consequence";
    said.className = "modal-detail";
    said.textContent =
      `Made from ${from}, ${at}. Your modules do not change. ` +
      "The first push sets its upstream.";
    card.setAttribute("aria-describedby", said.id);

    const input = document.createElement("input");
    input.id = "scm-branch-name";
    input.type = "text";
    input.autocomplete = "off";
    input.spellcheck = false;
    input.placeholder = "feature/dates";
    const label = document.createElement("label");
    label.id = "scm-branch-label";
    label.append("Branch name", input);

    const error = document.createElement("div");
    error.id = "scm-branch-error";
    error.setAttribute("role", "alert");

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.id = "scm-branch-cancel";
    cancel.className = "modal-button";
    cancel.textContent = "Cancel";
    cancel.addEventListener("click", () => dismiss());

    const go = document.createElement("button");
    go.type = "button";
    go.id = "scm-branch-create";
    go.className = "modal-button primary";
    go.textContent = "Create";
    go.addEventListener("click", () => void this.runBranch({ input, go, cancel, error, dismiss }));
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        go.click();
      }
    });

    buttons.append(go, cancel);
    card.append(title, said, label, error, buttons);
    input.focus();
  }

  private async runBranch(card: {
    input: HTMLInputElement;
    go: HTMLButtonElement;
    cancel: HTMLButtonElement;
    error: HTMLElement;
    dismiss: () => void;
  }): Promise<void> {
    if (card.go.disabled) {
      return;
    }
    const name = card.input.value.trim();
    if (!name) {
      card.error.textContent = "A branch needs a name.";
      card.input.focus();
      return;
    }

    const askedProject = this.host.getProject();
    const live = (on: boolean): void => {
      card.go.disabled = !on;
      card.cancel.disabled = !on;
      card.input.disabled = !on;
      card.go.textContent = on ? "Create" : "Creating...";
    };
    live(false);
    card.error.textContent = "";

    // Serialize behind any in-flight git operation and hold `busy` + `inFlightRun` so a
    // background stamp read or concurrent modal action cannot overlap with the branch switch.
    while (this.host.hasInFlightRun()) {
      await this.host.waitForInFlight();
      if (!card.input.isConnected || this.host.getProject() !== askedProject) {
        return;
      }
    }

    const asOf = this.host.getHostStamp();
    const answer = await this.host.runExclusiveTask(() =>
      this.host.askProject(this.host.getProject(), { action: "branch", name }),
    );

    if (this.host.getProject() !== askedProject) {
      return;
    }

    if (typeof answer.error === "string") {
      if (card.input.isConnected) {
        card.error.textContent = answer.error;
        live(true);
        card.input.focus();
      }
      return;
    }

    const status = statusOf(answer);
    if (card.input.isConnected) {
      card.dismiss();
    }
    this.host.onBranchCreated(status, asOf, asString(answer.detail));
    await this.host.refreshLogAfterBranch(askedProject);
  }

  /**
   * Asks first, does it, and says what happened - one card for the whole exchange, the Changes
   * pane's shape. A restore is recoverable by design: it lands as a change-log round labelled
   * with the commit, so the Changes pane can take it back.
   */
  confirmRestore(showing: Showing & { kind: "file" }): void {
    if (this.host.isBusy() && !this.host.hasInFlightRun()) {
      return;
    }
    if (document.getElementById("scm-restore-backdrop")) {
      if (!document.getElementById("scm-restore-done")) {
        return;
      }
      this.restoreModal?.dismiss();
    }

    const question = `Restore ${showing.module} to ${showing.short}?`;
    const modal = openModal({
      backdropId: "scm-restore-backdrop",
      cardId: "scm-restore-card",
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
    asked.id = "scm-restore-question";
    asked.className = "modal-title";
    asked.textContent = question;

    const said = document.createElement("div");
    said.id = "scm-restore-consequence";
    said.className = "modal-detail";
    said.textContent =
      "The module's code goes back to that commit. The current code is recorded " +
      "in the Changes pane first, so this can be undone. Only code is restored, " +
      "not a form's design.";
    card.setAttribute("aria-describedby", said.id);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.id = "scm-restore-cancel";
    cancel.className = "modal-button";
    cancel.textContent = "Cancel";
    cancel.addEventListener("click", () => dismiss());

    const go = document.createElement("button");
    go.type = "button";
    go.id = "scm-restore-confirm";
    go.className = "modal-button primary";
    go.textContent = "Restore";
    const askedProject = this.host.getProject();
    go.addEventListener("click", () => {
      go.disabled = true;
      cancel.disabled = true;
      go.textContent = "Restoring...";
      void this.runRestore(showing, askedProject, card, dismiss);
    });

    buttons.append(go, cancel);
    card.append(asked, said, buttons);
    cancel.focus();
  }

  private async runRestore(
    showing: Showing & { kind: "file" },
    askedProject: string,
    card: HTMLElement,
    dismiss: () => void,
  ): Promise<void> {
    while (this.host.hasInFlightRun()) {
      await this.host.waitForInFlight();
    }
    if (!card.isConnected || this.host.getProject() !== askedProject) {
      if (card.isConnected) {
        dismiss();
      }
      return;
    }

    const outcome = await this.host.runExclusiveTask(() =>
      this.host.askProject(askedProject, {
        action: "restore",
        module: showing.module,
        ref: showing.hash,
      }),
    );

    // The rows are stale the moment the restore lands, so they are re-read before the outcome
    // is shown and the card sits over a list that already agrees with it.
    await this.host.refreshAfterRestore();

    if (!card.isConnected) {
      return;
    }

    card.replaceChildren();

    const summary = document.createElement("div");
    summary.id = "scm-restore-summary";
    summary.className = "modal-title";
    summary.setAttribute("role", "status");
    summary.textContent = asString(outcome.error) || asString(outcome.detail) || "Done.";

    const detail = document.createElement("div");
    detail.id = "scm-restore-outcome";
    const did = asString(outcome.did);
    const why = asString(outcome.why);
    detail.textContent = did
      ? why
        ? `${showing.module}: ${did} - ${why}`
        : `${showing.module}: ${did}`
      : "";

    const done = document.createElement("button");
    done.type = "button";
    done.id = "scm-restore-done";
    done.className = "modal-button primary";
    done.textContent = "Close";
    done.addEventListener("click", () => dismiss());

    const closing = document.createElement("div");
    closing.className = "modal-buttons";
    closing.appendChild(done);

    card.append(summary, detail, closing);
    done.focus();
  }
}
