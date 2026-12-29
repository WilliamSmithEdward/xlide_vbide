/*
 * The update dialog: what the host's self-updater found, and what to do about it.
 *
 * The host owns the truth, the way it does for settings. It asks GitHub, judges the answer
 * against the build that is running, downloads and verifies the installer, and starts it; this
 * card draws the state it sends and posts the button pressed. Nothing here decides whether a
 * version is newer or whether a download is whole - a page that reasoned about that would be a
 * second updater, and the two would disagree one day.
 *
 * One card for the whole path, from "checking" to "the installer is open", so the developer who
 * pressed Install watches the same box fill in rather than a sequence of dialogs.
 */

import { localizeHostMessage } from "./hostmessagei18n.js";
import { uiT } from "./i18n.js";
import "./i18nCatalog.js";
import {
  createModalCloseButton,
  focusExistingModal,
  hasOpenModal,
  onAllModalsClosed,
  openModal,
} from "./modal.js";
import { renderReleaseNotesMarkdown } from "./releasenotes.js";
import { sf } from "./sf.js";
import {
  enqueueActiveWelcomeStep,
  isStartupWelcomeQueueActive,
  registerWelcomeQueueCancelListener,
  type StartupWelcomeStep,
  type WelcomeStepContext,
} from "./welcomequeue.js";

/** The updater's state, as the host sends it with every change. */
export interface UpdateState {
  /** idle, checking, upToDate, available, skipped, downloading, ready, launched, exited or failed. */
  phase: string;
  /** The version this build is. */
  installed: string;
  /** Loaded from somewhere other than the installer's folder, so installing registers a different copy. */
  developmentBuild: boolean;
  loadedFrom: string | null;
  /** The Office application this session is in, for the sentence that asks to close it. */
  host: string;
  feed: string;
  checkedAt: string | null;
  manual: boolean;
  version: string | null;
  tag: string | null;
  publishedAt: string | null;
  notes: string | null;
  page: string | null;
  size: number;
  received: number;
  path: string | null;
  pid: number;
  exitCode: number | null;
  failure: string | null;
  skippedVersion: string | null;
}

/** The actions the card can ask of the host. `dismiss` is for the record; the host does nothing with it. */
export type UpdateAction =
  "check" | "install" | "proceed" | "skip" | "notes" | "cancel" | "dismiss";

/** What the dialog needs of the world: a host to send a choice to. */
export interface UpdateHandlers {
  act(action: UpdateAction): void;
  openExternal?(url: string): void;
}

const IDLE: UpdateState = {
  phase: "idle",
  installed: "",
  developmentBuild: false,
  loadedFrom: null,
  host: "Office",
  feed: "",
  checkedAt: null,
  manual: false,
  version: null,
  tag: null,
  publishedAt: null,
  notes: null,
  page: null,
  size: 0,
  received: 0,
  path: null,
  pid: 0,
  exitCode: null,
  failure: null,
  skippedVersion: null,
};

let handlers: UpdateHandlers | null = null;
let state: UpdateState = IDLE;

/** Redraws the open card, when one is open. */
let redraw: (() => void) | null = null;

/** Host/UI dependencies for coordinating delayed automatic update opens without DOM coupling. */
export interface UpdateCoordinationDeps {
  getPhase(): string;
  isCardOpen(): boolean;
  isQueueActive(): boolean;
  enqueueStep(step: StartupWelcomeStep): boolean;
  hasOpenModal(): boolean;
  onAllModalsClosed(callback: () => void): () => void;
  openDialog(closed?: () => void): void;
}

export interface UpdateNotificationCoordinator {
  /** Handles an incoming `setUpdate` open request, deferring automatic startup notices cleanly. */
  onHostUpdate(
    next: Pick<UpdateState, "phase" | "manual">,
    open: boolean,
    onRedraw: () => void,
  ): void;
  /** Clears any pending deferred automatic update open and unsubscribes from modal-idle events. */
  clearDeferred(): void;
  /** True while an automatic startup update open is queued or waiting for standing modals to close. */
  hasDeferred(): boolean;
}

/**
 * Coordinates automatic startup Update Available popups with the startup welcome queue and
 * standing modals so delayed network checks never stack backdrops or drop welcome steps.
 */
export function createUpdateNotificationCoordinator(
  deps: UpdateCoordinationDeps,
): UpdateNotificationCoordinator {
  let deferredAutoOpen = false;
  let modalIdleDispose: (() => void) | null = null;

  const clearDeferred = (): void => {
    deferredAutoOpen = false;
    modalIdleDispose?.();
    modalIdleDispose = null;
  };

  const openDeferredStep = (ctx: WelcomeStepContext): void => {
    if (!deferredAutoOpen || deps.getPhase() !== "available" || deps.isCardOpen()) {
      clearDeferred();
      ctx.done();
      return;
    }
    clearDeferred();
    deps.openDialog(() => ctx.done());
  };

  const scheduleDeferredAutoOpen = (): void => {
    deferredAutoOpen = true;

    if (deps.isQueueActive()) {
      modalIdleDispose?.();
      modalIdleDispose = null;
      if (
        deps.enqueueStep({
          id: "update-available",
          counted: false,
          open: openDeferredStep,
        })
      ) {
        return;
      }
    }

    if (deps.hasOpenModal()) {
      if (!modalIdleDispose) {
        modalIdleDispose = deps.onAllModalsClosed(() => {
          if (!deferredAutoOpen) {
            clearDeferred();
            return;
          }
          if (deps.getPhase() !== "available" || deps.isCardOpen()) {
            clearDeferred();
            return;
          }
          if (deps.isQueueActive()) {
            scheduleDeferredAutoOpen();
            return;
          }
          if (deps.hasOpenModal()) {
            return;
          }
          clearDeferred();
          deps.openDialog();
        });
      }
      return;
    }

    if (deps.getPhase() === "available" && !deps.isCardOpen()) {
      clearDeferred();
      deps.openDialog();
    } else {
      clearDeferred();
    }
  };

  return {
    onHostUpdate(next, open, onRedraw): void {
      if (next.phase !== "available") {
        clearDeferred();
      }
      if (open && !deps.isCardOpen()) {
        const isAutoAvailable = !next.manual && next.phase === "available";
        if (!isAutoAvailable) {
          clearDeferred();
          deps.openDialog();
          return;
        }
        scheduleDeferredAutoOpen();
        return;
      }
      if (open && deps.isCardOpen()) {
        clearDeferred();
      }
      onRedraw();
    },
    clearDeferred,
    hasDeferred(): boolean {
      return deferredAutoOpen;
    },
  };
}

const updateCoordinator = createUpdateNotificationCoordinator({
  getPhase: () => state.phase,
  isCardOpen: () => document.getElementById("update-card") !== null,
  isQueueActive: isStartupWelcomeQueueActive,
  enqueueStep: enqueueActiveWelcomeStep,
  hasOpenModal,
  onAllModalsClosed,
  openDialog: (closed) => openUpdateDialog({}, closed),
});

registerWelcomeQueueCancelListener(() => updateCoordinator.clearDeferred());

/** Clears any pending deferred automatic startup update open (for cancellation or tests). */
export function clearDeferredAutoOpen(): void {
  updateCoordinator.clearDeferred();
}

/** True while an automatic startup update popup is waiting behind a welcome queue or modal. */
export function hasDeferredAutoOpen(): boolean {
  return updateCoordinator.hasDeferred();
}

/** Wires the one way out of this module, once, when the bridge exists. */
export function installUpdateHandlers(next: UpdateHandlers): void {
  handlers = next;
}

/**
 * Adopts the host's state. `open` is the host asking for the card: an automatic check with
 * news, any outcome of a check asked for by hand, or a failed step. A card already standing
 * redraws either way; delayed automatic startup notifications coordinate with the welcome
 * queue and any open modal instead of stacking a second backdrop.
 */
export function applyUpdateState(next: UpdateState, open: boolean): void {
  state = next;
  const helpStatus = document.getElementById("help-update-status");
  if (helpStatus) {
    helpStatus.textContent = describeUpdateState();
  }
  updateCoordinator.onHostUpdate(next, open, () => redraw?.());
}

/** One line of what the updater knows, for the About dialog's row. */
export function describeUpdateState(): string {
  switch (state.phase) {
    case "checking":
      return uiT("ui.vbide.update.statusChecking");
    case "upToDate":
      return state.version && state.version !== state.installed
        ? uiT("ui.vbide.update.statusNewer", { version: state.version })
        : uiT("ui.vbide.update.statusUpToDate");
    case "available":
      return uiT("ui.vbide.update.statusAvailable", { version: state.version ?? "" });
    case "skipped":
      return uiT("ui.vbide.update.statusSkipped", { version: state.version ?? "" });
    case "downloading":
    case "launched":
      return uiT("ui.vbide.update.statusInstalling", { version: state.version ?? "" });
    case "ready":
      return uiT("ui.vbide.update.statusReady", { version: state.version ?? "" });
    case "exited":
      return uiT("ui.vbide.update.statusExited", { version: state.version ?? "" });
    case "failed":
      return uiT("ui.vbide.update.statusFailed");
    default:
      return uiT("ui.vbide.update.statusIdle");
  }
}

/**
 * Opens the card, or focuses the one that is open. With `check`, also asks the host to look
 * now - the wrench's Check for updates - and draws the asking rather than waiting for the
 * host to say so, which it does a moment later.
 */
export function openUpdateDialog(options: { check?: boolean } = {}, closed?: () => void): void {
  updateCoordinator.clearDeferred();
  if (focusExistingModal("update-card", "#update-close")) {
    if (options.check) {
      askFor("check");
    }
    redraw?.();
    return;
  }

  const { card, dismiss } = openModal({
    backdropId: "update-backdrop",
    cardId: "update-card",
    label: uiT("ui.vbide.update.title"),
    closed: () => {
      redraw = null;
      closed?.();
    },
  });

  const head = document.createElement("div");
  head.id = "update-head";
  head.className = "modal-head";

  const title = document.createElement("div");
  title.id = "update-title";

  const close = createModalCloseButton({
    id: "update-close",
    onClose: dismiss,
  });

  head.append(title, close);

  const body = document.createElement("div");
  body.id = "update-body";

  const buttons = document.createElement("div");
  buttons.id = "update-buttons";
  buttons.className = "modal-buttons";

  card.append(head, body, buttons);

  redraw = (): void => draw(title, body, buttons, close, dismiss);

  if (options.check) {
    askFor("check");
  }

  redraw();
  (buttons.querySelector<HTMLElement>("button.primary") ?? close).focus();
}

/**
 * Presses one of the open card's buttons by its action name, through the button's own click,
 * for the api. Answers what it did; a name the card is not showing is refused with the names
 * it is.
 */
export function pressUpdateButton(action: string): { did: boolean; detail: string } {
  const card = document.getElementById("update-card");
  if (!card) {
    return { did: false, detail: "the update dialog is not open" };
  }

  const shown = [...card.querySelectorAll<HTMLButtonElement>("button[data-action]")].filter(
    (button) => !button.disabled,
  );
  const wanted = shown.find((button) => button.dataset.action === action);
  if (!wanted) {
    return {
      did: false,
      detail: `the update dialog has no '${action}' button; it shows: ${shown.map((b) => b.dataset.action).join(", ") || "none"}`,
    };
  }

  wanted.click();
  return { did: true, detail: `pressed ${action}` };
}

/** Asks the host, and draws the asking at once where the host will say the same a moment later. */
function askFor(action: UpdateAction): void {
  if (action === "check" || action === "install" || action === "skip") {
    updateCoordinator.clearDeferred();
  }
  if (action === "check") {
    state = { ...state, phase: "checking", failure: null, manual: true };
  } else if (action === "install") {
    state = { ...state, phase: "downloading", received: 0, failure: null };
  }

  handlers?.act(action);
  redraw?.();
}

const megabytes = (bytes: number): string => (bytes / 1048576).toFixed(1);

function downloadLine(): string {
  return uiT("ui.vbide.update.downloadingLine", {
    received: megabytes(state.received),
    size: megabytes(state.size),
  });
}

function draw(
  title: HTMLElement,
  body: HTMLElement,
  buttons: HTMLElement,
  close: HTMLElement,
  dismiss: () => void,
): void {
  // A DOWNLOAD'S PROGRESS MOVES THE BAR, NOT THE CARD. The host says how far it has got up
  // to five times a second, and rebuilding everything for each one made Cancel a new button
  // every 200ms: focus on it fell off, and a click whose press and release straddled a
  // rebuild was a click on nothing.
  const bar = body.querySelector<HTMLProgressElement>(".update-progress");
  const said = body.querySelector<HTMLElement>(".update-line");
  if (state.phase === "downloading" && bar && said) {
    said.textContent = downloadLine();
    bar.max = Math.max(1, state.size);
    bar.value = Math.min(state.received, Math.max(1, state.size));
    return;
  }

  const focusWasInButtons =
    document.activeElement !== null && buttons.contains(document.activeElement);
  body.replaceChildren();
  buttons.replaceChildren();

  const line = (text: string, muted = false): void => {
    const paragraph = document.createElement("p");
    paragraph.className = muted ? "update-line update-muted" : "update-line";
    paragraph.textContent = text;
    body.appendChild(paragraph);
  };

  const button = (
    label: string,
    action: UpdateAction | "close",
    primary = false,
  ): HTMLButtonElement => {
    const control = document.createElement("button");
    control.type = "button";
    control.className = primary ? "modal-button primary" : "modal-button";
    control.textContent = label;
    control.dataset.action = action;
    control.addEventListener("click", () => {
      if (action === "close") {
        dismiss();
        return;
      }

      askFor(action);
    });
    buttons.appendChild(control);
    return control;
  };

  // Loaded from the repository rather than installed: say so where Install is offered, because
  // the installer registers the copy it writes under Programs\xlide, not this one.
  const developmentNote = (): void => {
    if (state.developmentBuild) {
      line(
        uiT("ui.vbide.update.devBuildNote", {
          loadedFrom: state.loadedFrom ?? uiT("ui.vbide.update.devBuildOutside"),
        }),
        true,
      );
    }
  };

  switch (state.phase) {
    case "checking":
      title.textContent = uiT("ui.vbide.update.title");
      line(uiT("ui.vbide.update.checkingLine"));
      button(uiT("ui.vbide.tabs.menuClose"), "close");
      break;

    case "upToDate":
      title.textContent = uiT("ui.vbide.update.title");
      if (state.version && state.version !== state.installed) {
        line(
          uiT("ui.vbide.update.upToDateNewer", {
            installed: state.installed,
            version: state.version,
          }),
        );
      } else {
        line(uiT("ui.vbide.update.upToDateLatest", { installed: state.installed }));
      }
      button(uiT("ui.vbide.update.checkAgain"), "check");
      button(uiT("ui.vbide.tabs.menuClose"), "close", true);
      break;

    case "available":
    case "skipped":
      title.textContent = uiT("ui.vbide.update.availableTitle", { version: state.version ?? "" });
      line(
        state.publishedAt
          ? uiT("ui.vbide.update.haveVersionPublished", {
              installed: state.installed,
              date: state.publishedAt.slice(0, 10),
            })
          : uiT("ui.vbide.update.haveVersion", { installed: state.installed }),
      );
      if (state.phase === "skipped") {
        line(uiT("ui.vbide.update.skippedNote"), true);
      }
      if (state.notes) {
        const notes = document.createElement("div");
        notes.id = "update-notes";
        notes.dir = "auto";
        notes.dataset.sf = sf("xl-update-notes");
        notes.appendChild(
          renderReleaseNotesMarkdown(state.notes, {
            releasePageUrl: state.page,
            openReleasePage: () => askFor("notes"),
            openExternal: handlers?.openExternal,
          }),
        );
        body.appendChild(notes);
      }
      developmentNote();
      button(uiT("ui.vbide.update.installNow"), "install", true);
      button(uiT("ui.vbide.update.releaseNotes"), "notes");
      if (state.phase === "available") {
        button(uiT("ui.vbide.update.skipVersion"), "skip");
      }
      button(uiT("ui.vbide.update.notNow"), "close");
      break;

    case "downloading": {
      title.textContent = uiT("ui.vbide.update.installingTitle", { version: state.version ?? "" });
      line(downloadLine());
      const progress = document.createElement("progress");
      progress.className = "update-progress";
      progress.max = Math.max(1, state.size);
      progress.value = Math.min(state.received, Math.max(1, state.size));
      progress.setAttribute("aria-label", uiT("ui.vbide.update.downloadProgressAria"));
      body.appendChild(progress);
      button(uiT("ui.vbide.common.cancel"), "cancel");
      break;
    }

    // The question the install waits on (#262). Installing closes every Office application
    // without asking any of them to save, so this is asked here, once, and the installer asks
    // nothing more. Not now is the one focus starts on: the answer that loses nothing.
    case "ready":
      title.textContent = uiT("ui.vbide.update.readyTitle", { version: state.version ?? "" });
      line(uiT("ui.vbide.update.readyVerified"));
      line(uiT("ui.vbide.update.readyWarning", { host: state.host }));
      developmentNote();
      button(uiT("ui.vbide.update.closeAndInstall"), "proceed");
      button(uiT("ui.vbide.update.notNow"), "close", true);
      break;

    case "launched":
      title.textContent = uiT("ui.vbide.update.installingTitle", { version: state.version ?? "" });
      line(uiT("ui.vbide.update.launchedLine", { host: state.host }));
      developmentNote();
      button(uiT("ui.vbide.tabs.menuClose"), "close", true);
      break;

    case "exited":
      title.textContent = uiT("ui.vbide.update.exitedTitle", { version: state.version ?? "" });
      line(
        state.exitCode === null
          ? uiT("ui.vbide.update.exitedLine", { host: state.host })
          : uiT("ui.vbide.update.exitedLineWithCode", {
              host: state.host,
              exitCode: state.exitCode,
            }),
      );
      if (state.path) {
        const path = document.createElement("p");
        path.className = "update-line update-path";
        path.textContent = uiT("ui.vbide.update.verifiedInstallerPath", { path: state.path });
        body.appendChild(path);
      }
      button(uiT("ui.vbide.update.tryAgain"), "install", true);
      button(uiT("ui.vbide.tabs.menuClose"), "close");
      break;

    case "failed":
      title.textContent = uiT("ui.vbide.update.title");
      line(
        state.failure
          ? localizeHostMessage(state.failure, uiT)
          : uiT("ui.vbide.update.failedFallback"),
      );
      if (state.version) {
        line(
          uiT("ui.vbide.update.failedAvailable", {
            version: state.version,
            installed: state.installed,
          }),
          true,
        );
        button(uiT("ui.vbide.update.tryAgain"), "install", true);
      } else {
        button(uiT("ui.vbide.update.tryAgain"), "check", true);
      }
      button(uiT("ui.vbide.tabs.menuClose"), "close");
      break;

    default:
      title.textContent = uiT("ui.vbide.update.title");
      line(uiT("ui.vbide.update.idleLine", { installed: state.installed }));
      button(uiT("ui.vbide.update.checkNow"), "check", true);
      button(uiT("ui.vbide.tabs.menuClose"), "close");
      break;
  }

  if (focusWasInButtons || state.phase === "ready" || state.phase === "available") {
    (
      buttons.querySelector<HTMLElement>("button.primary") ??
      buttons.querySelector<HTMLElement>("button") ??
      close
    ).focus();
  }
}
