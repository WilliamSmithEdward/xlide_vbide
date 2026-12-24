import {
  NEW_BRANCH,
  type ScmCommit,
  type ScmPaneProbe,
  type ScmStatus,
  type Showing,
} from "./model.js";

export interface ScmProbeHost {
  list: HTMLElement;
  diff: HTMLElement;
  notice: HTMLElement;
  message: HTMLTextAreaElement;
  refresh: HTMLButtonElement;
  commit: HTMLButtonElement;
  exportButton: HTMLButtonElement;
  importButton: HTMLButtonElement;
  fetch: HTMLButtonElement;
  pull: HTMLButtonElement;
  push: HTMLButtonElement;
  blameButton: HTMLButtonElement;
  branch: HTMLSelectElement;
  file: HTMLSelectElement;
  body: HTMLElement;
  getState(): ScmStatus | null;
  getCommits(): readonly ScmCommit[];
  getShowing(): Showing | null;
  getOpened(): ReadonlySet<string>;
  tickedModules(): string[];
  isBusy(): boolean;
  isBehind(): boolean;
  isBlameOn(): boolean;
  enableRemoteEditing(): void;
  resizeList(width: number): void;
}

/** The pane as the dev surface reads and drives it. */
export function createScmPaneProbe(host: ScmProbeHost): ScmPaneProbe {
  const press = (button: HTMLButtonElement | null): boolean => {
    if (!button || button.disabled) {
      return false;
    }

    button.click();
    return true;
  };

  return {
    state: () => {
      const state = host.getState();
      const showing = host.getShowing();
      const opened = host.getOpened();
      return {
        project: state?.project ?? "",
        state: state?.state ?? "",
        detail: host.notice.textContent ?? "",
        folder: state?.folder ?? "",
        repository: state?.repository ?? "",
        branch: state?.branch ?? "",
        upstream: state?.upstream
          ? { name: state.upstream, ahead: state.ahead, behind: state.behind }
          : null,
        branches: (state?.branches ?? []).map((one) =>
          one.remote ? `${one.remote}/${one.name}` : one.name,
        ),
        head: state?.head ?? "",
        undoable: (() => {
          const undo = host.list.querySelector<HTMLButtonElement>("#scm-undo");
          return undo !== null && !undo.disabled;
        })(),
        undoBlocked: state?.undoBlocked ?? "",
        dirty: state?.dirty ?? false,
        files: [...host.file.options].map((one) => one.value),
        rows: (state?.rows ?? []).map((row) => ({ ...row })),
        ticked: host.tickedModules(),
        outside: (state?.outside ?? []).map((row) => ({ ...row })),
        commits: host.getCommits().map((commit) => ({
          hash: commit.hash,
          short: commit.short,
          author: commit.author,
          when: commit.when,
          subject: commit.subject,
          files: commit.files.map((file) => ({ ...file })),
          open: opened.has(commit.short),
        })),
        conflicts: [...(state?.conflicts ?? [])],
        lastCommit: state?.lastCommit?.short ?? null,
        suggestedMessage: state?.suggestedMessage ?? "",
        showing:
          showing === null
            ? null
            : showing.kind === "row"
              ? showing.module
              : `${showing.module}@${showing.short}`,
        message: host.message.value,
        busy: host.isBusy(),
        behind: host.isBehind(),
        blameOn: host.isBlameOn(),
        remote: state?.remote ?? "",
        remoteUrl: state?.remoteUrl ?? "",
        listWidth: Math.round(host.list.getBoundingClientRect().width),
      };
    },
    press: (control) => {
      switch (control) {
        case "refresh":
          return press(host.refresh);
        case "commit":
          return press(host.commit);
        case "undo":
          return press(host.list.querySelector<HTMLButtonElement>("#scm-undo"));
        case "export":
          return press(host.exportButton);
        case "import":
          return press(host.importButton);
        case "fetch":
          return press(host.fetch);
        case "pull":
          return press(host.pull);
        case "push":
          return press(host.push);
        case "blame":
          return press(host.blameButton);
        case "init":
          return press(host.list.querySelector<HTMLButtonElement>("#scm-init"));
        case "abort":
          return press(host.list.querySelector<HTMLButtonElement>("#scm-abort"));
        case "browse":
          return press(host.list.querySelector<HTMLButtonElement>("#scm-browse"));
        case "use":
          return press(host.list.querySelector<HTMLButtonElement>("#scm-use-folder"));
        case "identity":
          return press(host.list.querySelector<HTMLButtonElement>("#scm-identity-save"));
        case "remote":
          return press(host.list.querySelector<HTMLButtonElement>("#scm-remote-attach"));
        case "open":
          return press(host.diff.querySelector<HTMLButtonElement>("#scm-open-version"));
        case "restore": {
          // The real gesture: the head's button, then the confirm the card raises.
          if (!press(host.diff.querySelector<HTMLButtonElement>("#scm-restore"))) {
            return false;
          }
          return press(document.querySelector<HTMLButtonElement>("#scm-restore-confirm"));
        }
        default:
          return false;
      }
    },
    chooseFile: (name) => {
      const option = [...host.file.options].find(
        (one) => one.value.toLowerCase() === name.toLowerCase(),
      );
      if (!option) {
        return false;
      }

      host.file.value = option.value;
      host.file.dispatchEvent(new Event("change"));
      return true;
    },
    tick: (module, on) => {
      const box = host.list.querySelector<HTMLInputElement>(
        `.scm-entry[data-module="${CSS.escape(module)}"] > .scm-tick`,
      );
      if (!box) {
        return false;
      }

      if (box.checked !== on) {
        box.checked = on;
        box.dispatchEvent(new Event("change"));
      }
      return true;
    },
    setMessage: (text) => {
      if (host.message.hidden) {
        return false;
      }

      host.message.value = text;
      host.message.dispatchEvent(new Event("input"));
      return true;
    },
    show: (module) => {
      const row = host.list.querySelector<HTMLElement>(
        `.scm-entry[data-module="${CSS.escape(module)}"]:not([data-outside])`,
      );
      if (!row || row.classList.contains("scm-commit-file")) {
        return false;
      }

      row.click();
      return true;
    },
    openCommit: (short) => {
      const head = host.list.querySelector<HTMLButtonElement>(
        `.scm-commit[data-short="${CSS.escape(short)}"] > .scm-commit-top > .scm-commit-head`,
      );
      head?.click();
      return head !== null;
    },
    showFile: (short, module) => {
      const file = host.list.querySelector<HTMLButtonElement>(
        `.scm-commit-file[data-short="${CSS.escape(short)}"][data-module="${CSS.escape(module)}"]`,
      );
      file?.click();
      return file !== null;
    },
    chooseBranch: (name) => {
      const option = [...host.branch.options].find((one) => one.value === name);
      if (!option || host.branch.disabled || host.branch.hidden) {
        return false;
      }

      host.branch.value = option.value;
      host.branch.dispatchEvent(new Event("change"));
      return true;
    },
    createBranch: (name) => {
      if (host.branch.disabled || host.branch.hidden) {
        return false;
      }

      // The real gesture: the select's last entry, then the card it raises.
      host.branch.value = NEW_BRANCH;
      host.branch.dispatchEvent(new Event("change"));
      const input = document.querySelector<HTMLInputElement>("#scm-branch-name");
      const create = document.querySelector<HTMLButtonElement>("#scm-branch-create");
      if (!input || !create) {
        return false;
      }

      input.value = name;
      create.click();
      return true;
    },
    setIdentity: (name, email) => {
      const nameBox = host.list.querySelector<HTMLInputElement>("#scm-identity-name");
      const emailBox = host.list.querySelector<HTMLInputElement>("#scm-identity-email");
      if (!nameBox || !emailBox) {
        return false;
      }

      nameBox.value = name;
      emailBox.value = email;
      return true;
    },
    setRemoteUrl: (url) => {
      let box = host.list.querySelector<HTMLInputElement>("#scm-remote-url");
      if (!box && host.getState()?.state === "ready" && !host.isBusy()) {
        // An attached remote folds the input behind Change; typing is the gesture that unfolds it.
        host.enableRemoteEditing();
        box = host.list.querySelector<HTMLInputElement>("#scm-remote-url");
      }
      if (!box) {
        return false;
      }

      box.value = url;
      return true;
    },
    resizeList: (width) => {
      if (!Number.isFinite(width) || host.body.clientWidth <= 0) {
        return false;
      }

      host.resizeList(width);
      return true;
    },
  };
}
