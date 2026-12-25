import { showContextMenu } from "../contextmenu.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { isImeComposing, uiT } from "../i18n.js";
import { shortenPath } from "../pathlabel.js";
import {
  NEW_BRANCH,
  scmStatusWord,
  whenOf,
  type ScmCommit,
  type ScmCommitFile,
  type ScmOutsideRow,
  type ScmRow,
  type ScmStatus,
  type Showing,
} from "./model.js";

export function renderEmptyList(
  busy: boolean,
  asked: boolean,
  noticeText: string,
  onRun: () => void,
): HTMLElement {
  const empty = document.createElement("div");
  empty.className = "scm-empty";
  if (busy) {
    empty.textContent = uiT("ui.vbide.scm.readingRepository");
  } else if (asked) {
    // The read came back with no status - a refusal, or a host that did not answer in time.
    // Its words are in the notice; the way on is to ask again, and it is offered here rather
    // than left to a "Reading..." that nothing will ever finish.
    const said = document.createElement("span");
    said.textContent = noticeText || uiT("ui.vbide.scm.repositoryReadFailed");
    const retry = document.createElement("button");
    retry.type = "button";
    retry.className = "panel-empty-act";
    retry.textContent = uiT("ui.vbide.scm.retry");
    retry.addEventListener("click", onRun);
    empty.append(said, " ", retry);
  } else {
    // A pane restored open by the saved layout is shown without shown() firing, and a read
    // that runs git is not something to start on a hunch: it says how to ask.
    const said = document.createElement("span");
    said.textContent = uiT("ui.vbide.scm.repositoryNotReadYet");
    const read = document.createElement("button");
    read.type = "button";
    read.className = "panel-empty-act";
    read.textContent = uiT("ui.vbide.scm.readItNow");
    read.addEventListener("click", onRun);
    empty.append(said, " ", read);
  }
  return empty;
}

export function renderBranches(branchSelect: HTMLSelectElement, state: ScmStatus | null): void {
  const branches = state?.state === "ready" ? state.branches : [];
  const current = state?.branch ?? "";
  const signature = JSON.stringify([
    branches.map((one) => `${one.remote}/${one.name}/${one.upstream ?? ""}`),
    current,
  ]);
  if (branchSelect.dataset.signature !== signature) {
    branchSelect.dataset.signature = signature;
    branchSelect.replaceChildren();
    for (const one of branches.filter((one) => one.remote === "")) {
      const option = document.createElement("option");
      option.value = one.name;
      option.textContent = one.upstream ? `${one.name} (${one.upstream})` : one.name;
      branchSelect.appendChild(option);
    }

    // A detached head is not a branch; it is shown as its own entry so the select says the
    // truth rather than the first branch. An unborn branch has no ref yet and is shown the
    // same way.
    if (current && !branches.some((one) => one.remote === "" && one.name === current)) {
      const option = document.createElement("option");
      option.value = current;
      option.textContent = current;
      branchSelect.appendChild(option);
    }

    // The branches only a remote has, as of the last fetch. Picking one checks it out as a
    // local branch of the same name tracking it - what git's own checkout of a bare name does
    // when one remote has it - said with the remote in front here, so two remotes holding the
    // name cannot make it ambiguous.
    const remotes = branches.filter((one) => one.remote !== "");
    if (remotes.length > 0) {
      const group = document.createElement("optgroup");
      group.label = uiT("ui.vbide.scm.remoteGroup");
      for (const one of remotes) {
        const option = document.createElement("option");
        option.value = `${one.remote}/${one.name}`;
        option.textContent = `${one.remote}/${one.name}`;
        group.appendChild(option);
      }
      branchSelect.appendChild(group);
    }

    // How a branch is made: the last entry, which asks for a name rather than being one.
    const fresh = document.createElement("option");
    fresh.value = NEW_BRANCH;
    fresh.textContent = uiT("ui.vbide.scm.newBranchOption");
    branchSelect.appendChild(fresh);
  }

  // ALWAYS, not only on a rebuild: a refused checkout leaves the options as they were and the
  // select showing the branch that was picked, which is exactly the one that is not current.
  branchSelect.value = current;
  branchSelect.title = !current
    ? ""
    : state && state.upstream
      ? state.upstreamGone
        ? uiT("ui.vbide.scm.branchSelectTitleUpstreamGone", {
            branch: current,
            upstream: state.upstream,
          })
        : uiT("ui.vbide.scm.branchSelectTitleTracking", {
            branch: current,
            ahead: state.ahead,
            behind: state.behind,
            upstream: state.upstream,
          })
      : uiT("ui.vbide.scm.branchSelectTitle", { branch: current });
}

export function renderSection(
  name: string,
  count: number,
  hint: string,
  toggleAction?: { allSelected: boolean; onToggle: () => void },
  sectionKey?: string,
): HTMLElement {
  const head = document.createElement("div");
  head.className = "scm-section";
  head.dataset.section = sectionKey ?? name.toLowerCase();
  if (hint) {
    head.title = hint;
  }

  const label = document.createElement("span");
  label.textContent = name;
  const number = document.createElement("span");
  number.className = "scm-section-count";
  number.textContent = String(count);
  head.append(label, number);

  if (toggleAction) {
    const toggle = document.createElement("button");
    toggle.id = "scm-changes-toggle";
    toggle.type = "button";
    toggle.className = "scm-section-act";
    toggle.textContent = toggleAction.allSelected
      ? uiT("ui.vbide.scm.selectNone")
      : uiT("ui.vbide.scm.selectAll");
    toggle.title = toggleAction.allSelected
      ? uiT("ui.vbide.scm.uncheckAllTitle")
      : uiT("ui.vbide.scm.checkAllTitle");
    toggle.addEventListener("click", (event) => {
      event.stopPropagation();
      toggleAction.onToggle();
    });
    head.appendChild(toggle);
  }

  return head;
}

export interface RenderRowOptions {
  showing: Showing | null;
  unticked: ReadonlySet<string>;
  listRoot: HTMLElement;
  onToggleTick: (module: string, checked: boolean) => void;
  onOpenRow: (module: string) => void;
}

export function renderRow(row: ScmRow, opts: RenderRowOptions): HTMLElement {
  const entry = document.createElement("div");
  entry.className = "scm-entry";
  entry.dataset.module = row.module;
  entry.setAttribute("role", "listitem");
  if (
    opts.showing?.kind === "row" &&
    opts.showing.module.toLowerCase() === row.module.toLowerCase()
  ) {
    entry.classList.add("scm-entry-showing");
  }

  const tick = document.createElement("input");
  tick.type = "checkbox";
  tick.className = "scm-tick";
  tick.checked = !opts.unticked.has(row.module.toLowerCase());
  tick.setAttribute("aria-label", uiT("ui.vbide.scm.commitModuleAria", { module: row.module }));
  tick.addEventListener("click", (event) => event.stopPropagation());
  tick.addEventListener("change", () => {
    opts.onToggleTick(row.module, tick.checked);
  });

  const name = document.createElement("span");
  name.className = "scm-module";
  name.textContent = row.module;

  const status = document.createElement("span");
  status.className = `scm-status scm-status-${row.status}`;
  status.textContent = row.from
    ? uiT("ui.vbide.scm.renamedFrom", { from: row.from })
    : scmStatusWord(row.status);

  entry.append(tick, name, status);
  entry.title = uiT("ui.vbide.scm.rowTitle", {
    module: row.module,
    kind: row.kind,
    file: row.file,
  });
  entry.addEventListener("click", () => opts.onOpenRow(row.module));

  // Reachable and openable by key, as a commit's files below already are (they are buttons;
  // this row holds a checkbox, which a button cannot). Space is the tick's own key, so only
  // Enter opens, and only from the row itself.
  entry.tabIndex = 0;
  entry.addEventListener("keydown", (event) => {
    if (event.key === "Enter" && event.target === entry) {
      event.preventDefault();
      opts.onOpenRow(row.module);
      return;
    }
    if (event.key === " " && event.target === entry) {
      event.preventDefault();
      tick.checked = !tick.checked;
      tick.dispatchEvent(new Event("change"));
      return;
    }
    if (
      event.key === "ArrowDown" ||
      event.key === "ArrowUp" ||
      event.key === "Home" ||
      event.key === "End"
    ) {
      const rows = [...opts.listRoot.querySelectorAll<HTMLElement>('.scm-entry[tabindex="0"]')];
      const idx = rows.indexOf(entry);
      if (idx >= 0 && rows.length > 0) {
        event.preventDefault();
        const next =
          event.key === "Home"
            ? rows[0]
            : event.key === "End"
              ? rows[rows.length - 1]
              : event.key === "ArrowDown"
                ? rows[Math.min(rows.length - 1, idx + 1)]
                : rows[Math.max(0, idx - 1)];
        next?.focus();
      }
    }
  });
  return entry;
}

export function renderOutsideRow(row: ScmOutsideRow): HTMLElement {
  const entry = document.createElement("div");
  entry.className = "scm-entry scm-entry-still";
  entry.dataset.module = row.module;
  entry.dataset.outside = "true";
  entry.setAttribute("role", "listitem");

  const name = document.createElement("span");
  name.className = "scm-module";
  name.textContent = row.module;

  const status = document.createElement("span");
  status.className = `scm-status scm-status-${row.status}`;
  const statusLabel = scmStatusWord(row.status);
  status.textContent = statusLabel;

  entry.append(name, status);
  entry.title = `${row.file}: ${statusLabel}`;
  return entry;
}

export interface RenderCommitOptions {
  state: ScmStatus | null;
  busy: boolean;
  opened: ReadonlySet<string>;
  showing: Showing | null;
  onToggleOpen: (short: string) => void;
  onUndo: () => void;
  onOpenFile: (commit: ScmCommit, module: string) => void;
}

export function renderCommit(commit: ScmCommit, opts: RenderCommitOptions): HTMLElement {
  const box = document.createElement("div");
  box.className = "scm-commit";
  box.dataset.short = commit.short;
  const open = opts.opened.has(commit.short);
  if (open) {
    box.classList.add("scm-commit-open");
  }

  const head = document.createElement("button");
  head.type = "button";
  head.className = "scm-commit-head";
  head.setAttribute("aria-expanded", open ? "true" : "false");

  const short = document.createElement("span");
  short.className = "scm-short";
  short.textContent = commit.short;

  const subject = document.createElement("span");
  subject.className = "scm-subject";
  subject.textContent = commit.subject;

  const author = document.createElement("span");
  author.className = "scm-author";
  author.textContent = commit.author;

  const clock = document.createElement("span");
  clock.className = "scm-when";
  clock.textContent = whenOf(commit.when);

  head.append(short, subject, author, clock);
  head.title = [
    commit.hash,
    `${commit.author} <${commit.email}>`,
    commit.when,
    "",
    commit.subject,
    commit.body,
  ]
    .filter((line, index) => index < 4 || line.length > 0)
    .join("\n")
    .trimEnd();
  head.addEventListener("click", () => opts.onToggleOpen(commit.short));
  head.addEventListener("contextmenu", (event) => {
    event.preventDefault();
    const fullMessage = commit.body ? `${commit.subject}\n\n${commit.body}` : commit.subject;
    showContextMenu(event.clientX, event.clientY, [
      {
        label: uiT("ui.vbide.scm.copyCommitHash"),
        run: () => {
          void navigator.clipboard?.writeText(commit.hash).catch(() => {});
        },
      },
      {
        label: uiT("ui.vbide.scm.copyShortHash"),
        run: () => {
          void navigator.clipboard?.writeText(commit.short).catch(() => {});
        },
      },
      {
        label: uiT("ui.vbide.scm.copyCommitMessage"),
        run: () => {
          void navigator.clipboard?.writeText(fullMessage).catch(() => {});
        },
      },
    ]);
  });

  const top = document.createElement("div");
  top.className = "scm-commit-top";
  top.appendChild(head);

  // The branch head's row carries Undo, the pane's amend: the head goes back one commit, its
  // changes return to the rows and its message to the box, and nothing is deleted. Only on the
  // commit that IS the head, and greyed with the reason when this pane cannot undo it - a first
  // commit, a merge, a commit the upstream already holds.
  const state = opts.state;
  if (state && state.head !== "" && commit.hash === state.head) {
    const undo = document.createElement("button");
    undo.type = "button";
    undo.id = "scm-undo";
    undo.className = "scm-undo";
    undo.textContent = uiT("ui.vbide.scm.undo");
    undo.disabled = opts.busy || state.undoBlocked !== "";
    undo.title =
      state.undoBlocked !== ""
        ? uiT("ui.vbide.scm.cannotUndoTitle", {
            reason: localizeHostMessage(state.undoBlocked, uiT),
          })
        : uiT("ui.vbide.scm.undoTitle");
    undo.addEventListener("click", (event) => {
      event.stopPropagation();
      opts.onUndo();
    });
    top.appendChild(undo);
  }

  box.appendChild(top);

  if (open) {
    if (commit.files.length === 0) {
      const none = document.createElement("div");
      none.className = "scm-empty scm-commit-file";
      none.textContent = uiT("ui.vbide.scm.noModuleFilesInCommit");
      box.appendChild(none);
    }
    for (const file of commit.files) {
      box.appendChild(renderCommitFile(commit, file, opts.showing, opts.onOpenFile));
    }
  }

  return box;
}

function renderCommitFile(
  commit: ScmCommit,
  file: ScmCommitFile,
  showing: Showing | null,
  onOpenFile: (commit: ScmCommit, module: string) => void,
): HTMLElement {
  const entry = document.createElement("button");
  entry.type = "button";
  entry.className = "scm-entry scm-commit-file";
  entry.dataset.module = file.module;
  entry.dataset.short = commit.short;
  if (
    showing?.kind === "file" &&
    showing.short === commit.short &&
    showing.module.toLowerCase() === file.module.toLowerCase()
  ) {
    entry.classList.add("scm-entry-showing");
  }

  const name = document.createElement("span");
  name.className = "scm-module";
  name.textContent = file.module || file.file;

  const status = document.createElement("span");
  status.className = `scm-status scm-status-${file.status}`;
  status.textContent = scmStatusWord(file.status);

  entry.append(name, status);
  entry.title = uiT("ui.vbide.scm.commitFileTitle", {
    file: file.file,
    short: commit.short,
  });
  entry.addEventListener("click", () => onOpenFile(commit, file.module || file.file));
  return entry;
}

export interface RenderRemoteOptions {
  busy: boolean;
  remoteEditing: boolean;
  onStartEdit: () => void;
  onCancelEdit: () => void;
  onSubmitUrl: (url: string) => void;
  onNotice: (text: string, error: boolean) => void;
}

/**
 * The remote line of the ready state: the URL pushes go to, or the input that attaches one.
 * One verb behind both, so Change shows the same input filled in and Save re-points it.
 */
export function renderRemote(state: ScmStatus, opts: RenderRemoteOptions): HTMLElement {
  const box = document.createElement("div");
  box.className = "scm-state scm-remote";
  const acts = document.createElement("div");
  acts.className = "scm-state-acts";

  const button = (id: string, label: string, run: () => void): HTMLButtonElement => {
    const made = document.createElement("button");
    made.type = "button";
    made.id = id;
    made.className = "panel-empty-act";
    made.textContent = label;
    made.disabled = opts.busy;
    made.addEventListener("click", run);
    return made;
  };

  const attached = state.remoteUrl !== "";
  if (attached && !opts.remoteEditing) {
    const said = document.createElement("div");
    said.className = "scm-state-text";
    said.textContent = `${state.remote}: ${state.remoteUrl}`;
    acts.appendChild(
      button("scm-remote-change", uiT("ui.vbide.scm.remoteChange"), opts.onStartEdit),
    );
    box.append(said, acts);
    return box;
  }

  const text = document.createElement("div");
  text.className = "scm-state-text";
  text.textContent = attached
    ? uiT("ui.vbide.scm.repointRemote", { remote: state.remote })
    : uiT("ui.vbide.scm.noRemoteHint");
  const input = document.createElement("input");
  input.id = "scm-remote-url";
  input.type = "url";
  input.placeholder = "https://github.com/you/book.git";
  input.value = state.remoteUrl;
  const label = document.createElement("label");
  label.append(uiT("ui.vbide.scm.remoteUrlLabel"), input);

  const attach = button(
    "scm-remote-attach",
    attached ? uiT("ui.vbide.scm.save") : uiT("ui.vbide.scm.addRemote"),
    () => {
      const url = input.value.trim();
      if (!url) {
        opts.onNotice(uiT("ui.vbide.scm.remoteNeedsUrl"), true);
        return;
      }
      opts.onSubmitUrl(url);
    },
  );
  input.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Enter") {
      event.preventDefault();
      attach.click();
    }
  });
  acts.appendChild(attach);
  if (attached) {
    acts.appendChild(button("scm-remote-cancel", uiT("ui.vbide.common.cancel"), opts.onCancelEdit));
  }

  box.append(text, label, acts);
  return box;
}

export interface RenderStateOptions {
  busy: boolean;
  onRun: (args: Record<string, string>) => void;
  onNotice: (text: string, error: boolean) => void;
}

/**
 * The empty states: each says where the pane stands and offers the one control that moves it
 * on, in the words docs/source-control.md gives them.
 */
export function renderState(state: ScmStatus, opts: RenderStateOptions): HTMLElement {
  const box = document.createElement("div");
  box.className = "scm-state";
  box.dataset.state = state.state;

  const text = document.createElement("div");
  text.className = "scm-state-text";
  const acts = document.createElement("div");
  acts.className = "scm-state-acts";

  const button = (id: string, label: string, run: () => void): HTMLButtonElement => {
    const made = document.createElement("button");
    made.type = "button";
    made.id = id;
    made.className = "panel-empty-act";
    made.textContent = label;
    made.disabled = opts.busy;
    made.addEventListener("click", run);
    return made;
  };

  switch (state.state) {
    case "noGit":
      text.textContent = uiT("ui.vbide.scm.stateNoGit");
      break;
    case "noProject":
      text.textContent = uiT("ui.vbide.scm.stateNoProject");
      break;
    case "unsaved":
      text.textContent = uiT("ui.vbide.scm.stateUnsaved");
      break;
    case "noFolder": {
      text.textContent = uiT("ui.vbide.scm.stateNoFolder");
      acts.appendChild(
        button("scm-browse", uiT("ui.vbide.scm.chooseFolder"), () =>
          opts.onRun({ action: "browse" }),
        ),
      );
      const offered = state.suggestedFolder || state.folder;
      if (offered) {
        // THE DRIVE AND THE FOLDER'S OWN NAME, the middle given way: the whole path stretched the
        // button across the pane (the owner's screenshot, 2026-09-10). The tooltip keeps the
        // path whole, and so does the click - only what is drawn is shortened.
        const use = button(
          "scm-use-folder",
          uiT("ui.vbide.scm.useFolder", { folder: shortenPath(offered) }),
          () => opts.onRun({ action: "settings", folder: offered }),
        );
        use.title = offered;
        acts.appendChild(use);
      }
      break;
    }
    case "noRepository": {
      text.textContent = uiT("ui.vbide.scm.stateNoRepository", { folder: state.folder ?? "" });
      const init = button("scm-init", uiT("ui.vbide.scm.initialize"), () =>
        opts.onRun({ action: "init" }),
      );
      init.title = uiT("ui.vbide.scm.initializeTitle");
      acts.appendChild(init);
      break;
    }
    case "noIdentity": {
      text.textContent = uiT("ui.vbide.scm.stateNoIdentity");
      const name = document.createElement("input");
      name.id = "scm-identity-name";
      name.type = "text";
      name.autocomplete = "name";
      name.value = state.identity?.name ?? "";
      const nameLabel = document.createElement("label");
      nameLabel.append(uiT("ui.vbide.scm.identityNameLabel"), name);
      const email = document.createElement("input");
      email.id = "scm-identity-email";
      email.type = "email";
      email.autocomplete = "email";
      email.value = state.identity?.email ?? "";
      const emailLabel = document.createElement("label");
      emailLabel.append(uiT("ui.vbide.scm.identityEmailLabel"), email);
      box.append(nameLabel, emailLabel);
      const submitIdentity = (): void => {
        const askedName = name.value.trim();
        const askedEmail = email.value.trim();
        if (!askedName || !askedEmail) {
          opts.onNotice(uiT("ui.vbide.scm.identityRequired"), true);
          return;
        }
        opts.onRun({ action: "identity", name: askedName, email: askedEmail });
      };
      name.addEventListener("keydown", (event) => {
        if (isImeComposing(event)) {
          return;
        }
        if (event.key === "Enter") {
          event.preventDefault();
          if (!email.value.trim()) {
            email.focus();
          } else {
            submitIdentity();
          }
        }
      });
      email.addEventListener("keydown", (event) => {
        if (isImeComposing(event)) {
          return;
        }
        if (event.key === "Enter") {
          event.preventDefault();
          submitIdentity();
        }
      });
      acts.appendChild(button("scm-identity-save", uiT("ui.vbide.scm.save"), submitIdentity));
      break;
    }
    case "conflicted": {
      text.textContent = uiT("ui.vbide.scm.stateConflicted");
      for (const file of state.conflicts) {
        const line = document.createElement("div");
        line.className = "scm-conflict";
        line.textContent = file;
        box.appendChild(line);
      }
      acts.appendChild(
        button("scm-abort", uiT("ui.vbide.scm.abort"), () => opts.onRun({ action: "abort" })),
      );
      break;
    }
    default:
      text.textContent = state.detail
        ? localizeHostMessage(state.detail, uiT)
        : uiT("ui.vbide.scm.stateUnknown", { state: state.state });
      break;
  }

  box.prepend(text);
  // Built-in empty states already explain themselves via localized `text` above; suppress the
  // host's default boilerplate or internal "read" detail so localized and raw English sentences
  // never appear back-to-back (#535).
  const rawDetail = state.detail?.trim() ?? "";
  const isKnownState =
    state.state === "noGit" ||
    state.state === "noProject" ||
    state.state === "unsaved" ||
    state.state === "noFolder" ||
    state.state === "noRepository" ||
    state.state === "noIdentity" ||
    state.state === "conflicted";
  if (isKnownState && rawDetail.length > 0 && rawDetail.toLowerCase() !== "read") {
    const localizedDetail = localizeHostMessage(rawDetail, uiT).trim();
    const primaryText = (text.textContent ?? "").trim();
    const isBoilerplateNoRepository =
      state.state === "noRepository" &&
      rawDetail === "This folder is not a git repository yet. Initialize makes it one.";
    if (
      localizedDetail.length > 0 &&
      localizedDetail !== primaryText &&
      !isBoilerplateNoRepository
    ) {
      const detail = document.createElement("div");
      detail.className = "scm-state-detail";
      detail.textContent = localizedDetail;
      box.appendChild(detail);
    }
  }
  if (acts.childElementCount > 0) {
    box.appendChild(acts);
  }
  return box;
}
