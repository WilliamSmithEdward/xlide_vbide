import { formatLocaleDate, formatLocaleTime, uiT } from "../i18n.js";

/** One module live against the branch head, as the host reports it. */
export interface ScmRow {
  module: string;
  kind: string;
  file: string;
  status: string;
  from: string | null;
}

/** One module whose file in the folder differs from the live text. */
export interface ScmOutsideRow {
  module: string;
  kind: string;
  file: string;
  status: string;
}

export interface ScmBranch {
  /** The branch's own name; for a remote's branch, without the remote in front. */
  name: string;
  current: boolean;
  upstream: string | null;
  /** Empty for a local branch; the remote's name for a branch only that remote has. */
  remote: string;
}

export interface ScmCommitFile {
  module: string;
  file: string;
  status: string;
}

export interface ScmCommit {
  hash: string;
  short: string;
  author: string;
  email: string;
  when: string;
  subject: string;
  body: string;
  files: ScmCommitFile[];
}

/** The status reply, which every action's reply embeds as `status`. */
export interface ScmStatus {
  detail: string;
  project: string;
  projectId: string;
  state: string;
  folder: string;
  repository: string;
  gitVersion: string;
  branch: string;
  /** The commit the branch is at, in full; empty on an unborn branch. */
  head: string;
  upstream: string;
  /** The remote pushes go to - origin, else the only one - and its URL; empty with none. */
  remote: string;
  remoteUrl: string;
  ahead: number;
  behind: number;
  /** The upstream is set but its remote branch is gone, so the counts mean nothing. */
  upstreamGone: boolean;
  dirty: boolean;
  identity: { name: string; email: string } | null;
  rows: ScmRow[];
  outside: ScmOutsideRow[];
  branches: ScmBranch[];
  conflicts: string[];
  lastCommit: { hash: string; short: string; author: string; when: string; subject: string } | null;
  /** Empty when the branch head can be undone from here; else why it cannot. */
  undoBlocked: string;
  suggestedMessage: string;
  covers: string;
  /** A folder the host offers when none is remembered: the sync folder, or one beside the
   * project. Read from `suggestedFolder`, then `syncFolder`, then `folder`. */
  suggestedFolder: string;
}

/** How the pane reaches the host: the route's arguments, and the body an action may want. */
export type ScmRequest = (
  args: Record<string, string>,
  body?: string,
) => Promise<Record<string, unknown>>;

/** The editor's blame layer, as the pane's Blame button presses it for the active module. */
export interface BlameControl {
  /** Toggles blame on the active module; false when no module is on screen. */
  toggle(): boolean;
  /** Whether blame is on for the active module. */
  on(): boolean;
}

/** What the pane can be driven and read through, for the dev surface. */
export interface ScmPaneProbe {
  state(): {
    project: string;
    state: string;
    detail: string;
    folder: string;
    repository: string;
    branch: string;
    upstream: { name: string; ahead: number; behind: number } | null;
    /** As the select names them: a remote's branch with the remote in front. */
    branches: string[];
    head: string;
    /** Whether the head commit's Undo is on screen and enabled; `undoBlocked` says why not. */
    undoable: boolean;
    undoBlocked: string;
    dirty: boolean;
    files: string[];
    rows: ScmRow[];
    ticked: string[];
    outside: ScmOutsideRow[];
    commits: {
      hash: string;
      short: string;
      author: string;
      when: string;
      subject: string;
      files: ScmCommitFile[];
      open: boolean;
    }[];
    conflicts: string[];
    lastCommit: string | null;
    suggestedMessage: string;
    showing: string | null;
    message: string;
    busy: boolean;
    /** Whether the host has seen the folder or repository move since these rows were read. */
    behind: boolean;
    blameOn: boolean;
    remote: string;
    remoteUrl: string;
    /** The rows' width in pixels, as the divider leaves it. */
    listWidth: number;
  };
  /** Types a URL into the remote line's input, unfolding it first when a remote is attached. */
  setRemoteUrl(url: string): boolean;
  /**
   * Puts the divider where a drag to that width would leave it, floor and ceiling applied.
   * False for a width that is not a number, or while the pane has no width to measure against.
   */
  resizeList(width: number): boolean;
  /**
   * Presses a named control: refresh, commit, undo, export, import, fetch, pull, push, blame,
   * init, abort, browse, use, identity, open, restore. False when it is not on screen or is
   * disabled in this state.
   */
  press(control: string): boolean;
  /**
   * Makes a branch the way the select does: its "New branch..." entry, then the card's name
   * input and Create. False when the select is not usable in this state.
   */
  createBranch(name: string): boolean;
  /** Points the pane at another open file, through the select's own change event. */
  chooseFile(name: string): boolean;
  /** Ticks or unticks a Changes row, through its checkbox's own change event. */
  tick(module: string, on: boolean): boolean;
  /** Types the commit message, through the textarea's own input event. */
  setMessage(text: string): boolean;
  /** Opens a Changes row's comparison, as clicking it does. */
  show(module: string): boolean;
  /** Opens or closes a commit in the history, as clicking its head does. */
  openCommit(short: string): boolean;
  /** Opens a file's comparison under an opened commit, as clicking it does. */
  showFile(short: string, module: string): boolean;
  /** Picks a branch through the select's own change event, which is a checkout. */
  chooseBranch(name: string): boolean;
  /** Types the identity's name and email into the noIdentity state's inputs. */
  setIdentity(name: string, email: string): boolean;
}

/** What the comparison strip is showing: a live row against the head, or a commit's file. */
export type Showing =
  { kind: "row"; module: string } | { kind: "file"; short: string; hash: string; module: string };

export const STATUS_WORD: Record<string, string> = {
  modified: "modified",
  added: "added",
  deleted: "deleted",
  renamed: "renamed",
  folderNewer: "folder is newer",
  missingInFolder: "not in the folder",
  missingInProject: "not in the project",
};

const STATUS_KEY: Readonly<Record<string, string>> = {
  modified: "ui.vbide.scm.statusModified",
  added: "ui.vbide.scm.statusAdded",
  deleted: "ui.vbide.scm.statusDeleted",
  renamed: "ui.vbide.scm.statusRenamed",
  folderNewer: "ui.vbide.scm.statusFolderNewer",
  missingInFolder: "ui.vbide.scm.statusMissingInFolder",
  missingInProject: "ui.vbide.scm.statusMissingInProject",
};

/** Localized status word for a Source Control row or outside-folder entry. */
export function scmStatusWord(status: string): string {
  const key = Object.prototype.hasOwnProperty.call(STATUS_KEY, status)
    ? STATUS_KEY[status]
    : undefined;
  return key ? uiT(key) : (STATUS_WORD[status] ?? status);
}

/** How many commits the history lists. The list says when there are more. */
export const LOG_LIMIT = 50;

/** The narrowest the rows go: a module name and its status word still read. */
export const LIST_FLOOR = 180;
/** What the other half keeps whatever the drag: the message box and a comparison worth reading. */
export const LIST_KEEP = 260;
/** One arrow key's worth, the dock splitters' step. */
export const LIST_STEP = 24;

/** The select's last entry, which asks for a name rather than being a branch. */
export const NEW_BRANCH = "+new";

/** What a control in the list is, in words that outlive the element: its id, or its kind and row. */
export function focusKeyOf(element: HTMLElement): string {
  if (element.id) {
    return `#${element.id}`;
  }

  const kind = element.classList.contains("scm-tick")
    ? "tick"
    : element.classList.contains("scm-commit-head")
      ? "head"
      : element.classList.contains("scm-commit-file")
        ? "file"
        : element.classList.contains("scm-entry")
          ? "row"
          : element.tagName.toLowerCase();
  const module = element.closest<HTMLElement>("[data-module]")?.dataset.module ?? "";
  const short = element.closest<HTMLElement>("[data-short]")?.dataset.short ?? "";
  // A button with neither id nor row (Retry, Read it now) is known by what it says.
  const said = kind === "button" ? (element.textContent ?? "") : "";
  return `${kind}|${module.toLowerCase()}|${short}|${said}`;
}

export function selectionOf(input: HTMLInputElement): { start: number | null; end: number | null } {
  try {
    return { start: input.selectionStart, end: input.selectionEnd };
  } catch {
    return { start: null, end: null };
  }
}

/** "2:04 PM" today, "Sep 8" this year, "Sep 8, 2025" before that. */
export function whenOf(iso: string): string {
  const at = new Date(iso);
  if (Number.isNaN(at.getTime())) {
    return "";
  }

  const today = new Date();
  if (at.toDateString() === today.toDateString()) {
    return formatLocaleTime(at, { hour: "numeric", minute: "2-digit" });
  }

  return at.getFullYear() === today.getFullYear()
    ? formatLocaleDate(at, { month: "short", day: "numeric" })
    : formatLocaleDate(at, { month: "short", day: "numeric", year: "numeric" });
}

export const asString = (value: unknown, fallback = ""): string =>
  typeof value === "string" ? value : fallback;

export const asNumber = (value: unknown): number =>
  typeof value === "number" && Number.isFinite(value) ? value : 0;

export const asArray = (value: unknown): Record<string, unknown>[] =>
  Array.isArray(value)
    ? value.filter((one): one is Record<string, unknown> => typeof one === "object" && one !== null)
    : [];

/**
 * A status from the wire, or null when the reply is not one.
 *
 * COERCED FIELD BY FIELD rather than cast: an action's reply embeds the status under `status`,
 * a refusal carries only `error`, and a reply from an older host may lack an array. A pane that
 * read `.length` off a missing array would take the whole draw down with it.
 */
export function statusOf(raw: unknown): ScmStatus | null {
  if (typeof raw !== "object" || raw === null) {
    return null;
  }

  const reply = raw as Record<string, unknown>;
  if (typeof reply.state !== "string") {
    return null;
  }

  const identity =
    typeof reply.identity === "object" && reply.identity !== null
      ? (reply.identity as Record<string, unknown>)
      : null;
  const last =
    typeof reply.lastCommit === "object" && reply.lastCommit !== null
      ? (reply.lastCommit as Record<string, unknown>)
      : null;

  return {
    detail: asString(reply.detail),
    project: asString(reply.project),
    projectId: asString(reply.projectId),
    state: reply.state,
    folder: asString(reply.folder),
    repository: asString(reply.repository),
    gitVersion: asString(reply.gitVersion),
    branch: asString(reply.branch),
    head: asString(reply.head),
    upstream: asString(reply.upstream),
    remote: asString(reply.remote),
    remoteUrl: asString(reply.remoteUrl),
    ahead: asNumber(reply.ahead),
    behind: asNumber(reply.behind),
    upstreamGone: reply.upstreamGone === true,
    dirty: reply.dirty === true,
    identity: identity ? { name: asString(identity.name), email: asString(identity.email) } : null,
    rows: asArray(reply.rows).map((row) => ({
      module: asString(row.module),
      kind: asString(row.kind),
      file: asString(row.file),
      status: asString(row.status),
      from: typeof row.from === "string" && row.from.length > 0 ? row.from : null,
    })),
    outside: asArray(reply.outside).map((row) => ({
      module: asString(row.module),
      kind: asString(row.kind),
      file: asString(row.file),
      status: asString(row.status),
    })),
    branches: asArray(reply.branches).map((row) => ({
      name: asString(row.name),
      current: row.current === true,
      upstream: typeof row.upstream === "string" && row.upstream.length > 0 ? row.upstream : null,
      remote: asString(row.remote),
    })),
    conflicts: Array.isArray(reply.conflicts)
      ? reply.conflicts.filter((one): one is string => typeof one === "string")
      : [],
    lastCommit: last
      ? {
          hash: asString(last.hash),
          short: asString(last.short),
          author: asString(last.author),
          when: asString(last.when),
          subject: asString(last.subject),
        }
      : null,
    undoBlocked: asString(reply.undoBlocked),
    suggestedMessage: asString(reply.suggestedMessage),
    covers: asString(reply.covers),
    suggestedFolder: asString(reply.suggestedFolder) || asString(reply.syncFolder),
  };
}

export function commitsOf(raw: unknown): ScmCommit[] {
  return asArray(raw).map((commit) => ({
    hash: asString(commit.hash),
    short: asString(commit.short) || asString(commit.hash).slice(0, 7),
    author: asString(commit.author),
    email: asString(commit.email),
    when: asString(commit.when),
    subject: asString(commit.subject),
    body: asString(commit.body),
    files: asArray(commit.files).map((file) => ({
      module: asString(file.module),
      file: asString(file.file),
      status: asString(file.status),
    })),
  }));
}
