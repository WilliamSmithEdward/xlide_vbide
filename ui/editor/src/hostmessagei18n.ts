/*
 * End-to-end C# host message localizer.
 *
 * Maps structured host message codes (or known raw English runtime/status strings returned by
 * ImmediateReader.cs and AddInSession.Scm.GitQueries.cs) to canonical `ui.vbide.host.*` keys
 * resolved through `uiT(...)` across all 24 languages.
 */

export type HostTranslateFn = (key: string, params?: Record<string, string>) => string;

const KNOWN_EXACT_MESSAGES: Readonly<Record<string, string>> = {
  "The debugger is no longer paused; the line was not executed.":
    "ui.vbide.host.immediate.notPaused",
  "An Immediate evaluation is already in progress.": "ui.vbide.host.immediate.alreadyEvaluating",
  "The native Immediate window is unavailable. The debugger was not reset.":
    "ui.vbide.host.immediate.unavailable",
  "The native Immediate caret could not be located.": "ui.vbide.host.immediate.caretMissing",
  "The native Immediate caret could not be positioned.":
    "ui.vbide.host.immediate.caretPositionFailed",
  "The native Immediate window did not accept the complete line; it was not executed.":
    "ui.vbide.host.immediate.lineNotAccepted",
  "The native evaluation completed, but its output could not be read in full. Do not retry statements with side effects automatically.":
    "ui.vbide.host.immediate.outputIncomplete",
  "git.exe was not found": "ui.vbide.scm.stateNoGit",
  "No project is open.": "ui.vbide.scm.stateNoProject",
  "save the workbook first: an unsaved workbook has no path and no identity that survives a restart":
    "ui.vbide.scm.stateUnsaved",
  "choose the folder to keep this project's modules in": "ui.vbide.scm.stateNoFolder",
  "This folder is not a git repository yet. Initialize makes it one.":
    "ui.vbide.host.scm.notRepositoryYet",
  "no commit has been made yet": "ui.vbide.host.scm.undoNoCommit",
  "no commits yet": "ui.vbide.scm.noCommitsYet",
  "the merge was aborted": "ui.vbide.host.scm.mergeAborted",
  "Compares each module's code as the editor holds it with the file at the branch head; attribute headers and a form's design are written and compared by the export at save and commit, so an attribute-only change reads as clean until then. A save through this editor writes the folder. A save from Excel's own window is not seen, and the folder catches up at the next save here or at Commit.":
    "ui.vbide.host.scm.covers",
  "Loading members…": "ui.vbide.host.locals.loadingMembers",
  "More members": "ui.vbide.host.locals.moreMembers",
  "Not read (time limit)": "ui.vbide.host.locals.notReadTimeLimit",
  "<unavailable>": "ui.vbide.host.locals.unavailable",
  Members: "ui.vbide.host.locals.members",
  "The analyzer is not available, so nothing was renamed.":
    "ui.vbide.host.rename.analyzerUnavailable",
  "The rename could not be worked out, so nothing was renamed.":
    "ui.vbide.host.rename.couldNotWorkOut",
};

const STRUCTURED_CODES: Readonly<Record<string, string>> = {
  "immediate.notPaused": "ui.vbide.host.immediate.notPaused",
  "immediate.alreadyEvaluating": "ui.vbide.host.immediate.alreadyEvaluating",
  "immediate.unavailable": "ui.vbide.host.immediate.unavailable",
  "immediate.caretMissing": "ui.vbide.host.immediate.caretMissing",
  "immediate.caretPositionFailed": "ui.vbide.host.immediate.caretPositionFailed",
  "immediate.lineNotAccepted": "ui.vbide.host.immediate.lineNotAccepted",
  "immediate.outputIncomplete": "ui.vbide.host.immediate.outputIncomplete",
  "scm.unsaved": "ui.vbide.scm.stateUnsaved",
};

/**
 * Resolves a host-originated status or error message to the active UI language when a known
 * structured code or exact C# host message matches; otherwise returns `raw` untouched.
 */
export function localizeHostMessage(
  raw: string,
  translate: HostTranslateFn,
  code?: string,
  params?: Record<string, string>,
): string {
  if (code && Object.prototype.hasOwnProperty.call(STRUCTURED_CODES, code)) {
    return translate(STRUCTURED_CODES[code]!, params);
  }
  const trimmed = raw.trim();
  if (Object.prototype.hasOwnProperty.call(KNOWN_EXACT_MESSAGES, trimmed)) {
    return translate(KNOWN_EXACT_MESSAGES[trimmed]!, params);
  }
  const unsavedMatch = /^(.+) has never been saved; save it first$/i.exec(trimmed);
  if (unsavedMatch) {
    return translate("ui.vbide.host.scm.neverSaved", { file: unsavedMatch[1]! });
  }
  const evalFailMatch = /^Native Immediate evaluation failed:\s*(.+)$/.exec(trimmed);
  if (evalFailMatch) {
    return translate("ui.vbide.host.immediate.evalFailed", { error: evalFailMatch[1]! });
  }
  const undoNotTouched =
    /^the branch head (\S+) did not touch this folder; undo it with git$/i.exec(trimmed);
  if (undoNotTouched) {
    return translate("ui.vbide.host.scm.undoDidNotTouchFolder", { short: undoNotTouched[1]! });
  }
  const undoFirst = /^(\S+) is the first commit; there is nothing before it to go back to$/i.exec(
    trimmed,
  );
  if (undoFirst) {
    return translate("ui.vbide.host.scm.undoFirstCommit", { short: undoFirst[1]! });
  }
  const undoMerge = /^(\S+) is a merge; undo it with git$/i.exec(trimmed);
  if (undoMerge) {
    return translate("ui.vbide.host.scm.undoMerge", { short: undoMerge[1]! });
  }
  const undoUpstream =
    /^(\S+) is already on (.+); undoing it here would only make the branch diverge$/i.exec(trimmed);
  if (undoUpstream) {
    return translate("ui.vbide.host.scm.undoAlreadyOnUpstream", {
      short: undoUpstream[1]!,
      upstream: undoUpstream[2]!,
    });
  }
  const notCommittedYet = /^(.+) is not committed yet$/i.exec(trimmed);
  if (notCommittedYet) {
    return translate("ui.vbide.host.scm.moduleNotCommittedYet", { module: notCommittedYet[1]! });
  }
  const projectLocked = /^(.+) is locked\.$/i.exec(trimmed);
  if (projectLocked) {
    return translate("ui.vbide.host.projectLocked", { project: projectLocked[1]! });
  }
  const alreadyInsideRepo = /^(.+) is already inside the repository at (.+)$/i.exec(trimmed);
  if (alreadyInsideRepo) {
    return translate("ui.vbide.host.scm.alreadyInsideRepo", {
      folder: alreadyInsideRepo[1]!,
      root: alreadyInsideRepo[2]!,
    });
  }
  const signedAs = /^commits here are signed (.+) <(.+)>$/i.exec(trimmed);
  if (signedAs) {
    return translate("ui.vbide.host.scm.signedAs", {
      name: signedAs[1]!,
      email: signedAs[2]!,
    });
  }
  const newBranchCut =
    /^(.+) is a new branch, cut from (.+); the first push sets its upstream$/i.exec(trimmed);
  if (newBranchCut) {
    return translate("ui.vbide.host.scm.newBranchCutFrom", {
      name: newBranchCut[1]!,
      from: newBranchCut[2]!,
    });
  }
  const importedSummary = /^imported (\d+), skipped (\d+)$/i.exec(trimmed);
  if (importedSummary) {
    return translate("ui.vbide.host.scm.importedSummary", {
      imported: importedSummary[1]!,
      skipped: importedSummary[2]!,
    });
  }
  return raw;
}
