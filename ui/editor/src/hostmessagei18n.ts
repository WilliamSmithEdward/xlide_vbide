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
  "Already the same": "ui.vbide.host.sync.alreadySame",
  Create: "ui.vbide.host.sync.create",
  "Overwrite the file": "ui.vbide.host.sync.overwriteFile",
  "Replace the module's code": "ui.vbide.host.sync.replaceModuleCode",
  Delete: "ui.vbide.host.sync.delete",
  "Delete the file": "ui.vbide.host.sync.deleteFile",
  "Delete the module": "ui.vbide.host.sync.deleteModule",
  "Apply the design": "ui.vbide.host.sync.applyDesign",
  Skipped: "ui.vbide.host.sync.skipped",
  "Could not be read": "ui.vbide.host.sync.couldNotBeRead",
  "Duplicate conflict": "ui.vbide.host.sync.duplicateConflict",
  "No module of this name is in the project. Making the folder match will delete this file.":
    "ui.vbide.host.sync.warnDeleteFile",
  "The folder has no file for this module. Making the project match will delete it from the workbook.":
    "ui.vbide.host.sync.warnDeleteModule",
  "The module already exists, so its code will be replaced. The sheet or form itself is untouched.":
    "ui.vbide.host.sync.warnReplaceExisting",
  "A worksheet or workbook module belongs to the workbook and cannot be created from a file. Add the sheet first and this will update its code.":
    "ui.vbide.host.sync.warnCannotCreateDocument",
  "A UserForm's designer is not in this file, so the form cannot be created from it. Add the form first and this will update its code.":
    "ui.vbide.host.sync.warnCannotCreateForm",
  "This is a form's design. Add the form first and this will build its controls.":
    "ui.vbide.host.sync.warnMissingFormDesign",
  "set the name and email commits are signed with first": "ui.vbide.host.scm.setIdentityFirst",
  "the folder has unresolved conflicts; resolve them, or Abort the merge, then commit":
    "ui.vbide.host.scm.conflictsBeforeCommit",
  "the folder has unresolved conflicts; resolve them, or Abort the merge, then undo":
    "ui.vbide.host.scm.conflictsBeforeUndo",
  "the folder has unresolved conflicts; resolve them, or Abort the merge, then import":
    "ui.vbide.host.scm.conflictsBeforeImport",
  "nothing to commit: every module matches the branch head":
    "ui.vbide.host.scm.nothingToCommitMatchesHead",
  "nothing to commit: none of the named modules has changed":
    "ui.vbide.host.scm.nothingToCommitNoneChanged",
  "nothing to commit: none of the chosen rows has a file in the folder":
    "ui.vbide.host.scm.nothingToCommitNoFile",
  "The commit could not be prepared.": "ui.vbide.host.scm.commitCouldNotBePrepared",
  "nothing to import: the folder matches the project": "ui.vbide.host.scm.nothingToImportMatches",
  "nothing to export": "ui.vbide.host.scm.nothingToExport",
  "the project is stopped in the debugger; importing now would reset it. Press Reset, then import again":
    "ui.vbide.host.scm.debuggerBlockedImport",
  "the project could not be reached, so the folder was not written":
    "ui.vbide.host.scm.projectUnreachableExport",
  "pull: nothing to report": "ui.vbide.host.scm.pullNothingToReport",
  "No module was named.": "ui.vbide.host.attributes.noModuleNamed",
  "Formula is empty.": "ui.vbide.host.pq.formulaEmpty",
  "Formula contains no M tokens.": "ui.vbide.host.pq.formulaNoTokens",
  "Power Query 'section' documents cannot be evaluated as a single expression.":
    "ui.vbide.host.pq.sectionNotSupported",
  "Could not locate the matching top-level 'in' keyword for this 'let' expression.":
    "ui.vbide.host.pq.missingTopLevelIn",
  "Drill path exceeds maximum depth of 16.": "ui.vbide.host.pq.drillDepthExceeded",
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
  const gitAddFailed = /^git add failed:\s*(.+)$/i.exec(trimmed);
  if (gitAddFailed) {
    return translate("ui.vbide.host.scm.gitAddFailed", { error: gitAddFailed[1]! });
  }
  const gitCommitFailed = /^git commit failed:\s*(.+)$/i.exec(trimmed);
  if (gitCommitFailed) {
    return translate("ui.vbide.host.scm.gitCommitFailed", { error: gitCommitFailed[1]! });
  }
  const nothingToUndo = /^nothing to undo:\s*(.+)$/i.exec(trimmed);
  if (nothingToUndo) {
    return translate("ui.vbide.host.scm.nothingToUndo", {
      reason: localizeHostMessage(nothingToUndo[1]!, translate),
    });
  }
  const undoFailed = /^undo failed:\s*(.+)$/i.exec(trimmed);
  if (undoFailed) {
    return translate("ui.vbide.host.scm.undoFailed", { error: undoFailed[1]! });
  }
  const checkoutFailed = /^checkout failed:\s*(.+)$/i.exec(trimmed);
  if (checkoutFailed) {
    return translate("ui.vbide.host.scm.checkoutFailed", { error: checkoutFailed[1]! });
  }
  const pullFailed = /^pull failed:\s*(.+)$/i.exec(trimmed);
  if (pullFailed) {
    return translate("ui.vbide.host.scm.pullFailed", { error: pullFailed[1]! });
  }
  const refNoCommit = /^(.+) names no commit in (.+)$/i.exec(trimmed);
  if (refNoCommit) {
    return translate("ui.vbide.host.scm.refNoCommit", {
      ref: refNoCommit[1]!,
      root: refNoCommit[2]!,
    });
  }
  const moduleNotInRef = /^(.+) is not in (.+)$/i.exec(trimmed);
  if (moduleNotInRef) {
    return translate("ui.vbide.host.scm.moduleNotInRef", {
      module: moduleNotInRef[1]!,
      ref: moduleNotInRef[2]!,
    });
  }
  const committedModules = /^committed (\d+) module\(s\) as (\S+)$/i.exec(trimmed);
  if (committedModules) {
    return translate("ui.vbide.host.scm.committedModules", {
      count: committedModules[1]!,
      short: committedModules[2]!,
    });
  }
  const openedAtCommit = /^opened (.+) at (\S+)$/i.exec(trimmed);
  if (openedAtCommit) {
    return translate("ui.vbide.host.scm.openedAtCommit", {
      module: openedAtCommit[1]!,
      short: openedAtCommit[2]!,
    });
  }
  const modNotFoundInProject = /^There is no module named (.+) in (.+)\.$/i.exec(trimmed);
  if (modNotFoundInProject) {
    return translate("ui.vbide.host.attributes.moduleNotFoundInProject", {
      module: modNotFoundInProject[1]!,
      project: modNotFoundInProject[2]!,
    });
  }
  const modNotFound = /^There is no module named (.+)\.$/i.exec(trimmed);
  if (modNotFound) {
    return translate("ui.vbide.host.attributes.moduleNotFound", {
      module: modNotFound[1]!,
    });
  }
  const attrDebuggerBlocked =
    /^The project is stopped in the debugger, so (.+) was not touched: re-importing a module would reset it and lose the run\. Press Reset and try again\.$/i.exec(
      trimmed,
    );
  if (attrDebuggerBlocked) {
    return translate("ui.vbide.host.attributes.debuggerBlocked", {
      module: attrDebuggerBlocked[1]!,
    });
  }
  const attrDocModule =
    /^(.+) is a document module\. The editor only takes attributes through an import, and a document module cannot be imported, so its annotations cannot be applied\.$/i.exec(
      trimmed,
    );
  if (attrDocModule) {
    return translate("ui.vbide.host.attributes.documentModuleRefused", {
      module: attrDocModule[1]!,
    });
  }
  const attrNotClass = /^(.+) is not a class module, and only a class can be predeclared\.$/i.exec(
    trimmed,
  );
  if (attrNotClass) {
    return translate("ui.vbide.host.attributes.notClassPredeclared", {
      module: attrNotClass[1]!,
    });
  }
  const pqNoTopLevelLet =
    /^Formula does not begin with a top-level 'let' block, so step '(.+)' cannot be isolated\.$/i.exec(
      trimmed,
    );
  if (pqNoTopLevelLet) {
    return translate("ui.vbide.host.pq.noTopLevelLet", {
      step: pqNoTopLevelLet[1]!,
    });
  }
  const pqStepNotFound =
    /^Step '(.+)' was not found in the top-level 'let' block\. Available steps: (.+)\.$/i.exec(
      trimmed,
    );
  if (pqStepNotFound) {
    return translate("ui.vbide.host.pq.stepNotFound", {
      step: pqStepNotFound[1]!,
      available: pqStepNotFound[2]!,
    });
  }
  return raw;
}
