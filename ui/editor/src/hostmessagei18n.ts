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
  "Not in the project": "ui.vbide.host.sync.notInProject",
  "Not in the folder": "ui.vbide.host.sync.notInFolder",
  "The request could not be read.": "ui.vbide.host.scm.requestUnreadable",
  "Source control did not answer.": "ui.vbide.host.scm.noAnswer",
  "The editor is still starting. Try again in a moment.": "ui.vbide.host.scm.editorStarting",
  "A commit needs a message (message=<text>).": "ui.vbide.host.scm.commitNeedsMessage",
  "Call Stack shows the stopped procedure chain; it needs break mode.":
    "ui.vbide.host.commands.callStackNeedsBreak",
  "Edit Watch works on a selected watch; add one first.":
    "ui.vbide.host.commands.editWatchNeedsSelection",
  "Quick Watch reads the expression at the cursor; put the caret on one first.":
    "ui.vbide.host.commands.quickWatchNeedsExpression",
  "That VBA project is no longer open.": "ui.vbide.host.projects.noLongerOpen",
  "The locked VBA project could not be selected.": "ui.vbide.host.projects.lockedSelectFailed",
  "The locked project could not be opened in the VBE Project Explorer.":
    "ui.vbide.host.projects.lockedExplorerOpenFailed",
  "The VBE Project Explorer is unavailable in this host.":
    "ui.vbide.host.projects.vbeExplorerUnavailable",
  "The VBE Project Explorer could not be opened.": "ui.vbide.host.projects.vbeExplorerOpenFailed",
  "That menu item is not available right now.": "ui.vbide.host.menu.unavailable",
  "That menu item could not be run.": "ui.vbide.host.menu.runFailed",
  "The project explorer is part of the editor and always shown.":
    "ui.vbide.host.explorer.alwaysShown",
  "The Object Browser window could not be opened.": "ui.vbide.host.objectBrowser.openFailed",
  "The event handler could not be written.": "ui.vbide.host.designer.eventHandlerWriteFailed",
  "Run runs the procedure the cursor is in. Put the cursor inside one, or pick a test or a form to run.":
    "ui.vbide.host.commands.runNeedsProcedure",
  "No active project is available.": "ui.vbide.host.components.noActiveProject",
  "Only standard modules, class modules, and UserForms can be copied between projects.":
    "ui.vbide.host.components.copyKindUnsupported",
  "Analysis stopped and is starting again. The problems listed will catch up in a moment.":
    "ui.vbide.host.analysis.restarting",
  "Analysis has stopped. The problems listed are from the last pass and will not change. Close and reopen the editor to start it again.":
    "ui.vbide.host.analysis.stopped",
  "That address could not be opened. You can copy the repository address from the About dialog.":
    "ui.vbide.host.openUrlFailed",
  "Your snippets could not be saved. They hold for this session only.":
    "ui.vbide.host.preferences.snippetsSaveFailed",
  "The layout could not be saved. Your arrangement holds for this session only.":
    "ui.vbide.host.preferences.layoutSaveFailed",
  "The compile error stopped the project, so it was reset. Nothing had run, so nothing was lost.":
    "ui.vbide.host.projects.compileErrorReset",
  "Replace cannot write while code is running. Break or Reset the run, then try again.":
    "ui.vbide.host.search.replaceBlockedRunning",
  "git.exe was not found on PATH or in Git for Windows' folders. Install Git for Windows (git-scm.com/download/win) and try again.":
    "ui.vbide.host.scm.gitNotFoundInstall",
  "the project is stopped in the debugger. Restoring now would reset it and lose the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and restore again":
    "ui.vbide.host.scm.debuggerBlockedRestore",
  "the project is running or stopped at a break; importing into it would reset the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and checkout again":
    "ui.vbide.host.scm.debuggerBlockedCheckout",
  "the project is running or stopped at a break; importing into it would reset the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and pull again":
    "ui.vbide.host.scm.debuggerBlockedPull",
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
    const key =
      Number(committedModules[1]) === 1
        ? "ui.vbide.host.scm.committedModulesOne"
        : "ui.vbide.host.scm.committedModulesMany";
    return translate(key, {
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
  const diffIdentical = /^([\d,.\s\u00A0]+)\s+identical line(s)?$/i.exec(trimmed);
  if (diffIdentical) {
    return translate(
      diffIdentical[2]
        ? "ui.vbide.host.diff.identicalLinesMany"
        : "ui.vbide.host.diff.identicalLinesOne",
      { count: diffIdentical[1]!.trim() },
    );
  }
  const diffNotShown = /^([\d,.\s\u00A0]+)\s+not shown line(s)?$/i.exec(trimmed);
  if (diffNotShown) {
    return translate(
      diffNotShown[2]
        ? "ui.vbide.host.diff.notShownLinesMany"
        : "ui.vbide.host.diff.notShownLinesOne",
      { count: diffNotShown[1]!.trim() },
    );
  }
  const syncDesignInProject = /^(.+)'s design in the project$/.exec(trimmed);
  if (syncDesignInProject) {
    return translate("ui.vbide.host.sync.designInProject", { module: syncDesignInProject[1]! });
  }
  const syncModuleInProject = /^(.+) in the project$/.exec(trimmed);
  if (syncModuleInProject) {
    return translate("ui.vbide.host.sync.moduleInProject", { module: syncModuleInProject[1]! });
  }
  const syncDesignApplied = /^(.+)'s design \(applied\)$/.exec(trimmed);
  if (syncDesignApplied) {
    return translate("ui.vbide.host.sync.titleDesignApplied", { name: syncDesignApplied[1]! });
  }
  const syncTitleSuffix =
    /^(.+) \((new file|overwritten|deleted|new module|replaced|cannot be created|duplicate conflict|no such form)\)$/.exec(
      trimmed,
    );
  if (syncTitleSuffix) {
    const suffixKeys: Record<string, string> = {
      "new file": "ui.vbide.host.sync.titleNewFile",
      overwritten: "ui.vbide.host.sync.titleOverwritten",
      deleted: "ui.vbide.host.sync.titleDeleted",
      "new module": "ui.vbide.host.sync.titleNewModule",
      replaced: "ui.vbide.host.sync.titleReplaced",
      "cannot be created": "ui.vbide.host.sync.titleCannotCreate",
      "duplicate conflict": "ui.vbide.host.sync.titleDuplicateConflict",
      "no such form": "ui.vbide.host.sync.titleNoSuchForm",
    };
    const key = suffixKeys[syncTitleSuffix[2]!];
    if (key) {
      return translate(key, { name: syncTitleSuffix[1]! });
    }
  }
  const scmSaveFailed = /^(.+) could not be saved, so nothing was committed$/i.exec(trimmed);
  if (scmSaveFailed) {
    return translate("ui.vbide.host.scm.moduleSaveFailedNoCommit", {
      display: scmSaveFailed[1]!,
    });
  }
  const savedTextRestoreFailed = /^The saved text could not be put back:\s*(.+)$/.exec(trimmed);
  if (savedTextRestoreFailed) {
    return translate("ui.vbide.host.components.savedTextRestoreFailed", {
      refused: savedTextRestoreFailed[1]!,
    });
  }
  const noUserFormsHost = /^(.+) VBA has no UserForms, so none can be added\.$/.exec(trimmed);
  if (noUserFormsHost) {
    return translate("ui.vbide.host.components.noUserFormsHost", { host: noUserFormsHost[1]! });
  }
  const noUserFormsCopy = /^(.+) VBA has no UserForms, so (.+) cannot be copied\.$/.exec(trimmed);
  if (noUserFormsCopy) {
    return translate("ui.vbide.host.components.noUserFormsCopy", {
      host: noUserFormsCopy[1]!,
      component: noUserFormsCopy[2]!,
    });
  }
  const compInsertFailed = /^The component could not be inserted:\s*(.+)$/.exec(trimmed);
  if (compInsertFailed) {
    return translate("ui.vbide.host.components.insertFailed", { error: compInsertFailed[1]! });
  }
  const noOpenProjectNamed = /^There is no open project named (.+)\.$/.exec(trimmed);
  if (noOpenProjectNamed) {
    return translate("ui.vbide.host.components.noOpenProjectNamed", {
      project: noOpenProjectNamed[1]!,
    });
  }
  const noOpenProjectQuoted = /^No open project named '(.+)'\.$/.exec(trimmed);
  if (noOpenProjectQuoted) {
    return translate("ui.vbide.host.components.noOpenProjectNamed", {
      project: noOpenProjectQuoted[1]!,
    });
  }
  const exportedCouldNotRemove = /^Exported (.+) to (.+), but could not remove it:\s*(.+)$/.exec(
    trimmed,
  );
  if (exportedCouldNotRemove) {
    return translate("ui.vbide.host.components.exportedCouldNotRemove", {
      name: exportedCouldNotRemove[1]!,
      file: exportedCouldNotRemove[2]!,
      refused: exportedCouldNotRemove[3]!,
    });
  }
  const belongsWorkbook = /^(.+) belongs to the workbook and cannot be removed\.$/.exec(trimmed);
  if (belongsWorkbook) {
    return translate("ui.vbide.host.components.workbookBelongsCannotRemove", {
      name: belongsWorkbook[1]!,
    });
  }
  const exportCancelled = /^Export cancelled; (.+) was not removed\.$/.exec(trimmed);
  if (exportCancelled) {
    return translate("ui.vbide.host.components.exportCancelledNotRemoved", {
      name: exportCancelled[1]!,
    });
  }
  const exportFailedNotRemoved = /^Could not export (.+) \((.+)\); it was not removed\.$/.exec(
    trimmed,
  );
  if (exportFailedNotRemoved) {
    return translate("ui.vbide.host.components.exportFailedNotRemoved", {
      component: exportFailedNotRemoved[1]!,
      error: exportFailedNotRemoved[2]!,
    });
  }
  const exportedAndRemoved = /^Exported (.+) to (.+) and removed it\.$/.exec(trimmed);
  if (exportedAndRemoved) {
    return translate("ui.vbide.host.components.exportedAndRemoved", {
      name: exportedAndRemoved[1]!,
      file: exportedAndRemoved[2]!,
    });
  }
  const exportedTo = /^Exported (.+) to (.+)\.$/.exec(trimmed);
  if (exportedTo) {
    return translate("ui.vbide.host.components.exportedTo", {
      name: exportedTo[1]!,
      file: exportedTo[2]!,
    });
  }
  const exportFailed = /^Could not export (.+) \((.+)\)\.$/.exec(trimmed);
  if (exportFailed) {
    return translate("ui.vbide.host.components.exportFailed", {
      component: exportFailed[1]!,
      error: exportFailed[2]!,
    });
  }
  const lockedCannotCopy = /^(.+) is locked and cannot accept copied modules\.$/.exec(trimmed);
  if (lockedCannotCopy) {
    return translate("ui.vbide.host.components.lockedCannotCopy", {
      project: lockedCannotCopy[1]!,
    });
  }
  const cannotAccessInProject = /^Could not access components in (.+)\.$/.exec(trimmed);
  if (cannotAccessInProject) {
    return translate("ui.vbide.host.components.cannotAccessInProject", {
      project: cannotAccessInProject[1]!,
    });
  }
  const copyFailed = /^Could not copy (.+) to (.+) \((.+)\)\.$/.exec(trimmed);
  if (copyFailed) {
    return translate("ui.vbide.host.components.copyFailed", {
      component: copyFailed[1]!,
      project: copyFailed[2]!,
      error: copyFailed[3]!,
    });
  }
  const savedRefMap = /^Saved reference map to (.+)\.$/.exec(trimmed);
  if (savedRefMap) {
    return translate("ui.vbide.host.components.savedRefMap", { file: savedRefMap[1]! });
  }
  const saveRefMapFailed = /^Could not save reference map \((.+)\)\.$/.exec(trimmed);
  if (saveRefMapFailed) {
    return translate("ui.vbide.host.components.saveRefMapFailed", { error: saveRefMapFailed[1]! });
  }
  const noComponentNamed = /^no component named (.+)$/i.exec(trimmed);
  if (noComponentNamed) {
    return translate("ui.vbide.host.designer.noComponentNamed", {
      module: noComponentNamed[1]!,
    });
  }
  const notUserForm = /^(.+) is not a UserForm, so it has no designer\.$/.exec(trimmed);
  if (notUserForm) {
    return translate("ui.vbide.host.designer.notUserFormNoDesigner", { module: notUserForm[1]! });
  }
  const designerUnreadable = /^The designer of (.+) could not be read\.$/.exec(trimmed);
  if (designerUnreadable) {
    return translate("ui.vbide.host.designer.couldNotRead", { module: designerUnreadable[1]! });
  }
  const noControlNamed = /^no control named (.+) on (.+)$/i.exec(trimmed);
  if (noControlNamed) {
    return translate("ui.vbide.host.designer.noControlNamed", {
      control: noControlNamed[1]!,
      module: noControlNamed[2]!,
    });
  }
  const movedOrder = /^(.+) moved to the (front|back)\.$/.exec(trimmed);
  if (movedOrder) {
    return translate(
      movedOrder[2] === "front"
        ? "ui.vbide.host.designer.movedFront"
        : "ui.vbide.host.designer.movedBack",
      { control: movedOrder[1]! },
    );
  }
  const propNoDesignerNotSet = /^(.+) has no designer, so (.+) was not set\.$/.exec(trimmed);
  if (propNoDesignerNotSet) {
    return translate("ui.vbide.host.properties.noDesignerNotSet", {
      component: propNoDesignerNotSet[1]!,
      name: propNoDesignerNotSet[2]!,
    });
  }
  const moduleNoDesigner = /^(.+) has no designer\.$/.exec(trimmed);
  if (moduleNoDesigner) {
    return translate("ui.vbide.host.designer.moduleHasNoDesigner", {
      module: moduleNoDesigner[1]!,
    });
  }
  const controlMoveFailed = /^(.+) could not be moved:\s*(.+)$/.exec(trimmed);
  if (controlMoveFailed) {
    return translate("ui.vbide.host.designer.controlMoveFailed", {
      control: controlMoveFailed[1]!,
      error: controlMoveFailed[2]!,
    });
  }
  const propSetFailed = /^([^.\s]+)\.([^\s]+) could not be set:\s*(.+)$/.exec(trimmed);
  if (propSetFailed) {
    return translate("ui.vbide.host.designer.propertySetFailed", {
      control: propSetFailed[1]!,
      property: propSetFailed[2]!,
      error: propSetFailed[3]!,
    });
  }
  const eventHandlerRefused = /^The event handler could not be written:\s*(.+)$/.exec(trimmed);
  if (eventHandlerRefused) {
    return translate("ui.vbide.host.designer.eventHandlerWriteRefused", {
      refused: eventHandlerRefused[1]!,
    });
  }
  const noEventOfName = /^(.+) has no event of that name\.$/.exec(trimmed);
  if (noEventOfName) {
    return translate("ui.vbide.host.designer.noEventOfName", { object: noEventOfName[1]! });
  }
  const unknownAnnotation = /^'(.+)' is not a known attribute annotation\.$/.exec(trimmed);
  if (unknownAnnotation) {
    return translate("ui.vbide.host.attributes.unknownAnnotation", { arg: unknownAnnotation[1]! });
  }
  const unknownCommand = /^'(.+)' is not a known command\.$/.exec(trimmed);
  if (unknownCommand) {
    return translate("ui.vbide.host.attributes.unknownCommand", { command: unknownCommand[1]! });
  }
  const attrDidNotCarry = /^(.+) did not carry that attribute\.$/.exec(trimmed);
  if (attrDidNotCarry) {
    return translate("ui.vbide.host.attributes.didNotCarry", { module: attrDidNotCarry[1]! });
  }
  const attrRemovedFrom = /^Removed from (.+?):\s*(.+)\. Save the workbook to keep it\.$/.exec(
    trimmed,
  );
  if (attrRemovedFrom) {
    return translate("ui.vbide.host.attributes.removedFrom", {
      module: attrRemovedFrom[1]!,
      changes: attrRemovedFrom[2]!,
    });
  }
  const attrPredeclared =
    /^(.+) is a predeclared class now: '@PredeclaredId added and applied\. Save the workbook to keep it\.$/.exec(
      trimmed,
    );
  if (attrPredeclared) {
    return translate("ui.vbide.host.attributes.predeclaredApplied", {
      module: attrPredeclared[1]!,
    });
  }
  const attrAlreadyMatchSkipped =
    /^(.+)'s attributes already match its annotations\. Skipped:\s*(.+)$/.exec(trimmed);
  if (attrAlreadyMatchSkipped) {
    return translate("ui.vbide.host.attributes.alreadyMatchSkipped", {
      module: attrAlreadyMatchSkipped[1]!,
      skipped: attrAlreadyMatchSkipped[2]!,
    });
  }
  const attrAlreadyMatch = /^(.+)'s attributes already match its annotations\.$/.exec(trimmed);
  if (attrAlreadyMatch) {
    return translate("ui.vbide.host.attributes.alreadyMatch", { module: attrAlreadyMatch[1]! });
  }
  const attrAppliedSkipped =
    /^Applied to (.+?):\s*(.+)\. Save the workbook to keep it\. Skipped:\s*(.+)$/.exec(trimmed);
  if (attrAppliedSkipped) {
    return translate("ui.vbide.host.attributes.appliedToSkipped", {
      module: attrAppliedSkipped[1]!,
      changes: attrAppliedSkipped[2]!,
      skipped: attrAppliedSkipped[3]!,
    });
  }
  const attrApplied = /^Applied to (.+?):\s*(.+)\. Save the workbook to keep it\.$/.exec(trimmed);
  if (attrApplied) {
    return translate("ui.vbide.host.attributes.appliedTo", {
      module: attrApplied[1]!,
      changes: attrApplied[2]!,
    });
  }
  const attrCarriesNone =
    /^(.+) carries no attribute annotations\. Add one - '@PredeclaredId, '@Description\("\.\.\."\) and the rest - above the module's first procedure or above a member, then apply\.$/.exec(
      trimmed,
    );
  if (attrCarriesNone) {
    return translate("ui.vbide.host.attributes.carriesNone", { module: attrCarriesNone[1]! });
  }
  const attrWrittenInto = /^Annotations written into (.+) ([^.\s]+(?:\s+[^.\s]+)?)\.$/.exec(
    trimmed,
  );
  if (attrWrittenInto) {
    return translate("ui.vbide.host.attributes.writtenInto", {
      written: attrWrittenInto[1]!,
      when: attrWrittenInto[2]!,
    });
  }
  const attrNotWritten = /^Annotations not written ([^:]+):\s*(.+)$/.exec(trimmed);
  if (attrNotWritten) {
    return translate("ui.vbide.host.attributes.notWritten", {
      when: attrNotWritten[1]!,
      refusals: attrNotWritten[2]!,
    });
  }
  const refAdded = /^(.+) is referenced by this project now\. Save the workbook to keep it\.$/.exec(
    trimmed,
  );
  if (refAdded) {
    return translate("ui.vbide.host.references.added", { library: refAdded[1]! });
  }
  const refAlready = /^This project already references (.+)\.$/.exec(trimmed);
  if (refAlready) {
    return translate("ui.vbide.host.references.alreadyReferenced", { library: refAlready[1]! });
  }
  const replaceBlockedStopped =
    /^Replace was not applied while stopped: editing '(.+)' would reset the debugger\. Reset the run and replace again\.$/.exec(
      trimmed,
    );
  if (replaceBlockedStopped) {
    return translate("ui.vbide.host.search.replaceBlockedStopped", {
      module: replaceBlockedStopped[1]!,
    });
  }
  const skippedUpdate =
    /^xlide (\S+) will not be offered again\. Check for updates is under Settings on the toolbar\.$/.exec(
      trimmed,
    );
  if (skippedUpdate) {
    return translate("ui.vbide.host.updates.skippedVersion", { version: skippedUpdate[1]! });
  }
  const scmProjectClosed = /^(.+) is no longer open\.$/.exec(trimmed);
  if (scmProjectClosed) {
    return translate("ui.vbide.host.scm.projectNoLongerOpen", { display: scmProjectClosed[1]! });
  }
  const scmSharedFolder =
    /^(.+) already keeps its modules in (.+); two open projects cannot share a folder, because a true-up export of one would delete the other's modules\. Choose a folder of its own, in the same repository if you like\.$/.exec(
      trimmed,
    );
  if (scmSharedFolder) {
    return translate("ui.vbide.host.scm.sharedFolderConflict", {
      other: scmSharedFolder[1]!,
      folder: scmSharedFolder[2]!,
    });
  }
  const scmNotUnderScm =
    /^(.+) is not under source control here; choose a folder first \(scm\?action=settings&folder=\)$/i.exec(
      trimmed,
    );
  if (scmNotUnderScm) {
    return translate("ui.vbide.host.scm.notUnderScm", { display: scmNotUnderScm[1]! });
  }
  const scmFolderNotRepo =
    /^(.+) is not a git repository yet\. Initialise one first \(scm\?action=init\)\.$/i.exec(
      trimmed,
    );
  if (scmFolderNotRepo) {
    return translate("ui.vbide.host.scm.folderNotRepoYet", { folder: scmFolderNotRepo[1]! });
  }
  const scmIdentityFailed = /^the identity could not be written:\s*(.+)$/i.exec(trimmed);
  if (scmIdentityFailed) {
    return translate("ui.vbide.host.scm.identityWriteFailed", { error: scmIdentityFailed[1]! });
  }
  const scmRemoteAddFailed = /^the remote could not be added:\s*(.+)$/i.exec(trimmed);
  if (scmRemoteAddFailed) {
    return translate("ui.vbide.host.scm.remoteAddFailed", { error: scmRemoteAddFailed[1]! });
  }
  const scmRemoteRepointFailed = /^the remote could not be re-pointed:\s*(.+)$/i.exec(trimmed);
  if (scmRemoteRepointFailed) {
    return translate("ui.vbide.host.scm.remoteRepointFailed", {
      error: scmRemoteRepointFailed[1]!,
    });
  }
  const scmNeedsRemote =
    /^(\S+) needs a remote, and (.+) has none; attach one with the pane's Add remote, or scm\?action=remote&url=<url>$/i.exec(
      trimmed,
    );
  if (scmNeedsRemote) {
    return translate("ui.vbide.host.scm.needsRemote", {
      action: scmNeedsRemote[1]!,
      root: scmNeedsRemote[2]!,
    });
  }
  const scmAbortFailed = /^abort failed:\s*(.+)$/i.exec(trimmed);
  if (scmAbortFailed) {
    return translate("ui.vbide.host.scm.abortFailed", { error: scmAbortFailed[1]! });
  }
  const scmInvalidBranch = /^'(.+)' is not a valid branch name$/i.exec(trimmed);
  if (scmInvalidBranch) {
    return translate("ui.vbide.host.scm.invalidBranchName", { name: scmInvalidBranch[1]! });
  }
  const scmBranchFailed = /^the branch could not be made:\s*(.+)$/i.exec(trimmed);
  if (scmBranchFailed) {
    return translate("ui.vbide.host.scm.branchCreateFailed", { error: scmBranchFailed[1]! });
  }
  const scmNoModuleLiveOrAt = /^no module named (.+), live or at (.+)$/i.exec(trimmed);
  if (scmNoModuleLiveOrAt) {
    return translate("ui.vbide.host.scm.noModuleLiveOrAt", {
      module: scmNoModuleLiveOrAt[1]!,
      ref: scmNoModuleLiveOrAt[2]!,
    });
  }
  const scmNoModuleInProject = /^no module named (.+) in (.+)$/i.exec(trimmed);
  if (scmNoModuleInProject) {
    return translate("ui.vbide.host.scm.noModuleInProject", {
      module: scmNoModuleInProject[1]!,
      display: scmNoModuleInProject[2]!,
    });
  }
  const scmBlameFailed = /^blame failed:\s*(.+)$/i.exec(trimmed);
  if (scmBlameFailed) {
    return translate("ui.vbide.host.scm.blameFailed", { error: scmBlameFailed[1]! });
  }
  const scmUnsavedCheckout =
    /^(.+) has unsaved changes; save it first, because the checkout imports the branch's modules into it$/i.exec(
      trimmed,
    );
  if (scmUnsavedCheckout) {
    return translate("ui.vbide.host.scm.unsavedBeforeCheckout", {
      display: scmUnsavedCheckout[1]!,
    });
  }
  const scmSharedUnsavedCheckout =
    /^(.+) shares this repository and has unsaved changes; save it first, because the checkout imports the branch's modules into it too$/i.exec(
      trimmed,
    );
  if (scmSharedUnsavedCheckout) {
    return translate("ui.vbide.host.scm.sharedUnsavedBeforeCheckout", {
      display: scmSharedUnsavedCheckout[1]!,
    });
  }
  const scmUnsavedPull =
    /^(.+) has unsaved changes; save it first, because the pull imports what it brings into the project$/i.exec(
      trimmed,
    );
  if (scmUnsavedPull) {
    return translate("ui.vbide.host.scm.unsavedBeforePull", { display: scmUnsavedPull[1]! });
  }
  const scmSharedUnsavedPull =
    /^(.+) shares this repository and has unsaved changes; save it first, because the pull imports what it brings into it too$/i.exec(
      trimmed,
    );
  if (scmSharedUnsavedPull) {
    return translate("ui.vbide.host.scm.sharedUnsavedBeforePull", {
      display: scmSharedUnsavedPull[1]!,
    });
  }
  const scmActionFailed =
    /^(fetch|push|pull|commit|export|import|init|checkout|undo|abort|blame|diff|status|branch|remote|identity|open|restore|settings) failed:\s*(.+)$/i.exec(
      trimmed,
    );
  if (scmActionFailed) {
    return translate("ui.vbide.host.scm.actionFailed", {
      action: scmActionFailed[1]!,
      error: scmActionFailed[2]!,
    });
  }
  return raw;
}
