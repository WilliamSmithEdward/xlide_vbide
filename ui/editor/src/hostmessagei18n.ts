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
  "Immediate evaluation accepts one line at a time; separate multiple statements with ':'.":
    "ui.vbide.host.immediate.oneLineOnly",
  "Scratch evaluation is unavailable while execution is stopped. Use the native Immediate evaluator.":
    "ui.vbide.host.immediate.scratchUnavailableBreak",
  "Closing a workbook or document or quitting the host from here would tear down the very project this line runs in, and the editor does not survive that. Close a workbook through the door instead: file?action=close&project=<name>&saveChanges=0|1.":
    "ui.vbide.host.immediate.selfDestructiveRefused",
  "Closing a workbook or document or quitting the host from here would tear down the very project this line runs in, and the editor does not survive that. Close a file through the door instead: file?action=close&project=<name>&saveChanges=0|1.":
    "ui.vbide.host.immediate.selfDestructiveRefused",
  "Nothing to evaluate.": "ui.vbide.host.immediate.nothingToEvaluate",
  "The host application could not be reached.": "ui.vbide.host.immediate.hostUnreachable",
  "the host application could not be reached": "ui.vbide.host.immediate.hostUnreachable",
  "The host application does not expose Application.Run.":
    "ui.vbide.host.immediate.noApplicationRun",
  "The project would not accept a scratch module.": "ui.vbide.host.immediate.scratchRefused",
  "The line could not be compiled.": "ui.vbide.host.immediate.compileFailed",
  "The last line left the editor stopped and it could not be cleared. Press Reset in the editor, or POST command?name=reset.":
    "ui.vbide.host.immediate.stoppedCouldNotClear",
  "The project is no longer in design mode; the line was not executed.":
    "ui.vbide.host.immediate.notDesignMode",
  "The line stopped the editor, so it was reset.": "ui.vbide.host.immediate.stoppedSoReset",
  "Another Immediate line is still being evaluated.": "ui.vbide.host.immediate.anotherEvaluating",
  "The editor is closing.": "ui.vbide.host.immediate.editorClosing",
  "the editor's window is gone": "ui.vbide.host.immediate.windowGone",
  "Pause execution before evaluating an Immediate expression.":
    "ui.vbide.host.immediate.pauseBeforeEvaluating",
  "The native Immediate window is open. Close it to evaluate here, or type directly in the native Immediate window.":
    "ui.vbide.host.immediate.nativeOpenRefused",
  "Nothing to compile. The project is already compiled.": "ui.vbide.host.commands.nothingToCompile",
  "Code changes have not reached VBA. Reset to apply them before running, stepping, compiling or saving.":
    "ui.vbide.host.commands.pendingChangesReset",
  "a test run is already in flight": "ui.vbide.host.tests.alreadyInFlight",
  "nothing has failed": "ui.vbide.host.tests.nothingFailed",
  "no tests to run": "ui.vbide.host.tests.noTestsToRun",
  "Not run because fail-fast stopped the run.": "ui.vbide.host.tests.skippedFailFast",
  "VBA runs nothing while any module in the project has a compile error - compile it and look at what the editor stops on.":
    "ui.vbide.host.tests.compileErrorBlocked",
  "the project would not answer its components": "ui.vbide.host.tests.componentsUnreadable",
  "The project would not answer its components.": "ui.vbide.host.tests.componentsUnreadable",
  "Ignored via @IgnoreTest": "ui.vbide.host.tests.ignoredViaAttr",
  "Skipped by its directive.": "ui.vbide.host.tests.skippedByDirective",
  "The test answered nothing - it may have been reset mid-run.":
    "ui.vbide.host.tests.answeredNothing",
  "Expected a VBA error, but no error was raised.": "ui.vbide.host.tests.expectedAnyErrorNone",
  "Expected failure did not occur.": "ui.vbide.host.tests.expectedFailureDidNotOccur",
  "No open Excel workbook was found.": "ui.vbide.host.pq.noOpenExcelWorkbook",
  "Editor surface is not running.": "ui.vbide.host.pq.editorSurfaceNotRunning",
  "the support module has no code module": "ui.vbide.host.tests.supportNoCodeModule",
  "the project would not accept the support module": "ui.vbide.host.tests.supportModuleRefused",
  "Unexpected Power Query response.": "ui.vbide.host.pq.unexpectedResponse",
  "No active Power Query tab.": "ui.vbide.host.pq.noActiveTab",
  "Query name is required.": "ui.vbide.host.pq.queryNameRequired",
  "Workbook project was not found.": "ui.vbide.host.pq.projectNotFound",
  "This version of Excel does not expose Workbook.Queries.": "ui.vbide.host.pq.noWorkbookQueries",
  "The analysis engine is not running.": "ui.vbide.host.pq.engineNotRunning",
  "The analysis engine could not start. Problems, references, and definitions are unavailable until it starts.":
    "ui.vbide.host.analysis.engineStartFailed",
  "The engine did not answer the Power Query analysis request.": "ui.vbide.host.pq.engineNoAnswer",
  "Power Query preview timed out.": "ui.vbide.host.pq.previewTimedOut",
  "Another Power Query refresh, load, or live preview is already running; wait for it to finish and try again.":
    "ui.vbide.host.pq.previewInFlight",
  "Another Power Query refresh, load, or live preview is currently in progress; wait for it to finish and try again.":
    "ui.vbide.host.pq.previewInFlight",
  "Opened Power Query code tab.": "ui.vbide.host.pq.openedCodeTab",
  "Closed Power Query code tab.": "ui.vbide.host.pq.closedCodeTab",
  "Workbook.Connections.Add2 returned null; existing load targets were kept.":
    "ui.vbide.host.pq.modelConnNull",
  "Loaded-only preview cannot evaluate unsaved draft formulas; switch to Live Eval.":
    "ui.vbide.host.pq.loadedOnlyNoDraft",
  "Loaded-only preview cannot drill into nested M values; switch to Live Eval.":
    "ui.vbide.host.pq.loadedOnlyNoDrill",
  "Loaded-only preview requires a saved workbook query name.":
    "ui.vbide.host.pq.loadedOnlyNeedsSaved",
  "Workbook structure is protected; live Mashup preview requires adding a temporary hidden worksheet. Load the query to a worksheet or Data Model for read-only preview, or unprotect workbook structure.":
    "ui.vbide.host.pq.previewWorkbookProtected",
  "Live Mashup preview returned an empty payload.": "ui.vbide.host.pq.previewEmptyPayload",
  "Could not resolve or create destination worksheet.": "ui.vbide.host.pq.destinationSheetFailed",
  "Workbook.Worksheets returned null.": "ui.vbide.host.pq.worksheetsNull",
  "Worksheets.Add returned null.": "ui.vbide.host.pq.worksheetsAddNull",
  "Editor host thread is no longer accepting work.": "ui.vbide.host.pq.hostThreadBusy",
  "Choose a folder first. This project has no saved folder.":
    "ui.vbide.host.sync.chooseFolderFirst",
  "the release feed answered nothing": "ui.vbide.host.updates.feedEmpty",
  "the release feed did not answer JSON": "ui.vbide.host.updates.feedNotJson",
  "the release feed did not answer a release": "ui.vbide.host.updates.feedNotRelease",
  "the newest release is a draft or a pre-release": "ui.vbide.host.updates.draftOrPrerelease",
  "the release has no tag": "ui.vbide.host.updates.noTag",
  "the release page is not on the product's repository": "ui.vbide.host.updates.wrongRepoPage",
  "the release lists no files": "ui.vbide.host.updates.noFiles",
  "GitHub is limiting requests from this address for a while; try again later":
    "ui.vbide.host.updates.rateLimited",
  "the release feed answered more than a release": "ui.vbide.host.updates.feedTooLarge",
  "the release feed did not answer within 30 seconds": "ui.vbide.host.updates.feedTimedOut",
  "the download is longer than the release says": "ui.vbide.host.updates.downloadTooLong",
  "the download's SHA-256 does not match the digest the release published, so it was deleted":
    "ui.vbide.host.updates.downloadHashMismatch",
  "the download did not finish within 20 minutes": "ui.vbide.host.updates.downloadTimedOut",
  "Windows did not start the installer": "ui.vbide.host.updates.installerDidNotStart",
  "Cannot apply form changes while the project or a UserForm is running.":
    "ui.vbide.host.designer.cannotApplyWhileRunning",
  "Cannot read form design while the project or a UserForm is running.":
    "ui.vbide.host.designer.cannotReadWhileRunning",
  "the apply failed before it could start": "ui.vbide.host.designer.applyFailedBeforeStart",
  "the form could not be read": "ui.vbide.host.designer.formUnreadable",
  "An import/export apply is already in progress.": "ui.vbide.host.sync.applyInProgress",
  "the analysis engine is not up, so nothing was changed": "ui.vbide.host.rules.engineNotUp",
  "All analyzer rules already stand at their defaults on this machine":
    "ui.vbide.host.rules.allAlreadyDefault",
  "The suppression could not be written; the log says why.":
    "ui.vbide.host.refactor.suppressionWriteFailed",
  "There is nothing here to rename.": "ui.vbide.host.refactor.nothingToRename",
  "Nothing to rename.": "ui.vbide.host.refactor.nothingToRename",
  "There is no rename to undo.": "ui.vbide.host.refactor.noRenameToUndo",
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
  "Compares each module's code as the editor holds it with the file at the branch head; attribute headers and a form's design are written and compared by the export at save and commit, so an attribute-only change reads as clean until then. A save through this editor writes the folder. A save from the host application's own window is not seen, and the folder catches up at the next save here or at Commit.":
    "ui.vbide.host.scm.covers",
  "Loading members…": "ui.vbide.host.locals.loadingMembers",
  "More members": "ui.vbide.host.locals.moreMembers",
  "Not read (time limit)": "ui.vbide.host.locals.notReadTimeLimit",
  "<unavailable>": "ui.vbide.host.locals.unavailable",
  Members: "ui.vbide.host.locals.members",
  "Enter a value.": "ui.vbide.host.locals.enterValue",
  "Single-line values only (control characters are not allowed).":
    "ui.vbide.host.locals.singleLineOnly",
  "Pause execution before editing variable values.": "ui.vbide.host.locals.pauseBeforeEditing",
  "The host did not respond to the assignment.": "ui.vbide.host.locals.assignNoResponse",
  "Could not assign that value.": "ui.vbide.host.locals.assignFailed",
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
  "The folder has no file for this module. Making the project match will delete it from the project.":
    "ui.vbide.host.sync.warnDeleteModule",
  "The module already exists, so its code will be replaced. The sheet or form itself is untouched.":
    "ui.vbide.host.sync.warnReplaceExisting",
  "The module already exists, so its code will be replaced. The document or form itself is untouched.":
    "ui.vbide.host.sync.warnReplaceExisting",
  "A worksheet or workbook module belongs to the workbook and cannot be created from a file. Add the sheet first and this will update its code.":
    "ui.vbide.host.sync.warnCannotCreateDocument",
  "A document module belongs to the host file and cannot be created from a file. Add the host object first and this will update its code.":
    "ui.vbide.host.sync.warnCannotCreateDocument",
  "The form is created from the pair the VBE's own exporter writes - this file and its binary sidecar - so it arrives whole: controls, fonts, pictures and all.":
    "ui.vbide.host.sync.warnFormFromPair",
  "The form is created from the pair the VBE's own exporter writes (this file and its binary sidecar) so it arrives whole: controls, fonts, pictures and all.":
    "ui.vbide.host.sync.warnFormFromPair",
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
  "no module was named": "ui.vbide.host.attributes.noModuleNamed",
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
  "No active VBA project is available.": "ui.vbide.host.components.noActiveProject",
  "Only standard modules, class modules, and UserForms can be copied between projects.":
    "ui.vbide.host.components.copyKindUnsupported",
  "Analysis stopped and is starting again. The problems listed will catch up in a moment.":
    "ui.vbide.host.analysis.restarting",
  "Analysis has stopped. The problems listed are from the last pass and will not change. Use Retry Analysis in the Problems pane to start it again.":
    "ui.vbide.host.analysis.stopped",
  "Analysis has stopped. The problems listed are from the last pass and will not change. Close and reopen the editor to start it again.":
    "ui.vbide.host.analysis.stopped",
  "Starting analysis. Problems, completions and hover will arrive in a moment.":
    "ui.vbide.host.analysis.starting",
  "the release feed could not be read": "ui.vbide.host.updates.feedUnreadable",
  "the release page could not be opened in a browser":
    "ui.vbide.host.updates.releasePageOpenFailed",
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
  "The project is stopped in the debugger. Restoring now would reset it and lose the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and restore again.":
    "ui.vbide.host.scm.debuggerBlockedRestore",
  "the project is running or stopped at a break; importing into it would reset the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and checkout again":
    "ui.vbide.host.scm.debuggerBlockedCheckout",
  "the project is running or stopped at a break; importing into it would reset the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and pull again":
    "ui.vbide.host.scm.debuggerBlockedPull",
  "Already absent.": "ui.vbide.host.changes.alreadyAbsent",
  "It holds edits you have not written yet. Save or discard them, then restore again.":
    "ui.vbide.host.changes.unwrittenEdits",
  "It is a form, and a form's design is not recorded; only its code would come back.":
    "ui.vbide.host.changes.formDesignNotRecorded",
  "Its text is no longer held, so it came back empty.":
    "ui.vbide.host.changes.textNoLongerHeldEmpty",
  "The text is no longer held; the log has aged it out.": "ui.vbide.host.changes.textAgedOut",
  "Already holds its text from this boundary.": "ui.vbide.host.changes.alreadyAtBoundary",
  "the text at the mark is no longer held": "ui.vbide.host.changes.textAtMarkNoLongerHeld",
  "the text is no longer held": "ui.vbide.host.changes.textNoLongerHeld",
  "git did not finish in time and was stopped": "ui.vbide.host.scm.gitTimedOut",
  "no change against the branch head": "ui.vbide.host.scm.noChangeAgainstHead",
  "the project could not be reached": "ui.vbide.host.scm.projectUnreachable",
  "settings needs folder=<path>, the folder to keep this project's modules in":
    "ui.vbide.host.scm.settingsNeedsFolder",
  "identity needs name= and email=, the name and address commits are signed with":
    "ui.vbide.host.scm.identityNeedsNameEmail",
  "remote needs url=, the address pushes go to and pulls come from":
    "ui.vbide.host.scm.remoteNeedsUrl",
  "branch needs name=, what to call the new branch": "ui.vbide.host.scm.branchNeedsName",
  "blame needs module=<name>": "ui.vbide.host.scm.blameNeedsModule",
  "open needs module=<name> and ref=<commit>": "ui.vbide.host.scm.requestUnreadable",
  "restore needs module=<name> and ref=<commit>": "ui.vbide.host.scm.requestUnreadable",
  "checkout needs ref=<branch or commit>": "ui.vbide.host.scm.requestUnreadable",
  "the editor surface has no window to run work on, so nothing was run - the session is shutting down or the surface is being rebuilt":
    "ui.vbide.host.immediate.windowGone",
  "No VBA project is active, so there is nothing to add a reference to.":
    "ui.vbide.host.references.noActiveProject",
  "not present in this host": "ui.vbide.host.commands.notPresentInHost",
  "the editor exposed no command bars": "ui.vbide.host.commands.noCommandBars",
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

const VBE_ERROR_DETAILS: Readonly<Record<string, string>> = {
  "syntax error": "ui.vbide.host.vbe.syntaxError",
  "expected: expression": "ui.vbide.host.vbe.expectedExpression",
  "expected: list separator or )": "ui.vbide.host.vbe.expectedListSepOrParen",
  "expected: end of statement": "ui.vbide.host.vbe.expectedEndOfStatement",
  "expected: )": "ui.vbide.host.vbe.expectedCloseParen",
  "expected: =": "ui.vbide.host.vbe.expectedEquals",
  "expected: identifier": "ui.vbide.host.vbe.expectedIdentifier",
  "variable not defined": "ui.vbide.host.vbe.variableNotDefined",
  "sub or function not defined": "ui.vbide.host.vbe.subOrFunctionNotDefined",
  "argument not optional": "ui.vbide.host.vbe.argumentNotOptional",
  "wrong number of arguments or invalid property assignment":
    "ui.vbide.host.vbe.wrongNumberOfArguments",
  "byref argument type mismatch": "ui.vbide.host.vbe.byRefTypeMismatch",
  "type mismatch": "ui.vbide.host.vbe.typeMismatch",
  "division by zero": "ui.vbide.host.vbe.divisionByZero",
  overflow: "ui.vbide.host.vbe.overflow",
  "subscript out of range": "ui.vbide.host.vbe.subscriptOutOfRange",
  "object required": "ui.vbide.host.vbe.objectRequired",
  "object variable or with block variable not set": "ui.vbide.host.vbe.objectVariableNotSet",
  "invalid procedure call or argument": "ui.vbide.host.vbe.invalidProcedureCall",
  "invalid use of null": "ui.vbide.host.vbe.invalidUseOfNull",
  "object doesn't support this property or method": "ui.vbide.host.vbe.objectDoesNotSupport",
  "automation error": "ui.vbide.host.vbe.automationError",
  "file not found": "ui.vbide.host.vbe.fileNotFound",
  "permission denied": "ui.vbide.host.vbe.permissionDenied",
  "method or data member not found": "ui.vbide.host.vbe.methodOrDataMemberNotFound",
  "expected function or variable": "ui.vbide.host.vbe.expectedFunctionOrVariable",
  "duplicate declaration in current scope": "ui.vbide.host.vbe.duplicateDeclaration",
  "ambiguous name detected": "ui.vbide.host.vbe.ambiguousNameDetected",
  "can't assign to read-only property": "ui.vbide.host.vbe.cannotAssignToReadOnly",
  "out of memory": "ui.vbide.host.vbe.outOfMemory",
  "expected: line number or label or statement or end of statement":
    "ui.vbide.host.vbe.expectedLineOrStatement",
  "expected variable or procedure, not module": "ui.vbide.host.vbe.expectedVarNotModule",
  "expected: variable or procedure, not module": "ui.vbide.host.vbe.expectedVarNotModule",
  "expected array": "ui.vbide.host.vbe.expectedArray",
  "expected: array": "ui.vbide.host.vbe.expectedArray",
  "expected user-defined type, not project": "ui.vbide.host.vbe.expectedUdtNotProject",
  "expected: user-defined type, not project": "ui.vbide.host.vbe.expectedUdtNotProject",
  "application-defined or object-defined error":
    "ui.vbide.host.vbe.applicationOrObjectDefinedError",
  "user-defined type not defined": "ui.vbide.host.vbe.userDefinedTypeNotDefined",
  "invalid qualifier": "ui.vbide.host.vbe.invalidQualifier",
  "invalid outside procedure": "ui.vbide.host.vbe.invalidOutsideProcedure",
  "invalid use of property": "ui.vbide.host.vbe.invalidUseOfProperty",
  "named argument not found": "ui.vbide.host.vbe.namedArgumentNotFound",
  "named argument already specified": "ui.vbide.host.vbe.namedArgumentAlreadySpecified",
  "block if without end if": "ui.vbide.host.vbe.blockIfWithoutEndIf",
  "end if without block if": "ui.vbide.host.vbe.endIfWithoutBlockIf",
  "else without if": "ui.vbide.host.vbe.elseWithoutIf",
  "for without next": "ui.vbide.host.vbe.forWithoutNext",
  "next without for": "ui.vbide.host.vbe.nextWithoutFor",
  "do without loop": "ui.vbide.host.vbe.doWithoutLoop",
  "loop without do": "ui.vbide.host.vbe.loopWithoutDo",
  "while without wend": "ui.vbide.host.vbe.whileWithoutWend",
  "wend without while": "ui.vbide.host.vbe.wendWithoutWhile",
  "with without end with": "ui.vbide.host.vbe.withWithoutEndWith",
  "end with without with": "ui.vbide.host.vbe.endWithWithoutWith",
  "select case without end select": "ui.vbide.host.vbe.selectWithoutEndSelect",
  "end select without select case": "ui.vbide.host.vbe.endSelectWithoutSelect",
  "case without select case": "ui.vbide.host.vbe.caseWithoutSelectCase",
  "exit for not within for...next": "ui.vbide.host.vbe.exitForOutside",
  "exit do not within do...loop": "ui.vbide.host.vbe.exitDoOutside",
  "label not defined": "ui.vbide.host.vbe.labelNotDefined",
  "duplicate label": "ui.vbide.host.vbe.duplicateLabel",
  "invalid next control variable reference": "ui.vbide.host.vbe.invalidNextControlVar",
  "procedure too large": "ui.vbide.host.vbe.procedureTooLarge",
  "expression too complex": "ui.vbide.host.vbe.expressionTooComplex",
  "can't execute code in break mode": "ui.vbide.host.vbe.cannotExecuteInBreakMode",
  "cannot execute code in break mode": "ui.vbide.host.vbe.cannotExecuteInBreakMode",
  "can't perform requested operation": "ui.vbide.host.vbe.cannotPerformOperation",
  "only comments may appear after end sub, end function, or end property":
    "ui.vbide.host.vbe.onlyCommentsAfterEnd",
  "property let procedure not defined and property get procedure did not return an object":
    "ui.vbide.host.vbe.propertyLetNotDefined",
  "path not found": "ui.vbide.host.vbe.pathNotFound",
  "path/file access error": "ui.vbide.host.vbe.pathFileAccessError",
  "file already open": "ui.vbide.host.vbe.fileAlreadyOpen",
  "file already exists": "ui.vbide.host.vbe.fileAlreadyExists",
  "bad file name or number": "ui.vbide.host.vbe.badFileNameOrNumber",
  "bad file mode": "ui.vbide.host.vbe.badFileMode",
  "disk full": "ui.vbide.host.vbe.diskFull",
  "disk not ready": "ui.vbide.host.vbe.diskNotReady",
  "device unavailable": "ui.vbide.host.vbe.deviceUnavailable",
  "input past end of file": "ui.vbide.host.vbe.inputPastEof",
  "too many files": "ui.vbide.host.vbe.tooManyFiles",
  "out of string space": "ui.vbide.host.vbe.outOfStringSpace",
  "out of stack space": "ui.vbide.host.vbe.outOfStackSpace",
  "this array is fixed or temporarily locked": "ui.vbide.host.vbe.arrayFixedOrLocked",
  "return without gosub": "ui.vbide.host.vbe.returnWithoutGoSub",
  "resume without error": "ui.vbide.host.vbe.resumeWithoutError",
  "activex component can't create object": "ui.vbide.host.vbe.activeXCannotCreateObject",
  "class does not support automation or does not support expected interface":
    "ui.vbide.host.vbe.classNoAutomation",
  "file name or class name not found during automation operation":
    "ui.vbide.host.vbe.fileOrClassNotFoundAutomation",
  "the remote server machine does not exist or is unavailable":
    "ui.vbide.host.vbe.remoteServerUnavailable",
  "error in loading dll": "ui.vbide.host.vbe.errorLoadingDll",
  "bad dll calling convention": "ui.vbide.host.vbe.badDllCallingConvention",
  "internal error": "ui.vbide.host.vbe.internalError",
  "user interrupt occurred": "ui.vbide.host.vbe.userInterruptOccurred",
  "code execution has been interrupted": "ui.vbide.host.vbe.codeExecutionInterrupted",
  "object doesn't support this action": "ui.vbide.host.vbe.objectDoesNotSupportAction",
  "object doesn't support named arguments": "ui.vbide.host.vbe.objectDoesNotSupportNamedArgs",
  "object doesn't support current locale setting": "ui.vbide.host.vbe.objectDoesNotSupportLocale",
  "reference is not valid": "ui.vbide.host.vbe.referenceNotValid",
  "automation error unspecified error": "ui.vbide.host.vbe.automationUnspecified",
  "automation error: unspecified error": "ui.vbide.host.vbe.automationUnspecified",
  "can't assign to array": "ui.vbide.host.vbe.cannotAssignToArray",
  "constant expression required": "ui.vbide.host.vbe.constantExpressionRequired",
  "invalid redim": "ui.vbide.host.vbe.invalidReDim",
  "array already dimensioned": "ui.vbide.host.vbe.arrayAlreadyDimensioned",
  "for loop not initialized": "ui.vbide.host.vbe.forLoopNotInitialized",
  "statement invalid outside type block": "ui.vbide.host.vbe.statementInvalidOutsideType",
  "unexpected hresult has been returned from a call to a com component":
    "ui.vbide.host.com.unexpectedHresult",
  "external component has thrown an exception": "ui.vbide.host.com.externalComponentException",
  "unspecified error": "ui.vbide.host.com.unspecifiedError",
  "catastrophic failure": "ui.vbide.host.com.catastrophicFailure",
  "the server threw an exception": "ui.vbide.host.com.serverThrewException",
  "call was rejected by callee": "ui.vbide.host.com.callRejectedByCallee",
  "the remote procedure call failed": "ui.vbide.host.com.rpcFailed",
  "the rpc server is unavailable": "ui.vbide.host.com.rpcServerUnavailable",
  "the object invoked has disconnected from its clients": "ui.vbide.host.com.objectDisconnected",
  "member not found": "ui.vbide.host.com.memberNotFound",
  "invalid number of parameters": "ui.vbide.host.com.invalidParamCount",
  "access is denied": "ui.vbide.host.com.accessDenied",
};

function localizeVbeErrorDetail(detail: string, translate: HostTranslateFn): string {
  const collapsed = detail.replace(/\s+/g, " ").trim();
  const lower = collapsed.toLowerCase();
  if (Object.prototype.hasOwnProperty.call(VBE_ERROR_DETAILS, lower)) {
    return translate(VBE_ERROR_DETAILS[lower]!);
  }
  if (lower.endsWith(".")) {
    const withoutDot = lower.slice(0, -1);
    if (Object.prototype.hasOwnProperty.call(VBE_ERROR_DETAILS, withoutDot)) {
      return translate(VBE_ERROR_DETAILS[withoutDot]!);
    }
  }
  const errorHresult =
    /^Error HRESULT ([A-Za-z0-9_x]+) has been returned from a call to a COM component\.?$/i.exec(
      collapsed,
    );
  if (errorHresult) {
    return translate("ui.vbide.host.com.errorHresult", { code: errorHresult[1]! });
  }
  const exceptionFromHresult = /^Exception from HRESULT:\s*(0x[0-9A-Fa-f]+)\.?$/i.exec(collapsed);
  if (exceptionFromHresult) {
    return translate("ui.vbide.host.com.exceptionFromHresult", {
      code: exceptionFromHresult[1]!,
    });
  }
  const errorNumSuffix = /^(.+?)\s*\(error (-?\d+)\)$/i.exec(collapsed);
  if (errorNumSuffix) {
    const headRaw = errorNumSuffix[1]!.trim();
    const headLocalized = localizeVbeErrorDetail(headRaw, translate);
    if (headLocalized !== headRaw) {
      return translate("ui.vbide.host.immediate.errorWithNumber", {
        detail: headLocalized,
        number: errorNumSuffix[2]!,
      });
    }
  }
  const hresultSuffix =
    /^(.+?)\s*(\((?:Exception from HRESULT:\s*)?0x[0-9A-Fa-f]+(?:\s*\([A-Z0-9_]+\))?\))$/i.exec(
      collapsed,
    );
  if (hresultSuffix) {
    const headRaw = hresultSuffix[1]!.trim();
    const headLocalized = localizeVbeErrorDetail(headRaw, translate);
    if (headLocalized !== headRaw) {
      return `${headLocalized} ${hresultSuffix[2]!}`;
    }
  }
  const ambig = /^Ambiguous name detected:\s*(.+)$/i.exec(collapsed);
  if (ambig) {
    return `${translate("ui.vbide.host.vbe.ambiguousNameDetected")}: ${ambig[1]!}`;
  }
  const methodOfObject = /^Method '(.+?)' of object '(.+?)' failed\.?$/i.exec(collapsed);
  if (methodOfObject) {
    return translate("ui.vbide.host.vbe.methodOfObjectFailed", {
      method: methodOfObject[1]!,
      object: methodOfObject[2]!,
    });
  }
  const unableToGet = /^Unable to get the (.+?) property of the (.+?) class\.?$/i.exec(collapsed);
  if (unableToGet) {
    return translate("ui.vbide.host.vbe.unableToGetProperty", {
      property: unableToGet[1]!,
      className: unableToGet[2]!,
    });
  }
  const unableToSet = /^Unable to set the (.+?) property of the (.+?) class\.?$/i.exec(collapsed);
  if (unableToSet) {
    return translate("ui.vbide.host.vbe.unableToSetProperty", {
      property: unableToSet[1]!,
      className: unableToSet[2]!,
    });
  }
  const hiddenModule = /^Compile error in hidden module:\s*(.+?)\.?$/i.exec(collapsed);
  if (hiddenModule) {
    return translate("ui.vbide.host.vbe.compileErrorHiddenModule", { module: hiddenModule[1]! });
  }
  const cannotRunMacro =
    /^Cannot run the macro '(.+)'\. The macro may not be available in this (?:workbook|document|presentation|database|file) or all macros may be disabled\.?$/i.exec(
      collapsed,
    );
  if (cannotRunMacro) {
    return translate("ui.vbide.host.com.cannotRunMacro", { macro: cannotRunMacro[1]! });
  }
  if (/^Unable to run the specified macro\.?$/i.test(collapsed)) {
    return translate("ui.vbide.host.com.unableToRunMacro");
  }
  const noMemberNamed = /^The object has no member named '(.+)'\.$/i.exec(collapsed);
  if (noMemberNamed) {
    return translate("ui.vbide.host.com.noMemberNamed", { name: noMemberNamed[1]! });
  }
  const autoSub = /^Automation error\s+(.+)$/i.exec(collapsed);
  if (autoSub) {
    const sub = autoSub[1]!.trim();
    if (/^unspecified error\.?$/i.test(sub)) {
      return translate("ui.vbide.host.vbe.automationUnspecified");
    }
    return `${translate("ui.vbide.host.vbe.automationError")}: ${localizeVbeErrorDetail(sub, translate)}`;
  }
  const expectedGeneric = /^Expected:\s*(.+)$/i.exec(collapsed);
  if (expectedGeneric) {
    return translate("ui.vbide.host.vbe.expectedGeneric", { what: expectedGeneric[1]! });
  }
  return collapsed;
}

const VARIANT_ERROR_RE = /^\(error (0x[0-9A-Fa-f]+)\)$/;

/** True when a non-failed Immediate result is one of DispatchObject's Variant placeholders. */
export function isImmediateResultPlaceholder(raw: string): boolean {
  const trimmed = raw.trim();
  return (
    trimmed === "(object)" ||
    trimmed === "[object]" ||
    trimmed === "(unknown)" ||
    VARIANT_ERROR_RE.test(trimmed)
  );
}

/** Localizes DispatchObject Variant placeholders in Immediate output while leaving user text untouched. */
export function localizeImmediateResult(raw: string, translate: HostTranslateFn): string {
  const trimmed = raw.trim();
  if (trimmed === "(object)" || trimmed === "[object]") {
    return translate("ui.vbide.host.immediate.variantObject");
  }
  if (trimmed === "(unknown)") {
    return translate("ui.vbide.host.immediate.variantUnknown");
  }
  const variantErr = VARIANT_ERROR_RE.exec(trimmed);
  if (variantErr) {
    return translate("ui.vbide.host.immediate.variantError", { code: variantErr[1]! });
  }
  return raw;
}

const COMMAND_LABEL_KEYS: Readonly<Record<string, string>> = {
  run: "ui.vbide.hotkeys.cmd.run",
  break: "ui.vbide.hotkeys.cmd.break",
  reset: "ui.vbide.hotkeys.cmd.reset",
  compile: "ui.vbide.hotkeys.cmd.compileProject",
  "step into": "ui.vbide.hotkeys.cmd.stepInto",
  "step over": "ui.vbide.hotkeys.cmd.stepOver",
  "step out": "ui.vbide.hotkeys.cmd.stepOut",
  "run to cursor": "ui.vbide.action.runToCursor",
  "toggle breakpoint": "ui.vbide.action.toggleBreakpoint",
  "set next statement": "ui.vbide.hotkeys.cmd.setNextStatement",
  "show next statement": "ui.vbide.toolbar.cmd.showNextStatement",
  "clear all breakpoints": "ui.vbide.margin.clearAllBreakpoints",
  save: "ui.vbide.themes.save",
  undo: "ui.vbide.edit.undo",
  redo: "ui.vbide.hotkeys.cmd.redo",
  "design mode": "ui.vbide.toolbar.cmd.designMode",
  "call stack": "ui.vbide.action.callStack",
};

function localizeCommandLabel(label: string, translate: HostTranslateFn): string {
  const key = COMMAND_LABEL_KEYS[label.trim().toLowerCase()];
  return key ? translate(key) : label;
}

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
  const unappliedBreakMatch =
    /^Note: unapplied edits in (.+) require Reset before VBA can run them\.$/i.exec(trimmed);
  if (unappliedBreakMatch) {
    return translate("ui.vbide.host.immediate.unappliedBreakEditsNote", {
      modules: unappliedBreakMatch[1]!,
    });
  }
  const evalFailMatch = /^Native Immediate evaluation failed:\s*(.+)$/.exec(trimmed);
  if (evalFailMatch) {
    return translate("ui.vbide.host.immediate.evalFailed", {
      error: localizeHostMessage(evalFailMatch[1]!, translate),
    });
  }
  const immEvalFailMatch = /^Immediate evaluation failed:\s*(.+)$/.exec(trimmed);
  if (immEvalFailMatch) {
    return translate("ui.vbide.host.immediate.evaluationFailed", {
      error: localizeHostMessage(immEvalFailMatch[1]!, translate),
    });
  }
  const debugStateFailMatch = /^The debugger state could not be read:\s*(.+)$/.exec(trimmed);
  if (debugStateFailMatch) {
    return translate("ui.vbide.host.immediate.debuggerStateUnreadable", {
      error: localizeHostMessage(debugStateFailMatch[1]!, translate),
    });
  }
  const compileAtLine = /^(.+) - ([^,\r\n]+), line (\d+)\.$/.exec(trimmed);
  if (compileAtLine) {
    return translate("ui.vbide.host.commands.compileErrorAtLine", {
      error: localizeHostMessage(compileAtLine[1]!, translate),
      module: compileAtLine[2]!,
      line: compileAtLine[3]!,
    });
  }
  const compileErrMatch = /^Compile error:\s*([\s\S]+)$/.exec(trimmed);
  if (compileErrMatch) {
    return translate("ui.vbide.host.immediate.compileError", {
      detail: localizeVbeErrorDetail(compileErrMatch[1]!, translate),
    });
  }
  const runtimeErrMatch = /^Run-time error '(-?\d+(?:\s*\([0-9A-Fa-f]+\))?)':\s*([\s\S]+)$/.exec(
    trimmed,
  );
  if (runtimeErrMatch) {
    return translate("ui.vbide.host.immediate.runtimeError", {
      number: runtimeErrMatch[1]!,
      detail: localizeVbeErrorDetail(runtimeErrMatch[2]!, translate),
    });
  }
  const errorWithNumMatch = /^(.+?)\s*\(error (-?\d+)\)$/.exec(trimmed);
  if (errorWithNumMatch) {
    return translate("ui.vbide.host.immediate.errorWithNumber", {
      detail: localizeVbeErrorDetail(errorWithNumMatch[1]!, translate),
      number: errorWithNumMatch[2]!,
    });
  }
  const trailingVbeErr =
    /^([\s\S]+?\r?\n)((?:Compile error:|Run-time error '-?\d+(?:\s*\([0-9A-Fa-f]+\))?':)[\s\S]+)$/.exec(
      trimmed,
    );
  if (trailingVbeErr) {
    return `${trailingVbeErr[1]}${localizeHostMessage(trailingVbeErr[2]!, translate)}`;
  }
  const comPrefixed =
    /^(Microsoft (?:Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office|Visual Basic(?: for Applications)?)|VBAProject):\s*([\s\S]+)$/.exec(
      trimmed,
    );
  if (comPrefixed) {
    const rawDesc = comPrefixed[2]!.trim();
    const localizedDesc = localizeVbeErrorDetail(rawDesc, translate);
    if (localizedDesc !== rawDesc.replace(/\s+/g, " ").trim()) {
      return `${comPrefixed[1]}: ${localizedDesc}`;
    }
  }
  const cmdUnavailableStopped = /^(.+) is not available while code is stopped\.$/.exec(trimmed);
  if (cmdUnavailableStopped) {
    return translate("ui.vbide.host.commands.unavailableStopped", {
      label: localizeCommandLabel(cmdUnavailableStopped[1]!, translate),
    });
  }
  const cmdUnavailableNow = /^(.+) is not available right now\.$/.exec(trimmed);
  if (cmdUnavailableNow) {
    return translate("ui.vbide.host.commands.unavailableNow", {
      label: localizeCommandLabel(cmdUnavailableNow[1]!, translate),
    });
  }
  const cmdDidNotRun = /^(.+) did not run:\s*(.+)\.$/.exec(trimmed);
  if (cmdDidNotRun) {
    return translate("ui.vbide.host.commands.didNotRun", {
      label: localizeCommandLabel(cmdDidNotRun[1]!, translate),
      detail: localizeHostMessage(cmdDidNotRun[2]!, translate),
    });
  }
  const writeLineTooLong =
    /^(.+?) was not written: line (\d+) is (\d+) characters\. The editor holds (\d+) in a line and breaks anything longer in half without a continuation, which would not be valid code\. Break the line yourself and it will write\.$/.exec(
      trimmed,
    );
  if (writeLineTooLong) {
    return translate("ui.vbide.host.write.lineTooLong", {
      component: writeLineTooLong[1]!,
      line: writeLineTooLong[2]!,
      length: writeLineTooLong[3]!,
      max: writeLineTooLong[4]!,
    });
  }
  const writeTooManyLines =
    /^(.+?) was not written: ([\d,]+) lines is past the ([\d,]+) the editor holds in one module, and it faults rather than refuses\. Split the module and it will write\.$/.exec(
      trimmed,
    );
  if (writeTooManyLines) {
    return translate("ui.vbide.host.write.tooManyLines", {
      component: writeTooManyLines[1]!,
      lines: writeTooManyLines[2]!,
      max: writeTooManyLines[3]!,
    });
  }
  const testCouldNotRun = /^(.+) could not be run:\s*(.+)$/.exec(trimmed);
  if (testCouldNotRun) {
    return translate("ui.vbide.host.tests.couldNotRun", {
      file: testCouldNotRun[1]!,
      error: localizeHostMessage(testCouldNotRun[2]!, translate),
    });
  }
  const testAssertMissingInstall =
    /^the (\S+) module is not installed in (.+?) - install it first(?: \(tests\?action=install\))?$/i.exec(
      trimmed,
    );
  if (testAssertMissingInstall) {
    return translate("ui.vbide.host.tests.assertMissingInstallFirst", {
      module: testAssertMissingInstall[1]!,
      file: testAssertMissingInstall[2]!,
    });
  }
  const testAssertMissing = /^the (\S+) module is not installed in (.+)$/i.exec(trimmed);
  if (testAssertMissing) {
    return translate("ui.vbide.host.tests.assertMissing", {
      module: testAssertMissing[1]!,
      file: testAssertMissing[2]!,
    });
  }
  const testAssertOutdatedReinstall =
    /^the (\S+) module is out of date in (.+?) - reinstall it first(?: \(tests\?action=install\))?$/i.exec(
      trimmed,
    );
  if (testAssertOutdatedReinstall) {
    return translate("ui.vbide.host.tests.assertOutdatedReinstallFirst", {
      module: testAssertOutdatedReinstall[1]!,
      file: testAssertOutdatedReinstall[2]!,
    });
  }
  const testAssertOutdated = /^the (\S+) module is out of date in (.+)$/i.exec(trimmed);
  if (testAssertOutdated) {
    return translate("ui.vbide.host.tests.assertOutdated", {
      module: testAssertOutdated[1]!,
      file: testAssertOutdated[2]!,
    });
  }
  const testInvalidId =
    /^'(.+)' is not a name the generated runner can spell; rename the module or procedure\.$/i.exec(
      trimmed,
    );
  if (testInvalidId) {
    return translate("ui.vbide.host.tests.invalidRunnerIdentifier", { id: testInvalidId[1]! });
  }
  const testNotRunRefused = /^Not run: the project would not run anything\.\s*(.+)$/.exec(trimmed);
  if (testNotRunRefused) {
    return translate("ui.vbide.host.tests.notRunProjectRefused", {
      refusal: localizeHostMessage(testNotRunRefused[1]!, translate),
    });
  }
  const testNotResult = /^The runner answered something that is not a result:\s*(.+)$/.exec(
    trimmed,
  );
  if (testNotResult) {
    return translate("ui.vbide.host.tests.notAResult", { answer: testNotResult[1]! });
  }
  const testVbaErrorFrom = /^VBA error (-?\d+) from ([^:]+):\s*([\s\S]+)$/.exec(trimmed);
  if (testVbaErrorFrom) {
    return translate("ui.vbide.host.tests.vbaErrorFromSource", {
      number: testVbaErrorFrom[1]!,
      source: testVbaErrorFrom[2]!,
      message: localizeHostMessage(testVbaErrorFrom[3]!, translate),
    });
  }
  const testExpectedErrNone = /^Expected VBA error (\S+), but no error was raised\.$/.exec(trimmed);
  if (testExpectedErrNone) {
    return translate("ui.vbide.host.tests.expectedErrorNone", {
      expected: testExpectedErrNone[1]!,
    });
  }
  const testExpectedAnyAssert = /^Expected a VBA error, but an assertion failed:\s*([\s\S]+)$/.exec(
    trimmed,
  );
  if (testExpectedAnyAssert) {
    return translate("ui.vbide.host.tests.expectedAnyErrorAssertFailed", {
      message: testExpectedAnyAssert[1]!,
    });
  }
  const testExpectedErrAssert =
    /^Expected VBA error (\S+), but an assertion failed:\s*([\s\S]+)$/.exec(trimmed);
  if (testExpectedErrAssert) {
    return translate("ui.vbide.host.tests.expectedErrorAssertFailed", {
      expected: testExpectedErrAssert[1]!,
      message: testExpectedErrAssert[2]!,
    });
  }
  const testExpectedNoNum =
    /^Expected VBA error (\S+), but got a failure without a VBA error number:\s*([\s\S]+)$/.exec(
      trimmed,
    );
  if (testExpectedNoNum) {
    return translate("ui.vbide.host.tests.expectedErrorNoNumber", {
      expected: testExpectedNoNum[1]!,
      message: localizeHostMessage(testExpectedNoNum[2]!, translate),
    });
  }
  const testExpectedWrongNum =
    /^Expected VBA error (\S+), but got VBA error (-?\d+):\s*([\s\S]+)$/.exec(trimmed);
  if (testExpectedWrongNum) {
    return translate("ui.vbide.host.tests.expectedErrorWrongNumber", {
      expected: testExpectedWrongNum[1]!,
      number: testExpectedWrongNum[2]!,
      message: localizeHostMessage(testExpectedWrongNum[3]!, translate),
    });
  }
  const testExpectedFailureReason = /^Expected failure did not occur:\s*([\s\S]+)$/.exec(trimmed);
  if (testExpectedFailureReason) {
    return translate("ui.vbide.host.tests.expectedFailureDidNotOccurReason", {
      reason: testExpectedFailureReason[1]!,
    });
  }
  const testRunnerRefused = /^The project would not accept the (.+) module\.$/.exec(trimmed);
  if (testRunnerRefused) {
    return translate("ui.vbide.host.tests.runnerModuleRefused", { name: testRunnerRefused[1]! });
  }
  const pqOnlyExcelHost = /^Power Query is only available in Excel \(current host: (.+)\)\.$/.exec(
    trimmed,
  );
  if (pqOnlyExcelHost) {
    return translate("ui.vbide.host.pq.onlyInExcelHost", { host: pqOnlyExcelHost[1]! });
  }
  const pqProjectNamedNotFound = /^Workbook project '(.+)' was not found\.$/.exec(trimmed);
  if (pqProjectNamedNotFound) {
    return translate("ui.vbide.host.pq.projectNamedNotFound", {
      project: pqProjectNamedNotFound[1]!,
    });
  }
  const pqWorkbookUnreachable = /^Workbook '(.+)' could not be reached in Excel\.$/.exec(trimmed);
  if (pqWorkbookUnreachable) {
    return translate("ui.vbide.host.pq.workbookUnreachable", {
      workbook: pqWorkbookUnreachable[1]!,
    });
  }
  const pqNotFoundInWorkbook = /^Query '(.+)' was not found in '(.+)'\.$/.exec(trimmed);
  if (pqNotFoundInWorkbook) {
    return translate("ui.vbide.host.pq.queryNotFoundInWorkbook", {
      name: pqNotFoundInWorkbook[1]!,
      workbook: pqNotFoundInWorkbook[2]!,
    });
  }
  const pqNotFound = /^Query '(.+)' was not found\.$/.exec(trimmed);
  if (pqNotFound) {
    return translate("ui.vbide.host.pq.queryNotFound", { name: pqNotFound[1]! });
  }
  const pqAlreadyExists = /^A query named '(.+)' already exists in '(.+)'\.$/.exec(trimmed);
  if (pqAlreadyExists) {
    return translate("ui.vbide.host.pq.queryAlreadyExists", {
      name: pqAlreadyExists[1]!,
      workbook: pqAlreadyExists[2]!,
    });
  }
  const pqConnectionOnly =
    /^Query '(.+)' is connection-only \(not loaded to a worksheet or Data Model\)\. Run Live Eval to preview it\.$/.exec(
      trimmed,
    );
  if (pqConnectionOnly) {
    return translate("ui.vbide.host.pq.previewConnectionOnly", { name: pqConnectionOnly[1]! });
  }
  const pqInspectFailed = /^Could not inspect Workbook\.Queries:\s*(.+)$/.exec(trimmed);
  if (pqInspectFailed) {
    return translate("ui.vbide.host.pq.previewInspectQueriesFailed", {
      error: pqInspectFailed[1]!,
    });
  }
  const pqReadQueryFailed = /^Could not read query '(.+)':\s*(.+)$/.exec(trimmed);
  if (pqReadQueryFailed) {
    return translate("ui.vbide.host.pq.previewReadQueryFailed", {
      name: pqReadQueryFailed[1]!,
      error: pqReadQueryFailed[2]!,
    });
  }
  const pqParsePayloadFailed = /^Could not parse Mashup preview payload:\s*(.+)$/.exec(trimmed);
  if (pqParsePayloadFailed) {
    return translate("ui.vbide.host.pq.previewParsePayloadFailed", {
      error: pqParsePayloadFailed[1]!,
    });
  }
  const pqInvalidCell = /^Invalid destination cell '(.+)'\.$/.exec(trimmed);
  if (pqInvalidCell) {
    return translate("ui.vbide.host.pq.invalidDestinationCell", { cell: pqInvalidCell[1]! });
  }
  const pqActionGeneric = /^Power Query '(.+)' failed\.$/.exec(trimmed);
  if (pqActionGeneric) {
    return translate("ui.vbide.host.pq.actionFailedGeneric", { action: pqActionGeneric[1]! });
  }
  const immediateTooLong =
    /^Enter one Immediate line, at most (\d+) characters, without control characters\.$/.exec(
      trimmed,
    );
  if (immediateTooLong) {
    return translate("ui.vbide.host.immediate.lineTooLong", { max: immediateTooLong[1]! });
  }
  const immediateAnsi =
    /^This machine's VBA Immediate window cannot accept (.+) \(outside the active Windows ANSI code page\)\.$/.exec(
      trimmed,
    );
  if (immediateAnsi) {
    return translate("ui.vbide.host.immediate.ansiNotSupported", {
      character: immediateAnsi[1]!,
    });
  }
  const ansiUntouched =
    /^(.+?): this machine's VBA cannot store (.+), on line (\d+)\. (Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) converts it on the way in, so the module would not hold what was written\. Nothing was written and the file on disk is untouched\.$/.exec(
      trimmed,
    );
  if (ansiUntouched) {
    return translate("ui.vbide.host.ansi.cannotStoreUntouched", {
      component: ansiUntouched[1]!,
      character: ansiUntouched[2]!,
      line: ansiUntouched[3]!,
      host: ansiUntouched[4]!,
    });
  }
  const ansiRollbackFailed =
    /^(.+?): this machine's VBA cannot store (.+), on line (\d+)\. (Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) converts it on the way in, so the module would not hold what was written\. Nothing was written, and the module could NOT be put back\.$/.exec(
      trimmed,
    );
  if (ansiRollbackFailed) {
    return translate("ui.vbide.host.ansi.cannotStoreRollbackFailed", {
      component: ansiRollbackFailed[1]!,
      character: ansiRollbackFailed[2]!,
      line: ansiRollbackFailed[3]!,
      host: ansiRollbackFailed[4]!,
    });
  }
  const ansiCannotStore =
    /^(.+?): this machine's VBA cannot store (.+), on line (\d+)\. (Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) converts it on the way in, so the module would not hold what was written\.$/.exec(
      trimmed,
    );
  if (ansiCannotStore) {
    return translate("ui.vbide.host.ansi.cannotStore", {
      component: ansiCannotStore[1]!,
      character: ansiCannotStore[2]!,
      line: ansiCannotStore[3]!,
      host: ansiCannotStore[4]!,
    });
  }
  const hostDesignMode =
    /^(Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) is in design mode, so that command is greyed\. Press Design Mode to leave it\.$/.exec(
      trimmed,
    );
  if (hostDesignMode) {
    return translate("ui.vbide.host.commands.excelInDesignMode", { host: hostDesignMode[1]! });
  }
  const hostDesignModeStuck =
    /^(Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) is in design mode and will not leave it, so that command is greyed\. That usually means this (?:workbook's|file's) macros are disabled - close it and reopen it with macros enabled\.$/.exec(
      trimmed,
    );
  if (hostDesignModeStuck) {
    return translate("ui.vbide.host.commands.excelInDesignModeStuck", {
      host: hostDesignModeStuck[1]!,
    });
  }
  const pollDesignModeStuck =
    /^(Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) would not leave design mode\. That usually means this (?:workbook's|file's) macros are disabled - nothing will run and Reset stays greyed until it is closed and reopened with macros enabled\.$/.exec(
      trimmed,
    );
  if (pollDesignModeStuck) {
    return translate("ui.vbide.host.commands.designModeStuck", {
      host: pollDesignModeStuck[1]!,
    });
  }
  const pollDesignModeEndedBreak =
    /^(Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) is now in design mode, which ended the run you had stopped\. Nothing will run, and Reset stays greyed, until you press Design Mode again\.$/.exec(
      trimmed,
    );
  if (pollDesignModeEndedBreak) {
    return translate("ui.vbide.host.commands.designModeEndedBreak", {
      host: pollDesignModeEndedBreak[1]!,
    });
  }
  const pollDesignModeEntered =
    /^(Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) is now in design mode\. Nothing will run, and Reset, Break and Step Out stay greyed, until you press Design Mode again\.$/.exec(
      trimmed,
    );
  if (pollDesignModeEntered) {
    return translate("ui.vbide.host.commands.designModeEntered", {
      host: pollDesignModeEntered[1]!,
    });
  }
  const pollDesignModeLeft =
    /^(Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) has left design mode\. Code will run again\.$/.exec(
      trimmed,
    );
  if (pollDesignModeLeft) {
    return translate("ui.vbide.host.commands.designModeLeft", { host: pollDesignModeLeft[1]! });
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
    return translate("ui.vbide.host.scm.checkoutFailed", {
      error: localizeHostMessage(checkoutFailed[1]!, translate),
    });
  }
  const pullFailed = /^pull failed:\s*(.+)$/i.exec(trimmed);
  if (pullFailed) {
    return translate("ui.vbide.host.scm.pullFailed", {
      error: localizeHostMessage(pullFailed[1]!, translate),
    });
  }
  const refNoCommit = /^(.+) names no commit in (.+)$/i.exec(trimmed);
  if (refNoCommit) {
    return translate("ui.vbide.host.scm.refNoCommit", {
      ref: refNoCommit[1]!,
      root: refNoCommit[2]!,
    });
  }
  const scmNotInRefLive = /^(.+) is not in (.+); every line is live$/i.exec(trimmed);
  if (scmNotInRefLive) {
    return translate("ui.vbide.host.scm.notInRefEveryLineLive", {
      module: scmNotInRefLive[1]!,
      ref: scmNotInRefLive[2]!,
    });
  }
  const scmNotInProjectRef = /^(.+) is not in the project; every line is at (.+)$/i.exec(trimmed);
  if (scmNotInProjectRef) {
    return translate("ui.vbide.host.scm.notInProjectEveryLineAtRef", {
      module: scmNotInProjectRef[1]!,
      ref: scmNotInProjectRef[2]!,
    });
  }
  const scmAtRefEditor = /^(.+) at (\S+) against the editor$/i.exec(trimmed);
  if (scmAtRefEditor) {
    return translate("ui.vbide.host.scm.moduleAtRefAgainstEditor", {
      module: scmAtRefEditor[1]!,
      ref: scmAtRefEditor[2]!,
    });
  }
  const scmCannotReaddKind =
    /^(.+) is a ([^;\s]+) and is not in the project; a \2 cannot be re-added from its code alone\.$/i.exec(
      trimmed,
    );
  if (scmCannotReaddKind) {
    return translate("ui.vbide.host.scm.cannotReaddKindFromCode", {
      module: scmCannotReaddKind[1]!,
      kind: scmCannotReaddKind[2]!,
    });
  }
  const syncSkippedMissingForm =
    /^(.+?): skipped, because the form itself is not in the project\.$/i.exec(trimmed);
  if (syncSkippedMissingForm) {
    return translate("ui.vbide.host.sync.skippedMissingForm", {
      module: syncSkippedMissingForm[1]!,
    });
  }
  const syncSkippedMissingSidecar = /^(.+?): skipped, because (.+) is not in the folder\.$/i.exec(
    trimmed,
  );
  if (syncSkippedMissingSidecar) {
    return translate("ui.vbide.host.sync.skippedMissingSidecar", {
      module: syncSkippedMissingSidecar[1]!,
      sidecar: syncSkippedMissingSidecar[2]!,
    });
  }
  const syncSkippedCannotCreateKind =
    /^(.+?): skipped, because a (.+) cannot be created from source\.$/i.exec(trimmed);
  if (syncSkippedCannotCreateKind) {
    return translate("ui.vbide.host.sync.skippedCannotCreateKind", {
      module: syncSkippedCannotCreateKind[1]!,
      kind: syncSkippedCannotCreateKind[2]!,
    });
  }
  const syncWarnMissingSidecar =
    /^This form names (.+), which is not in the folder\. That file holds its controls, so the form cannot be created without it\. Add the form first and this will update its code\.$/i.exec(
      trimmed,
    );
  if (syncWarnMissingSidecar) {
    return translate("ui.vbide.host.sync.warnFormMissingSidecar", {
      sidecar: syncWarnMissingSidecar[1]!,
    });
  }
  const syncDesignOmitted = /^(.+?): design omitted \((.+)\)$/.exec(trimmed);
  if (syncDesignOmitted) {
    return translate("ui.vbide.host.sync.designOmitted", {
      module: syncDesignOmitted[1]!,
      reason: localizeHostMessage(syncDesignOmitted[2]!, translate),
    });
  }
  const syncDesignSkipped = /^(.+?): design skipped \((.+)\)$/.exec(trimmed);
  if (syncDesignSkipped) {
    return translate("ui.vbide.host.sync.designSkipped", {
      module: syncDesignSkipped[1]!,
      reason: localizeHostMessage(syncDesignSkipped[2]!, translate),
    });
  }
  const syncWarnDuplicate =
    /^Duplicate module '(.+)' exists in multiple paths \((.+)\)\. Remove the duplicate file before importing\.$/i.exec(
      trimmed,
    );
  if (syncWarnDuplicate) {
    return translate("ui.vbide.host.sync.warnDuplicateModule", {
      module: syncWarnDuplicate[1]!,
      paths: syncWarnDuplicate[2]!,
    });
  }
  const syncWarnFolderMismatch = /^Disk folder \((.+)\) differs from '@Folder \((.+)\)\.$/i.exec(
    trimmed,
  );
  if (syncWarnFolderMismatch) {
    return translate("ui.vbide.host.sync.warnFolderMismatch", {
      disk: syncWarnFolderMismatch[1]!,
      annotated: syncWarnFolderMismatch[2]!,
    });
  }
  const syncFileOutside = /^(.+) does not name a file in this folder$/i.exec(trimmed);
  if (syncFileOutside) {
    return translate("ui.vbide.host.sync.fileOutsideFolder", { file: syncFileOutside[1]! });
  }
  const syncFileNotInFolder = /^(.+) is not in the folder any more$/i.exec(trimmed);
  if (syncFileNotInFolder) {
    return translate("ui.vbide.host.sync.fileNotInFolderAnymore", {
      file: syncFileNotInFolder[1]!,
    });
  }
  const syncSidecarOutside = /^(.+) names (.+), which is outside the folder$/i.exec(trimmed);
  if (syncSidecarOutside) {
    return translate("ui.vbide.host.sync.sidecarOutsideFolder", {
      file: syncSidecarOutside[1]!,
      sidecar: syncSidecarOutside[2]!,
    });
  }
  const syncSidecarNotInFolder = /^(.+) names (.+), which is not in the folder$/i.exec(trimmed);
  if (syncSidecarNotInFolder) {
    return translate("ui.vbide.host.sync.sidecarNotInFolder", {
      file: syncSidecarNotInFolder[1]!,
      sidecar: syncSidecarNotInFolder[2]!,
    });
  }
  const syncImportedFormMissing =
    /^the editor imported (.+) but no form named (.+) appeared$/i.exec(trimmed);
  if (syncImportedFormMissing) {
    return translate("ui.vbide.host.sync.importedFormNotAppeared", {
      file: syncImportedFormMissing[1]!,
      module: syncImportedFormMissing[2]!,
    });
  }
  const syncImportedFormLog = /^(.+?) \((.+)\) - the editor's log says:\s*(.+)$/i.exec(trimmed);
  if (syncImportedFormLog) {
    return translate("ui.vbide.host.sync.importedFormErrorWithLog", {
      file: syncImportedFormLog[1]!,
      error: localizeHostMessage(syncImportedFormLog[2]!, translate),
      log: syncImportedFormLog[3]!,
    });
  }
  const syncImportedLeftBehind = /^(.+) An imported (\S+) was left in the project\.$/i.exec(
    trimmed,
  );
  if (syncImportedLeftBehind) {
    return translate("ui.vbide.host.sync.importedModuleLeftBehind", {
      refused: localizeHostMessage(syncImportedLeftBehind[1]!, translate),
      module: syncImportedLeftBehind[2]!,
    });
  }
  const moduleNotInRef = /^([^\s:;,.]+) is not in ([^\s;,.]+)$/i.exec(trimmed);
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
  const modNoneToRemoveIn = /^There is no module named (.+) to remove in (.+)\.$/i.exec(trimmed);
  if (modNoneToRemoveIn) {
    return translate("ui.vbide.host.components.noneToRemoveIn", {
      module: modNoneToRemoveIn[1]!,
      project: modNoneToRemoveIn[2]!,
    });
  }
  const modNoneToRemove = /^There is no module named (.+) to remove\.$/i.exec(trimmed);
  if (modNoneToRemove) {
    return translate("ui.vbide.host.components.noneToRemove", {
      module: modNoneToRemove[1]!,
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
  const localizeAttrWhenEarly = (rawWhen: string): string => {
    const lower = rawWhen.trim().toLowerCase();
    if (lower === "before saving") {
      return translate("ui.vbide.host.attributes.whenBeforeSaving");
    }
    if (lower === "after the import") {
      return translate("ui.vbide.host.attributes.whenAfterImport");
    }
    return rawWhen.trim();
  };
  const attrNotWrittenEarly = /^Annotations not written ([^:]+):\s*(.+)$/.exec(trimmed);
  if (attrNotWrittenEarly) {
    return translate("ui.vbide.host.attributes.notWritten", {
      when: localizeAttrWhenEarly(attrNotWrittenEarly[1]!),
      refusals: localizeHostMessage(attrNotWrittenEarly[2]!, translate),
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
      refused: localizeHostMessage(savedTextRestoreFailed[1]!, translate),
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
    return translate("ui.vbide.host.components.insertFailed", {
      error: localizeHostMessage(compInsertFailed[1]!, translate),
    });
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
      refused: localizeHostMessage(exportedCouldNotRemove[3]!, translate),
    });
  }
  const belongsWorkbook =
    /^(.+) belongs to the (?:workbook|host file) and cannot be removed\.$/.exec(trimmed);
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
      error: localizeHostMessage(exportFailedNotRemoved[2]!, translate),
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
      error: localizeHostMessage(exportFailed[2]!, translate),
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
      error: localizeHostMessage(copyFailed[3]!, translate),
    });
  }
  const savedRefMap = /^Saved reference map to (.+)\.$/.exec(trimmed);
  if (savedRefMap) {
    return translate("ui.vbide.host.components.savedRefMap", { file: savedRefMap[1]! });
  }
  const saveRefMapFailed = /^Could not save reference map \((.+)\)\.$/.exec(trimmed);
  if (saveRefMapFailed) {
    return translate("ui.vbide.host.components.saveRefMapFailed", {
      error: localizeHostMessage(saveRefMapFailed[1]!, translate),
    });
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
      error: localizeHostMessage(controlMoveFailed[2]!, translate),
    });
  }
  const propSetFailed = /^([^.\s]+)\.([^\s]+) could not be set:\s*(.+)$/.exec(trimmed);
  if (propSetFailed) {
    return translate("ui.vbide.host.designer.propertySetFailed", {
      control: propSetFailed[1]!,
      property: propSetFailed[2]!,
      error: localizeHostMessage(propSetFailed[3]!, translate),
    });
  }
  const eventHandlerRefused = /^The event handler could not be written:\s*(.+)$/.exec(trimmed);
  if (eventHandlerRefused) {
    return translate("ui.vbide.host.designer.eventHandlerWriteRefused", {
      refused: localizeHostMessage(eventHandlerRefused[1]!, translate),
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
  const attrRemovedFrom =
    /^Removed from (.+?):\s*(.+)\. Save the (?:workbook|file) to keep it\.$/.exec(trimmed);
  if (attrRemovedFrom) {
    return translate("ui.vbide.host.attributes.removedFrom", {
      module: attrRemovedFrom[1]!,
      changes: attrRemovedFrom[2]!,
    });
  }
  const attrPredeclared =
    /^(.+) is a predeclared class now: '@PredeclaredId added and applied\. Save the (?:workbook|file) to keep it\.$/.exec(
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
      skipped: localizeHostMessage(attrAlreadyMatchSkipped[2]!, translate),
    });
  }
  const attrAlreadyMatch = /^(.+)'s attributes already match its annotations\.$/.exec(trimmed);
  if (attrAlreadyMatch) {
    return translate("ui.vbide.host.attributes.alreadyMatch", { module: attrAlreadyMatch[1]! });
  }
  const attrAppliedSkipped =
    /^Applied to (.+?):\s*(.+)\. Save the (?:workbook|file) to keep it\. Skipped:\s*(.+)$/.exec(
      trimmed,
    );
  if (attrAppliedSkipped) {
    return translate("ui.vbide.host.attributes.appliedToSkipped", {
      module: attrAppliedSkipped[1]!,
      changes: attrAppliedSkipped[2]!,
      skipped: localizeHostMessage(attrAppliedSkipped[3]!, translate),
    });
  }
  const attrApplied = /^Applied to (.+?):\s*(.+)\. Save the (?:workbook|file) to keep it\.$/.exec(
    trimmed,
  );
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
  const localizeAttrWhen = (rawWhen: string): string => {
    const lower = rawWhen.trim().toLowerCase();
    if (lower === "before saving") {
      return translate("ui.vbide.host.attributes.whenBeforeSaving");
    }
    if (lower === "after the import") {
      return translate("ui.vbide.host.attributes.whenAfterImport");
    }
    return rawWhen.trim();
  };
  const attrWrittenInto =
    /^Annotations written into (.+) (before saving|after the import)\.$/.exec(trimmed) ??
    /^Annotations written into (.+) ([^.\s]+(?:\s+[^.\s]+)?)\.$/.exec(trimmed);
  if (attrWrittenInto) {
    return translate("ui.vbide.host.attributes.writtenInto", {
      written: attrWrittenInto[1]!,
      when: localizeAttrWhen(attrWrittenInto[2]!),
    });
  }
  const refAdded =
    /^(.+) is referenced by this project now\. Save the (?:workbook|file) to keep it\.$/.exec(
      trimmed,
    );
  if (refAdded) {
    return translate("ui.vbide.host.references.added", { library: refAdded[1]! });
  }
  const refAlready = /^This project already references (.+)\.$/.exec(trimmed);
  if (refAlready) {
    return translate("ui.vbide.host.references.alreadyReferenced", { library: refAlready[1]! });
  }
  const refUnknownLib = /^'(.+)' is not a library this editor can add\.$/.exec(trimmed);
  if (refUnknownLib) {
    return translate("ui.vbide.host.references.unknownLibrary", { library: refUnknownLib[1]! });
  }
  const refProjectNotOpen =
    /^There is no open VBA project named '(.+)', so (.+) was not added\.$/.exec(trimmed);
  if (refProjectNotOpen) {
    return translate("ui.vbide.host.references.projectNotOpenNotAdded", {
      project: refProjectNotOpen[1]!,
      library: refProjectNotOpen[2]!,
    });
  }
  const refNoList =
    /^This project does not expose a reference list, so (.+) cannot be added\.$/.exec(trimmed);
  if (refNoList) {
    return translate("ui.vbide.host.references.noReferenceList", { library: refNoList[1]! });
  }
  const refAddFailed = /^(.+) could not be added:\s*(.+)$/.exec(trimmed);
  if (refAddFailed) {
    return translate("ui.vbide.host.references.addFailed", {
      library: refAddFailed[1]!,
      error: localizeHostMessage(refAddFailed[2]!, translate),
    });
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
    /^(?:XLIDE|xlide) (\S+) will not be offered again\. Check for [Uu]pdates is under Settings on the toolbar\.$/.exec(
      trimmed,
    );
  if (skippedUpdate) {
    return translate("ui.vbide.host.updates.skippedVersion", { version: skippedUpdate[1]! });
  }
  const installingClosing =
    /^Installing (?:XLIDE|xlide) (\S+)\. (Excel|Word|PowerPoint|Access|Outlook|Visio|Project|Office) is about to close\.$/.exec(
      trimmed,
    );
  if (installingClosing) {
    return translate("ui.vbide.host.updates.installingClosing", {
      version: installingClosing[1]!,
      host: installingClosing[2]!,
    });
  }
  const installerStartFailed = /^the installer could not be started:\s*(.+)$/i.exec(trimmed);
  if (installerStartFailed) {
    return translate("ui.vbide.host.updates.installerStartFailed", {
      error: installerStartFailed[1]!,
    });
  }
  const installerWatchFailed = /^Could not watch the installer process:\s*(.+)$/i.exec(trimmed);
  if (installerWatchFailed) {
    return translate("ui.vbide.host.updates.installerWatchFailed", {
      error: installerWatchFailed[1]!,
    });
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
    return translate("ui.vbide.host.scm.identityWriteFailed", {
      error: localizeHostMessage(scmIdentityFailed[1]!, translate),
    });
  }
  const scmRemoteAddFailed = /^the remote could not be added:\s*(.+)$/i.exec(trimmed);
  if (scmRemoteAddFailed) {
    return translate("ui.vbide.host.scm.remoteAddFailed", {
      error: localizeHostMessage(scmRemoteAddFailed[1]!, translate),
    });
  }
  const scmRemoteRepointFailed = /^the remote could not be re-pointed:\s*(.+)$/i.exec(trimmed);
  if (scmRemoteRepointFailed) {
    return translate("ui.vbide.host.scm.remoteRepointFailed", {
      error: localizeHostMessage(scmRemoteRepointFailed[1]!, translate),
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
    return translate("ui.vbide.host.scm.abortFailed", {
      error: localizeHostMessage(scmAbortFailed[1]!, translate),
    });
  }
  const scmInvalidBranch = /^'(.+)' is not a valid branch name$/i.exec(trimmed);
  if (scmInvalidBranch) {
    return translate("ui.vbide.host.scm.invalidBranchName", { name: scmInvalidBranch[1]! });
  }
  const scmBranchFailed = /^the branch could not be made:\s*(.+)$/i.exec(trimmed);
  if (scmBranchFailed) {
    return translate("ui.vbide.host.scm.branchCreateFailed", {
      error: localizeHostMessage(scmBranchFailed[1]!, translate),
    });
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
  const bareNoModule = /^no module named (.+)$/i.exec(trimmed);
  if (bareNoModule) {
    return translate("ui.vbide.host.attributes.moduleNotFound", {
      module: bareNoModule[1]!,
    });
  }
  const scmBlameFailed = /^blame failed:\s*(.+)$/i.exec(trimmed);
  if (scmBlameFailed) {
    return translate("ui.vbide.host.scm.blameFailed", {
      error: localizeHostMessage(scmBlameFailed[1]!, translate),
    });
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
      error: localizeHostMessage(scmActionFailed[2]!, translate),
    });
  }
  const scmArgDash = /^(\S+)= cannot begin with a dash; git would read it as an option$/i.exec(
    trimmed,
  );
  if (scmArgDash) {
    return translate("ui.vbide.host.scm.argCannotStartWithDash", { what: scmArgDash[1]! });
  }
  if (/^\S+ needs module=<name>$/i.test(trimmed)) {
    return translate("ui.vbide.host.scm.requestUnreadable");
  }
  const scmInitOnBranch = /^initialised a repository in (.+), on (.+)$/i.exec(trimmed);
  if (scmInitOnBranch) {
    return translate("ui.vbide.host.scm.initializedRepoOnBranch", {
      folder: scmInitOnBranch[1]!,
      branch: scmInitOnBranch[2]!,
    });
  }
  const scmInitPlain = /^initialised a repository in (.+)$/i.exec(trimmed);
  if (scmInitPlain) {
    return translate("ui.vbide.host.scm.initializedRepo", { folder: scmInitPlain[1]! });
  }
  const scmBlameCounts = /^(\d+) committed line\(s\), (\d+) not$/i.exec(trimmed);
  if (scmBlameCounts) {
    return translate("ui.vbide.host.scm.blameLineCounts", {
      committed: scmBlameCounts[1]!,
      uncommitted: scmBlameCounts[2]!,
    });
  }
  const scmUndidCommit = /^undid (\S+):\s*(.+); its changes are back in the rows$/i.exec(trimmed);
  if (scmUndidCommit) {
    return translate("ui.vbide.host.scm.undidCommit", {
      short: scmUndidCommit[1]!,
      subject: scmUndidCommit[2]!,
    });
  }
  const scmCheckoutSkipped =
    /^(.+); skipped import because code is running or paused in the debugger$/i.exec(trimmed);
  if (scmCheckoutSkipped) {
    return translate("ui.vbide.host.scm.checkoutSkippedImport", {
      detail: localizeHostMessage(scmCheckoutSkipped[1]!, translate),
    });
  }
  const scmCheckedOut = /^checked out (.+)$/i.exec(trimmed);
  if (scmCheckedOut) {
    return translate("ui.vbide.host.scm.checkedOutRef", { ref: scmCheckedOut[1]! });
  }
  const scmBranchMultiRemote =
    /^(.+) is a branch on (\d+) remotes \((.+)\); name the one to track$/i.exec(trimmed);
  if (scmBranchMultiRemote) {
    return translate("ui.vbide.host.scm.branchOnMultipleRemotes", {
      wanted: scmBranchMultiRemote[1]!,
      count: scmBranchMultiRemote[2]!,
      remotes: scmBranchMultiRemote[3]!,
    });
  }
  const scmExportedSummary = /^exported (.+?): (\d+) written, (\d+) removed, (\d+) failed$/i.exec(
    trimmed,
  );
  if (scmExportedSummary) {
    return translate("ui.vbide.host.scm.exportedSummary", {
      display: scmExportedSummary[1]!,
      written: scmExportedSummary[2]!,
      removed: scmExportedSummary[3]!,
      failed: scmExportedSummary[4]!,
    });
  }
  const scmExportFailedDetail = /^the export failed:\s*(.+)$/i.exec(trimmed);
  if (scmExportFailedDetail) {
    return translate("ui.vbide.host.scm.exportFailedDetail", {
      error: localizeHostMessage(scmExportFailedDetail[1]!, translate),
    });
  }
  const scmAlreadyHoldsFrom = /^Already holds its text from (\S+)\.$/.exec(trimmed);
  if (scmAlreadyHoldsFrom) {
    return translate("ui.vbide.host.scm.alreadyHoldsTextFromCommit", {
      short: scmAlreadyHoldsFrom[1]!,
    });
  }
  const scmRestoreDetail =
    /^(.+?) from (\S+): (written|added|removed|renamed|restored|skipped|failed|unchanged)(?: - (.+))?$/.exec(
      trimmed,
    );
  if (scmRestoreDetail) {
    const didKeyMap: Readonly<Record<string, string>> = {
      written: "ui.vbide.changes.outcomeRestored",
      restored: "ui.vbide.changes.outcomeRestored",
      added: "ui.vbide.changes.outcomeAdded",
      removed: "ui.vbide.changes.outcomeDeleted",
      skipped: "ui.vbide.changes.outcomeSkipped",
      failed: "ui.vbide.changes.outcomeFailed",
      unchanged: "ui.vbide.changes.outcomeUnchanged",
    };
    const didKey = didKeyMap[scmRestoreDetail[3]!];
    const localizedDid = didKey ? translate(didKey) : scmRestoreDetail[3]!;
    if (scmRestoreDetail[4]) {
      return translate("ui.vbide.host.scm.restoreDetailWhy", {
        module: scmRestoreDetail[1]!,
        short: scmRestoreDetail[2]!,
        did: localizedDid,
        why: localizeHostMessage(scmRestoreDetail[4]!, translate),
      });
    }
    return translate("ui.vbide.host.scm.restoreDetail", {
      module: scmRestoreDetail[1]!,
      short: scmRestoreDetail[2]!,
      did: localizedDid,
    });
  }
  const scmRemoteUpdated = /^(.+) now points at (.+)$/.exec(trimmed);
  if (scmRemoteUpdated) {
    return translate("ui.vbide.host.scm.remoteUpdated", {
      name: scmRemoteUpdated[1]!,
      address: scmRemoteUpdated[2]!,
    });
  }
  const scmRemoteAdded = /^([^\s:]+) added:\s*(.+)$/.exec(trimmed);
  if (scmRemoteAdded) {
    return translate("ui.vbide.host.scm.remoteAdded", {
      name: scmRemoteAdded[1]!,
      address: scmRemoteAdded[2]!,
    });
  }
  const scmNothingToReport = /^([A-Za-z]+): nothing to report$/.exec(trimmed);
  if (scmNothingToReport) {
    return translate("ui.vbide.host.scm.nothingToReport", { action: scmNothingToReport[1]! });
  }
  const designerNotUserFormShort = /^(.+) is not a UserForm$/.exec(trimmed);
  if (designerNotUserFormShort) {
    return translate("ui.vbide.host.designer.notUserFormShort", {
      module: designerNotUserFormShort[1]!,
    });
  }
  const designerNoDesignerShort = /^(.+) has no designer$/.exec(trimmed);
  if (designerNoDesignerShort) {
    return translate("ui.vbide.host.designer.noDesignerShort", {
      module: designerNoDesignerShort[1]!,
    });
  }
  const pqInvalidSheetName = /^Invalid or unavailable worksheet name '(.+)':\s*(.+)$/.exec(trimmed);
  if (pqInvalidSheetName) {
    return translate("ui.vbide.host.pq.invalidWorksheetName", {
      name: pqInvalidSheetName[1]!,
      detail: localizeHostMessage(pqInvalidSheetName[2]!, translate),
    });
  }
  const releaseTagNotVersion = /^the release tag '(.+)' is not a version$/.exec(trimmed);
  if (releaseTagNotVersion) {
    return translate("ui.vbide.host.updates.tagNotVersion", { tag: releaseTagNotVersion[1]! });
  }
  const releaseAssetNoSize = /^the release's (.+) has no size$/.exec(trimmed);
  if (releaseAssetNoSize) {
    return translate("ui.vbide.host.updates.assetNoSize", { asset: releaseAssetNoSize[1]! });
  }
  const releaseAssetNoSha256 = /^the release's (.+) carries no sha256 digest$/.exec(trimmed);
  if (releaseAssetNoSha256) {
    return translate("ui.vbide.host.updates.assetNoSha256", { asset: releaseAssetNoSha256[1]! });
  }
  const releaseAssetWrongPath =
    /^the release's (.+) is not on the repository's download path$/.exec(trimmed);
  if (releaseAssetWrongPath) {
    return translate("ui.vbide.host.updates.assetWrongPath", {
      asset: releaseAssetWrongPath[1]!,
    });
  }
  const releaseNoAsset = /^the release has no (.+)$/.exec(trimmed);
  if (releaseNoAsset) {
    return translate("ui.vbide.host.updates.noAsset", { asset: releaseNoAsset[1]! });
  }
  const cleanEmptyHttpReason = (text: string): string =>
    text.replace(/\s{2,}/g, " ").replace(/\s+([.。।])$/, "$1");
  const feedHttpStatus = /^the release feed answered (\d+)(?:\s+(.*))?$/.exec(trimmed);
  if (feedHttpStatus) {
    return cleanEmptyHttpReason(
      translate("ui.vbide.host.updates.feedHttpStatus", {
        status: feedHttpStatus[1]!,
        reason: (feedHttpStatus[2] ?? "").trim(),
      }),
    );
  }
  const feedUnreachableDetail = /^the release feed could not be reached:\s*(.+)$/.exec(trimmed);
  if (feedUnreachableDetail) {
    return translate("ui.vbide.host.updates.feedUnreachableDetail", {
      detail: feedUnreachableDetail[1]!,
    });
  }
  const feedUnreadableDetail = /^the release feed could not be read:\s*(.+)$/.exec(trimmed);
  if (feedUnreadableDetail) {
    return translate("ui.vbide.host.updates.feedUnreadableDetail", {
      detail: feedUnreadableDetail[1]!,
    });
  }
  const downloadHttpStatus = /^the download answered (\d+)(?:\s+(.*))?$/.exec(trimmed);
  if (downloadHttpStatus) {
    return cleanEmptyHttpReason(
      translate("ui.vbide.host.updates.downloadHttpStatus", {
        status: downloadHttpStatus[1]!,
        reason: (downloadHttpStatus[2] ?? "").trim(),
      }),
    );
  }
  const downloadWrongSize =
    /^the download is ([0-9,]+) bytes where the release says ([0-9,]+)$/.exec(trimmed);
  if (downloadWrongSize) {
    return translate("ui.vbide.host.updates.downloadWrongSize", {
      actual: downloadWrongSize[1]!,
      expected: downloadWrongSize[2]!,
    });
  }
  const downloadTruncated = /^the download ended at ([0-9,]+) of ([0-9,]+) bytes$/.exec(trimmed);
  if (downloadTruncated) {
    return translate("ui.vbide.host.updates.downloadTruncated", {
      received: downloadTruncated[1]!,
      expected: downloadTruncated[2]!,
    });
  }
  const downloadFailedDetail = /^the download failed:\s*(.+)$/.exec(trimmed);
  if (downloadFailedDetail) {
    return translate("ui.vbide.host.updates.downloadFailedDetail", {
      detail: downloadFailedDetail[1]!,
    });
  }
  const downloadWriteFailedDetail = /^the download could not be written:\s*(.+)$/.exec(trimmed);
  if (downloadWriteFailedDetail) {
    return translate("ui.vbide.host.updates.downloadWriteFailedDetail", {
      detail: downloadWriteFailedDetail[1]!,
    });
  }
  const refactorWriteStoppedDetail =
    /^'(.+)' could not be written, so (?:the rename stopped there|the undo stopped there|it stopped there|the move stopped there|nothing was (?:inlined|extracted|encapsulated|implemented))\. (.+)$/.exec(
      trimmed,
    );
  if (refactorWriteStoppedDetail) {
    return translate("ui.vbide.host.refactor.writeStoppedDetail", {
      module: refactorWriteStoppedDetail[1]!,
      detail: localizeHostMessage(refactorWriteStoppedDetail[2]!, translate),
    });
  }
  const refactorWriteStopped =
    /^'(.+)' could not be written, so (?:the rename stopped there|the undo stopped there|it stopped there|the move stopped there|nothing was (?:inlined|extracted|encapsulated|implemented))\.$/.exec(
      trimmed,
    );
  if (refactorWriteStopped) {
    return translate("ui.vbide.host.refactor.writeStopped", {
      module: refactorWriteStopped[1]!,
    });
  }
  const writeNotWhileRunning =
    /^([^\r\n.]+?) was not written while the project is running\. Break or Reset the run, then write again\.$/.exec(
      trimmed,
    );
  if (writeNotWhileRunning) {
    return translate("ui.vbide.host.write.notWhileRunning", {
      component: writeNotWhileRunning[1]!,
    });
  }
  const writeNoCodeModule = /^([^\r\n.]+?) has no code module to write to\.?$/.exec(trimmed);
  if (writeNoCodeModule) {
    return translate("ui.vbide.host.write.noCodeModule", {
      component: writeNoCodeModule[1]!,
    });
  }
  const writeBreakResetGuard =
    /^([^\r\n.]+?) was not written while stopped: this edit may reset the debugger\. Keep debugging with the edit held in XLIDE, or Reset and apply it\.$/.exec(
      trimmed,
    );
  if (writeBreakResetGuard) {
    return translate("ui.vbide.host.write.breakResetGuard", {
      component: writeBreakResetGuard[1]!,
    });
  }
  const writeRefusedRestored =
    /^([^\r\n.]+?) was not written:\s*(.+)\. What it held before is back\.$/.exec(trimmed);
  if (writeRefusedRestored) {
    return translate("ui.vbide.host.write.refusedRestored", {
      component: writeRefusedRestored[1]!,
      detail: localizeHostMessage(writeRefusedRestored[2]!, translate),
    });
  }
  const writeRefusedNotRestored =
    /^([^\r\n.]+?) was not written:\s*(.+)\. Its previous text could NOT be restored\.$/.exec(
      trimmed,
    );
  if (writeRefusedNotRestored) {
    return translate("ui.vbide.host.write.refusedNotRestored", {
      component: writeRefusedNotRestored[1]!,
      detail: localizeHostMessage(writeRefusedNotRestored[2]!, translate),
    });
  }
  const writeFailed = /^([^\r\n.]+?) could not be written:\s*(.+)$/.exec(trimmed);
  if (writeFailed) {
    return translate("ui.vbide.host.write.failed", {
      component: writeFailed[1]!,
      detail: localizeHostMessage(writeFailed[2]!, translate),
    });
  }
  const rulesResetOverrides = /^Reset (\d+) rule override(s)? to defaults on this machine\.?$/.exec(
    trimmed,
  );
  if (rulesResetOverrides) {
    const key =
      Number(rulesResetOverrides[1]) === 1
        ? "ui.vbide.host.rules.resetOverridesOne"
        : "ui.vbide.host.rules.resetOverridesMany";
    return translate(key, { count: rulesResetOverrides[1]! });
  }
  const rulesUnknown = /^'(.+)' is not an analyzer rule; GET analysis lists them\.?$/.exec(trimmed);
  if (rulesUnknown) {
    return translate("ui.vbide.host.rules.unknownRule", { code: rulesUnknown[1]! });
  }
  const rulesUnknownSeverity =
    /^'(.+)' is not a severity; pass off, warning, error, information, or default to clear the override\.?$/.exec(
      trimmed,
    );
  if (rulesUnknownSeverity) {
    return translate("ui.vbide.host.rules.unknownSeverity", {
      severity: rulesUnknownSeverity[1]!,
    });
  }
  const rulesNoOverride =
    /^(\S+) cannot be changed: its default is (\S+) and the analyzer allows no override - most error rules mirror a VBE compile failure\.?$/.exec(
      trimmed,
    );
  if (rulesNoOverride) {
    return translate("ui.vbide.host.rules.cannotChangeNoOverride", {
      code: rulesNoOverride[1]!,
      defaultSeverity: rulesNoOverride[2]!,
    });
  }
  const rulesAllowed = /^(\S+) cannot be '(.+)'; the analyzer allows:\s*(.+)$/.exec(trimmed);
  if (rulesAllowed) {
    return translate("ui.vbide.host.rules.cannotChangeAllowed", {
      code: rulesAllowed[1]!,
      severity: rulesAllowed[2]!,
      allowed: rulesAllowed[3]!,
    });
  }
  const rulesAlreadyDefault = /^(\S+) already stands at its default \((.+)\)\.?$/.exec(trimmed);
  if (rulesAlreadyDefault) {
    return translate("ui.vbide.host.rules.alreadyDefault", {
      code: rulesAlreadyDefault[1]!,
      defaultSeverity: rulesAlreadyDefault[2]!,
    });
  }
  const rulesAlreadySet = /^(\S+) is already (\S+) on this machine\.?$/.exec(trimmed);
  if (rulesAlreadySet) {
    return translate("ui.vbide.host.rules.alreadySet", {
      code: rulesAlreadySet[1]!,
      severity: rulesAlreadySet[2]!,
    });
  }
  const rulesBackToDefault = /^(\S+) is back to its default \((.+)\) on this machine\.?$/.exec(
    trimmed,
  );
  if (rulesBackToDefault) {
    return translate("ui.vbide.host.rules.backToDefault", {
      code: rulesBackToDefault[1]!,
      defaultSeverity: rulesBackToDefault[2]!,
    });
  }
  const rulesSetEverywhere = /^(\S+) is (\S+) everywhere on this machine\.?$/.exec(trimmed);
  if (rulesSetEverywhere) {
    return translate("ui.vbide.host.rules.setEverywhere", {
      code: rulesSetEverywhere[1]!,
      severity: rulesSetEverywhere[2]!,
    });
  }
  const compCopiedToAs = /^Copied (.+) to (.+) as (.+)\.$/.exec(trimmed);
  if (compCopiedToAs) {
    return translate("ui.vbide.host.components.copiedToAs", {
      component: compCopiedToAs[1]!,
      project: compCopiedToAs[2]!,
      imported: compCopiedToAs[3]!,
    });
  }
  const compCopiedTo = /^Copied (.+) to (.+)\.$/.exec(trimmed);
  if (compCopiedTo) {
    return translate("ui.vbide.host.components.copiedTo", {
      component: compCopiedTo[1]!,
      project: compCopiedTo[2]!,
    });
  }
  const compRemoveNoList =
    /^(.+?) could not be removed: the project would not open its component list\.$/.exec(trimmed);
  if (compRemoveNoList) {
    return translate("ui.vbide.host.components.removeCouldNotOpenList", {
      module: compRemoveNoList[1]!,
    });
  }
  const compRemoveFailed = /^(.+?) could not be removed:\s*(.+)$/.exec(trimmed);
  if (compRemoveFailed) {
    return translate("ui.vbide.host.components.removeFailed", {
      module: compRemoveFailed[1]!,
      detail: localizeHostMessage(compRemoveFailed[2]!, translate),
    });
  }
  const propNotBool = /^([^:]+):\s*'(.+)' is not True or False\.$/.exec(trimmed);
  if (propNotBool) {
    return translate("ui.vbide.host.properties.notBool", {
      property: propNotBool[1]!,
      value: propNotBool[2]!,
    });
  }
  const propNotWholeNumber = /^([^:]+):\s*'(.+)' is not a whole number\.$/.exec(trimmed);
  if (propNotWholeNumber) {
    return translate("ui.vbide.host.properties.notWholeNumber", {
      property: propNotWholeNumber[1]!,
      value: propNotWholeNumber[2]!,
    });
  }
  const propNotNumber = /^([^:]+):\s*'(.+)' is not a number\.$/.exec(trimmed);
  if (propNotNumber) {
    return translate("ui.vbide.host.properties.notNumber", {
      property: propNotNumber[1]!,
      value: propNotNumber[2]!,
    });
  }
  const propCannotEditHere = /^([^:]+):\s*This property cannot be edited here\.$/.exec(trimmed);
  if (propCannotEditHere) {
    return translate("ui.vbide.host.properties.cannotEditHere", {
      property: propCannotEditHere[1]!,
    });
  }
  const refactorNothingToSuppress = /^Nothing named (.+) to suppress in\.$/.exec(trimmed);
  if (refactorNothingToSuppress) {
    return translate("ui.vbide.host.refactor.nothingToSuppress", {
      module: refactorNothingToSuppress[1]!,
    });
  }
  const refactorTextUnreadable = /^(.+)'s text could not be read\.$/.exec(trimmed);
  if (refactorTextUnreadable) {
    return translate("ui.vbide.host.refactor.textUnreadable", {
      module: refactorTextUnreadable[1]!,
    });
  }
  const refactorNoLineToSuppress = /^(.+) has no line (\d+) to suppress at\.$/.exec(trimmed);
  if (refactorNoLineToSuppress) {
    return translate("ui.vbide.host.refactor.noLineToSuppress", {
      module: refactorNoLineToSuppress[1]!,
      line: refactorNoLineToSuppress[2]!,
    });
  }
  if (
    /^There is nothing open to (?:work on|move from|inline in|extract from|encapsulate in|implement into)\.$/.test(
      trimmed,
    )
  ) {
    return translate("ui.vbide.host.refactor.nothingOpen");
  }
  if (
    /^The analyzer is not available, so nothing (?:changed|was moved|was inlined|was extracted|was changed|was written)\.$/.test(
      trimmed,
    )
  ) {
    return translate("ui.vbide.host.refactor.analyzerUnavailable");
  }
  if (
    /^The (?:parameter|move|value|expression|property|members|extraction) could not be worked out, so nothing changed\.$/.test(
      trimmed,
    )
  ) {
    return translate("ui.vbide.host.refactor.couldNotWorkOut");
  }
  if (
    /^The engine did not say what the modules? should hold, so nothing changed\.$/.test(trimmed)
  ) {
    return translate("ui.vbide.host.refactor.engineEmpty");
  }
  const refactorModuleNotFound = /^'(.+)' could not be found, so nothing was renamed\.$/.exec(
    trimmed,
  );
  if (refactorModuleNotFound) {
    return translate("ui.vbide.host.refactor.moduleNotFound", {
      module: refactorModuleNotFound[1]!,
    });
  }
  const refactorModuleRefused =
    /^The editor would not rename '(.+)', so nothing was renamed\.$/.exec(trimmed);
  if (refactorModuleRefused) {
    return translate("ui.vbide.host.refactor.moduleRenameRefused", {
      module: refactorModuleRefused[1]!,
    });
  }
  const refactorUndoRenameBackNotFound =
    /^'(.+)' could not be found, so it could not be renamed back to '(.+)'\.$/.exec(trimmed);
  if (refactorUndoRenameBackNotFound) {
    return translate("ui.vbide.host.refactor.undoRenameBackNotFound", {
      newName: refactorUndoRenameBackNotFound[1]!,
      oldName: refactorUndoRenameBackNotFound[2]!,
    });
  }
  const refactorUndoRenameBackRefused =
    /^The editor would not rename '(.+)' back to '(.+)'\.$/.exec(trimmed);
  if (refactorUndoRenameBackRefused) {
    return translate("ui.vbide.host.refactor.undoRenameBackRefused", {
      newName: refactorUndoRenameBackRefused[1]!,
      oldName: refactorUndoRenameBackRefused[2]!,
    });
  }
  const syncApplySummary = /^(\d+) changed, (\d+) skipped, (\d+) removed, (\d+) failed$/.exec(
    trimmed,
  );
  if (syncApplySummary) {
    return translate("ui.vbide.host.sync.applySummary", {
      changed: syncApplySummary[1]!,
      skipped: syncApplySummary[2]!,
      removed: syncApplySummary[3]!,
      failed: syncApplySummary[4]!,
    });
  }
  const engineStartFailedDetail =
    /^The analysis engine could not start\. Problems, references, and definitions are unavailable until it starts\. \((.+)\)$/.exec(
      trimmed,
    );
  if (engineStartFailedDetail) {
    return `${translate("ui.vbide.host.analysis.engineStartFailed")} (${engineStartFailedDetail[1]!})`;
  }
  const engineStoppedDetail =
    /^Analysis has stopped\. The problems listed are from the last pass and will not change\. (?:Use Retry Analysis in the Problems pane|Close and reopen the editor) to start it again\. \((.+)\)$/.exec(
      trimmed,
    );
  if (engineStoppedDetail) {
    return `${translate("ui.vbide.host.analysis.stopped")} (${engineStoppedDetail[1]!})`;
  }
  const syncFailedDetail = /^sync failed:\s*(.+)$/i.exec(trimmed);
  if (syncFailedDetail) {
    return translate("ui.vbide.host.sync.failedDetail", {
      detail: localizeHostMessage(syncFailedDetail[1]!, translate),
    });
  }
  const syncNotImportedUnwritten =
    /^(.+?) was not imported: it held edits you had not written yet, and importing would have replaced them\. They are written to the module now - review them, then import again\.$/.exec(
      trimmed,
    );
  if (syncNotImportedUnwritten) {
    return translate("ui.vbide.host.sync.notImportedUnwritten", {
      component: syncNotImportedUnwritten[1]!,
    });
  }
  const syncFolderLocked =
    /^Another (?:Excel|Office instance) is syncing this folder \((.+)\)\. Wait for it to finish, or choose a different folder\.$/.exec(
      trimmed,
    );
  if (syncFolderLocked) {
    const rawWho = syncFolderLocked[1]!;
    const who =
      rawWho.toLowerCase() === "another process"
        ? translate("ui.vbide.host.sync.anotherProcess")
        : rawWho;
    return translate("ui.vbide.host.sync.folderLocked", { who });
  }
  const syncImportedNotAppeared =
    /^the editor imported (.+) but no module named (.+) appeared$/i.exec(trimmed);
  if (syncImportedNotAppeared) {
    return translate("ui.vbide.host.sync.importedNotAppeared", {
      file: syncImportedNotAppeared[1]!,
      module: syncImportedNotAppeared[2]!,
    });
  }
  const syncFileParenError = /^(.+?\.(?:bas|cls|frm|form\.txt)) \((.+)\)$/.exec(trimmed);
  if (syncFileParenError) {
    const innerLocalized = localizeHostMessage(syncFileParenError[2]!, translate);
    if (innerLocalized !== syncFileParenError[2]!) {
      return `${syncFileParenError[1]} (${innerLocalized})`;
    }
  }
  const designerMarkupParseFailed =
    /^the markup did not parse, so nothing was applied:\s*(.+)$/.exec(trimmed);
  if (designerMarkupParseFailed) {
    return translate("ui.vbide.host.designer.markupParseFailed", {
      detail: designerMarkupParseFailed[1]!,
    });
  }
  const designerDuplicateControl =
    /^the name '(.+)' is used (\d+) times, so nothing was applied - a name is one control on a form$/.exec(
      trimmed,
    );
  if (designerDuplicateControl) {
    return translate("ui.vbide.host.designer.duplicateControlName", {
      name: designerDuplicateControl[1]!,
      count: designerDuplicateControl[2]!,
    });
  }
  const designerApplyStoppedPartial =
    /^stopped at:\s*(.+)\. What is listed here landed before the refusal\.$/.exec(trimmed);
  if (designerApplyStoppedPartial) {
    return translate("ui.vbide.host.designer.applyStoppedPartial", {
      detail: localizeHostMessage(designerApplyStoppedPartial[1]!, translate),
    });
  }
  const pqCreatedQuery = /^Created query '(.+)'\.$/.exec(trimmed);
  if (pqCreatedQuery) {
    return translate("ui.vbide.host.pq.createdQuery", { name: pqCreatedQuery[1]! });
  }
  const pqUpdatedQuery = /^Updated '(.+)'\.$/.exec(trimmed);
  if (pqUpdatedQuery) {
    return translate("ui.vbide.host.pq.updatedQuery", { name: pqUpdatedQuery[1]! });
  }
  const pqRenamedQuery = /^Renamed '(.+)' to '(.+)'\.$/.exec(trimmed);
  if (pqRenamedQuery) {
    return translate("ui.vbide.host.pq.renamedQuery", {
      oldName: pqRenamedQuery[1]!,
      newName: pqRenamedQuery[2]!,
    });
  }
  const pqDeletedQuery = /^Deleted query '(.+)'\.$/.exec(trimmed);
  if (pqDeletedQuery) {
    return translate("ui.vbide.host.pq.deletedQuery", { name: pqDeletedQuery[1]! });
  }
  const pqRefreshedAll = /^Refreshed all queries on '(.+)'\.$/.exec(trimmed);
  if (pqRefreshedAll) {
    return translate("ui.vbide.host.pq.refreshedAll", { workbook: pqRefreshedAll[1]! });
  }
  const pqRefreshedQuery = /^Refreshed '(.+)'\.$/.exec(trimmed);
  if (pqRefreshedQuery) {
    return translate("ui.vbide.host.pq.refreshedQuery", { name: pqRefreshedQuery[1]! });
  }
  const pqConnOnlyNoRefresh =
    /^'(.+)' is connection-only with no refreshable workbook connection\.$/.exec(trimmed);
  if (pqConnOnlyNoRefresh) {
    return translate("ui.vbide.host.pq.connectionOnlyNoRefresh", {
      name: pqConnOnlyNoRefresh[1]!,
    });
  }
  const pqSwitchedConnOnlyRemoved =
    /^Switched '(.+)' to connectionOnly \(removed (\d+) worksheet tables?\)\.$/.exec(trimmed);
  if (pqSwitchedConnOnlyRemoved) {
    const key =
      Number(pqSwitchedConnOnlyRemoved[2]) === 1
        ? "ui.vbide.host.pq.switchedConnectionOnlyRemovedOne"
        : "ui.vbide.host.pq.switchedConnectionOnlyRemovedMany";
    return translate(key, {
      name: pqSwitchedConnOnlyRemoved[1]!,
      count: pqSwitchedConnOnlyRemoved[2]!,
    });
  }
  const pqSwitchedConnOnly = /^Switched '(.+)' to connectionOnly\.$/.exec(trimmed);
  if (pqSwitchedConnOnly) {
    return translate("ui.vbide.host.pq.switchedConnectionOnly", {
      name: pqSwitchedConnOnly[1]!,
    });
  }
  const pqLoadedDataModel = /^Loaded '(.+)' to the Data Model\.$/.exec(trimmed);
  if (pqLoadedDataModel) {
    return translate("ui.vbide.host.pq.loadedDataModel", { name: pqLoadedDataModel[1]! });
  }
  const pqLoadedWorksheetAndModel =
    /^Loaded '(.+)' to worksheet '(.+)' at (.+) and the Data Model\.$/.exec(trimmed);
  if (pqLoadedWorksheetAndModel) {
    return translate("ui.vbide.host.pq.loadedWorksheetAndModel", {
      name: pqLoadedWorksheetAndModel[1]!,
      sheet: pqLoadedWorksheetAndModel[2]!,
      cell: pqLoadedWorksheetAndModel[3]!,
    });
  }
  const pqLoadedWorksheet = /^Loaded '(.+)' to worksheet '(.+)' at (.+)\.$/.exec(trimmed);
  if (pqLoadedWorksheet) {
    return translate("ui.vbide.host.pq.loadedWorksheet", {
      name: pqLoadedWorksheet[1]!,
      sheet: pqLoadedWorksheet[2]!,
      cell: pqLoadedWorksheet[3]!,
    });
  }
  const pqLoadedOnlyNoStep =
    /^Loaded-only preview cannot isolate intermediate step '(.+)'; switch to Live Eval\.$/.exec(
      trimmed,
    );
  if (pqLoadedOnlyNoStep) {
    return translate("ui.vbide.host.pq.loadedOnlyNoStep", { step: pqLoadedOnlyNoStep[1]! });
  }
  const pqComNull =
    /^(Workbook\.Queries|Workbook\.Connections|Worksheet\.ListObjects|ListObjects\.Add) returned null\.$/.exec(
      trimmed,
    );
  if (pqComNull) {
    return translate("ui.vbide.host.pq.comNull", { member: pqComNull[1]! });
  }
  const pqSetFastCombine = /^Set FastCombine=(True|False|true|false) on '(.+)'\.$/.exec(trimmed);
  if (pqSetFastCombine) {
    return translate("ui.vbide.host.pq.setFastCombine", {
      value: pqSetFastCombine[1]!,
      workbook: pqSetFastCombine[2]!,
    });
  }
  const cmdCurrentlyDisabled =
    /^currently disabled - all (\d+) control\(s\) carrying it are greyed \((.+)\)$/i.exec(trimmed);
  if (cmdCurrentlyDisabled) {
    return translate("ui.vbide.host.commands.currentlyDisabled", {
      count: cmdCurrentlyDisabled[1]!,
      where: cmdCurrentlyDisabled[2]!,
    });
  }
  const cmdDesignModeStuckNo =
    /^([A-Za-z]+) will not leave design mode, which usually means this (?:workbook|file)'s macros are disabled; close it and reopen it with macros enabled$/i.exec(
      trimmed,
    );
  if (cmdDesignModeStuckNo) {
    return translate("ui.vbide.host.commands.designModeStuck", { host: cmdDesignModeStuckNo[1]! });
  }
  const changesRejectMarkStays =
    /^(.+?)\. The accept mark stays where it was: the modules listed below were not returned to it - settle them, then reject again$/i.exec(
      trimmed,
    );
  if (changesRejectMarkStays) {
    return translate("ui.vbide.host.changes.rejectMarkStays", {
      summary: localizeHostMessage(changesRejectMarkStays[1]!, translate),
    });
  }
  const changesRestoreFailed =
    /^(\d+) restored, (\d+) skipped, (\d+) failed, (\d+) already right, to round (\d+)$/.exec(
      trimmed,
    );
  if (changesRestoreFailed) {
    return translate("ui.vbide.host.changes.restoreSummaryFailed", {
      restored: changesRestoreFailed[1]!,
      skipped: changesRestoreFailed[2]!,
      failed: changesRestoreFailed[3]!,
      right: changesRestoreFailed[4]!,
      boundary: changesRestoreFailed[5]!,
    });
  }
  const changesRestoreOk =
    /^(\d+) restored, (\d+) skipped, (\d+) already right, to round (\d+)$/.exec(trimmed);
  if (changesRestoreOk) {
    return translate("ui.vbide.host.changes.restoreSummary", {
      restored: changesRestoreOk[1]!,
      skipped: changesRestoreOk[2]!,
      right: changesRestoreOk[3]!,
      boundary: changesRestoreOk[4]!,
    });
  }
  const changesRenameBackInUse = /^Cannot rename (.+) back to (.+): \2 is already in use\.$/.exec(
    trimmed,
  );
  if (changesRenameBackInUse) {
    return translate("ui.vbide.host.changes.renameBackInUse", {
      from: changesRenameBackInUse[1]!,
      to: changesRenameBackInUse[2]!,
    });
  }
  const changesKindCannotReadd = /^A (.+) cannot be re-added\.$/.exec(trimmed);
  if (changesKindCannotReadd) {
    return translate("ui.vbide.host.changes.kindCannotReadd", { kind: changesKindCannotReadd[1]! });
  }
  const changesNothingRenameBack = /^Nothing named (.+) to rename back\.$/.exec(trimmed);
  if (changesNothingRenameBack) {
    return translate("ui.vbide.host.changes.nothingToRenameBack", {
      from: changesNothingRenameBack[1]!,
    });
  }
  const changesRenameBackFailed = /^(.+) would not take the name (.+) back:\s*(.+)$/.exec(trimmed);
  if (changesRenameBackFailed) {
    return translate("ui.vbide.host.changes.renameBackFailed", {
      from: changesRenameBackFailed[1]!,
      to: changesRenameBackFailed[2]!,
      error: localizeHostMessage(changesRenameBackFailed[3]!, translate),
    });
  }
  const changesNothingSinceAccept = /^nothing about (.+) has changed since the accept mark$/i.exec(
    trimmed,
  );
  if (changesNothingSinceAccept) {
    return translate("ui.vbide.host.changes.nothingChangedSinceAccept", {
      module: changesNothingSinceAccept[1]!,
    });
  }
  const changesNoRoundRange = /^The log holds no round (-?\d+); it runs 1 to (\d+)\.$/i.exec(
    trimmed,
  );
  if (changesNoRoundRange) {
    return translate("ui.vbide.host.changes.noRoundRange", {
      round: changesNoRoundRange[1]!,
      max: changesNoRoundRange[2]!,
    });
  }
  const changesNoRound = /^the log holds no round (-?\d+)$/i.exec(trimmed);
  if (changesNoRound) {
    return translate("ui.vbide.host.changes.noRound", { round: changesNoRound[1]! });
  }
  const changesRoundDidNotTouch = /^round (\d+) did not touch (.+)$/i.exec(trimmed);
  if (changesRoundDidNotTouch) {
    return translate("ui.vbide.host.changes.roundDidNotTouch", {
      round: changesRoundDidNotTouch[1]!,
      module: changesRoundDidNotTouch[2]!,
    });
  }
  const changesNothingSinceRound =
    /^Nothing about (.+) has changed since round (\d+), so there is nothing to restore\.$/i.exec(
      trimmed,
    );
  if (changesNothingSinceRound) {
    return translate("ui.vbide.host.changes.nothingChangedSinceRound", {
      module: changesNothingSinceRound[1]!,
      round: changesNothingSinceRound[2]!,
    });
  }
  const changesNoTextRound = /^(.+) had no text (before|after) round (\d+)$/i.exec(trimmed);
  if (changesNoTextRound) {
    return translate(
      changesNoTextRound[2]!.toLowerCase() === "before"
        ? "ui.vbide.host.changes.noTextBeforeRound"
        : "ui.vbide.host.changes.noTextAfterRound",
      {
        module: changesNoTextRound[1]!,
        round: changesNoTextRound[3]!,
      },
    );
  }
  const propValueError = /^([A-Za-z_][A-Za-z0-9_().-]*):\s+(.+)$/.exec(trimmed);
  if (propValueError) {
    const rhs = propValueError[2]!.trim();
    const localizedRhs = localizeHostMessage(rhs, translate);
    if (localizedRhs !== rhs) {
      return translate("ui.vbide.host.properties.valueError", {
        property: propValueError[1]!,
        error: localizedRhs,
      });
    }
  }
  const vbeFallback = localizeVbeErrorDetail(trimmed, translate);
  if (vbeFallback !== trimmed.replace(/\s+/g, " ").trim()) {
    return vbeFallback;
  }
  const tracker = (globalThis as { __xlideI18nMisses?: { enabled?: boolean; host?: Set<string> } })
    .__xlideI18nMisses;
  if (tracker?.enabled && tracker.host && trimmed.length > 0) {
    tracker.host.add(trimmed);
  }
  return raw;
}
