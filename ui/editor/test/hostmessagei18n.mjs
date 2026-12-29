import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { isImmediateResultPlaceholder, localizeHostMessage, localizeImmediateResult } =
  await importTsModule("src/hostmessagei18n.ts");
const t = (key, params) => `${key}${params ? ":" + JSON.stringify(params) : ""}`;

assert.equal(
  localizeHostMessage("The debugger is no longer paused; the line was not executed.", t),
  "ui.vbide.host.immediate.notPaused",
);
assert.equal(
  localizeHostMessage(
    "The native Immediate window is open. Close it to evaluate here, or type directly in the native Immediate window.",
    t,
  ),
  "ui.vbide.host.immediate.nativeOpenRefused",
);
assert.equal(
  localizeHostMessage("ignored", t, "immediate.unavailable"),
  "ui.vbide.host.immediate.unavailable",
);
assert.equal(
  localizeHostMessage("Book1 has never been saved; save it first", t),
  'ui.vbide.host.scm.neverSaved:{"file":"Book1"}',
);
assert.equal(
  localizeHostMessage(
    "Note: unapplied edits in Module1, Helpers require Reset before VBA can run them.",
    t,
  ),
  'ui.vbide.host.immediate.unappliedBreakEditsNote:{"modules":"Module1, Helpers"}',
);
assert.equal(
  localizeHostMessage("Native Immediate evaluation failed: COM 0x80004005", t),
  'ui.vbide.host.immediate.evalFailed:{"error":"COM 0x80004005"}',
);
assert.equal(localizeHostMessage("git.exe was not found", t), "ui.vbide.scm.stateNoGit");
assert.equal(
  localizeHostMessage(
    "save the workbook first: an unsaved workbook has no path and no identity that survives a restart",
    t,
  ),
  "ui.vbide.scm.stateUnsaved",
);
assert.equal(
  localizeHostMessage("choose the folder to keep this project's modules in", t),
  "ui.vbide.scm.stateNoFolder",
);
assert.equal(
  localizeHostMessage(
    "a1b2c3d is already on origin/main; undoing it here would only make the branch diverge",
    t,
  ),
  'ui.vbide.host.scm.undoAlreadyOnUpstream:{"short":"a1b2c3d","upstream":"origin/main"}',
);
assert.equal(
  localizeHostMessage("Module1 is not committed yet", t),
  'ui.vbide.host.scm.moduleNotCommittedYet:{"module":"Module1"}',
);
assert.equal(localizeHostMessage("Loading members…", t), "ui.vbide.host.locals.loadingMembers");
assert.equal(localizeHostMessage("<unavailable>", t), "ui.vbide.host.locals.unavailable");
assert.equal(
  localizeHostMessage("Not read (time limit)", t),
  "ui.vbide.host.locals.notReadTimeLimit",
);
assert.equal(
  localizeHostMessage("The analyzer is not available, so nothing was renamed.", t),
  "ui.vbide.host.rename.analyzerUnavailable",
);
assert.equal(
  localizeHostMessage("VBAProject is locked.", t),
  'ui.vbide.host.projectLocked:{"project":"VBAProject"}',
);
assert.equal(
  localizeHostMessage("imported 3, skipped 1", t),
  'ui.vbide.host.scm.importedSummary:{"imported":"3","skipped":"1"}',
);
assert.equal(localizeHostMessage("Already the same", t), "ui.vbide.host.sync.alreadySame");
assert.equal(localizeHostMessage("Overwrite the file", t), "ui.vbide.host.sync.overwriteFile");
assert.equal(
  localizeHostMessage("Replace the module's code", t),
  "ui.vbide.host.sync.replaceModuleCode",
);
assert.equal(
  localizeHostMessage("set the name and email commits are signed with first", t),
  "ui.vbide.host.scm.setIdentityFirst",
);
assert.equal(
  localizeHostMessage("nothing to undo: no commit has been made yet", t),
  'ui.vbide.host.scm.nothingToUndo:{"reason":"ui.vbide.host.scm.undoNoCommit"}',
);
assert.equal(
  localizeHostMessage("committed 1 module(s) as a1b2c3d", t),
  'ui.vbide.host.scm.committedModulesOne:{"count":"1","short":"a1b2c3d"}',
);
assert.equal(
  localizeHostMessage("committed 2 module(s) as a1b2c3d", t),
  'ui.vbide.host.scm.committedModulesMany:{"count":"2","short":"a1b2c3d"}',
);
assert.equal(
  localizeHostMessage("1 identical line", t),
  'ui.vbide.host.diff.identicalLinesOne:{"count":"1"}',
);
assert.equal(
  localizeHostMessage("1,240 identical lines", t),
  'ui.vbide.host.diff.identicalLinesMany:{"count":"1,240"}',
);
assert.equal(
  localizeHostMessage("42 not shown lines", t),
  'ui.vbide.host.diff.notShownLinesMany:{"count":"42"}',
);
assert.equal(
  localizeHostMessage("Module1 in the project", t),
  'ui.vbide.host.sync.moduleInProject:{"module":"Module1"}',
);
assert.equal(
  localizeHostMessage("UserForm1's design in the project", t),
  'ui.vbide.host.sync.designInProject:{"module":"UserForm1"}',
);
assert.equal(
  localizeHostMessage("Module1.bas (overwritten)", t),
  'ui.vbide.host.sync.titleOverwritten:{"name":"Module1.bas"}',
);
assert.equal(localizeHostMessage("Not in the folder", t), "ui.vbide.host.sync.notInFolder");
assert.equal(
  localizeHostMessage("Call Stack shows the stopped procedure chain; it needs break mode.", t),
  "ui.vbide.host.commands.callStackNeedsBreak",
);
assert.equal(
  localizeHostMessage("Exported Mod1 to Mod1.bas and removed it.", t),
  'ui.vbide.host.components.exportedAndRemoved:{"name":"Mod1","file":"Mod1.bas"}',
);
assert.equal(
  localizeHostMessage("Could not export Mod1 (Access denied); it was not removed.", t),
  'ui.vbide.host.components.exportFailedNotRemoved:{"component":"Mod1","error":"Access denied"}',
);
assert.equal(
  localizeHostMessage("CommandButton1 moved to the front.", t),
  'ui.vbide.host.designer.movedFront:{"control":"CommandButton1"}',
);
assert.equal(
  localizeHostMessage("CommandButton1.Caption could not be set: Invalid value", t),
  'ui.vbide.host.designer.propertySetFailed:{"control":"CommandButton1","property":"Caption","error":"Invalid value"}',
);
assert.equal(
  localizeHostMessage("'Foo' is not a known attribute annotation.", t),
  'ui.vbide.host.attributes.unknownAnnotation:{"arg":"Foo"}',
);
assert.equal(
  localizeHostMessage(
    "Run runs the procedure the cursor is in. Put the cursor inside one, or pick a test or a form to run.",
    t,
  ),
  "ui.vbide.host.commands.runNeedsProcedure",
);
assert.equal(
  localizeHostMessage("No open project named 'Book1'.", t),
  'ui.vbide.host.components.noOpenProjectNamed:{"project":"Book1"}',
);
assert.equal(
  localizeHostMessage("Exported Mod1 to Mod1.bas, but could not remove it: locked", t),
  'ui.vbide.host.components.exportedCouldNotRemove:{"name":"Mod1","file":"Mod1.bas","refused":"locked"}',
);
assert.equal(
  localizeHostMessage(
    "Applied to Class1: VB_PredeclaredId=True. Save the workbook to keep it. Skipped: MemberX",
    t,
  ),
  'ui.vbide.host.attributes.appliedToSkipped:{"module":"Class1","changes":"VB_PredeclaredId=True","skipped":"MemberX"}',
);
assert.equal(
  localizeHostMessage(
    "Scripting is referenced by this project now. Save the workbook to keep it.",
    t,
  ),
  'ui.vbide.host.references.added:{"library":"Scripting"}',
);
assert.equal(
  localizeHostMessage(
    "Replace was not applied while stopped: editing 'Mod1' would reset the debugger. Reset the run and replace again.",
    t,
  ),
  'ui.vbide.host.search.replaceBlockedStopped:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage(
    "Book1.xlsm has unsaved changes; save it first, because the pull imports what it brings into the project",
    t,
  ),
  'ui.vbide.host.scm.unsavedBeforePull:{"display":"Book1.xlsm"}',
);
assert.equal(
  localizeHostMessage("push failed: rejected non-fast-forward", t),
  'ui.vbide.host.scm.actionFailed:{"action":"push","error":"rejected non-fast-forward"}',
);
assert.equal(
  localizeHostMessage("There is no module named Foo in Book1.", t),
  'ui.vbide.host.attributes.moduleNotFoundInProject:{"module":"Foo","project":"Book1"}',
);
assert.equal(localizeHostMessage("Formula is empty.", t), "ui.vbide.host.pq.formulaEmpty");
assert.equal(
  localizeHostMessage(
    "Step 'Changed Type' was not found in the top-level 'let' block. Available steps: Source, Filtered.",
    t,
  ),
  'ui.vbide.host.pq.stepNotFound:{"step":"Changed Type","available":"Source, Filtered"}',
);
assert.equal(
  localizeHostMessage("Compile error: Syntax error", t),
  'ui.vbide.host.immediate.compileError:{"detail":"ui.vbide.host.vbe.syntaxError"}',
);
assert.equal(
  localizeHostMessage("Compile error:\r\n\r\nExpected: expression", t),
  'ui.vbide.host.immediate.compileError:{"detail":"ui.vbide.host.vbe.expectedExpression"}',
);
assert.equal(
  localizeHostMessage("Compile error: Ambiguous name detected: Foo", t),
  'ui.vbide.host.immediate.compileError:{"detail":"ui.vbide.host.vbe.ambiguousNameDetected: Foo"}',
);
assert.equal(
  localizeHostMessage("Run-time error '11':\n\nDivision by zero", t),
  'ui.vbide.host.immediate.runtimeError:{"number":"11","detail":"ui.vbide.host.vbe.divisionByZero"}',
);
assert.equal(
  localizeHostMessage("Division by zero (error 11)", t),
  'ui.vbide.host.immediate.errorWithNumber:{"detail":"ui.vbide.host.vbe.divisionByZero","number":"11"}',
);
assert.equal(
  localizeHostMessage("Nothing to compile. The project is already compiled.", t),
  "ui.vbide.host.commands.nothingToCompile",
);
assert.equal(
  localizeHostMessage("Step into is not available while code is stopped.", t),
  'ui.vbide.host.commands.unavailableStopped:{"label":"ui.vbide.hotkeys.cmd.stepInto"}',
);
assert.equal(
  localizeHostMessage("Compile error: Syntax error - Helper, line 4.", t),
  'ui.vbide.host.commands.compileErrorAtLine:{"error":"ui.vbide.host.immediate.compileError:{\\"detail\\":\\"ui.vbide.host.vbe.syntaxError\\"}","module":"Helper","line":"4"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1 was not written: line 12 is 1050 characters. The editor holds 1022 in a line and breaks anything longer in half without a continuation, which would not be valid code. Break the line yourself and it will write.",
    t,
  ),
  'ui.vbide.host.write.lineTooLong:{"component":"Mod1","line":"12","length":"1050","max":"1022"}',
);
assert.equal(
  localizeHostMessage("Book1.xlsm could not be run: Timeout", t),
  'ui.vbide.host.tests.couldNotRun:{"file":"Book1.xlsm","error":"Timeout"}',
);
assert.equal(
  localizeHostMessage("Query 'Sales' was not found in 'Book1.xlsm'.", t),
  'ui.vbide.host.pq.queryNotFoundInWorkbook:{"name":"Sales","workbook":"Book1.xlsm"}',
);
assert.equal(
  localizeHostMessage("The line stopped the editor, so it was reset.", t),
  "ui.vbide.host.immediate.stoppedSoReset",
);
assert.equal(
  localizeHostMessage("Custom user Err.Raise message", t),
  "Custom user Err.Raise message",
);

const monacoNls = await importTsModule("src/monacoNls.ts");
monacoNls.setMonacoNlsTranslator(
  (key, params) => `${key}${params ? ":" + JSON.stringify(params) : ""}`,
);
assert.equal(monacoNls.localize(871, "Cu&&t"), "ui.vbide.monaco.cut");
assert.equal(
  monacoNls.localize(1460, "Renaming '{0}' to '{1}'", "Foo", "Bar"),
  'ui.vbide.monaco.renamingTo:{"a0":"Foo","a1":"Bar"}',
);
const liveLoc2 = monacoNls.localize2(1383, "Change All Occurrences");
assert.equal(liveLoc2.value, "ui.vbide.monaco.changeAllOccurrences");
assert.equal(liveLoc2.original, "Change All Occurrences");
monacoNls.setMonacoNlsTranslator((key) =>
  key === "ui.vbide.monaco.changeAllOccurrences" ? "すべての出現箇所を変更" : key,
);
assert.equal(liveLoc2.value, "すべての出現箇所を変更");
monacoNls.setMonacoNlsTranslator(null);
assert.equal(liveLoc2.value, "Change All Occurrences");
assert.equal(
  localizeHostMessage(
    "Enter one Immediate line, at most 982 characters, without control characters.",
    t,
  ),
  'ui.vbide.host.immediate.lineTooLong:{"max":"982"}',
);
assert.equal(
  localizeHostMessage(
    "This machine's VBA Immediate window cannot accept 'こ' (U+3053) (outside the active Windows ANSI code page).",
    t,
  ),
  'ui.vbide.host.immediate.ansiNotSupported:{"character":"\'こ\' (U+3053)"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1: this machine's VBA cannot store 'Δ' (U+0394), on line 12. Word converts it on the way in, so the module would not hold what was written.",
    t,
  ),
  'ui.vbide.host.ansi.cannotStore:{"component":"Mod1","character":"\'Δ\' (U+0394)","line":"12","host":"Word"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1: this machine's VBA cannot store 'Δ' (U+0394), on line 12. Excel converts it on the way in, so the module would not hold what was written. Nothing was written and the file on disk is untouched.",
    t,
  ),
  'ui.vbide.host.ansi.cannotStoreUntouched:{"component":"Mod1","character":"\'Δ\' (U+0394)","line":"12","host":"Excel"}',
);
assert.equal(
  localizeHostMessage(
    "Access is in design mode, so that command is greyed. Press Design Mode to leave it.",
    t,
  ),
  'ui.vbide.host.commands.excelInDesignMode:{"host":"Access"}',
);
assert.equal(
  localizeHostMessage("PowerPoint has left design mode. Code will run again.", t),
  'ui.vbide.host.commands.designModeLeft:{"host":"PowerPoint"}',
);
assert.equal(
  localizeHostMessage("The project is no longer in design mode; the line was not executed.", t),
  "ui.vbide.host.immediate.notDesignMode",
);
assert.equal(
  localizeHostMessage("The line could not be compiled.", t),
  "ui.vbide.host.immediate.compileFailed",
);
assert.equal(
  localizeHostMessage("Nothing to evaluate.", t),
  "ui.vbide.host.immediate.nothingToEvaluate",
);
assert.equal(
  localizeHostMessage("Pause execution before evaluating an Immediate expression.", t),
  "ui.vbide.host.immediate.pauseBeforeEvaluating",
);
assert.equal(
  localizeHostMessage("Immediate evaluation failed: The object has no member named 'Run'.", t),
  'ui.vbide.host.immediate.evaluationFailed:{"error":"ui.vbide.host.com.noMemberNamed:{\\"name\\":\\"Run\\"}"}',
);
assert.equal(
  localizeHostMessage("The debugger state could not be read: COM error", t),
  'ui.vbide.host.immediate.debuggerStateUnreadable:{"error":"COM error"}',
);
assert.equal(
  localizeHostMessage("Application-defined or object-defined error (error 1004)", t),
  'ui.vbide.host.immediate.errorWithNumber:{"detail":"ui.vbide.host.vbe.applicationOrObjectDefinedError","number":"1004"}',
);
assert.equal(
  localizeHostMessage("Method 'Range' of object '_Global' failed (error 1004)", t),
  'ui.vbide.host.immediate.errorWithNumber:{"detail":"ui.vbide.host.vbe.methodOfObjectFailed:{\\"method\\":\\"Range\\",\\"object\\":\\"_Global\\"}","number":"1004"}',
);
assert.equal(
  localizeHostMessage(
    "Unable to get the VLookup property of the WorksheetFunction class (error 1004)",
    t,
  ),
  'ui.vbide.host.immediate.errorWithNumber:{"detail":"ui.vbide.host.vbe.unableToGetProperty:{\\"property\\":\\"VLookup\\",\\"className\\":\\"WorksheetFunction\\"}","number":"1004"}',
);
assert.equal(
  localizeHostMessage(
    "Run-time error '-2147467259 (80004005)':\r\n\r\nAutomation error\r\nUnspecified error",
    t,
  ),
  'ui.vbide.host.immediate.runtimeError:{"number":"-2147467259 (80004005)","detail":"ui.vbide.host.vbe.automationUnspecified"}',
);
assert.equal(
  localizeHostMessage("step 1\r\nRun-time error '11':\r\n\r\nDivision by zero", t),
  'step 1\r\nui.vbide.host.immediate.runtimeError:{"number":"11","detail":"ui.vbide.host.vbe.divisionByZero"}',
);
assert.equal(
  localizeHostMessage(
    "Microsoft Excel: Cannot run the macro ''Book1.xlsm'!XlideImmediateScratch.XlideImmediateRun'. The macro may not be available in this workbook or all macros may be disabled.",
    t,
  ),
  'Microsoft Excel: ui.vbide.host.com.cannotRunMacro:{"macro":"\'Book1.xlsm\'!XlideImmediateScratch.XlideImmediateRun"}',
);
assert.equal(
  localizeHostMessage("Compile error: Block If without End If", t),
  'ui.vbide.host.immediate.compileError:{"detail":"ui.vbide.host.vbe.blockIfWithoutEndIf"}',
);
assert.equal(
  localizeHostMessage("Compile error: Expected: End Function", t),
  'ui.vbide.host.immediate.compileError:{"detail":"ui.vbide.host.vbe.expectedGeneric:{\\"what\\":\\"End Function\\"}"}',
);
assert.equal(
  localizeHostMessage("Microsoft Word: Unable to run the specified macro", t),
  "Microsoft Word: ui.vbide.host.com.unableToRunMacro",
);
assert.equal(isImmediateResultPlaceholder("(object)"), true);
assert.equal(isImmediateResultPlaceholder("[object]"), true);
assert.equal(isImmediateResultPlaceholder("(unknown)"), true);
assert.equal(isImmediateResultPlaceholder("(error 0x800A07D7)"), true);
assert.equal(isImmediateResultPlaceholder("hello"), false);
assert.equal(localizeImmediateResult("(object)", t), "ui.vbide.host.immediate.variantObject");
assert.equal(localizeImmediateResult("[object]", t), "ui.vbide.host.immediate.variantObject");
assert.equal(localizeImmediateResult("(unknown)", t), "ui.vbide.host.immediate.variantUnknown");
assert.equal(
  localizeImmediateResult("(error 0x800A07D7)", t),
  'ui.vbide.host.immediate.variantError:{"code":"0x800A07D7"}',
);
assert.equal(localizeImmediateResult("42", t), "42");
assert.equal(
  localizeHostMessage("Unexpected HRESULT has been returned from a call to a COM component.", t),
  "ui.vbide.host.com.unexpectedHresult",
);
assert.equal(
  localizeHostMessage("Error HRESULT E_FAIL has been returned from a call to a COM component.", t),
  'ui.vbide.host.com.errorHresult:{"code":"E_FAIL"}',
);
assert.equal(
  localizeHostMessage("Exception from HRESULT: 0x800A9C68", t),
  'ui.vbide.host.com.exceptionFromHresult:{"code":"0x800A9C68"}',
);
assert.equal(
  localizeHostMessage("Call was rejected by callee. (0x80010001 (RPC_E_CALL_REJECTED))", t),
  "ui.vbide.host.com.callRejectedByCallee (0x80010001 (RPC_E_CALL_REJECTED))",
);
assert.equal(
  localizeHostMessage(
    "VBA runs nothing while any module in the project has a compile error - compile it and look at what the editor stops on.",
    t,
  ),
  "ui.vbide.host.tests.compileErrorBlocked",
);
assert.equal(
  localizeHostMessage("Not run because fail-fast stopped the run.", t),
  "ui.vbide.host.tests.skippedFailFast",
);
assert.equal(
  localizeHostMessage(
    "Starting analysis. Problems, completions and hover will arrive in a moment.",
    t,
  ),
  "ui.vbide.host.analysis.starting",
);
assert.equal(
  localizeHostMessage("Installing xlide 1.10.2. Word is about to close.", t),
  'ui.vbide.host.updates.installingClosing:{"version":"1.10.2","host":"Word"}',
);
assert.equal(
  localizeHostMessage("the installer could not be started: Access denied", t),
  'ui.vbide.host.updates.installerStartFailed:{"error":"Access denied"}',
);
assert.equal(
  localizeHostMessage("Could not watch the installer process: handle closed", t),
  'ui.vbide.host.updates.installerWatchFailed:{"error":"handle closed"}',
);
assert.equal(
  localizeHostMessage("the release feed could not be read", t),
  "ui.vbide.host.updates.feedUnreadable",
);
assert.equal(
  localizeHostMessage("the release page could not be opened in a browser", t),
  "ui.vbide.host.updates.releasePageOpenFailed",
);
assert.equal(
  localizeHostMessage("Choose a folder first. This project has no saved folder.", t),
  "ui.vbide.host.sync.chooseFolderFirst",
);
assert.equal(
  localizeHostMessage("origin now points at https://example.com/repo.git", t),
  'ui.vbide.host.scm.remoteUpdated:{"name":"origin","address":"https://example.com/repo.git"}',
);
assert.equal(
  localizeHostMessage("origin added: https://example.com/repo.git", t),
  'ui.vbide.host.scm.remoteAdded:{"name":"origin","address":"https://example.com/repo.git"}',
);
assert.equal(
  localizeHostMessage("push: nothing to report", t),
  'ui.vbide.host.scm.nothingToReport:{"action":"push"}',
);
assert.equal(
  localizeHostMessage("Module1 is not a UserForm", t),
  'ui.vbide.host.designer.notUserFormShort:{"module":"Module1"}',
);
assert.equal(
  localizeHostMessage("UserForm1 has no designer", t),
  'ui.vbide.host.designer.noDesignerShort:{"module":"UserForm1"}',
);
assert.equal(
  localizeHostMessage("Workbook.Worksheets returned null.", t),
  "ui.vbide.host.pq.worksheetsNull",
);
assert.equal(
  localizeHostMessage("Worksheets.Add returned null.", t),
  "ui.vbide.host.pq.worksheetsAddNull",
);
assert.equal(
  localizeHostMessage("Invalid or unavailable worksheet name 'Bad?': COM error", t),
  'ui.vbide.host.pq.invalidWorksheetName:{"name":"Bad?","detail":"COM error"}',
);
assert.equal(
  localizeHostMessage("the release feed answered nothing", t),
  "ui.vbide.host.updates.feedEmpty",
);
assert.equal(
  localizeHostMessage("the release feed did not answer JSON", t),
  "ui.vbide.host.updates.feedNotJson",
);
assert.equal(
  localizeHostMessage("the release feed did not answer a release", t),
  "ui.vbide.host.updates.feedNotRelease",
);
assert.equal(
  localizeHostMessage("the newest release is a draft or a pre-release", t),
  "ui.vbide.host.updates.draftOrPrerelease",
);
assert.equal(localizeHostMessage("the release has no tag", t), "ui.vbide.host.updates.noTag");
assert.equal(
  localizeHostMessage("the release tag 'bad' is not a version", t),
  'ui.vbide.host.updates.tagNotVersion:{"tag":"bad"}',
);
assert.equal(
  localizeHostMessage("the release page is not on the product's repository", t),
  "ui.vbide.host.updates.wrongRepoPage",
);
assert.equal(localizeHostMessage("the release lists no files", t), "ui.vbide.host.updates.noFiles");
assert.equal(
  localizeHostMessage("the release's Xlide-Setup.exe has no size", t),
  'ui.vbide.host.updates.assetNoSize:{"asset":"Xlide-Setup.exe"}',
);
assert.equal(
  localizeHostMessage("the release's Xlide-Setup.exe carries no sha256 digest", t),
  'ui.vbide.host.updates.assetNoSha256:{"asset":"Xlide-Setup.exe"}',
);
assert.equal(
  localizeHostMessage("the release's Xlide-Setup.exe is not on the repository's download path", t),
  'ui.vbide.host.updates.assetWrongPath:{"asset":"Xlide-Setup.exe"}',
);
assert.equal(
  localizeHostMessage("the release has no Xlide-Setup.exe", t),
  'ui.vbide.host.updates.noAsset:{"asset":"Xlide-Setup.exe"}',
);
assert.equal(
  localizeHostMessage(
    "GitHub is limiting requests from this address for a while; try again later",
    t,
  ),
  "ui.vbide.host.updates.rateLimited",
);
assert.equal(
  localizeHostMessage("the release feed answered 503 Service Unavailable", t),
  'ui.vbide.host.updates.feedHttpStatus:{"status":"503","reason":"Service Unavailable"}',
);
assert.equal(
  localizeHostMessage("the release feed answered more than a release", t),
  "ui.vbide.host.updates.feedTooLarge",
);
assert.equal(
  localizeHostMessage("the release feed did not answer within 30 seconds", t),
  "ui.vbide.host.updates.feedTimedOut",
);
assert.equal(
  localizeHostMessage("the release feed could not be reached: DNS failed", t),
  'ui.vbide.host.updates.feedUnreachableDetail:{"detail":"DNS failed"}',
);
assert.equal(
  localizeHostMessage("the release feed could not be read: EOF", t),
  'ui.vbide.host.updates.feedUnreadableDetail:{"detail":"EOF"}',
);
assert.equal(
  localizeHostMessage("the download answered 404 Not Found", t),
  'ui.vbide.host.updates.downloadHttpStatus:{"status":"404","reason":"Not Found"}',
);
assert.equal(
  localizeHostMessage("the download is 1,024 bytes where the release says 2,048", t),
  'ui.vbide.host.updates.downloadWrongSize:{"actual":"1,024","expected":"2,048"}',
);
assert.equal(
  localizeHostMessage("the download is longer than the release says", t),
  "ui.vbide.host.updates.downloadTooLong",
);
assert.equal(
  localizeHostMessage("the download ended at 512 of 2,048 bytes", t),
  'ui.vbide.host.updates.downloadTruncated:{"received":"512","expected":"2,048"}',
);
assert.equal(
  localizeHostMessage(
    "the download's SHA-256 does not match the digest the release published, so it was deleted",
    t,
  ),
  "ui.vbide.host.updates.downloadHashMismatch",
);
assert.equal(
  localizeHostMessage("the download did not finish within 20 minutes", t),
  "ui.vbide.host.updates.downloadTimedOut",
);
assert.equal(
  localizeHostMessage("the download failed: connection reset", t),
  'ui.vbide.host.updates.downloadFailedDetail:{"detail":"connection reset"}',
);
assert.equal(
  localizeHostMessage("the download could not be written: disk full", t),
  'ui.vbide.host.updates.downloadWriteFailedDetail:{"detail":"disk full"}',
);
assert.equal(
  localizeHostMessage("Windows did not start the installer", t),
  "ui.vbide.host.updates.installerDidNotStart",
);
assert.equal(
  localizeHostMessage("Cannot apply form changes while the project or a UserForm is running.", t),
  "ui.vbide.host.designer.cannotApplyWhileRunning",
);
assert.equal(
  localizeHostMessage("Cannot read form design while the project or a UserForm is running.", t),
  "ui.vbide.host.designer.cannotReadWhileRunning",
);
assert.equal(
  localizeHostMessage("the apply failed before it could start", t),
  "ui.vbide.host.designer.applyFailedBeforeStart",
);
assert.equal(
  localizeHostMessage("the form could not be read", t),
  "ui.vbide.host.designer.formUnreadable",
);
assert.equal(
  localizeHostMessage("the markup did not parse, so nothing was applied: line 3 bad token", t),
  'ui.vbide.host.designer.markupParseFailed:{"detail":"line 3 bad token"}',
);
assert.equal(
  localizeHostMessage(
    "the name 'CommandButton1' is used 2 times, so nothing was applied - a name is one control on a form",
    t,
  ),
  'ui.vbide.host.designer.duplicateControlName:{"name":"CommandButton1","count":"2"}',
);
assert.equal(
  localizeHostMessage(
    "stopped at: no control named Btn1. What is listed here landed before the refusal.",
    t,
  ),
  'ui.vbide.host.designer.applyStoppedPartial:{"detail":"no control named Btn1"}',
);
assert.equal(
  localizeHostMessage("Annotations written into Class1 (2) before saving.", t),
  'ui.vbide.host.attributes.writtenInto:{"written":"Class1 (2)","when":"ui.vbide.host.attributes.whenBeforeSaving"}',
);
assert.equal(
  localizeHostMessage("Annotations written into Class1 (2) after the import.", t),
  'ui.vbide.host.attributes.writtenInto:{"written":"Class1 (2)","when":"ui.vbide.host.attributes.whenAfterImport"}',
);
assert.equal(
  localizeHostMessage("Annotations not written after the import: Class1: locked", t),
  'ui.vbide.host.attributes.notWritten:{"when":"ui.vbide.host.attributes.whenAfterImport","refusals":"Class1: locked"}',
);
assert.equal(
  localizeHostMessage("the release feed answered 503", (key, params) =>
    key === "ui.vbide.host.updates.feedHttpStatus"
      ? `フィードが ${params.status} ${params.reason}。`
      : key,
  ),
  "フィードが 503。",
);
assert.equal(
  localizeHostMessage("the download answered 502", (key, params) =>
    key === "ui.vbide.host.updates.downloadHttpStatus"
      ? `डाउनलोड ने ${params.status} ${params.reason} उत्तर दिया।`
      : key,
  ),
  "डाउनलोड ने 502 उत्तर दिया।",
);
assert.equal(
  localizeHostMessage("There is no module named Mod1 to remove.", t),
  'ui.vbide.host.components.noneToRemove:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage("There is no module named Mod1 to remove in Book1.xlsm.", t),
  'ui.vbide.host.components.noneToRemoveIn:{"module":"Mod1","project":"Book1.xlsm"}',
);
assert.equal(
  localizeHostMessage("no module was named", t),
  "ui.vbide.host.attributes.noModuleNamed",
);
assert.equal(
  localizeHostMessage("no module named Mod1", t),
  'ui.vbide.host.attributes.moduleNotFound:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage("Copied Mod1 to Book2.xlsm.", t),
  'ui.vbide.host.components.copiedTo:{"component":"Mod1","project":"Book2.xlsm"}',
);
assert.equal(
  localizeHostMessage("Copied Mod1 to Book2.xlsm as Mod11.", t),
  'ui.vbide.host.components.copiedToAs:{"component":"Mod1","project":"Book2.xlsm","imported":"Mod11"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1 could not be removed: the project would not open its component list.",
    t,
  ),
  'ui.vbide.host.components.removeCouldNotOpenList:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage("Mod1 could not be removed: Access denied", t),
  'ui.vbide.host.components.removeFailed:{"module":"Mod1","detail":"Access denied"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1 was not written while the project is running. Break or Reset the run, then write again.",
    t,
  ),
  'ui.vbide.host.write.notWhileRunning:{"component":"Mod1"}',
);
assert.equal(
  localizeHostMessage("Mod1 has no code module to write to", t),
  'ui.vbide.host.write.noCodeModule:{"component":"Mod1"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1 was not written while stopped: this edit may reset the debugger. Keep debugging with the edit held in XLIDE, or Reset and apply it.",
    t,
  ),
  'ui.vbide.host.write.breakResetGuard:{"component":"Mod1"}',
);
assert.equal(
  localizeHostMessage("Mod1 was not written: Out of memory. What it held before is back.", t),
  'ui.vbide.host.write.refusedRestored:{"component":"Mod1","detail":"ui.vbide.host.vbe.outOfMemory"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1 was not written: Out of memory. Its previous text could NOT be restored.",
    t,
  ),
  'ui.vbide.host.write.refusedNotRestored:{"component":"Mod1","detail":"ui.vbide.host.vbe.outOfMemory"}',
);
assert.equal(
  localizeHostMessage("Mod1 could not be written: Access is denied.", t),
  'ui.vbide.host.write.failed:{"component":"Mod1","detail":"ui.vbide.host.com.accessDenied"}',
);
assert.equal(
  localizeHostMessage("the analysis engine is not up, so nothing was changed", t),
  "ui.vbide.host.rules.engineNotUp",
);
assert.equal(
  localizeHostMessage("All analyzer rules already stand at their defaults on this machine", t),
  "ui.vbide.host.rules.allAlreadyDefault",
);
assert.equal(
  localizeHostMessage("Reset 1 rule override to defaults on this machine", t),
  'ui.vbide.host.rules.resetOverridesOne:{"count":"1"}',
);
assert.equal(
  localizeHostMessage("Reset 4 rule overrides to defaults on this machine", t),
  'ui.vbide.host.rules.resetOverridesMany:{"count":"4"}',
);
assert.equal(
  localizeHostMessage("'fake-rule' is not an analyzer rule; GET analysis lists them", t),
  'ui.vbide.host.rules.unknownRule:{"code":"fake-rule"}',
);
assert.equal(
  localizeHostMessage(
    "'loud' is not a severity; pass off, warning, error, information, or default to clear the override",
    t,
  ),
  'ui.vbide.host.rules.unknownSeverity:{"severity":"loud"}',
);
assert.equal(
  localizeHostMessage(
    "syntax-error cannot be changed: its default is error and the analyzer allows no override - most error rules mirror a VBE compile failure",
    t,
  ),
  'ui.vbide.host.rules.cannotChangeNoOverride:{"code":"syntax-error","defaultSeverity":"error"}',
);
assert.equal(
  localizeHostMessage(
    "unused-var cannot be 'error'; the analyzer allows: off, warning, information",
    t,
  ),
  'ui.vbide.host.rules.cannotChangeAllowed:{"code":"unused-var","severity":"error","allowed":"off, warning, information"}',
);
assert.equal(
  localizeHostMessage("unused-var already stands at its default (warning)", t),
  'ui.vbide.host.rules.alreadyDefault:{"code":"unused-var","defaultSeverity":"warning"}',
);
assert.equal(
  localizeHostMessage("unused-var is already off on this machine", t),
  'ui.vbide.host.rules.alreadySet:{"code":"unused-var","severity":"off"}',
);
assert.equal(
  localizeHostMessage("unused-var is back to its default (warning) on this machine", t),
  'ui.vbide.host.rules.backToDefault:{"code":"unused-var","defaultSeverity":"warning"}',
);
assert.equal(
  localizeHostMessage("unused-var is warning everywhere on this machine", t),
  'ui.vbide.host.rules.setEverywhere:{"code":"unused-var","severity":"warning"}',
);
assert.equal(
  localizeHostMessage("Visible: 'maybe' is not True or False.", t),
  'ui.vbide.host.properties.notBool:{"property":"Visible","value":"maybe"}',
);
assert.equal(
  localizeHostMessage("TabIndex: '1.5' is not a whole number.", t),
  'ui.vbide.host.properties.notWholeNumber:{"property":"TabIndex","value":"1.5"}',
);
assert.equal(
  localizeHostMessage("Width: 'wide' is not a number.", t),
  'ui.vbide.host.properties.notNumber:{"property":"Width","value":"wide"}',
);
assert.equal(
  localizeHostMessage("Picture: This property cannot be edited here.", t),
  'ui.vbide.host.properties.cannotEditHere:{"property":"Picture"}',
);
assert.equal(
  localizeHostMessage("Nothing named Mod1 to suppress in.", t),
  'ui.vbide.host.refactor.nothingToSuppress:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage("Mod1's text could not be read.", t),
  'ui.vbide.host.refactor.textUnreadable:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage("Mod1 has no line 99 to suppress at.", t),
  'ui.vbide.host.refactor.noLineToSuppress:{"module":"Mod1","line":"99"}',
);
assert.equal(
  localizeHostMessage("The suppression could not be written; the log says why.", t),
  "ui.vbide.host.refactor.suppressionWriteFailed",
);
assert.equal(
  localizeHostMessage("There is nothing open to extract from.", t),
  "ui.vbide.host.refactor.nothingOpen",
);
assert.equal(
  localizeHostMessage("The analyzer is not available, so nothing was moved.", t),
  "ui.vbide.host.refactor.analyzerUnavailable",
);
assert.equal(
  localizeHostMessage("The extraction could not be worked out, so nothing changed.", t),
  "ui.vbide.host.refactor.couldNotWorkOut",
);
assert.equal(
  localizeHostMessage(
    "The engine did not say what the modules should hold, so nothing changed.",
    t,
  ),
  "ui.vbide.host.refactor.engineEmpty",
);
assert.equal(
  localizeHostMessage("There is no rename to undo.", t),
  "ui.vbide.host.refactor.noRenameToUndo",
);
assert.equal(
  localizeHostMessage("'Mod1' could not be written, so the rename stopped there.", t),
  'ui.vbide.host.refactor.writeStopped:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage(
    "'Mod1' could not be written, so the undo stopped there. Mod1 has no code module to write to",
    t,
  ),
  'ui.vbide.host.refactor.writeStoppedDetail:{"module":"Mod1","detail":"ui.vbide.host.write.noCodeModule:{\\"component\\":\\"Mod1\\"}"}',
);
assert.equal(
  localizeHostMessage("'Mod1' could not be found, so nothing was renamed.", t),
  'ui.vbide.host.refactor.moduleNotFound:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage("The editor would not rename 'Mod1', so nothing was renamed.", t),
  'ui.vbide.host.refactor.moduleRenameRefused:{"module":"Mod1"}',
);
assert.equal(
  localizeHostMessage("'Mod2' could not be found, so it could not be renamed back to 'Mod1'.", t),
  'ui.vbide.host.refactor.undoRenameBackNotFound:{"newName":"Mod2","oldName":"Mod1"}',
);
assert.equal(
  localizeHostMessage("The editor would not rename 'Mod2' back to 'Mod1'.", t),
  'ui.vbide.host.refactor.undoRenameBackRefused:{"newName":"Mod2","oldName":"Mod1"}',
);
assert.equal(
  localizeHostMessage("2 changed, 1 skipped, 0 removed, 1 failed", t),
  'ui.vbide.host.sync.applySummary:{"changed":"2","skipped":"1","removed":"0","failed":"1"}',
);
assert.equal(
  localizeHostMessage("An import/export apply is already in progress.", t),
  "ui.vbide.host.sync.applyInProgress",
);
assert.equal(
  localizeHostMessage("sync failed: Access is denied.", t),
  'ui.vbide.host.sync.failedDetail:{"detail":"ui.vbide.host.com.accessDenied"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1 was not imported: it held edits you had not written yet, and importing would have replaced them. They are written to the module now - review them, then import again.",
    t,
  ),
  'ui.vbide.host.sync.notImportedUnwritten:{"component":"Mod1"}',
);
assert.equal(
  localizeHostMessage(
    "Another Excel is syncing this folder (xlide, process 1234). Wait for it to finish, or choose a different folder.",
    t,
  ),
  'ui.vbide.host.sync.folderLocked:{"who":"xlide, process 1234"}',
);
assert.equal(
  localizeHostMessage(
    "Mod1.bas (the editor imported Mod1.bas but no module named Mod1 appeared)",
    t,
  ),
  'Mod1.bas (ui.vbide.host.sync.importedNotAppeared:{"file":"Mod1.bas","module":"Mod1"})',
);
assert.equal(
  localizeHostMessage("Created query 'Sales'.", t),
  'ui.vbide.host.pq.createdQuery:{"name":"Sales"}',
);
assert.equal(
  localizeHostMessage("Updated 'Sales'.", t),
  'ui.vbide.host.pq.updatedQuery:{"name":"Sales"}',
);
assert.equal(
  localizeHostMessage("Renamed 'Sales' to 'Sales2026'.", t),
  'ui.vbide.host.pq.renamedQuery:{"oldName":"Sales","newName":"Sales2026"}',
);
assert.equal(
  localizeHostMessage("Deleted query 'Sales'.", t),
  'ui.vbide.host.pq.deletedQuery:{"name":"Sales"}',
);
assert.equal(
  localizeHostMessage("Refreshed 'Sales'.", t),
  'ui.vbide.host.pq.refreshedQuery:{"name":"Sales"}',
);
assert.equal(
  localizeHostMessage("Refreshed all queries on 'Book1.xlsm'.", t),
  'ui.vbide.host.pq.refreshedAll:{"workbook":"Book1.xlsm"}',
);
assert.equal(
  localizeHostMessage("'Sales' is connection-only with no refreshable workbook connection.", t),
  'ui.vbide.host.pq.connectionOnlyNoRefresh:{"name":"Sales"}',
);
assert.equal(
  localizeHostMessage("Switched 'Sales' to connectionOnly.", t),
  'ui.vbide.host.pq.switchedConnectionOnly:{"name":"Sales"}',
);
assert.equal(
  localizeHostMessage("Switched 'Sales' to connectionOnly (removed 1 worksheet table).", t),
  'ui.vbide.host.pq.switchedConnectionOnlyRemovedOne:{"name":"Sales","count":"1"}',
);
assert.equal(
  localizeHostMessage("Switched 'Sales' to connectionOnly (removed 3 worksheet tables).", t),
  'ui.vbide.host.pq.switchedConnectionOnlyRemovedMany:{"name":"Sales","count":"3"}',
);
assert.equal(
  localizeHostMessage("Loaded 'Sales' to the Data Model.", t),
  'ui.vbide.host.pq.loadedDataModel:{"name":"Sales"}',
);
assert.equal(
  localizeHostMessage("Loaded 'Sales' to worksheet 'Sheet1' at A1.", t),
  'ui.vbide.host.pq.loadedWorksheet:{"name":"Sales","sheet":"Sheet1","cell":"A1"}',
);
assert.equal(
  localizeHostMessage("Loaded 'Sales' to worksheet 'Sheet1' at A1 and the Data Model.", t),
  'ui.vbide.host.pq.loadedWorksheetAndModel:{"name":"Sales","sheet":"Sheet1","cell":"A1"}',
);
assert.equal(
  localizeHostMessage(
    "Loaded-only preview cannot evaluate unsaved draft formulas; switch to Live Eval.",
    t,
  ),
  "ui.vbide.host.pq.loadedOnlyNoDraft",
);
assert.equal(
  localizeHostMessage(
    "Loaded-only preview cannot isolate intermediate step 'Filtered'; switch to Live Eval.",
    t,
  ),
  'ui.vbide.host.pq.loadedOnlyNoStep:{"step":"Filtered"}',
);
assert.equal(
  localizeHostMessage(
    "Loaded-only preview cannot drill into nested M values; switch to Live Eval.",
    t,
  ),
  "ui.vbide.host.pq.loadedOnlyNoDrill",
);
assert.equal(
  localizeHostMessage("Loaded-only preview requires a saved workbook query name.", t),
  "ui.vbide.host.pq.loadedOnlyNeedsSaved",
);
assert.equal(
  localizeHostMessage("Workbook.Queries returned null.", t),
  'ui.vbide.host.pq.comNull:{"member":"Workbook.Queries"}',
);
assert.equal(
  localizeHostMessage(
    "Workbook.Connections.Add2 returned null; existing load targets were kept.",
    t,
  ),
  "ui.vbide.host.pq.modelConnNull",
);
assert.equal(
  localizeHostMessage("Opened Power Query code tab.", t),
  "ui.vbide.host.pq.openedCodeTab",
);
assert.equal(
  localizeHostMessage("Closed Power Query code tab.", t),
  "ui.vbide.host.pq.closedCodeTab",
);

// Step 5 P0 regression guards: moduleNotInRef must NOT hijack unrelated SCM/Sync messages
assert.equal(
  localizeHostMessage("Mod1 is not in main; every line is live", t),
  'ui.vbide.host.scm.notInRefEveryLineLive:{"module":"Mod1","ref":"main"}',
);
assert.equal(
  localizeHostMessage("Mod1 is not in the project; every line is at main", t),
  'ui.vbide.host.scm.notInProjectEveryLineAtRef:{"module":"Mod1","ref":"main"}',
);
assert.equal(
  localizeHostMessage(
    "Sheet1 is a document and is not in the project; a document cannot be re-added from its code alone.",
    t,
  ),
  'ui.vbide.host.scm.cannotReaddKindFromCode:{"module":"Sheet1","kind":"document"}',
);
assert.equal(
  localizeHostMessage("UserForm1: skipped, because the form itself is not in the project.", t),
  'ui.vbide.host.sync.skippedMissingForm:{"module":"UserForm1"}',
);
assert.equal(
  localizeHostMessage("UserForm1: skipped, because UserForm1.frx is not in the folder.", t),
  'ui.vbide.host.sync.skippedMissingSidecar:{"module":"UserForm1","sidecar":"UserForm1.frx"}',
);
assert.equal(
  localizeHostMessage("Mod1.bas is not in the folder any more", t),
  'ui.vbide.host.sync.fileNotInFolderAnymore:{"file":"Mod1.bas"}',
);
assert.equal(
  localizeHostMessage("UserForm1.frm names UserForm1.frx, which is not in the folder", t),
  'ui.vbide.host.sync.sidecarNotInFolder:{"file":"UserForm1.frm","sidecar":"UserForm1.frx"}',
);
assert.equal(
  localizeHostMessage("Mod1 is not in main", t),
  'ui.vbide.host.scm.moduleNotInRef:{"module":"Mod1","ref":"main"}',
);

// attrNotWritten precedes attrDocModule and recursively localizes refusals
assert.equal(
  localizeHostMessage(
    "Annotations not written before saving: Sheet1 is a document module. The editor only takes attributes through an import, and a document module cannot be imported, so its annotations cannot be applied.",
    t,
  ),
  'ui.vbide.host.attributes.notWritten:{"when":"ui.vbide.host.attributes.whenBeforeSaving","refusals":"ui.vbide.host.attributes.documentModuleRefused:{\\"module\\":\\"Sheet1\\"}"}',
);

// testAssertMissing / testAssertOutdated do not leak "- install it first" into {file}
assert.equal(
  localizeHostMessage(
    "the XlideAssert module is not installed in Book1.xlsm - install it first (tests?action=install)",
    t,
  ),
  'ui.vbide.host.tests.assertMissingInstallFirst:{"module":"XlideAssert","file":"Book1.xlsm"}',
);
assert.equal(
  localizeHostMessage(
    "the XlideAssert module is out of date in Book1.xlsm - reinstall it first (tests?action=install)",
    t,
  ),
  'ui.vbide.host.tests.assertOutdatedReinstallFirst:{"module":"XlideAssert","file":"Book1.xlsm"}',
);

// Exact-match casing/punctuation variants and Compile error (error N)
assert.equal(
  localizeHostMessage(
    "The project is stopped in the debugger. Restoring now would reset it and lose the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and restore again.",
    t,
  ),
  "ui.vbide.host.scm.debuggerBlockedRestore",
);
assert.equal(
  localizeHostMessage("The project would not answer its components.", t),
  "ui.vbide.host.tests.componentsUnreadable",
);
assert.equal(
  localizeHostMessage("Compile error: Syntax error (error 35)", t),
  'ui.vbide.host.immediate.compileError:{"detail":"ui.vbide.host.immediate.errorWithNumber:{\\"detail\\":\\"ui.vbide.host.vbe.syntaxError\\",\\"number\\":\\"35\\"}"}',
);

// Multi-host FolderLock + "another process" + Sync design omitted/skipped + Changes/Tests/SCM/Refs/Props
assert.equal(
  localizeHostMessage(
    "Another Office instance is syncing this folder (another process). Wait for it to finish, or choose a different folder.",
    t,
  ),
  'ui.vbide.host.sync.folderLocked:{"who":"ui.vbide.host.sync.anotherProcess"}',
);
assert.equal(
  localizeHostMessage(
    "UserForm1: design omitted (Cannot read form design while the project or a UserForm is running.)",
    t,
  ),
  'ui.vbide.host.sync.designOmitted:{"module":"UserForm1","reason":"ui.vbide.host.designer.cannotReadWhileRunning"}',
);
assert.equal(
  localizeHostMessage(
    "UserForm1: design skipped (Cannot read form design while the project or a UserForm is running.)",
    t,
  ),
  'ui.vbide.host.sync.designSkipped:{"module":"UserForm1","reason":"ui.vbide.host.designer.cannotReadWhileRunning"}',
);
assert.equal(
  localizeHostMessage(
    "2 restored, 1 skipped, 0 already right, to round 3. The accept mark stays where it was: the modules listed below were not returned to it - settle them, then reject again",
    t,
  ),
  'ui.vbide.host.changes.rejectMarkStays:{"summary":"ui.vbide.host.changes.restoreSummary:{\\"restored\\":\\"2\\",\\"skipped\\":\\"1\\",\\"right\\":\\"0\\",\\"boundary\\":\\"3\\"}"}',
);
assert.equal(
  localizeHostMessage("VBA error 11 from VBAProject: Division by zero", t),
  'ui.vbide.host.tests.vbaErrorFromSource:{"number":"11","source":"VBAProject","message":"ui.vbide.host.vbe.divisionByZero"}',
);
assert.equal(
  localizeHostMessage("git did not finish in time and was stopped", t),
  "ui.vbide.host.scm.gitTimedOut",
);
assert.equal(
  localizeHostMessage("Set FastCombine=True on 'Book1.xlsm'.", t),
  'ui.vbide.host.pq.setFastCombine:{"value":"True","workbook":"Book1.xlsm"}',
);
assert.equal(
  localizeHostMessage("Caption: Type mismatch", t),
  'ui.vbide.host.properties.valueError:{"property":"Caption","error":"ui.vbide.host.vbe.typeMismatch"}',
);
assert.equal(
  localizeHostMessage(
    "The analysis engine could not start. Problems, references, and definitions are unavailable until it starts.",
    t,
  ),
  "ui.vbide.host.analysis.engineStartFailed",
);
assert.equal(
  localizeHostMessage(
    "The analysis engine could not start. Problems, references, and definitions are unavailable until it starts. (Windows security or antivirus blocked xlide-engine.exe (Win32 error 4551: Policy blocked))",
    t,
  ),
  "ui.vbide.host.analysis.engineStartFailed (Windows security or antivirus blocked xlide-engine.exe (Win32 error 4551: Policy blocked))",
);
assert.equal(
  localizeHostMessage(
    "Analysis has stopped. The problems listed are from the last pass and will not change. Use Retry Analysis in the Problems pane to start it again.",
    t,
  ),
  "ui.vbide.host.analysis.stopped",
);
assert.equal(
  localizeHostMessage(
    "Analysis has stopped. The problems listed are from the last pass and will not change. Use Retry Analysis in the Problems pane to start it again. (xlide-engine.exe exited unexpectedly (code 134: FATAL ERROR))",
    t,
  ),
  "ui.vbide.host.analysis.stopped (xlide-engine.exe exited unexpectedly (code 134: FATAL ERROR))",
);
assert.equal(
  localizeHostMessage(
    "Analysis has stopped. The problems listed are from the last pass and will not change. Close and reopen the editor to start it again. (xlide-engine.exe exited unexpectedly (code 134: FATAL ERROR))",
    t,
  ),
  "ui.vbide.host.analysis.stopped (xlide-engine.exe exited unexpectedly (code 134: FATAL ERROR))",
);
console.log("ok   localizeHostMessage maps structured codes and C# host messages cleanly");
