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
console.log("ok   localizeHostMessage maps structured codes and C# host messages cleanly");
