import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { localizeHostMessage } = await importTsModule("src/hostmessagei18n.ts");
const t = (key, params) => `${key}${params ? ":" + JSON.stringify(params) : ""}`;

assert.equal(
  localizeHostMessage("The debugger is no longer paused; the line was not executed.", t),
  "ui.vbide.host.immediate.notPaused",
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
assert.equal(localizeHostMessage("Compile error: Syntax error", t), "Compile error: Syntax error");
console.log("ok   localizeHostMessage maps structured codes and C# host messages cleanly");
