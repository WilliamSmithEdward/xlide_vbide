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
  localizeHostMessage("committed 2 module(s) as a1b2c3d", t),
  'ui.vbide.host.scm.committedModules:{"count":"2","short":"a1b2c3d"}',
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
