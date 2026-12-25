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
assert.equal(localizeHostMessage("Compile error: Syntax error", t), "Compile error: Syntax error");
console.log("ok   localizeHostMessage maps structured codes and C# host messages cleanly");
