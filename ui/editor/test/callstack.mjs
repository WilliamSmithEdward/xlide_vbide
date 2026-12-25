import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { CallStackStore, parseCallStackFrame } = await importTsModule("src/callstack.ts");

assert.deepEqual(parseCallStackFrame("VBAProject.Module1.Compute", 42), {
  project: "VBAProject",
  module: "Module1",
  procedure: "Compute",
  line: 42,
  raw: "VBAProject.Module1.Compute",
});
assert.deepEqual(parseCallStackFrame("Helper.Demo", 5), {
  project: null,
  module: "Helper",
  procedure: "Demo",
  line: 5,
  raw: "Helper.Demo",
});
assert.equal(parseCallStackFrame("   "), null);

const store = new CallStackStore();
let updates = 0;
store.onDidChange(() => {
  updates++;
});
store.setFromBreakContext(true, "Helper.Demo", 5);
assert.equal(store.isStopped(), true);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].procedure, "Demo");
assert.equal(updates, 1);

// Idempotent update does not re-emit
store.setFromBreakContext(true, "Helper.Demo", 5);
assert.equal(updates, 1);

// Resume clears stack immediately
store.setFromBreakContext(false, null, null);
assert.equal(store.isStopped(), false);
assert.equal(store.all().length, 0);
assert.equal(updates, 2);
console.log("ok   CallStackStore parses frames, updates from break context, and clears on resume");
