import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { CallStackStore, parseCallStackFrame } = await importTsModule("src/callstack.ts");

assert.deepEqual(parseCallStackFrame("VBAProject.Module1.Compute", 42), {
  project: "VBAProject",
  module: "Module1",
  procedure: "Compute",
  line: 42,
  raw: "VBAProject.Module1.Compute",
  navigable: true,
});
assert.deepEqual(parseCallStackFrame("Helper.Demo", 5), {
  project: null,
  module: "Helper",
  procedure: "Demo",
  line: 5,
  raw: "Helper.Demo",
  navigable: true,
});
assert.deepEqual(parseCallStackFrame("[<Non-Basic Code>]"), {
  project: null,
  module: "",
  procedure: "[<Non-Basic Code>]",
  line: null,
  raw: "[<Non-Basic Code>]",
  navigable: false,
});
assert.equal(parseCallStackFrame("   "), null);

const store = new CallStackStore();
let updates = 0;
store.onDidChange(() => {
  updates++;
});
store.setFromBreakContext(true, "Helper.Demo", 5);
assert.equal(store.isStopped(), true);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].procedure, "Demo");
assert.equal(updates, 1);

// Idempotent update does not re-emit
store.setFromBreakContext(true, "Helper.Demo", 5);
assert.equal(updates, 1);

// Host-pushed full native call chain (#560) survives routine Locals break-context updates
store.setHostFrames(
  true,
  [
    {
      index: 0,
      project: "VBAProject",
      module: "Module1",
      procedure: "ProcC",
      line: 12,
      raw: "VBAProject.Module1.ProcC",
      navigable: true,
    },
    {
      index: 1,
      project: "VBAProject",
      module: "Module1",
      procedure: "ProcB",
      line: 7,
      raw: "VBAProject.Module1.ProcB",
      navigable: true,
    },
    {
      index: 2,
      project: "VBAProject",
      module: "Module1",
      procedure: "ProcA",
      line: null,
      raw: "VBAProject.Module1.ProcA",
      navigable: true,
    },
  ],
  1,
  true,
);
assert.equal(store.isFullChain(), true);
assert.equal(store.activeFrameIndex(), 1);
assert.equal(store.all().length, 3);
const updatesBeforeContext = updates;
store.setFromBreakContext(true, "Module1.ProcC", 12);
assert.equal(store.all().length, 3);
assert.equal(updates, updatesBeforeContext);

// Switching back to current-procedure mode falls back cleanly to latest break context
store.setHostFrames(true, [], 0, false);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].procedure, "ProcC");

// Host-supplied current-procedure frame preserves exact workbook display name across Locals refreshes
store.setHostFrames(
  true,
  [
    {
      index: 0,
      project: "DebugFixture.xlsm",
      module: "Module1",
      procedure: "Leaf",
      line: 11,
      raw: "DebugFixture.xlsm.Module1.Leaf",
      navigable: true,
    },
  ],
  0,
  false,
);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].procedure, "Leaf");
store.setFromBreakContext(true, null, 11);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].project, "DebugFixture.xlsm");
store.setFromBreakContext(true, "VBAProject.Module1.Leaf", 11);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].project, "DebugFixture.xlsm");

// Resume clears stack immediately
store.setFromBreakContext(false, null, null);
assert.equal(store.isStopped(), false);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 0);
console.log(
  "ok   CallStackStore parses frames, manages full native call chains (#560), and clears on resume",
);
