import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { lineAtCaret, prepareLineExecution, insertBufferResult, insertPlainNewline } =
  await importTsModule("src/immediatebuffer.ts");

// 1. lineAtCaret extracts the exact line from middle of multi-line buffer
const multi = "? 1 + 1\n2\n? 3 * 4";
assert.deepEqual(lineAtCaret(multi, 2), { text: "? 1 + 1", lineStart: 0, lineEnd: 7 });
assert.deepEqual(lineAtCaret(multi, 12), { text: "? 3 * 4", lineStart: 10, lineEnd: 17 });

// 2. prepareLineExecution splits after executed line and places resultOffset directly below
const prep = prepareLineExecution("? 1 + 1\n? 2 + 2", 4);
assert.deepEqual(prep, {
  command: "? 1 + 1",
  nextValue: "? 1 + 1\n\n? 2 + 2",
  resultOffset: 8,
});
assert.equal(prepareLineExecution("   \n? 1", 1), null, "blank line does not execute");

// 3. insertBufferResult inserts directly below the executed line
const inserted = insertBufferResult(prep.nextValue, "2", prep.resultOffset);
assert.equal(inserted.nextValue, "? 1 + 1\n2\n\n? 2 + 2");
assert.equal(inserted.nextCaret, 10);

// 4. insertBufferResult appends cleanly for asynchronous Debug.Print output
const appended = insertBufferResult("? 1 + 1\n2", "hello", null);
assert.equal(appended.nextValue, "? 1 + 1\n2\nhello\n");

// 5. insertPlainNewline handles Ctrl+Enter mid-line without executing
const nl = insertPlainNewline("Debug.Print 1", 5, 5);
assert.deepEqual(nl, { nextValue: "Debug\n.Print 1", nextCaret: 6 });

console.log("immediate-buffer: 5/5 passed");
