import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  appendBufferCommand,
  lineAtCaret,
  prepareLineExecution,
  insertBufferResult,
  insertPlainNewline,
} = await importTsModule("src/immediatebuffer.ts");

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

// 6. shouldPreserveControlFocus keeps focus in Immediate, Find, and panel inputs on passive step follow
const { shouldPreserveControlFocus } = await importTsModule("src/bridge/focusGuard.ts");
const mainEditorDom = {
  nodes: new Set(),
  contains(node) {
    return this.nodes.has(node);
  },
};
const mainEditorInput = { tagName: "DIV", isContentEditable: true, closest: () => null };
mainEditorDom.nodes.add(mainEditorInput);
const findInput = { tagName: "TEXTAREA", closest: (s) => (s.includes(".find-widget") ? {} : null) };
mainEditorDom.nodes.add(findInput);
const immediateInput = {
  tagName: "DIV",
  isContentEditable: true,
  closest: (s) => (s.includes("#immediate-input") ? {} : null),
};
const panelFilter = { tagName: "INPUT", closest: () => null };
const panelSelect = { tagName: "SELECT", closest: () => null };
const searchRowBtn = {
  tagName: "BUTTON",
  closest: (s) => (s.includes("#search-widget") ? {} : null),
};
const modalActionBtn = {
  tagName: "BUTTON",
  closest: (s) => (s.includes('[role="dialog"]') ? {} : null),
};
const alertBtn = {
  tagName: "BUTTON",
  closest: (s) => (s.includes('[role="alertdialog"]') ? {} : null),
};
const toolbarBtn = { tagName: "BUTTON", closest: () => null };

assert.equal(
  shouldPreserveControlFocus(immediateInput, mainEditorDom),
  true,
  "preserves Immediate input",
);
assert.equal(
  shouldPreserveControlFocus(findInput, mainEditorDom),
  true,
  "preserves Monaco Find widget",
);
assert.equal(
  shouldPreserveControlFocus(panelFilter, mainEditorDom),
  true,
  "preserves external panel input",
);
assert.equal(
  shouldPreserveControlFocus(panelSelect, mainEditorDom),
  true,
  "preserves external panel select dropdown",
);
assert.equal(
  shouldPreserveControlFocus(searchRowBtn, mainEditorDom),
  true,
  "preserves XLIDE #search-widget buttons and result rows",
);
assert.equal(
  shouldPreserveControlFocus(modalActionBtn, mainEditorDom),
  true,
  "preserves open modal dialog controls",
);
assert.equal(
  shouldPreserveControlFocus(alertBtn, mainEditorDom),
  true,
  "preserves open alertdialog controls",
);
assert.equal(
  shouldPreserveControlFocus(mainEditorInput, mainEditorDom),
  false,
  "does not block main code editor focus",
);
assert.equal(
  shouldPreserveControlFocus(toolbarBtn, mainEditorDom),
  false,
  "returns focus to editor after toolbar click",
);
assert.equal(shouldPreserveControlFocus(null, mainEditorDom), false, "handles null activeElement");

// 7. appendBufferCommand seeds Evaluate in Immediate cleanly in Free-Edit mode (#636)
assert.deepEqual(appendBufferCommand("", "? myarray(0, 0)"), {
  nextValue: "? myarray(0, 0)",
  nextCaret: 15,
});
assert.deepEqual(appendBufferCommand("? 1 + 1\n2", "? box.Count"), {
  nextValue: "? 1 + 1\n2\n? box.Count",
  nextCaret: 21,
});
assert.deepEqual(appendBufferCommand("? 1 + 1\n2\n", "  ? x\r\n+ 1  "), {
  nextValue: "? 1 + 1\n2\n? x + 1",
  nextCaret: 17,
});

console.log("immediate-buffer: 7/7 passed");
