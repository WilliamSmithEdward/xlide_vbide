import assert from "node:assert/strict";
import { importTsModule, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const monacoStub = `
const proxyHandler = {
  get: (t, k) => (k in t ? t[k] : k === Symbol.toPrimitive ? () => 0 : makeStub()),
  apply: () => makeStub(),
  construct: () => makeStub(),
};
function makeStub() {
  return new Proxy(function () {}, proxyHandler);
}
export const languages = makeStub();
export const Uri = makeStub();
export const KeyCode = { Tab: 2, Backspace: 1 };
export const KeyMod = {};
export class Position {
  constructor(lineNumber, column) {
    this.lineNumber = lineNumber;
    this.column = column;
  }
  equals(other) {
    return !!other && this.lineNumber === other.lineNumber && this.column === other.column;
  }
}
export class Selection extends Position {
  constructor(sLine, sCol, pLine, pCol) {
    super(pLine, pCol);
    this.selectionStartLineNumber = sLine;
    this.selectionStartColumn = sCol;
    this.positionLineNumber = pLine;
    this.positionColumn = pCol;
    this.startLineNumber = Math.min(sLine, pLine);
    this.endLineNumber = Math.max(sLine, pLine);
  }
  isEmpty() {
    return (
      this.selectionStartLineNumber === this.positionLineNumber &&
      this.selectionStartColumn === this.positionColumn
    );
  }
  getPosition() {
    return new Position(this.positionLineNumber, this.positionColumn);
  }
}
export class Range {
  constructor(startLineNumber, startColumn, endLineNumber, endColumn) {
    this.startLineNumber = startLineNumber;
    this.startColumn = startColumn;
    this.endLineNumber = endLineNumber;
    this.endColumn = endColumn;
  }
  static fromPositions(a, b) {
    return new Range(a.lineNumber, a.column, b.lineNumber, b.column);
  }
}
export const editor = {
  TrackedRangeStickiness: { NeverGrowsWhenTypingAtEdges: 1 },
  CursorChangeReason: { NotSet: 0, Explicit: 3 },
  registerCommand: () => ({ dispose() {} }),
  addKeybindingRule: () => ({ dispose() {} }),
};
`;

const { installTypingAutomation } = await importTsModule("src/typing.ts", {
  alias: xlideSpecAlias,
  plugins: [stubMonacoPlugin({ contents: monacoStub })],
});

function makeMockModel(initialLines) {
  let lines = [...initialLines];
  let versionId = 1;
  return {
    uri: { toString: () => "inmemory://model/ReadSQLData" },
    getLanguageId: () => "vba",
    getVersionId: () => versionId,
    getLineCount: () => lines.length,
    getLineContent: (ln) => lines[ln - 1] ?? "",
    getLineMaxColumn: (ln) => (lines[ln - 1]?.length ?? 0) + 1,
    getEOL: () => "\r\n",
    getValue: () => lines.join("\r\n"),
    getValueLength: () => lines.join("\r\n").length,
    getOffsetAt: ({ lineNumber, column }) => {
      let off = 0;
      for (let i = 0; i < lineNumber - 1; i++) {
        off += (lines[i]?.length ?? 0) + 2;
      }
      return off + (column - 1);
    },
    getPositionAt: (offset) => {
      let rem = offset;
      for (let i = 0; i < lines.length; i++) {
        const len = lines[i].length;
        if (rem <= len) {
          return { lineNumber: i + 1, column: rem + 1 };
        }
        rem -= len + 2;
      }
      return { lineNumber: lines.length, column: (lines.at(-1)?.length ?? 0) + 1 };
    },
    deltaDecorations: () => ["dec1"],
    getDecorationRange: () => null,
    pushEditOperations: (_sel, ops) => {
      for (const op of ops) {
        const ln = op.range.startLineNumber - 1;
        const cur = lines[ln] ?? "";
        lines[ln] =
          cur.slice(0, op.range.startColumn - 1) + op.text + cur.slice(op.range.endColumn - 1);
      }
      versionId++;
    },
    setLineAndBump(ln, nextText) {
      lines[ln - 1] = nextText;
      versionId++;
    },
  };
}

const model = makeMockModel(["Option Explicit", "Public Sub test999()", "    ", "End Sub"]);
const listeners = {
  content: [],
  paste: [],
  cursor: [],
  blur: [],
  model: [],
  dispose: [],
};
let position = { lineNumber: 3, column: 5, equals: (o) => o?.lineNumber === 3 && o?.column === 5 };

const mockEditor = {
  getModel: () => model,
  getPosition: () => position,
  setPosition: (p) => {
    position = {
      ...p,
      equals: (o) => o?.lineNumber === p.lineNumber && o?.column === p.column,
    };
  },
  getSelections: () => [],
  getSelection: () => null,
  hasTextFocus: () => true,
  createContextKey: () => ({}),
  pushUndoStop: () => {},
  executeEdits: () => {},
  trigger: () => {},
  onDidChangeModelContent: (fn) => (listeners.content.push(fn), { dispose() {} }),
  onDidPaste: (fn) => (listeners.paste.push(fn), { dispose() {} }),
  onDidChangeCursorPosition: (fn) => (listeners.cursor.push(fn), { dispose() {} }),
  onDidBlurEditorText: (fn) => (listeners.blur.push(fn), { dispose() {} }),
  onDidChangeModel: (fn) => (listeners.model.push(fn), { dispose() {} }),
  onDidDispose: (fn) => (listeners.dispose.push(fn), { dispose() {} }),
};

const canonicalCalls = [];
let nextEdits = [];
const mockBridge = {
  isApplyingHostEdit: false,
  isInBreakMode: () => true,
  hostActiveModel: () => model,
  trace: () => {},
  requestCanonicalCase: async (start, end, length, options) => {
    canonicalCalls.push({ start, end, length, options });
    return nextEdits;
  },
};

installTypingAutomation(mockEditor, mockBridge);

// 1. User types "    Dim stri" on line 3.
model.setLineAndBump(3, "    Dim stri");
position = { lineNumber: 3, column: 13, equals: (o) => o?.lineNumber === 3 && o?.column === 13 };
for (const fn of listeners.content) {
  fn({
    isUndoing: false,
    isRedoing: false,
    isFlush: false,
    changes: [
      {
        range: { startLineNumber: 3, startColumn: 5, endLineNumber: 3, endColumn: 5 },
        rangeLength: 0,
        text: "Dim stri",
      },
    ],
  });
}
for (const fn of listeners.cursor) {
  fn({ position, reason: 0 });
}

// 2. Blur editor 10 times without modifying line 3 (issue #638 blur storm defense).
for (let i = 0; i < 10; i++) {
  for (const fn of listeners.blur) {
    fn();
  }
  await new Promise((r) => setTimeout(r, 5));
}

assert.equal(
  canonicalCalls.length,
  1,
  `expected 1 completeHeader canonicalCase call across 10 blurs on unchanged line, got ${canonicalCalls.length}`,
);
assert.deepEqual(canonicalCalls[0].options, { completeHeader: true });
console.log(
  "ok   repeated blurs on an unchanged touched line fire completeHeader canonicalCase only once",
);

// 3. Typing again on line 3 clears settledHeaderVersion so the next blur settles the updated text.
model.setLineAndBump(3, "    dim stri as string");
nextEdits = [{ start: 38, end: 41, text: "Dim" }];
for (const fn of listeners.content) {
  fn({
    isUndoing: false,
    isRedoing: false,
    isFlush: false,
    changes: [
      {
        range: { startLineNumber: 3, startColumn: 13, endLineNumber: 3, endColumn: 13 },
        rangeLength: 0,
        text: " as string",
      },
    ],
  });
}

for (let i = 0; i < 5; i++) {
  for (const fn of listeners.blur) {
    fn();
  }
  await new Promise((r) => setTimeout(r, 5));
}

assert.equal(
  canonicalCalls.length,
  2,
  `expected 1 fresh canonicalCase call after new typing followed by 5 blurs, got ${canonicalCalls.length - 1}`,
);
console.log(
  "ok   new typing invalidates settledHeaderVersion and deduplicates subsequent blurs after applying recase edits",
);
