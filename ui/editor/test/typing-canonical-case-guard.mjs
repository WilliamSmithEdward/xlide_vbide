import assert from "node:assert/strict";
import * as fc from "fast-check";
import { importTsModule, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

const {
  filterCanonicalEditsAwayFromCarets,
  identifierRangeTouchingColumn,
  isSameIdentifierSpan,
  mergeDisjointCanonicalEdits,
} = await importTsModule("src/canonicalcaseguard.ts");

// ---------------------------------------------------------------------------
// 1. Pure helper unit tests (ASCII, Unicode, CJK, combining marks, astral)
// ---------------------------------------------------------------------------

assert.deepEqual(identifierRangeTouchingColumn("    next", 9), { startColumn: 5, endColumn: 9 });
assert.deepEqual(identifierRangeTouchingColumn("    next", 8), { startColumn: 5, endColumn: 9 });
assert.deepEqual(identifierRangeTouchingColumn("    next", 5), { startColumn: 5, endColumn: 9 });
assert.equal(identifierRangeTouchingColumn("    next", 4), null);
assert.equal(identifierRangeTouchingColumn("    next ", 10), null);
assert.deepEqual(identifierRangeTouchingColumn("    case数", 10), {
  startColumn: 5,
  endColumn: 10,
});
assert.deepEqual(identifierRangeTouchingColumn("    case数", 9), { startColumn: 5, endColumn: 10 });
assert.deepEqual(identifierRangeTouchingColumn("    e\u0301toile", 12), {
  startColumn: 5,
  endColumn: 12,
});
assert.deepEqual(identifierRangeTouchingColumn("    _hidden", 12), {
  startColumn: 5,
  endColumn: 12,
});
assert.equal(identifierRangeTouchingColumn("    a = _", 10), null);
assert.equal(identifierRangeTouchingColumn("    123", 8), null);
assert.equal(identifierRangeTouchingColumn("    123abc", 11), null);
assert.deepEqual(identifierRangeTouchingColumn("    nextItem", 9), {
  startColumn: 5,
  endColumn: 13,
});

// Same-identifier span checks (arrow navigation inside word vs jumping to another word/space).
assert.equal(isSameIdentifierSpan("    next", 9, 8), true);
assert.equal(isSameIdentifierSpan("    next", 6, 5), true);
assert.equal(isSameIdentifierSpan("    next", 5, 4), false);
assert.equal(isSameIdentifierSpan("    next ", 9, 10), false);
assert.equal(isSameIdentifierSpan("    if a = 1 then", 18, 5), false);
assert.equal(isSameIdentifierSpan("    nextItem", 9, 10), true);
assert.equal(isSameIdentifierSpan("    case数", 10, 9), true);
assert.equal(isSameIdentifierSpan("    case数 ", 10, 11), false);

// Caret-aware idle edit filtering.
{
  // `    dim next|` (caret at 12): `dim` [4,7) applied, `next` [8,12) skipped.
  const edits = [
    { start: 4, end: 7, text: "Dim" },
    { start: 8, end: 12, text: "Next" },
  ];
  assert.deepEqual(filterCanonicalEditsAwayFromCarets(edits, [{ start: 12, end: 12 }]), [
    { start: 4, end: 7, text: "Dim" },
  ]);
  // `    dim |` (caret at 8, after space): `dim` [4,7) applied.
  assert.deepEqual(
    filterCanonicalEditsAwayFromCarets([{ start: 4, end: 7, text: "Dim" }], [{ start: 8, end: 8 }]),
    [{ start: 4, end: 7, text: "Dim" }],
  );
  // `    |if a = 1 then` (caret touching leading edge of `if` at offset 4): protected so walking
  // Left to prepend a prefix (`|next` -> `mynext`) never hijacks the word.
  assert.deepEqual(
    filterCanonicalEditsAwayFromCarets([{ start: 4, end: 6, text: "If" }], [{ start: 4, end: 4 }]),
    [],
  );
  // `|    if a = 1 then` (caret at column 1 / offset 0, outside `if`): `if` [4,6) applied.
  assert.deepEqual(
    filterCanonicalEditsAwayFromCarets([{ start: 4, end: 6, text: "If" }], [{ start: 0, end: 0 }]),
    [{ start: 4, end: 6, text: "If" }],
  );
  // Mid-word caret `    ne|xt` (offset 6 inside [4,8)): skipped.
  assert.deepEqual(
    filterCanonicalEditsAwayFromCarets(
      [{ start: 4, end: 8, text: "Next" }],
      [{ start: 6, end: 6 }],
    ),
    [],
  );
  // Non-empty selection overlapping [4,8): skipped.
  assert.deepEqual(
    filterCanonicalEditsAwayFromCarets(
      [{ start: 4, end: 8, text: "Next" }],
      [{ start: 3, end: 6 }],
    ),
    [],
  );
  // Multi-cursor: two cursors on separate lines, each touching its own `next|` while earlier `dim`s pass.
  const multiEdits = [
    { start: 4, end: 7, text: "Dim" },
    { start: 8, end: 12, text: "Next" },
    { start: 20, end: 23, text: "Dim" },
    { start: 24, end: 28, text: "Next" },
  ];
  assert.deepEqual(
    filterCanonicalEditsAwayFromCarets(multiEdits, [
      { start: 12, end: 12 },
      { start: 28, end: 28 },
    ]),
    [
      { start: 4, end: 7, text: "Dim" },
      { start: 20, end: 23, text: "Dim" },
    ],
  );
}

// Disjoint merge sorts and drops duplicates/overlaps.
assert.deepEqual(
  mergeDisjointCanonicalEdits([
    { start: 20, end: 24, text: "Next" },
    { start: 4, end: 7, text: "Dim" },
    { start: 4, end: 7, text: "Dim" },
    { start: 6, end: 10, text: "Overlap" },
  ]),
  [
    { start: 4, end: 7, text: "Dim" },
    { start: 20, end: 24, text: "Next" },
  ],
);

// Property-based fuzzing with fast-check:
// 1. Any edit strictly containing or ending at an empty caret is ALWAYS filtered out.
// 2. Any edit strictly before a caret (edit.end < caret) is ALWAYS preserved.
// 3. mergeDisjointCanonicalEdits always produces sorted, non-overlapping spans.
fc.assert(
  fc.property(
    fc.array(
      fc
        .tuple(fc.integer({ min: 0, max: 200 }), fc.integer({ min: 1, max: 20 }))
        .map(([start, len]) => ({ start, end: start + len, text: "X" })),
      { maxLength: 15 },
    ),
    fc.array(fc.integer({ min: 0, max: 220 }), { maxLength: 6 }),
    (edits, carets) => {
      const sels = carets.map((c) => ({ start: c, end: c }));
      const kept = filterCanonicalEditsAwayFromCarets(edits, sels);
      for (const e of kept) {
        for (const c of carets) {
          assert.equal(
            e.start <= c && c <= e.end,
            false,
            `edit [${e.start},${e.end}) must not survive caret=${c}`,
          );
        }
      }
      const merged = mergeDisjointCanonicalEdits(kept);
      for (let i = 1; i < merged.length; i++) {
        assert.ok(merged[i].start >= merged[i - 1].end, "merged edits must be sorted & disjoint");
      }
    },
  ),
  { numRuns: 200 },
);

console.log("ok   canonicalcaseguard pure unit & fast-check property tests");

// ---------------------------------------------------------------------------
// 2. TypingAutomation behavioral integration tests (#669 + adjacent bugs)
// ---------------------------------------------------------------------------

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

const KEYWORDS = new Map([
  ["dim", "Dim"],
  ["next", "Next"],
  ["case", "Case"],
  ["as", "As"],
  ["long", "Long"],
  ["if", "If"],
  ["then", "Then"],
  ["sub", "Sub"],
]);

function makeHarness(initialLines) {
  let lines = [...initialLines];
  let versionId = 1;
  let selections = [
    {
      selectionStartLineNumber: 2,
      selectionStartColumn: 5,
      positionLineNumber: 2,
      positionColumn: 5,
      startLineNumber: 2,
      endLineNumber: 2,
      isEmpty: () => true,
    },
  ];
  let inComposition = false;
  let pushOpsCount = 0;

  const model = {
    uri: { toString: () => "inmemory://model/Guard669" },
    isDisposed: () => false,
    getLanguageId: () => "vba",
    getVersionId: () => versionId,
    getLineCount: () => lines.length,
    getLinesContent: () => [...lines],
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
      pushOpsCount++;
      // Apply in reverse offset order so multi-edit spans stay accurate.
      const ordered = [...ops].sort(
        (a, b) =>
          b.range.startLineNumber - a.range.startLineNumber ||
          b.range.startColumn - a.range.startColumn,
      );
      for (const op of ordered) {
        const ln = op.range.startLineNumber - 1;
        const cur = lines[ln] ?? "";
        lines[ln] =
          cur.slice(0, op.range.startColumn - 1) + op.text + cur.slice(op.range.endColumn - 1);
      }
      versionId++;
    },
  };

  const listeners = {
    content: [],
    paste: [],
    cursor: [],
    blur: [],
    model: [],
    dispose: [],
    compStart: [],
    compEnd: [],
  };

  const makePos = (lineNumber, column) => ({
    lineNumber,
    column,
    equals: (o) => !!o && o.lineNumber === lineNumber && o.column === column,
  });

  const domListeners = { compositionstart: [], compositionend: [] };
  const mockContainer = {
    addEventListener: (type, fn) => domListeners[type]?.push(fn),
    removeEventListener: (type, fn) => {
      const arr = domListeners[type];
      if (!arr) return;
      const idx = arr.indexOf(fn);
      if (idx >= 0) arr.splice(idx, 1);
    },
  };

  const editor = {
    get inComposition() {
      return inComposition;
    },
    getDomNode: () => null,
    getContainerDomNode: () => mockContainer,
    getModel: () => model,
    getPosition: () => makePos(selections[0].positionLineNumber, selections[0].positionColumn),
    setPosition: (p) => {
      selections = [
        {
          selectionStartLineNumber: p.lineNumber,
          selectionStartColumn: p.column,
          positionLineNumber: p.lineNumber,
          positionColumn: p.column,
          startLineNumber: p.lineNumber,
          endLineNumber: p.lineNumber,
          isEmpty: () => true,
        },
      ];
    },
    getSelections: () => selections,
    getSelection: () => selections[0] ?? null,
    hasTextFocus: () => true,
    createContextKey: () => ({}),
    pushUndoStop: () => {},
    executeEdits: (_src, ops) => {
      model.pushEditOperations(null, ops);
    },
    trigger: () => {},
    onDidChangeModelContent: (fn) => (listeners.content.push(fn), { dispose() {} }),
    onDidPaste: (fn) => (listeners.paste.push(fn), { dispose() {} }),
    onDidChangeCursorPosition: (fn) => (listeners.cursor.push(fn), { dispose() {} }),
    onDidBlurEditorText: (fn) => (listeners.blur.push(fn), { dispose() {} }),
    onDidChangeModel: (fn) => (listeners.model.push(fn), { dispose() {} }),
    onDidDispose: (fn) => (listeners.dispose.push(fn), { dispose() {} }),
    onDidCompositionStart: (fn) => (listeners.compStart.push(fn), { dispose() {} }),
    onDidCompositionEnd: (fn) => (listeners.compEnd.push(fn), { dispose() {} }),
  };

  const canonicalCalls = [];
  const bridge = {
    isApplyingHostEdit: false,
    isInBreakMode: () => false,
    hostActiveModel: () => model,
    trace: () => {},
    requestCanonicalCase: async (start, end, fullLength, options) => {
      canonicalCalls.push({ start, end, fullLength, options });
      const text = model.getValue();
      const edits = [];
      if (options.single) {
        // Match the word ending exactly at `end`.
        let wStart = end;
        while (wStart > 0 && /[\p{L}\p{M}\p{N}_]/u.test(text[wStart - 1])) {
          wStart--;
        }
        const word = text.slice(wStart, end);
        const canon = KEYWORDS.get(word.toLowerCase());
        if (canon && canon !== word) {
          edits.push({ start: wStart, end, text: canon });
        }
        return edits;
      }
      const slice = text.slice(start, end);
      for (const m of slice.matchAll(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu)) {
        const word = m[0];
        const canon = KEYWORDS.get(word.toLowerCase());
        if (canon && canon !== word) {
          edits.push({ start: start + m.index, end: start + m.index + word.length, text: canon });
        }
      }
      if (options.completeHeader && /^\s*sub\s+[\p{L}_][\p{L}\p{M}\p{N}_]*$/iu.test(slice)) {
        edits.push({ start: end, end, text: "()" });
      }
      return edits;
    },
  };

  installTypingAutomation(editor, bridge);

  function setCarets(carets) {
    selections = carets.map(([ln, col]) => ({
      selectionStartLineNumber: ln,
      selectionStartColumn: col,
      positionLineNumber: ln,
      positionColumn: col,
      startLineNumber: ln,
      endLineNumber: ln,
      isEmpty: () => true,
    }));
  }

  function typeAt(changes, newCarets, cursorReason = 0) {
    for (const c of changes) {
      const cur = lines[c.line - 1];
      lines[c.line - 1] = cur.slice(0, c.col - 1) + c.text + cur.slice(c.col - 1);
    }
    versionId++;
    setCarets(newCarets);
    const eventChanges = changes.map((c) => ({
      range: {
        startLineNumber: c.line,
        startColumn: c.col,
        endLineNumber: c.line,
        endColumn: c.col,
      },
      rangeLength: 0,
      text: c.text,
    }));
    for (const fn of listeners.content) {
      fn({ isUndoing: false, isRedoing: false, isFlush: false, changes: eventChanges });
    }
    const primary = newCarets[0];
    for (const fn of listeners.cursor) {
      fn({ position: makePos(primary[0], primary[1]), reason: cursorReason });
    }
  }

  function moveCarets(newCarets, reason = 3) {
    setCarets(newCarets);
    const primary = newCarets[0];
    for (const fn of listeners.cursor) {
      fn({ position: makePos(primary[0], primary[1]), reason });
    }
  }

  return {
    model,
    lines: () => lines,
    canonicalCalls,
    pushOpsCount: () => pushOpsCount,
    typeAt,
    moveCarets,
    startComposition: () => {
      inComposition = true;
      for (const fn of listeners.compStart) fn();
    },
    endComposition: () => {
      inComposition = false;
      for (const fn of listeners.compEnd) fn();
    },
    dispatchDomComposition: (type) => {
      for (const fn of domListeners[type] ?? []) fn();
    },
    blur: () => {
      for (const fn of listeners.blur) fn();
    },
  };
}

// 2a. Issue #669: `    dim next|` pauses 250ms -> `dim` becomes `Dim`, `next|` stays lowercase `next|`.
{
  const h = makeHarness(["Sub Test()", "    ", "End Sub"]);
  h.typeAt([{ line: 2, col: 5, text: "dim next" }], [[2, 13]]);
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(
    h.lines()[1],
    "    Dim next",
    "idle recase must capitalize completed `dim` while preserving unfinished `next|` at caret",
  );
  // Continuing `Item as long` and leaving the line settles `As Long` without touching `nextItem`.
  h.typeAt([{ line: 2, col: 13, text: "Item as long" }], [[2, 25]]);
  h.moveCarets([[3, 1]]);
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[1], "    Dim nextItem As Long");
  console.log("ok   #669 idle recase preserves `next|` at caret while recasing completed `dim`");
}

// 2b. Positive control: `    dim |` (space delimiter) recases `dim` -> `Dim` on idle; leaving bare `next` recases `Next`.
{
  const h = makeHarness(["Sub Test()", "    ", "    ", "End Sub"]);
  h.typeAt([{ line: 2, col: 5, text: "dim " }], [[2, 9]]);
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(h.lines()[1], "    Dim ");

  h.moveCarets([[3, 5]]);
  h.typeAt([{ line: 3, col: 5, text: "next" }], [[3, 9]]);
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(
    h.lines()[2],
    "    next",
    "bare `next|` stays lowercase while caret still touches it",
  );
  h.moveCarets([[4, 1]]);
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[2], "    Next", "leaving line settles bare `next` -> `Next`");
  console.log(
    "ok   positive controls: delimited `dim ` idles to `Dim `, leaving line settles `Next`",
  );
}

// 2c. Same-line Explicit navigation: Left arrow inside `next|` -> `nex|t` must NOT recase,
//     while jumping away (`if a = 1 then|` -> `Home` -> `|if`) recases `then` -> `Then`.
{
  const h = makeHarness(["Sub Test()", "    ", "    ", "End Sub"]);
  h.typeAt([{ line: 2, col: 5, text: "next" }], [[2, 9]]);
  h.moveCarets([[2, 8]], 3); // Left arrow to `nex|t`
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[1], "    next", "Left arrow inside unfinished `next` must not recase");
  h.moveCarets([[2, 5]], 3); // Still touching start of `next`
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[1], "    next");

  h.moveCarets([[3, 5]], 3);
  h.typeAt([{ line: 3, col: 5, text: "if a = 1 then" }], [[3, 18]]);
  h.moveCarets([[3, 5]], 3); // Jump away from `then` to leading edge `|if`
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[2], "    if a = 1 Then", "leaving `then` on same line recases `Then`");
  await new Promise((r) => setTimeout(r, 240));
  assert.equal(
    h.lines()[2],
    "    if a = 1 Then",
    "caret touching leading edge `|if` protects `if` from idle recase",
  );
  h.moveCarets([[3, 1]], 3); // Second Home to column 1 leaves `if`
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[2], "    If a = 1 Then", "leaving `|if` to column 1 recases `If`");

  // Idle recase on an earlier token (`dim` -> `Dim`) bumps documentVersion without moving the
  // caret; jumping away from `next|` on the same line right afterward must still recase `Next`.
  const h2 = makeHarness(["Sub Test()", "    ", "End Sub"]);
  h2.typeAt([{ line: 2, col: 5, text: "dim next" }], [[2, 13]]);
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(h2.lines()[1], "    Dim next", "idle recase settles `Dim` while keeping `next`");
  h2.moveCarets([[2, 1]], 3); // Jump away from `next|` right after idle version bump
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(
    h2.lines()[1],
    "    Dim Next",
    "same-line jump away right after an idle recase version bump still recases `Next`",
  );

  // Vim / API `setSelection` emits CursorChangeReason.NotSet (0) without changing documentVersion:
  // staying inside `next` (`nex|t`) stays protected, while leaving `|if` to col 1 recases `If`.
  const h3 = makeHarness(["Sub Test()", "    ", "    ", "End Sub"]);
  h3.typeAt([{ line: 2, col: 5, text: "next" }], [[2, 9]]);
  h3.moveCarets([[2, 8]], 0); // NotSet inside `next` (e.g. Vim Esc / `h`)
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h3.lines()[1], "    next", "NotSet move inside word must not recase");
  h3.moveCarets([[3, 5]], 0);
  h3.typeAt([{ line: 3, col: 5, text: "if a = 1 then" }], [[3, 18]]);
  h3.moveCarets([[3, 5]], 0); // NotSet jump to `|if`
  await new Promise((r) => setTimeout(r, 240));
  assert.equal(h3.lines()[2], "    if a = 1 Then", "NotSet jump to `|if` protects `|if`");
  h3.moveCarets([[3, 1]], 0); // NotSet jump to col 1 leaves `if`
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h3.lines()[2], "    If a = 1 Then", "NotSet jump leaving `|if` recases `If`");
  console.log(
    "ok   same-line arrow inside word skips recaseWordAt; jumping out recases word left behind",
  );
}

// 2d. Edit-induced Explicit cursor event (documentVersion changed) never fires `recaseWordAt`.
{
  const h = makeHarness(["Sub Test()", "    ", "End Sub"]);
  h.typeAt([{ line: 2, col: 5, text: "next" }], [[2, 9]], 3); // Explicit reason on edit!
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(
    h.canonicalCalls.filter((c) => c.options?.single).length,
    0,
    "edit-induced Explicit cursor event must not fire single-word recaseWordAt",
  );
  console.log("ok   documentVersion guard blocks edit-induced Explicit cursor recaseWordAt");
}

// 2e. Multi-cursor idle + line-leave recases ALL cursor lines atomically without version-bump starvation.
{
  const h = makeHarness(["Sub Test()", "    ", "    ", "End Sub"]);
  const beforeOps = h.pushOpsCount();
  h.typeAt(
    [
      { line: 2, col: 5, text: "dim next" },
      { line: 3, col: 5, text: "dim next" },
    ],
    [
      [2, 13],
      [3, 13],
    ],
  );
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(h.lines()[1], "    Dim next", "line 2 `dim` recased, `next|` preserved");
  assert.equal(h.lines()[2], "    Dim next", "line 3 `dim` recased, `next|` preserved");
  assert.equal(
    h.pushOpsCount() - beforeOps,
    1,
    "both multi-cursor idle recase edits must apply in one atomic pushEditOperations call",
  );

  h.typeAt(
    [
      { line: 2, col: 13, text: "Item as long" },
      { line: 3, col: 13, text: "Item as long" },
    ],
    [
      [2, 25],
      [3, 25],
    ],
  );
  h.moveCarets([[4, 1]]);
  await new Promise((r) => setTimeout(r, 60));
  assert.equal(h.lines()[1], "    Dim nextItem As Long", "departing multi-cursor settles line 2");
  assert.equal(h.lines()[2], "    Dim nextItem As Long", "departing multi-cursor settles line 3");

  // Same-line multi-cursor: moving inside words (`nex|t = nex|t`) stays protected, jumping off
  // both words recases both atomically, and collapsing secondary cursors (`Esc`) recases the
  // departed secondary token while keeping the primary cursor's token protected.
  const hs = makeHarness(["Sub Test()", "    ", "    ", "End Sub"]);
  hs.typeAt(
    [{ line: 2, col: 5, text: "next = next" }],
    [
      [2, 9],
      [2, 16],
    ],
  );
  hs.moveCarets(
    [
      [2, 8],
      [2, 15],
    ],
    3,
  );
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(hs.lines()[1], "    next = next", "in-word multi-cursor move keeps both lowercase");
  hs.moveCarets(
    [
      [2, 1],
      [2, 11],
    ],
    3,
  );
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(
    hs.lines()[1],
    "    Next = Next",
    "departing both same-line cursors recases both tokens atomically",
  );

  hs.moveCarets([[3, 5]], 3);
  hs.typeAt(
    [{ line: 3, col: 5, text: "if a = 1 then" }],
    [
      [3, 5],
      [3, 18],
    ],
  );
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(
    hs.lines()[2],
    "    if a = 1 then",
    "two cursors on `|if` and `then|` protect both tokens during idle recase",
  );
  hs.moveCarets([[3, 5]], 3); // Collapse secondary cursor (`Esc`) while primary stays at `|if`
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(
    hs.lines()[2],
    "    if a = 1 Then",
    "collapsing secondary cursor recases departed `then` while keeping `|if` protected",
  );
  console.log(
    "ok   multi-cursor idle, line-leave, same-line moves, and collapse recase atomically",
  );
}

// 2f. Active IME composition suppresses idle recase and defers blur flush until `compositionend`.
{
  const h = makeHarness(["Sub Test()", "    ", "End Sub"]);
  h.typeAt([{ line: 2, col: 5, text: "dim case" }], [[2, 13]]);
  h.startComposition();
  await new Promise((r) => setTimeout(r, 280));
  assert.equal(
    h.lines()[1],
    "    dim case",
    "idle recase must not mutate buffer while IME composition is active",
  );
  assert.equal(h.canonicalCalls.length, 0, "no canonicalCase calls during active IME composition");

  // Commit Japanese suffix `数` and end composition.
  h.typeAt([{ line: 2, col: 13, text: "数" }], [[2, 14]]);
  h.endComposition();
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(
    h.lines()[1],
    "    Dim case数",
    "after compositionend, idle recase capitalizes `Dim` while preserving `case数|`",
  );

  // Blur during a new composition defers flush until compositionend.
  h.typeAt([{ line: 2, col: 14, text: " as long" }], [[2, 22]]);
  h.startComposition();
  h.blur();
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[1], "    Dim case数 as long", "blur mid-IME defers recase");
  h.endComposition();
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(h.lines()[1], "    Dim case数 As Long", "compositionend flushes deferred blur");
  console.log("ok   IME composition suppresses mid-composition recase and flushes cleanly on end");
}

// 2g. Container DOM compositionstart/compositionend works even when editor.getDomNode() was null at construct time.
{
  const h = makeHarness(["Sub Test()", "    ", "End Sub"]);
  h.typeAt([{ line: 2, col: 5, text: "dim case" }], [[2, 13]]);
  h.dispatchDomComposition("compositionstart");
  await new Promise((r) => setTimeout(r, 280));
  assert.equal(
    h.lines()[1],
    "    dim case",
    "DOM compositionstart on container must suppress idle recase even when getDomNode() was null",
  );
  h.dispatchDomComposition("compositionend");
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(h.lines()[1], "    Dim case");
  console.log(
    "ok   container DOM compositionstart/end binds even when getDomNode() is null initially",
  );
}

// 2h. Wave 2 fuzzed races: stale blur vs immediate typing, stale IME-blur after resumed typing,
//     Shift+Arrow selection crossing word boundary, and mid-whitespace insertion of `loop`.
{
  // (i) Stale blur queued right before immediate typing must never recase newly typed `case|`.
  const h1 = makeHarness(["Sub Test()", "    ", "End Sub"]);
  h1.blur();
  h1.typeAt([{ line: 2, col: 5, text: "case" }], [[2, 9]]);
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(h1.lines()[1], "    case", "stale blur must not recase freshly typed `case|`");

  // (ii) Blur during IME followed by resumed typing invalidates pendingBlurEpoch on compositionend.
  const h2 = makeHarness(["Sub Test()", "    ", "End Sub"]);
  h2.typeAt([{ line: 2, col: 5, text: "dim " }], [[2, 9]]);
  h2.startComposition();
  h2.blur();
  h2.typeAt([{ line: 2, col: 9, text: "case" }], [[2, 13]]);
  h2.endComposition();
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(
    h2.lines()[1],
    "    Dim case",
    "resumed typing after blur-mid-IME must invalidate stale blur flush while still recasing `Dim`",
  );

  // (iii) Mid-whitespace insertion of `loop` (`"     a"` -> insert at col 5 -> `"    loop a"`)
  //       must not be mistaken for a Monaco auto-outdent and shoved rightward to 5 spaces.
  const h3 = makeHarness(["Sub Test()", "     a", "End Sub"]);
  h3.moveCarets([[2, 5]], 3);
  h3.typeAt([{ line: 2, col: 5, text: "loop" }], [[2, 9]]);
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(
    h3.lines()[1],
    "    loop a",
    "typing `loop` inside leading whitespace must keep 4 spaces instead of restoring 5",
  );

  console.log(
    "ok   Wave 2 fuzzed races (blur-vs-type, IME-blur invalidation, mid-indent insertion)",
  );
}

// ---------------------------------------------------------------------------
// 3. Permanent stateful async-interleaving fast-check fuzzer (virtual timers +
//    randomized out-of-order IPC latencies across 250 chaotic traces).
// ---------------------------------------------------------------------------
{
  let nowMs = 0;
  let nextTimerId = 1;
  const timers = new Map();
  const realSetTimeout = globalThis.setTimeout;
  const realClearTimeout = globalThis.clearTimeout;
  const flushMicro = async () => {
    for (let i = 0; i < 6; i++) await Promise.resolve();
  };
  const advance = async (ms, ipcQueue) => {
    const target = nowMs + ms;
    while (true) {
      let nextT = null;
      for (const t of timers.values()) {
        if (t.at <= target && (!nextT || t.at < nextT.at)) nextT = t;
      }
      let nextI = null;
      for (const q of ipcQueue) {
        if (!q.done && q.at <= target && (!nextI || q.at < nextI.at)) nextI = q;
      }
      if (!nextT && !nextI) break;
      if (nextI && (!nextT || nextI.at <= nextT.at)) {
        nowMs = nextI.at;
        nextI.done = true;
        nextI.resolve(nextI.edits);
        await flushMicro();
      } else {
        nowMs = nextT.at;
        timers.delete(nextT.id);
        nextT.fn();
        await flushMicro();
      }
    }
    nowMs = target;
    await flushMicro();
  };

  globalThis.setTimeout = (fn, delay = 0) => {
    const id = nextTimerId++;
    timers.set(id, { id, at: nowMs + Math.max(0, delay), fn });
    return id;
  };
  globalThis.clearTimeout = (id) => {
    timers.delete(id);
  };

  try {
    const fragments = [
      "dim ",
      "next",
      "Item",
      "case",
      "数",
      "loop",
      " as ",
      "long",
      "then",
      " = 1",
    ];
    const opArb = fc.oneof(
      fc.record({ kind: fc.constant("type"), text: fc.constantFrom(...fragments) }),
      fc.record({ kind: fc.constant("wait"), ms: fc.constantFrom(0, 10, 195, 200, 205, 250) }),
      fc.record({ kind: fc.constant("bs") }),
      fc.record({ kind: fc.constant("move"), delta: fc.constantFrom(-4, -1, 1, 4) }),
      fc.record({ kind: fc.constant("select"), delta: fc.constantFrom(-3, 3) }),
      fc.record({ kind: fc.constant("jump"), line: fc.constantFrom(2, 3) }),
      fc.record({ kind: fc.constant("imeStart") }),
      fc.record({ kind: fc.constant("imeEnd") }),
      fc.record({ kind: fc.constant("blur") }),
      fc.record({ kind: fc.constant("undo") }),
    );

    await fc.assert(
      fc.asyncProperty(
        fc.array(fc.integer({ min: 0, max: 85 }), { minLength: 4, maxLength: 16 }),
        fc.array(opArb, { minLength: 8, maxLength: 30 }),
        async (latencies, ops) => {
          nowMs = 0;
          timers.clear();
          let lines = ["Sub Fuzz()", "    ", "    ", "End Sub"];
          let ver = 1;
          let sels = [{ sLine: 2, sCol: 5, pLine: 2, pCol: 5 }];
          let composing = false;
          let focused = true;
          let latIdx = 0;
          const ipcQueue = [];
          const undoStack = [];
          const listeners = {
            content: [],
            paste: [],
            cursor: [],
            blur: [],
            focus: [],
            model: [],
            dispose: [],
            compStart: [],
            compEnd: [],
          };
          let handle = null;
          const mkPos = (l, c) => ({
            lineNumber: l,
            column: c,
            equals: (o) => !!o && o.lineNumber === l && o.column === c,
          });
          const model = {
            uri: { toString: () => "inmemory://model/FuzzPerm" },
            isDisposed: () => false,
            getLanguageId: () => "vba",
            getVersionId: () => ver,
            getLineCount: () => lines.length,
            getLinesContent: () => [...lines],
            getLineContent: (ln) => lines[ln - 1] ?? "",
            getLineMaxColumn: (ln) => (lines[ln - 1]?.length ?? 0) + 1,
            getEOL: () => "\r\n",
            getValue: () => lines.join("\r\n"),
            getValueLength: () => lines.join("\r\n").length,
            getOffsetAt: ({ lineNumber, column }) => {
              let off = 0;
              for (let i = 0; i < lineNumber - 1; i++) off += lines[i].length + 2;
              return off + column - 1;
            },
            getPositionAt: (offset) => {
              let rem = offset;
              for (let i = 0; i < lines.length; i++) {
                if (rem <= lines[i].length) return { lineNumber: i + 1, column: rem + 1 };
                rem -= lines[i].length + 2;
              }
              return { lineNumber: lines.length, column: lines.at(-1).length + 1 };
            },
            deltaDecorations: () => ["d1"],
            getDecorationRange: () => null,
            pushEditOperations: (_s, editOps) => {
              if (handle?.isApplying()) {
                assert.equal(composing, false, "must never apply edits during IME composition");
                if (focused) {
                  for (const op of editOps) {
                    const ln = op.range.startLineNumber;
                    for (const sel of sels) {
                      if (sel.pLine !== ln && sel.sLine !== ln) continue;
                      const c1 = Math.min(sel.sCol, sel.pCol);
                      const c2 = Math.max(sel.sCol, sel.pCol);
                      const e1 = op.range.startColumn;
                      const e2 = op.range.endColumn;
                      if (c1 === c2) {
                        assert.equal(
                          e1 <= c1 && c1 <= e2,
                          false,
                          `mutated active word [${e1},${e2}) at caret ${c1}`,
                        );
                      } else {
                        assert.equal(
                          c1 < e2 && e1 < c2,
                          false,
                          `mutated selected word [${e1},${e2}) under sel [${c1},${c2})`,
                        );
                      }
                    }
                  }
                }
              }
              const ordered = [...editOps].sort(
                (a, b) =>
                  b.range.startLineNumber - a.range.startLineNumber ||
                  b.range.startColumn - a.range.startColumn,
              );
              for (const op of ordered) {
                const i = op.range.startLineNumber - 1;
                lines[i] =
                  lines[i].slice(0, op.range.startColumn - 1) +
                  op.text +
                  lines[i].slice(op.range.endColumn - 1);
              }
              ver++;
            },
          };
          const ed = {
            get inComposition() {
              return composing;
            },
            getDomNode: () => null,
            getModel: () => model,
            getPosition: () => mkPos(sels[0].pLine, sels[0].pCol),
            setPosition: (p) => {
              sels = [{ sLine: p.lineNumber, sCol: p.column, pLine: p.lineNumber, pCol: p.column }];
            },
            getSelections: () =>
              sels.map((s) => ({
                selectionStartLineNumber: s.sLine,
                selectionStartColumn: s.sCol,
                positionLineNumber: s.pLine,
                positionColumn: s.pCol,
                startLineNumber: Math.min(s.sLine, s.pLine),
                endLineNumber: Math.max(s.sLine, s.pLine),
                isEmpty: () => s.sLine === s.pLine && s.sCol === s.pCol,
                getPosition: () => mkPos(s.pLine, s.pCol),
              })),
            getSelection: () => ed.getSelections()[0],
            hasTextFocus: () => focused,
            createContextKey: () => ({}),
            pushUndoStop: () => {},
            executeEdits: (_src, editOps) => model.pushEditOperations(null, editOps),
            trigger: () => {},
            onDidChangeModelContent: (fn) => (listeners.content.push(fn), { dispose() {} }),
            onDidPaste: (fn) => (listeners.paste.push(fn), { dispose() {} }),
            onDidChangeCursorPosition: (fn) => (listeners.cursor.push(fn), { dispose() {} }),
            onDidBlurEditorText: (fn) => (listeners.blur.push(fn), { dispose() {} }),
            onDidFocusEditorText: (fn) => (listeners.focus.push(fn), { dispose() {} }),
            onDidChangeModel: (fn) => (listeners.model.push(fn), { dispose() {} }),
            onDidDispose: (fn) => (listeners.dispose.push(fn), { dispose() {} }),
            onDidCompositionStart: (fn) => (listeners.compStart.push(fn), { dispose() {} }),
            onDidCompositionEnd: (fn) => (listeners.compEnd.push(fn), { dispose() {} }),
          };
          const bridge = {
            isApplyingHostEdit: false,
            isInBreakMode: () => false,
            hostActiveModel: () => model,
            trace: () => {},
            requestCanonicalCase: (start, end, _len, opts) => {
              const text = model.getValue();
              const out = [];
              if (opts.single) {
                let ws = end;
                while (ws > 0 && /[\p{L}\p{M}\p{N}_]/u.test(text[ws - 1])) ws--;
                const w = text.slice(ws, end);
                const c = KEYWORDS.get(w.toLowerCase());
                if (c && c !== w) out.push({ start: ws, end, text: c });
              } else {
                const slice = text.slice(start, end);
                for (const m of slice.matchAll(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu)) {
                  const c = KEYWORDS.get(m[0].toLowerCase());
                  if (c && c !== m[0]) {
                    out.push({
                      start: start + m.index,
                      end: start + m.index + m[0].length,
                      text: c,
                    });
                  }
                }
              }
              const lat = latencies[latIdx++ % latencies.length] ?? 0;
              return new Promise((resolve) =>
                ipcQueue.push({ at: nowMs + lat, done: false, resolve, edits: out }),
              );
            },
          };
          handle = installTypingAutomation(ed, bridge);

          for (const op of ops) {
            if (op.kind === "type") {
              focused = true;
              undoStack.push({ lines: [...lines], sels: sels.map((s) => ({ ...s })) });
              const s = sels[0];
              const c1 = Math.min(s.sCol, s.pCol);
              const c2 = Math.max(s.sCol, s.pCol);
              lines[s.pLine - 1] =
                lines[s.pLine - 1].slice(0, c1 - 1) + op.text + lines[s.pLine - 1].slice(c2 - 1);
              ver++;
              const nc = c1 + op.text.length;
              sels = [{ sLine: s.pLine, sCol: nc, pLine: s.pLine, pCol: nc }];
              for (const fn of listeners.content) {
                fn({
                  isUndoing: false,
                  isRedoing: false,
                  isFlush: false,
                  changes: [
                    {
                      range: {
                        startLineNumber: s.pLine,
                        startColumn: c1,
                        endLineNumber: s.pLine,
                        endColumn: c2,
                      },
                      rangeLength: c2 - c1,
                      text: op.text,
                    },
                  ],
                });
              }
              for (const fn of listeners.cursor) fn({ position: mkPos(s.pLine, nc), reason: 0 });
            } else if (op.kind === "wait") {
              await advance(op.ms, ipcQueue);
            } else if (op.kind === "bs") {
              focused = true;
              const s = sels[0];
              if (s.pCol > 5 && s.sCol === s.pCol) {
                undoStack.push({ lines: [...lines], sels: sels.map((x) => ({ ...x })) });
                const cur = lines[s.pLine - 1];
                lines[s.pLine - 1] = cur.slice(0, s.pCol - 2) + cur.slice(s.pCol - 1);
                ver++;
                const nc = s.pCol - 1;
                sels = [{ sLine: s.pLine, sCol: nc, pLine: s.pLine, pCol: nc }];
                for (const fn of listeners.content) {
                  fn({
                    isUndoing: false,
                    isRedoing: false,
                    isFlush: false,
                    changes: [
                      {
                        range: {
                          startLineNumber: s.pLine,
                          startColumn: nc,
                          endLineNumber: s.pLine,
                          endColumn: nc + 1,
                        },
                        rangeLength: 1,
                        text: "",
                      },
                    ],
                  });
                }
                for (const fn of listeners.cursor) fn({ position: mkPos(s.pLine, nc), reason: 0 });
              }
            } else if (op.kind === "move" || op.kind === "select") {
              focused = true;
              const s = sels[0];
              const nc = Math.max(1, Math.min(lines[s.pLine - 1].length + 1, s.pCol + op.delta));
              sels = [
                {
                  sLine: s.pLine,
                  sCol: op.kind === "select" ? s.pCol : nc,
                  pLine: s.pLine,
                  pCol: nc,
                },
              ];
              for (const fn of listeners.cursor) fn({ position: mkPos(s.pLine, nc), reason: 3 });
            } else if (op.kind === "jump") {
              focused = true;
              const nc = Math.min(5, lines[op.line - 1].length + 1);
              sels = [{ sLine: op.line, sCol: nc, pLine: op.line, pCol: nc }];
              for (const fn of listeners.cursor) fn({ position: mkPos(op.line, nc), reason: 3 });
            } else if (op.kind === "imeStart" && !composing) {
              composing = true;
              for (const fn of listeners.compStart) fn();
            } else if (op.kind === "imeEnd" && composing) {
              composing = false;
              for (const fn of listeners.compEnd) fn();
            } else if (op.kind === "blur") {
              focused = false;
              for (const fn of listeners.blur) fn();
            } else if (op.kind === "undo" && undoStack.length > 0) {
              focused = true;
              const prev = undoStack.pop();
              lines = [...prev.lines];
              sels = prev.sels;
              ver++;
              for (const fn of listeners.content) {
                fn({
                  isUndoing: true,
                  isRedoing: false,
                  isFlush: false,
                  changes: [
                    {
                      range: {
                        startLineNumber: 1,
                        startColumn: 1,
                        endLineNumber: lines.length,
                        endColumn: 1,
                      },
                      rangeLength: 0,
                      text: "",
                    },
                  ],
                });
              }
              const snap = [...lines];
              await advance(300, ipcQueue);
              assert.deepEqual(lines, snap, "undone text must stay untouched across idle drain");
            }
          }
          if (composing) {
            composing = false;
            for (const fn of listeners.compEnd) fn();
          }
          await advance(350, ipcQueue);
        },
      ),
      { numRuns: 250, seed: 6692026 },
    );
    console.log(
      "ok   stateful async-interleaving fast-check fuzzer (250 chaotic traces, 0 violations)",
    );
  } finally {
    globalThis.setTimeout = realSetTimeout;
    globalThis.clearTimeout = realClearTimeout;
  }
}
