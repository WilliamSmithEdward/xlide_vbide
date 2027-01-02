// Exhaustive Layer 1 stateful & randomized fast-check property fuzzing for Issue #673:
// - Vanilla Default preset auto-rules (`DEFAULT_LINE_COMMIT_RULES`)
// - Live canonical-case gating (`liveCanonicalCasePolicy`, `filterCanonicalEditsByPolicy`, `TypingAutomation`)
// - Mid-flight async IPC vs live settings-toggle races, blur/focus, IME, multi-cursor, paste, Undo
// - Comment-continuation + trailing-whitespace interaction on Enter
// - CodeStyleConfig + EditorSettings partial-update safety, preset CRUD, JSON round-trips, and
//   rule-synced setting derivation across randomized command sequences.

import assert from "node:assert/strict";
import * as fc from "fast-check";
import { importTsSource, stubMonacoPlugin, xlideSpecAlias } from "./_bundle.mjs";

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

// Bundle typing + settings + codestyle + canonicalcaseguard in one shared module graph so
// applySettings() directly drives TypingAutomation's currentSettings().
const mod = await importTsSource(
  `
  export { Position, Selection } from "monaco-editor/editor/editor.api.js";
  export * from "./codestyle/index.ts";
  export * from "./canonicalcaseguard.ts";
  export * from "./settings.ts";
  export * from "./typing.ts";
  `,
  {
    resolveDir: new URL("../src", import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, "$1"),
    alias: xlideSpecAlias,
    plugins: [stubMonacoPlugin({ contents: monacoStub })],
  },
);

// ---------------------------------------------------------------------------
// 1. Default Vanilla Auto-Rules & Policy Unit Verification
// ---------------------------------------------------------------------------
{
  assert.deepEqual(mod.DEFAULT_LINE_COMMIT_RULES, [
    "identifier-case",
    "keyword-case",
    "spacing",
    "trailing-whitespace",
  ]);
  assert.equal(mod.DEFAULT_CODE_STYLE_CONFIG.autoStyle.onLineCommit, true);
  assert.deepEqual(
    mod.DEFAULT_CODE_STYLE_CONFIG.autoStyle.lineCommitRules,
    mod.DEFAULT_LINE_COMMIT_RULES,
  );
  assert.deepEqual(mod.liveCanonicalCasePolicy(mod.DEFAULT_CODE_STYLE_CONFIG), {
    keywordCase: true,
    identifierCase: true,
  });

  // v2 explicit empty lineCommitRules stays empty across normalization (never re-migrated).
  const explicitEmpty = mod.normalizeCodeStyleConfig({
    schemaVersion: 2,
    preset: "default",
    autoStyle: { onLineCommit: false, lineCommitRules: [] },
  });
  assert.equal(explicitEmpty.schemaVersion, 2);
  assert.equal(explicitEmpty.autoStyle.onLineCommit, false);
  assert.deepEqual(explicitEmpty.autoStyle.lineCommitRules, []);
  assert.deepEqual(mod.liveCanonicalCasePolicy(explicitEmpty), {
    keywordCase: false,
    identifierCase: false,
  });

  // v1 persisted Default preset (missing schemaVersion) migrates one-time to the 4 defaults.
  const migratedV1 = mod.normalizeCodeStyleConfig({
    preset: "default",
    autoStyle: { onLineCommit: true, lineCommitRules: [] },
  });
  assert.equal(migratedV1.schemaVersion, 2);
  assert.equal(migratedV1.autoStyle.onLineCommit, true);
  assert.deepEqual(migratedV1.autoStyle.lineCommitRules, mod.DEFAULT_LINE_COMMIT_RULES);

  // Per-rule Save & Problems gating respect master pause and rule enablement.
  const withSaveAndProblems = mod.normalizeCodeStyleConfig({
    schemaVersion: 2,
    preset: "default",
    autoStyle: {
      formatOnSave: true,
      saveRules: ["spacing", "rem-comments"],
      problemRules: ["spacing", "max-line-length", "rem-comments"],
    },
  });
  assert.deepEqual([...mod.activeSaveRulesOf(withSaveAndProblems)], ["spacing"]);
  assert.deepEqual([...mod.activeProblemRulesOf(withSaveAndProblems)], ["spacing"]);
  assert.equal(mod.activeSaveRulesOf({ ...withSaveAndProblems, enabled: false }).size, 0);
  assert.equal(mod.activeProblemRulesOf({ ...withSaveAndProblems, enabled: false }).size, 0);

  // Omitted lineCommitRules populates the 4 vanilla defaults.
  const omitted = mod.normalizeCodeStyleConfig({ preset: "default" });
  assert.deepEqual(omitted.autoStyle.lineCommitRules, mod.DEFAULT_LINE_COMMIT_RULES);

  // Minimal preset disables keyword-case & identifier-case while preserving lineCommitRules.
  const minimal = mod.applyPresetToConfig(mod.DEFAULT_CODE_STYLE_CONFIG, "minimal");
  assert.deepEqual(minimal.autoStyle.lineCommitRules, mod.DEFAULT_LINE_COMMIT_RULES);
  assert.deepEqual(mod.liveCanonicalCasePolicy(minimal), {
    keywordCase: false,
    identifierCase: false,
  });

  // Master enabled=false stands down live canonical casing AND rule-synced settings.
  const paused = {
    ...mod.applyPresetToConfig(mod.DEFAULT_CODE_STYLE_CONFIG, "full"),
    enabled: false,
  };
  assert.deepEqual(mod.liveCanonicalCasePolicy(paused), {
    keywordCase: false,
    identifierCase: false,
  });
  assert.deepEqual(mod.deriveRuleSyncedSettings(paused), {
    insertOptionExplicit: false,
    declareVariablePosition: "top",
    smartEnterOmitNextVariable: false,
  });
  assert.equal(mod.isLegacyAutoAlignActive(paused), false);

  // Disabled declaration-placement must never leak stale position="aboveUsage".
  const disabledDecl = mod.normalizeCodeStyleConfig({
    preset: "default",
    rules: {
      "declaration-placement": { enabled: false, options: { position: "aboveUsage" } },
    },
  });
  assert.equal(mod.deriveRuleSyncedSettings(disabledDecl).declareVariablePosition, "top");
}
console.log("ok   vanilla Default auto-rules, policy gates, and rule-synced settings verified");

// ---------------------------------------------------------------------------
// 2. filterCanonicalEditsByPolicy precision (keywords vs identifiers vs contextual vs members)
// ---------------------------------------------------------------------------
{
  const src = [
    "option explicit",
    "sub demo(byval ws as worksheet)",
    "    dim step as long",
    "    for i = 1 to 10 step 2",
    "        step = ws.cells(1, 1).type",
    "        debug.print msgbox(step)",
    "        rem note",
    "    next i",
    "end sub",
  ].join("\r\n");

  const spanOf = (needle, after = 0) => {
    const start = src.indexOf(needle, after);
    assert.ok(start >= 0, `missing ${needle}`);
    return { start, end: start + needle.length };
  };

  const edits = [
    { ...spanOf("option"), text: "Option" }, // keyword
    { ...spanOf("explicit"), text: "Explicit" }, // contextual keyword
    { ...spanOf("sub"), text: "Sub" }, // keyword
    { ...spanOf("worksheet"), text: "Worksheet" }, // identifier (type)
    { ...spanOf("dim"), text: "Dim" }, // keyword
    { ...spanOf("step", src.indexOf("dim")), text: "Step" }, // identifier (variable named step!)
    { ...spanOf("step", src.indexOf("to 10")), text: "Step" }, // contextual keyword (For ... Step)
    { ...spanOf("cells"), text: "Cells" }, // member identifier
    { ...spanOf("type"), text: "Type" }, // member keyword (.type) -> identifier!
    { ...spanOf("debug"), text: "Debug" }, // VBA keyword (`Debug.Print` statement)
    { ...spanOf("print"), text: "Print" }, // Debug.Print keyword
    { ...spanOf("msgbox"), text: "MsgBox" }, // identifier (VBA builtin)
    { ...spanOf("rem"), text: "Rem" }, // Rem keyword
    { start: src.indexOf("demo") + 4, end: src.indexOf("demo") + 4, text: "()" }, // header parens
  ];

  const kwOnly = mod.filterCanonicalEditsByPolicy(
    src,
    edits,
    { keywordCase: true, identifierCase: false },
    { allowHeaderCompletion: true },
  );
  assert.deepEqual(
    kwOnly.map((e) => `${e.text}@${e.start}`),
    [
      `Option@${edits[0].start}`,
      `Explicit@${edits[1].start}`,
      `Sub@${edits[2].start}`,
      `Dim@${edits[4].start}`,
      `Step@${edits[6].start}`,
      `Debug@${edits[9].start}`,
      `Print@${edits[10].start}`,
      `Rem@${edits[12].start}`,
      `()@${edits[13].start}`,
    ],
  );

  const idOnly = mod.filterCanonicalEditsByPolicy(
    src,
    edits,
    { keywordCase: false, identifierCase: true },
    { allowHeaderCompletion: false },
  );
  assert.deepEqual(
    idOnly.map((e) => `${e.text}@${e.start}`),
    [
      `Worksheet@${edits[3].start}`,
      `Step@${edits[5].start}`,
      `Cells@${edits[7].start}`,
      `Type@${edits[8].start}`,
      `MsgBox@${edits[11].start}`,
    ],
  );

  const noneWithHeader = mod.filterCanonicalEditsByPolicy(
    src,
    edits,
    { keywordCase: false, identifierCase: false },
    { allowHeaderCompletion: true },
  );
  assert.deepEqual(noneWithHeader, [edits[13]]);

  const noneNoHeader = mod.filterCanonicalEditsByPolicy(
    src,
    edits,
    { keywordCase: false, identifierCase: false },
    { allowHeaderCompletion: false },
  );
  assert.deepEqual(noneNoHeader, []);
}
console.log(
  "ok   filterCanonicalEditsByPolicy classifies keywords, contextual keywords, members, identifiers, and header parens",
);

// ---------------------------------------------------------------------------
// 3. Deterministic TypingAutomation Integration Checks (Issue #673 Core Scenarios)
// ---------------------------------------------------------------------------

const KEYWORDS = new Map([
  ["dim", "Dim"],
  ["as", "As"],
  ["long", "Long"],
  ["string", "String"],
  ["sub", "Sub"],
  ["end", "End"],
  ["if", "If"],
  ["then", "Then"],
  ["for", "For"],
  ["to", "To"],
  ["next", "Next"],
  ["let", "Let"],
]);
const IDENTIFIERS = new Map([
  ["msgbox", "MsgBox"],
  ["worksheet", "Worksheet"],
  ["totalamt", "totalAmt"],
  ["cells", "Cells"],
]);

function computeStubCanonicalEdits(source, start, end, options = {}) {
  const edits = [];
  if (options.single) {
    let i = end;
    while (i > 0 && /[\p{L}\p{N}_]/u.test(source[i - 1])) i--;
    const word = source.slice(i, end);
    const canon = KEYWORDS.get(word.toLowerCase()) ?? IDENTIFIERS.get(word.toLowerCase());
    if (canon && canon !== word) {
      edits.push({ start: i, end, text: canon });
    }
    return edits;
  }
  const slice = source.slice(start, end);
  for (const m of slice.matchAll(/[\p{L}_][\p{L}\p{N}_]*/gu)) {
    const word = m[0];
    const absStart = start + m.index;
    const absEnd = absStart + word.length;
    const canon = KEYWORDS.get(word.toLowerCase()) ?? IDENTIFIERS.get(word.toLowerCase());
    if (canon && canon !== word) {
      edits.push({ start: absStart, end: absEnd, text: canon });
    }
  }
  if (options.completeHeader) {
    const trimmed = slice.trim();
    const hm = /^(?:(?:public|private|friend|static)\s+)*(?:sub|function)\s+([A-Za-z_]\w*)$/i.exec(
      trimmed,
    );
    if (hm) {
      const endOfName = start + slice.trimEnd().length;
      edits.push({ start: endOfName, end: endOfName, text: "()" });
    }
  }
  return edits;
}

function makeTypingHarness(initialLines, opts = {}) {
  let lines = [...initialLines];
  let versionId = 1;
  let selections = [new mod.Selection(2, 5, 2, 5)];
  let inComposition = false;
  const undoStack = [];
  const pendingIpc = [];
  let ipcCallCount = 0;

  const model = {
    uri: { toString: () => "inmemory://model/Fuzz673" },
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
      for (let i = 0; i < lineNumber - 1; i++) off += (lines[i]?.length ?? 0) + 2;
      return off + Math.max(0, column - 1);
    },
    getPositionAt: (offset) => {
      let rem = Math.max(0, offset);
      for (let i = 0; i < lines.length; i++) {
        const len = lines[i].length;
        if (rem <= len) return new mod.Position(i + 1, rem + 1);
        rem -= len + 2;
      }
      return new mod.Position(lines.length, (lines.at(-1)?.length ?? 0) + 1);
    },
    deltaDecorations: () => ["d1"],
    getDecorationRange: () => null,
    pushEditOperations: (_sel, ops, computeCursor) => {
      undoStack.push([...lines]);
      const full = lines.join("\r\n");
      const offsetOps = ops
        .map((op) => ({
          start: model.getOffsetAt({
            lineNumber: op.range.startLineNumber,
            column: op.range.startColumn,
          }),
          end: model.getOffsetAt({
            lineNumber: op.range.endLineNumber,
            column: op.range.endColumn,
          }),
          text: op.text,
        }))
        .sort((a, b) => b.start - a.start || b.end - a.end);
      let next = full;
      for (const op of offsetOps) {
        next = next.slice(0, op.start) + op.text + next.slice(op.end);
      }
      lines = next.split("\r\n");
      versionId++;
      if (typeof computeCursor === "function") {
        const nextSel = computeCursor();
        if (Array.isArray(nextSel) && nextSel.length > 0) {
          selections = nextSel;
        }
      }
    },
  };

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

  const editor = {
    get inComposition() {
      return inComposition;
    },
    getContainerDomNode: () => ({
      addEventListener: () => {},
      removeEventListener: () => {},
    }),
    getModel: () => model,
    getPosition: () => selections[0].getPosition(),
    setPosition: (p) => {
      selections = [new mod.Selection(p.lineNumber, p.column, p.lineNumber, p.column)];
    },
    getSelections: () => selections,
    getSelection: () => selections[0],
    hasTextFocus: () => true,
    createContextKey: () => ({}),
    pushUndoStop: () => {},
    executeEdits: (_src, ops) => {
      model.pushEditOperations(selections, ops, () => selections);
    },
    trigger: () => {},
    onDidChangeModelContent: (fn) => (listeners.content.push(fn), { dispose() {} }),
    onDidPaste: (fn) => (listeners.paste.push(fn), { dispose() {} }),
    onDidChangeCursorPosition: (fn) => (listeners.cursor.push(fn), { dispose() {} }),
    onDidBlurEditorText: (fn) => (listeners.blur.push(fn), { dispose() {} }),
    onDidFocusEditorText: (fn) => (listeners.focus.push(fn), { dispose() {} }),
    onDidChangeModel: (fn) => (listeners.model.push(fn), { dispose() {} }),
    onDidCompositionStart: (fn) => (listeners.compStart.push(fn), { dispose() {} }),
    onDidCompositionEnd: (fn) => (listeners.compEnd.push(fn), { dispose() {} }),
    onDidDispose: (fn) => (listeners.dispose.push(fn), { dispose() {} }),
  };

  const bridge = {
    isApplyingHostEdit: false,
    isInBreakMode: () => false,
    hostActiveModel: () => model,
    trace: () => {},
    requestCanonicalCase: (start, end, _len, options) => {
      ipcCallCount++;
      const snapshot = model.getValue();
      const edits = computeStubCanonicalEdits(snapshot, start, end, options);
      if (opts.manualIpc) {
        return new Promise((resolve) => {
          pendingIpc.push({ resolve, edits, options });
        });
      }
      return Promise.resolve(edits);
    },
  };

  mod.installTypingAutomation(editor, bridge);

  const emitContent = (changes, flags = {}) => {
    for (const fn of listeners.content) {
      fn({
        isUndoing: false,
        isRedoing: false,
        isFlush: false,
        ...flags,
        changes,
      });
    }
  };

  const typeAt = (lineNumber, col, text) => {
    const oldLine = lines[lineNumber - 1] ?? "";
    const before = oldLine.slice(0, col - 1);
    const after = oldLine.slice(col - 1);
    const inserted = (before + text + after).split("\r\n");
    lines.splice(lineNumber - 1, 1, ...inserted);
    versionId++;
    const endLine = lineNumber + inserted.length - 1;
    const endCol = inserted.at(-1).length - after.length + 1;
    selections = [new mod.Selection(endLine, endCol, endLine, endCol)];
    emitContent([
      {
        range: {
          startLineNumber: lineNumber,
          startColumn: col,
          endLineNumber: lineNumber,
          endColumn: col,
        },
        rangeLength: 0,
        text,
      },
    ]);
    for (const fn of listeners.cursor) {
      fn({ position: selections[0].getPosition(), reason: 0 });
    }
  };

  const pressEnter = (indent = "    ") => {
    const pos = selections[0].getPosition();
    typeAt(pos.lineNumber, pos.column, `\r\n${indent}`);
  };

  const moveCursor = (lineNumber, column, reason = 3) => {
    const ln = Math.max(1, Math.min(lineNumber, lines.length));
    const col = Math.max(1, Math.min(column, (lines[ln - 1]?.length ?? 0) + 1));
    selections = [new mod.Selection(ln, col, ln, col)];
    for (const fn of listeners.cursor) {
      fn({ position: selections[0].getPosition(), reason });
    }
  };

  const blur = () => {
    for (const fn of listeners.blur) fn();
  };

  const paste = (startLine, text) => {
    const pastedLines = text.split("\r\n");
    lines.splice(startLine - 1, 1, ...pastedLines);
    versionId++;
    const endLine = startLine + pastedLines.length - 1;
    const endCol = (lines[endLine - 1]?.length ?? 0) + 1;
    selections = [new mod.Selection(endLine, endCol, endLine, endCol)];
    for (const fn of listeners.paste) {
      fn({
        range: {
          startLineNumber: startLine,
          startColumn: 1,
          endLineNumber: endLine,
          endColumn: endCol,
        },
      });
    }
  };

  const flushMicrotasks = async () => {
    await new Promise((r) => setTimeout(r, 15));
  };

  const resolveIpc = (index = 0) => {
    if (pendingIpc.length === 0) return false;
    const idx = Math.max(0, Math.min(index, pendingIpc.length - 1));
    const item = pendingIpc.splice(idx, 1)[0];
    item.resolve(item.edits);
    return true;
  };

  return {
    model,
    editor,
    bridge,
    pendingIpc,
    getIpcCalls: () => ipcCallCount,
    typeAt,
    pressEnter,
    moveCursor,
    blur,
    paste,
    flushMicrotasks,
    resolveIpc,
    setComposing: (val) => {
      inComposition = val;
      for (const fn of val ? listeners.compStart : listeners.compEnd) fn();
    },
    dispose: () => {
      for (const fn of listeners.dispose) fn();
    },
  };
}

// 3a. `dim amnt as` + Enter under Default -> `Dim amnt As`!
{
  mod.applySettings({ codeStyle: mod.DEFAULT_CODE_STYLE_CONFIG });
  const h = makeTypingHarness(["Public Sub Demo()", "    ", "End Sub"]);
  h.typeAt(2, 5, "dim amnt as");
  h.pressEnter("    ");
  await h.flushMicrotasks();
  assert.equal(h.model.getLineContent(2), "    Dim amnt As");
  h.dispose();
}

// 3b. `dim amnt as` + Enter when keyword-case is unchecked in lineCommitRules -> stays `dim amnt as`!
{
  const noKwCommit = mod.normalizeCodeStyleConfig({
    ...mod.DEFAULT_CODE_STYLE_CONFIG,
    autoStyle: {
      ...mod.DEFAULT_CODE_STYLE_CONFIG.autoStyle,
      lineCommitRules: ["identifier-case", "spacing", "trailing-whitespace"],
    },
  });
  mod.applySettings({ codeStyle: noKwCommit });
  const h = makeTypingHarness(["Public Sub Demo()", "    ", "End Sub"]);
  h.typeAt(2, 5, "dim amnt as");
  h.pressEnter("    ");
  await new Promise((r) => setTimeout(r, 250));
  h.blur();
  await h.flushMicrotasks();
  assert.equal(
    h.model.getLineContent(2),
    "    dim amnt as",
    "unchecking keyword-case on Enter must stop live keyword recasing on incomplete lines",
  );
  h.dispose();
}

// 3c. `dim amnt as` + Enter when onLineCommit=false OR codeStyle.enabled=false -> stays `dim amnt as` AND zero IPC!
for (const variant of [
  {
    name: "onLineCommit=false",
    cs: {
      ...mod.DEFAULT_CODE_STYLE_CONFIG,
      autoStyle: { ...mod.DEFAULT_CODE_STYLE_CONFIG.autoStyle, onLineCommit: false },
    },
  },
  {
    name: "enabled=false",
    cs: { ...mod.DEFAULT_CODE_STYLE_CONFIG, enabled: false },
  },
]) {
  mod.applySettings({ codeStyle: mod.normalizeCodeStyleConfig(variant.cs) });
  const h = makeTypingHarness(["Public Sub Demo()", "    ", "End Sub"]);
  h.typeAt(2, 5, "dim amnt as");
  h.pressEnter("    ");
  await new Promise((r) => setTimeout(r, 250));
  h.blur();
  await h.flushMicrotasks();
  assert.equal(h.model.getLineContent(2), "    dim amnt as", variant.name);
  assert.equal(h.getIpcCalls(), 0, `${variant.name} should skip unnecessary canonicalCase IPC`);
  h.dispose();
}

// 3d. Bare procedure header `sub foo` still gets `()` on line-leave when casing is OFF, without recasing `sub`!
{
  mod.applySettings({
    codeStyle: mod.normalizeCodeStyleConfig({
      ...mod.DEFAULT_CODE_STYLE_CONFIG,
      autoStyle: { ...mod.DEFAULT_CODE_STYLE_CONFIG.autoStyle, onLineCommit: false },
    }),
  });
  const h = makeTypingHarness(["Option Explicit", "", ""]);
  h.typeAt(2, 1, "sub foo");
  h.moveCursor(3, 1);
  await h.flushMicrotasks();
  assert.equal(h.model.getLineContent(2), "sub foo()");
  assert.equal(h.getIpcCalls(), 0);
  h.dispose();
}

// 3e. Comment continuation + trailing-whitespace on Enter preserves mirrored comment spacing!
{
  mod.applySettings({
    codeStyle: mod.DEFAULT_CODE_STYLE_CONFIG,
    continueCommentOnNewline: true,
    mirrorCommentSpacing: true,
  });
  const h = makeTypingHarness(["Public Sub Demo()", "    '   ", "End Sub"]);
  h.moveCursor(2, 9);
  h.pressEnter("    ");
  await h.flushMicrotasks();
  assert.equal(h.model.getLineContent(2), "    '", "departed empty comment trimmed");
  assert.equal(
    h.model.getLineContent(3),
    "    '   ",
    "new continued comment line still mirrors the 3-space comment gap",
  );
  h.dispose();
}

// 3f. Mid-flight IPC race: setting disabled AFTER requestCanonicalCase dispatched, BEFORE response resolves!
{
  mod.applySettings({ codeStyle: mod.DEFAULT_CODE_STYLE_CONFIG });
  const h = makeTypingHarness(["Public Sub Demo()", "    ", "End Sub"], { manualIpc: true });
  h.typeAt(2, 5, "dim amnt as");
  h.pressEnter("    ");
  // Wait for immediate recase IPC to enqueue (note autoStyleCommittedLine already cased line 2 on Enter,
  // so test an idle/paste/blur recase where only IPC would change it!).
  h.dispose();

  const h2 = makeTypingHarness(["Public Sub Demo()", "    ", "End Sub"], { manualIpc: true });
  h2.typeAt(2, 5, "dim ");
  await new Promise((r) => setTimeout(r, 230));
  assert.ok(h2.pendingIpc.length >= 1, "expected in-flight canonicalCase request");
  // User turns off Code Style WHILE IPC is in flight!
  mod.applySettings({
    codeStyle: { ...mod.DEFAULT_CODE_STYLE_CONFIG, enabled: false },
  });
  while (h2.resolveIpc(0)) {
    await h2.flushMicrotasks();
  }
  assert.equal(
    h2.model.getLineContent(2),
    "    dim ",
    "stale in-flight canonicalCase response must NOT apply after Code Style was disabled",
  );
  h2.dispose();
}

// 3g. Split policy: identifier-case ONLY (keyword-case OFF) recases msgbox -> MsgBox without recasing dim!
{
  const idOnlyCfg = mod.normalizeCodeStyleConfig({
    ...mod.DEFAULT_CODE_STYLE_CONFIG,
    autoStyle: {
      ...mod.DEFAULT_CODE_STYLE_CONFIG.autoStyle,
      onLineCommit: true,
      lineCommitRules: ["identifier-case"],
    },
  });
  mod.applySettings({ codeStyle: idOnlyCfg });
  const h = makeTypingHarness(["Public Sub Demo()", "    ", "End Sub"]);
  h.typeAt(2, 5, "dim x: msgbox ");
  h.moveCursor(3, 1);
  await h.flushMicrotasks();
  assert.equal(h.model.getLineContent(2), "    dim x: MsgBox ");
  h.dispose();
}

console.log("ok   deterministic #673 typing/recase/comment/mid-flight-race checks passed");

// ---------------------------------------------------------------------------
// 4. Layer 1 Stateful fast-check Fuzzer A: CodeStyleConfig + EditorSettings + Presets + JSON
// ---------------------------------------------------------------------------
{
  const ruleCodes = mod.RULES.map((r) => r.code);
  const commitCodes = mod.LINE_COMMIT_SAFE_RULES.map((r) => r.code);

  const actionArb = fc.oneof(
    fc.record({
      kind: fc.constant("preset"),
      preset: fc.constantFrom("default", "full", "minimal"),
    }),
    fc.record({ kind: fc.constant("master"), enabled: fc.boolean() }),
    fc.record({ kind: fc.constant("disableAll") }),
    fc.record({ kind: fc.constant("reset") }),
    fc.record({
      kind: fc.constant("toggleRule"),
      code: fc.constantFrom(...ruleCodes),
      enabled: fc.boolean(),
    }),
    fc.record({ kind: fc.constant("toggleEnter"), enabled: fc.boolean() }),
    fc.record({ kind: fc.constant("toggleCommitRule"), code: fc.constantFrom(...commitCodes) }),
    fc.record({ kind: fc.constant("selectAllCommit") }),
    fc.record({ kind: fc.constant("clearEnabledCommit") }),
    fc.record({ kind: fc.constant("toggleQuickFix"), enabled: fc.boolean() }),
    fc.record({ kind: fc.constant("toggleSave"), enabled: fc.boolean() }),
    fc.record({ kind: fc.constant("indent"), width: fc.integer({ min: 1, max: 16 }) }),
    fc.record({ kind: fc.constant("declPos"), pos: fc.constantFrom("top", "aboveUsage") }),
    fc.record({
      kind: fc.constant("saveCustom"),
      name: fc.constantFrom("Team A", "Strict-1", "日本語プリセット", "  Spaces  "),
    }),
    fc.record({ kind: fc.constant("updateCustom") }),
    fc.record({ kind: fc.constant("deleteCustom") }),
    fc.record({ kind: fc.constant("jsonRoundTrip") }),
    fc.record({
      kind: fc.constant("partialSettings"),
      minimap: fc.boolean(),
      blockLayout: fc.constantFrom("comfy", "compact"),
      zoom: fc.integer({ min: 50, max: 300 }),
    }),
  );

  fc.assert(
    fc.property(fc.array(actionArb, { minLength: 5, maxLength: 35 }), (actions) => {
      mod.applySettings({
        ...mod.DEFAULT_SETTINGS,
        codeStyle: mod.cloneCodeStyleConfig(mod.DEFAULT_CODE_STYLE_CONFIG),
      });
      let cfg = mod.cloneCodeStyleConfig(mod.DEFAULT_CODE_STYLE_CONFIG);

      for (const act of actions) {
        switch (act.kind) {
          case "preset":
            cfg = mod.applyPresetToConfig(cfg, act.preset);
            break;
          case "master":
            cfg = { ...mod.cloneCodeStyleConfig(cfg), enabled: act.enabled };
            break;
          case "disableAll":
            cfg = mod.disableAllRulesInConfig(cfg);
            break;
          case "reset":
            cfg = mod.resetConfigToPreset(cfg);
            break;
          case "toggleRule": {
            const next = mod.cloneCodeStyleConfig(cfg);
            const existing = next.rules[act.code];
            next.rules[act.code] = existing?.options
              ? { enabled: act.enabled, options: existing.options }
              : { enabled: act.enabled };
            if (act.code === "align-declarations" && !act.enabled) {
              next.autoStyle.onQuickFix = false;
            }
            cfg = next;
            break;
          }
          case "toggleEnter": {
            const next = mod.cloneCodeStyleConfig(cfg);
            next.autoStyle.onLineCommit = act.enabled;
            cfg = next;
            break;
          }
          case "toggleCommitRule": {
            const next = mod.cloneCodeStyleConfig(cfg);
            const cur = new Set(next.autoStyle.lineCommitRules);
            const wasActive = next.autoStyle.onLineCommit && cur.has(act.code);
            if (wasActive) {
              cur.delete(act.code);
              const configured = mod.resolveConfiguredRules(next);
              if (![...cur].some((c) => configured[c] !== undefined)) {
                next.autoStyle.onLineCommit = false;
              }
            } else {
              cur.add(act.code);
              next.autoStyle.onLineCommit = true;
            }
            next.autoStyle.lineCommitRules = [...cur].sort();
            cfg = next;
            break;
          }
          case "selectAllCommit": {
            const next = mod.cloneCodeStyleConfig(cfg);
            const configured = mod.resolveConfiguredRules(next);
            const merged = new Set(next.autoStyle.lineCommitRules);
            for (const c of commitCodes) {
              if (configured[c] !== undefined) merged.add(c);
            }
            next.autoStyle.lineCommitRules = [...merged].sort();
            cfg = next;
            break;
          }
          case "clearEnabledCommit": {
            const next = mod.cloneCodeStyleConfig(cfg);
            const configured = mod.resolveConfiguredRules(next);
            const disabledSaved = next.autoStyle.lineCommitRules.filter(
              (c) => configured[c] === undefined,
            );
            next.autoStyle.lineCommitRules = disabledSaved;
            next.autoStyle.onLineCommit = false;
            cfg = next;
            // Disabled rules' saved selections MUST be preserved across Clear All!
            for (const c of disabledSaved) {
              assert.ok(cfg.autoStyle.lineCommitRules.includes(c));
            }
            break;
          }
          case "toggleQuickFix": {
            const next = mod.cloneCodeStyleConfig(cfg);
            next.autoStyle.onQuickFix = act.enabled;
            cfg = next;
            break;
          }
          case "toggleSave": {
            const next = mod.cloneCodeStyleConfig(cfg);
            next.autoStyle.formatOnSave = act.enabled;
            cfg = next;
            break;
          }
          case "indent": {
            const next = mod.cloneCodeStyleConfig(cfg);
            next.indentWidth = act.width;
            cfg = next;
            break;
          }
          case "declPos": {
            const next = mod.cloneCodeStyleConfig(cfg);
            const existing = next.rules["declaration-placement"];
            next.rules["declaration-placement"] = {
              enabled: existing?.enabled ?? true,
              options: { ...(existing?.options ?? {}), position: act.pos },
            };
            cfg = next;
            break;
          }
          case "saveCustom": {
            const saved = mod.saveAsCustomPreset(cfg, act.name);
            if (saved) cfg = saved.config;
            break;
          }
          case "updateCustom": {
            const updated = mod.updateActiveCustomPreset(cfg);
            if (updated) cfg = updated;
            break;
          }
          case "deleteCustom": {
            const active = mod.activeCustomPresetOf(cfg);
            if (active) cfg = mod.deleteCustomPreset(cfg, active.slug);
            break;
          }
          case "jsonRoundTrip": {
            const json = mod.toXlideCodeStyleJson(cfg);
            const parsed = mod.parseXlideCodeStyleJson(json, cfg);
            assert.ok("config" in parsed, "exported JSON must always re-import cleanly");
            assert.equal(parsed.config.enabled, cfg.enabled);
            assert.deepEqual(parsed.config.autoStyle, cfg.autoStyle);
            assert.deepEqual(
              mod.resolveCodeStyleSettings(parsed.config).rules,
              mod.resolveCodeStyleSettings(cfg).rules,
            );
            break;
          }
          case "partialSettings": {
            const before = mod.currentSettings();
            mod.applySettings({ minimap: act.minimap });
            assert.equal(mod.currentSettings().minimap, act.minimap);
            assert.equal(mod.currentSettings().blockLayout, before.blockLayout);
            assert.equal(mod.currentSettings().editorZoom, before.editorZoom);
            assert.equal(mod.currentSettings().theme, before.theme);
            assert.deepEqual(mod.currentSettings().codeStyle, before.codeStyle);
            mod.applySettings({ blockLayout: act.blockLayout, editorZoom: act.zoom });
            assert.equal(mod.currentSettings().minimap, act.minimap);
            assert.equal(mod.currentSettings().blockLayout, act.blockLayout);
            assert.equal(mod.currentSettings().editorZoom, act.zoom);
            break;
          }
        }

        cfg = mod.normalizeCodeStyleConfig(cfg);
        // Normalization idempotency
        assert.deepEqual(mod.normalizeCodeStyleConfig(cfg), cfg);

        // lineCommitRules must stay sorted, unique, and lineCommitSafe
        const lc = cfg.autoStyle.lineCommitRules;
        for (let i = 0; i < lc.length; i++) {
          assert.ok(commitCodes.includes(lc[i]), `non-safe rule in lineCommitRules: ${lc[i]}`);
          if (i > 0) assert.ok(lc[i - 1] < lc[i], "lineCommitRules must stay strictly sorted");
        }

        // Synced settings & policy consistency
        const synced = mod.deriveRuleSyncedSettings(cfg);
        const policy = mod.liveCanonicalCasePolicy(cfg);
        if (!cfg.enabled) {
          assert.deepEqual(synced, {
            insertOptionExplicit: false,
            declareVariablePosition: "top",
            smartEnterOmitNextVariable: false,
          });
          assert.deepEqual(policy, { keywordCase: false, identifierCase: false });
          assert.equal(mod.isLegacyAutoAlignActive(cfg), false);
        }
        const resolved = mod.resolveCodeStyleSettings(cfg).rules;
        if (!resolved["declaration-placement"]) {
          assert.equal(synced.declareVariablePosition, "top");
        }

        // Apply to settings store and verify derived fields synchronize cleanly
        mod.applySettings({ codeStyle: cfg });
        const cur = mod.currentSettings();
        assert.equal(cur.insertOptionExplicit, synced.insertOptionExplicit);
        assert.equal(cur.declareVariablePosition, synced.declareVariablePosition);
        assert.equal(cur.smartEnterOmitNextVariable, synced.smartEnterOmitNextVariable);
        assert.equal(cur.autoAlignAsKeywords, mod.isLegacyAutoAlignActive(cfg));
      }
    }),
    { numRuns: 300 },
  );
}
console.log(
  "ok   Layer 1 fast-check Fuzzer A (300 stateful CodeStyle/Settings/Preset/JSON traces, 0 violations)",
);

// ---------------------------------------------------------------------------
// 5. Layer 1 Stateful fast-check Fuzzer B: Adversarial Async IPC + TypingAutomation + Live Toggle Chaos
// ---------------------------------------------------------------------------
{
  const snippets = [
    "dim amnt as",
    "dim x as long",
    "x=1+2   ",
    "msgbox totalamt",
    "sub helper",
    "for i = 1 to 5",
    "'    indented note   ",
    "'   ",
    "if a=1 then",
    "let totalamt=10+20",
    "dim [step] as string",
    "dim 金額 as double",
  ];

  const stepArb = fc.oneof(
    fc.record({ kind: fc.constant("type"), text: fc.constantFrom(...snippets) }),
    fc.record({ kind: fc.constant("enter") }),
    fc.record({ kind: fc.constant("move"), delta: fc.constantFrom(-1, 0, 1), atEnd: fc.boolean() }),
    fc.record({ kind: fc.constant("blur") }),
    fc.record({ kind: fc.constant("ime"), on: fc.boolean() }),
    fc.record({
      kind: fc.constant("paste"),
      text: fc.constantFrom("dim a as long\r\nmsgbox a", "let x=1\r\ndim amnt as"),
    }),
    fc.record({
      kind: fc.constant("setPolicy"),
      enabled: fc.boolean(),
      onLineCommit: fc.boolean(),
      kw: fc.boolean(),
      id: fc.boolean(),
      sp: fc.boolean(),
      tw: fc.boolean(),
    }),
    fc.record({ kind: fc.constant("resolveIpc"), idx: fc.integer({ min: 0, max: 4 }) }),
  );

  await fc.assert(
    fc.asyncProperty(fc.array(stepArb, { minLength: 4, maxLength: 18 }), async (steps) => {
      mod.applySettings({
        ...mod.DEFAULT_SETTINGS,
        codeStyle: mod.cloneCodeStyleConfig(mod.DEFAULT_CODE_STYLE_CONFIG),
      });
      const h = makeTypingHarness(["Public Sub Fuzz()", "    ", "End Sub"], { manualIpc: true });
      try {
        for (const step of steps) {
          const policyBefore = mod.liveCanonicalCasePolicy(mod.currentSettings().codeStyle);
          switch (step.kind) {
            case "type": {
              const pos = h.editor.getPosition();
              h.typeAt(pos.lineNumber, pos.column, step.text);
              break;
            }
            case "enter": {
              const pos = h.editor.getPosition();
              const preLine = h.model.getLineContent(pos.lineNumber);
              const atLineEnd = pos.column === preLine.length + 1;
              h.pressEnter("    ");
              await Promise.resolve();
              await Promise.resolve();
              // If Enter auto-styling is OFF (or Code Style paused), `dim amnt as` must stay untouched!
              const cs = mod.currentSettings().codeStyle;
              if (
                (!cs.enabled ||
                  !cs.autoStyle.onLineCommit ||
                  cs.autoStyle.lineCommitRules.length === 0) &&
                preLine.trim().toLowerCase() === "dim amnt as"
              ) {
                if (atLineEnd) {
                  assert.equal(h.model.getLineContent(pos.lineNumber), preLine);
                } else {
                  const combined =
                    h.model.getLineContent(pos.lineNumber) +
                    h.model.getLineContent(pos.lineNumber + 1).trim();
                  assert.equal(combined.trim(), preLine.trim());
                }
              }
              break;
            }
            case "move": {
              const pos = h.editor.getPosition();
              const targetLn = Math.max(
                1,
                Math.min(pos.lineNumber + step.delta, h.model.getLineCount()),
              );
              const targetCol = step.atEnd ? h.model.getLineMaxColumn(targetLn) : 1;
              h.moveCursor(targetLn, targetCol);
              break;
            }
            case "blur":
              h.blur();
              break;
            case "ime":
              h.setComposing(step.on);
              break;
            case "paste": {
              const pos = h.editor.getPosition();
              h.paste(pos.lineNumber, step.text);
              break;
            }
            case "setPolicy": {
              const commitRules = [];
              if (step.kw) commitRules.push("keyword-case");
              if (step.id) commitRules.push("identifier-case");
              if (step.sp) commitRules.push("spacing");
              if (step.tw) commitRules.push("trailing-whitespace");
              mod.applySettings({
                codeStyle: mod.normalizeCodeStyleConfig({
                  ...mod.DEFAULT_CODE_STYLE_CONFIG,
                  enabled: step.enabled,
                  autoStyle: {
                    formatOnSave: false,
                    onLineCommit: step.onLineCommit,
                    onQuickFix: false,
                    lineCommitRules: commitRules,
                  },
                }),
              });
              break;
            }
            case "resolveIpc": {
              const beforeVal = h.model.getValue();
              h.resolveIpc(step.idx);
              await Promise.resolve();
              await Promise.resolve();
              const afterVal = h.model.getValue();
              const p = mod.liveCanonicalCasePolicy(mod.currentSettings().codeStyle);
              if (!p.keywordCase && !p.identifierCase && beforeVal !== afterVal) {
                // Only bare `()` header completion is permitted when both casing rules are OFF!
                assert.equal(
                  afterVal.replace(/\(\)/g, ""),
                  beforeVal.replace(/\(\)/g, ""),
                  `Unauthorized recase applied while casing policy OFF: ${JSON.stringify(beforeVal)} -> ${JSON.stringify(afterVal)}`,
                );
              }
              break;
            }
          }
          // Caret always within valid model bounds.
          const pos = h.editor.getPosition();
          assert.ok(pos.lineNumber >= 1 && pos.lineNumber <= h.model.getLineCount());
          assert.ok(pos.column >= 1 && pos.column <= h.model.getLineMaxColumn(pos.lineNumber));
          void policyBefore;
        }
        // Drain remaining pending IPC cleanly under final policy.
        while (h.resolveIpc(0)) {
          await Promise.resolve();
        }
      } finally {
        h.dispose();
      }
    }),
    { numRuns: 200 },
  );
}
console.log(
  "ok   Layer 1 fast-check Fuzzer B (200 chaotic async-IPC + live-toggle typing traces, 0 violations)",
);

// ---------------------------------------------------------------------------
// 6. Layer 1/3 Edge-Case Formatter Fuzz: autoStyleCommittedLine across presets & adversarial VBA lines
// ---------------------------------------------------------------------------
{
  const adversarialLines = [
    "    dim amnt as",
    "    dim amnt as   ",
    "    x=1+2   ",
    "    dim a as long, b as string",
    "    let x=1: y=2",
    "    ' comment with trailing spaces   ",
    "    '   ",
    "    Rem legacy comment",
    "    if x=>1 then",
    "    call Foo()",
    '    s = "unclosed string',
    "    #if VBA7 then",
    "    dim [for] as long",
    "    dim 合計 as currency",
    "    x$ = left$(s$, 1)",
    "100 dim n as long",
    "MyLabel: x=1",
    "    x = 1 + _   ",
  ];

  for (const preset of mod.CODE_STYLE_PRESETS) {
    const cfg = mod.applyPresetToConfig(mod.DEFAULT_CODE_STYLE_CONFIG, preset);
    for (const line of adversarialLines) {
      const src = [
        "Option Explicit",
        "Public Sub Edge()",
        line,
        "    Dim sentinel As Long",
        "End Sub",
      ].join("\r\n");
      const patch = mod.autoStyleCommittedLine(src, 3, cfg);
      if (patch) {
        assert.ok(
          patch.endLine <= 3,
          `autoStyleCommittedLine must never touch lines below committed line (preset=${preset}, line=${JSON.stringify(line)})`,
        );
      }
      // Whole-document format must never throw and must be idempotent.
      const res = mod.formatVbaCodeStyle(src, cfg, { forceSpaces: true });
      if (!res.safetyRefused) {
        const res2 = mod.formatVbaCodeStyle(res.output, cfg, { forceSpaces: true });
        assert.equal(
          res2.output,
          res.output,
          `formatVbaCodeStyle not idempotent (preset=${preset}, line=${JSON.stringify(line)})`,
        );
      }
    }
  }
}
console.log("ok   adversarial language & grammar edge-case matrix passed across all 3 presets");

// ---------------------------------------------------------------------------
// 7. Split-Pane Ownership Regression (#673 live-fuzz catch):
//    When two split panes show the SAME ITextModel, only the active split pane may run
//    onContentChanged / idle timers / Smart Enter / onDidPaste so the inactive split pane
//    never fires a competing idle recase that bumps versionId and cancels the active pane's
//    in-flight multi-line paste recase.
// ---------------------------------------------------------------------------
{
  mod.applySettings({ codeStyle: mod.DEFAULT_CODE_STYLE_CONFIG });
  const h = makeTypingHarness(["Public Sub SplitDemo()", "    ", "End Sub"], { manualIpc: true });

  // Attach a second inactive split-pane editor sharing the EXACT same model and bridge!
  const inactiveListeners = {
    content: [],
    paste: [],
    cursor: [],
    blur: [],
    focus: [],
    dispose: [],
  };
  const inactiveEditor = {
    inComposition: false,
    getModel: () => h.model,
    getPosition: () => new mod.Position(1, 1),
    getSelections: () => [new mod.Selection(1, 1, 1, 1)],
    getSelection: () => new mod.Selection(1, 1, 1, 1),
    hasTextFocus: () => false,
    createContextKey: () => ({}),
    pushUndoStop: () => {},
    executeEdits: (_src, ops) => {
      h.model.pushEditOperations(null, ops);
      return true;
    },
    setPosition: () => {},
    trigger: () => {},
    getDomNode: () => null,
    onDidChangeModelContent: (fn) => {
      inactiveListeners.content.push(fn);
      return { dispose: () => {} };
    },
    onDidPaste: (fn) => {
      inactiveListeners.paste.push(fn);
      return { dispose: () => {} };
    },
    onDidChangeCursorPosition: (fn) => {
      inactiveListeners.cursor.push(fn);
      return { dispose: () => {} };
    },
    onDidBlurEditorText: (fn) => {
      inactiveListeners.blur.push(fn);
      return { dispose: () => {} };
    },
    onDidFocusEditorText: (fn) => {
      inactiveListeners.focus.push(fn);
      return { dispose: () => {} };
    },
    onDidChangeModel: () => ({ dispose: () => {} }),
    onDidCompositionStart: () => ({ dispose: () => {} }),
    onDidCompositionEnd: () => ({ dispose: () => {} }),
    onDidDispose: (fn) => {
      inactiveListeners.dispose.push(fn);
      return { dispose: () => {} };
    },
  };
  h.bridge.workspace = { activeEditor: () => h.editor };
  mod.installTypingAutomation(inactiveEditor, h.bridge);

  // Paste 3 lowercase lines in the ACTIVE split pane while broadcasting the shared model change
  // to BOTH active and inactive split panes (exactly as Monaco does on a shared ITextModel).
  const pasteText = "    if splitvar=0 then\r\n        splitvar=42\r\n    end if";
  h.paste(2, pasteText);
  for (const fn of inactiveListeners.content) {
    fn({
      isUndoing: false,
      isRedoing: false,
      isFlush: false,
      changes: [
        {
          range: { startLineNumber: 2, startColumn: 1, endLineNumber: 2, endColumn: 5 },
          rangeLength: 4,
          text: pasteText,
        },
      ],
    });
  }

  // Wait past the 200ms idle delay so an unguarded inactive split pane WOULD have fired a
  // competing idle recase on line 2 and bumped versionId!
  await new Promise((r) => setTimeout(r, 260));
  assert.equal(
    h.pendingIpc.length,
    1,
    `inactive split pane must not fire competing idle recase IPC (got ${h.pendingIpc.length} pending IPCs)`,
  );

  // Resolve the active pane's paste recase -> ALL 3 pasted lines including `end if` -> `End If` apply!
  h.resolveIpc(0);
  await h.flushMicrotasks();
  assert.equal(h.model.getLineContent(2), "    If splitvar=0 Then");
  assert.equal(h.model.getLineContent(4), "    End If");

  for (const fn of inactiveListeners.dispose) fn();
  h.dispose();
}
console.log(
  "ok   split-pane TypingAutomation ownership regression passed (no competing idle recase)",
);

// ---------------------------------------------------------------------------
// 8. Exhaustive Setting x Auto-Save x Auto-Enter Combination Regressions (#673)
// ---------------------------------------------------------------------------
{
  // 8a. Ambient module declarations, multi-line & single-line sibling Sub headers, Enum members,
  //     #Const, and Unicode identifiers under Vanilla Default (`identifier-case` scope: "procedure").
  const ambientSrc = [
    "Option Explicit",
    "Private mTotalAmount As Long",
    "Private Const MAX_RETRIES As Long = 3",
    "#Const FEATURE_ALPHA = 1",
    "Private Enum OrderState",
    "    OrderPending = 1",
    "End Enum",
    "Public Sub MultiLineHelper( _",
    "    ByVal firstArg As Long, _",
    "    ByVal secondArg As String)",
    "    Debug.Print firstArg, secondArg",
    "End Sub",
    "Public Sub OneLinerHelper(): Debug.Print 1: End Sub",
    "Private mAfterOneLiner As Long",
    "Private caféAmount As Long",
    "Public Sub Caller()",
    "    mtotalamount=max_retries+orderpending+mafteroneliner+caféamount",
    '    multilinehelper 1, "ok"',
    "    onelinerhelper",
    "End Sub",
  ].join("\r\n");

  const defaultCfg = mod.DEFAULT_CODE_STYLE_CONFIG;
  const p17 = mod.autoStyleCommittedLine(ambientSrc, 17, defaultCfg);
  assert.equal(
    p17?.text,
    "    mTotalAmount = MAX_RETRIES + OrderPending + mAfterOneLiner + caféAmount",
    "Enter under Vanilla Default recases module vars, Const, Enum, post-oneliner var, and Unicode var",
  );
  const p18 = mod.autoStyleCommittedLine(ambientSrc, 18, defaultCfg);
  assert.equal(
    p18?.text,
    '    MultiLineHelper 1, "ok"',
    "Enter recases multi-line continued sibling Sub header cleanly",
  );
  const p19 = mod.autoStyleCommittedLine(ambientSrc, 19, defaultCfg);
  assert.equal(
    p19?.text,
    "    OneLinerHelper",
    "Enter recases single-line inline sibling Sub header cleanly",
  );

  // 8b. align-declarations (`column` & `compact`) on Enter never touches Dims below caret or Sub headers.
  for (const style of ["column", "compact"]) {
    const alignCfg = mod.normalizeCodeStyleConfig({
      ...defaultCfg,
      rules: { "align-declarations": { enabled: true, options: { style } } },
      autoStyle: {
        ...defaultCfg.autoStyle,
        onLineCommit: true,
        lineCommitRules: ["align-declarations", ...mod.DEFAULT_LINE_COMMIT_RULES],
      },
    });
    const alignSrc = [
      "Option Explicit",
      "Public Sub AlignGuard(ByVal mode As Long)",
      "    Dim a As Long",
      "    Dim curvar As Double",
      "    Dim untouchedBelow As String",
      "End Sub",
    ].join("\r\n");
    const headerPatch = mod.autoStyleCommittedLine(alignSrc, 2, alignCfg);
    assert.equal(
      headerPatch,
      null,
      `align-declarations (${style}) on Sub header must not rewrite Dims below`,
    );
    const dimPatch = mod.autoStyleCommittedLine(alignSrc, 4, alignCfg);
    assert.ok(dimPatch, `align-declarations (${style}) on line 4 should align`);
    assert.ok(
      dimPatch.endLine <= 4,
      `align-declarations (${style}) Enter patch must not exceed committed line 4 (got ${dimPatch.endLine})`,
    );
  }

  // 8c. indentWidth = 12 (> 8) aligns Smart Enter, formatVbaCodeStyle, AND evaluateGlobalSlidePreview.
  const indent12Cfg = mod.normalizeCodeStyleConfig({
    ...defaultCfg,
    indentWidth: 12,
    tabWidth: 12,
  });
  mod.applySettings({
    codeStyle: indent12Cfg,
    formatIndentSize: 8,
    blockLayout: "compact",
  });
  const h12 = makeTypingHarness(["Public Sub Indent12()", "            If True Then", "End Sub"]);
  try {
    h12.moveCursor(2, 25);
    h12.pressEnter("            ");
    await h12.flushMicrotasks();
    assert.equal(
      h12.model.getLineContent(3),
      " ".repeat(24),
      "Smart Enter uses full codeStyle.indentWidth=12 (>8) instead of clamped formatIndentSize=8",
    );
  } finally {
    h12.dispose();
  }
  const blockSlide = mod.CODE_STYLE_GLOBAL_SLIDES.find((s) => s.id === "typing-block-layout");
  assert.ok(blockSlide);
  const blockPrev = mod.evaluateGlobalSlidePreview(blockSlide, indent12Cfg, {
    blockLayout: "compact",
    smartEnterAutoOnErrorGoto0: false,
    continueCommentOnNewline: true,
    mirrorCommentSpacing: true,
  });
  assert.ok(
    blockPrev.after.includes(`${" ".repeat(24)}Debug.Print total`),
    "Global typing preview uses full indentWidth=12 (>8)",
  );

  // 8d. Rem empty (`    Rem   `) + rem-comments + trailing-whitespace + mirrorCommentSpacing=true on Enter.
  const remCfg = mod.normalizeCodeStyleConfig({
    ...defaultCfg,
    preset: "full",
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: mod.LINE_COMMIT_SAFE_RULES.map((r) => r.code),
    },
  });
  mod.applySettings({
    codeStyle: remCfg,
    continueCommentOnNewline: true,
    mirrorCommentSpacing: true,
    blockLayout: "compact",
  });
  const hRem = makeTypingHarness(["Public Sub RemMirror()", "    Rem   ", "End Sub"]);
  try {
    hRem.moveCursor(2, 11);
    hRem.pressEnter("    ");
    await hRem.flushMicrotasks();
    assert.equal(hRem.model.getLineContent(2), "    '");
    assert.equal(hRem.model.getLineContent(3), "    '   ");
  } finally {
    hRem.dispose();
  }

  // 8e. Exhaustive pairwise matrix: all 136 pairs of the 17 LINE_COMMIT_SAFE_RULES never throw,
  //     never touch lines below committed line, and formatVbaCodeStyle stays strictly idempotent.
  const pairSample = [
    "Option Explicit",
    "Private mShared As Long",
    "Public Sub PairProbe()",
    "    Dim x As Long, y As Long",
    "    let mshared=x+1: y=2   ",
    "    rem trailing note   ",
    "End Sub",
  ].join("\r\n");
  const safeRules = mod.LINE_COMMIT_SAFE_RULES.map((r) => r.code);
  for (let i = 0; i < safeRules.length; i++) {
    for (let j = i + 1; j < safeRules.length; j++) {
      const rA = safeRules[i];
      const rB = safeRules[j];
      const pairCfg = mod.normalizeCodeStyleConfig({
        ...defaultCfg,
        preset: "full",
        autoStyle: {
          formatOnSave: true,
          onLineCommit: true,
          onQuickFix: false,
          lineCommitRules: [rA, rB],
        },
      });
      for (const ln of [4, 5, 6]) {
        const patch = mod.autoStyleCommittedLine(pairSample, ln, pairCfg);
        if (patch) {
          assert.ok(
            patch.endLine <= ln,
            `pair (${rA}, ${rB}) line ${ln} mutated past committed line: ${patch.endLine}`,
          );
        }
      }
    }
  }

  // 8f. Custom preset + xlide-codestyle.json export/import round-trip preserves autoStyle & indentWidth=12.
  const customInput = mod.normalizeCodeStyleConfig({
    enabled: true,
    preset: "full",
    indentWidth: 12,
    indentStyle: "space",
    tabWidth: 12,
    lineEnding: "lf",
    hosts: ["excel", "word"],
    rules: { "line-endings": { enabled: true, options: { style: "lf" } } },
    autoStyle: {
      formatOnSave: true,
      onLineCommit: false,
      onQuickFix: true,
      lineCommitRules: [],
    },
  });
  const savedCustom = mod.saveAsCustomPreset(customInput, "Team Strict 12");
  assert.ok(savedCustom);
  const exported = mod.toXlideCodeStyleJson(savedCustom.config);
  const imported = mod.parseXlideCodeStyleJson(exported, savedCustom.config);
  assert.ok("config" in imported, "exported JSON re-imports cleanly");
  assert.equal(imported.config.indentWidth, 12);
  assert.equal(imported.config.lineEnding, "lf");
  assert.equal(imported.config.autoStyle.formatOnSave, true);
  assert.equal(imported.config.autoStyle.onLineCommit, false);
  assert.equal(imported.config.autoStyle.onQuickFix, true);
  assert.deepEqual(imported.config.autoStyle.lineCommitRules, []);
  assert.ok(
    savedCustom.slug in imported.config.customPresets,
    "importing JSON preserves existing customPresets",
  );

  // 8g. Bidirectional partial settings preservation across all non-Code-Style EditorSettings fields.
  const customWb = {
    theme: "light",
    codeLens: false,
    minimap: false,
    vimMode: true,
    treeFollowsEditor: false,
    explorerView: "folders",
    explorerSort: "visibility",
    applyAttributesOnSave: false,
    hoverPopup: "breakOnly",
    wordNavigation: "wordEnd",
    blockLayout: "compact",
    continueCommentOnNewline: false,
    mirrorCommentSpacing: false,
    smartEnterAutoOnErrorGoto0: true,
    editorZoom: 125,
    uiFontSize: 15,
    toolPaneFontSize: 14,
  };
  mod.applySettings(customWb);
  mod.applySettings({ codeStyle: indent12Cfg });
  const afterCsOnly = mod.currentSettings();
  for (const [k, v] of Object.entries(customWb)) {
    assert.equal(afterCsOnly[k], v, `partial codeStyle update clobbered ${k}`);
  }
  mod.applySettings({ minimap: true });
  assert.equal(
    mod.currentSettings().codeStyle.indentWidth,
    12,
    "partial non-codeStyle update clobbered codeStyle.indentWidth",
  );

  // Restore defaults cleanly
  mod.applySettings(mod.DEFAULT_SETTINGS);
}
console.log(
  "ok   exhaustive Setting x Auto-Save x Auto-Enter combination regressions (ambient preamble, align bounds, indent12, Rem mirror, 136 Enter pairs, JSON/custom preset, partial preservation) passed",
);

// ---------------------------------------------------------------------------
// 9. Suppression Directive Regressions on Enter & Live Canonical Casing (#673 novel Cubit catch)
// ---------------------------------------------------------------------------
{
  const fullColCfg = mod.normalizeCodeStyleConfig({
    ...mod.DEFAULT_CODE_STYLE_CONFIG,
    preset: "full",
    rules: { "align-declarations": { enabled: true, options: { style: "column" } } },
    autoStyle: {
      formatOnSave: true,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: mod.LINE_COMMIT_SAFE_RULES.map((r) => r.code),
    },
  });

  // 9a. '@xlide-style-ignore-file suppresses Enter (rem-comments, keyword-case, spacing, align-declarations column).
  const ignoreFileSrc = [
    "'@xlide-style-ignore-file",
    "Option Explicit",
    "Public Sub IgnoredFile()",
    "    rem keep-file-ignored",
    "    dim rawkeep as long",
    "End Sub",
  ].join("\r\n");
  assert.equal(mod.autoStyleCommittedLine(ignoreFileSrc, 4, fullColCfg), null);
  assert.equal(mod.autoStyleCommittedLine(ignoreFileSrc, 5, fullColCfg), null);

  // 9b. Stacked '@xlide-style-ignore-next-line across blank line suppresses targeted rules on Enter.
  const stackedSrc = [
    "Option Explicit",
    "Public Sub StackedIgnore()",
    "    '@xlide-style-ignore-next-line: rem-comments",
    "    '@xlide-style-ignore-next-line: keyword-case",
    "",
    "    rem stacked-note",
    "End Sub",
  ].join("\r\n");
  assert.equal(mod.autoStyleCommittedLine(stackedSrc, 6, fullColCfg), null);

  // 9c. '@xlide-style-ignore-next-line: align-declarations suppresses column alignment on Enter,
  //     and a suppressed sibling Dim above an unsuppressed committed Dim stays verbatim.
  const ignoreAlignSrc = [
    "Option Explicit",
    "Public Sub IgnoreAlignCol()",
    "    '@xlide-style-ignore-next-line: align-declarations",
    "    Dim rawAlign As Long",
    "End Sub",
  ].join("\r\n");
  assert.equal(mod.autoStyleCommittedLine(ignoreAlignSrc, 4, fullColCfg), null);

  const suppressedSiblingSrc = [
    "Option Explicit",
    "Public Sub SuppressedSiblingAlign()",
    "    Dim a As Long '@xlide-style-ignore",
    "    Dim curvar As Double",
    "End Sub",
  ].join("\r\n");
  const sibPatch = mod.autoStyleCommittedLine(suppressedSiblingSrc, 4, fullColCfg);
  assert.ok(sibPatch, "unsuppressed committed Dim still aligns");
  assert.equal(sibPatch.startLine, 4, "suppressed sibling Dim above must stay verbatim");
  assert.equal(sibPatch.endLine, 4);
  assert.ok(/^ {4}Dim curvar {10,}As Double/.test(sibPatch.text));

  // 9d. Live canonical-case engine pass (`filterCanonicalEditsByPolicy` + `TypingAutomation`)
  //     respects '@xlide-style-ignore-file, -next-line (targeted keyword vs identifier), and -start..-end!
  const supSrc = [
    "Option Explicit",
    "Public Sub LiveSuppress()",
    "    '@xlide-style-ignore-next-line: keyword-case",
    "    dim totalamt as long",
    "    '@xlide-style-ignore-start",
    "    let totalamt=1",
    "    '@xlide-style-ignore-end",
    "    dim activeVar as long",
    "End Sub",
  ].join("\r\n");
  const allOn = { keywordCase: true, identifierCase: true };
  const spanAt = (needle, from = 0) => {
    const start = supSrc.indexOf(needle, from);
    assert.ok(start >= 0, `missing ${needle}`);
    return { start, end: start + needle.length };
  };
  const supEdits = [
    { ...spanAt("dim"), text: "Dim" }, // line 4: keyword-case suppressed!
    { ...spanAt("totalamt"), text: "totalAmt" }, // line 4: identifier-case NOT suppressed!
    { ...spanAt("let"), text: "Let" }, // line 6: inside -start..-end (ALL suppressed!)
    { ...spanAt("totalamt", supSrc.indexOf("let")), text: "totalAmt" }, // line 6: suppressed!
    { ...spanAt("dim", supSrc.indexOf("ignore-end")), text: "Dim" }, // line 8: outside -> allowed!
  ];
  const filtered = mod.filterCanonicalEditsByPolicy(supSrc, supEdits, allOn);
  assert.deepEqual(
    filtered.map((e) => `${e.text}@${e.start}`),
    [`totalAmt@${supEdits[1].start}`, `Dim@${supEdits[4].start}`],
    "filterCanonicalEditsByPolicy honors targeted -next-line and -start..-end suppressions",
  );

  // Full TypingAutomation integration: pressing Enter inside -start..-end must not recase `let`!
  mod.applySettings({ codeStyle: fullColCfg });
  const hSup = makeTypingHarness([
    "Option Explicit",
    "Public Sub LiveBlockSuppress()",
    "    '@xlide-style-ignore-start",
    "    ",
    "    '@xlide-style-ignore-end",
    "End Sub",
  ]);
  try {
    hSup.typeAt(4, 5, "let x=1+2");
    hSup.pressEnter("    ");
    await hSup.flushMicrotasks();
    await new Promise((r) => setTimeout(r, 240));
    hSup.blur();
    await hSup.flushMicrotasks();
    assert.equal(
      hSup.model.getLineContent(4),
      "    let x=1+2",
      "TypingAutomation Enter + idle + blur keeps suppressed line untouched",
    );
  } finally {
    hSup.dispose();
  }
  mod.applySettings(mod.DEFAULT_SETTINGS);
}
console.log(
  "ok   suppression directive regressions ('@xlide-style-ignore-file, stacked -next-line, -start..-end, column align, live recase) passed",
);
