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
export class Range {
  constructor(startLineNumber, startColumn, endLineNumber, endColumn) {
    this.startLineNumber = startLineNumber;
    this.startColumn = startColumn;
    this.endLineNumber = endLineNumber;
    this.endColumn = endColumn;
  }
}
export class Emitter {
  constructor() {
    this.event = () => ({ dispose() {} });
  }
  fire() {}
}
export const languages = new Proxy(
  {
    CompletionTriggerKind: { Invoke: 0, TriggerCharacter: 1, TriggerForIncompleteCompletions: 2 },
    CompletionItemKind: {
      Method: 0,
      Function: 1,
      Constructor: 2,
      Field: 3,
      Variable: 4,
      Class: 5,
      Struct: 6,
      Interface: 7,
      Module: 8,
      Property: 9,
      Event: 10,
      Operator: 11,
      Unit: 12,
      Value: 13,
      Constant: 14,
      Enum: 15,
      EnumMember: 16,
      Keyword: 17,
      Text: 18,
      Color: 19,
      Snippet: 27,
    },
    CompletionItemInsertTextRule: { InsertAsSnippet: 4 },
    registerCompletionItemProvider: () => ({ dispose() {} }),
    registerHoverProvider: () => ({ dispose() {} }),
    registerDefinitionProvider: () => ({ dispose() {} }),
    registerDocumentSemanticTokensProvider: () => ({ dispose() {} }),
    registerSignatureHelpProvider: () => ({ dispose() {} }),
    registerRenameProvider: () => ({ dispose() {} }),
  },
  proxyHandler,
);
export const editor = new Proxy(
  {
    registerCommand: () => ({ dispose() {} }),
    registerEditorOpener: () => ({ dispose() {} }),
  },
  proxyHandler,
);
export const Uri = makeStub();
export const KeyCode = makeStub();
export const KeyMod = makeStub();
export const CommandsRegistry = makeStub();
export const MenuId = makeStub();
export const MenuRegistry = makeStub();
export const ContextKeyExpr = makeStub();
export const EditorExtensionsRegistry = makeStub();
export const MarkerSeverity = makeStub();
`;

globalThis.window ??= {
  addEventListener() {},
  removeEventListener() {},
  localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
};
globalThis.document ??= {
  addEventListener() {},
  removeEventListener() {},
  querySelector: () => null,
  querySelectorAll: () => [],
  getElementById: () => null,
  createElement: () => ({
    style: {},
    classList: { add() {}, remove() {}, toggle() {}, contains: () => false },
    setAttribute() {},
    appendChild() {},
    addEventListener() {},
  }),
  body: { appendChild() {} },
  documentElement: { dir: "ltr", getAttribute: () => null, setAttribute() {} },
};

const actions = await importTsModule("src/mainEditorActions.ts", {
  alias: xlideSpecAlias,
  plugins: [stubMonacoPlugin({ contents: monacoStub })],
});

const providersMod = await importTsModule("src/main/vbaLanguageProviders.ts", {
  alias: xlideSpecAlias,
  plugins: [stubMonacoPlugin({ contents: monacoStub })],
});

function makeMockModel(initialLines) {
  let lines = [...initialLines];
  let versionId = 1;
  let disposed = false;
  return {
    uri: { toString: () => "inmemory://model/Module1" },
    isDisposed: () => disposed,
    dispose: () => {
      disposed = true;
    },
    getVersionId: () => versionId,
    getLineCount: () => lines.length,
    getLineContent: (ln) => lines[ln - 1] ?? "",
    getValue: () => lines.join("\r\n"),
    getOffsetAt: ({ lineNumber, column }) => {
      let off = 0;
      for (let i = 0; i < lineNumber - 1; i++) {
        off += (lines[i]?.length ?? 0) + 2;
      }
      return off + (column - 1);
    },
    setLineAndBump(ln, nextText) {
      lines[ln - 1] = nextText;
      versionId += 1;
    },
    insertLineAboveAndBump(ln, text) {
      lines.splice(ln - 1, 0, text);
      versionId += 1;
    },
  };
}

let passed = 0;
function check(label, fn) {
  fn();
  passed += 1;
  console.log(`ok   ${label}`);
}

// 1. Space auto-trigger followed by fast typing ("If True Then Exit " -> "If True Then Exit su")
check("fast typing after Space trigger keeps snapshot range and accepts response (#651)", () => {
  const model = makeMockModel([
    "Option Explicit",
    "Public Sub TestSub()",
    "    If True Then Exit ",
    "End Sub",
  ]);
  const pos = { lineNumber: 3, column: 23 };
  const snap = actions.captureCompletionRequestSnapshot(model, pos, false);
  assert.equal(snap.range.startColumn, 23);
  assert.equal(snap.range.endColumn, 23);

  model.setLineAndBump(3, "    If True Then Exit su");
  assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), true);

  // Typing a standalone line-continuation `_` after Space must suppress stale completion (#650 + #651)
  model.setLineAndBump(3, "    If True Then Exit _");
  assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), false);
});

// 2. Fast typing across statement keyword ("If True Then e" -> "If True Then exi")
check("fast typing extending partial keyword keeps original word start range (#651)", () => {
  const model = makeMockModel([
    "Option Explicit",
    "Public Sub TestSub()",
    "    If True Then e",
    "End Sub",
  ]);
  const snap = actions.captureCompletionRequestSnapshot(
    model,
    { lineNumber: 3, column: 19 },
    false,
  );
  assert.equal(snap.range.startColumn, 18);
  assert.equal(snap.range.endColumn, 19);

  model.setLineAndBump(3, "    If True Then exi");
  assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), true);
});

// 3. Idle 200ms canonical recasing ("    if true then exit " -> "    If True Then Exit ")
check("idle canonical recase on the active line does not drop in-flight completion (#651)", () => {
  const model = makeMockModel([
    "Option Explicit",
    "Public Sub TestSub()",
    "    if true then exit ",
    "End Sub",
  ]);
  const snap = actions.captureCompletionRequestSnapshot(
    model,
    { lineNumber: 3, column: 23 },
    false,
  );
  model.setLineAndBump(3, "    If True Then Exit su");
  assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), true);

  // Typing a standalone line-continuation `_` after Space must suppress stale completion (#650 + #651)
  model.setLineAndBump(3, "    If True Then Exit _");
  assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), false);
});

// 4. Mid-line typing before a trailing comment ("    Exit  ' guard" -> "    Exit su ' guard")
check("mid-line forward typing before trailing comment preserves applicability (#651)", () => {
  const model = makeMockModel([
    "Option Explicit",
    "Public Sub TestSub()",
    "    Exit  ' guard",
    "End Sub",
  ]);
  const snap = actions.captureCompletionRequestSnapshot(
    model,
    { lineNumber: 3, column: 10 },
    false,
  );
  assert.equal(snap.range.startColumn, 10);
  assert.equal(snap.range.endColumn, 10);

  model.setLineAndBump(3, "    Exit su ' guard");
  assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), true);
});

// 5. Rejections when crossing token boundaries, backspacing, shifting offsets, or switching models
check(
  "rejects in-flight response on space/operator boundary, backspace, offset shift, or model change",
  () => {
    const model = makeMockModel([
      "Option Explicit",
      "Public Sub TestSub()",
      "    If True Then ex",
      "End Sub",
    ]);
    const snap = actions.captureCompletionRequestSnapshot(
      model,
      { lineNumber: 3, column: 20 },
      false,
    );

    // Crossed space into next token ("If True Then exit ")
    model.setLineAndBump(3, "    If True Then exit ");
    assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), false);

    // Backspaced shorter than request column ("If True Then e")
    model.setLineAndBump(3, "    If True Then e");
    assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), false);

    // Replaced token with a different prefix of equal/greater length ("If True Then dim")
    model.setLineAndBump(3, "    If True Then dim");
    assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), false);

    // Restored valid token, then inserted a line above (shifting rangeStartOffset)
    model.setLineAndBump(3, "    If True Then exi");
    assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), true);
    model.insertLineAboveAndBump(2, "' header");
    assert.equal(actions.isCompletionResponseStillApplicable(model, model, snap), false);

    // Non-active model or disposed model
    const otherModel = makeMockModel(["Option Explicit"]);
    const snap2 = actions.captureCompletionRequestSnapshot(
      otherModel,
      { lineNumber: 1, column: 16 },
      false,
    );
    assert.equal(actions.isCompletionResponseStillApplicable(otherModel, model, snap2), false);
    otherModel.dispose();
    assert.equal(actions.isCompletionResponseStillApplicable(otherModel, otherModel, snap2), false);
  },
);

// 6. End-to-end provider test with delayed async requestCompletions
const model = makeMockModel([
  "Option Explicit",
  "Public Sub TestSub()",
  "    If True Then Exit ",
  "End Sub",
]);

let resolvePending;
const mockBridge = {
  hostActiveModel: () => model,
  requestCompletions: () =>
    new Promise((resolve) => {
      resolvePending = resolve;
    }),
  requestImmediateCompletions: async () => [],
};

const { completionProvider } = providersMod.registerVbaLanguageProviders({
  bridge: mockBridge,
  lenses: { install() {}, analysisMoved() {} },
  scheduleOutlineRefresh: () => {},
});

const pendingResult = completionProvider.provideCompletionItems(
  model,
  { lineNumber: 3, column: 23 },
  { triggerKind: 1, triggerCharacter: " " },
  { isCancellationRequested: false },
);

// Simulate user typing "su" and recase firing while engine IPC is still in flight
model.setLineAndBump(3, "    If True Then Exit su");
resolvePending([
  {
    label: "Sub",
    kind: "keyword",
    detail: "Exit Sub",
    insertText: "Sub",
    sortText: "000:Sub",
  },
]);

const resolved = await pendingResult;
check(
  "provideCompletionItems delivers Sub suggestion with pre-await range during fast typing (#651)",
  () => {
    assert.equal(resolved.suggestions.length, 1);
    assert.equal(resolved.suggestions[0].label, "Sub");
    assert.equal(resolved.suggestions[0].insertText, "Sub");
    assert.equal(resolved.suggestions[0].range.startLineNumber, 3);
    assert.equal(resolved.suggestions[0].range.startColumn, 23);
    assert.equal(resolved.suggestions[0].range.endColumn, 23);
    assert.equal(resolved.incomplete, true);
  },
);

// 7. Bracketed member `Me.[Tit` and bare `[Control` range + filterText + boundary checks (#629, #651)
check(
  "bracketed member `Me.[Tit` and bare `[Control` include `[` in range, filterText, and insertText",
  () => {
    const bracketModel = makeMockModel([
      "Option Explicit",
      "Public Sub Demo()",
      "    Me.[Tit",
      "    [Unit",
      "End Sub",
    ]);
    const memberRange = actions.completionRangeAt(bracketModel, { lineNumber: 3, column: 12 });
    assert.equal(memberRange.startColumn, 8);
    assert.equal(memberRange.endColumn, 12);
    const memberSuggestion = actions.toSuggestion(
      { label: "Title", kind: "property", detail: "AuditBox.Title As String" },
      memberRange,
      true,
    );
    assert.equal(memberSuggestion.filterText, "[Title]");
    assert.equal(memberSuggestion.insertText, "[Title]");

    const bareRange = actions.completionRangeAt(bracketModel, { lineNumber: 4, column: 10 });
    assert.equal(bareRange.startColumn, 5);
    assert.equal(bareRange.endColumn, 10);
    const bareSuggestion = actions.toSuggestion(
      {
        label: "Unit Price",
        kind: "property",
        detail: "Control",
        insertText: "[Unit Price]",
      },
      bareRange,
      true,
    );
    assert.equal(bareSuggestion.filterText, "[Unit Price]");
    assert.equal(bareSuggestion.insertText, "[Unit Price]");

    // Digit literal or newly crossed `[` / `#` / `.` after an empty space trigger is rejected
    const spaceModel = makeMockModel(["Public Sub S()", "    x = ", "End Sub"]);
    const spaceSnap = actions.captureCompletionRequestSnapshot(
      spaceModel,
      { lineNumber: 2, column: 9 },
      false,
    );
    spaceModel.setLineAndBump(2, "    x = 123");
    assert.equal(
      actions.isCompletionResponseStillApplicable(spaceModel, spaceModel, spaceSnap),
      false,
    );
    spaceModel.setLineAndBump(2, "    x = [A1");
    assert.equal(
      actions.isCompletionResponseStillApplicable(spaceModel, spaceModel, spaceSnap),
      false,
    );
    spaceModel.setLineAndBump(2, "    x = #1/1/2026#");
    assert.equal(
      actions.isCompletionResponseStillApplicable(spaceModel, spaceModel, spaceSnap),
      false,
    );
  },
);

console.log(`\n${passed} passed, 0 failed`);
