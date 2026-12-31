import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  BreakpointStore,
  breakpointGlyphClassForRule,
  compileVbaLogpointExpression,
  computeGutterPreview,
  findAdjacentBreakpoint,
  formatBreakpointHoverMarkdown,
  formatBreakpointListText,
  formatHitCountInput,
  hasVbaLineContinuation,
  isHitCountSatisfied,
  isMarginHoverActiveOrScheduled,
  isTruthyVbaResult,
  linesCanCarryBreakpoint,
  parseHitCountInput,
  resolvePersistedBreakpointLine,
  sameBreakpointProject,
  validateBreakpointRule,
} = await importTsModule("src/breakpoints.ts");
const store = new BreakpointStore();
let changes = 0;
store.onDidChange(() => {
  changes++;
});

store.setForModule("Book1.xlsm", "Module2", [20, 5, 20], (line) => `Line ${line}`);
store.setForModule("Book1.xlsm", "Module1", [10], (line) => `  Call Work(${line})  `);
assert.equal(store.count(), 3);
assert.deepEqual(
  store.all().map((r) => `${r.module}:${r.line}:${r.text}`),
  ["Module1:10:Call Work(10)", "Module2:5:Line 5", "Module2:20:Line 20"],
);
assert.equal(changes, 2);

// Idempotent update emits no duplicate change
store.setForModule("Book1.xlsm", "Module1", [10], (line) => `  Call Work(${line})  `);
assert.equal(changes, 2);

// Removing one breakpoint updates count and order
store.removeOne("Book1.xlsm", "Module2", 5);
assert.equal(store.count(), 2);
assert.equal(changes, 3);

// Pruning drops closed modules
store.prune((_proj, mod) => mod === "Module1");
assert.deepEqual(
  store.all().map((r) => r.module),
  ["Module1"],
);

// Staged rules attach when setForModule arrives for an in-flight toggle (#637)
assert.equal(
  store.setRule("Book1.xlsm", "Module1", 25, {
    condition: "  total > 10  ",
    hitCount: 3,
    logMessage: "  total={total}  ",
  }),
  true,
);
assert.deepEqual(store.getRuleAt("Book1.xlsm", "Module1", 25), {
  condition: "total > 10",
  hitCount: 3,
  logMessage: "total={total}",
});
store.setForModule("Book1.xlsm", "Module1", [10, 25], (line) => `Stmt ${line}`);
assert.deepEqual(store.getRuleAt("Book1.xlsm", "Module1", 25), {
  condition: "total > 10",
  hitCount: 3,
  logMessage: "total={total}",
});
// Clearing an active rule removes rule fields
assert.equal(store.setRule("Book1.xlsm", "Module1", 25, {}), true);
assert.equal(store.getRuleAt("Book1.xlsm", "Module1", 25), null);

// Clear all empties store and any staged rules
store.setRule("Book1.xlsm", "Module1", 99, { condition: "x = 1" });
store.clearAll();
assert.equal(store.count(), 0);
assert.equal(store.getRuleAt("Book1.xlsm", "Module1", 99), null);
console.log(
  "ok   BreakpointStore tracks, sorts, deduplicates, stages in-flight rules, prunes, and clears",
);

// Rule glyph classes and Markdown tooltip formatting (#637)
assert.equal(breakpointGlyphClassForRule(null), "xlide-breakpoint-glyph");
assert.equal(
  breakpointGlyphClassForRule({ condition: "x > 0" }),
  "xlide-breakpoint-glyph xlide-breakpoint-conditional",
);
assert.equal(
  breakpointGlyphClassForRule({ hitCount: 5 }),
  "xlide-breakpoint-glyph xlide-breakpoint-conditional",
);
assert.equal(
  breakpointGlyphClassForRule({ condition: "x > 0", logMessage: "hit {x}" }),
  "xlide-breakpoint-glyph xlide-breakpoint-logpoint",
);
assert.equal(formatBreakpointHoverMarkdown("Breakpoint", []), "Breakpoint");
assert.equal(
  formatBreakpointHoverMarkdown("Breakpoint", ["if: x > 0", "log: `tick`"]),
  "**Breakpoint**\n\n- `if: x > 0`\n- `` log: `tick` ``",
);
console.log(
  "ok   breakpointGlyphClassForRule and formatBreakpointHoverMarkdown format rule glyphs",
);

// Gutter preview state machine (#637): pointer state vs breakpoint state
const baseInput = {
  isHostActiveModel: true,
  isPowerQuery: false,
  arrowDragFrom: null,
  pointerTargetLine: 12,
  pointerGutterLine: 12,
  lineCount: 40,
  hasBreakpoint: false,
  breakable: true,
};

// 1. Hovering breakable line with no breakpoint shows dim hover preview
assert.deepEqual(computeGutterPreview(baseInput), { kind: "hover", line: 12 });

// 2. Activating breakpoint while pointer stays stationary immediately clears dim preview
assert.deepEqual(computeGutterPreview({ ...baseInput, hasBreakpoint: true }), { kind: "none" });

// 3. Deactivating breakpoint while pointer stays stationary immediately restores dim preview
assert.deepEqual(computeGutterPreview({ ...baseInput, hasBreakpoint: false }), {
  kind: "hover",
  line: 12,
});

// 4. Hovering non-breakable line shows refused cross
assert.deepEqual(computeGutterPreview({ ...baseInput, breakable: false }), {
  kind: "refused",
  line: 12,
});

// 5. Non-host-active model, Power Query face, pointer outside gutter, or out-of-bounds line shows none
assert.deepEqual(computeGutterPreview({ ...baseInput, isHostActiveModel: false }), {
  kind: "none",
});
assert.deepEqual(computeGutterPreview({ ...baseInput, isPowerQuery: true }), { kind: "none" });
assert.deepEqual(computeGutterPreview({ ...baseInput, pointerGutterLine: undefined }), {
  kind: "none",
});
assert.deepEqual(computeGutterPreview({ ...baseInput, pointerGutterLine: 99 }), { kind: "none" });

// 6. Dragging execution-point arrow previews target line except origin line
assert.deepEqual(computeGutterPreview({ ...baseInput, arrowDragFrom: 10, pointerTargetLine: 14 }), {
  kind: "drag",
  line: 14,
});
assert.deepEqual(computeGutterPreview({ ...baseInput, arrowDragFrom: 10, pointerTargetLine: 10 }), {
  kind: "none",
});
console.log(
  "ok   computeGutterPreview reconciles stationary pointer hover across breakpoint toggles (#637)",
);

// VBA line continuation detection
assert.equal(hasVbaLineContinuation("    x = 1 + _"), true);
assert.equal(hasVbaLineContinuation("    x = 1 + _   ' trailing comment"), true);
assert.equal(hasVbaLineContinuation('    s = "not continued _"'), false);
assert.equal(hasVbaLineContinuation("    ' comment ending in _"), false);
assert.equal(hasVbaLineContinuation("    x_ = 1"), false);

// 1:1 C# Breakpoints.CanCarry parity rules (#637)
const sampleLines = [
  "Option Explicit", // 1: false
  "DefLng A-Z", // 2: false
  "Implements IWorker", // 3: false
  "Public Event Progress(ByVal pct As Long)", // 4: false
  "#Const DEBUG_MODE = 1", // 5: false
  "", // 6: false
  "' Module comment", // 7: false
  "Private Const LIMIT As Long = 5", // 8: false
  'Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long', // 9: false
  "Public Type TItem", // 10: false
  "    Id As Long", // 11: false
  "End Type", // 12: false
  "Public Enum EMode", // 13: false
  "    ModeFast = 1", // 14: false
  "End Enum", // 15: false
  "Public Static Sub RunWork()", // 16: true
  "    Dim x As Long", // 17: false
  "    Rem remark line", // 18: false
  "    #If DEBUG_MODE Then", // 19: false
  "    x = LIMIT + _ ' continued expression", // 20: true (first line of statement)
  "        10 + _", // 21: false (physical continuation)
  "        20", // 22: false (physical continuation)
  "    #Else", // 23: false
  "    x = 0", // 24: true
  "    #End If", // 25: false
  "    If x > 5 Then", // 26: true
  "        Stop", // 27: true (non-label keyword)
  "    Else", // 28: false (standalone Else)
  "        x = 1", // 29: true
  "    End If", // 30: true
  "    If x = 1 Then x = 2 Else: x = 3", // 31: true
  "    Else: x = 4", // 32: true (Else followed by : statement)
  "    Select Case x", // 33: true
  "        Case 1", // 34: false (standalone Case)
  '        Case "a:b" \' colon inside string + comment: not executable', // 35: false
  "        Case 2: Call Helper(named:=1)", // 36: true (Case with : statement)
  "        Case Else", // 37: false (standalone Case Else)
  "        Case Else: x = 9", // 38: true (Case Else with : statement)
  "    End Select", // 39: true
  "CleanExit:", // 40: false (standalone label)
  "100: ' numeric label with only comment", // 41: false
  "RetryHere: Exit Sub", // 42: true (label followed by executable statement)
  "End Sub", // 43: true
];

const expectedBreakable = new Set([16, 20, 24, 26, 27, 29, 30, 31, 32, 33, 36, 38, 39, 42, 43]);
for (let line = 1; line <= sampleLines.length; line++) {
  assert.equal(
    linesCanCarryBreakpoint(sampleLines, line),
    expectedBreakable.has(line),
    `line ${line} (${sampleLines[line - 1]}) expected ${expectedBreakable.has(line)}`,
  );
}
assert.equal(linesCanCarryBreakpoint(sampleLines, 0), false);
assert.equal(linesCanCarryBreakpoint(sampleLines, sampleLines.length + 1), false);
console.log(
  "ok   linesCanCarryBreakpoint matches C# Breakpoints.CanCarry 1:1 across continuations, directives, labels, and Case/Else",
);

// Multi-workbook path vs basename canonical project matching (#637)
assert.equal(sameBreakpointProject("C:\\Workbooks\\Book1.xlsm", "Book1.xlsm"), true);
assert.equal(sameBreakpointProject("C:/Workbooks/BOOK1.XLSM", "book1.xlsm"), true);
assert.equal(sameBreakpointProject("C:\\Workbooks\\Book1.xlsm", "Book2.xlsm"), false);
assert.equal(sameBreakpointProject(null, ""), true);
assert.equal(sameBreakpointProject("Book1.xlsm", null), false);

const pathStore = new BreakpointStore();
pathStore.setForModule("C:\\Users\\Dev\\Book1.xlsm", "Module1", [10], () => "total = 42");
pathStore.setRule("Book1.xlsm", "Module1", 10, { condition: "total > 10", hitCount: 2 });
assert.deepEqual(pathStore.getRuleAt("C:\\Users\\Dev\\Book1.xlsm", "Module1", 10), {
  condition: "total > 10",
  hitCount: 2,
});
assert.deepEqual(pathStore.linesForModule("Book1.xlsm", "Module1"), [10]);
assert.deepEqual(pathStore.linesForModule("Book2.xlsm", "Module1"), []);

// Line-shift rule & hit-counter retention across edits (#637)
assert.equal(pathStore.recordHit("Book1.xlsm", "Module1", 10), 1);
// Explicit decoration shift map (10 -> 12 after inserting 2 lines above)
pathStore.setForModule("Book1.xlsm", "Module1", [12], () => "total = 42", new Map([[12, 10]]));
assert.deepEqual(pathStore.getRuleAt("Book1.xlsm", "Module1", 12), {
  condition: "total > 10",
  hitCount: 2,
});
assert.equal(pathStore.getAt("Book1.xlsm", "Module1", 12)?.hits, 1);

// Fallback unique statement-text matching when decorations were not mounted (12 -> 15)
pathStore.setForModule("Book1.xlsm", "Module1", [15], (l) => (l === 15 ? "total = 42" : ""));
assert.deepEqual(pathStore.getRuleAt("Book1.xlsm", "Module1", 15), {
  condition: "total > 10",
  hitCount: 2,
});
assert.equal(pathStore.getAt("Book1.xlsm", "Module1", 15)?.hits, 1);
console.log(
  "ok   BreakpointStore normalizes path/basename projects and preserves rules + hits across line shifts",
);

// Orphaned pendingRules cleanup on rejected toggles and TTL expiry (#637)
let clockNow = 1000;
const ttlStore = new BreakpointStore({ now: () => clockNow, pendingRuleTtlMs: 5000 });
ttlStore.setRule("Book1.xlsm", "Module1", 30, { condition: "rejectedToggle = True" });
assert.deepEqual(ttlStore.getRuleAt("Book1.xlsm", "Module1", 30), {
  condition: "rejectedToggle = True",
});
// Host replies with [10] only (line 30 was rejected) -> line 30 pending rule is purged
ttlStore.setForModule("Book1.xlsm", "Module1", [10], () => "x = 1");
assert.equal(ttlStore.getRuleAt("Book1.xlsm", "Module1", 30), null);

// Break-mode structural-edit refusal where host emits no setBreakpoints -> expires after TTL
ttlStore.setRule("Book1.xlsm", "Module1", 40, { logMessage: "ghost={x}" });
clockNow += 4000;
assert.deepEqual(ttlStore.getRuleAt("Book1.xlsm", "Module1", 40), { logMessage: "ghost={x}" });
clockNow += 1500;
assert.equal(ttlStore.getRuleAt("Book1.xlsm", "Module1", 40), null);
ttlStore.setForModule("Book1.xlsm", "Module1", [10, 40], () => "x = 2");
assert.equal(ttlStore.getRuleAt("Book1.xlsm", "Module1", 40), null);
console.log(
  "ok   BreakpointStore purges rejected pendingRules and expires unconfirmed rules via TTL",
);

// VBA logpoint expression and IDE {expr} brace-template compilation (#637)
assert.equal(compileVbaLogpointExpression(""), "");
assert.equal(
  compileVbaLogpointExpression('  "Row " & r & ": " & total  '),
  '"Row " & r & ": " & total',
);
assert.equal(compileVbaLogpointExpression("total"), "total");
assert.equal(compileVbaLogpointExpression("r, total"), "r, total");
assert.equal(compileVbaLogpointExpression("total={total}"), '"total=" & (total)');
assert.equal(
  compileVbaLogpointExpression("Row {r}: {total + 1}"),
  '"Row " & (r) & ": " & (total + 1)',
);
assert.equal(compileVbaLogpointExpression("{total}"), "(total)");
assert.equal(
  compileVbaLogpointExpression('Literal {{braces}} and "quote" = {x}'),
  '"Literal {braces} and ""quote"" = " & (x)',
);
assert.equal(compileVbaLogpointExpression('"x=" & {x}'), '"x=" & (x)');
console.log(
  "ok   compileVbaLogpointExpression preserves VBA expressions and compiles {expr} templates",
);

// Pre-validation of Condition, Hit Count, and Logpoint rules (#637)
assert.deepEqual(validateBreakpointRule({}), { ok: true, rule: {} });
assert.deepEqual(
  validateBreakpointRule({
    condition: '  ? (total > 10 And label = "ok")  ',
    hitCountRaw: " 3 ",
    logMessage: '  Debug.Print "row=" & {r + (1)}  ',
  }),
  {
    ok: true,
    rule: {
      condition: '(total > 10 And label = "ok")',
      hitCount: 3,
      logMessage: '"row=" & {r + (1)}',
    },
  },
);
assert.deepEqual(validateBreakpointRule({ condition: 'label = "{literal}"' }), {
  ok: true,
  rule: { condition: 'label = "{literal}"' },
});
assert.deepEqual(validateBreakpointRule({ condition: "{total} > 10" }), {
  ok: false,
  field: "condition",
  errorKey: "ui.vbide.breakpoints.errConditionBraces",
});
assert.deepEqual(validateBreakpointRule({ condition: 'label = "unclosed' }), {
  ok: false,
  field: "condition",
  errorKey: "ui.vbide.breakpoints.errUnbalancedQuotes",
});
assert.deepEqual(validateBreakpointRule({ condition: "(total > 10" }), {
  ok: false,
  field: "condition",
  errorKey: "ui.vbide.breakpoints.errUnbalancedParens",
});
assert.deepEqual(validateBreakpointRule({ condition: "total > 10)" }), {
  ok: false,
  field: "condition",
  errorKey: "ui.vbide.breakpoints.errUnbalancedParens",
});
for (const badHit of ["0", "-2", "3.5", "abc"]) {
  assert.deepEqual(validateBreakpointRule({ hitCountRaw: badHit }), {
    ok: false,
    field: "hitCount",
    errorKey: "ui.vbide.breakpoints.errInvalidHitCount",
  });
}
for (const badLog of ["step={}", "step={x", "step=x}", "step={{x}", "step={a{b}}"]) {
  assert.deepEqual(validateBreakpointRule({ logMessage: badLog }), {
    ok: false,
    field: "logMessage",
    errorKey: "ui.vbide.breakpoints.errUnbalancedBraces",
  });
}
assert.deepEqual(validateBreakpointRule({ logMessage: "step={(x + 1}" }), {
  ok: false,
  field: "logMessage",
  errorKey: "ui.vbide.breakpoints.errUnbalancedParens",
});
assert.deepEqual(validateBreakpointRule({ logMessage: "Literal {{ok}} = {x + (1)}" }), {
  ok: true,
  rule: { logMessage: "Literal {{ok}} = {x + (1)}" },
});
console.log(
  "ok   validateBreakpointRule validates balanced quotes, parens, braces, and positive hit counts",
);

// Disable (mute) / Enable breakpoints + Disable All / Enable All + glyph classes (#637)
assert.equal(
  breakpointGlyphClassForRule(null, false),
  "xlide-breakpoint-glyph xlide-breakpoint-disabled",
);
assert.equal(
  breakpointGlyphClassForRule({ condition: "x > 0" }, false),
  "xlide-breakpoint-glyph xlide-breakpoint-disabled xlide-breakpoint-conditional",
);
assert.equal(
  breakpointGlyphClassForRule({ logMessage: "x={x}" }, false),
  "xlide-breakpoint-glyph xlide-breakpoint-disabled xlide-breakpoint-logpoint",
);

const muteStore = new BreakpointStore();
muteStore.setForModule("Book1.xlsm", "Module1", [10, 20], (l) => `stmt${l}`);
muteStore.setRule("Book1.xlsm", "Module1", 10, { condition: "x > 5" });
assert.equal(muteStore.isEnabledAt("Book1.xlsm", "Module1", 10), true);
assert.equal(muteStore.hasAnyEnabled(), true);

// Disable line 10; when VBE disarms line 10 and reports only [20], line 10 + rule stay preserved!
assert.equal(muteStore.setEnabled("Book1.xlsm", "Module1", 10, false), true);
assert.equal(muteStore.isEnabledAt("Book1.xlsm", "Module1", 10), false);
muteStore.setForModule("Book1.xlsm", "Module1", [20], (l) => `stmt${l}`);
assert.equal(muteStore.count(), 2);
assert.equal(muteStore.isEnabledAt("Book1.xlsm", "Module1", 10), false);
assert.deepEqual(muteStore.getRuleAt("Book1.xlsm", "Module1", 10), { condition: "x > 5" });

// Shifting lines above a disabled breakpoint advances its line number too (10 -> 13, 20 -> 23)
muteStore.setForModule(
  "Book1.xlsm",
  "Module1",
  [23],
  (l) => `stmt${l}`,
  new Map([
    [13, 10],
    [23, 20],
  ]),
);
assert.deepEqual(muteStore.linesForModule("Book1.xlsm", "Module1"), [13, 23]);
assert.equal(muteStore.isEnabledAt("Book1.xlsm", "Module1", 13), false);
assert.deepEqual(muteStore.getRuleAt("Book1.xlsm", "Module1", 13), { condition: "x > 5" });

// Disable All / Enable All
const muted = muteStore.setAllEnabled(false);
assert.equal(muted.length, 1);
assert.equal(muted[0].line, 23);
assert.equal(muteStore.hasAnyEnabled(), false);
const unmuted = muteStore.setAllEnabled(true);
assert.equal(unmuted.length, 2);
assert.equal(muteStore.hasAnyEnabled(), true);
console.log(
  "ok   BreakpointStore supports muting/enabling single or all breakpoints while preserving rules and line shifts",
);

// Cross-session persistence anchoring and hydration/reconciliation (#637)
const persistedModuleLines = [
  "Option Explicit",
  "Public Sub Demo()",
  "    ' newly added comment 1",
  "    ' newly added comment 2",
  "    Dim a As Long",
  "    a = 10",
  "    ' old breakpoint line commented out",
  "    a = a + 1",
  "    a = a + 1",
  "    Debug.Print a",
  "End Sub",
];
// Exact match
assert.equal(resolvePersistedBreakpointLine(persistedModuleLines, 6, "a = 10"), 6);
// Shifted by +2 lines (was line 4, now line 6)
assert.equal(resolvePersistedBreakpointLine(persistedModuleLines, 4, "a = 10"), 6);
// Commented-out statement resolves to null (never lands on a non-breakable line)
assert.equal(
  resolvePersistedBreakpointLine(persistedModuleLines, 7, "' old breakpoint line commented out"),
  null,
);
// Ambiguous duplicate statement ("a = a + 1" appears on lines 8 and 9) when shifted from line 5 -> null
assert.equal(resolvePersistedBreakpointLine(persistedModuleLines, 5, "a = a + 1"), null);

const persistSource = new BreakpointStore();
persistSource.setForModule("C:\\Work\\Book1.xlsm", "Module1", [4, 8], (l) =>
  l === 4 ? "a = 10" : "Debug.Print a",
);
persistSource.setRule("Book1.xlsm", "Module1", 4, { condition: "a > 5", hitCount: 2 });
persistSource.setEnabled("Book1.xlsm", "Module1", 8, false);
persistSource.setForModule("Book2.xlsm", "OtherMod", [3], () => "Call Other()");
const serialized = persistSource.toPersistedObject();

const freshStore = new BreakpointStore();
freshStore.hydratePersisted(serialized);
assert.equal(freshStore.hasUnrestoredPersistedForModule("Book1.xlsm", "Module1"), true);
// Scoped queries only report open workbook projects
assert.equal(freshStore.count(["Book1.xlsm"]), 2);
assert.equal(freshStore.count(["Book1.xlsm", "Book2.xlsm"]), 3);

const reconciled = freshStore.reconcilePersistedForModule(
  "Book1.xlsm",
  "Module1",
  persistedModuleLines,
  [],
);
// Enabled breakpoint shifted 4 -> 6 needs host arming; disabled breakpoint shifted 8 -> 10 stays disarmed
assert.deepEqual(reconciled.linesToArm, [6]);
assert.equal(freshStore.isEnabledAt("Book1.xlsm", "Module1", 10), false);
// Simulate host confirming armed line [6]
freshStore.setForModule("Book1.xlsm", "Module1", [6], (l) => persistedModuleLines[l - 1] ?? "");
assert.deepEqual(freshStore.linesForModule("Book1.xlsm", "Module1"), [6, 10]);
assert.deepEqual(freshStore.getRuleAt("Book1.xlsm", "Module1", 6), {
  condition: "a > 5",
  hitCount: 2,
});
assert.equal(freshStore.isEnabledAt("Book1.xlsm", "Module1", 6), true);
assert.equal(freshStore.isEnabledAt("Book1.xlsm", "Module1", 10), false);

// Scoped clearAll(["Book1.xlsm"]) preserves closed Book2.xlsm's persisted breakpoints!
freshStore.clearAll(["Book1.xlsm"]);
assert.equal(freshStore.count(["Book1.xlsm"]), 0);
assert.equal(freshStore.count(["Book2.xlsm"]), 1);
console.log(
  "ok   BreakpointStore persists, anchors shifted lines, restores rules/muted state, and scopes clearAll to open workbooks",
);

// Next / Previous Breakpoint wrap-around navigation (#637)
const navEntries = [
  { project: "Book1.xlsm", module: "Module1", line: 10, text: "a = 1" },
  { project: "Book1.xlsm", module: "Module1", line: 25, text: "a = 2", enabled: false },
  { project: "Book1.xlsm", module: "Module2", line: 8, text: "b = 1" },
];
assert.equal(
  findAdjacentBreakpoint(navEntries, { project: "Book1.xlsm", module: "Module1", line: 10 }, 1)
    ?.line,
  25,
);
assert.equal(
  findAdjacentBreakpoint(navEntries, { project: "Book1.xlsm", module: "Module1", line: 25 }, 1)
    ?.module,
  "Module2",
);
assert.equal(
  findAdjacentBreakpoint(navEntries, { project: "Book1.xlsm", module: "Module2", line: 8 }, 1)
    ?.line,
  10,
);
assert.equal(
  findAdjacentBreakpoint(navEntries, { project: "Book1.xlsm", module: "Module1", line: 10 }, -1)
    ?.module,
  "Module2",
);
console.log(
  "ok   findAdjacentBreakpoint cycles forward and backward across modules with wrap-around",
);

// Hit-count operators (>= N, = N, % N / mod N), evaluation, clipboard formatting, and workbook-scoped actions (#637)
assert.deepEqual(parseHitCountInput(""), { ok: true });
assert.deepEqual(parseHitCountInput(" 4 "), { ok: true, hitCount: 4 });
assert.deepEqual(parseHitCountInput(">= 4"), { ok: true, hitCount: 4 });
assert.deepEqual(parseHitCountInput("> 3"), { ok: true, hitCount: 4 });
assert.deepEqual(parseHitCountInput("= 2"), { ok: true, hitCount: 2, hitCountMode: "eq" });
assert.deepEqual(parseHitCountInput("==2"), { ok: true, hitCount: 2, hitCountMode: "eq" });
assert.deepEqual(parseHitCountInput("% 5"), { ok: true, hitCount: 5, hitCountMode: "mod" });
assert.deepEqual(parseHitCountInput("Mod 10"), { ok: true, hitCount: 10, hitCountMode: "mod" });
for (const invalidHit of ["= 0", "% 0", "<= 2", "< 3", "-1", "abc"]) {
  assert.deepEqual(parseHitCountInput(invalidHit), { ok: false });
}
assert.equal(formatHitCountInput(undefined), "");
assert.equal(formatHitCountInput(4), "4");
assert.equal(formatHitCountInput(2, "eq"), "= 2");
assert.equal(formatHitCountInput(5, "mod"), "% 5");

assert.equal(isHitCountSatisfied(1, 2), false);
assert.equal(isHitCountSatisfied(2, 2), true);
assert.equal(isHitCountSatisfied(3, 2), true);
assert.equal(isHitCountSatisfied(1, 2, "eq"), false);
assert.equal(isHitCountSatisfied(2, 2, "eq"), true);
assert.equal(isHitCountSatisfied(3, 2, "eq"), false);
assert.equal(isHitCountSatisfied(3, 2, "mod"), false);
assert.equal(isHitCountSatisfied(4, 2, "mod"), true);

assert.deepEqual(validateBreakpointRule({ hitCountRaw: "= 3" }), {
  ok: true,
  rule: { hitCount: 3, hitCountMode: "eq" },
});
assert.deepEqual(validateBreakpointRule({ hitCountRaw: "% 5" }), {
  ok: true,
  rule: { hitCount: 5, hitCountMode: "mod" },
});

const multiScopeStore = new BreakpointStore();
multiScopeStore.setForModule("Book1.xlsm", "ModA", [10], () => "x = 1");
multiScopeStore.setRule("Book1.xlsm", "ModA", 10, {
  condition: "x > 0",
  hitCount: 2,
  hitCountMode: "eq",
});
multiScopeStore.setForModule("AddIn.xlam", "ModB", [20], () => "y = 2");
multiScopeStore.setRule("AddIn.xlam", "ModB", 20, {
  hitCount: 5,
  hitCountMode: "mod",
  logMessage: "y={y}",
});

// Scoped mute only affects Book1.xlsm, leaving AddIn.xlam enabled
assert.equal(multiScopeStore.setAllEnabled(false, "Book1.xlsm").length, 1);
assert.equal(multiScopeStore.hasAnyEnabled("Book1.xlsm"), false);
assert.equal(multiScopeStore.hasAnyEnabled("AddIn.xlam"), true);

assert.equal(
  formatBreakpointListText(multiScopeStore.all()),
  "[ ] AddIn.xlam!ModB:20  y = 2  [hit % 5, log: y={y}]".replace("[ ]", "[x]") +
    "\n[ ] Book1.xlsm!ModA:10  x = 1  [if: x > 0, hit = 2]",
);

// Scoped clearAll(["Book1.xlsm"]) removes active Book1.xlsm entries while keeping active AddIn.xlam intact
multiScopeStore.clearAll(["Book1.xlsm"]);
assert.equal(multiScopeStore.count(["Book1.xlsm"]), 0);
assert.equal(multiScopeStore.count(["AddIn.xlam"]), 1);
assert.deepEqual(multiScopeStore.getRuleAt("AddIn.xlam", "ModB", 20), {
  hitCount: 5,
  hitCountMode: "mod",
  logMessage: "y={y}",
});
console.log(
  "ok   hit-count modes (= N, % N, >= N), clipboard formatting, and workbook-scoped mute/clear work cleanly",
);

// Margin hover recovery guard recognizes visible and actively-ticking hovers without resetting them,
// and detects dropped/idle or wrong-line hovers so BridgeDebugger can self-heal them.
assert.equal(isMarginHoverActiveOrScheduled(null, 24), false);
assert.equal(isMarginHoverActiveOrScheduled(undefined, 24), false);
assert.equal(isMarginHoverActiveOrScheduled({ _isVisible: true }, 24), false);
assert.equal(
  isMarginHoverActiveOrScheduled(
    { _isVisible: true, _hoverComputerOptions: { lineNumber: 24 }, _hoverOperation: { _state: 0 } },
    24,
  ),
  true,
);
assert.equal(
  isMarginHoverActiveOrScheduled(
    { _isVisible: true, _hoverComputerOptions: { lineNumber: 20 }, _hoverOperation: { _state: 0 } },
    24,
  ),
  false,
);
assert.equal(
  isMarginHoverActiveOrScheduled(
    {
      _isVisible: false,
      _hoverComputerOptions: { lineNumber: 24 },
      _hoverOperation: { _state: 1 },
    },
    24,
  ),
  true,
);
assert.equal(
  isMarginHoverActiveOrScheduled(
    {
      _isVisible: false,
      _hoverComputerOptions: { lineNumber: 24 },
      _hoverOperation: { _state: 0 },
    },
    24,
  ),
  false,
);
console.log(
  "ok   isMarginHoverActiveOrScheduled distinguishes visible/ticking hovers from dropped or wrong-line hovers",
);

// Workbook close / reopen persistence, empty-scope clearAll safety, muted line shifts, Save As renameProject,
// and localized Office boolean truthiness (#637, #658)
const lifecycleStore = new BreakpointStore();
lifecycleStore.setForModule("BookA.xlsm", "Mod1", [12], () => "x = 1");
lifecycleStore.setRule("BookA.xlsm", "Mod1", 12, { condition: "x > 0" });
lifecycleStore.setForModule("BookB.xlsm", "Mod1", [24], () => "y = 2");
lifecycleStore.setEnabled("BookB.xlsm", "Mod1", 24, false);

// Closing BookB.xlsm parks its breakpoints in unrestoredPersisted without erasing them from toPersistedObject()
lifecycleStore.reconcileOpenProjects(
  (proj) => proj?.toLowerCase() === "booka.xlsm",
  () => true,
);
assert.equal(lifecycleStore.count(["BookA.xlsm"]), 1);
assert.equal(lifecycleStore.all(["BookA.xlsm"]).length, 1);
assert.equal(Boolean(lifecycleStore.toPersistedObject()["bookb.xlsm"]?.length), true);

// Closing the last workbook (0 open projects) keeps all persisted breakpoints intact and clearAll([]) is a no-op
lifecycleStore.reconcileOpenProjects(
  () => false,
  () => false,
);
lifecycleStore.clearAll([]);
assert.equal(lifecycleStore.all([]).length, 0);
assert.equal(Boolean(lifecycleStore.toPersistedObject()["booka.xlsm"]?.length), true);
assert.equal(Boolean(lifecycleStore.toPersistedObject()["bookb.xlsm"]?.length), true);

// Reopening BookB.xlsm in the same session re-hydrates its muted breakpoint at shifted line 26
const reopenedB = lifecycleStore.reconcilePersistedForModule(
  "BookB.xlsm",
  "Mod1",
  [...Array.from({ length: 25 }, () => ""), "    y = 2"],
  [],
);
assert.deepEqual(reopenedB.linesToArm, []);
assert.equal(lifecycleStore.isEnabledAt("BookB.xlsm", "Mod1", 26), false);

// Live line edits shift muted breakpoints via syncLineShiftsForModule
assert.equal(
  lifecycleStore.syncLineShiftsForModule(
    "BookB.xlsm",
    "Mod1",
    new Map([[29, 26]]),
    () => "    y = 2 ' shifted",
  ),
  true,
);
assert.deepEqual(lifecycleStore.linesForModule("BookB.xlsm", "Mod1"), [29]);
assert.equal(lifecycleStore.isEnabledAt("BookB.xlsm", "Mod1", 29), false);

// Same-line statement edits (`v = 1` -> `v = 10` with identity line map) update persisted anchor text
const sameLineEditStore = new BreakpointStore();
sameLineEditStore.setForModule("SavedBook.xlsm", "UnsavedMod", [4], () => "    v = 1");
assert.equal(
  sameLineEditStore.syncLineShiftsForModule(
    "SavedBook.xlsm",
    "UnsavedMod",
    new Map([[4, 4]]),
    () => "    v = 10",
  ),
  true,
);
assert.equal(
  sameLineEditStore.syncLineShiftsForModule(
    "SavedBook.xlsm",
    "UnsavedMod",
    new Map([[4, 4]]),
    () => "    v = 10",
  ),
  false,
);
sameLineEditStore.reconcileOpenProjects(
  () => false,
  () => false,
);
const reopenedSameLine = sameLineEditStore.reconcilePersistedForModule(
  "SavedBook.xlsm",
  "UnsavedMod",
  ["Option Explicit", "Public Sub Demo()", "    Dim v As Long", "    v = 10", "End Sub"],
  [],
);
assert.deepEqual(reopenedSameLine.linesToArm, [4]);

// Save As (Book1 -> SavedBook.xlsm) migrates breakpoints in place
const unsavedStore = new BreakpointStore();
unsavedStore.setForModule("Book1", "Module1", [7], () => "z = 9");
unsavedStore.setRule("Book1", "Module1", 7, { hitCount: 3 });
unsavedStore.renameProject("Book1", "SavedBook.xlsm");
assert.equal(unsavedStore.count(["Book1"]), 0);
assert.equal(unsavedStore.count(["SavedBook.xlsm"]), 1);
assert.deepEqual(unsavedStore.getRuleAt("SavedBook.xlsm", "Module1", 7), { hitCount: 3 });

// Localized Office boolean outputs evaluate False/0,0 accurately
assert.equal(isTruthyVbaResult("False"), false);
assert.equal(isTruthyVbaResult("Falsch"), false);
assert.equal(isTruthyVbaResult("Faux"), false);
assert.equal(isTruthyVbaResult("0,0"), false);
assert.equal(isTruthyVbaResult("1"), true);
assert.equal(isTruthyVbaResult("True"), true);
assert.equal(isTruthyVbaResult("Wahr"), true);
console.log(
  "ok   workbook close/reopen persistence, muted line shifts, Save As renameProject, and localized booleans verified",
);
