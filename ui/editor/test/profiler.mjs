import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  aggregateProfilerSamples,
  buildProfilerEvalCommand,
  DEFAULT_PROFILER_TIMEOUT_MS,
  formatProfilerReport,
  instrumentModuleForProfiling,
  isProfilerControlLine,
  normalizeProfilerTimeoutMs,
  parseProfilerDoneLine,
  parseProfilerLine,
  parseProfilerMetaLine,
  PROFILER_DONE_PREFIX,
  PROFILER_DUMP_PROC,
  PROFILER_META_PREFIX,
  PROFILER_SUMMARY_PREFIX,
  PROFILER_TIMEOUT_OPTIONS_MS,
  profilerTimeoutLabelKey,
} = await importTsModule("src/profiler.ts");

const source = [
  "Option Explicit",
  "Option Base 1",
  "Public Sub RunWork()",
  "    Dim i As Long",
  "    For i = 1 To 1000",
  "        StepItem i",
  "    Next i",
  "End Sub",
  "",
  "Private Sub StepItem(ByVal n As Long)",
  "    If n = 2 Then Exit Sub",
  "    Debug.Print n",
  "End Sub",
].join("\n");

const inst = instrumentModuleForProfiling(source, "Runner");
// Module-level arrays declared with explicit `0 To N` so Option Base 1 never breaks indexing (#547).
assert.ok(inst.includes("Private xlProfCalls_(0 To 1) As Long"));
assert.ok(inst.includes("Private xlProfTotal_(0 To 1) As Double"));
assert.ok(inst.includes("Private xlProfMax_(0 To 1) As Double"));
assert.ok(inst.indexOf("Option Base 1") < inst.indexOf("Private xlProfCalls_(0 To 1) As Long"));
assert.ok(
  inst.indexOf("Private xlProfMax_(0 To 1) As Double") < inst.indexOf("Public Sub RunWork()"),
);
assert.ok(inst.includes("Dim xlProfT0_ As Double, xlProfDt_ As Double: xlProfT0_ = Timer"));
assert.ok(inst.includes("xlProfCalls_(0) = xlProfCalls_(0) + 1"));
assert.ok(inst.includes("xlProfCalls_(1) = xlProfCalls_(1) + 1"));
assert.ok(inst.includes(`Public Sub ${PROFILER_DUMP_PROC}()`));
assert.ok(inst.includes(`${PROFILER_SUMMARY_PREFIX}Runner|RunWork|`));
assert.ok(inst.includes(`${PROFILER_SUMMARY_PREFIX}Runner|StepItem|`));
assert.ok(inst.includes(PROFILER_META_PREFIX));
// Single-line If ... Then Exit Sub expanded cleanly into multi-line If ... End If.
assert.ok(inst.includes("If n = 2 Then\n"));
assert.ok(inst.includes("    End If"));
// No per-call Debug.Print inside loop body (eliminates 200-line Immediate truncation!).
assert.ok(!inst.includes("[XLIDE_PROF]|Runner|StepItem|"));

// Labeled exits and single-line procedures stay valid VBA.
const edgeSource = [
  "Option Explicit",
  "#If VBA7 Then",
  'Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)',
  "#End If",
  "Sub Tiny(): Dim z As Long: z = 1: End Sub",
  "Sub WithLabel()",
  "    On Error GoTo CleanExit",
  "CleanExit: Exit Sub",
  "End Sub",
].join("\n");
const edgeInst = instrumentModuleForProfiling(edgeSource, "EdgeMod");
assert.ok(edgeInst.indexOf("#End If") < edgeInst.indexOf("Private xlProfCalls_(0 To 0) As Long"));
assert.ok(edgeInst.includes("CleanExit:\n"));
assert.ok(edgeInst.includes("xlProfCalls_(0) = xlProfCalls_(0) + 1"));

// Summarized high-call-count parsing (1,000+ and 5,000+ calls) plus legacy per-call compatibility (#547).
const sum1 = parseProfilerLine(`${PROFILER_SUMMARY_PREFIX}Runner|StepItem|5000|142.500|1.250`);
const sum2 = parseProfilerLine(`${PROFILER_SUMMARY_PREFIX}Runner|RunWork|1|200,000|200,000`);
assert.ok(sum1 && sum2);
assert.equal(sum1.calls, 5000);
assert.equal(sum1.ms, 142.5);
assert.equal(sum1.maxMs, 1.25);
assert.equal(sum2.calls, 1);
assert.equal(sum2.ms, 200);
assert.equal(sum2.maxMs, 200);

const sumRows = aggregateProfilerSamples([sum1, sum2]);
assert.equal(sumRows.length, 2);
assert.equal(sumRows[0].procedure, "RunWork");
assert.equal(sumRows[0].calls, 1);
assert.equal(sumRows[1].procedure, "StepItem");
assert.equal(sumRows[1].calls, 5000);
assert.equal(sumRows[1].totalMs, 142.5);
assert.equal(sumRows[1].maxMs, 1.25);
assert.ok(Math.abs(sumRows[1].avgMs - 142.5 / 5000) < 1e-9);

// Legacy per-call record parsing still works.
const s1 = parseProfilerLine("[XLIDE_PROF]|Runner|StepItem|12.500");
const s2 = parseProfilerLine("[XLIDE_PROF]|Runner|StepItem|7,500");
const s3 = parseProfilerLine("[XLIDE_PROF]|Runner|RunWork|30.000");
assert.ok(s1 && s2 && s3);
assert.equal(s2.ms, 7.5);
assert.equal(parseProfilerLine("normal debug output"), null);

const rows = aggregateProfilerSamples([s1, s2, s3]);
assert.equal(rows.length, 2);
assert.equal(rows[0].procedure, "RunWork");
assert.equal(rows[0].calls, 1);
assert.equal(rows[1].procedure, "StepItem");
assert.equal(rows[1].calls, 2);
assert.equal(rows[1].totalMs, 20);
assert.equal(rows[1].avgMs, 10);

const md = formatProfilerReport(rows, "markdown");
assert.ok(md.includes("| Runner | RunWork | 1 | 30.00 |"));
const csv = formatProfilerReport(rows, "csv");
assert.ok(csv.includes("Runner,StepItem,2,20.000,10.000,12.500"));

// Non-ASCII / Japanese procedure names (#534): `sb試験` must not truncate to `sb` and `集計` must match.
const jpSource = [
  "Option Explicit",
  "Public Sub sb試験()",
  "    Debug.Print 1",
  "End Sub",
  "",
  "Sub 集計()",
  "    Debug.Print 2",
  "End Sub",
].join("\n");
const jpInst = instrumentModuleForProfiling(jpSource, "ModJP");
assert.ok(jpInst.includes(`${PROFILER_SUMMARY_PREFIX}ModJP|sb試験|`));
assert.ok(jpInst.includes(`${PROFILER_SUMMARY_PREFIX}ModJP|集計|`));
assert.ok(!jpInst.includes(`${PROFILER_SUMMARY_PREFIX}ModJP|sb|`));

const { parseProcedureAtLine } = await importTsModule("src/doccomment.ts");
const jpLines = jpSource.split("\n");
const parsedSb = parseProcedureAtLine(jpLines, 2);
assert.equal(parsedSb?.name, "sb試験");
const parsedAgg = parseProcedureAtLine(jpLines, 6);
assert.equal(parsedAgg?.name, "集計");

// Completion sentinel, meta count, control line filter & configurable pane timeout options (#541, #547).
assert.equal(DEFAULT_PROFILER_TIMEOUT_MS, 30_000);
assert.deepEqual([...PROFILER_TIMEOUT_OPTIONS_MS], [10_000, 30_000, 60_000, 300_000, 0]);
assert.equal(normalizeProfilerTimeoutMs("10000"), 10_000);
assert.equal(normalizeProfilerTimeoutMs(60_000), 60_000);
assert.equal(normalizeProfilerTimeoutMs("0"), 0);
assert.equal(normalizeProfilerTimeoutMs("not-a-timeout"), 30_000);
assert.equal(normalizeProfilerTimeoutMs(9999), 30_000);
assert.equal(profilerTimeoutLabelKey(10_000), "ui.vbide.profiler.timeout.10s");
assert.equal(profilerTimeoutLabelKey(30_000), "ui.vbide.profiler.timeout.30s");
assert.equal(profilerTimeoutLabelKey(60_000), "ui.vbide.profiler.timeout.1m");
assert.equal(profilerTimeoutLabelKey(300_000), "ui.vbide.profiler.timeout.5m");
assert.equal(profilerTimeoutLabelKey(0), "ui.vbide.profiler.timeout.none");

const evalCmd = buildProfilerEvalCommand("ModJP", "sb試験", "run_abc123");
assert.equal(
  evalCmd,
  `ModJP.sb試験 : ModJP.${PROFILER_DUMP_PROC} : Debug.Print "${PROFILER_DONE_PREFIX}run_abc123"`,
);
assert.equal(parseProfilerDoneLine(`${PROFILER_DONE_PREFIX}run_abc123`), "run_abc123");
assert.equal(parseProfilerDoneLine(`  ${PROFILER_DONE_PREFIX}run_abc123  `), "run_abc123");
assert.equal(parseProfilerDoneLine("[XLIDE_PROF]|Mod|Sub|1.000"), null);
assert.equal(parseProfilerDoneLine("normal output"), null);

assert.equal(parseProfilerMetaLine(`${PROFILER_META_PREFIX}2`), 2);
assert.equal(parseProfilerMetaLine(`  ${PROFILER_META_PREFIX}0 `), 0);
assert.equal(parseProfilerMetaLine("normal output"), null);

assert.equal(isProfilerControlLine(`${PROFILER_DONE_PREFIX}x`), true);
assert.equal(isProfilerControlLine(`${PROFILER_META_PREFIX}3`), true);
assert.equal(isProfilerControlLine(`${PROFILER_SUMMARY_PREFIX}M|P|5|1.000|0.500`), true);
assert.equal(isProfilerControlLine("[XLIDE_PROF]|M|P|1.000"), true);
assert.equal(isProfilerControlLine("ordinary Debug.Print"), false);

console.log("profiler.mjs: all assertions passed");
