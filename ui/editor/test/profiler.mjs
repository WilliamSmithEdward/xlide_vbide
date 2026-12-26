import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const {
  aggregateProfilerSamples,
  buildProfilerEvalCommand,
  DEFAULT_PROFILER_TIMEOUT_MS,
  formatProfilerReport,
  instrumentModuleForProfiling,
  normalizeProfilerTimeoutMs,
  parseProfilerDoneLine,
  parseProfilerLine,
  PROFILER_DONE_PREFIX,
  PROFILER_TIMEOUT_OPTIONS_MS,
  profilerTimeoutLabelKey,
} = await importTsModule("src/profiler.ts");

const source = [
  "Option Explicit",
  "Public Sub RunWork()",
  "    Dim i As Long",
  "    For i = 1 To 3",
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
assert.ok(inst.includes("Dim xlProfT0_ As Double: xlProfT0_ = Timer"));
assert.ok(inst.includes("[XLIDE_PROF]|Runner|RunWork|"));
assert.ok(inst.includes("[XLIDE_PROF]|Runner|StepItem|"));
// Single-line If ... Then Exit Sub expanded cleanly into multi-line If ... End If.
assert.ok(inst.includes("If n = 2 Then\n"));
assert.ok(inst.includes("    End If"));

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
assert.ok(jpInst.includes("[XLIDE_PROF]|ModJP|sb試験|"));
assert.ok(jpInst.includes("[XLIDE_PROF]|ModJP|集計|"));
assert.ok(!jpInst.includes("[XLIDE_PROF]|ModJP|sb|"));

const { parseProcedureAtLine } = await importTsModule("src/doccomment.ts");
const jpLines = jpSource.split("\n");
const parsedSb = parseProcedureAtLine(jpLines, 2);
assert.equal(parsedSb?.name, "sb試験");
const parsedAgg = parseProcedureAtLine(jpLines, 6);
assert.equal(parsedAgg?.name, "集計");

// Completion sentinel & configurable pane timeout options (#541).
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
assert.equal(evalCmd, `ModJP.sb試験 : Debug.Print "${PROFILER_DONE_PREFIX}run_abc123"`);
assert.equal(parseProfilerDoneLine(`${PROFILER_DONE_PREFIX}run_abc123`), "run_abc123");
assert.equal(parseProfilerDoneLine(`  ${PROFILER_DONE_PREFIX}run_abc123  `), "run_abc123");
assert.equal(parseProfilerDoneLine("[XLIDE_PROF]|Mod|Sub|1.000"), null);
assert.equal(parseProfilerDoneLine("normal output"), null);

console.log("profiler.mjs: all assertions passed");
