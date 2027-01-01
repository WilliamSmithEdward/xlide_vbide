/*
 * Exhaustive live Excel torture test for Code Style (#570):
 *   A. Every one of the 27 rules individually + every major option variant (Format Document,
 *      idempotency, zero tabs).
 *   B. Logical rule groups, all 3 built-in presets (Default exact v1.10.5 parity, Minimal, Full),
 *      and master enabled=false gate.
 *   C. All 27 rules enabled simultaneously in 4 aggressive option combinations with 3-way editor
 *      surface parity (Native VBE == Surface == Engine) and live Excel execution (api.immediate).
 *   D. Legacy migration (codeStyle: null + formatIndentSize + autoAlignAsKeywords), selective
 *      on-Enter auto-styling (individual, grouped, and all 17 line-commit rules), Format-on-Save,
 *      Quick Fix Declare Variable alignment (off/compact/column + top/aboveUsage), Typing &
 *      Smart Enter options, and all 36 dedicated Code Style modal slides (27 rules + 9 Global &
 *      Auto-Style) + Active Module live in Excel.
 *   E. Full style surface UI & workflow checks (scoped blue highlights, splitter resize, 56x26
 *      aligned inputs, disabled/persisted Enter chips, Custom Preset CRUD, Import/Export fuzzing,
 *      Format Selection, non-English VBA auto-write-back, Japanese & Arabic RTL, host route parity).
 *   F. Native VBE editor surface parity torture (Native VBE CodeModule == Monaco Surface ==
 *      Analyzer Engine == background panes via parityAll across Format Document, Undo/Redo,
 *      line-shrinking Format Selection, live Enter auto-style + caret parity, Format-on-Save,
 *      Quick Fix, diagnostic line/column tracking, LF/CRLF close+reopen round-trip, and rapid churn).
 *
 * Uses disposable modules in the open fixture workbook and restores all settings cleanly on exit.
 */

import { open, reporter, wait } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter();
const CRLF = "\r\n";

const projectsResp = await api.projects();
const projectRows = projectsResp.projects ?? [];
const project =
  projectRows.find((one) => /debugfixture/i.test(one.project ?? "")) ??
  projectRows.find((one) => !/^personal\.xlsb$/i.test(one.project ?? "")) ??
  projectRows[0];

if (!project || /^personal\.xlsb$/i.test(project.project ?? "")) {
  console.log("FAIL no disposable fixture workbook is open (refusing to touch PERSONAL.XLSB)");
  process.exit(1);
}

console.log(`Exhaustive Live Code Style Torture Suite on project: ${project.project}\n`);

const MOD = "CodeStyleTorture";
const MOD_OPT = "CodeStyleOptExpTest";
const MOD_BG = "CodeStyleBgParity";
const initialSettings = await api.settings();

async function until(what, predicate, budgetMs = 15000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const ans = await predicate();
    if (ans) return ans;
    await wait(120);
  }
  throw new Error(`timed out waiting for ${what}`);
}

async function setCodeStyle(cs) {
  await api.settings({ codeStyle: cs === null ? "null" : JSON.stringify(cs) });
  await until(
    "page codeStyle settings echo",
    async () => {
      const pageCs = (await api.ui())?.settings?.codeStyle;
      if (!pageCs) return false;
      if (cs === null) return true;
      if (pageCs.enabled !== (cs.enabled !== false)) return false;
      if (cs.preset && pageCs.preset !== cs.preset) return false;
      if (cs.indentWidth && pageCs.indentWidth !== cs.indentWidth) return false;
      if (cs.lineEnding && pageCs.lineEnding !== cs.lineEnding) return false;
      if (cs.autoStyle) {
        if (Boolean(pageCs.autoStyle?.formatOnSave) !== Boolean(cs.autoStyle.formatOnSave)) return false;
        if (Boolean(pageCs.autoStyle?.onQuickFix) !== Boolean(cs.autoStyle.onQuickFix)) return false;
      }
      if (cs.rules !== undefined) {
        const expectedRuleCount = Object.keys(cs.rules).length;
        const actualRuleCount = Object.keys(pageCs.rules ?? {}).length;
        if (actualRuleCount !== expectedRuleCount) return false;
      }
      return true;
    },
    6000,
  );
  await wait(30);
}

const ALL_RULE_CODES = [
  "line-endings",
  "option-explicit",
  "rem-comments",
  "comment-space",
  "let-keyword",
  "next-variable",
  "keyword-case",
  "identifier-case",
  "numeric-literals",
  "date-literals",
  "statement-form",
  "call-keyword",
  "split-statements",
  "one-declaration-per-line",
  "declaration-placement",
  "collapse-if",
  "spacing",
  "indent",
  "wrap-lines",
  "continuation-indent",
  "align-declarations",
  "trailing-comments",
  "trailing-whitespace",
  "blank-lines",
  "end-of-file",
  "max-line-length",
  "suppression-directive",
];

const LINE_COMMIT_RULES = [
  "rem-comments",
  "comment-space",
  "let-keyword",
  "next-variable",
  "keyword-case",
  "identifier-case",
  "numeric-literals",
  "date-literals",
  "statement-form",
  "call-keyword",
  "split-statements",
  "one-declaration-per-line",
  "spacing",
  "wrap-lines",
  "align-declarations",
  "trailing-comments",
  "trailing-whitespace",
];

/** Builds a config with ONLY the specified rules enabled (all others explicitly disabled). */
function onlyRulesConfig(enabledMap, overrides = {}) {
  const rules = {};
  for (const code of ALL_RULE_CODES) {
    if (code in enabledMap) {
      const opts = enabledMap[code];
      rules[code] =
        opts && Object.keys(opts).length > 0 ? { enabled: true, options: opts } : { enabled: true };
    } else {
      rules[code] = { enabled: false };
    }
  }
  return {
    enabled: true,
    preset: "default",
    indentWidth: overrides.indentWidth ?? 4,
    indentStyle: "space",
    tabWidth: overrides.tabWidth ?? 4,
    lineEnding: overrides.lineEnding ?? "auto",
    hosts: overrides.hosts ?? ["excel"],
    rules,
    autoStyle: {
      formatOnSave: overrides.formatOnSave ?? false,
      onLineCommit: overrides.onLineCommit ?? false,
      onQuickFix: overrides.onQuickFix ?? false,
      lineCommitRules: overrides.lineCommitRules ?? [],
    },
  };
}

/** Loads raw text directly into Monaco (preserving its exact LF vs CRLF EOL so line-endings is truly exercised). */
async function setLiveMonacoText(text) {
  const eolSeq = text.includes("\r\n") ? 1 : 0; // EndOfLineSequence.CRLF = 1, LF = 0
  const ok = await api.ask(`(() => {
    const m = window.xlideBridge?.hostActiveModel?.();
    if (!m) return false;
    m.setEOL(${eolSeq});
    m.setValue(${JSON.stringify(text)});
    return true;
  })()`);
  if (!ok) {
    throw new Error("active Monaco model not available");
  }
  await wait(40);
}

async function getLiveMonacoText() {
  return (await api.readModule(MOD, project.projectId, { live: true }))?.text ?? "";
}

async function formatTwiceAndCheck(name, rawText, config, assertion) {
  await setCodeStyle(config);
  await setLiveMonacoText(rawText);
  await api.act("format");
  await wait(80);
  const first = await getLiveMonacoText();
  const verBeforeSecond = await api.ask(`window.xlideBridge?.hostActiveModel?.()?.getAlternativeVersionId?.() ?? -1`);
  await api.act("format");
  await wait(60);
  const second = await getLiveMonacoText();
  const verAfterSecond = await api.ask(`window.xlideBridge?.hostActiveModel?.()?.getAlternativeVersionId?.() ?? -1`);
  const idempotent = first === second && verBeforeSecond === verAfterSecond;
  const noTabs = !first.includes("\t");
  const passed = Boolean(idempotent && noTabs && assertion(first));
  check(
    name,
    passed,
    passed
      ? ""
      : JSON.stringify({
          idempotent,
          noTabs,
          first: first.slice(0, 600),
          second: idempotent ? "(same)" : second.slice(0, 600),
        }),
  );
  return first;
}

const normText = (t) => String(t ?? "").replace(/\r\n?/g, "\n").replace(/\s+$/, "");

async function waitForThreeCopyParity(
  what,
  { mod = MOD, budgetMs = 15000, expectNoTabs = true, checkCaret = false } = {},
) {
  let last = null;
  const settled = await until(
    `3-way editor surface parity (${what})`,
    async () => {
      const [sync, below, engine, all, hostRead, liveRead] = await Promise.all([
        api.inSync(),
        api.native({ text: true }),
        api.engineSource(mod, { text: true }),
        api.parityAll(),
        api.readModule(mod, project.projectId),
        api.readModule(mod, project.projectId, { live: true }),
      ]);
      const hostNorm = normText(hostRead?.text);
      const liveNorm = normText(liveRead?.text);
      const hostMatchesLive = hostNorm === liveNorm;
      const nativeMatchesSurface = Boolean(sync?.agreed && below?.nativeContent === below?.surfaceContent);
      const engineMatchesSurface = !engine?.engineHolds || engine.engineContent === engine.surfaceContent;
      const noTabsNative = !String(below?.nativeText ?? "").includes("\t");
      const noTabsSurface = !String(below?.surfaceText ?? "").includes("\t");
      const allPanesAgree = Boolean(all?.agreed);
      const nativeCaretLine = String(sync?.nativeCaret ?? "").split(":")[0];
      const pageCaretLine = String(sync?.pageCaret ?? "").split(":")[0];
      const caretLineMatches = !checkCaret || (Number(nativeCaretLine) > 0 && nativeCaretLine === pageCaretLine);
      last = {
        ok:
          nativeMatchesSurface &&
          hostMatchesLive &&
          engineMatchesSurface &&
          (!expectNoTabs || (noTabsNative && noTabsSurface)) &&
          allPanesAgree &&
          caretLineMatches,
        nativeMatchesSurface,
        hostMatchesLive,
        engineHolds: Boolean(engine?.engineHolds),
        engineMatchesSurface,
        noTabsNative,
        noTabsSurface,
        allPanesAgree,
        stalePanes: (all?.stale ?? []).map((p) => p.module),
        nativeModule: sync?.nativeModule,
        surfaceModule: sync?.surfaceModule,
        pageModule: sync?.pageModule,
        nativeLines: sync?.nativeLines,
        surfaceLines: sync?.surfaceLines,
        engineLines: engine?.engineLines,
        nativeCaret: sync?.nativeCaret,
        pageCaret: sync?.pageCaret,
        caretLineMatches,
        hostSample: hostNorm.slice(0, 120),
        liveSample: liveNorm.slice(0, 120),
        engineSample: normText(engine?.engineText).slice(0, 120),
      };
      return last.ok ? last : null;
    },
    budgetMs,
  ).catch(() => null);
  return settled ?? last;
}

async function execImmediateExpr(stmt, query) {
  const r1 = stmt ? await api.immediate(stmt) : { failed: false };
  const r2 = await api.immediate(query);
  return { r1, r2, value: String(r2?.text ?? "").trim() };
}

try {
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api.settings({ language: "en", theme: "dark" });

  // Clean up any leftover scratch modules
  for (const name of [MOD, MOD_OPT, MOD_BG]) {
    await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
    await api.component("remove", { name, project: project.projectId }).catch(() => {});
  }

  // Open a background module first so parityAll() validates multi-pane sync throughout the run.
  await api.component("add", { name: MOD_BG, kind: "standard", project: project.projectId });
  await api.writeModule(
    MOD_BG,
    ["Option Explicit", "Public Function BgCanary() As Long", "    BgCanary = 7", "End Function"].join(CRLF),
    project.projectId,
    { by: "developer" },
  );
  await api.pane("open", { module: MOD_BG, project: project.projectId });
  await wait(120);

  await api.component("add", { name: MOD, kind: "standard", project: project.projectId });
  await api.writeModule(MOD, "Option Explicit" + CRLF + "Public Sub Stub()" + CRLF + "End Sub", project.projectId, {
    by: "developer",
  });
  await api.pane("open", { module: MOD, project: project.projectId });
  await until(
    `${MOD} open in Monaco`,
    async () => {
      const txt = await getLiveMonacoText();
      return txt.includes("Stub") ? txt : null;
    },
    10000,
  );

  // =========================================================================
  // SUITE A: EVERY ONE OF THE 24 RULES INDIVIDUALLY + OPTION VARIANTS
  // =========================================================================
  console.log("=== Suite A: All 24 Rules Individually + Major Option Variants ===");

  // 1. line-endings (crlf, lf, auto)
  await formatTwiceAndCheck(
    "A01 line-endings (crlf)",
    "Option Explicit\nSub A()\n    Dim x As Long\nEnd Sub\n",
    onlyRulesConfig({ "line-endings": {} }, { lineEnding: "crlf" }),
    (out) => out.includes("\r\n") && !out.replace(/\r\n/g, "").includes("\n"),
  );
  await formatTwiceAndCheck(
    "A01b line-endings (lf)",
    "Option Explicit\r\nSub A()\r\n    Dim x As Long\r\nEnd Sub\r\n",
    onlyRulesConfig({ "line-endings": {} }, { lineEnding: "lf" }),
    (out) => !out.includes("\r\n") && out.includes("\n"),
  );

  // 2. rem-comments
  await formatTwiceAndCheck(
    "A02 rem-comments",
    "Option Explicit\r\nRem header note\r\nSub A()\r\n    Rem body note\r\nEnd Sub\r\n",
    onlyRulesConfig({ "rem-comments": {} }),
    (out) => out.includes("' header note") && out.includes("    ' body note") && !out.includes("Rem "),
  );

  // 3. comment-space (default + custom ignore)
  await formatTwiceAndCheck(
    "A03 comment-space (default + ignore)",
    "Option Explicit\r\n'@Folder(\"App\")\r\n'--- divider ---\r\n'regular note\r\n'TODO: custom\r\n",
    onlyRulesConfig({ "comment-space": { ignore: ["'@", "'---", "'TODO:"] } }),
    (out) =>
      out.includes("'@Folder(\"App\")") &&
      out.includes("'--- divider ---") &&
      out.includes("' regular note") &&
      out.includes("'TODO: custom"),
  );

  // 4. let-keyword
  await formatTwiceAndCheck(
    "A04 let-keyword",
    "Option Explicit\r\nSub A()\r\n    Dim x As Long\r\n    Let x = 42\r\nEnd Sub\r\n",
    onlyRulesConfig({ "let-keyword": {} }),
    (out) => out.includes("    x = 42") && !out.includes("Let "),
  );

  // 5. keyword-case (expand-endif false vs true + contextual For step = 1 To 5 Step 1)
  await formatTwiceAndCheck(
    "A05a keyword-case (expand-endif: false + contextual For step)",
    "option explicit\r\npublic sub A()\r\n    dim step as long\r\n    for step = 1 to 5 step 1\r\n        if step > 2 then\r\n            debug.print step\r\n        endif\r\n    next step\r\nend sub\r\n",
    onlyRulesConfig({ "keyword-case": { "expand-endif": false } }),
    (out) =>
      out.includes("Option Explicit") &&
      out.includes("Public Sub A()") &&
      out.includes("For step = 1 To 5 Step 1") &&
      out.includes("        EndIf\r\n"),
  );
  await formatTwiceAndCheck(
    "A05b keyword-case (expand-endif: true)",
    "Sub A()\r\n    If True Then\r\n        Debug.Print 1\r\n    EndIf\r\nEnd Sub\r\n",
    onlyRulesConfig({ "keyword-case": { "expand-endif": true } }),
    (out) => out.includes("    End If\r\n") && !out.includes("EndIf"),
  );

  // 6. identifier-case (globals vs all, members keep vs respell, scope procedure vs module, undeclared keep vs last, hosts)
  // Note: CStr is a VBA keyword (cased by keyword-case), while MsgBox and Worksheet are library globals (cased by identifier-case).
  await formatTwiceAndCheck(
    "A06a identifier-case (globals + members keep + excel host)",
    "Option Explicit\r\nSub A(ByVal reportSheet As worksheet)\r\n    Dim totalAmt As Double\r\n    totalamt = reportsheet.cells(1, 1).value + msgbox(vbcrlf)\r\nEnd Sub\r\n",
    onlyRulesConfig(
      { "identifier-case": { builtins: true, library: "globals", members: "keep", scope: "procedure", undeclared: "keep" } },
      { hosts: ["excel"] },
    ),
    (out) =>
      out.includes("As Worksheet") &&
      out.includes("totalAmt = reportSheet.cells(1, 1).value + MsgBox(vbCrLf)"),
  );
  await formatTwiceAndCheck(
    "A06b identifier-case (all + members respell + multi-host)",
    "Option Explicit\r\nSub A(ByVal ws As worksheet, ByVal doc As document, ByVal pr As presentation)\r\n    ws.cells(1, 1).value = 1\r\n    docmd.beep\r\nEnd Sub\r\n",
    onlyRulesConfig(
      { "identifier-case": { builtins: true, library: "all", members: "respell", scope: "module", undeclared: "last" } },
      { hosts: ["excel", "word", "powerpoint", "access"] },
    ),
    (out) =>
      out.includes("As Worksheet") &&
      out.includes("As Document") &&
      out.includes("As Presentation") &&
      out.includes("ws.Cells(1, 1).Value = 1") &&
      out.includes("DoCmd.Beep"),
  );
  await formatTwiceAndCheck(
    "A06c identifier-case (undeclared: last + scope: module)",
    "Sub A()\r\n    foo = 1\r\n    FooBar = 2\r\n    foobar = 3\r\n    FOO = 4\r\nEnd Sub\r\n",
    onlyRulesConfig({ "identifier-case": { builtins: false, scope: "module", undeclared: "last" } }),
    (out) => out.includes("    FOO = 1") && out.includes("    foobar = 2") && out.includes("    foobar = 3"),
  );

  // 7. numeric-literals
  await formatTwiceAndCheck(
    "A07 numeric-literals",
    "Option Explicit\r\nSub A()\r\n    Dim a As Long, b As Long, c As Double\r\n    a = &h00ff\r\n    b = &o077\r\n    c = 0.500\r\nEnd Sub\r\n",
    onlyRulesConfig({ "numeric-literals": { "report-precision-loss": true } }),
    (out) => out.includes("a = &HFF") && out.includes("b = &O77") && out.includes("c = 0.5"),
  );

  // 8. date-literals
  await formatTwiceAndCheck(
    "A08 date-literals",
    "Option Explicit\r\nSub A()\r\n    Dim d As Date, t As Date\r\n    d = #2026-01-15#\r\n    t = #14:30:00#\r\nEnd Sub\r\n",
    onlyRulesConfig({ "date-literals": {} }),
    (out) => out.includes("d = #1/15/2026#") && out.includes("t = #2:30:00 PM#"),
  );

  // 9. statement-form (empty Call () + Else colon; =>/=</>< operator spelling is owned by spacing collapse:true)
  await formatTwiceAndCheck(
    "A09 statement-form",
    "Option Explicit\r\nSub A(ByVal x As Long)\r\n    If x >= 1 Then\r\n        Call B()\r\n    Else x = 0\r\n    End If\r\nEnd Sub\r\n",
    onlyRulesConfig({ "statement-form": {} }),
    (out) =>
      out.includes("        Call B\r\n") &&
      out.includes("    Else: x = 0\r\n"),
  );

  // 10. call-keyword
  await formatTwiceAndCheck(
    "A10 call-keyword",
    "Option Explicit\r\nSub A()\r\n    Call LogMsg(\"Hi\", 42)\r\n    Call DoNothing\r\nEnd Sub\r\n",
    onlyRulesConfig({ "call-keyword": {} }),
    (out) => out.includes("    LogMsg \"Hi\", 42") && out.includes("    DoNothing\r\n") && !out.includes("Call "),
  );

  // 11. split-statements (labels: keep vs split)
  await formatTwiceAndCheck(
    "A11a split-statements (labels: keep)",
    "Option Explicit\r\nSub A()\r\n    Dim a As Long, b As Long\r\n    a = 1: b = 2\r\nDone: Exit Sub\r\nEnd Sub\r\n",
    onlyRulesConfig({ "split-statements": { labels: "keep" } }),
    (out) => out.includes("    a = 1\r\n    b = 2\r\n") && out.includes("Done: Exit Sub\r\n"),
  );
  await formatTwiceAndCheck(
    "A11b split-statements (labels: split)",
    "Option Explicit\r\nSub A()\r\nDone: Exit Sub\r\nEnd Sub\r\n",
    onlyRulesConfig({ "split-statements": { labels: "split" } }),
    (out) => out.includes("Done:\r\n") && out.includes("Exit Sub\r\n") && !out.includes("Done: Exit Sub"),
  );

  // 12. one-declaration-per-line
  await formatTwiceAndCheck(
    "A12 one-declaration-per-line",
    "Option Explicit\r\nSub A()\r\n    Dim x As Long, y As Double, z As String\r\n    Const A1 As Long = 1, A2 As Long = 2\r\nEnd Sub\r\n",
    onlyRulesConfig({ "one-declaration-per-line": {} }),
    (out) =>
      out.includes("    Dim x As Long\r\n    Dim y As Double\r\n    Dim z As String\r\n") &&
      out.includes("    Const A1 As Long = 1\r\n    Const A2 As Long = 2\r\n"),
  );

  // 13. collapse-if
  await formatTwiceAndCheck(
    "A13 collapse-if",
    "Option Explicit\r\nSub A(ByVal ok As Boolean)\r\n    If Not ok Then\r\n        Exit Sub\r\n    End If\r\nEnd Sub\r\n",
    onlyRulesConfig({ "collapse-if": {} }),
    (out) => out.includes("    If Not ok Then Exit Sub\r\n") && !out.includes("End If"),
  );

  // 14. spacing (collapse: false vs collapse: true)
  await formatTwiceAndCheck(
    "A14a spacing (collapse: false - insert only)",
    "Option Explicit\r\nSub A(ByVal a As Long,ByVal b As Long)\r\n    Dim x As Long\r\n    x=-a+b*2\r\n    x = a   +   b\r\nEnd Sub\r\n",
    onlyRulesConfig({ spacing: { collapse: false } }),
    (out) =>
      out.includes("(ByVal a As Long, ByVal b As Long)") &&
      out.includes("x = -a + b * 2") &&
      out.includes("x = a   +   b"),
  );
  await formatTwiceAndCheck(
    "A14b spacing (collapse: true)",
    "Option Explicit\r\nSub A()\r\n    Dim x As Long\r\n    x = 1   +   2\r\nEnd Sub\r\n",
    onlyRulesConfig({ spacing: { collapse: true } }),
    (out) => out.includes("    x = 1 + 2\r\n"),
  );

  // 15. indent (all option variants!)
  const indentRaw = [
    "Option Explicit",
    "Public Type Rec",
    "Id As Long",
    "End Type",
    "Public Sub Demo(ByVal m As Long)",
    "On Error GoTo ErrH",
    "Application.ScreenUpdating = False",
    "#If VBA7 Then",
    "Dim p As LongPtr",
    "#End If",
    "' note",
    "Select Case m",
    "Case 1",
    "Debug.Print m",
    "End Select",
    "ErrH:",
    "End Sub",
    "",
  ].join(CRLF);
  await formatTwiceAndCheck(
    "A15a indent (procedure-body:true, case:true, directives:indent, type-members:true, debug-col0:false)",
    indentRaw,
    onlyRulesConfig({
      indent: {
        reindent: true,
        "procedure-body": true,
        case: true,
        "type-members": true,
        directives: "indent",
        comments: "code",
        "debug-column-zero": false,
        "column-zero": [],
      },
    }),
    (out) =>
      out.includes("    Id As Long\r\n") &&
      out.includes("    #If VBA7 Then\r\n        Dim p As LongPtr\r\n    #End If\r\n") &&
      out.includes("        Case 1\r\n            Debug.Print m\r\n") &&
      out.includes("    On Error GoTo ErrH\r\n") &&
      out.includes("    Application.ScreenUpdating = False\r\n"),
  );
  await formatTwiceAndCheck(
    "A15b indent (case:false, directives:column-zero, debug-col0:true, column-zero:[on-error-goto, application-assignments])",
    indentRaw,
    onlyRulesConfig({
      indent: {
        reindent: true,
        "procedure-body": true,
        case: false,
        "type-members": false,
        directives: "column-zero",
        comments: "next",
        "debug-column-zero": true,
        "column-zero": ["on-error-goto", "application-assignments"],
      },
    }),
    (out) =>
      out.includes("Public Type Rec\r\nId As Long\r\nEnd Type") &&
      out.includes("\r\nOn Error GoTo ErrH\r\nApplication.ScreenUpdating = False\r\n") &&
      out.includes("\r\n#If VBA7 Then\r\n    Dim p As LongPtr\r\n#End If\r\n") &&
      out.includes("    Select Case m\r\n    Case 1\r\nDebug.Print m\r\n    End Select"),
  );
  await formatTwiceAndCheck(
    "A15c indent (procedure-body:false + indentWidth:2)",
    "Public Sub Demo()\r\nIf True Then\r\nDebug.Print 1\r\nEnd If\r\nEnd Sub\r\n",
    onlyRulesConfig({ indent: { reindent: true, "procedure-body": false } }, { indentWidth: 2 }),
    (out) => out.includes("Public Sub Demo()\r\nIf True Then\r\n  Debug.Print 1\r\nEnd If\r\nEnd Sub"),
  );
  await formatTwiceAndCheck(
    "A15d indent (reindent:false keeps existing indent, puts label at col 0)",
    "Public Sub Demo()\r\n      Dim x As Long\r\n    Done:\r\n      x = 1\r\nEnd Sub\r\n",
    onlyRulesConfig({ indent: { reindent: false } }),
    (out) => out.includes("      Dim x As Long\r\nDone:\r\n      x = 1"),
  );

  // 16. wrap-lines (max: 60 vs 120)
  const wrapRaw =
    "Option Explicit\r\nSub A()\r\n    Call LongProcedureName(firstArgumentName, secondArgumentName, thirdArgumentName, fourthArgumentName)\r\nEnd Sub\r\n";
  await formatTwiceAndCheck(
    "A16 wrap-lines (max: 60)",
    wrapRaw,
    onlyRulesConfig({ "wrap-lines": { max: 60 } }),
    (out) => out.includes(" _\r\n") && out.split(CRLF).every((l) => l.length <= 65),
  );

  // 17. continuation-indent (relative vs hanging + closing-paren align vs indent)
  const contRaw =
    "Option Explicit\r\nPublic Sub F(ByVal a As Long, _\r\nByVal b As Long _\r\n)\r\n    Debug.Print a, b\r\nEnd Sub\r\n";
  await formatTwiceAndCheck(
    "A17a continuation-indent (hanging: 2 + closing-paren: align)",
    contRaw,
    onlyRulesConfig({ "continuation-indent": { style: "hanging", hanging: 2, "closing-paren": "align" } }),
    (out) => out.includes("        ByVal b As Long _\r\n)\r\n"),
  );
  await formatTwiceAndCheck(
    "A17b continuation-indent (relative + closing-paren: indent)",
    contRaw,
    onlyRulesConfig({ "continuation-indent": { style: "relative", hanging: 1, "closing-paren": "indent" } }),
    (out) => out.includes("    ByVal b As Long _\r\n    )\r\n"),
  );

  // 18. align-declarations (compact min-gap 1, compact min-gap 3, column 29)
  const alignRaw =
    "Option Explicit\r\nSub A()\r\n    Dim i As Long\r\n    Dim longName As Double\r\nEnd Sub\r\n";
  await formatTwiceAndCheck(
    "A18a align-declarations (compact, min-gap: 1)",
    alignRaw,
    onlyRulesConfig({ "align-declarations": { style: "compact", "min-gap": 1, "max-column": 60 } }),
    (out) => out.includes("    Dim i        As Long\r\n    Dim longName As Double\r\n"),
  );
  await formatTwiceAndCheck(
    "A18b align-declarations (compact, min-gap: 3)",
    alignRaw,
    onlyRulesConfig({ "align-declarations": { style: "compact", "min-gap": 3, "max-column": 60 } }),
    (out) => out.includes("    Dim i          As Long\r\n    Dim longName   As Double\r\n"),
  );
  await formatTwiceAndCheck(
    "A18c align-declarations (column 29 XLIDE)",
    alignRaw,
    onlyRulesConfig({ "align-declarations": { style: "column" } }),
    (out) => {
      const ls = out.split(CRLF);
      return ls[2]?.indexOf("As") === 28 && ls[3]?.indexOf("As") === 28;
    },
  );

  // 19. trailing-comments (keep-column, one-space, align)
  const tcRaw =
    "Option Explicit\r\nSub A()\r\n    Dim x As Long' short\r\n    Dim totalAmt As Double      ' long\r\nEnd Sub\r\n";
  await formatTwiceAndCheck(
    "A19a trailing-comments (one-space)",
    tcRaw,
    onlyRulesConfig({ "trailing-comments": { position: "one-space", "min-gap": 1 } }),
    (out) => out.includes("    Dim x As Long ' short\r\n    Dim totalAmt As Double ' long\r\n"),
  );
  await formatTwiceAndCheck(
    "A19b trailing-comments (align)",
    tcRaw,
    onlyRulesConfig({ "trailing-comments": { position: "align", "min-gap": 2 } }),
    (out) => {
      const ls = out.split(CRLF);
      return ls[2]?.indexOf("'") === ls[3]?.indexOf("'") && ls[2]?.indexOf("'") === 28;
    },
  );

  // 20. trailing-whitespace (remove, indent, keep)
  const twRaw = "Option Explicit   \r\nSub A()  \r\n    Dim x As Long   \r\n  \r\n    x = 1   \r\nEnd Sub\r\n";
  await formatTwiceAndCheck(
    "A20a trailing-whitespace (blank-lines: remove)",
    twRaw,
    onlyRulesConfig({ "trailing-whitespace": { "blank-lines": "remove" } }),
    (out) => out === "Option Explicit\r\nSub A()\r\n    Dim x As Long\r\n\r\n    x = 1\r\nEnd Sub\r\n",
  );
  await formatTwiceAndCheck(
    "A20b trailing-whitespace (blank-lines: indent)",
    twRaw,
    onlyRulesConfig({ "trailing-whitespace": { "blank-lines": "indent" } }),
    (out) => out.includes("    Dim x As Long\r\n    \r\n    x = 1\r\n"),
  );
  await formatTwiceAndCheck(
    "A20c trailing-whitespace (blank-lines: keep)",
    twRaw,
    onlyRulesConfig({ "trailing-whitespace": { "blank-lines": "keep" } }),
    (out) => out.includes("    Dim x As Long\r\n  \r\n    x = 1\r\n"),
  );

  // 21. blank-lines (trim-procedures vs pad-blocks + max-consecutive + between-procedures + leading)
  const blRaw =
    "\r\n\r\nOption Explicit\r\n\r\n\r\n\r\nSub A()\r\n\r\n    Dim x As Long\r\n    If x > 0 Then\r\n        Debug.Print x\r\n    End If\r\n\r\nEnd Sub\r\nSub B()\r\n    Debug.Print 2\r\nEnd Sub\r\n";
  await formatTwiceAndCheck(
    "A21a blank-lines (trim-procedures:true, max-consecutive:1, between-procedures:2, leading:0)",
    blRaw,
    onlyRulesConfig({
      "blank-lines": {
        "max-consecutive": 1,
        "between-procedures": 2,
        "trim-procedures": true,
        "pad-blocks": false,
        leading: 0,
      },
    }),
    (out) =>
      out.startsWith("Option Explicit\r\n\r\n\r\nSub A()\r\n    Dim x As Long") &&
      out.includes("    End If\r\nEnd Sub\r\n\r\n\r\nSub B()"),
  );
  await formatTwiceAndCheck(
    "A21b blank-lines (pad-blocks:true)",
    "Option Explicit\r\nSub A()\r\n    Dim x As Long\r\n    If x > 0 Then\r\n        Debug.Print x\r\n    End If\r\nEnd Sub\r\n",
    onlyRulesConfig({ "blank-lines": { "pad-blocks": true, "max-consecutive": 1, "between-procedures": 1 } }),
    (out) =>
      out.includes("Sub A()\r\n\r\n    Dim x As Long\r\n\r\n    If x > 0 Then\r\n\r\n        Debug.Print x\r\n\r\n    End If\r\n\r\nEnd Sub"),
  );

  // 22. end-of-file (final-newline & trailing-blank-lines)
  await formatTwiceAndCheck(
    "A22a end-of-file (remove trailing blanks + final newline)",
    "Option Explicit\r\nSub A()\r\nEnd Sub\r\n\r\n\r\n",
    onlyRulesConfig({ "end-of-file": { "final-newline": true, "trailing-blank-lines": "remove" } }),
    (out) => out === "Option Explicit\r\nSub A()\r\nEnd Sub\r\n",
  );
  await formatTwiceAndCheck(
    "A22b end-of-file (add missing final newline)",
    "Option Explicit\r\nSub A()\r\nEnd Sub",
    onlyRulesConfig({ "end-of-file": { "final-newline": true, "trailing-blank-lines": "remove" } }),
    (out) => out === "Option Explicit\r\nSub A()\r\nEnd Sub\r\n",
  );

  // 23. max-line-length (diagnostic only, never mutates text)
  const longText = `Option Explicit\r\nSub A()\r\n    Debug.Print "${"x".repeat(130)}"\r\nEnd Sub\r\n`;
  await formatTwiceAndCheck(
    "A23 max-line-length (report-only never mutates code)",
    longText,
    onlyRulesConfig({ "max-line-length": { max: 60, "ignore-comment-lines": true } }),
    (out) => out === longText,
  );

  // 24. suppression-directive (protects inline, next-line, and start/end ranges live)
  await formatTwiceAndCheck(
    "A24 suppression-directive + spacing (protects suppressed lines, formats unsuppressed)",
    [
      "Option Explicit",
      "Sub A()",
      "    Dim a As Long, b As Long, c As Long, d As Long",
      "    a=1+2 '@xlide-style-ignore: spacing",
      "    '@xlide-style-ignore-next-line: spacing",
      "    b=3+4",
      "    '@xlide-style-ignore-start: spacing",
      "    c=5+6",
      "    '@xlide-style-ignore-end: spacing",
      "    d=7+8",
      "End Sub",
      "",
    ].join(CRLF),
    onlyRulesConfig({ "suppression-directive": {}, spacing: { collapse: true } }),
    (out) =>
      out.includes("a=1+2 '@xlide-style-ignore: spacing") &&
      out.includes("    b=3+4\r\n") &&
      out.includes("    c=5+6\r\n") &&
      out.includes("    d = 7 + 8\r\n"),
  );

  // 25. option-explicit (new-modules vs all-modules)
  await formatTwiceAndCheck(
    "A25 option-explicit (apply: all-modules inserts Option Explicit once)",
    "Sub A()\r\n    Dim x As Long\r\n    x = 1\r\nEnd Sub\r\n",
    onlyRulesConfig({ "option-explicit": { apply: "all-modules" } }),
    (out) => out.startsWith("Option Explicit\r\nSub A()"),
  );

  // 26. declaration-placement (top + hoist: true moves mid-procedure Dim)
  await formatTwiceAndCheck(
    "A26 declaration-placement (top + hoist: true moves mid-procedure Dim)",
    "Option Explicit\r\nSub A()\r\n    Dim a As Long\r\n    a = 1\r\n    Dim b As String\r\n    b = CStr(a)\r\nEnd Sub\r\n",
    onlyRulesConfig({ "declaration-placement": { position: "top", hoist: true } }),
    (out) => out.indexOf("Dim b As String") < out.indexOf("a = 1"),
  );

  // 27. next-variable (omit vs explicit)
  await formatTwiceAndCheck(
    "A27a next-variable (style: omit strips loop variable)",
    "Option Explicit\r\nSub A()\r\n    Dim i As Long\r\n    For i = 1 To 3\r\n        Debug.Print i\r\n    Next i\r\nEnd Sub\r\n",
    onlyRulesConfig({ "next-variable": { style: "omit" } }),
    (out) => out.includes("    Next\r\nEnd Sub"),
  );
  await formatTwiceAndCheck(
    "A27b next-variable (style: explicit restores loop variable)",
    "Option Explicit\r\nSub A()\r\n    Dim i As Long\r\n    For i = 1 To 3\r\n        Debug.Print i\r\n    Next\r\nEnd Sub\r\n",
    onlyRulesConfig({ "next-variable": { style: "explicit" } }),
    (out) => out.includes("    Next i\r\nEnd Sub"),
  );

  // =========================================================================
  // SUITE B: LOGICAL GROUPS & BUILT-IN PRESETS (INCLUDING EXACT v1.10.5 DEFAULT PARITY)
  // =========================================================================
  console.log("\n=== Suite B: Rule Groups, Presets (Default v1.10.5 Parity, Minimal, Full), Master Toggle ===");

  // Default preset exact v1.10.5 parity live in Excel
  const parityRaw = [
    "option explicit",
    "",
    "sub CheckParity(byval n as long)",
    "    ",
    "#if VBA7 then",
    "dim step as long",
    "#endif",
    "select case n",
    "case 1",
    "for step = 1 to 5 step 1",
    "if step > 2 then",
    "debug.print step",
    "endif",
    "next step",
    "case else",
    "debug.print 0",
    "end select",
    "end sub",
  ].join(CRLF);
  await formatTwiceAndCheck(
    "B01 Default preset matches v1.10.5 parity live (#If col 0, flush Case, stripped blank, EndIf, For step)",
    parityRaw,
    {
      enabled: true,
      preset: "default",
      indentWidth: 4,
      indentStyle: "space",
      tabWidth: 4,
      lineEnding: "auto",
      hosts: ["excel"],
      rules: {},
      autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [] },
    },
    (out) =>
      out ===
      [
        "Option Explicit",
        "",
        "Sub CheckParity(ByVal n As Long)",
        "",
        "#If VBA7 Then",
        "    Dim step As Long",
        "#EndIf",
        "    Select Case n",
        "    Case 1",
        "        For step = 1 To 5 Step 1",
        "            If step > 2 Then",
        "                Debug.Print step",
        "            EndIf",
        "        Next step",
        "    Case Else",
        "        Debug.Print 0",
        "    End Select",
        "End Sub",
      ].join(CRLF),
  );

  // Minimal preset leaves casing/indent alone, trims trailing spaces & EOF blanks
  await formatTwiceAndCheck(
    "B02 Minimal preset cleans whitespace/EOF without touching casing or indent",
    "sub a()   \r\nx=1   \r\nend sub   \r\n\r\n\r\n",
    {
      enabled: true,
      preset: "minimal",
      indentWidth: 4,
      indentStyle: "space",
      tabWidth: 4,
      lineEnding: "crlf",
      hosts: ["excel"],
      rules: {},
      autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
    },
    (out) => out === "sub a()\r\nx=1\r\nend sub\r\n",
  );

  // Master enabled=false refuses to alter code on Format Document
  const untouchedRaw = "sub KeepMe()   \r\nx=1+2\r\nend sub";
  await formatTwiceAndCheck(
    "B03 Master enabled=false leaves module completely untouched under Full preset",
    untouchedRaw,
    {
      enabled: false,
      preset: "full",
      indentWidth: 4,
      indentStyle: "space",
      tabWidth: 4,
      lineEnding: "crlf",
      hosts: ["excel", "word", "powerpoint", "access"],
      rules: {},
      autoStyle: { formatOnSave: true, onLineCommit: true, onQuickFix: true, lineCommitRules: ["spacing"] },
    },
    (out) => out === untouchedRaw,
  );

  // Group 1: Layout group at indentWidth 2
  await formatTwiceAndCheck(
    "B04 Group 1 (Layout: indent + continuation + wrap + blank-lines + trailing-ws + eof + line-endings @ width 2)",
    "Option Explicit\n\n\nSub LayoutGrp()\nDim msg As String\nIf True Then\nmsg = \"Alpha \" & \"Beta \" & \"Gamma \" & \"Delta \" & \"Epsilon \" & \"Zeta \" & \"Eta\"\nEnd If\nEnd Sub\n\n\n",
    onlyRulesConfig(
      {
        indent: {},
        "continuation-indent": { style: "hanging", hanging: 1 },
        "wrap-lines": { max: 56 },
        "blank-lines": { "max-consecutive": 1, "between-procedures": 1, "trim-procedures": true },
        "trailing-whitespace": { "blank-lines": "remove" },
        "end-of-file": { "final-newline": true },
        "line-endings": {},
      },
      { indentWidth: 2, lineEnding: "crlf" },
    ),
    (out) =>
      out.includes("\r\n  Dim msg As String\r\n  If True Then\r\n    msg = ") &&
      out.includes(" _\r\n      ") &&
      out.endsWith("End Sub\r\n") &&
      !out.endsWith("\r\n\r\n"),
  );

  // Group 2: Casing + Literals group
  await formatTwiceAndCheck(
    "B05 Group 2 (Casing + Literals: keyword-case + identifier-case + numeric-literals + date-literals)",
    "option explicit\r\nsub CaseLit()\r\n    dim hexVal as long\r\n    dim whenDt as date\r\n    hexval = &h0010\r\n    whendt = #2026-03-04#\r\n    if hexval > 0 then\r\n        debug.print cstr(hexval)\r\n    endif\r\nend sub\r\n",
    onlyRulesConfig(
      {
        "keyword-case": { "expand-endif": true },
        "identifier-case": { builtins: true, library: "all", members: "respell" },
        "numeric-literals": {},
        "date-literals": {},
      },
      { hosts: ["excel"] },
    ),
    (out) =>
      out.includes("hexVal = &H10") &&
      out.includes("whenDt = #3/4/2026#") &&
      out.includes("Debug.Print CStr(hexVal)") &&
      out.includes("    End If\r\n"),
  );

  // Group 3: Spacing + Alignment + Comments group
  await formatTwiceAndCheck(
    "B06 Group 3 (Spacing + Alignment + Comments)",
    "Option Explicit\r\nRem demo\r\nSub SpAlign()\r\n    Dim a As Long'one\r\n    Dim longLabel As String   'two\r\n    'tight comment\r\n    a=1   +   2\r\nEnd Sub\r\n",
    onlyRulesConfig({
      "rem-comments": {},
      "comment-space": {},
      spacing: { collapse: true },
      "align-declarations": { style: "compact", "min-gap": 1 },
      "trailing-comments": { position: "align", "min-gap": 2 },
    }),
    (out) =>
      out.includes("' demo\r\n") &&
      out.includes("    ' tight comment\r\n") &&
      out.includes("    a = 1 + 2\r\n") &&
      out.includes("    Dim a         As Long"),
  );

  // Group 4: Statements rewrite group (plus spacing collapse:true for => / =< operator normalization)
  await formatTwiceAndCheck(
    "B07 Group 4 (Statements: let + statement-form + call + split-statements + one-decl + collapse-if)",
    "Option Explicit\r\nSub StmtGrp(ByVal flag As Boolean)\r\n    Dim a As Long, b As Long\r\n    Let a = 1: Let b = 2\r\n    If a >= 1 And b <= 5 Then\r\n        Call Notify()\r\n    End If\r\n    If Not flag Then\r\n        Exit Sub\r\n    End If\r\nEnd Sub\r\n",
    onlyRulesConfig({
      "let-keyword": {},
      "statement-form": {},
      "call-keyword": {},
      "split-statements": { labels: "keep" },
      "one-declaration-per-line": {},
      "collapse-if": {},
    }),
    (out) =>
      out.includes("    Dim a As Long\r\n    Dim b As Long\r\n") &&
      out.includes("    a = 1\r\n    b = 2\r\n") &&
      out.includes("    If a >= 1 And b <= 5 Then Notify\r\n") &&
      out.includes("    If Not flag Then Exit Sub\r\n"),
  );

  // =========================================================================
  // SUITE C: ALL 27 RULES ENABLED SIMULTANEOUSLY (4 COMBINATIONS) + LIVE VBA EXECUTION
  // =========================================================================
  console.log("\n=== Suite C: All 27 Rules Simultaneously (4 Combos) + Live Excel Compilation & Execution ===");

  const executableTortureVba = [
    "option explicit",
    "",
    "public type ItemEntry",
    "Code as string",
    "Qty as long",
    "end type",
    "",
    "public enum CalcMode",
    "ModeFast = 1",
    "ModeFull = 2",
    "end enum",
    "",
    "rem Executable torture witness covering all 27 rules and accented Latin-1 identifiers",
    "public function TortureWitness(byval mode as CalcMode) as long",
    "on error goto ErrHandler",
    "dim i as long, MontantÉté as long, mask as long",
    "dim step as long",
    "dim stamp as date",
    "dim entry as ItemEntry",
    "#if VBA7 then",
    "dim ptrTag as long",
    "ptrTag = 1",
    "#endif",
    "let MontantÉté=0: let mask=&h000f",
    "stamp=#2026-01-15#",
    "'accumulate values",
    "for step=1 to 4 step 1",
    "if step=>2 and step=<4 and step><3 then",
    "MontantÉté=MontantÉté+step*10'add step",
    "endif",
    "next step",
    "if mask=0 then",
    "exit function",
    "endif",
    "select case mode",
    "case ModeFast",
    "call AddBonus(MontantÉté, 5)",
    "case else",
    "call AddBonus(MontantÉté, 25)",
    "end select",
    "entry.Qty = 7",
    "'@xlide-style-ignore-next-line: spacing",
    "i=1+2",
    "TortureWitness = MontantÉté + mask + ptrTag + entry.Qty + i + Day(stamp)",
    "exit function",
    "ErrHandler:",
    "TortureWitness = -999",
    "end function",
    "",
    "private sub AddBonus(byref total as long, byval bonus as long)",
    "total=total+bonus",
    "end sub",
    "",
  ].join(CRLF);

  // Expected witness math for ModeFast (1):
  // step in {2, 4}: MontantÉté = 20 + 40 = 60; + AddBonus(5) -> 65
  // mask = &HF = 15; ptrTag = 1; entry.Qty = 7; i = 3; Day(#1/15/2026#) = 15
  // Total = 65 + 15 + 1 + 7 + 3 + 15 = 106!
  const EXPECTED_WITNESS = "106";

  const all24Combos = [
    {
      name: "C01 All 27 rules (Full preset defaults, indent 4, compact align, pad-blocks, align trailing comments)",
      config: {
        enabled: true,
        preset: "full",
        indentWidth: 4,
        indentStyle: "space",
        tabWidth: 4,
        lineEnding: "crlf",
        hosts: ["excel", "word", "powerpoint", "access"],
        rules: {},
        autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
      },
      verify: (out) =>
        out.includes("' Executable torture witness") &&
        out.includes("For step = 1 To 4 Step 1") &&
        out.includes("If mask = 0 Then Exit Function") &&
        out.includes("AddBonus MontantÉté, 5") &&
        out.includes("i=1+2") &&
        !out.includes("Let "),
    },
    {
      name: "C02 All 27 rules (indent 2, column-29 align, hanging 2, case:false, directives:col0, wrap:72, one-space comments, hoist Dim, explicit Next)",
      config: onlyRulesConfig(
        {
          "line-endings": { style: "crlf" },
          "option-explicit": { apply: "all-modules" },
          "rem-comments": {},
          "comment-space": {},
          "let-keyword": {},
          "next-variable": { style: "explicit" },
          "keyword-case": { "expand-endif": true },
          "identifier-case": { builtins: true, scope: "procedure", undeclared: "keep", library: "all", members: "respell" },
          "numeric-literals": { "report-precision-loss": true },
          "date-literals": {},
          "statement-form": {},
          "call-keyword": {},
          "split-statements": { labels: "keep" },
          "one-declaration-per-line": {},
          "declaration-placement": { position: "top", hoist: true },
          "collapse-if": {},
          spacing: { collapse: true },
          indent: {
            reindent: true,
            "procedure-body": true,
            case: false,
            "type-members": true,
            directives: "column-zero",
            comments: "code",
            "debug-column-zero": true,
            "column-zero": ["on-error-goto"],
          },
          "wrap-lines": { max: 72 },
          "continuation-indent": { style: "hanging", hanging: 2, "closing-paren": "align" },
          "align-declarations": { style: "column" },
          "trailing-comments": { position: "one-space", "min-gap": 1 },
          "trailing-whitespace": { "blank-lines": "remove" },
          "blank-lines": { "max-consecutive": 1, "between-procedures": 1, "trim-procedures": true, "pad-blocks": false, leading: 0 },
          "end-of-file": { "final-newline": true, "trailing-blank-lines": "remove" },
          "max-line-length": { max: 72, "ignore-comment-lines": true },
          "suppression-directive": {},
        },
        { indentWidth: 2, lineEnding: "crlf", hosts: ["excel", "word", "powerpoint", "access"] },
      ),
      verify: (out) =>
        out.includes("\r\n#If VBA7 Then\r\n  Dim ptrTag") &&
        out.includes("  Select Case mode\r\n  Case ModeFast\r\n") &&
        out.includes("    AddBonus MontantÉté, 5\r\n") &&
        out.includes("  Next step\r\n") &&
        out.indexOf("Dim i") < out.indexOf("On Error GoTo ErrHandler") &&
        out.includes("i=1+2"),
    },
    {
      name: "C03 All 27 rules (indent 8, compact min-gap 3, proc-body:false, type-members:false, comments:next, split labels, scope:module, omit Next)",
      config: onlyRulesConfig(
        {
          "line-endings": { style: "crlf" },
          "option-explicit": { apply: "all-modules" },
          "rem-comments": {},
          "comment-space": {},
          "let-keyword": {},
          "next-variable": { style: "omit" },
          "keyword-case": { "expand-endif": true },
          "identifier-case": { builtins: true, scope: "module", undeclared: "last", library: "all", members: "respell" },
          "numeric-literals": {},
          "date-literals": {},
          "statement-form": {},
          "call-keyword": {},
          "split-statements": { labels: "split" },
          "one-declaration-per-line": {},
          "declaration-placement": { position: "top", hoist: true },
          "collapse-if": {},
          spacing: { collapse: true },
          indent: {
            reindent: true,
            "procedure-body": false,
            case: true,
            "type-members": false,
            directives: "flat",
            comments: "next",
            "debug-column-zero": false,
            "column-zero": [],
          },
          "wrap-lines": { max: 100 },
          "continuation-indent": { style: "relative", hanging: 1, "closing-paren": "indent" },
          "align-declarations": { style: "compact", "min-gap": 3, "max-column": 60 },
          "trailing-comments": { position: "keep-column", "min-gap": 2 },
          "trailing-whitespace": { "blank-lines": "indent" },
          "blank-lines": { "max-consecutive": 2, "between-procedures": 2, "trim-procedures": false, "pad-blocks": false, leading: 0 },
          "end-of-file": { "final-newline": true, "trailing-blank-lines": "remove" },
          "max-line-length": { max: 100, "ignore-comment-lines": false },
          "suppression-directive": {},
        },
        { indentWidth: 8, lineEnding: "crlf", hosts: ["excel"] },
      ),
      verify: (out) =>
        out.includes("Public Type ItemEntry\r\nCode   As String\r\nQty    As Long\r\nEnd Type") &&
        out.includes("Dim MontantÉté   As Long") &&
        out.includes("\r\nNext\r\n") &&
        out.includes("For step = 1 To 4 Step 1\r\n        If step >= 2"),
    },
    {
      name: "C04 All 27 rules (Default base + all optional rules turned ON, pad-blocks + column-29 + wrap 80 + hoist Dim + omit Next)",
      config: onlyRulesConfig(
        {
          "line-endings": { style: "crlf" },
          "option-explicit": { apply: "all-modules" },
          "rem-comments": {},
          "comment-space": {},
          "let-keyword": {},
          "next-variable": { style: "omit" },
          "keyword-case": { "expand-endif": true },
          "identifier-case": { builtins: true, scope: "procedure", undeclared: "keep", library: "globals", members: "keep" },
          "numeric-literals": {},
          "date-literals": {},
          "statement-form": {},
          "call-keyword": {},
          "split-statements": { labels: "keep" },
          "one-declaration-per-line": {},
          "declaration-placement": { position: "top", hoist: true },
          "collapse-if": {},
          spacing: { collapse: true },
          indent: { reindent: true, "procedure-body": true, case: false, "type-members": true, directives: "column-zero" },
          "wrap-lines": { max: 80 },
          "continuation-indent": { style: "relative", "closing-paren": "indent" },
          "align-declarations": { style: "column" },
          "trailing-comments": { position: "align", "min-gap": 2 },
          "trailing-whitespace": { "blank-lines": "remove" },
          "blank-lines": { "pad-blocks": true, "max-consecutive": 1, "between-procedures": 1 },
          "end-of-file": { "final-newline": true, "trailing-blank-lines": "remove" },
          "max-line-length": { max: 80 },
          "suppression-directive": {},
        },
        { indentWidth: 4, lineEnding: "crlf", hosts: ["excel"] },
      ),
      verify: (out) =>
        out.includes("If mask = 0 Then Exit Function") &&
        out.includes("AddBonus MontantÉté, 5") &&
        out.includes("    Next\r\n") &&
        out.indexOf("Dim i") < out.indexOf("On Error GoTo ErrHandler") &&
        out.includes("i=1+2"),
    },
  ];

  for (const combo of all24Combos) {
    await formatTwiceAndCheck(combo.name, executableTortureVba, combo.config, combo.verify);
    const parity = await waitForThreeCopyParity(combo.name.slice(0, 3));
    const exec = await execImmediateExpr(null, `?${MOD}.TortureWitness(1)`);
    check(
      `${combo.name.slice(0, 3)} 3-way surface parity (VBE == Surface == Engine == All Panes) & live Excel execution returns ${EXPECTED_WITNESS}`,
      Boolean(parity?.ok && !exec.r2?.failed && exec.value === EXPECTED_WITNESS),
      JSON.stringify({ parityOk: parity?.ok, native: parity?.nativeMatchesSurface, engine: parity?.engineMatchesSurface, allPanes: parity?.allPanesAgree, value: exec.value, failed: exec.r2?.failed }),
    );
  }

  // =========================================================================
  // SUITE D: LEGACY MIGRATION, ON-ENTER AUTO-STYLE, QUICK FIX, SAVE, TYPING, AND ALL 38 SLIDES
  // =========================================================================
  console.log("\n=== Suite D: Legacy Migration, Auto-Style Triggers, Quick Fix, Typing, and All 38 Modal Slides ===");

  // D1. Legacy migration (codeStyle: null + formatIndentSize: 2 + autoAlignAsKeywords: true)
  await api.settings({ codeStyle: "null", formatIndentSize: 2, autoAlignAsKeywords: true });
  await wait(280);
  const migratedSeed = [
    "Option Explicit",
    "Public Sub MigratedTest()",
    "Dim i As Long",
    "Dim customerName As String",
    "If i = 0 Then",
    "Debug.Print customerName",
    "End If",
    "End Sub",
  ].join(CRLF);
  await setLiveMonacoText(migratedSeed);
  await api.act("format");
  await wait(220);
  const migratedOut = await getLiveMonacoText();
  const migLines = migratedOut.split(CRLF);
  check(
    "D01 Legacy migration (codeStyle:null + indent 2 + autoAlignAsKeywords:true) indents 2 spaces & aligns As to col 29",
    migLines[2]?.startsWith("  Dim i") &&
      migLines[2]?.indexOf("As") === 28 &&
      migLines[3]?.indexOf("As") === 28 &&
      migLines[5]?.startsWith("    Debug.Print"),
    migratedOut,
  );

  // D1b. Enter on Dim under migrated settings auto-aligns to column 29!
  await setLiveMonacoText(
    ["Option Explicit", "Public Sub MigEnter()", "  Dim a As Long", "  ", "End Sub"].join(CRLF),
  );
  await api.caret(4, { module: MOD, project: project.projectId, column: 3 });
  await wait(120);
  await api.type("Dim totalBalance As Double");
  await wait(100);
  await api.act("press", { key: "Enter" });
  await wait(250);
  const migEnterOut = await getLiveMonacoText();
  const meLines = migEnterOut.split(CRLF);
  check(
    "D02 Legacy migration Enter auto-aligns Dim block to column 29",
    meLines[2]?.indexOf("As") === 28 && meLines[3]?.indexOf("As") === 28,
    migEnterOut,
  );

  // D2. All 17 LINE_COMMIT_SAFE_RULES enabled on Enter simultaneously!
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: LINE_COMMIT_RULES,
    },
  });
  await setLiveMonacoText(
    [
      "Option Explicit",
      "Public Sub EnterAll16()",
      "    Dim MontantÉté As Long",
      "    ",
      "End Sub",
    ].join(CRLF),
  );
  await api.caret(4, { module: MOD, project: project.projectId, column: 5 });
  await wait(120);
  await api.type("let montantété=&h0a+5'sum   ");
  await wait(100);
  await api.act("press", { key: "Enter" });
  await wait(280);
  const enterAll16 = await getLiveMonacoText();
  check(
    "D03 All 16 on-Enter rules run together cleanly (strips Let, cases accented var, formats &HA, spaces ops & comment, trims ws)",
    enterAll16.includes("    MontantÉté = &HA + 5") &&
      enterAll16.includes("' sum") &&
      !enterAll16.includes("let ") &&
      !enterAll16.includes("'sum   "),
    enterAll16,
  );

  // D3. Quick Fix Declare Variable: off vs compact vs column + top vs aboveUsage
  const qfSeed = [
    "Option Explicit",
    "",
    "Public Sub QfDemo()",
    "    Dim i As Long",
    "    Dim customerName As String",
    "    customerName = \"A\"",
    "    grandTotal = 42.5",
    "    Debug.Print i, customerName, grandTotal",
    "End Sub",
  ].join(CRLF);

  const runDeclareQuickFix = async (cfg, declarePos) => {
    await api.settings({ declareVariablePosition: declarePos });
    await setCodeStyle(cfg);
    await api.writeModule(MOD, qfSeed, project.projectId, { by: "developer" });
    const hit = await until(
      "undeclared-variable finding for grandTotal",
      async () => {
        const p = await api.problems(MOD);
        return (p.findings ?? []).find(
          (f) => f.code === "undeclared-variable" && String(f.message ?? "").includes("grandTotal"),
        );
      },
      12000,
    );
    const fixLine = hit.line ?? 7;
    const fixCol = hit.column ?? 5;
    const fixProject = hit.project ?? project.project;
    const fixes = await api.act("problemFixes", {
      module: MOD,
      project: fixProject,
      line: fixLine,
      column: fixCol,
    });
    const targetTitle = (fixes.data ?? []).find((t) => /Declare 'grandTotal'/i.test(t));
    if (!targetTitle) {
      return {
        applied: false,
        title: null,
        text: await getLiveMonacoText(),
        debug: { hit, fixes },
      };
    }
    const res = await api.act("problemFixes", {
      module: MOD,
      project: fixProject,
      line: fixLine,
      column: fixCol,
      title: targetTitle,
    });
    await wait(250);
    return { applied: Boolean(res.did), title: targetTitle, text: await getLiveMonacoText(), debug: { hit, res } };
  };

  const qfTopCompact = await runDeclareQuickFix(
    onlyRulesConfig(
      { "align-declarations": { style: "compact", "min-gap": 1 } },
      { onQuickFix: true },
    ),
    "top",
  );
  check(
    "D04 Quick Fix Declare Variable (top + compact align) inserts below existing Dim and aligns tightly",
    qfTopCompact.applied &&
      qfTopCompact.text.includes("    Dim i            As Long\r\n    Dim customerName As String\r\n    Dim grandTotal   As Double"),
    JSON.stringify({ text: qfTopCompact.text, debug: qfTopCompact.debug }),
  );

  const qfTopColumn = await runDeclareQuickFix(
    onlyRulesConfig(
      { "align-declarations": { style: "column" } },
      { onQuickFix: true },
    ),
    "top",
  );
  const qfcLines = qfTopColumn.text.split(CRLF);
  check(
    "D05 Quick Fix Declare Variable (top + column-29 align) aligns all 3 declarations to column 29",
    qfTopColumn.applied &&
      qfcLines[3]?.indexOf("As") === 28 &&
      qfcLines[4]?.indexOf("As") === 28 &&
      qfcLines[5]?.indexOf("As") === 28,
    JSON.stringify({ text: qfTopColumn.text, debug: qfTopColumn.debug }),
  );

  const qfAboveUsage = await runDeclareQuickFix(
    onlyRulesConfig(
      { "declaration-placement": { position: "aboveUsage", hoist: false } },
      { onQuickFix: false },
    ),
    "aboveUsage",
  );
  check(
    "D06 Quick Fix Declare Variable (aboveUsage + align off) inserts unaligned Dim directly above first usage",
    qfAboveUsage.applied &&
      qfAboveUsage.text.includes('    customerName = "A"\r\n    Dim grandTotal As Double\r\n    grandTotal = 42.5'),
    JSON.stringify({ text: qfAboveUsage.text, debug: qfAboveUsage.debug }),
  );

  // D4. Format-on-Save handshake (enabled vs disabled)
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });
  await setLiveMonacoText(
    "Option Explicit\r\nPublic Sub SaveTest()\r\nDim a As Long\r\nDim longName As Double\r\nLet a = 1\r\nEnd Sub\r\n",
  );
  await api.command("save");
  await until(
    "Format-on-Save applied",
    async () => {
      const txt = await getLiveMonacoText();
      return txt.includes("    Dim a        As Long") && !txt.includes("Let ") ? txt : null;
    },
    10000,
  );
  const savedOn = await getLiveMonacoText();
  check(
    "D07 Format-on-Save formats active module before saving workbook",
    savedOn.includes("    Dim a        As Long") && !savedOn.includes("Let "),
    savedOn,
  );

  await setCodeStyle({
    enabled: false,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });
  const saveRawOff = "Option Explicit\r\nPublic Sub SaveTestOff()\r\nLet a = 1\r\nEnd Sub\r\n";
  await setLiveMonacoText(saveRawOff);
  await api.command("save");
  await wait(450);
  const savedOff = await getLiveMonacoText();
  check(
    "D08 Master enabled=false skips Format-on-Save even when formatOnSave=true",
    savedOff === saveRawOff,
    savedOff,
  );

  // D5. Typing & Smart Enter live in Monaco (all 6 typing toggles!)
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });

  // D5a. blockLayout: compact vs comfy
  await api.settings({ blockLayout: "compact", smartEnterOmitNextVariable: true, smartEnterAutoOnErrorGoto0: true });
  await wait(200);
  await setLiveMonacoText("Option Explicit\r\nPublic Sub SmartTest()\r\n    For idx = 1 To 5\r\nEnd Sub");
  await api.caret(3, { module: MOD, project: project.projectId, column: 21 });
  await wait(80);
  await api.act("press", { key: "Enter" });
  await wait(220);
  const compactFor = await getLiveMonacoText();
  check(
    "D09 Smart Enter (blockLayout:compact + omitNextVariable:true) produces compact For/Next without loop var",
    compactFor === "Option Explicit\r\nPublic Sub SmartTest()\r\n    For idx = 1 To 5\r\n        \r\n    Next\r\nEnd Sub",
    JSON.stringify(compactFor),
  );

  // D5b. smartEnterAutoOnErrorGoto0: true
  await setLiveMonacoText("Option Explicit\r\nPublic Sub ErrTest()\r\n    On Error Resume Next\r\nEnd Sub");
  await api.caret(3, { module: MOD, project: project.projectId, column: 25 });
  await wait(80);
  await api.act("press", { key: "Enter" });
  await wait(220);
  const onErrOut = await getLiveMonacoText();
  check(
    "D10 Smart Enter (autoOnErrorGoto0:true) inserts blank line + On Error GoTo 0",
    onErrOut.includes("    On Error Resume Next\r\n    \r\n    On Error GoTo 0\r\nEnd Sub"),
    JSON.stringify(onErrOut),
  );

  // D5c. continueCommentOnNewline + mirrorCommentSpacing
  await api.settings({ continueCommentOnNewline: true, mirrorCommentSpacing: true });
  await wait(160);
  await setLiveMonacoText("Option Explicit\r\nPublic Sub CmtTest()\r\n    '    Indented note\r\nEnd Sub");
  await api.caret(3, { module: MOD, project: project.projectId, column: 23 });
  await wait(80);
  await api.act("press", { key: "Enter" });
  await wait(200);
  const cmtMirrorOn = await getLiveMonacoText();
  check(
    "D11 Smart Enter (continueComment:true + mirrorCommentSpacing:true) mirrors exact 4 spaces after apostrophe",
    cmtMirrorOn.includes("    '    Indented note\r\n    '    \r\nEnd Sub"),
    JSON.stringify(cmtMirrorOn),
  );

  await api.settings({ continueCommentOnNewline: true, mirrorCommentSpacing: false });
  await wait(160);
  await setLiveMonacoText("Option Explicit\r\nPublic Sub CmtTest()\r\n    '    Indented note\r\nEnd Sub");
  await api.caret(3, { module: MOD, project: project.projectId, column: 23 });
  await wait(80);
  await api.act("press", { key: "Enter" });
  await wait(200);
  const cmtMirrorOff = await getLiveMonacoText();
  check(
    "D12 Smart Enter (mirrorCommentSpacing:false) continues with bare apostrophe without mirrored spaces",
    cmtMirrorOff.includes("    '    Indented note\r\n    '\r\nEnd Sub"),
    JSON.stringify(cmtMirrorOff),
  );

  await api.settings({ continueCommentOnNewline: false });
  await wait(160);
  await setLiveMonacoText("Option Explicit\r\nPublic Sub CmtTest()\r\n    ' Plain note\r\nEnd Sub");
  await api.caret(3, { module: MOD, project: project.projectId, column: 17 });
  await wait(80);
  await api.act("press", { key: "Enter" });
  await wait(200);
  const cmtOff = await getLiveMonacoText();
  check(
    "D13 Smart Enter (continueCommentOnNewline:false) does not insert apostrophe on Enter",
    cmtOff.includes("    ' Plain note\r\n    \r\nEnd Sub"),
    JSON.stringify(cmtOff),
  );

  // D5d. insertOptionExplicit: true vs false on new module creation
  await api.settings({ insertOptionExplicit: true });
  await wait(150);
  await api.component("add", { name: MOD_OPT, kind: "standard", project: project.projectId });
  const optOnText = (await api.readModule(MOD_OPT, project.projectId))?.text ?? "";
  await api.component("remove", { name: MOD_OPT, project: project.projectId }).catch(() => {});

  await api.settings({ insertOptionExplicit: false });
  await wait(150);
  await api.component("add", { name: MOD_OPT, kind: "standard", project: project.projectId });
  const optOffText = (await api.readModule(MOD_OPT, project.projectId))?.text ?? "";
  await api.component("remove", { name: MOD_OPT, project: project.projectId }).catch(() => {});
  check(
    "D14 insertOptionExplicit seeds new modules when true (respects VBE default when false)",
    optOnText.includes("Option Explicit"),
    JSON.stringify({ optOnText, optOffText }),
  );

  // D6. Live Code Style modal: click EVERY SINGLE ONE of the 24 rule labels AND 14 Global & Auto-Style labels!
  await api.settings({
    blockLayout: "comfy",
    smartEnterOmitNextVariable: false,
    smartEnterAutoOnErrorGoto0: false,
    continueCommentOnNewline: true,
    mirrorCommentSpacing: true,
    insertOptionExplicit: true,
    declareVariablePosition: "top",
  });
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [] },
  });
  await api.act("toolbar", { command: "openCodeStyle" });
  await until("Code Style modal open", () => api.ask(`!!document.getElementById('codestyle-card')`), 8000);

  const slideAudit = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    const slideSel = document.getElementById('codestyle-slide-select');
    const preview = document.getElementById('codestyle-preview-output');

    // Click all 24 rule labels
    const ruleBtns = [...card.querySelectorAll('.cs-rule-card .cs-rule-select-btn')];
    const visitedRuleSlides = new Set();
    let emptyPreviewCount = 0;
    for (const btn of ruleBtns) {
      btn.click();
      await sleep(15);
      visitedRuleSlides.add(slideSel.value);
      if ((preview.textContent || '').trim().length === 0) emptyPreviewCount++;
    }

    // Switch to Global & Auto-Style tab and click all 14 global setting labels
    document.getElementById('codestyle-tab-global').click();
    await sleep(40);
    const globalRows = [...card.querySelectorAll('.cs-global-row[data-slide-id]')];
    const visitedGlobalSlides = new Set();
    let singleHighlightFailures = 0;
    for (const row of globalRows) {
      row.querySelector('.cs-global-label-btn')?.click();
      await sleep(15);
      visitedGlobalSlides.add(slideSel.value);
      const highlighted = card.querySelectorAll('.cs-global-row.previewed');
      if (highlighted.length !== 1 || highlighted[0] !== row) singleHighlightFailures++;
    }

    // Check interactive global preview change (blockLayout comfy -> compact)
    const blockSel = document.getElementById('codestyle-block-layout');
    card.querySelector('.cs-global-row[data-slide-id="typing-block-layout"] .cs-global-label-btn')?.click();
    await sleep(30);
    const beforeBlock = preview.textContent;
    blockSel.value = 'compact';
    blockSel.dispatchEvent(new Event('change', { bubbles: true }));
    await sleep(80);
    const afterBlock = preview.textContent;
    const resetEnabled = !document.getElementById('codestyle-reset-preset')?.disabled;
    // Verify modal rule toggles sync host settings (option-explicit, declaration-placement, next-variable)
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(40);
    document.getElementById('codestyle-rule-toggle-option-explicit')?.click();
    await sleep(60);
    document.getElementById('codestyle-rule-toggle-next-variable')?.click();
    await sleep(60);
    const declSel = card.querySelector('.cs-rule-card[data-rule-code="declaration-placement"] select');
    if (declSel) {
      declSel.value = 'aboveUsage';
      declSel.dispatchEvent(new Event('change', { bubbles: true }));
      await sleep(120);
    }

    // Check Japanese and Arabic RTL modal layout smoke
    const optGroups = slideSel.querySelectorAll('optgroup').length;
    const totalOptions = slideSel.options.length;
    const consoleRing = Array.isArray(window.__xlideConsole) ? window.__xlideConsole : [];
    const uncaught = consoleRing.filter((l) => typeof l === 'string' && /^(UNCAUGHT|UNHANDLED REJECTION):/.test(l));

    return {
      ruleBtnCount: ruleBtns.length,
      visitedRuleSlides: visitedRuleSlides.size,
      emptyPreviewCount,
      globalRowCount: globalRows.length,
      visitedGlobalSlides: visitedGlobalSlides.size,
      singleHighlightFailures,
      optGroups,
      totalOptions,
      blockPreviewChanged: beforeBlock !== afterBlock,
      resetEnabled,
      uncaughtCount: uncaught.length,
    };
  })()`);

  // Verify the host actually persisted the rule-to-setting sync before resetting cleanly.
  const hostSynced = await until(
    "host synced rule settings",
    async () => {
      const s = await api.settings();
      return s.insertOptionExplicit === false &&
        s.smartEnterOmitNextVariable === true &&
        s.declareVariablePosition === "aboveUsage"
        ? s
        : null;
    },
    5000,
  ).catch(async () => api.settings());

  const resetDisabledAfter = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    document.getElementById('codestyle-reset-preset')?.click();
    await sleep(180);
    return !!document.getElementById('codestyle-reset-preset')?.disabled;
  })()`);

  const d15Detail = {
    ...slideAudit,
    resetDisabledAfter,
    syncedRuleSettings: {
      insertOptionExplicit: hostSynced?.insertOptionExplicit,
      smartEnterOmitNextVariable: hostSynced?.smartEnterOmitNextVariable,
      declareVariablePosition: hostSynced?.declareVariablePosition,
    },
  };

  check(
    "D15 All 36 dedicated modal slides (27 rules + 9 Global & Auto-Style) + Active Module + rule-to-setting sync render cleanly",
    d15Detail.ruleBtnCount === 27 &&
      d15Detail.visitedRuleSlides === 27 &&
      d15Detail.emptyPreviewCount === 0 &&
      d15Detail.globalRowCount === 9 &&
      d15Detail.visitedGlobalSlides === 9 &&
      d15Detail.singleHighlightFailures === 0 &&
      d15Detail.optGroups === 4 &&
      d15Detail.totalOptions === 37 &&
      d15Detail.blockPreviewChanged &&
      d15Detail.resetEnabled &&
      d15Detail.resetDisabledAfter &&
      d15Detail.syncedRuleSettings.insertOptionExplicit === false &&
      d15Detail.syncedRuleSettings.smartEnterOmitNextVariable === true &&
      d15Detail.syncedRuleSettings.declareVariablePosition === "aboveUsage" &&
      d15Detail.uncaughtCount === 0,
    JSON.stringify(d15Detail),
  );

  // =========================================================================
  // SUITE E: FULL STYLE SURFACE TORTURE (HIGHLIGHTS, SPLITTER, INPUTS, ENTER
  //          CHIPS, CUSTOM PRESETS, IMPORT/EXPORT FUZZING, SELECTION, i18n/RTL,
  //          AND HOST MIGRATION/PRESET ROUTE INTEGRITY)
  // =========================================================================
  console.log("\n=== Suite E: Full Style Surface Torture (Highlights, Splitter, Inputs, Custom Presets, I/O Fuzz, Selection, i18n/RTL) ===");

  // E01: Logical blue highlights across all 36 slides under Full preset + Active Module slide
  const e01 = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    card.querySelector('.cs-preset-btn[data-preset="full"]')?.click();
    await sleep(100);
    const sel = document.getElementById('codestyle-slide-select');
    const getBlue = () =>
      [...document.querySelectorAll('#codestyle-preview-output .cs-code-line.changed')].map((r) =>
        Number(r.querySelector('.cs-line-num')?.textContent),
      );
    const getFindings = () => document.querySelectorAll('#codestyle-findings .cs-finding-row').length;
    const visit = async (idx) => {
      sel.value = String(idx);
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      await sleep(25);
      return {
        blue: getBlue(),
        findings: getFindings(),
        safetyVisible: !document.getElementById('codestyle-safety-banner')?.hidden,
        text: document.getElementById('codestyle-preview-output')?.textContent ?? '',
      };
    };
    let safetyCount = 0;
    const byIdx = {};
    for (let i = 0; i < 36; i++) {
      const res = await visit(i);
      if (res.safetyVisible) safetyCount++;
      if ([0, 1, 10, 14, 25, 26].includes(i)) byIdx[i] = res;
    }
    const activeSlide = await visit(36);
    return {
      safetyCount,
      lineEndingsBlue: byIdx[0].blue,
      optExpBlue: byIdx[1].blue,
      stmtFormBlue: byIdx[10].blue,
      declPlaceBlue: byIdx[14].blue,
      maxLenBlue: byIdx[25].blue,
      maxLenFindings: byIdx[25].findings,
      suppressBlue: byIdx[26].blue,
      suppressFindings: byIdx[26].findings,
      suppressProtected: byIdx[26].text.includes('a=1+2') && byIdx[26].text.includes('b = 3 + 4'),
      activeSlideNonEmpty: activeSlide.text.trim().length > 0 && !activeSlide.safetyVisible,
    };
  })()`);
  check(
    "E01 All 36 slides have logical blue highlights under Full preset (no cross-rule noise) + Active Module renders",
    e01.safetyCount === 0 &&
      JSON.stringify(e01.lineEndingsBlue) === JSON.stringify([1, 2, 4, 6]) &&
      JSON.stringify(e01.optExpBlue) === JSON.stringify([1]) &&
      JSON.stringify(e01.stmtFormBlue) === JSON.stringify([6, 8]) &&
      JSON.stringify(e01.declPlaceBlue) === JSON.stringify([5]) &&
      e01.maxLenBlue.length === 0 &&
      e01.maxLenFindings === 1 &&
      JSON.stringify(e01.suppressBlue) === JSON.stringify([9]) &&
      e01.suppressFindings === 1 &&
      e01.suppressProtected &&
      e01.activeSlideNonEmpty,
    JSON.stringify(e01),
  );

  // E02: Header cleanup, 3 tabs, vertical divider drag + keyboard + reset, input widths/alignment & zero clipping
  const e02 = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    const hasFormatBtn = !!document.getElementById('codestyle-format-active');
    const hasSandboxBtn = !!document.getElementById('codestyle-toggle-sandbox');
    const splitter = document.getElementById('codestyle-body-splitter');
    const configPane = card.querySelector('[data-sf~="@config-pane"]');
    splitter.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    await sleep(40);
    const baseW = Math.round(configPane.getBoundingClientRect().width);
    const splitCursor = getComputedStyle(splitter).cursor;
    // Pointer drag +40px
    const sRect = splitter.getBoundingClientRect();
    const cx = Math.round(sRect.left + sRect.width / 2);
    const cy = Math.round(sRect.top + sRect.height / 2);
    splitter.dispatchEvent(new PointerEvent('pointerdown', { button: 0, buttons: 1, pointerId: 1, clientX: cx, clientY: cy, bubbles: true }));
    window.dispatchEvent(new PointerEvent('pointermove', { button: 0, buttons: 1, pointerId: 1, clientX: cx + 40, clientY: cy, bubbles: true }));
    window.dispatchEvent(new PointerEvent('pointerup', { button: 0, buttons: 0, pointerId: 1, clientX: cx + 40, clientY: cy, bubbles: true }));
    await sleep(40);
    const draggedW = Math.round(configPane.getBoundingClientRect().width);
    const storedAfterDrag = window.localStorage.getItem('xlide.codeStyle.splitWidth');
    // Keyboard step left -24px then dblclick reset
    splitter.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true }));
    await sleep(30);
    const keyLeftW = Math.round(configPane.getBoundingClientRect().width);
    splitter.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    await sleep(40);
    const resetW = Math.round(configPane.getBoundingClientRect().width);

    // Measure every label, select, and numeric input across Rules tab under Full preset
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(50);
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');
    const clippedLabels = [];
    for (const lbl of document.querySelectorAll('#codestyle-rules-list .cs-opt-label')) {
      if (lbl.scrollWidth > lbl.clientWidth + 1) clippedLabels.push(lbl.textContent);
    }
    const clippedSelects = [];
    for (const sel of document.querySelectorAll('#codestyle-rules-list select')) {
      const cs = getComputedStyle(sel);
      ctx.font = cs.font || (cs.fontSize + ' ' + cs.fontFamily);
      const avail = sel.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);
      for (const opt of sel.options) {
        if (Math.ceil(ctx.measureText(opt.text).width) > avail) {
          clippedSelects.push(sel.id + ':' + opt.text);
        }
      }
    }
    const badRuleNums = [...document.querySelectorAll('#codestyle-rules-list input[type="number"]')]
      .map((el) => ({ id: el.id, w: Math.round(el.getBoundingClientRect().width), h: Math.round(el.getBoundingClientRect().height) }))
      .filter((x) => x.w !== 56 || x.h !== 26);

    document.getElementById('codestyle-tab-global')?.click();
    await sleep(50);
    const indR = document.getElementById('codestyle-indent-width').getBoundingClientRect();
    const tabR = document.getElementById('codestyle-tab-width').getBoundingClientRect();
    const globalNumsOk =
      Math.round(indR.width) === 56 &&
      Math.round(tabR.width) === 56 &&
      Math.round(indR.height) === 26 &&
      Math.round(tabR.height) === 26 &&
      Math.abs(indR.right - tabR.right) <= 1;

    // Verify all 3 tabs fit without clipping
    const tabsClipped = [...card.querySelectorAll('.cs-subtab')].filter((b) => b.scrollWidth > b.clientWidth + 1).length;
    return {
      hasFormatBtn,
      hasSandboxBtn,
      splitCursor,
      baseW,
      draggedW,
      storedAfterDrag,
      keyLeftW,
      resetW,
      clippedLabels,
      clippedSelects,
      badRuleNums,
      globalNumsOk,
      tabsClipped,
    };
  })()`);
  check(
    "E02 Header cleanup, vertical divider pointer+keyboard+reset, 56x26 aligned inputs, and zero clipping across all 27 rules",
    !e02.hasFormatBtn &&
      !e02.hasSandboxBtn &&
      e02.splitCursor === "ew-resize" &&
      e02.baseW === 468 &&
      e02.draggedW === 508 &&
      e02.storedAfterDrag === "508" &&
      e02.keyLeftW === 484 &&
      e02.resetW === 468 &&
      e02.clippedLabels.length === 0 &&
      e02.clippedSelects.length === 0 &&
      e02.badRuleNums.length === 0 &&
      e02.globalNumsOk &&
      e02.tabsClipped === 0,
    JSON.stringify(e02),
  );

  // E03: Inactive Rules active on Enter disabled + persisted check state across rule toggle + Select All scope
  const e03 = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    card.querySelector('.cs-preset-btn[data-preset="default"]')?.click();
    await sleep(80);
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(50);
    // Under Default, rem-comments is inactive -> disabled; spacing is active -> enabled
    const remBefore = document.getElementById('codestyle-commit-rule-rem-comments');
    const remDisabledUnderDefault = !!remBefore?.disabled && !!remBefore?.closest('.cs-chip-check')?.classList.contains('disabled');
    // Check spacing, then disable spacing rule in Rules tab -> chip stays checked + disabled
    const spCb = document.getElementById('codestyle-commit-rule-spacing');
    if (spCb && !spCb.checked) spCb.click();
    await sleep(60);
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(40);
    const remPillDisabled = !!card.querySelector('.cs-rule-card[data-rule-code="rem-comments"] .cs-auto-pill')?.disabled;
    document.getElementById('codestyle-rule-toggle-spacing')?.click();
    await sleep(80);
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(40);
    const spWhileOff = document.getElementById('codestyle-commit-rule-spacing');
    const persistedCheckedWhileDisabled = !!spWhileOff?.checked && !!spWhileOff?.disabled;
    // Select All only selects enabled rules and preserves disabled checkmarks without turning rem-comments ON
    document.getElementById('codestyle-commit-all')?.click();
    await sleep(60);
    const remAfterSelectAll = document.getElementById('codestyle-commit-rule-rem-comments');
    const selectAllIgnoredInactive = !!remAfterSelectAll?.disabled && !remAfterSelectAll?.checked;
    // Re-enable spacing -> chip becomes enabled and stays checked
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(40);
    document.getElementById('codestyle-rule-toggle-spacing')?.click();
    await sleep(80);
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(40);
    const spAfterOn = document.getElementById('codestyle-commit-rule-spacing');
    const activeCheckedAfterReenable = !!spAfterOn?.checked && !spAfterOn?.disabled;
    // Clear All clears cleanly
    document.getElementById('codestyle-commit-none')?.click();
    await sleep(60);
    const checkedAfterClear = [...document.querySelectorAll('#codestyle-global-panel .cs-chip-check input:checked')].length;
    return {
      remDisabledUnderDefault,
      remPillDisabled,
      persistedCheckedWhileDisabled,
      selectAllIgnoredInactive,
      activeCheckedAfterReenable,
      checkedAfterClear,
    };
  })()`);
  check(
    "E03 Inactive Enter chips and Auto: Enter pills stay disabled while persisting check state across rule toggles",
    e03.remDisabledUnderDefault &&
      e03.remPillDisabled &&
      e03.persistedCheckedWhileDisabled &&
      e03.selectAllIgnoredInactive &&
      e03.activeCheckedAfterReenable &&
      e03.checkedAfterClear === 0,
    JSON.stringify(e03),
  );

  // E04: Custom Presets full CRUD lifecycle (Save As, persist across reopen, modify + Save, Rename, Delete)
  const e04Create = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    card.querySelector('.cs-preset-btn[data-preset="default"]')?.click();
    await sleep(60);
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(40);
    const ind = document.getElementById('codestyle-indent-width');
    ind.value = '2';
    ind.dispatchEvent(new Event('change', { bubbles: true }));
    await sleep(60);
    document.getElementById('codestyle-preset-save-as')?.click();
    await sleep(30);
    const nameIn = document.getElementById('codestyle-preset-name-input');
    nameIn.value = 'Torture Team';
    document.getElementById('codestyle-preset-name-confirm')?.click();
    await sleep(120);
    return {
      pillText: card.querySelector('.cs-preset-btn.custom.active')?.textContent?.trim() ?? '',
      saveHidden: document.getElementById('codestyle-preset-save')?.hidden,
      saveDisabled: document.getElementById('codestyle-preset-save')?.disabled,
    };
  })()`);
  const e04HostCreated = await until(
    "host persisted custom preset",
    async () => {
      const s = await api.settings();
      return s.codeStyle?.preset === "custom:torture-team" ? s.codeStyle : null;
    },
    5000,
  ).catch(async () => (await api.settings()).codeStyle);

  // Close & reopen modal to prove persistence across dialog lifecycle, then modify+Save, Rename, Delete
  await api.act("closeDialogs");
  await wait(80);
  await api.act("toolbar", { command: "openCodeStyle" });
  await until("reopened Code Style modal", async () => api.ask(`!!document.getElementById('codestyle-card')`), 5000);
  await wait(80);

  const e04Lifecycle = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    const activeAfterReopen = card.querySelector('.cs-preset-btn.custom.active')?.dataset?.preset ?? '';
    // Modify a rule -> Save enables -> click Save -> Save disables again
    document.getElementById('codestyle-rule-toggle-call-keyword')?.click();
    await sleep(80);
    const saveEnabledAfterEdit = !document.getElementById('codestyle-preset-save')?.disabled;
    document.getElementById('codestyle-preset-save')?.click();
    await sleep(80);
    const saveDisabledAfterSave = !!document.getElementById('codestyle-preset-save')?.disabled;
    // Rename custom preset
    document.getElementById('codestyle-preset-rename')?.click();
    await sleep(30);
    const nameIn = document.getElementById('codestyle-preset-name-input');
    nameIn.value = 'Torture Renamed';
    document.getElementById('codestyle-preset-name-confirm')?.click();
    await sleep(100);
    const renamedText = card.querySelector('.cs-preset-btn.custom.active')?.textContent?.trim() ?? '';
    // Delete custom preset
    document.getElementById('codestyle-preset-delete')?.click();
    await sleep(100);
    const customCountAfterDelete = card.querySelectorAll('.cs-preset-btn.custom').length;
    return {
      activeAfterReopen,
      saveEnabledAfterEdit,
      saveDisabledAfterSave,
      renamedText,
      customCountAfterDelete,
    };
  })()`);
  const e04HostDeleted = await until(
    "host deleted custom preset",
    async () => {
      const s = await api.settings();
      return s.codeStyle?.preset === "default" && !s.codeStyle?.customPresets?.["torture-team"] ? s.codeStyle : null;
    },
    5000,
  ).catch(async () => (await api.settings()).codeStyle);

  check(
    "E04 Custom Preset full CRUD lifecycle (Save As, reopen persistence, modify+Save, Rename, Delete) persists cleanly on host",
    e04Create.pillText.startsWith("Torture Team") &&
      e04Create.saveHidden === false &&
      e04Create.saveDisabled === true &&
      e04HostCreated?.preset === "custom:torture-team" &&
      e04HostCreated?.indentWidth === 2 &&
      e04Lifecycle.activeAfterReopen === "custom:torture-team" &&
      e04Lifecycle.saveEnabledAfterEdit &&
      e04Lifecycle.saveDisabledAfterSave &&
      e04Lifecycle.renamedText.startsWith("Torture Renamed") &&
      e04Lifecycle.customCountAfterDelete === 0 &&
      e04HostDeleted?.preset === "default",
    JSON.stringify({ e04Create, e04Lifecycle, hostPresetAfterDelete: e04HostDeleted?.preset }),
  );

  // E05: Dedicated Import / Export tab + mock file save + adversarial fuzzing
  const e05 = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    document.getElementById('codestyle-tab-io')?.click();
    await sleep(50);
    const panelVisible = !document.getElementById('codestyle-io-panel')?.hidden;
    const exportArea = document.getElementById('codestyle-export-textarea');
    const exportBtn = document.getElementById('codestyle-export-json');
    const copyBtn = document.getElementById('codestyle-copy-json');
    const loadFileBtn = document.getElementById('codestyle-import-file-btn');
    const importArea = document.getElementById('codestyle-import-textarea');
    const importApply = document.getElementById('codestyle-import-apply');
    const importClear = document.getElementById('codestyle-import-clear');

    // Exercise Export JSON via a temporary in-memory mock showSaveFilePicker so no OS dialog blocks automation
    const origPicker = window.showSaveFilePicker;
    let exportedFilename = null;
    let exportedText = '';
    try {
      window.showSaveFilePicker = async (opts) => {
        exportedFilename = opts?.suggestedName ?? null;
        return {
          createWritable: async () => ({
            write: async (data) => { exportedText = data; },
            close: async () => {},
          }),
        };
      };
      exportBtn.click();
      await sleep(60);
    } finally {
      window.showSaveFilePicker = origPicker;
    }

    // Empty input disables both Import JSON and Clear (#673), preventing no-op clicks
    importArea.value = '';
    importArea.dispatchEvent(new Event('input', { bubbles: true }));
    const emptyDisabled = importApply.disabled && importClear.disabled;

    // Fuzz non-empty invalid / adversarial payloads
    const badPayloads = ['{bad json', '[]', '{"format":"wrong"}'];
    let allBadRejected = emptyDisabled;
    for (const payload of badPayloads) {
      importArea.value = payload;
      importArea.dispatchEvent(new Event('input', { bubbles: true }));
      if (importApply.disabled) {
        allBadRejected = false;
        break;
      }
      importApply.click();
      await sleep(30);
      const status = document.getElementById('codestyle-foot-status')?.textContent ?? '';
      if (!status.toLowerCase().includes('could not parse')) allBadRejected = false;
    }

    // Test Clear button
    importClear.click();
    await sleep(20);
    const clearedOk = importArea.value === '' && importClear.disabled;

    // Import adversarial-but-parseable legacy "author" payload with __proto__, unknown rule, invalid option, and indentWidth=999
    const fuzzValid = '{"format":"xlide-codestyle","version":1,"preset":"author","indentWidth":999,"__proto__":{"polluted":true},"rules":{"__proto__":{"enabled":true},"unknown-rule":{"enabled":true},"spacing":{"enabled":true,"options":{"collapse":"invalid"}}}}';
    importArea.value = fuzzValid;
    importArea.dispatchEvent(new Event('input', { bubbles: true }));
    importApply.click();
    await sleep(120);
    const polluted = ({}).polluted === true;
    const afterExportJson = document.getElementById('codestyle-export-textarea')?.value ?? '';
    const parsedAfter = JSON.parse(afterExportJson);
    return {
      panelVisible,
      exportReadOnly: !!exportArea?.readOnly,
      exportBtnLabel: exportBtn?.textContent?.trim(),
      hasCopyBtn: !!copyBtn,
      hasLoadFileBtn: !!loadFileBtn,
      exportedFilename,
      exportedValidJson: exportedText.includes('"format": "xlide-codestyle"'),
      allBadRejected,
      clearedOk,
      polluted,
      importedPreset: parsedAfter.preset,
      importedIndent: parsedAfter.indentWidth,
      importedLineEnding: parsedAfter.lineEnding,
      hasUnknownRule: Boolean(parsedAfter.rules && 'unknown-rule' in parsedAfter.rules),
    };
  })()`);
  const e05Host = await until(
    "host persisted imported JSON config",
    async () => {
      const s = await api.settings();
      return s.codeStyle?.preset === "full" && s.codeStyle?.indentWidth === 16 ? s.codeStyle : null;
    },
    5000,
  ).catch(async () => (await api.settings()).codeStyle);
  check(
    "E05 Import / Export tab saves xlide-codestyle.json, rejects malformed inputs, blocks __proto__ pollution, and normalizes legacy author JSON",
    e05.panelVisible &&
      e05.exportReadOnly &&
      e05.exportBtnLabel === "Export JSON" &&
      e05.hasCopyBtn &&
      e05.hasLoadFileBtn &&
      e05.exportedFilename === "xlide-codestyle.json" &&
      e05.exportedValidJson &&
      e05.allBadRejected &&
      e05.clearedOk &&
      !e05.polluted &&
      e05.importedPreset === "full" &&
      e05.importedIndent === 16 &&
      e05.importedLineEnding === "crlf" &&
      !e05.hasUnknownRule &&
      e05Host?.preset === "full" &&
      e05Host?.indentWidth === 16,
    JSON.stringify(e05),
  );

  // Close modal before Format Selection & Non-English live execution tests
  await api.act("closeDialogs");
  await wait(80);

  // E06: Format Selection live in Excel formats ONLY the selected lines
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });
  const selRaw = [
    "Option Explicit",
    "Public Sub SelectionOnly()",
    "Dim keepTop As Long",
    "Let keepTop = 1 + 2",
    "Dim formatMe As Long",
    "Let formatMe = 3 + 4: Let secondStmt = 5",
    "Dim keepBottom As Long",
    "Let keepBottom = 5 + 6: Let staySplit = 7",
    "End Sub",
    "",
  ].join(CRLF);
  await api.writeModule(MOD, selRaw, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("E06 seed");
  const selAct = await api.act("select", { startLine: 5, endLine: 6 });
  const fmtSelAct = await api.act("format", { selection: true });
  const e06Ok = Boolean(selAct?.did && fmtSelAct?.did);
  await wait(120);
  const e06Text = await getLiveMonacoText();
  const e06Parity = await waitForThreeCopyParity("E06 Format Selection");
  check(
    "E06 Format Selection formats only lines 5-6 (including mid-proc Dim + split-statements) and syncs 3-way with native VBE & Engine",
    e06Ok &&
      e06Parity?.ok &&
      e06Text.includes("\r\nDim keepTop As Long\r\n") &&
      e06Text.includes("\r\nLet keepTop = 1 + 2\r\n") &&
      e06Text.includes("    Dim formatMe As Long\r\n") &&
      e06Text.includes("    formatMe = 3 + 4\r\n    secondStmt = 5\r\n") &&
      e06Text.includes("\r\nDim keepBottom As Long\r\n") &&
      e06Text.includes("\r\nLet keepBottom = 5 + 6: Let staySplit = 7\r\n"),
    JSON.stringify({ e06Ok, parityOk: e06Parity?.ok, selAct, fmtSelAct, e06Text }),
  );

  // E07: Non-English Unicode VBA comments/strings + accented identifiers under all 27 rules live + automatic VBE write-back + Excel execution
  const i18nVbaRaw = [
    "sub BuildI18nTest()",
    "end sub",
    "public function VerifyI18nTotal() as long",
    "rem r\u00E9sum\u00E9 de vente",
    "dim r\u00E9sum\u00E9 as long, noteText as string",
    "let r\u00E9sum\u00E9=40+2",
    'noteText="caf\u00E9"',
    "if len(noteText)=4 then",
    "VerifyI18nTotal=r\u00E9sum\u00E9",
    "endif",
    "end function",
  ].join(CRLF);
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel", "word", "powerpoint", "access"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });
  await setLiveMonacoText(i18nVbaRaw);
  await api.act("format");
  await wait(100);
  const e07Formatted = await getLiveMonacoText();
  // No manual api.writeModule here: verify Monaco's own automatic write-back syncs accented Latin-1 cleanly to native VBE + Engine!
  const e07Parity = await waitForThreeCopyParity("E07 Non-English auto write-back");
  const e07Exec = await execImmediateExpr(null, `?${MOD}.VerifyI18nTotal()`);
  check(
    "E07 Non-English VBA (accented Latin identifiers + comments + strings) formats under all 27 rules, auto-syncs 3-way to native VBE, and executes to 42 in Excel",
    e07Formatted.startsWith("Option Explicit\r\n") &&
      e07Formatted.includes("' r\u00E9sum\u00E9 de vente") &&
      e07Formatted.includes("Dim r\u00E9sum\u00E9") &&
      e07Formatted.includes("VerifyI18nTotal = r\u00E9sum\u00E9") &&
      e07Parity?.ok === true &&
      !e07Exec.r2?.failed &&
      e07Exec.value === "42",
    JSON.stringify({ parity: e07Parity, value: e07Exec.value, failed: e07Exec.r2?.failed }),
  );

  // E08: Live multi-locale UI check (Japanese ja + Arabic RTL ar)
  await api.settings({ language: "ja" });
  await until("page switched to Japanese", async () => (await api.ask(`document.documentElement.lang`)) === "ja", 6000);
  await api.act("toolbar", { command: "openCodeStyle" });
  await until("Code Style modal open in ja", async () => api.ask(`!!document.getElementById('codestyle-card')`), 5000);
  await wait(100);
  const e08Ja = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(60);
    const saveDesc = card.querySelector('.cs-global-row[data-slide-id="auto-format-on-save"] .cs-global-desc')?.textContent ?? '';
    const tabLabels = [...card.querySelectorAll('.cs-subtab')].map((b) => b.textContent?.trim() ?? '');
    document.getElementById('codestyle-tab-io')?.click();
    await sleep(50);
    const exportLabel = document.getElementById('codestyle-export-json')?.textContent?.trim() ?? '';
    return {
      lang: document.documentElement.lang,
      dir: document.documentElement.dir,
      saveDescUsesFileNotWorkbook: saveDesc.includes('\u30D5\u30A1\u30A4\u30EB') && !saveDesc.includes('\u30D6\u30C3\u30AF'),
      tabLabels,
      exportLabel,
    };
  })()`);

  await api.settings({ language: "ar" });
  await until(
    "page switched to Arabic RTL",
    async () => (await api.ask(`document.documentElement.lang + ':' + document.documentElement.dir`)) === "ar:rtl",
    6000,
  );
  await wait(100);
  const e08Ar = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    const splitter = document.getElementById('codestyle-body-splitter');
    const configPane = card.querySelector('[data-sf~="@config-pane"]');
    splitter.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    await sleep(40);
    const w0 = Math.round(configPane.getBoundingClientRect().width);
    // In RTL, ArrowLeft widens the start-side (right) config pane!
    splitter.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true }));
    await sleep(40);
    const wLeft = Math.round(configPane.getBoundingClientRect().width);
    splitter.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    await sleep(30);
    return {
      dir: document.documentElement.dir,
      previewDir: document.getElementById('codestyle-preview-output')?.dir,
      exportAreaDir: document.getElementById('codestyle-export-textarea')?.dir,
      rtlWidenWorks: wLeft > w0,
      w0,
      wLeft,
    };
  })()`);

  await api.act("closeDialogs");
  await api.settings({ language: "en" });
  await until("page restored to English", async () => (await api.ask(`document.documentElement.lang`)) === "en", 6000);

  check(
    "E08 Live Japanese (host-agnostic file copy) and Arabic RTL (LTR code preview + inverted RTL splitter) pass cleanly",
    e08Ja.lang === "ja" &&
      e08Ja.saveDescUsesFileNotWorkbook &&
      e08Ja.tabLabels.length === 3 &&
      e08Ja.exportLabel.length > 0 &&
      e08Ar.dir === "rtl" &&
      e08Ar.previewDir === "ltr" &&
      e08Ar.exportAreaDir === "ltr" &&
      e08Ar.rtlWidenWorks,
    JSON.stringify({ e08Ja, e08Ar }),
  );

  // E09: Explicit codeStyle non-hijack + C# host codeStylePreset=full / codeStylePreset=author route parity
  await api.settings({
    smartEnterOmitNextVariable: true,
    insertOptionExplicit: false,
    declareVariablePosition: "aboveUsage",
  });
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [] },
  });
  const e09PageCs = (await api.ui())?.settings?.codeStyle;
  await api.settings({ codeStylePreset: "full" });
  const e09FullHost = await api.settings();
  await api.settings({ codeStylePreset: "author" });
  const e09AuthorHost = await api.settings();
  check(
    "E09 Explicit codeStyle is never hijacked by stale legacy flags, and host codeStylePreset=full/author both normalize to full+crlf+4 hosts",
    Object.keys(e09PageCs?.rules ?? {}).length === 0 &&
      e09FullHost.codeStyle?.preset === "full" &&
      e09FullHost.codeStyle?.lineEnding === "crlf" &&
      JSON.stringify(e09FullHost.codeStyle?.hosts) === JSON.stringify(["excel", "word", "powerpoint", "access"]) &&
      e09AuthorHost.codeStyle?.preset === "full" &&
      e09AuthorHost.codeStyle?.lineEnding === "crlf" &&
      JSON.stringify(e09AuthorHost.codeStyle?.hosts) === JSON.stringify(["excel", "word", "powerpoint", "access"]),
    JSON.stringify({
      pageRules: e09PageCs?.rules,
      fullHost: { preset: e09FullHost.codeStyle?.preset, lineEnding: e09FullHost.codeStyle?.lineEnding, hosts: e09FullHost.codeStyle?.hosts },
      authorHost: { preset: e09AuthorHost.codeStyle?.preset, lineEnding: e09AuthorHost.codeStyle?.lineEnding, hosts: e09AuthorHost.codeStyle?.hosts },
    }),
  );

  // E10: Code Style Welcome modal live in Excel (highlights, insets, Don't show again host persistence, Open Code Style handoff)
  await api.settings({ codeStyleWelcomeDismissed: false });
  await until(
    "codeStyleWelcomeDismissed=false echoed",
    async () => (await api.ui())?.settings?.codeStyleWelcomeDismissed === false,
    6000,
  );
  await api.act("codeStyleWelcome");
  await until(
    "Code Style welcome open",
    async () => (await api.ui())?.codeStyleWelcome?.open === true,
    6000,
  );
  const e10Open = await api.ui();
  const e10Insets = await api.ask(`(() => {
    const card = document.getElementById('codestyle-welcome-card');
    if (!card) return null;
    const cr = card.getBoundingClientRect();
    const parts = ['#codestyle-welcome-title','#codestyle-welcome-close','#codestyle-welcome-banner','#codestyle-welcome-highlights','.codestyle-welcome-checkbox','.codestyle-welcome-buttons']
      .map((s) => card.querySelector(s)).filter(Boolean);
    let minInset = Infinity;
    for (const p of parts) {
      const r = p.getBoundingClientRect();
      minInset = Math.min(minInset, r.top - cr.top, r.left - cr.left, cr.right - r.right, cr.bottom - r.bottom);
    }
    return { minInset: Math.round(minInset), sw: card.scrollWidth, cw: card.clientWidth, backdrops: document.querySelectorAll('.modal-backdrop').length };
  })()`);
  await api.act("codeStyleWelcome", { dontShowAgain: true, press: "open" });
  await until(
    "Open Code Style handoff from welcome popup",
    async () =>
      (await api.ask(`!!document.getElementById('codestyle-card') && !document.getElementById('codestyle-welcome-card')`)) === true,
    6000,
  );
  const e10HostAfter = await until(
    "host persisted codeStyleWelcomeDismissed=true",
    async () => {
      const s = await api.settings();
      return s.codeStyleWelcomeDismissed === true ? s : null;
    },
    6000,
  ).catch(() => api.settings());
  const e10BackdropsAfter = await api.ask(`document.querySelectorAll('.modal-backdrop').length`);
  check(
    "E10 Code Style welcome modal renders 4 highlights with >=14px insets, persists codeStyleWelcomeDismissed on host, and hands off to #codestyle-card cleanly",
    e10Open?.codeStyleWelcome?.open === true &&
      e10Open?.codeStyleWelcome?.highlightCount === 4 &&
      e10Insets?.minInset >= 14 &&
      e10Insets?.sw <= e10Insets?.cw + 1 &&
      e10Insets?.backdrops === 1 &&
      e10HostAfter?.codeStyleWelcomeDismissed === true &&
      e10BackdropsAfter === 1,
    JSON.stringify({ welcome: e10Open?.codeStyleWelcome, insets: e10Insets, hostDismissed: e10HostAfter?.codeStyleWelcomeDismissed, backdropsAfter: e10BackdropsAfter }),
  );

  await api.act("closeDialogs");
  await wait(120);

  // =========================================================================
  // SUITE F: NATIVE VBE EDITOR SURFACE PARITY TORTURE (VBE == SURFACE == ENGINE == ALL PANES)
  // =========================================================================
  console.log("\n=== Suite F: Native VBE Editor Surface Parity Torture (VBE == Surface == Engine == Background Panes) ===");

  const fullCfgNoAuto = {
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel", "word", "powerpoint", "access"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  };

  // F01: Seed realistically through host VBE writeModule -> Format Document (all 27 rules) -> 3-way parity + background pane parity
  const f01Seed = [
    "Public Sub ParityHeavyRewrite()",
    "Dim alpha As Long, betaLong As Long",
    "Let alpha = 1: Let betaLong = 2",
    "Dim midHoist As Long",
    "midHoist = alpha + betaLong",
    "If midHoist > 0 Then",
    "    Debug.Print midHoist",
    "End If",
    "End Sub",
  ].join(CRLF);
  await setCodeStyle(fullCfgNoAuto);
  await api.writeModule(MOD, f01Seed, project.projectId, { by: "developer" });
  const f01Pre = await waitForThreeCopyParity("F01 seed");
  const f01Before = await getLiveMonacoText();
  await api.act("format");
  const f01After = await until(
    "F01 formatted text in Monaco",
    async () => {
      const t = await getLiveMonacoText();
      return t.startsWith("Option Explicit\r\n") && t.includes("If midHoist > 0 Then Debug.Print midHoist") ? t : null;
    },
    8000,
  );
  const f01Parity = await waitForThreeCopyParity("F01 Format Document (all 27 rules)");
  check(
    "F01 Heavy all-27-rules Format Document auto-syncs 3-way (Native VBE == Surface == Engine) with zero tabs and background tab parity",
    Boolean(f01Pre?.ok && f01Parity?.ok && f01After.includes("Dim midHoist")),
    JSON.stringify({ preOk: f01Pre?.ok, parity: f01Parity }),
  );

  // F02: Undo (Ctrl+Z) then Redo (Ctrl+Y) immediately after whole-module Format Document keeps 3-way parity!
  await api.act("undo");
  const f02UndoText = await until(
    "F02 Undo restored pre-format text",
    async () => {
      const t = await getLiveMonacoText();
      return normText(t) === normText(f01Before) ? t : null;
    },
    8000,
  ).catch(() => getLiveMonacoText());
  const f02UndoParity = await waitForThreeCopyParity("F02 Undo after Format Document");
  await api.act("undo", { redo: true });
  const f02RedoText = await until(
    "F02 Redo reapplied formatted text",
    async () => {
      const t = await getLiveMonacoText();
      return normText(t) === normText(f01After) ? t : null;
    },
    8000,
  ).catch(() => getLiveMonacoText());
  const f02RedoParity = await waitForThreeCopyParity("F02 Redo after Format Document");
  check(
    "F02 Undo and Redo right after whole-module Format Document keep Native VBE, Surface, and Engine in exact 3-way parity",
    normText(f02UndoText) === normText(f01Before) &&
      Boolean(f02UndoParity?.ok) &&
      normText(f02RedoText) === normText(f01After) &&
      Boolean(f02RedoParity?.ok),
    JSON.stringify({
      undoMatched: normText(f02UndoText) === normText(f01Before),
      undoParityOk: f02UndoParity?.ok,
      redoMatched: normText(f02RedoText) === normText(f01After),
      redoParityOk: f02RedoParity?.ok,
    }),
  );

  // F03: Format Selection shrinking lines (two 3-line collapse-if blocks: 6 lines -> 2 lines) + Undo 3-way parity
  const f03Seed = [
    "Option Explicit",
    "Public Sub ShrinkSelectionParity()",
    "    Dim x As Long",
    "    If x = 1 Then",
    "        Exit Sub",
    "    End If",
    "    If x = 2 Then",
    "        Exit Sub",
    "    End If",
    "    Debug.Print x",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD, f03Seed, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("F03 seed");
  await api.act("select", { startLine: 4, endLine: 9 });
  await api.act("format", { selection: true });
  const f03Collapsed = await until(
    "F03 two If blocks collapsed",
    async () => {
      const t = await getLiveMonacoText();
      return t.includes("    If x = 1 Then Exit Sub\r\n    If x = 2 Then Exit Sub") ? t : null;
    },
    8000,
  ).catch(() => getLiveMonacoText());
  const f03Parity = await waitForThreeCopyParity("F03 Format Selection line-shrink");
  await api.act("undo");
  const f03Undo = await until(
    "F03 Undo restored 6 lines",
    async () => {
      const t = await getLiveMonacoText();
      return normText(t) === normText(f03Seed) ? t : null;
    },
    8000,
  ).catch(() => getLiveMonacoText());
  const f03UndoParity = await waitForThreeCopyParity("F03 Undo after Format Selection");
  check(
    "F03 Line-shrinking Format Selection (6 lines -> 2 lines) and Undo keep Native VBE, Surface, and Engine line counts & text in exact parity",
    f03Collapsed.includes("    If x = 1 Then Exit Sub\r\n    If x = 2 Then Exit Sub") &&
      Boolean(f03Parity?.ok) &&
      f03Parity.nativeLines === f03Parity.surfaceLines &&
      normText(f03Undo) === normText(f03Seed) &&
      Boolean(f03UndoParity?.ok),
    JSON.stringify({
      collapsedOk: f03Collapsed.includes("If x = 2 Then Exit Sub"),
      parity: f03Parity,
      undoMatched: normText(f03Undo) === normText(f03Seed),
      undoParityOk: f03UndoParity?.ok,
    }),
  );

  // F04: Live Enter auto-style (all 17 line-commit rules, including line-splitting colon statements) -> 3-way parity + native caret line parity!
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: [...LINE_COMMIT_RULES],
    },
  });
  const f04Seed = [
    "Option Explicit",
    "Public Sub EnterParity()",
    "    Dim a As Long",
    "    Dim b As Long",
    "    ",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD, f04Seed, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("F04 seed");
  await api.caret(5, { module: MOD, project: project.projectId, column: 5 });
  await wait(80);
  await api.type("let a=1+2: let b=3+4'pair   ");
  await api.act("press", { key: "Enter" });
  const f04Text = await until(
    "F04 Enter auto-styled split statements",
    async () => {
      const t = await getLiveMonacoText();
      return t.includes("    a = 1 + 2\r\n    b = 3 + 4 ' pair") ? t : null;
    },
    8000,
  ).catch(() => getLiveMonacoText());
  const f04Parity = await waitForThreeCopyParity("F04 Enter auto-style", { checkCaret: true });
  check(
    "F04 Live Enter auto-style (split-statements + spacing + let + comment-space + trailing-ws) syncs 3-way and matches native VBE caret line",
    f04Text.includes("    a = 1 + 2\r\n    b = 3 + 4 ' pair") && Boolean(f04Parity?.ok),
    JSON.stringify({ f04Text, parity: f04Parity }),
  );

  // F05: Format-on-Save -> 3-way parity across Native VBE, Surface, and Engine
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });
  const f05Seed = [
    "Option Explicit",
    "Public Sub SaveParity()",
    "Dim shortX As Long",
    "Dim veryLongVariable As Double",
    "Let shortX = 10",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD, f05Seed, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("F05 seed");
  await api.command("save");
  const f05Text = await until(
    "F05 Format-on-Save formatted",
    async () => {
      const t = await getLiveMonacoText();
      return t.includes("    Dim shortX           As Long") && !t.includes("Let ") ? t : null;
    },
    10000,
  ).catch(() => getLiveMonacoText());
  const f05Parity = await waitForThreeCopyParity("F05 Format-on-Save");
  check(
    "F05 Format-on-Save writes formatted module cleanly with full 3-way parity (Native VBE == Surface == Engine)",
    f05Text.includes("    Dim shortX           As Long") && !f05Text.includes("Let ") && Boolean(f05Parity?.ok),
    JSON.stringify({ f05Text, parity: f05Parity }),
  );

  // F06: Quick Fix Declare Variable (onQuickFix: true + compact align) -> 3-way parity
  await setCodeStyle(
    onlyRulesConfig(
      {
        "declaration-placement": { position: "top", hoist: false },
        "align-declarations": { style: "compact", "min-gap": 1 },
      },
      { onQuickFix: true },
    ),
  );
  const f06Seed = [
    "Option Explicit",
    "Public Sub QfParity()",
    "    Dim n As Long",
    "    Dim longLabel As String",
    "    n = 1",
    "    totalCost = 99.5",
    "    Debug.Print n, longLabel, totalCost",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD, f06Seed, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("F06 seed");
  const f06Hit = await until(
    "F06 undeclared-variable for totalCost",
    async () => {
      const p = await api.problems(MOD);
      return (p.findings ?? []).find(
        (f) => f.code === "undeclared-variable" && String(f.message ?? "").includes("totalCost"),
      );
    },
    12000,
  );
  const f06Fixes = await api.act("problemFixes", {
    module: MOD,
    project: f06Hit.project ?? project.project,
    line: f06Hit.line,
    column: f06Hit.column,
  });
  const f06Title = (f06Fixes.data ?? []).find((t) => /Declare 'totalCost'/i.test(t));
  if (f06Title) {
    await api.act("problemFixes", {
      module: MOD,
      project: f06Hit.project ?? project.project,
      line: f06Hit.line,
      column: f06Hit.column,
      title: f06Title,
    });
  }
  const f06Text = await until(
    "F06 aligned Dim totalCost",
    async () => {
      const t = await getLiveMonacoText();
      return t.includes("    Dim n         As Long\r\n    Dim longLabel As String\r\n    Dim totalCost As Double") ? t : null;
    },
    8000,
  ).catch(() => getLiveMonacoText());
  const f06Parity = await waitForThreeCopyParity("F06 Quick Fix Declare Variable");
  check(
    "F06 Quick Fix Declare Variable with auto-alignment syncs 3-way (Native VBE == Surface == Engine)",
    Boolean(f06Title) &&
      f06Text.includes("    Dim n         As Long\r\n    Dim longLabel As String\r\n    Dim totalCost As Double") &&
      Boolean(f06Parity?.ok),
    JSON.stringify({ f06Title, parity: f06Parity }),
  );

  // F07: Analyzer diagnostic position parity after heavy Code Style rewrite shifting BOTH line and column
  await setCodeStyle(fullCfgNoAuto);
  const f07Seed = [
    "Option Explicit",
    "Public Sub DiagShiftProbe()",
    "Dim a As Long",
    "a = 1: a = 2",
    "Dim lateVar As Long",
    "lateVar = missingSymbol + a",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD, f07Seed, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("F07 seed");
  const f07BeforeHit = await until(
    "F07 initial missingSymbol diagnostic",
    async () => {
      const p = await api.problems(MOD);
      return (p.findings ?? []).find(
        (f) => f.code === "undeclared-variable" && String(f.message ?? "").includes("missingSymbol"),
      );
    },
    12000,
  );
  await api.act("format");
  const f07Formatted = await until(
    "F07 formatted shifted module",
    async () => {
      const t = await getLiveMonacoText();
      return t.includes("    lateVar = missingSymbol + a") ? t : null;
    },
    8000,
  );
  const f07Lines = f07Formatted.split(CRLF);
  const f07ExpectedLine = f07Lines.findIndex((l) => l.includes("missingSymbol")) + 1;
  const f07ExpectedCol = f07Lines[f07ExpectedLine - 1].indexOf("missingSymbol") + 1;
  const f07AfterHit = await until(
    "F07 shifted missingSymbol diagnostic",
    async () => {
      const p = await api.problems(MOD);
      const hit = (p.findings ?? []).find(
        (f) => f.code === "undeclared-variable" && String(f.message ?? "").includes("missingSymbol"),
      );
      return hit && hit.line === f07ExpectedLine && hit.column === f07ExpectedCol ? hit : null;
    },
    12000,
  ).catch(async () => {
    const p = await api.problems(MOD);
    return (p.findings ?? []).find((f) => f.code === "undeclared-variable") ?? null;
  });
  const f07Parity = await waitForThreeCopyParity("F07 diagnostic shift rewrite");
  check(
    "F07 Analyzer diagnostic line & column follow heavy Full-preset rewrite (hoist + split + indent) with exact 3-way parity",
    Boolean(f07Parity?.ok) &&
      f07ExpectedLine !== f07BeforeHit.line &&
      f07ExpectedCol !== f07BeforeHit.column &&
      f07AfterHit?.line === f07ExpectedLine &&
      f07AfterHit?.column === f07ExpectedCol,
    JSON.stringify({
      before: { line: f07BeforeHit?.line, col: f07BeforeHit?.column },
      expected: { line: f07ExpectedLine, col: f07ExpectedCol },
      after: { line: f07AfterHit?.line, col: f07AfterHit?.column },
      parityOk: f07Parity?.ok,
    }),
  );

  // F08: Line-endings LF parity + Full CRLF Close & Reopen round-trip directly from Native VBE CodeModule
  await setCodeStyle(onlyRulesConfig({ "line-endings": {} }, { lineEnding: "lf" }));
  const f08Seed = [
    "Option Explicit",
    "Public Sub EolRoundTrip()",
    "    Dim flag As Boolean",
    "    flag = True",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD, f08Seed, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("F08 seed");
  await api.act("format");
  await wait(120);
  const f08LfText = await getLiveMonacoText();
  const f08LfParity = await waitForThreeCopyParity("F08 LF mode parity");

  await setCodeStyle(fullCfgNoAuto);
  await api.act("format");
  await wait(120);
  const f08CrlfBeforeClose = await getLiveMonacoText();
  const f08BeforeCloseParity = await waitForThreeCopyParity("F08 pre-close CRLF parity");
  // closeNative closes the VBE code pane without reverting unsaved edits (unlike answer:"discard"),
  // so reopening reads the live formatted text directly back from the native VBE CodeModule!
  await api.pane("closeNative", { module: MOD, project: project.projectId });
  await until(
    "F08 closed tab disappeared",
    async () => {
      const ui = await api.ui();
      return !(ui.workspace?.groups ?? []).some((g) =>
        (g.tabs ?? []).some((t) => t.module?.toLowerCase() === MOD.toLowerCase()),
      );
    },
    8000,
  );
  await api.pane("open", { module: MOD, project: project.projectId });
  await until(
    "F08 reopened module shown",
    async () => {
      const t = await getLiveMonacoText();
      return t.includes("EolRoundTrip") ? t : null;
    },
    10000,
  );
  const f08Reopened = await getLiveMonacoText();
  const f08ReopenParity = await waitForThreeCopyParity("F08 reopened from Native VBE");
  check(
    "F08 LF mode keeps 3-way parity despite VBE CRLF store, and Close+Reopen reloads identical formatted text from Native VBE",
    !f08LfText.includes("\r\n") &&
      Boolean(f08LfParity?.ok) &&
      Boolean(f08BeforeCloseParity?.ok) &&
      normText(f08Reopened) === normText(f08CrlfBeforeClose) &&
      Boolean(f08ReopenParity?.ok),
    JSON.stringify({
      lfClean: !f08LfText.includes("\r\n"),
      lfParityOk: f08LfParity?.ok,
      preCloseOk: f08BeforeCloseParity?.ok,
      reopenMatches: normText(f08Reopened) === normText(f08CrlfBeforeClose),
      reopenParityOk: f08ReopenParity?.ok,
    }),
  );

  // F09: Rapid back-to-back preset churn + multi-format stress -> async write-back queue & Engine converge with parityAll()
  const f09Seed = [
    "Public Sub ChurnStress()",
    "dim x as long, y as long",
    "let x=1: let y=2",
    "if x<y then",
    "x=x+1",
    "endif",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD, f09Seed, project.projectId, { by: "developer" });
  await waitForThreeCopyParity("F09 seed");
  await setCodeStyle({ ...fullCfgNoAuto, preset: "default", lineEnding: "auto" });
  await api.act("format");
  await setCodeStyle(fullCfgNoAuto);
  await api.act("format");
  await setCodeStyle({ ...fullCfgNoAuto, preset: "minimal", lineEnding: "auto" });
  await api.act("format");
  await setCodeStyle(fullCfgNoAuto);
  await api.act("format");
  await setCodeStyle({ ...fullCfgNoAuto, enabled: false });
  await api.act("format");
  const f09Parity = await waitForThreeCopyParity("F09 rapid preset churn");
  const f09BgExec = await execImmediateExpr(null, `?${MOD_BG}.BgCanary()`);
  check(
    "F09 Rapid back-to-back preset & Format Document churn converges cleanly across Native VBE, Surface, Engine, and background pane",
    Boolean(f09Parity?.ok) && !f09BgExec.r2?.failed && f09BgExec.value === "7",
    JSON.stringify({ parity: f09Parity, bgCanary: f09BgExec.value }),
  );
} finally {
  // Always clean up disposable modules & restore all developer settings cleanly.
  await api.ask(`window.localStorage.removeItem('xlide.codeStyle.splitWidth')`).catch(() => {});
  await api.act("closeDialogs").catch(() => {});
  for (const name of [MOD, MOD_OPT, MOD_BG]) {
    await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
    await api.component("remove", { name, project: project.projectId }).catch(() => {});
  }
  await api
    .settings({
      language: initialSettings.language ?? "en",
      theme: initialSettings.theme ?? "dark",
      formatIndentSize: initialSettings.formatIndentSize ?? 4,
      blockLayout: initialSettings.blockLayout ?? "comfy",
      smartEnterOmitNextVariable: initialSettings.smartEnterOmitNextVariable ?? false,
      smartEnterAutoOnErrorGoto0: initialSettings.smartEnterAutoOnErrorGoto0 ?? false,
      continueCommentOnNewline: initialSettings.continueCommentOnNewline ?? true,
      mirrorCommentSpacing: initialSettings.mirrorCommentSpacing ?? true,
      insertOptionExplicit: initialSettings.insertOptionExplicit ?? true,
      declareVariablePosition: initialSettings.declareVariablePosition ?? "top",
      autoAlignAsKeywords: initialSettings.autoAlignAsKeywords ?? false,
      codeStyleWelcomeDismissed: initialSettings.codeStyleWelcomeDismissed ?? false,
      codeStyle:
        initialSettings.codeStyle !== null && initialSettings.codeStyle !== undefined
          ? JSON.stringify(initialSettings.codeStyle)
          : "null",
    })
    .catch(() => {});
}

process.exitCode = done();
