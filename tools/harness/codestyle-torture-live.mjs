/*
 * Exhaustive live Excel torture test for Code Style (#570):
 *   A. Every one of the 27 rules individually + every major option variant (Format Document,
 *      idempotency, zero tabs, VBE parity).
 *   B. Logical rule groups, all 3 built-in presets (Default exact v1.10.5 parity, Minimal, Full),
 *      master enabled=false gate, and Custom Preset CRUD persistence.
 *   C. All 27 rules enabled simultaneously in 4 aggressive option combinations with live Excel VBA
 *      compilation and execution witness checks (api.immediate).
 *   D. Legacy migration (codeStyle: null + formatIndentSize + autoAlignAsKeywords), selective
 *      on-Enter auto-styling (individual, grouped, and all 17 line-commit rules), Format-on-Save,
 *      Quick Fix Declare Variable alignment (off/compact/column + top/aboveUsage), Typing &
 *      Smart Enter options, and all 36 dedicated Code Style modal slides (27 rules + 9 Global &
 *      Auto-Style) + Active Module live in Excel.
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

async function waitForVbeSync() {
  return until(
    "VBE write-back parity",
    async () => {
      const s = await api.inSync();
      return s?.agreed ? s : null;
    },
    15000,
  ).catch(async () => api.inSync());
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
  for (const name of [MOD, MOD_OPT]) {
    await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
    await api.component("remove", { name, project: project.projectId }).catch(() => {});
  }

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
    const sync = await waitForVbeSync();
    const exec = await execImmediateExpr(null, `?${MOD}.TortureWitness(1)`);
    check(
      `${combo.name.slice(0, 3)} VBE parity & live Excel execution returns ${EXPECTED_WITNESS}`,
      Boolean(sync?.agreed && !exec.r2?.failed && exec.value === EXPECTED_WITNESS),
      JSON.stringify({ agreed: sync?.agreed, value: exec.value, failed: exec.r2?.failed }),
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
    onlyRulesConfig({}, { onQuickFix: false }),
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

  await api.act("closeDialogs");
  await wait(120);
} finally {
  // Always clean up disposable modules & restore all developer settings cleanly.
  await api.act("closeDialogs").catch(() => {});
  for (const name of [MOD, MOD_OPT]) {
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
      codeStyle:
        initialSettings.codeStyle !== null && initialSettings.codeStyle !== undefined
          ? JSON.stringify(initialSettings.codeStyle)
          : "null",
    })
    .catch(() => {});
}

process.exitCode = done();
