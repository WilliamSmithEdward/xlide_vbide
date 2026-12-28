/*
 * Focused VBA preview slides for all 24 Code Style rules plus all 14 Global & Auto-Style
 * settings (38 dedicated slides total). Clicking any setting label or control in the Code Style
 * modal jumps straight to its own dedicated slide and previews its live effect.
 */

import { alignAsInTextEdits, type AlignAsOptions, type OffsetTextEdit } from "../alignas.js";
import {
  cloneCodeStyleConfig,
  resolveCodeStyleSettings,
  type CodeStyleConfig,
} from "./config.js";
import {
  autoStyleCommittedLine,
  formatVbaCodeStyle,
  type Violation,
} from "./engine.js";

export interface CodeStyleSlide {
  readonly id: string;
  readonly ruleCode: string;
  readonly titleKey: string;
  readonly descriptionKey: string;
  readonly focusRules: readonly string[];
  /** Show whitespace / EOL markers automatically so invisible changes are clear. */
  readonly autoWhitespace?: boolean;
  readonly source: string;
}

export type GlobalSlideSection = "autoStyle" | "formatting" | "typing";

export type GlobalSlideId =
  | "auto-format-on-save"
  | "auto-on-line-commit"
  | "auto-on-quick-fix"
  | "global-indent-width"
  | "global-tab-width"
  | "global-line-ending"
  | "global-hosts"
  | "typing-block-layout"
  | "typing-omit-next-var"
  | "typing-auto-onerror-goto0"
  | "typing-continue-comment"
  | "typing-mirror-comment"
  | "typing-option-explicit"
  | "typing-declare-var-pos";

export interface CodeStyleGlobalSlide {
  readonly id: GlobalSlideId;
  readonly section: GlobalSlideSection;
  readonly titleKey: string;
  readonly descriptionKey: string;
  readonly focusRules: readonly string[];
  readonly autoWhitespace?: boolean;
  /** True when the slide runs on editable VBA source in the sandbox. */
  readonly editable: boolean;
  readonly source: string;
}

export interface GlobalTypingPreviewState {
  readonly blockLayout: "comfy" | "compact";
  readonly smartEnterOmitNextVariable: boolean;
  readonly smartEnterAutoOnErrorGoto0: boolean;
  readonly continueCommentOnNewline: boolean;
  readonly mirrorCommentSpacing: boolean;
  readonly insertOptionExplicit: boolean;
  readonly declareVariablePosition: "top" | "aboveUsage";
}

export interface GlobalSlidePreviewResult {
  readonly before: string;
  readonly after: string;
  readonly changed: boolean;
  readonly appliedRules: readonly string[];
  readonly violations: readonly Violation[];
  readonly safetyRefused?: string | undefined;
}

export const CODE_STYLE_SLIDES: readonly CodeStyleSlide[] = [
  {
    id: "line-endings",
    ruleCode: "line-endings",
    titleKey: "ui.vbide.codestyle.rule.lineEndings.title",
    descriptionKey: "ui.vbide.codestyle.rule.lineEndings.desc",
    focusRules: ["line-endings", "end-of-file"],
    autoWhitespace: true,
    source:
      "Option Explicit\n\nPublic Sub SyncLines()\r\n    Dim total As Long\n    total = 42\r\nEnd Sub\n",
  },
  {
    id: "rem-comments",
    ruleCode: "rem-comments",
    titleKey: "ui.vbide.codestyle.rule.remComments.title",
    descriptionKey: "ui.vbide.codestyle.rule.remComments.desc",
    focusRules: ["rem-comments", "comment-space"],
    source: [
      "Option Explicit",
      "",
      "Rem Calculate quarterly sales total",
      "Public Function SumQuarter(ByVal a As Double, ByVal b As Double) As Double",
      "    Rem Add the two period figures",
      "    SumQuarter = a + b",
      "End Function",
    ].join("\r\n"),
  },
  {
    id: "comment-space",
    ruleCode: "comment-space",
    titleKey: "ui.vbide.codestyle.rule.commentSpace.title",
    descriptionKey: "ui.vbide.codestyle.rule.commentSpace.desc",
    focusRules: ["comment-space"],
    source: [
      "Option Explicit",
      "",
      "'@Folder(\"Reports\")",
      "'Compute net total after discount",
      "Public Function NetTotal(ByVal gross As Double) As Double",
      "    '--- discount tier ---",
      "    'Apply 10% standard rate",
      "    NetTotal = gross * 0.9",
      "End Function",
    ].join("\r\n"),
  },
  {
    id: "let-keyword",
    ruleCode: "let-keyword",
    titleKey: "ui.vbide.codestyle.rule.letKeyword.title",
    descriptionKey: "ui.vbide.codestyle.rule.letKeyword.desc",
    focusRules: ["let-keyword"],
    source: [
      "Option Explicit",
      "",
      "Public Sub InitDefaults()",
      "    Dim rate As Double",
      "    Dim label As String",
      "    Let rate = 0.075",
      "    Let label = \"Standard\"",
      "    Debug.Print label, rate",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "keyword-case",
    ruleCode: "keyword-case",
    titleKey: "ui.vbide.codestyle.rule.keywordCase.title",
    descriptionKey: "ui.vbide.codestyle.rule.keywordCase.desc",
    focusRules: ["keyword-case"],
    source: [
      "option explicit",
      "",
      "public function Classify(byval amount as double) as string",
      "    dim step as long",
      "    for step = 1 to 3 step 1",
      "        if amount > 100 then",
      "            Classify = \"High\"",
      "        elseif amount > 0 then",
      "            Classify = \"Normal\"",
      "        else",
      "            Classify = \"Zero\"",
      "        endif",
      "    next step",
      "end function",
    ].join("\r\n"),
  },
  {
    id: "identifier-case",
    ruleCode: "identifier-case",
    titleKey: "ui.vbide.codestyle.rule.identifierCase.title",
    descriptionKey: "ui.vbide.codestyle.rule.identifierCase.desc",
    focusRules: ["identifier-case"],
    source: [
      "Option Explicit",
      "",
      "Public Sub ExportReport(ByVal itemCount As Long)",
      "    Dim reportSheet As Worksheet",
      "    Set reportSheet = activesheet",
      "    If itemcount > 0 Then",
      "        reportsheet.cells(1, 1).value = cstr(ITEMCOUNT) & vbcrlf",
      "    End If",
      "    Debug.Print err.description",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "numeric-literals",
    ruleCode: "numeric-literals",
    titleKey: "ui.vbide.codestyle.rule.numericLiterals.title",
    descriptionKey: "ui.vbide.codestyle.rule.numericLiterals.desc",
    focusRules: ["numeric-literals"],
    source: [
      "Option Explicit",
      "",
      "Public Sub ShowNumbers()",
      "    Dim mask As Long",
      "    Dim octVal As Long",
      "    Dim ratio As Double",
      "    Dim bigNum As Double",
      "    mask = &h00ff",
      "    octVal = &o077",
      "    ratio = 0.500",
      "    bigNum = 1.234567890123456789",
      "    Debug.Print mask, octVal, ratio, bigNum",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "date-literals",
    ruleCode: "date-literals",
    titleKey: "ui.vbide.codestyle.rule.dateLiterals.title",
    descriptionKey: "ui.vbide.codestyle.rule.dateLiterals.desc",
    focusRules: ["date-literals"],
    source: [
      "Option Explicit",
      "",
      "Public Sub CheckSchedule()",
      "    Dim launchDate As Date",
      "    Dim cutoffTime As Date",
      "    Dim stamp As Date",
      "    launchDate = #2026-01-15#",
      "    cutoffTime = #14:30:00#",
      "    stamp = #Jan 5, 2026 9:05:00 AM#",
      "    Debug.Print launchDate, cutoffTime, stamp",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "statement-form",
    ruleCode: "statement-form",
    titleKey: "ui.vbide.codestyle.rule.statementForm.title",
    descriptionKey: "ui.vbide.codestyle.rule.statementForm.desc",
    focusRules: ["statement-form", "spacing"],
    source: [
      "Option Explicit",
      "",
      "Public Function InRange(ByVal x As Long) As Boolean",
      "    If x => 10 And x =< 20 And x >< 15 Then",
      "        InRange = True",
      "    Else: InRange = False",
      "    End If",
      "    Call RefreshCache()",
      "End Function",
    ].join("\r\n"),
  },
  {
    id: "call-keyword",
    ruleCode: "call-keyword",
    titleKey: "ui.vbide.codestyle.rule.callKeyword.title",
    descriptionKey: "ui.vbide.codestyle.rule.callKeyword.desc",
    focusRules: ["call-keyword"],
    source: [
      "Option Explicit",
      "",
      "Public Sub RunJobs(ByVal name As String, ByVal count As Long)",
      "    Call LogStart(name, count)",
      "    Call UpdateStatus(\"Ready\")",
      "    Call ResetCounters",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "split-statements",
    ruleCode: "split-statements",
    titleKey: "ui.vbide.codestyle.rule.splitStatements.title",
    descriptionKey: "ui.vbide.codestyle.rule.splitStatements.desc",
    focusRules: ["split-statements"],
    source: [
      "Option Explicit",
      "",
      "Public Sub ResetState()",
      "    Dim a As Long",
      "    Dim b As Long",
      "    a = 1: b = 2: Debug.Print a + b",
      "Done: Exit Sub",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "one-declaration-per-line",
    ruleCode: "one-declaration-per-line",
    titleKey: "ui.vbide.codestyle.rule.oneDeclarationPerLine.title",
    descriptionKey: "ui.vbide.codestyle.rule.oneDeclarationPerLine.desc",
    focusRules: ["one-declaration-per-line", "align-declarations"],
    source: [
      "Option Explicit",
      "",
      "Public Sub LoadOrders()",
      "    Dim rowIdx As Long, totalAmt As Double, sheetName As String",
      "    Const MIN_ROWS As Long = 1, MAX_ROWS As Long = 500",
      "    Debug.Print rowIdx, totalAmt, sheetName, MIN_ROWS, MAX_ROWS",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "collapse-if",
    ruleCode: "collapse-if",
    titleKey: "ui.vbide.codestyle.rule.collapseIf.title",
    descriptionKey: "ui.vbide.codestyle.rule.collapseIf.desc",
    focusRules: ["collapse-if"],
    source: [
      "Option Explicit",
      "",
      "Public Sub ValidateSheet(ByVal ws As Worksheet)",
      "    If ws Is Nothing Then",
      "        Exit Sub",
      "    End If",
      "    If ws.ProtectContents Then",
      "        GoTo Cleanup",
      "    End If",
      "    Debug.Print ws.Name",
      "Cleanup:",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "spacing",
    ruleCode: "spacing",
    titleKey: "ui.vbide.codestyle.rule.spacing.title",
    descriptionKey: "ui.vbide.codestyle.rule.spacing.desc",
    focusRules: ["spacing"],
    source: [
      "Option Explicit",
      "",
      "Public Function Compute(ByVal a As Long,ByVal b As Long) As Long",
      "    Dim delta As Long",
      "    delta=-a+b*2",
      "    If(delta>0)And(a<>b)Then",
      "        Compute=delta   +   1",
      "    End If",
      "End Function",
    ].join("\r\n"),
  },
  {
    id: "indent",
    ruleCode: "indent",
    titleKey: "ui.vbide.codestyle.rule.indent.title",
    descriptionKey: "ui.vbide.codestyle.rule.indent.desc",
    focusRules: ["indent"],
    source: [
      "Option Explicit",
      "",
      "Public Type OrderLine",
      "Sku As String",
      "Quantity As Long",
      "End Type",
      "",
      "Public Sub ProcessOrders(ByVal mode As Long)",
      "On Error GoTo Fail",
      "Application.ScreenUpdating = False",
      "#If VBA7 Then",
      "Dim stamp As LongPtr",
      "#End If",
      "'Check mode",
      "Select Case mode",
      "Case 1",
      "Debug.Print \"Fast\"",
      "Case Else",
      "If mode > 1 Then",
      "Debug.Print mode",
      "End If",
      "End Select",
      "Fail:",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "wrap-lines",
    ruleCode: "wrap-lines",
    titleKey: "ui.vbide.codestyle.rule.wrapLines.title",
    descriptionKey: "ui.vbide.codestyle.rule.wrapLines.desc",
    focusRules: ["wrap-lines", "continuation-indent"],
    source: [
      "Option Explicit",
      "",
      "Public Function FormatHeader(ByVal regionName As String, ByVal fiscalQuarter As String, ByVal fiscalYear As Long, ByVal currencyCode As String) As String",
      '    FormatHeader = "Summary [" & regionName & " / " & fiscalQuarter & " " & CStr(fiscalYear) & "] (" & currencyCode & ") - Generated by XLIDE"',
      "End Function",
    ].join("\r\n"),
  },
  {
    id: "continuation-indent",
    ruleCode: "continuation-indent",
    titleKey: "ui.vbide.codestyle.rule.continuationIndent.title",
    descriptionKey: "ui.vbide.codestyle.rule.continuationIndent.desc",
    focusRules: ["continuation-indent"],
    source: [
      "Option Explicit",
      "",
      "Public Function BuildTitle(ByVal prefix As String, _",
      "ByVal regionName As String, _",
      "ByVal fiscalYear As Long _",
      ") As String",
      "    BuildTitle = prefix & \" - \" & _",
      "regionName & \" \" & _",
      "CStr(fiscalYear)",
      "End Function",
    ].join("\r\n"),
  },
  {
    id: "align-declarations",
    ruleCode: "align-declarations",
    titleKey: "ui.vbide.codestyle.rule.alignDeclarations.title",
    descriptionKey: "ui.vbide.codestyle.rule.alignDeclarations.desc",
    focusRules: ["align-declarations"],
    source: [
      "Option Explicit",
      "",
      "Public Sub AllocateBudget()",
      "    Dim i As Long",
      "    Dim reportTitle As String",
      "    Dim totalRevenue As Double",
      "    Dim ws As Worksheet",
      "    Debug.Print i, reportTitle, totalRevenue, ws Is Nothing",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "trailing-comments",
    ruleCode: "trailing-comments",
    titleKey: "ui.vbide.codestyle.rule.trailingComments.title",
    descriptionKey: "ui.vbide.codestyle.rule.trailingComments.desc",
    focusRules: ["trailing-comments", "comment-space"],
    source: [
      "Option Explicit",
      "",
      "Public Sub ConfigureRun()",
      "    Dim rows As Long    ' total input rows",
      "    Dim rate As Double' standard tax rate",
      "    Dim active As Boolean        ' enabled flag",
      "    Debug.Print rows, rate, active",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "trailing-whitespace",
    ruleCode: "trailing-whitespace",
    titleKey: "ui.vbide.codestyle.rule.trailingWhitespace.title",
    descriptionKey: "ui.vbide.codestyle.rule.trailingWhitespace.desc",
    focusRules: ["trailing-whitespace"],
    autoWhitespace: true,
    source: [
      "Option Explicit   ",
      "",
      "Public Sub CleanLines()   ",
      "    Dim x As Long    ",
      "    ",
      "    x = 10   ",
      "End Sub   ",
    ].join("\r\n"),
  },
  {
    id: "blank-lines",
    ruleCode: "blank-lines",
    titleKey: "ui.vbide.codestyle.rule.blankLines.title",
    descriptionKey: "ui.vbide.codestyle.rule.blankLines.desc",
    focusRules: ["blank-lines"],
    source: [
      "",
      "Option Explicit",
      "",
      "",
      "",
      "Public Sub FirstStep()",
      "    Dim x As Long",
      "    x = 1",
      "    If x > 0 Then",
      "        Debug.Print x",
      "    End If",
      "    Debug.Print \"Done\"",
      "End Sub",
      "Public Sub SecondStep()",
      "    Debug.Print 2",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "end-of-file",
    ruleCode: "end-of-file",
    titleKey: "ui.vbide.codestyle.rule.endOfFile.title",
    descriptionKey: "ui.vbide.codestyle.rule.endOfFile.desc",
    focusRules: ["end-of-file"],
    autoWhitespace: true,
    source: [
      "Option Explicit",
      "",
      "Public Sub Finish()",
      "    Debug.Print \"OK\"",
      "End Sub",
      "",
      "",
      "",
    ].join("\r\n"),
  },
  {
    id: "max-line-length",
    ruleCode: "max-line-length",
    titleKey: "ui.vbide.codestyle.rule.maxLineLength.title",
    descriptionKey: "ui.vbide.codestyle.rule.maxLineLength.desc",
    focusRules: ["max-line-length", "wrap-lines"],
    source: [
      "Option Explicit",
      "",
      "Public Sub LogAudit()",
      '    Dim note As String: note = "Quarterly reconciliation completed for North America, EMEA, and APAC ledgers with zero open discrepancies across all accounts"',
      "    Debug.Print note",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "suppression-directive",
    ruleCode: "suppression-directive",
    titleKey: "ui.vbide.codestyle.rule.suppressionDirective.title",
    descriptionKey: "ui.vbide.codestyle.rule.suppressionDirective.desc",
    focusRules: ["suppression-directive", "spacing"],
    source: [
      "Option Explicit",
      "",
      "Public Sub CustomMatrix()",
      "    Dim a As Long",
      "    Dim b As Long",
      "    '@prettyvba-ignore-next-line: spacing -- keep tight matrix layout",
      "    a=1+2",
      "    '@prettyvba-ignore: unknown-rule-name",
      "    b = 3 + 4",
      "End Sub",
    ].join("\r\n"),
  },
];

const SLIDE_INDEX_BY_RULE = new Map<string, number>(
  CODE_STYLE_SLIDES.map((slide, idx) => [slide.ruleCode, idx]),
);

/** Returns the slide index matching a rule code, or 0 if not found. */
export function slideIndexForRule(ruleCode: string): number {
  return SLIDE_INDEX_BY_RULE.get(ruleCode) ?? 0;
}

export const CODE_STYLE_GLOBAL_SLIDES: readonly CodeStyleGlobalSlide[] = [
  // Section 1: Auto-Style Triggers (3 slides)
  {
    id: "auto-format-on-save",
    section: "autoStyle",
    titleKey: "ui.vbide.codestyle.auto.formatOnSave",
    descriptionKey: "ui.vbide.codestyle.auto.formatOnSaveDesc",
    focusRules: ["indent", "keyword-case", "spacing"],
    editable: true,
    source: [
      "option explicit",
      "",
      "public sub SaveSummary()",
      "dim total as double",
      "total=10+25",
      "if total>0 then",
      "debug.print total",
      "end if",
      "end sub",
    ].join("\r\n"),
  },
  {
    id: "auto-on-line-commit",
    section: "autoStyle",
    titleKey: "ui.vbide.codestyle.auto.onLineCommit",
    descriptionKey: "ui.vbide.codestyle.auto.onLineCommitDesc",
    focusRules: ["spacing", "keyword-case", "align-declarations"],
    editable: false,
    source: [
      "Option Explicit",
      "",
      "Public Sub OnEnterDemo()",
      "    Rem calculate subtotal",
      "    'apply discount",
      "    Dim i As Long",
      "    dim totalAmt as double, taxRate as double",
      "    let totalamt=100+&h0a'raw total   ",
      "    Dim stamp As Date",
      "    stamp = #01/05/2026#",
      "    If totalAmt => 50 Then",
      "        Call NotifyDone()",
      "    End If",
      "    i = 1: totalAmt = totalAmt + i",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "auto-on-quick-fix",
    section: "autoStyle",
    titleKey: "ui.vbide.codestyle.auto.onQuickFix",
    descriptionKey: "ui.vbide.codestyle.auto.onQuickFixDesc",
    focusRules: ["align-declarations"],
    editable: false,
    source: [
      "Option Explicit",
      "",
      "Public Sub CalculateInvoice()",
      "    Dim i As Long",
      "    Dim customerName As String",
      "    grandTotal = 42.5",
      "    Debug.Print i, customerName, grandTotal",
      "End Sub",
    ].join("\r\n"),
  },

  // Section 2: Global Formatting Options (4 slides)
  {
    id: "global-indent-width",
    section: "formatting",
    titleKey: "ui.vbide.settings.indentSize.label",
    descriptionKey: "ui.vbide.settings.indentSize.description",
    focusRules: ["indent"],
    autoWhitespace: true,
    editable: true,
    source: [
      "Option Explicit",
      "",
      "Public Sub ProcessBatch(ByVal count As Long)",
      "Dim i As Long",
      "If count > 0 Then",
      "For i = 1 To count",
      "Debug.Print i",
      "Next i",
      "End If",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "global-tab-width",
    section: "formatting",
    titleKey: "ui.vbide.codestyle.global.tabWidth",
    descriptionKey: "ui.vbide.codestyle.global.tabWidthDesc",
    focusRules: ["continuation-indent", "trailing-comments", "max-line-length"],
    autoWhitespace: true,
    editable: true,
    source: [
      "Option Explicit",
      "",
      "Public Sub CheckColumns()",
      "    Dim itemId As String\t' column stop follows tab width",
      "    itemId = \"Batch \" & _",
      "\t\"completed\"\t' trailing note after tab",
      "    Debug.Print itemId",
      "End Sub",
    ].join("\r\n"),
  },
  {
    id: "global-line-ending",
    section: "formatting",
    titleKey: "ui.vbide.codestyle.global.lineEnding",
    descriptionKey: "ui.vbide.codestyle.global.lineEndingDesc",
    focusRules: ["line-endings", "end-of-file"],
    autoWhitespace: true,
    editable: true,
    source:
      "Option Explicit\n\nPublic Sub SyncLines()\r\n    Dim total As Long\n    total = 42\r\nEnd Sub\n",
  },
  {
    id: "global-hosts",
    section: "formatting",
    titleKey: "ui.vbide.codestyle.global.hosts",
    descriptionKey: "ui.vbide.codestyle.global.hostsDesc",
    focusRules: ["identifier-case"],
    editable: true,
    source: [
      "Option Explicit",
      "",
      "Public Sub CrossHostRefs()",
      "    Dim ws As worksheet",
      "    Dim doc As document",
      "    Dim pres As presentation",
      "    Set ws = activesheet",
      "    Set doc = activedocument",
      "    Set pres = activepresentation",
      "    docmd.Beep",
      "End Sub",
    ].join("\r\n"),
  },

  // Section 3: Typing & Smart Enter Style (7 slides)
  {
    id: "typing-block-layout",
    section: "typing",
    titleKey: "ui.vbide.settings.blockLayout.label",
    descriptionKey: "ui.vbide.settings.blockLayout.description",
    focusRules: [],
    autoWhitespace: true,
    editable: false,
    source: "",
  },
  {
    id: "typing-omit-next-var",
    section: "typing",
    titleKey: "ui.vbide.settings.smartEnterOmitNextVariable.label",
    descriptionKey: "ui.vbide.settings.smartEnterOmitNextVariable.description",
    focusRules: [],
    editable: false,
    source: "",
  },
  {
    id: "typing-auto-onerror-goto0",
    section: "typing",
    titleKey: "ui.vbide.settings.smartEnterAutoOnErrorGoto0.label",
    descriptionKey: "ui.vbide.settings.smartEnterAutoOnErrorGoto0.description",
    focusRules: [],
    editable: false,
    source: "",
  },
  {
    id: "typing-continue-comment",
    section: "typing",
    titleKey: "ui.vbide.settings.continueComment.label",
    descriptionKey: "ui.vbide.settings.continueComment.description",
    focusRules: [],
    autoWhitespace: true,
    editable: false,
    source: "",
  },
  {
    id: "typing-mirror-comment",
    section: "typing",
    titleKey: "ui.vbide.settings.mirrorComment.label",
    descriptionKey: "ui.vbide.settings.mirrorComment.description",
    focusRules: [],
    autoWhitespace: true,
    editable: false,
    source: "",
  },
  {
    id: "typing-option-explicit",
    section: "typing",
    titleKey: "ui.vbide.settings.optionExplicit.label",
    descriptionKey: "ui.vbide.settings.optionExplicit.description",
    focusRules: [],
    editable: false,
    source: "",
  },
  {
    id: "typing-declare-var-pos",
    section: "typing",
    titleKey: "ui.vbide.settings.declareVariablePosition.label",
    descriptionKey: "ui.vbide.settings.declareVariablePosition.description",
    focusRules: ["align-declarations"],
    editable: false,
    source: [
      "Option Explicit",
      "",
      "Public Sub ComputeInvoice(ByVal rate As Double)",
      "    Dim i As Long",
      "    Dim customerName As String",
      "    customerName = \"Contoso\"",
      "    totalAmt = rate * 100",
      "    Debug.Print i, customerName, totalAmt",
      "End Sub",
    ].join("\r\n"),
  },
];

const SLIDE_INDEX_BY_GLOBAL = new Map<GlobalSlideId, number>(
  CODE_STYLE_GLOBAL_SLIDES.map((slide, idx) => [slide.id, CODE_STYLE_SLIDES.length + idx]),
);

/** Returns the unified slide index for a Global & Auto-Style setting slide. */
export function slideIndexForGlobal(id: GlobalSlideId): number {
  return SLIDE_INDEX_BY_GLOBAL.get(id) ?? CODE_STYLE_SLIDES.length;
}

/** Returns the Global & Auto-Style slide at unified `index`, or null when `index` is a rule or active-module slide. */
export function globalSlideAt(index: number): CodeStyleGlobalSlide | null {
  const offset = index - CODE_STYLE_SLIDES.length;
  if (offset < 0 || offset >= CODE_STYLE_GLOBAL_SLIDES.length) return null;
  return CODE_STYLE_GLOBAL_SLIDES[offset] ?? null;
}

function applyOffsetEdits(source: string, edits: readonly OffsetTextEdit[]): string {
  const ordered = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
  let out = "";
  let cursor = 0;
  for (const edit of ordered) {
    out += source.slice(cursor, edit.start);
    out += edit.text;
    cursor = edit.end;
  }
  out += source.slice(cursor);
  return out;
}

function previewQuickFixAlignOpts(
  config: CodeStyleConfig,
): Pick<AlignAsOptions, "style" | "minGap" | "maxColumn"> | null {
  if (!config.enabled || !config.autoStyle.onQuickFix) return null;
  const resolved = resolveCodeStyleSettings(config);
  const alignRule = resolved.rules["align-declarations"];
  if (!alignRule) return null;
  const style = alignRule["style"] === "column" ? "column" : "compact";
  const minGap = typeof alignRule["min-gap"] === "number" ? alignRule["min-gap"] : 1;
  const maxColumn = typeof alignRule["max-column"] === "number" ? alignRule["max-column"] : 0;
  return { style, minGap, maxColumn };
}

/** Evaluates a live preview for any of the 14 Global & Auto-Style slides. */
export function evaluateGlobalSlidePreview(
  slide: CodeStyleGlobalSlide,
  sourceOverride: string | null,
  config: CodeStyleConfig,
  typing: GlobalTypingPreviewState,
): GlobalSlidePreviewResult {
  const source = sourceOverride ?? slide.source;
  const unit = " ".repeat(Math.min(8, Math.max(1, config.indentWidth)));

  switch (slide.id) {
    case "auto-format-on-save": {
      if (!config.enabled || !config.autoStyle.formatOnSave) {
        return {
          before: source,
          after: source,
          changed: false,
          appliedRules: [],
          violations: [],
        };
      }
      const res = formatVbaCodeStyle(source, config, { forceSpaces: true });
      return {
        before: source,
        after: res.output,
        changed: res.changed,
        appliedRules: res.appliedRules,
        violations: res.violations,
        safetyRefused: res.safetyRefused,
      };
    }

    case "auto-on-line-commit": {
      if (
        !config.enabled ||
        !config.autoStyle.onLineCommit ||
        config.autoStyle.lineCommitRules.length === 0
      ) {
        return {
          before: source,
          after: source,
          changed: false,
          appliedRules: [],
          violations: [],
        };
      }
      const eol = source.includes("\r\n") ? "\r\n" : "\n";
      const lines = source.split(/\r?\n/);
      const resolved = resolveCodeStyleSettings(config);
      const activeCommit = config.autoStyle.lineCommitRules.filter(
        (code) => resolved.rules[code] !== undefined,
      );
      let lineNum = 4; // Start on the first procedure body line.
      let guard = 0;
      while (lineNum < lines.length && guard < lines.length + 32) {
        guard++;
        const raw = lines[lineNum - 1] ?? "";
        if (raw.trim().length === 0 || /^end\s+sub$/i.test(raw.trim())) {
          lineNum++;
          continue;
        }
        const patch = autoStyleCommittedLine(lines.join(eol), lineNum, config);
        if (patch) {
          const replacement = patch.text.split(/\r?\n/);
          lines.splice(patch.startLine - 1, patch.endLine - patch.startLine + 1, ...replacement);
          lineNum = Math.max(lineNum + 1, patch.startLine + replacement.length);
        } else {
          lineNum++;
        }
      }
      const after = lines.join(eol);
      return {
        before: source,
        after,
        changed: after !== source,
        appliedRules: after !== source ? activeCommit : [],
        violations: [],
      };
    }

    case "auto-on-quick-fix": {
      const marker = "    Dim customerName As String\r\n";
      const insertAt = source.indexOf(marker) + marker.length;
      const baseEdit: OffsetTextEdit = {
        start: insertAt,
        end: insertAt,
        text: "    Dim grandTotal As Double\r\n",
      };
      const alignOpts = previewQuickFixAlignOpts(config);
      const edits = alignOpts ? alignAsInTextEdits(source, [baseEdit], alignOpts) : [baseEdit];
      const after = applyOffsetEdits(source, edits);
      return {
        before: source,
        after,
        changed: after !== source,
        appliedRules: alignOpts ? ["align-declarations"] : [],
        violations: [],
      };
    }

    case "global-indent-width":
    case "global-tab-width":
    case "global-hosts": {
      const res = formatVbaCodeStyle(source, config, { forceSpaces: true });
      return {
        before: source,
        after: res.output,
        changed: res.changed,
        appliedRules: res.appliedRules,
        violations: res.violations,
        safetyRefused: res.safetyRefused,
      };
    }

    case "global-line-ending": {
      if (!config.enabled) {
        return {
          before: source,
          after: source,
          changed: false,
          appliedRules: [],
          violations: [],
        };
      }
      // Show how the configured global lineEnding resolves mixed line endings in the module.
      const previewCfg = cloneCodeStyleConfig(config);
      previewCfg.rules["line-endings"] = { enabled: true };
      const res = formatVbaCodeStyle(source, previewCfg, { forceSpaces: true });
      return {
        before: source,
        after: res.output,
        changed: res.changed,
        appliedRules: res.appliedRules,
        violations: res.violations,
        safetyRefused: res.safetyRefused,
      };
    }

    case "typing-block-layout": {
      const before = [
        "Public Sub CalculateTotals()",
        `${unit}If total > 0 Then`,
        `${unit}${unit}Debug.Print total`,
      ].join("\r\n");
      const after =
        typing.blockLayout === "comfy"
          ? [
              "Public Sub CalculateTotals()",
              unit,
              `${unit}If total > 0 Then`,
              `${unit}${unit}`,
              `${unit}${unit}Debug.Print total`,
              `${unit}${unit}`,
              `${unit}End If`,
              unit,
              "End Sub",
            ].join("\r\n")
          : [
              "Public Sub CalculateTotals()",
              `${unit}If total > 0 Then`,
              `${unit}${unit}Debug.Print total`,
              `${unit}End If`,
              "End Sub",
            ].join("\r\n");
      return {
        before,
        after,
        changed: after !== before,
        appliedRules: [],
        violations: [],
      };
    }

    case "typing-omit-next-var": {
      const nextIdx = typing.smartEnterOmitNextVariable ? "Next" : "Next rowIdx";
      const nextItem = typing.smartEnterOmitNextVariable ? "Next" : "Next item";
      const before = [
        "Public Sub WalkItems(ByVal items As Collection)",
        `${unit}For rowIdx = 1 To 10`,
        `${unit}${unit}Debug.Print rowIdx`,
        `${unit}For Each item In items`,
        `${unit}${unit}Debug.Print item`,
        "End Sub",
      ].join("\r\n");
      const after = [
        "Public Sub WalkItems(ByVal items As Collection)",
        `${unit}For rowIdx = 1 To 10`,
        `${unit}${unit}Debug.Print rowIdx`,
        `${unit}${nextIdx}`,
        `${unit}For Each item In items`,
        `${unit}${unit}Debug.Print item`,
        `${unit}${nextItem}`,
        "End Sub",
      ].join("\r\n");
      return {
        before,
        after,
        changed: after !== before,
        appliedRules: [],
        violations: [],
      };
    }

    case "typing-auto-onerror-goto0": {
      const before = [
        "Public Sub TryLookup()",
        `${unit}On Error Resume Next`,
        unit,
        "End Sub",
      ].join("\r\n");
      const after = typing.smartEnterAutoOnErrorGoto0
        ? [
            "Public Sub TryLookup()",
            `${unit}On Error Resume Next`,
            unit,
            `${unit}On Error GoTo 0`,
            "End Sub",
          ].join("\r\n")
        : before;
      return {
        before,
        after,
        changed: after !== before,
        appliedRules: [],
        violations: [],
      };
    }

    case "typing-continue-comment": {
      const before = [
        "Public Sub BuildReport()",
        `${unit}' Summarize monthly revenue`,
        unit,
        "End Sub",
      ].join("\r\n");
      const continued = typing.mirrorCommentSpacing ? `${unit}' ` : `${unit}'`;
      const after = typing.continueCommentOnNewline
        ? [
            "Public Sub BuildReport()",
            `${unit}' Summarize monthly revenue`,
            continued,
            "End Sub",
          ].join("\r\n")
        : before;
      return {
        before,
        after,
        changed: after !== before,
        appliedRules: [],
        violations: [],
      };
    }

    case "typing-mirror-comment": {
      const before = [
        "Public Sub BuildReport()",
        `${unit}'    Step 1: validate input rows`,
        unit,
        "End Sub",
      ].join("\r\n");
      let continuedLine = unit;
      if (typing.continueCommentOnNewline) {
        continuedLine = typing.mirrorCommentSpacing ? `${unit}'    ` : `${unit}'`;
      }
      const after = [
        "Public Sub BuildReport()",
        `${unit}'    Step 1: validate input rows`,
        continuedLine,
        "End Sub",
      ].join("\r\n");
      return {
        before,
        after,
        changed: after !== before,
        appliedRules: [],
        violations: [],
      };
    }

    case "typing-option-explicit": {
      const before = "";
      const after = typing.insertOptionExplicit ? "Option Explicit\r\n" : "";
      return {
        before,
        after,
        changed: after !== before,
        appliedRules: [],
        violations: [],
      };
    }

    case "typing-declare-var-pos": {
      const topMarker = "    Dim customerName As String\r\n";
      const usageMarker = "    totalAmt = rate * 100";
      const insertAt =
        typing.declareVariablePosition === "aboveUsage"
          ? source.indexOf(usageMarker)
          : source.indexOf(topMarker) + topMarker.length;
      const baseEdit: OffsetTextEdit = {
        start: insertAt,
        end: insertAt,
        text: "    Dim totalAmt As Double\r\n",
      };
      const alignOpts = previewQuickFixAlignOpts(config);
      const edits = alignOpts ? alignAsInTextEdits(source, [baseEdit], alignOpts) : [baseEdit];
      const after = applyOffsetEdits(source, edits);
      return {
        before: source,
        after,
        changed: after !== source,
        appliedRules: alignOpts ? ["align-declarations"] : [],
        violations: [],
      };
    }
  }
}
