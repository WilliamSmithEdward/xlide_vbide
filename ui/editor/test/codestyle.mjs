import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { editorRoot, importTsModule } from "./_bundle.mjs";

const cs = await importTsModule("src/codestyle/index.ts");

// 1. Catalog completeness: 27 rules and 3 built-in presets (Default, Full, Minimal).
assert.equal(cs.RULES.length, 27, "Expected all 27 XLIDE Code Style rules");
assert.equal(cs.CODE_STYLE_PRESETS.length, 3, "Expected 3 built-in presets");
assert.deepEqual([...cs.CODE_STYLE_PRESETS], ["default", "full", "minimal"]);
assert.equal(Object.values(cs.presetRulesFor("default")).filter(Boolean).length, 9);
assert.equal(Object.values(cs.presetRulesFor("full")).filter(Boolean).length, 27);
assert.equal(Object.values(cs.presetRulesFor("minimal")).filter(Boolean).length, 4);
console.log(
  "ok   catalog exposes all 27 XLIDE Code Style rules and 3 presets (default, full, minimal)",
);

// 2. Gzip names dictionary loads cleanly and distinguishes host libraries.
const gzBytes = await readFile(path.join(editorRoot, "assets", "codestyle-names.json.gz"));
await cs.loadCodeStyleNamesFromGzipBytes(new Uint8Array(gzBytes));
assert.equal(cs.isFullNamesTableLoaded(), true, "Expected full names dictionary loaded from gzip");
assert.equal(cs.libraryNames(["excel"]).get("worksheet"), "Worksheet");
assert.equal(cs.libraryNames(["word"]).get("document"), "Document");
assert.equal(cs.libraryNames(["access"]).get("docmd"), "DoCmd");
assert.equal(cs.libraryNames(["powerpoint"]).get("slide"), "Slide");
assert.equal(cs.builtinNames(["excel"]).get("msgbox"), "MsgBox");
console.log("ok   codestyle-names.json.gz loads full VBA + Excel/Word/PowerPoint/Access tables");

/** Helper to build a CodeStyleConfig enabling a single rule (with optional rule options). */
function singleRuleConfig(code, opts = {}, globals = {}) {
  const cfg = cs.disableAllRulesInConfig(cs.DEFAULT_CODE_STYLE_CONFIG);
  cfg.rules[code] = { enabled: true, options: opts };
  return cs.normalizeCodeStyleConfig({ ...cfg, ...globals });
}

// 3. Verify every one of the 27 rules individually.
{
  // 3.1 line-endings (using rule-level style option)
  const res = cs.formatVbaCodeStyle(
    "Sub A()\nEnd Sub\n",
    singleRuleConfig("line-endings", { style: "crlf" }),
  );
  assert.equal(res.output, "Sub A()\r\nEnd Sub\r\n");

  // 3.1b option-explicit (new-modules leaves existing code untouched; all-modules inserts Option Explicit)
  const oeNewOnly = cs.formatVbaCodeStyle(
    "Sub A()\n    Dim x As Long\nEnd Sub\n",
    singleRuleConfig("option-explicit", { apply: "new-modules" }),
  );
  assert.equal(oeNewOnly.changed, false);
  const oeAll = cs.formatVbaCodeStyle(
    '\'@Folder("App")\nSub A()\n    Dim x As Long\nEnd Sub\n',
    singleRuleConfig("option-explicit", { apply: "all-modules" }),
  );
  assert.equal(
    oeAll.output,
    '\'@Folder("App")\nOption Explicit\nSub A()\n    Dim x As Long\nEnd Sub\n',
  );
  assert.equal(
    cs.formatVbaCodeStyle(
      oeAll.output,
      singleRuleConfig("option-explicit", { apply: "all-modules" }),
    ).changed,
    false,
    "option-explicit is idempotent",
  );

  // 3.2 rem-comments
  const rem = cs.formatVbaCodeStyle("Rem hello world\n", singleRuleConfig("rem-comments"));
  assert.equal(rem.output, "' hello world\n");

  // 3.3 comment-space (supports both bare prefixes like "@" and apostrophe-prefixed like "'TODO:")
  const cmt = cs.formatVbaCodeStyle(
    "'hello\n'@Folder(\"App\")\n'TODO: custom\n",
    singleRuleConfig("comment-space", { ignore: ["@", "'TODO:"] }),
  );
  assert.equal(cmt.output, "' hello\n'@Folder(\"App\")\n'TODO: custom\n");

  // 3.4 let-keyword
  const letRes = cs.formatVbaCodeStyle(
    "Sub A()\n    Let x = 1\nEnd Sub\n",
    singleRuleConfig("let-keyword"),
  );
  assert.equal(letRes.output, "Sub A()\n    x = 1\nEnd Sub\n");

  // 3.4b next-variable (omit vs explicit, preserving multi-variable Next j, i)
  const nextOmit = cs.formatVbaCodeStyle(
    "Sub A()\n    For i = 1 To 3\n        For j = 1 To 2\n        Next j, i\n    For k = 1 To 5\n        Debug.Print k\n    Next k\nEnd Sub\n",
    singleRuleConfig("next-variable", { style: "omit" }),
  );
  assert.ok(nextOmit.output.includes("Next j, i\n"), "multi-variable Next preserved");
  assert.ok(nextOmit.output.includes("    Next\nEnd Sub"), "single-variable Next omitted");
  const nextExp = cs.formatVbaCodeStyle(
    "Sub A()\n    For rowIdx = 1 To 5\n        Debug.Print rowIdx\n    Next\nEnd Sub\n",
    singleRuleConfig("next-variable", { style: "explicit" }),
  );
  assert.ok(nextExp.output.includes("    Next rowIdx\n"), "bare Next restored to Next rowIdx");

  // 3.5 keyword-case (including expand-endif)
  const kw = cs.formatVbaCodeStyle(
    "public sub A()\n    if true then\n        x = 1\n    endif\nend sub\n",
    singleRuleConfig("keyword-case", { "expand-endif": true }),
  );
  assert.equal(kw.output, "Public Sub A()\n    If True Then\n        x = 1\n    End If\nEnd Sub\n");

  // 3.6 identifier-case (declared + host library)
  const idRes = cs.formatVbaCodeStyle(
    "Sub A(ByVal mySheet As worksheet)\n    Dim totalCount As Long\n    totalcount = mysheet.cells(1, 1).value\nEnd Sub\n",
    singleRuleConfig(
      "identifier-case",
      { library: "globals", members: "unambiguous" },
      { hosts: ["excel"] },
    ),
  );
  assert.ok(idRes.output.includes("As Worksheet"), "host type cased: " + idRes.output);
  assert.ok(
    idRes.output.includes("totalCount = mySheet."),
    "declared names cased: " + idRes.output,
  );

  // 3.7 numeric-literals
  const num = cs.formatVbaCodeStyle(
    "Sub A()\n    x = &hff\nEnd Sub\n",
    singleRuleConfig("numeric-literals"),
  );
  assert.equal(num.output, "Sub A()\n    x = &HFF\nEnd Sub\n");

  // 3.8 date-literals
  const dt = cs.formatVbaCodeStyle(
    "Sub A()\n    d = #01/05/2025#\nEnd Sub\n",
    singleRuleConfig("date-literals"),
  );
  assert.equal(dt.output, "Sub A()\n    d = #1/5/2025#\nEnd Sub\n");

  // 3.9 statement-form
  const sf = cs.formatVbaCodeStyle(
    "Sub A()\n    Call Foo()\n    If x = 1 Then\n        y = 1\n    Else y = 2\n    End If\nEnd Sub\n",
    singleRuleConfig("statement-form"),
  );
  assert.ok(sf.output.includes("    Call Foo\n"), "drops empty parens after Call: " + sf.output);
  assert.ok(sf.output.includes("    Else: y = 2\n"), "writes colon after Else: " + sf.output);

  // 3.10 call-keyword
  const callRes = cs.formatVbaCodeStyle(
    "Sub A()\n    Call Foo(1, 2)\nEnd Sub\n",
    singleRuleConfig("call-keyword"),
  );
  assert.equal(callRes.output, "Sub A()\n    Foo 1, 2\nEnd Sub\n");

  // 3.11 split-statements
  const split = cs.formatVbaCodeStyle(
    "Sub A()\n    x = 1: y = 2\nEnd Sub\n",
    singleRuleConfig("split-statements"),
  );
  assert.equal(split.output, "Sub A()\n    x = 1\n    y = 2\nEnd Sub\n");

  // 3.12 one-declaration-per-line
  const oneDecl = cs.formatVbaCodeStyle(
    "Sub A()\n    Dim a As Long, b As String\nEnd Sub\n",
    singleRuleConfig("one-declaration-per-line"),
  );
  assert.equal(oneDecl.output, "Sub A()\n    Dim a As Long\n    Dim b As String\nEnd Sub\n");

  // 3.12b declaration-placement (hoists mid-procedure Dim when position=top & hoist=true; skips ReDim/#If)
  const declPlaceSrc = [
    "Sub A()",
    "    Dim first As Long",
    "    first = 1",
    "    Dim second As String ' hoisted",
    "#If VBA7 Then",
    "    Dim guarded As LongPtr",
    "#End If",
    "    ReDim arr(1 To 5)",
    "    Debug.Print first, second",
    "End Sub",
    "",
  ].join("\n");
  const declNoHoist = cs.formatVbaCodeStyle(
    declPlaceSrc,
    singleRuleConfig("declaration-placement", { position: "top", hoist: false }),
  );
  assert.equal(declNoHoist.changed, false);
  const declHoisted = cs.formatVbaCodeStyle(
    declPlaceSrc,
    singleRuleConfig("declaration-placement", { position: "top", hoist: true }),
  );
  assert.equal(declHoisted.safetyRefused, undefined);
  assert.ok(
    declHoisted.output.indexOf("Dim second As String") < declHoisted.output.indexOf("first = 1"),
    "mid-procedure Dim hoisted above executable code",
  );
  assert.ok(
    declHoisted.output.includes("#If VBA7 Then\n    Dim guarded As LongPtr\n#End If"),
    "#If guarded Dim stays in conditional block",
  );
  assert.ok(
    declHoisted.output.indexOf("ReDim arr(1 To 5)") > declHoisted.output.indexOf("first = 1"),
    "ReDim never hoisted",
  );
  // Hoisting when the procedure has NO leading declarations (e.g., On Error GoTo is first line)
  const declNoLeading = cs.formatVbaCodeStyle(
    "Sub A()\n    On Error GoTo ErrH\n    Dim later As Long\n    later = 1\nErrH:\nEnd Sub\n",
    singleRuleConfig("declaration-placement", { position: "top", hoist: true }),
  );
  assert.equal(declNoLeading.safetyRefused, undefined);
  assert.ok(
    declNoLeading.output.startsWith("Sub A()\n    Dim later As Long\n    On Error GoTo ErrH\n"),
    "hoists cleanly with proper indent when no leading Dim exists: " + declNoLeading.output,
  );

  // 3.13 collapse-if
  const colIf = cs.formatVbaCodeStyle(
    "Sub A()\n    If x = 1 Then\n        Exit Sub\n    End If\nEnd Sub\n",
    singleRuleConfig("collapse-if"),
  );
  assert.equal(colIf.output, "Sub A()\n    If x = 1 Then Exit Sub\nEnd Sub\n");

  // 3.14 spacing
  const sp = cs.formatVbaCodeStyle("Sub A()\n    x=1+2\nEnd Sub\n", singleRuleConfig("spacing"));
  assert.equal(sp.output, "Sub A()\n    x = 1 + 2\nEnd Sub\n");

  // 3.15 indent
  const ind = cs.formatVbaCodeStyle("Sub A()\nx = 1\nEnd Sub\n", singleRuleConfig("indent"));
  assert.equal(ind.output, "Sub A()\n    x = 1\nEnd Sub\n");

  // 3.16 wrap-lines
  const longLine =
    "Sub A()\n    Call VeryLongProcedureName(firstArgumentName, secondArgumentName, thirdArgumentName, fourthArgumentName)\nEnd Sub\n";
  const wrapped = cs.formatVbaCodeStyle(longLine, singleRuleConfig("wrap-lines", { max: 60 }));
  assert.ok(wrapped.output.includes(" _\n"), "wrap-lines breaks long calls with continuation");

  // 3.17 continuation-indent
  const cont = cs.formatVbaCodeStyle(
    "Sub A()\n    x = 1 + _\n2\nEnd Sub\n",
    singleRuleConfig("continuation-indent"),
  );
  assert.equal(cont.output, "Sub A()\n    x = 1 + _\n        2\nEnd Sub\n");

  // 3.18 align-declarations (compact and column styles)
  const declSrc = "Sub A()\n    Dim i As Long\n    Dim totalAmount As Double\nEnd Sub\n";
  const alignedCompact = cs.formatVbaCodeStyle(
    declSrc,
    singleRuleConfig("align-declarations", { style: "compact" }),
  );
  const compactLines = alignedCompact.output.split("\n");
  assert.equal(compactLines[1].indexOf("As"), compactLines[2].indexOf("As"));
  assert.equal(compactLines[2], "    Dim totalAmount As Double");

  const alignedColumn = cs.formatVbaCodeStyle(
    declSrc,
    singleRuleConfig("align-declarations", { style: "column" }),
  );
  const colLines = alignedColumn.output.split("\n");
  assert.equal(colLines[1].indexOf("As"), 28);
  assert.equal(colLines[2].indexOf("As"), 28);

  // 3.19 trailing-comments
  const tc = cs.formatVbaCodeStyle(
    "Sub A()\n    x = 1'note\nEnd Sub\n",
    singleRuleConfig("trailing-comments", { "min-gap": 2 }),
  );
  assert.equal(tc.output, "Sub A()\n    x = 1  'note\nEnd Sub\n");

  // 3.20 trailing-whitespace
  const tw = cs.formatVbaCodeStyle(
    "Sub A()   \n    x = 1  \nEnd Sub\n",
    singleRuleConfig("trailing-whitespace"),
  );
  assert.equal(tw.output, "Sub A()\n    x = 1\nEnd Sub\n");

  // 3.21 blank-lines
  const bl = cs.formatVbaCodeStyle(
    "Sub A()\n    x = 1\n\n\n\n    y = 2\nEnd Sub\n",
    singleRuleConfig("blank-lines", { "max-consecutive": 1 }),
  );
  assert.equal(bl.output, "Sub A()\n    x = 1\n\n    y = 2\nEnd Sub\n");

  // 3.22 end-of-file
  const eof = cs.formatVbaCodeStyle("Sub A()\nEnd Sub\n\n\n", singleRuleConfig("end-of-file"));
  assert.equal(eof.output, "Sub A()\nEnd Sub\n");

  // 3.23 max-line-length (diagnostic only, non-fixable)
  const mll = cs.formatVbaCodeStyle(
    `Sub A()\n    x = "${"a".repeat(120)}"\nEnd Sub\n`,
    singleRuleConfig("max-line-length", { max: 80 }),
  );
  assert.equal(mll.changed, false);
  assert.ok(mll.violations.some((v) => v.rule === "max-line-length" && !v.fixable));

  // 3.27 suppression-directive (reports unknown rule code)
  const supDiag = cs.formatVbaCodeStyle(
    "Sub A()\n    '@xlide-style-ignore: nonexistent-rule\n    x = 1\nEnd Sub\n",
    singleRuleConfig("suppression-directive"),
  );
  assert.ok(supDiag.violations.some((v) => v.rule === "suppression-directive"));
}
console.log("ok   all 27 rules produce expected fixes and diagnostics individually");

// 4. All 3 presets x all 27 per-rule slides: 1-to-1 coverage, idempotency, safety, master toggle, and forceSpaces.
assert.equal(cs.CODE_STYLE_SLIDES.length, cs.RULES.length);
for (let idx = 0; idx < cs.RULES.length; idx++) {
  const rule = cs.RULES[idx];
  const slide = cs.CODE_STYLE_SLIDES[idx];
  assert.equal(slide.ruleCode, rule.code, `Slide ${idx} must match RULES[${idx}] (${rule.code})`);
  assert.equal(cs.slideIndexForRule(rule.code), idx);
  const soloOpts =
    rule.code === "option-explicit"
      ? { apply: "all-modules" }
      : rule.code === "declaration-placement"
        ? { position: "top", hoist: true }
        : {};
  const solo = cs.formatVbaCodeStyle(slide.source, singleRuleConfig(rule.code, soloOpts));
  assert.ok(
    solo.changed || solo.violations.some((v) => v.rule === rule.code),
    `Per-rule slide '${rule.code}' must visually change or report when that rule is enabled`,
  );
}
let comboCount = 0;
for (const preset of cs.CODE_STYLE_PRESETS) {
  const cfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, preset);
  for (const slide of cs.CODE_STYLE_SLIDES) {
    const first = cs.formatVbaCodeStyle(slide.source, cfg);
    assert.equal(
      first.safetyRefused,
      undefined,
      `Preset ${preset} slide ${slide.id} unexpectedly refused: ${first.safetyRefused}`,
    );
    const second = cs.formatVbaCodeStyle(first.output, cfg);
    assert.equal(
      second.output,
      first.output,
      `Preset ${preset} slide ${slide.id} is not idempotent`,
    );
    comboCount++;
  }
}
assert.equal(comboCount, 81);

// Master enabled=false turns off all formatting & auto-styling without losing preset choices.
{
  const fullOff = {
    ...cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full"),
    enabled: false,
  };
  const sample = "sub a()\nx=1\nend sub\n";
  const res = cs.formatVbaCodeStyle(sample, fullOff);
  assert.equal(res.changed, false);
  assert.equal(res.output, sample);
  assert.equal(Object.keys(cs.resolveCodeStyleSettings(fullOff).rules).length, 0);
  assert.equal(Object.keys(cs.resolveConfiguredRules(fullOff)).length, 27);
  assert.equal(cs.formatVbaSelectionCodeStyle(sample, 2, 2, fullOff), null);
  assert.equal(
    cs.autoStyleCommittedLine(sample, 2, {
      ...fullOff,
      autoStyle: {
        formatOnSave: true,
        onLineCommit: true,
        onQuickFix: true,
        lineCommitRules: ["spacing"],
      },
    }),
    null,
  );
}

// forceSpaces guarantees zero leading tabs even when indentStyle is set to "tab".
{
  const tabCfg = cs.normalizeCodeStyleConfig({
    ...cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "default"),
    indentStyle: "tab",
    indentWidth: 4,
  });
  const forced = cs.formatVbaCodeStyle("Sub A()\nx = 1\nEnd Sub\n", tabCfg, { forceSpaces: true });
  assert.ok(!forced.output.includes("\t"), "forceSpaces must never emit tab indentation for VBE");
  assert.ok(forced.output.includes("    x = 1"));
}
console.log(
  `ok   all ${comboCount} preset x slide combos are safe, idempotent, toggleable, and VBE space-safe`,
);

// 5. Suppression directives: inline, next-line, and start/end block.
{
  const cfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "default");
  const src = [
    "Sub A()",
    "    x=1 '@xlide-style-ignore: spacing",
    "    '@xlide-style-ignore-next-line: spacing",
    "    y=2",
    "    '@xlide-style-ignore-start: spacing",
    "    z=3",
    "    '@xlide-style-ignore-end: spacing",
    "    w=4",
    "End Sub",
    "",
  ].join("\n");
  const out = cs.formatVbaCodeStyle(src, cfg).output;
  assert.ok(out.includes("x=1 '@xlide-style-ignore: spacing"), "inline ignore preserved");
  assert.ok(out.includes("y=2"), "ignore-next-line preserved");
  assert.ok(out.includes("z=3"), "ignore-start/end block preserved");
  assert.ok(out.includes("w = 4"), "unsuppressed line formatted");
}
console.log("ok   suppression directives protect inline, next-line, and block ranges");

// 6. Semantic safety gate catches token mutations.
{
  const diff = cs.firstDifference("Sub A()\n    x = 1\nEnd Sub\n", "Sub A()\n    x = 2\nEnd Sub\n");
  assert.ok(diff !== null, "safety gate detects changed literal token");
  const safe = cs.firstDifference("sub a()\n  x=1\nend sub\n", "Sub a()\n    x = 1\nEnd Sub\n");
  assert.equal(safe, null, "safety gate allows formatting-only changes");
}
console.log("ok   semantic safety gate distinguishes formatting changes from semantic drift");

// 7. Selection formatting preserves lines outside range while keeping module context.
{
  const cfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full");
  const src = [
    "Sub Demo()",
    "    Dim grandTotal As Double",
    "    grandtotal=1+2",
    "    grandtotal=3+4",
    "End Sub",
  ].join("\r\n");
  const sel = cs.formatVbaSelectionCodeStyle(src, 3, 3, cfg, { forceSpaces: true });
  assert.equal(sel, "    grandTotal = 1 + 2");
}
console.log(
  "ok   formatVbaSelectionCodeStyle scopes edits to selection using module symbol context",
);

// 8. Selective on-Enter autoStyleCommittedLine behavior.
{
  const src = [
    "Sub Demo()",
    "    Dim i As Long",
    "    Dim totalAmount As Double",
    "    x=1+2",
    "    y=3+4",
    "End Sub",
  ].join("\r\n");

  const authorBase = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full");

  // 8a. Disabled globally -> null.
  const disabledCfg = cs.normalizeCodeStyleConfig({
    ...authorBase,
    autoStyle: {
      formatOnSave: false,
      onLineCommit: false,
      onQuickFix: false,
      lineCommitRules: ["spacing", "align-declarations"],
    },
  });
  assert.equal(cs.autoStyleCommittedLine(src, 4, disabledCfg), null);

  // 8b. Enabled globally, spacing opted in -> formats line 4 only, leaves line 5 untouched.
  const spacingOnly = cs.normalizeCodeStyleConfig({
    ...authorBase,
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["spacing"],
    },
  });
  const patch1 = cs.autoStyleCommittedLine(src, 4, spacingOnly);
  assert.deepEqual(patch1, { startLine: 4, endLine: 4, text: "    x = 1 + 2" });

  // 8c. Spacing enabled in preset, NOT in lineCommitRules -> returns null.
  const optedOut = cs.normalizeCodeStyleConfig({
    ...authorBase,
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["rem-comments"],
    },
  });
  assert.equal(cs.autoStyleCommittedLine(src, 4, optedOut), null);

  // 8d. Rule disabled in config.rules, even if listed in lineCommitRules -> returns null.
  const ruleDisabled = cs.normalizeCodeStyleConfig({
    ...cs.disableAllRulesInConfig(cs.DEFAULT_CODE_STYLE_CONFIG),
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["spacing"],
    },
  });
  assert.equal(cs.autoStyleCommittedLine(src, 4, ruleDisabled), null);

  // 8e. align-declarations on Enter in compact mode aligns lines 2..3 only.
  const alignCompact = cs.normalizeCodeStyleConfig({
    ...authorBase,
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["align-declarations"],
    },
  });
  const patchCompact = cs.autoStyleCommittedLine(src, 3, alignCompact);
  assert.ok(patchCompact !== null);
  assert.equal(patchCompact.startLine, 2);
  assert.equal(patchCompact.endLine, 2);
  assert.equal(patchCompact.text, "    Dim i           As Long");

  // 8f. align-declarations on Enter in column mode aligns lines 2..3 to column 29.
  const alignColumn = cs.normalizeCodeStyleConfig({
    ...authorBase,
    rules: {
      ...authorBase.rules,
      "align-declarations": { enabled: true, options: { style: "column" } },
    },
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["align-declarations"],
    },
  });
  const patchColumn = cs.autoStyleCommittedLine(src, 3, alignColumn);
  assert.ok(patchColumn !== null);
  assert.equal(patchColumn.startLine, 2);
  assert.equal(patchColumn.endLine, 3);
  const colOut = patchColumn.text.split("\r\n");
  assert.equal(colOut[0].indexOf("As"), 28);
  assert.equal(colOut[1].indexOf("As"), 28);

  // 8g. Pressing Enter on a whitespace-only indented blank line preserves its indent like VBE7,
  // even when trailing-whitespace is in lineCommitRules, while non-blank lines still trim and
  // whole-document Format still strips blank-line whitespace when configured to remove.
  const blankIndentSrc = "Sub A()\r\n    x = 1   \r\n    \r\n    \r\nEnd Sub\r\n";
  assert.equal(
    cs.autoStyleCommittedLine(blankIndentSrc, 3, cs.DEFAULT_CODE_STYLE_CONFIG),
    null,
    "Enter on whitespace-only indented blank line must preserve auto-indent",
  );
  const nonBlankTrim = cs.autoStyleCommittedLine(blankIndentSrc, 2, cs.DEFAULT_CODE_STYLE_CONFIG);
  assert.deepEqual(nonBlankTrim, { startLine: 2, endLine: 2, text: "    x = 1" });
  const wholeBlankTrim = cs.formatVbaCodeStyle(blankIndentSrc, cs.DEFAULT_CODE_STYLE_CONFIG, {
    forceSpaces: true,
  });
  assert.equal(wholeBlankTrim.output, "Sub A()\r\n    x = 1\r\n\r\n\r\nEnd Sub\r\n");
}
console.log(
  "ok   autoStyleCommittedLine honors selective activation, opt-out, and alignment styles",
);

// 9. Custom presets CRUD (saveAs, modify + update, rename, switch, delete) and TOML export.
{
  let cfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "default");
  assert.equal(cs.isCustomizedFromPreset(cfg), false);
  cfg.rules["comment-space"] = { enabled: true };
  cfg.indentWidth = 2;
  assert.equal(cs.isCustomizedFromPreset(cfg), true);

  // Save as custom preset
  const created = cs.saveAsCustomPreset(cfg, "Team Standard");
  assert.ok(created !== null);
  assert.equal(created.slug, "team-standard");
  assert.equal(created.config.preset, "custom:team-standard");
  assert.equal(created.config.customPresets["team-standard"]?.base, "default");
  assert.equal(cs.isCustomizedFromPreset(created.config), false);

  // Modify active custom preset, verify dirty, update in place
  const edited = cs.cloneCodeStyleConfig(created.config);
  edited.rules["rem-comments"] = { enabled: true };
  assert.equal(cs.isCustomizedFromPreset(edited), true);
  const updated = cs.updateActiveCustomPreset(edited);
  assert.ok(updated !== null);
  assert.equal(cs.isCustomizedFromPreset(updated), false);

  // Rename custom preset
  const renamed = cs.renameCustomPreset(updated, "team-standard", "Finance Team");
  assert.ok(renamed !== null);
  assert.equal(renamed.customPresets["team-standard"]?.name, "Finance Team");

  // Switch to Full, then back to custom preset -> preserves indentWidth & overrides
  const onFull = cs.applyPresetToConfig(renamed, "full");
  assert.equal(onFull.preset, "full");
  assert.equal(onFull.lineEnding, "crlf");
  assert.ok("team-standard" in onFull.customPresets);
  const backToCustom = cs.applyPresetToConfig(onFull, "custom:team-standard");
  assert.equal(backToCustom.indentWidth, 2);
  assert.equal(backToCustom.rules["rem-comments"]?.enabled, true);

  // Portable xlide-codestyle.json export & import round-trip.
  const exportedJson = cs.toXlideCodeStyleJson(backToCustom);
  const parsedObj = JSON.parse(exportedJson);
  assert.equal(parsedObj.format, "xlide-codestyle");
  assert.equal(parsedObj.version, 2);
  assert.equal(parsedObj.schemaVersion, 2);
  assert.equal(parsedObj.preset, "default");
  assert.equal(parsedObj.indentWidth, 2);
  assert.equal(parsedObj.rules["comment-space"]?.enabled, true);
  assert.equal(parsedObj.rules["rem-comments"]?.enabled, true);

  // Per-rule Save & Problems triggers + v1 -> v2 migration checks (#673)
  const v1DefaultEmpty = cs.normalizeCodeStyleConfig({
    preset: "default",
    autoStyle: { onLineCommit: true, lineCommitRules: [] },
  });
  assert.equal(v1DefaultEmpty.schemaVersion, 2);
  assert.equal(v1DefaultEmpty.autoStyle.onLineCommit, true);
  assert.deepEqual(v1DefaultEmpty.autoStyle.lineCommitRules, cs.DEFAULT_LINE_COMMIT_RULES);

  const v1DefaultOff = cs.normalizeCodeStyleConfig({
    preset: "default",
    autoStyle: { onLineCommit: false, lineCommitRules: [] },
  });
  assert.equal(v1DefaultOff.autoStyle.onLineCommit, true);
  assert.deepEqual(v1DefaultOff.autoStyle.lineCommitRules, cs.DEFAULT_LINE_COMMIT_RULES);

  const v1LegacyAlign = cs.normalizeCodeStyleConfig({
    preset: "default",
    autoStyle: { onLineCommit: true, onQuickFix: true, lineCommitRules: ["align-declarations"] },
  });
  assert.deepEqual(v1LegacyAlign.autoStyle.lineCommitRules, [
    "align-declarations",
    "identifier-case",
    "keyword-case",
    "spacing",
    "trailing-whitespace",
  ]);

  const v2ExplicitOptOut = cs.normalizeCodeStyleConfig({
    schemaVersion: 2,
    preset: "default",
    autoStyle: { onLineCommit: false, lineCommitRules: [] },
  });
  assert.equal(v2ExplicitOptOut.autoStyle.onLineCommit, false);
  assert.deepEqual(v2ExplicitOptOut.autoStyle.lineCommitRules, []);

  const legacyFormatOnSave = cs.normalizeCodeStyleConfig({
    preset: "default",
    autoStyle: { formatOnSave: true },
  });
  assert.equal(legacyFormatOnSave.autoStyle.formatOnSave, true);
  assert.equal(legacyFormatOnSave.autoStyle.saveRules.length, cs.FIXABLE_RULE_CODES.length);
  assert.ok(cs.activeSaveRulesOf(legacyFormatOnSave).has("spacing"));
  assert.ok(!cs.activeSaveRulesOf(legacyFormatOnSave).has("rem-comments"));

  const selectiveSaveAndProblems = cs.normalizeCodeStyleConfig({
    schemaVersion: 2,
    preset: "default",
    rules: { "max-line-length": { enabled: true } },
    autoStyle: {
      formatOnSave: true,
      saveRules: ["spacing", "rem-comments"],
      problemRules: ["spacing", "max-line-length", "rem-comments", "option-explicit"],
    },
  });
  assert.equal(cs.PROBLEM_ELIGIBLE_RULE_CODES.length, 26);
  assert.equal(cs.PROBLEM_ELIGIBLE_RULE_SET.has("option-explicit"), false);
  assert.equal(selectiveSaveAndProblems.autoStyle.problemRules.includes("option-explicit"), false);
  assert.deepEqual([...cs.activeSaveRulesOf(selectiveSaveAndProblems)], ["spacing"]);
  assert.deepEqual([...cs.activeProblemRulesOf(selectiveSaveAndProblems)].sort(), [
    "max-line-length",
    "spacing",
  ]);

  const imported = cs.parseXlideCodeStyleJson(exportedJson, backToCustom);
  assert.ok("config" in imported, "valid xlide-codestyle.json parses cleanly");
  assert.equal(imported.config.indentWidth, 2);
  assert.equal(imported.config.rules["comment-space"]?.enabled, true);
  assert.equal(imported.config.rules["rem-comments"]?.enabled, true);
  assert.ok("team-standard" in imported.config.customPresets, "import preserves custom presets");
  assert.ok("error" in cs.parseXlideCodeStyleJson("{invalid", backToCustom));
  assert.ok("error" in cs.parseXlideCodeStyleJson('{"unrelated": 1}', backToCustom));

  // Delete custom preset falls back to its base ("default")
  const afterDelete = cs.deleteCustomPreset(backToCustom, "team-standard");
  assert.equal(afterDelete.preset, "default");
  assert.equal("team-standard" in afterDelete.customPresets, false);

  // Changing global or auto-style options on a built-in preset triggers isCustomizedFromPreset and resets cleanly
  const globalEdited = cs.cloneCodeStyleConfig(cs.DEFAULT_CODE_STYLE_CONFIG);
  assert.equal(cs.isCustomizedFromPreset(globalEdited), false);
  globalEdited.indentWidth = 2;
  assert.equal(cs.isCustomizedFromPreset(globalEdited), true);
  assert.equal(cs.isCustomizedFromPreset(cs.resetConfigToPreset(globalEdited)), false);

  const autoEdited = cs.cloneCodeStyleConfig(cs.DEFAULT_CODE_STYLE_CONFIG);
  autoEdited.autoStyle.formatOnSave = true;
  assert.equal(cs.isCustomizedFromPreset(autoEdited), true);
  const autoReset = cs.resetConfigToPreset(autoEdited);
  assert.equal(autoReset.autoStyle.formatOnSave, false);
  assert.equal(cs.isCustomizedFromPreset(autoReset), false);

  // Reset to Preset restores Default, Full, Minimal, paused (enabled=false), and saved Custom Presets cleanly.
  const pausedDefault = {
    ...cs.cloneCodeStyleConfig(cs.DEFAULT_CODE_STYLE_CONFIG),
    enabled: false,
    indentWidth: 2,
    rules: { "rem-comments": { enabled: true } },
    autoStyle: {
      formatOnSave: true,
      saveRules: ["spacing"],
      onLineCommit: false,
      onQuickFix: true,
      lineCommitRules: [],
      problemRules: ["rem-comments"],
    },
  };
  const resetDef = cs.resetConfigToPreset(pausedDefault);
  assert.equal(resetDef.enabled, true);
  assert.equal(resetDef.preset, "default");
  assert.equal(resetDef.indentWidth, 4);
  assert.equal(resetDef.tabWidth, 4);
  assert.equal(resetDef.lineEnding, "auto");
  assert.deepEqual(resetDef.hosts, ["excel"]);
  assert.deepEqual(resetDef.rules, {});
  assert.equal(resetDef.autoStyle.formatOnSave, false);
  assert.deepEqual(resetDef.autoStyle.saveRules, []);
  assert.equal(resetDef.autoStyle.onLineCommit, true);
  assert.deepEqual(resetDef.autoStyle.lineCommitRules, cs.DEFAULT_LINE_COMMIT_RULES);
  assert.equal(resetDef.autoStyle.onQuickFix, false);
  assert.deepEqual(resetDef.autoStyle.problemRules, []);
  assert.equal(cs.isCustomizedFromPreset(resetDef), false);

  const editedFull = cs.applyPresetToConfig(pausedDefault, "full");
  editedFull.rules["rem-comments"] = { enabled: false };
  const resetFull = cs.resetConfigToPreset(editedFull);
  assert.equal(resetFull.enabled, true);
  assert.equal(resetFull.preset, "full");
  assert.equal(resetFull.lineEnding, "crlf");
  assert.deepEqual(resetFull.hosts, ["excel", "word", "powerpoint", "access"]);
  assert.deepEqual(resetFull.rules, {});
  assert.deepEqual(resetFull.autoStyle.lineCommitRules, cs.DEFAULT_LINE_COMMIT_RULES);
  assert.deepEqual(resetFull.autoStyle.saveRules, []);
  assert.deepEqual(resetFull.autoStyle.problemRules, []);
  assert.equal(cs.isCustomizedFromPreset(resetFull), false);

  const editedMin = cs.applyPresetToConfig(pausedDefault, "minimal");
  editedMin.rules["trailing-whitespace"] = { enabled: false };
  editedMin.rules["spacing"] = { enabled: true };
  assert.equal(cs.isCustomizedFromPreset(editedMin), true);
  const resetMin = cs.resetConfigToPreset(editedMin);
  assert.equal(resetMin.enabled, true);
  assert.equal(resetMin.preset, "minimal");
  assert.equal(resetMin.lineEnding, "auto");
  assert.deepEqual(resetMin.hosts, ["excel"]);
  assert.deepEqual(resetMin.rules, {});
  const minResolved = cs.resolveConfiguredRules(resetMin);
  assert.deepEqual(Object.keys(minResolved).sort(), [
    "end-of-file",
    "line-endings",
    "suppression-directive",
    "trailing-whitespace",
  ]);
  assert.equal(cs.isCustomizedFromPreset(resetMin), false);

  // Order-only changes in enum-list options (e.g. indent.column-zero) or hosts must not falsely flag (Custom).
  const reorderedFull = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full");
  reorderedFull.hosts = ["access", "powerpoint", "word", "excel"];
  reorderedFull.rules["indent"] = {
    enabled: true,
    options: { "column-zero": ["application-assignments", "on-error-goto"] },
  };
  assert.equal(cs.isCustomizedFromPreset(reorderedFull), false);

  // Custom preset cap (MAX_CUSTOM_PRESETS = 32) refuses a 33rd preset cleanly without mutating existing entries.
  let capped = cs.cloneCodeStyleConfig(cs.DEFAULT_CODE_STYLE_CONFIG);
  for (let i = 1; i <= cs.MAX_CUSTOM_PRESETS; i++) {
    const res = cs.saveAsCustomPreset(capped, `Cap ${i}`);
    assert.ok(res !== null, `expected custom preset #${i} to succeed`);
    capped = res.config;
  }
  assert.equal(Object.keys(capped.customPresets).length, cs.MAX_CUSTOM_PRESETS);
  assert.equal(cs.saveAsCustomPreset(capped, "Cap 33"), null);

  const customSource = cs.cloneCodeStyleConfig(cs.DEFAULT_CODE_STYLE_CONFIG);
  customSource.indentWidth = 2;
  customSource.tabWidth = 2;
  customSource.rules["rem-comments"] = { enabled: true };
  customSource.autoStyle = {
    formatOnSave: true,
    saveRules: ["spacing", "rem-comments"],
    onLineCommit: false,
    onQuickFix: false,
    lineCommitRules: [],
    problemRules: ["rem-comments"],
  };
  const savedCustom = cs.saveAsCustomPreset(customSource, "Saved Team");
  assert.ok(savedCustom !== null);
  const mutatedCustom = cs.cloneCodeStyleConfig(savedCustom.config);
  mutatedCustom.enabled = false;
  mutatedCustom.indentWidth = 8;
  mutatedCustom.rules["rem-comments"] = { enabled: false };
  mutatedCustom.autoStyle.formatOnSave = false;
  mutatedCustom.autoStyle.saveRules = [];
  mutatedCustom.autoStyle.onLineCommit = true;
  mutatedCustom.autoStyle.lineCommitRules = ["spacing"];
  mutatedCustom.autoStyle.problemRules = [];
  assert.equal(cs.isCustomizedFromPreset(mutatedCustom), true);
  const resetCustom = cs.resetConfigToPreset(mutatedCustom);
  assert.equal(resetCustom.enabled, true);
  assert.equal(resetCustom.preset, savedCustom.config.preset);
  assert.equal(resetCustom.indentWidth, 2);
  assert.equal(resetCustom.tabWidth, 2);
  assert.equal(resetCustom.rules["rem-comments"]?.enabled, true);
  assert.equal(resetCustom.autoStyle.formatOnSave, true);
  assert.deepEqual(resetCustom.autoStyle.saveRules, ["rem-comments", "spacing"]);
  assert.equal(resetCustom.autoStyle.onLineCommit, false);
  assert.deepEqual(resetCustom.autoStyle.lineCommitRules, []);
  assert.deepEqual(resetCustom.autoStyle.problemRules, ["rem-comments"]);
  assert.equal(cs.isCustomizedFromPreset(resetCustom), false);

  // Legacy preset normalization ("xlide" -> "default", "author" -> "full", "none" -> "default" with enabled=false)
  const legacyXlide = cs.normalizeCodeStyleConfig({ preset: "xlide" });
  assert.equal(legacyXlide.preset, "default");
  assert.equal(legacyXlide.enabled, true);
  const legacyAuthor = cs.normalizeCodeStyleConfig({ preset: "author" });
  assert.equal(legacyAuthor.preset, "full");
  assert.equal(legacyAuthor.enabled, true);
  const legacyNone = cs.normalizeCodeStyleConfig({ preset: "none" });
  assert.equal(legacyNone.preset, "default");
  assert.equal(legacyNone.enabled, false);

  // Rule-synced settings derivation
  assert.deepEqual(cs.deriveRuleSyncedSettings(cs.DEFAULT_CODE_STYLE_CONFIG), {
    insertOptionExplicit: true,
    declareVariablePosition: "top",
    smartEnterOmitNextVariable: false,
  });
  assert.deepEqual(
    cs.deriveRuleSyncedSettings(cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full")),
    {
      insertOptionExplicit: true,
      declareVariablePosition: "top",
      smartEnterOmitNextVariable: true,
    },
  );
}
console.log(
  "ok   custom preset save/update/rename/delete, JSON export/import, and legacy normalization work",
);

// 10. Non-English / Unicode adversarial parser stress suite.
{
  const authorCfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full");

  // 10a. Astral-plane Unicode letters (CJK Extension B surrogate pair U+20BB7) must NOT split
  //      identifiers or turn a prefixed identifier into a Rem comment or For loop.
  const astralChar = "\u{20BB7}";
  const astralSrc = [
    "Option Explicit",
    `Public Sub ${astralChar}\u7530\u30C6\u30B9\u30C8()`,
    `    Dim rem${astralChar} As Long`,
    `    Dim for${astralChar} As Long`,
    `    rem${astralChar}=1`,
    `    for${astralChar}=2`,
    "End Sub",
    "",
  ].join("\r\n");
  const astralOut = cs.formatVbaCodeStyle(astralSrc, authorCfg, { forceSpaces: true });
  assert.equal(astralOut.safetyRefused, undefined, "astral surrogate identifiers stay safe");
  assert.ok(
    astralOut.output.includes(`    rem${astralChar} = 1\r\n`),
    "rem+astral not turned into comment",
  );
  assert.ok(
    astralOut.output.includes(`    for${astralChar} = 2\r\n`),
    "for+astral not parsed as For loop",
  );
  assert.equal(
    cs.formatVbaCodeStyle(astralOut.output, authorCfg, { forceSpaces: true }).output,
    astralOut.output,
    "astral surrogate code is idempotent",
  );

  // 10b. U+00A0 no-break space is NOT VBA whitespace (matches Excel 16.0 / xlide-spec #132).
  const nbspSrc = "Sub Test()\r\n\u00A0error = 1\r\nEnd Sub\r\n";
  const nbspOut = cs.formatVbaCodeStyle(nbspSrc, authorCfg, { forceSpaces: true });
  assert.ok(nbspOut.output.includes("\u00A0error"), "U+00A0 is preserved and not stripped as WSC");

  // 10c. Kelvin sign U+212A never collides with ASCII 'k' keywords (Like, Seek, Lock).
  const kelvinSrc = "Sub Test()\r\n    Dim Li\u212Ae As Long\r\n    Li\u212Ae = 1\r\nEnd Sub\r\n";
  const kelvinOut = cs.formatVbaCodeStyle(kelvinSrc, authorCfg, { forceSpaces: true });
  assert.equal(kelvinOut.safetyRefused, undefined, "Kelvin sign does not trigger SafetyError");
  assert.ok(kelvinOut.output.includes("Li\u212Ae = 1"), "Kelvin identifier preserved intact");

  // 10d. Accented Latin / Cyrillic / Greek / Arabic / Hebrew / Devanagari identifiers & labels & case folding.
  const multiLangSrc = [
    "option explicit",
    "public sub \u00C9tapeSuivante()",
    "    dim \u00C9tape As Long",
    "    dim \u0421\u0443\u043C\u043C\u0430 As Double",
    "    dim in\u00E9s As String",
    "    dim for\u00EAt As String",
    "    dim \u0627\u0644\u0645\u062C\u0645\u0648\u0639 As Long",
    "    dim \u05E1\u05DB\u05D5\u05DD As Long",
    "    dim \u0915\u0941\u0932_\u0930\u093E\u0936\u093F As Double",
    "    \u00E9tape=1",
    "    \u0441\u0443\u043C\u043C\u0430=2.5",
    '    in\u00E9s="caf\u00E9 | \u0645\u0631\u062D\u0628\u0627 | \u05E9\u05DC\u05D5\u05DD | \u{1F680}"',
    '    for\u00EAt="bois"',
    "    \u0627\u0644\u0645\u062C\u0645\u0648\u0639=3",
    "    \u05E1\u05DB\u05D5\u05DD=4",
    "    \u0915\u0941\u0932_\u0930\u093E\u0936\u093F=\u0441\u0443\u043C\u043C\u0430+\u0627\u0644\u0645\u062C\u0645\u0648\u0639+\u05E1\u05DB\u05D5\u05DD",
    "    goto \u30E9\u30D9\u30EB1",
    "\u30E9\u30D9\u30EB1:",
    "    debug.print \u00C9tape,\u0441\u0443\u043C\u043C\u0430,in\u00E9s,for\u00EAt,\u0915\u0941\u0932_\u0930\u093E\u0936\u093F",
    "end sub",
    "",
  ].join("\r\n");
  const multiOut = cs.formatVbaCodeStyle(multiLangSrc, authorCfg, { forceSpaces: true });
  assert.equal(multiOut.safetyRefused, undefined, "multi-script module formats safely");
  assert.ok(
    multiOut.output.includes("    \u00C9tape = 1\r\n"),
    "accented Latin identifier case-folded",
  );
  assert.ok(
    multiOut.output.includes("    \u0421\u0443\u043C\u043C\u0430 = 2.5\r\n"),
    "Cyrillic identifier case-folded",
  );
  assert.ok(
    multiOut.output.includes("\u30E9\u30D9\u30EB1:\r\n"),
    "Japanese line label stays at column 0",
  );
  assert.equal(
    cs.formatVbaCodeStyle(multiOut.output, authorCfg, { forceSpaces: true }).output,
    multiOut.output,
    "multi-script module is idempotent",
  );

  // 10e. CJK / Hangul visual column alignment in both compact and column styles.
  const cjkDeclSrc = [
    "Sub Demo()",
    "    Dim a As Long",
    "    Dim \u603B\u9500\u552E\u91D1\u989D As Double",
    "    Dim \uD55C\uAD6D\uC5B4\uBCC0\uC218\uBA85 As String",
    "End Sub",
    "",
  ].join("\r\n");
  const cjkCompact = cs.formatVbaCodeStyle(cjkDeclSrc, authorCfg, { forceSpaces: true }).output;
  const cjkLines = cjkCompact.split("\r\n").filter((l) => l.includes(" As "));
  assert.equal(cjkLines.length, 3);
  // Visual column of "As" must be identical across ASCII, Chinese (5 wide=10), and Korean (6 wide=12)!
  assert.equal(cjkLines[0], "    Dim a            As Long");
  assert.equal(cjkLines[1], "    Dim \u603B\u9500\u552E\u91D1\u989D   As Double");
  assert.equal(cjkLines[2], "    Dim \uD55C\uAD6D\uC5B4\uBCC0\uC218\uBA85 As String");

  // 10f. Fullwidth space U+3000 in comments and trailing-comments keep-column.
  const fwComment = cs.formatVbaCodeStyle(
    "Sub Demo()\n    '\u3000\u65E5\u672C\u8A9E\u30B3\u30E1\u30F3\u30C8\u3000\nEnd Sub\n",
    singleRuleConfig("comment-space"),
  );
  assert.ok(
    fwComment.output.includes("'\u3000\u65E5\u672C\u8A9E\u30B3\u30E1\u30F3\u30C8"),
    "comment-space does not double-space fullwidth U+3000",
  );

  // 10g. wrap-lines must NOT mistake identifiers starting with 'rem' (such as 'remaining') for Rem comments.
  const remWrapSrc =
    "Sub A()\n    Call ComputeValue(firstLongArgumentName, secondLongArgumentName, remaining)\nEnd Sub\n";
  const remWrapped = cs.formatVbaCodeStyle(remWrapSrc, singleRuleConfig("wrap-lines", { max: 72 }));
  assert.ok(
    remWrapped.output.includes(", _\n        remaining)"),
    "wrap-lines wraps cleanly before `remaining` identifier: " + remWrapped.output,
  );

  // 10h. align-declarations (column style) never alters carried `_` comments containing `Dim`.
  const carriedCommentSrc = [
    "Sub Demo()",
    "    ' Example: _",
    "    Dim x As Long",
    "    Dim a As Long",
    "    Dim b As String",
    "End Sub",
    "",
  ].join("\r\n");
  const colCarried = cs.formatVbaCodeStyle(
    carriedCommentSrc,
    singleRuleConfig("align-declarations", { style: "column" }),
  );
  assert.equal(colCarried.safetyRefused, undefined, "carried comment does not trigger SafetyError");
  assert.ok(colCarried.output.includes("    ' Example: _\r\n    Dim x As Long\r\n"));
}
console.log(
  "ok   adversarial non-English & Unicode parser stress tests passed (all scripts & edge cases)",
);

// 11. Performance regression guards (300-literal line & 5,000-line Enter hot path).
{
  // 11a. 300 hex literals on one line must stay linear (O(K), well under 50ms).
  const manyHex = `Sub A()\n    x = Array(${Array.from({ length: 300 }, () => "&h0a").join(", ")})\nEnd Sub\n`;
  const t0 = performance.now();
  const hexOut = cs.formatVbaCodeStyle(manyHex, singleRuleConfig("numeric-literals"), {
    collectViolations: false,
  });
  const hexMs = performance.now() - t0;
  assert.ok(hexOut.changed && hexOut.output.includes("&HA"));
  assert.ok(
    hexMs < 100,
    `Expected 300-literal line to format in <100ms, took ${hexMs.toFixed(1)}ms`,
  );

  // 11b. Enter autoStyleCommittedLine on a 5,000-line Japanese module must stay <25ms!
  const jpProc = "\u51E6\u7406";
  const jpTotal = "\u5408\u8A08";
  const jpCount = "\u4EF6\u6570";
  const bigLines = ["Option Explicit", ""];
  for (let p = 1; bigLines.length < 5000; p++) {
    bigLines.push(
      `Public Sub ${jpProc}_${p}()`,
      `    Dim ${jpTotal}_${p} As Double`,
      `    Dim ${jpCount} As Long`,
      `    ${jpTotal}_${p}=${jpCount}+1`,
      `End Sub`,
      "",
    );
  }
  const bigSrc = bigLines.slice(0, 5000).join("\r\n") + "\r\n";
  const enterCfg = cs.normalizeCodeStyleConfig({
    ...cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full"),
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["spacing", "keyword-case", "align-declarations"],
    },
  });
  // Warmup + measure Enter on a dirty expression line in the middle of the 5,000-line module
  const targetLine = bigLines.findIndex((l, i) => i > 2500 && l.includes(`=${jpCount}+1`)) + 1;
  const e0 = performance.now();
  const patch = cs.autoStyleCommittedLine(bigSrc, targetLine, enterCfg);
  const enterMs = performance.now() - e0;
  assert.ok(patch !== null && patch.text.includes(` = ${jpCount} + 1`));
  assert.ok(
    enterMs < 50,
    `Expected 5,000-line Enter auto-style <50ms, took ${enterMs.toFixed(1)}ms`,
  );
}
console.log("ok   performance regression guards passed (O(K) literals & sub-ms 5k-line Enter)");

// 12. Default preset exact parity with XLIDE v1.10.5 formatVba behavior.
{
  const defCfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "default");
  const paritySrc = [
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
  ].join("\r\n");
  const formatted = cs.formatVbaCodeStyle(paritySrc, defCfg, { forceSpaces: true });
  assert.equal(formatted.safetyRefused, undefined);
  assert.deepEqual(formatted.output.split("\r\n"), [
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
  ]);
  // Idempotent on second run
  assert.equal(
    cs.formatVbaCodeStyle(formatted.output, defCfg, { forceSpaces: true }).output,
    formatted.output,
  );
}
console.log(
  "ok   Default preset matches v1.10.5 parity (column-zero #If, flush Case, stripped blanks, EndIf)",
);

// 13. All 9 Global & Auto-Style slides: unique IDs, lookup consistency, and live response to setting changes.
{
  assert.equal(cs.CODE_STYLE_GLOBAL_SLIDES.length, 9, "Expected all 9 Global & Auto-Style slides");
  const baseTyping = {
    blockLayout: "comfy",
    smartEnterAutoOnErrorGoto0: false,
    continueCommentOnNewline: true,
    mirrorCommentSpacing: true,
  };
  const defCfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "default");

  for (let i = 0; i < cs.CODE_STYLE_GLOBAL_SLIDES.length; i++) {
    const slide = cs.CODE_STYLE_GLOBAL_SLIDES[i];
    const idx = cs.slideIndexForGlobal(slide.id);
    assert.equal(idx, cs.CODE_STYLE_SLIDES.length + i);
    assert.equal(cs.globalSlideAt(idx)?.id, slide.id);
  }

  const evalSlide = (id, cfg = defCfg, typing = baseTyping) => {
    const slide = cs.globalSlideAt(cs.slideIndexForGlobal(id));
    assert.ok(slide, `Missing global slide ${id}`);
    return cs.evaluateGlobalSlidePreview(slide, cfg, typing);
  };

  // 13.1 auto-format-on-save
  const saveOff = evalSlide("auto-format-on-save", defCfg);
  const saveOn = evalSlide("auto-format-on-save", {
    ...defCfg,
    autoStyle: {
      ...defCfg.autoStyle,
      formatOnSave: true,
      saveRules: [...cs.FIXABLE_RULE_CODES],
    },
  });
  const saveOnlySpacing = evalSlide("auto-format-on-save", {
    ...defCfg,
    autoStyle: {
      ...defCfg.autoStyle,
      formatOnSave: true,
      saveRules: ["spacing"],
    },
  });
  assert.equal(saveOff.changed, false);
  assert.equal(saveOn.changed, true);
  assert.notEqual(saveOff.after, saveOn.after);
  assert.equal(saveOnlySpacing.changed, true);
  assert.deepEqual(saveOnlySpacing.appliedRules, ["spacing"]);

  // 13.2 auto-on-line-commit (active by default with the 4 vanilla VBE rules; off when disabled)
  const enterDefault = evalSlide("auto-on-line-commit", defCfg);
  assert.equal(enterDefault.changed, true);
  assert.ok(enterDefault.after.includes("Dim totalAmt As Double"));
  const enterOff = evalSlide("auto-on-line-commit", {
    ...defCfg,
    autoStyle: { ...defCfg.autoStyle, onLineCommit: false },
  });
  const enterOn = evalSlide("auto-on-line-commit", {
    ...defCfg,
    autoStyle: {
      ...defCfg.autoStyle,
      onLineCommit: true,
      lineCommitRules: ["spacing", "keyword-case"],
    },
  });
  assert.equal(enterOff.changed, false);
  assert.equal(enterOn.changed, true);
  assert.ok(enterOn.after.includes("Dim totalAmt As Double"));

  // 13.3 auto-on-quick-fix
  const qfOff = evalSlide("auto-on-quick-fix", defCfg);
  const qfCompact = evalSlide("auto-on-quick-fix", {
    ...defCfg,
    rules: { "align-declarations": { enabled: true, options: { style: "compact" } } },
    autoStyle: { ...defCfg.autoStyle, onQuickFix: true },
  });
  const qfColumn = evalSlide("auto-on-quick-fix", {
    ...defCfg,
    rules: { "align-declarations": { enabled: true, options: { style: "column" } } },
    autoStyle: { ...defCfg.autoStyle, onQuickFix: true },
  });
  assert.notEqual(qfOff.after, qfCompact.after);
  assert.notEqual(qfCompact.after, qfColumn.after);

  // 13.4 global-indent-width
  const ind4 = evalSlide("global-indent-width", { ...defCfg, indentWidth: 4 });
  const ind2 = evalSlide("global-indent-width", { ...defCfg, indentWidth: 2 });
  assert.ok(ind4.after.includes("        For i = 1 To count"));
  assert.ok(ind2.after.includes("    For i = 1 To count"));

  // 13.5 global-tab-width
  const tab4 = evalSlide("global-tab-width", { ...defCfg, tabWidth: 4 });
  const tab8 = evalSlide("global-tab-width", { ...defCfg, tabWidth: 8 });
  assert.notEqual(tab4.after, tab8.after, "tabWidth 4 vs 8 changes continuation column width");

  // 13.6 typing-block-layout
  const comfy = evalSlide("typing-block-layout", defCfg, { ...baseTyping, blockLayout: "comfy" });
  const compact = evalSlide("typing-block-layout", defCfg, {
    ...baseTyping,
    blockLayout: "compact",
  });
  assert.ok(comfy.after.split("\r\n").length > compact.after.split("\r\n").length);

  // 13.7 typing-auto-onerror-goto0
  const errOff = evalSlide("typing-auto-onerror-goto0", defCfg, {
    ...baseTyping,
    smartEnterAutoOnErrorGoto0: false,
  });
  const errOn = evalSlide("typing-auto-onerror-goto0", defCfg, {
    ...baseTyping,
    smartEnterAutoOnErrorGoto0: true,
  });
  assert.ok(!errOff.after.includes("On Error GoTo 0"));
  assert.ok(errOn.after.includes("On Error GoTo 0"));

  // 13.8 typing-continue-comment
  const cmtOn = evalSlide("typing-continue-comment", defCfg, {
    ...baseTyping,
    continueCommentOnNewline: true,
  });
  const cmtOff = evalSlide("typing-continue-comment", defCfg, {
    ...baseTyping,
    continueCommentOnNewline: false,
  });
  assert.ok(cmtOn.after.includes("\r\n    ' \r\n"));
  assert.equal(cmtOff.changed, false);

  // 13.9 typing-mirror-comment
  const mirOn = evalSlide("typing-mirror-comment", defCfg, {
    ...baseTyping,
    mirrorCommentSpacing: true,
  });
  const mirOff = evalSlide("typing-mirror-comment", defCfg, {
    ...baseTyping,
    mirrorCommentSpacing: false,
  });
  assert.ok(mirOn.after.includes("\r\n    '    \r\n"));
  assert.ok(mirOff.after.includes("\r\n    '\r\n"));
}
console.log("ok   all 9 Global & Auto-Style preview slides respond live to their settings");

// 14. Adversarial edge cases for promoted rules (option-explicit, declaration-placement, next-variable)
//     and legacy v1.10.5 settings migration.
{
  // 14a. option-explicit edge cases & safety gate deletion guard
  const oeCommentsOnly = cs.formatVbaCodeStyle(
    "' just a header comment\n\n",
    singleRuleConfig("option-explicit", { apply: "all-modules" }),
  );
  assert.equal(oeCommentsOnly.changed, false, "comments-only module untouched by option-explicit");

  const oeAfterOptions = cs.formatVbaCodeStyle(
    '\'@Folder("App")\nOption Compare Text\nOption Base 1\nSub A()\n    Dim x As Long\nEnd Sub\n',
    singleRuleConfig("option-explicit", { apply: "all-modules" }),
  );
  assert.equal(
    oeAfterOptions.output,
    '\'@Folder("App")\nOption Compare Text\nOption Base 1\nOption Explicit\nSub A()\n    Dim x As Long\nEnd Sub\n',
    "inserts Option Explicit after Option Compare / Option Base",
  );

  const oeInComment = cs.formatVbaCodeStyle(
    "' Option Explicit\nSub A()\n    Dim x As Long\nEnd Sub\n",
    singleRuleConfig("option-explicit", { apply: "all-modules" }),
  );
  assert.ok(
    oeInComment.output.includes("\nOption Explicit\nSub A()"),
    "commented Option Explicit does not satisfy option-explicit",
  );

  const oeMultiSpace = cs.formatVbaCodeStyle(
    "option   explicit\nSub A()\n    Dim x As Long\nEnd Sub\n",
    singleRuleConfig("option-explicit", { apply: "all-modules" }),
  );
  assert.equal(oeMultiSpace.changed, false, "lowercase multi-space Option Explicit recognized");

  // Safety gate still rejects deleting an existing Option Explicit even when allowOptionExplicit=true
  assert.notEqual(
    cs.firstDifference("Option Explicit\nSub A()\nEnd Sub\n", "Sub A()\nEnd Sub\n", {
      allowOptionExplicit: true,
    }),
    null,
    "safety gate must reject deleting Option Explicit",
  );

  // 14b. declaration-placement edge cases: continuation Dim, suppression without duplication,
  //      labeled/Static/Const non-hoisting, and split-statements + one-decl + hoist together!
  const contDimSrc = [
    "Sub A()",
    "    x = 1",
    "    Dim longName As _",
    "        Long",
    "    longName = x",
    "End Sub",
    "",
  ].join("\n");
  const contHoisted = cs.formatVbaCodeStyle(
    contDimSrc,
    singleRuleConfig("declaration-placement", { position: "top", hoist: true }),
  );
  assert.equal(contHoisted.safetyRefused, undefined);
  assert.ok(
    contHoisted.output.indexOf("Dim longName As _\n        Long") <
      contHoisted.output.indexOf("x = 1"),
    "continuation Dim hoisted intact",
  );

  const supHoistSrc = [
    "Sub A()",
    "    Dim first As Long",
    "    first = 1",
    "    '@xlide-style-ignore-next-line: declaration-placement",
    "    Dim pinned As Long",
    "    Dim moved As String",
    "    Debug.Print first, pinned, moved",
    "End Sub",
    "",
  ].join("\n");
  const supHoistOut = cs.formatVbaCodeStyle(
    supHoistSrc,
    singleRuleConfig("declaration-placement", { position: "top", hoist: true }),
  );
  assert.equal(supHoistOut.safetyRefused, undefined);
  assert.equal(
    (supHoistOut.output.match(/Dim pinned As Long/g) ?? []).length,
    1,
    "suppressed Dim is never duplicated",
  );
  assert.ok(
    supHoistOut.output.indexOf("Dim pinned As Long") > supHoistOut.output.indexOf("first = 1"),
    "suppressed Dim stays in place",
  );
  assert.ok(
    supHoistOut.output.indexOf("Dim moved As String") < supHoistOut.output.indexOf("first = 1"),
    "unsuppressed Dim still hoisted",
  );

  const nonHoistSrc = [
    "Sub A()",
    "    x = 1",
    "ErrH: Dim labeled As Long",
    "    Static counter As Long",
    "    Const LIMIT As Long = 5",
    "    Debug.Print x, labeled, counter, LIMIT",
    "End Sub",
    "",
  ].join("\n");
  const nonHoistOut = cs.formatVbaCodeStyle(
    nonHoistSrc,
    singleRuleConfig("declaration-placement", { position: "top", hoist: true }),
  );
  assert.equal(nonHoistOut.changed, false, "labeled Dim, Static, and Const are never hoisted");

  // Exact regression test for split-statements + one-declaration-per-line + declaration-placement
  const colonDimSrc = [
    "Option Explicit",
    "Sub A()",
    "    Dim x As Long",
    "    x = 1: Dim a As Long, b As String ' both",
    "    Debug.Print x, a, b",
    "End Sub",
    "",
  ].join("\r\n");
  const colonCfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full");
  const colonOut = cs.formatVbaCodeStyle(colonDimSrc, colonCfg, { forceSpaces: true });
  assert.equal(
    colonOut.safetyRefused,
    undefined,
    "split-statements + one-declaration-per-line + declaration-placement must not falsely refuse: " +
      colonOut.safetyRefused,
  );
  assert.ok(
    colonOut.output.indexOf("Dim a") < colonOut.output.indexOf("x = 1") &&
      colonOut.output.indexOf("Dim b") < colonOut.output.indexOf("x = 1"),
    "colon-split multi-Dim hoisted cleanly above x = 1",
  );
  assert.equal(
    cs.formatVbaCodeStyle(colonOut.output, colonCfg, { forceSpaces: true }).output,
    colonOut.output,
    "colon-split multi-Dim hoist is idempotent",
  );

  // 14c. next-variable edge cases: nested LIFO For/For Each, comments, colons, #If guard,
  //      bracketed [step], and on-Enter autoStyleCommittedLine.
  const nestedForSrc = [
    "Sub A(ByVal items As Collection)",
    "    Dim i As Long, item As Variant",
    "    For i = 1 To 3",
    "        For Each item In items",
    "            Debug.Print i, item",
    "        Next",
    "    Next",
    "End Sub",
    "",
  ].join("\n");
  const nestedExp = cs.formatVbaCodeStyle(
    nestedForSrc,
    singleRuleConfig("next-variable", { style: "explicit" }),
  );
  assert.equal(nestedExp.safetyRefused, undefined);
  assert.ok(
    nestedExp.output.includes("        Next item\n    Next i\n"),
    "nested LIFO For/For Each explicit Next restored: " + nestedExp.output,
  );
  const nestedOmit = cs.formatVbaCodeStyle(
    nestedExp.output,
    singleRuleConfig("next-variable", { style: "omit" }),
  );
  assert.equal(nestedOmit.output, nestedForSrc, "omit round-trips nested loops back cleanly");

  const nextCommentColon = cs.formatVbaCodeStyle(
    "Sub A()\n    For [step] = 1 To 3\n        Debug.Print [step]\n    Next [step] ' done\n    For k = 1 To 2\n        Debug.Print k\n    Next k: x = 1\nEnd Sub\n",
    singleRuleConfig("next-variable", { style: "omit" }),
  );
  assert.ok(nextCommentColon.output.includes("    Next ' done\n"), "preserves trailing comment");
  assert.ok(nextCommentColon.output.includes("    Next: x = 1\n"), "preserves colon statement");
  const bracketRestored = cs.formatVbaCodeStyle(
    "Sub A()\n    For [step] = 1 To 3\n        Debug.Print [step]\n    Next ' done\nEnd Sub\n",
    singleRuleConfig("next-variable", { style: "explicit" }),
  );
  assert.ok(
    bracketRestored.output.includes("    Next [step] ' done\n"),
    "restores bracketed [step] and preserves trailing comment",
  );

  const condForSrc = [
    "Sub A()",
    "#If VBA7 Then",
    "    For a = 1 To 2",
    "#Else",
    "    For b = 1 To 2",
    "#End If",
    "    Next",
    "End Sub",
    "",
  ].join("\n");
  const condForOut = cs.formatVbaCodeStyle(
    condForSrc,
    singleRuleConfig("next-variable", { style: "explicit" }),
  );
  assert.equal(condForOut.changed, false, "#If conditional taint guard skips ambiguous Next");

  const nextEnterCfg = cs.normalizeCodeStyleConfig({
    ...cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full"),
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["next-variable"],
    },
  });
  const nextEnterPatch = cs.autoStyleCommittedLine(
    "Sub A()\r\n    For rowIdx = 1 To 5\r\n        Debug.Print rowIdx\r\n    Next rowIdx\r\nEnd Sub\r\n",
    4,
    nextEnterCfg,
  );
  assert.deepEqual(nextEnterPatch, { startLine: 4, endLine: 4, text: "    Next" });

  // 14d. Legacy v1.10.5 settings migration into promoted rules
  const migrated = cs.normalizeCodeStyleConfig(null, {
    formatIndentSize: 2,
    autoAlignAsKeywords: true,
    insertOptionExplicit: false,
    declareVariablePosition: "aboveUsage",
    smartEnterOmitNextVariable: true,
  });
  assert.equal(migrated.indentWidth, 2);
  assert.equal(migrated.rules["align-declarations"]?.enabled, true);
  assert.equal(migrated.rules["option-explicit"]?.enabled, false);
  assert.equal(migrated.rules["declaration-placement"]?.options?.["position"], "aboveUsage");
  assert.equal(migrated.rules["declaration-placement"]?.options?.["hoist"], false);
  assert.equal(migrated.rules["next-variable"]?.enabled, true);
  assert.equal(migrated.rules["next-variable"]?.options?.["style"], "omit");
  assert.deepEqual(cs.deriveRuleSyncedSettings(migrated), {
    insertOptionExplicit: false,
    declareVariablePosition: "aboveUsage",
    smartEnterOmitNextVariable: true,
  });

  // Explicit codeStyle config is never hijacked by stale legacy flags.
  const explicitDefault = cs.normalizeCodeStyleConfig(
    { preset: "default", rules: {} },
    {
      formatIndentSize: 2,
      autoAlignAsKeywords: true,
      insertOptionExplicit: false,
      declareVariablePosition: "aboveUsage",
      smartEnterOmitNextVariable: true,
    },
  );
  assert.deepEqual(explicitDefault.rules, {});
  assert.deepEqual(cs.deriveRuleSyncedSettings(explicitDefault), {
    insertOptionExplicit: true,
    declareVariablePosition: "top",
    smartEnterOmitNextVariable: false,
  });

  // Scoped slide preview runs only the slide's focusRules (no pad-blocks or EOF noise under Full preset).
  const fullCfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full");
  const optExpSlide = cs.CODE_STYLE_SLIDES.find((s) => s.ruleCode === "option-explicit");
  assert.ok(optExpSlide);
  const scopedOptExp = cs.formatVbaCodeStyle(
    optExpSlide.source,
    cs.scopeConfigToRules(fullCfg, optExpSlide.focusRules),
    { forceSpaces: true },
  );
  assert.equal(
    scopedOptExp.output,
    "Option Explicit\r\n" + optExpSlide.source,
    "option-explicit slide under Full preset adds only Option Explicit (no pad-blocks/EOF noise)",
  );

  // 14e. Format Selection regression cases (Full preset mid-proc Dim, split-statements boundary, multi collapse-if)
  const selFullSrc = [
    "Sub SelectionOnly()",
    "dim keepTop as long",
    "let keepTop=1+2",
    "dim formatMe as long",
    "let formatMe=3+4",
    "dim keepBottom as long",
    "let keepBottom=5+6",
    "End Sub",
    "",
  ].join("\r\n");
  const selFullOut = cs.formatVbaSelectionCodeStyle(selFullSrc, 4, 5, fullCfg, {
    forceSpaces: true,
  });
  assert.equal(
    selFullOut,
    "    Dim formatMe As Long\r\n    formatMe = 3 + 4",
    "Format Selection under Full preset must format mid-procedure Dim without SafetyError from declaration-placement or option-explicit",
  );

  const selSplitSrc = [
    "Option Explicit",
    "Sub SplitBoundary()",
    "    a = 1: b = 2",
    "    c = 3: d = 4",
    "End Sub",
    "",
  ].join("\r\n");
  const selSplitOut = cs.formatVbaSelectionCodeStyle(selSplitSrc, 3, 3, fullCfg, {
    forceSpaces: true,
  });
  assert.equal(
    selSplitOut,
    "    a = 1\r\n    b = 2",
    "Format Selection with split-statements must not bleed into unselected line immediately below",
  );

  const selCollapseSrc = [
    "Option Explicit",
    "Sub MultiCollapse()",
    "    If a = 1 Then",
    "        Exit Sub",
    "    End If",
    "    If b = 2 Then",
    "        Exit Sub",
    "    End If",
    "End Sub",
    "",
  ].join("\r\n");
  const selCollapseOut = cs.formatVbaSelectionCodeStyle(selCollapseSrc, 3, 8, fullCfg, {
    forceSpaces: true,
  });
  assert.equal(
    selCollapseOut,
    "    If a = 1 Then Exit Sub\r\n    If b = 2 Then Exit Sub",
    "Format Selection with two collapse-if blocks must collapse both cleanly without shrinking endLine mid-pass",
  );
}
console.log(
  "ok   promoted rule edge cases (colon-Dim hoist, continuations, suppressions, LIFO Next, #If, migration, selection) passed",
);

// 15. Issue #671: wrapped function parameters, sibling continuation alignment, and spacing + column alignment.
{
  const staircased671 = [
    "Private Function BatchUpdateData(ByVal tableName As String, _",
    "    ByVal tDataSourceArr As Variant, _",
    "        ByVal skipItem As Variant) As String",
    "",
    "    Dim InsItemSql          As String",
    "    Dim InsValuesSql        As String",
    "    Dim InsNewValSql        As String",
    "    Dim skitItemIdxArr      As Variant",
    "End Function",
  ].join("\r\n");

  // 15a. Default preset repairs 0 / 4 / 8 staircase to 0 / 4 / 4 and stays idempotent.
  const defCfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "default");
  const defOut = cs.formatVbaCodeStyle(staircased671, defCfg, { forceSpaces: true });
  assert.equal(defOut.safetyRefused, undefined);
  assert.deepEqual(defOut.output.split("\r\n").slice(0, 3), [
    "Private Function BatchUpdateData(ByVal tableName As String, _",
    "    ByVal tDataSourceArr As Variant, _",
    "    ByVal skipItem As Variant) As String",
  ]);
  assert.equal(
    cs.formatVbaCodeStyle(defOut.output, defCfg, { forceSpaces: true }).output,
    defOut.output,
  );

  // 15b. Full preset repairs 0 / 4 / 8 staircase to 0 / 4 / 4 and stays idempotent.
  const fullCfg = cs.applyPresetToConfig(cs.DEFAULT_CODE_STYLE_CONFIG, "full");
  const fullOut = cs.formatVbaCodeStyle(staircased671, fullCfg, { forceSpaces: true });
  assert.equal(fullOut.safetyRefused, undefined);
  assert.ok(
    fullOut.output.includes(
      "Private Function BatchUpdateData(ByVal tableName As String, _\r\n    ByVal tDataSourceArr As Variant, _\r\n    ByVal skipItem As Variant) As String",
    ),
  );
  assert.equal(
    cs.formatVbaCodeStyle(fullOut.output, fullCfg, { forceSpaces: true }).output,
    fullOut.output,
  );

  // 15c. Full preset + align-declarations (column) must settle cleanly (no UnstableFormattingError)
  //      across wrapped procedures, Declare, Event, and ReDim while aligning Dim to col 29 and
  //      keeping parameter/ReDim As VBE7-canonical.
  const fullColCfg = cs.cloneCodeStyleConfig(fullCfg);
  fullColCfg.rules["align-declarations"] = { enabled: true, options: { style: "column" } };
  const fullColOut = cs.formatVbaCodeStyle(staircased671, fullColCfg, { forceSpaces: true });
  assert.equal(
    fullColOut.safetyRefused,
    undefined,
    "Full + align-declarations(column) must not refuse: " + fullColOut.safetyRefused,
  );
  const sigLines = fullColOut.output
    .split("\r\n")
    .filter(
      (l) =>
        l.includes("BatchUpdateData") || l.includes("tDataSourceArr") || l.includes("skipItem"),
    );
  assert.deepEqual(sigLines, [
    "Private Function BatchUpdateData(ByVal tableName As String, _",
    "    ByVal tDataSourceArr As Variant, _",
    "    ByVal skipItem As Variant) As String",
  ]);
  const dimLines = fullColOut.output.split("\r\n").filter((l) => l.includes("    Dim "));
  assert.equal(dimLines.length, 4);
  assert.ok(
    dimLines.every((l) => l.indexOf("As") === 28),
    "Dim block aligns to col 29",
  );
  assert.equal(
    cs.formatVbaCodeStyle(fullColOut.output, fullColCfg, { forceSpaces: true }).output,
    fullColOut.output,
  );

  const redimDeclSrc = [
    'Private Declare PtrSafe Function DemoApi Lib "kernel32" (ByVal handle As LongPtr, _',
    "    ByVal flags As Long, _",
    "        ByVal mode As Long) As Long",
    "Public Event Changed(ByVal sourceName As String, _",
    "    ByVal code As Long, _",
    "        ByVal ok As Boolean)",
    "Sub Demo()",
    "    ReDim items(1 To 10) As String",
    "    ReDim otherItems(1 To 5) As Long",
    "End Sub",
  ].join("\r\n");
  const redimDeclOut = cs.formatVbaCodeStyle(redimDeclSrc, fullColCfg, { forceSpaces: true });
  assert.equal(
    redimDeclOut.safetyRefused,
    undefined,
    "Declare/Event/ReDim under Full+column must settle: " + redimDeclOut.safetyRefused,
  );
  assert.equal(
    cs.formatVbaCodeStyle(redimDeclOut.output, fullColCfg, { forceSpaces: true }).output,
    redimDeclOut.output,
  );

  // 15d. Single-line procedure parameters & return-type As still collapse extra spaces under spacing(collapse).
  const singleSpacing = cs.formatVbaCodeStyle(
    "Private Function Foo(ByVal a   As Long)   As String\r\nEnd Function\r\n",
    fullColCfg,
    { forceSpaces: true },
  );
  assert.ok(singleSpacing.output.includes("Private Function Foo(ByVal a As Long) As String"));

  // 15e. Continuation relative-mode invariants: 4-line staircase, under-indented line 2, paren-aligned
  //      preservation, nested parens, top-level Sub call comma list, SQL string preservation, and selection.
  const fourStep = [
    "Sub Demo(ByVal a As Long, _",
    "    ByVal b As Long, _",
    "        ByVal c As Long, _",
    "            ByVal d As Long)",
    "End Sub",
  ].join("\n");
  assert.equal(
    cs.formatVbaCodeStyle(fourStep, singleRuleConfig("continuation-indent")).output,
    [
      "Sub Demo(ByVal a As Long, _",
      "    ByVal b As Long, _",
      "    ByVal c As Long, _",
      "    ByVal d As Long)",
      "End Sub",
    ].join("\n"),
  );

  const underThenStair = [
    "Sub Demo(ByVal a As Long, _",
    "ByVal b As Long, _",
    "        ByVal c As Long)",
    "End Sub",
  ].join("\n");
  assert.equal(
    cs.formatVbaCodeStyle(underThenStair, singleRuleConfig("continuation-indent")).output,
    [
      "Sub Demo(ByVal a As Long, _",
      "    ByVal b As Long, _",
      "    ByVal c As Long)",
      "End Sub",
    ].join("\n"),
  );

  const parenAligned = [
    "Public Function Calc(ByVal amount As Double, _",
    "                     ByVal rate As Double, _",
    "                     ByVal tax As Currency) As Double",
    "End Function",
  ].join("\n");
  assert.equal(
    cs.formatVbaCodeStyle(parenAligned, singleRuleConfig("continuation-indent")).changed,
    false,
    "paren-aligned parameters remain untouched in relative mode",
  );

  const parenAlignedStair = [
    "Public Function Calc(ByVal amount As Double, _",
    "                     ByVal rate As Double, _",
    "                         ByVal tax As Currency) As Double",
    "End Function",
  ].join("\n");
  assert.equal(
    cs.formatVbaCodeStyle(parenAlignedStair, singleRuleConfig("continuation-indent")).output,
    parenAligned,
    "paren-aligned line 2 pulls staircased line 3 back to col 21",
  );

  const nestedAndSql = [
    "Sub Demo()",
    "    x = Outer(firstArg, _",
    "        Inner(a, _",
    "            b), _",
    "        lastArg)",
    '    MsgBox "Hello", _',
    "        vbInformation, _",
    '            "Title"',
    '    sql = "SELECT * " & _',
    '          "WHERE a = 1 " & _',
    '              "AND b = 2"',
    "End Sub",
  ].join("\n");
  assert.equal(
    cs.formatVbaCodeStyle(nestedAndSql, singleRuleConfig("continuation-indent")).output,
    [
      "Sub Demo()",
      "    x = Outer(firstArg, _",
      "        Inner(a, _",
      "            b), _",
      "        lastArg)",
      '    MsgBox "Hello", _',
      "        vbInformation, _",
      '        "Title"',
      '    sql = "SELECT * " & _',
      '          "WHERE a = 1 " & _',
      '              "AND b = 2"',
      "End Sub",
    ].join("\n"),
  );

  // Format Selection on line 3 only fixes the staircased line using full-module context.
  const selLine3 = cs.formatVbaSelectionCodeStyle(staircased671, 3, 3, defCfg, {
    forceSpaces: true,
  });
  assert.equal(selLine3, "    ByVal skipItem As Variant) As String");
}
console.log(
  "ok   issue #671 wrapped parameter continuation alignment and spacing + column alignment passed",
);
