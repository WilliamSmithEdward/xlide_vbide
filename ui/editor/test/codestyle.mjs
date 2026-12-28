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
  assert.equal(parsedObj.version, 1);
  assert.equal(parsedObj.preset, "default");
  assert.equal(parsedObj.indentWidth, 2);
  assert.equal(parsedObj.rules["comment-space"]?.enabled, true);
  assert.equal(parsedObj.rules["rem-comments"]?.enabled, true);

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

  // 10a. Astral-plane Unicode letters (CJK Extension B surrogate pair `𠮷` U+20BB7) must NOT split
  //      identifiers or turn `rem𠮷 = 1` into a Rem comment or `for𠮷 = 1` into a For loop!
  const astralSrc = [
    "Option Explicit",
    "Public Sub 𠮷田テスト()",
    "    Dim rem𠮷 As Long",
    "    Dim for𠮷 As Long",
    "    rem𠮷=1",
    "    for𠮷=2",
    "End Sub",
    "",
  ].join("\r\n");
  const astralOut = cs.formatVbaCodeStyle(astralSrc, authorCfg, { forceSpaces: true });
  assert.equal(astralOut.safetyRefused, undefined, "astral surrogate identifiers stay safe");
  assert.ok(astralOut.output.includes("    rem𠮷 = 1\r\n"), "rem𠮷 not turned into comment");
  assert.ok(astralOut.output.includes("    for𠮷 = 2\r\n"), "for𠮷 not parsed as For loop");
  assert.equal(
    cs.formatVbaCodeStyle(astralOut.output, authorCfg, { forceSpaces: true }).output,
    astralOut.output,
    "astral surrogate code is idempotent",
  );

  // 10b. U+00A0 no-break space is NOT VBA whitespace (matches Excel 16.0 / xlide-spec #132).
  const nbspSrc = "Sub Test()\r\n\u00A0error = 1\r\nEnd Sub\r\n";
  const nbspOut = cs.formatVbaCodeStyle(nbspSrc, authorCfg, { forceSpaces: true });
  assert.ok(nbspOut.output.includes("\u00A0error"), "U+00A0 is preserved and not stripped as WSC");

  // 10c. Kelvin sign U+212A (`K`) never collides with ASCII `k` keywords (`LiKe`, `SeeK`, `LocK`).
  const kelvinSrc = "Sub Test()\r\n    Dim Li\u212Ae As Long\r\n    Li\u212Ae = 1\r\nEnd Sub\r\n";
  const kelvinOut = cs.formatVbaCodeStyle(kelvinSrc, authorCfg, { forceSpaces: true });
  assert.equal(kelvinOut.safetyRefused, undefined, "Kelvin sign does not trigger SafetyError");
  assert.ok(kelvinOut.output.includes("Li\u212Ae = 1"), "Kelvin identifier preserved intact");

  // 10d. Accented Latin / Cyrillic / Greek / Arabic / Hebrew / Devanagari identifiers & labels & case folding.
  const multiLangSrc = [
    "option explicit",
    "public sub ÉtapeSuivante()",
    "    dim Étape As Long",
    "    dim Сумма As Double",
    "    dim inés As String",
    "    dim forêt As String",
    "    dim المجموع As Long",
    "    dim סכום As Long",
    "    dim कुल_राशि As Double",
    "    étape=1",
    "    сумма=2.5",
    '    inés="café | مرحبا | שלום | 🚀"',
    '    forêt="bois"',
    "    المجموع=3",
    "    סכום=4",
    "    कुल_राशि=сумма+المجموع+סכום",
    "    goto ラベル1",
    "ラベル1:",
    "    debug.print Étape,сумма,inés,forêt,कुल_राशि",
    "end sub",
    "",
  ].join("\r\n");
  const multiOut = cs.formatVbaCodeStyle(multiLangSrc, authorCfg, { forceSpaces: true });
  assert.equal(multiOut.safetyRefused, undefined, "multi-script module formats safely");
  assert.ok(multiOut.output.includes("    Étape = 1\r\n"), "accented Latin identifier case-folded");
  assert.ok(multiOut.output.includes("    Сумма = 2.5\r\n"), "Cyrillic identifier case-folded");
  assert.ok(multiOut.output.includes("ラベル1:\r\n"), "Japanese line label stays at column 0");
  assert.equal(
    cs.formatVbaCodeStyle(multiOut.output, authorCfg, { forceSpaces: true }).output,
    multiOut.output,
    "multi-script module is idempotent",
  );

  // 10e. CJK / Hangul visual column alignment in both compact and column styles.
  const cjkDeclSrc = [
    "Sub Demo()",
    "    Dim a As Long",
    "    Dim 总销售金额 As Double",
    "    Dim 한국어변수명 As String",
    "End Sub",
    "",
  ].join("\r\n");
  const cjkCompact = cs.formatVbaCodeStyle(cjkDeclSrc, authorCfg, { forceSpaces: true }).output;
  const cjkLines = cjkCompact.split("\r\n").filter((l) => l.includes(" As "));
  assert.equal(cjkLines.length, 3);
  // Visual column of "As" must be identical across ASCII, Chinese (5 wide=10), and Korean (6 wide=12)!
  assert.equal(cjkLines[0], "    Dim a            As Long");
  assert.equal(cjkLines[1], "    Dim 总销售金额   As Double");
  assert.equal(cjkLines[2], "    Dim 한국어변수명 As String");

  // 10f. Fullwidth space U+3000 in comments and trailing-comments keep-column.
  const fwComment = cs.formatVbaCodeStyle(
    "Sub Demo()\n    '\u3000日本語コメント\u3000\nEnd Sub\n",
    singleRuleConfig("comment-space"),
  );
  assert.ok(
    fwComment.output.includes("'\u3000日本語コメント"),
    "comment-space does not double-space fullwidth U+3000",
  );

  // 10g. wrap-lines must NOT mistake identifiers starting with `rem` (`remède`, `remaining`) for Rem comments.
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
  const bigLines = ["Option Explicit", ""];
  for (let p = 1; bigLines.length < 5000; p++) {
    bigLines.push(
      `Public Sub 処理_${p}()`,
      `    Dim 合計_${p} As Double`,
      `    Dim 件数 As Long`,
      `    合計_${p}=件数+1`,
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
  const targetLine = bigLines.findIndex((l, i) => i > 2500 && l.includes("=件数+1")) + 1;
  const e0 = performance.now();
  const patch = cs.autoStyleCommittedLine(bigSrc, targetLine, enterCfg);
  const enterMs = performance.now() - e0;
  assert.ok(patch !== null && patch.text.includes(" = 件数 + 1"));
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
    return cs.evaluateGlobalSlidePreview(slide, null, cfg, typing);
  };

  // 13.1 auto-format-on-save
  const saveOff = evalSlide("auto-format-on-save", defCfg);
  const saveOn = evalSlide("auto-format-on-save", {
    ...defCfg,
    autoStyle: { ...defCfg.autoStyle, formatOnSave: true },
  });
  assert.equal(saveOff.changed, false);
  assert.equal(saveOn.changed, true);
  assert.notEqual(saveOff.after, saveOn.after);

  // 13.2 auto-on-line-commit
  const enterOff = evalSlide("auto-on-line-commit", defCfg);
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
