/*
 * Live Excel integration test for Issues #569 and #570:
 *   - #569: Theme Editor Git Decorations & Comment Tags Styling vertical control alignment (Dark & Light)
 *   - #570: Interactive Code Style modal (Default/Author/Minimal presets, master Auto-style toggle,
 *           custom presets Save As/Save/Rename/Delete + persistence, 24 rules, live slideshow preview,
 *           Format Document & Selection under Default & Author including Japanese CJK alignment,
 *           selective on-Enter auto-styling, Format-on-Save handshake, and Japanese + Arabic RTL UI).
 *
 * Uses a disposable module inside the open fixture workbook and restores all settings on exit.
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

console.log(`Live Code Style & Theme Alignment suite on project: ${project.project}\n`);

const MOD_NAME = "CodeStyleLiveTest";
const initialSettings = await api.settings();
const originalLanguage = initialSettings.language ?? "en";
const originalTheme = initialSettings.theme ?? "dark";
const originalIndent = initialSettings.formatIndentSize ?? 4;
const originalCodeStyle = initialSettings.codeStyle ?? null;

async function until(what, predicate, budgetMs = 15000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const answer = await predicate();
    if (answer) return answer;
    await wait(150);
  }
  throw new Error(`timed out waiting for ${what}`);
}

async function switchLanguage(lang, expectedDir = "ltr") {
  await api.settings({ language: lang });
  await until(
    `language ${lang} (${expectedDir}) active`,
    async () => {
      const state = await api.ask(`({
        lang: document.documentElement.lang,
        dir: document.documentElement.dir || 'ltr',
      })`);
      return state.lang === lang && state.dir === expectedDir ? state : null;
    },
    12000,
  );
  await wait(150);
}

async function setCodeStyleJson(obj) {
  await api.settings({ codeStyle: JSON.stringify(obj) });
  await wait(250);
}

async function readEditorText() {
  const res = await api.readModule(MOD_NAME, project.projectId, { live: true }).catch(() => null);
  return res?.text ?? null;
}

try {
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api.settings({ language: "en", theme: "dark" });
  await setCodeStyleJson({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: [],
    },
  });

  // Clean any leftover disposable module
  await api
    .pane("close", { module: MOD_NAME, project: project.projectId, answer: "discard" })
    .catch(() => {});
  await api.component("remove", { name: MOD_NAME, project: project.projectId }).catch(() => {});

  // --- 1. Issue #569: Theme Editor Git & Tags alignment live in Dark and Light themes ---
  console.log("=== 1. Issue #569: Theme Editor Git Decorations & Comment Tags alignment ===");
  for (const theme of ["dark", "light"]) {
    await api.settings({ theme });
    await wait(200);
    await api.act("toolbar", { command: "openThemes" });
    await until("theme dialog open", () => api.ask(`!!document.getElementById('theme-card')`), 8000);
    const alignInfo = await api.ask(`(async () => {
      const tabs = [...document.querySelectorAll('#theme-card .theme-tab')];
      tabs[3]?.click();
      await new Promise((r) => setTimeout(r, 80));
      const rows = [...document.querySelectorAll('#theme-card .theme-color-row')];
      const byCol = new Map();
      const pw = [];
      for (const row of rows) {
        const colKey = Math.round(row.getBoundingClientRect().left / 40) * 40;
        let b = byCol.get(colKey);
        if (!b) {
          b = { sw: [], hx: [], pr: [] };
          byCol.set(colKey, b);
        }
        const s = row.querySelector('.theme-swatch-wrap, input[type="color"]');
        const h = row.querySelector('.theme-hex-input');
        const p = row.querySelector('.theme-preview-git, .theme-preview-tag');
        if (s) b.sw.push(Math.round(s.getBoundingClientRect().left));
        if (h) b.hx.push(Math.round(h.getBoundingClientRect().left));
        if (p) {
          const r = p.getBoundingClientRect();
          b.pr.push(Math.round(r.left));
          pw.push(Math.round(r.width));
        }
      }
      const spread = (a) => (a.length ? Math.max(...a) - Math.min(...a) : 999);
      const cols = [...byCol.entries()].map(([col, b]) => ({
        col,
        sw: spread(b.sw),
        hx: spread(b.hx),
        pr: spread(b.pr),
      }));
      return {
        rows: rows.length,
        cols,
        pwSpread: spread(pw),
      };
    })()`);
    check(
      `#569 Theme Editor Git & Tags rows align vertically in live Excel (${theme} theme)`,
      alignInfo.rows === 9 &&
        alignInfo.cols.length >= 1 &&
        alignInfo.cols.every((c) => c.sw <= 1 && c.hx <= 1 && c.pr <= 1) &&
        alignInfo.pwSpread <= 1,
      JSON.stringify(alignInfo),
    );
    await api.act("closeDialogs");
    await wait(120);
  }
  await api.settings({ theme: "dark" });
  await wait(150);

  // --- 2. Create disposable VBA module and open it ---
  console.log("\n=== 2. Issue #570: Disposable module + Code Style modal + Custom Presets ===");
  const messyVba = [
    "option explicit",
    "public gWitness as long",
    "rem Calculate total with accented names",
    "public sub RunWitness()",
    "dim a as long",
    "dim MontantÉté as double",
    "let a=10",
    "MontantÉté=a*2+5 'calc",
    "if MontantÉté>20 then",
    "gWitness=clng(MontantÉté)",
    "endif",
    "end sub",
  ].join(CRLF);

  await api.component("add", { name: MOD_NAME, kind: "standard", project: project.projectId });
  await api.writeModule(MOD_NAME, messyVba, project.projectId, { by: "developer" });
  await api.pane("open", { module: MOD_NAME, project: project.projectId });
  await until(
    `${MOD_NAME} open in Monaco`,
    async () => {
      const txt = await readEditorText();
      return txt && txt.includes("RunWitness") ? txt : null;
    },
    10000,
  );

  // Open Code Style modal via Settings launcher
  await api.act("settings");
  await until("Settings open", () => api.ask(`!!document.getElementById('setting-open-codeStyle')`), 8000);
  await api.ask(`document.getElementById('setting-open-codeStyle')?.click()`);
  await until("Code Style modal open", () => api.ask(`!!document.getElementById('codestyle-card')`), 8000);

  const modalAudit = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const card = document.getElementById('codestyle-card');
    const presetIds = [...card.querySelectorAll('.cs-preset-btn')].map((b) => b.dataset.preset);
    const ruleCount = card.querySelectorAll('.cs-rule-card').length;

    // Slideshow Next & View modes
    const slideSel = document.getElementById('codestyle-slide-select');
    const slide0 = slideSel.value;
    document.getElementById('codestyle-slide-next').click();
    await sleep(60);
    const slide1 = slideSel.value;
    const activeOpt = [...slideSel.options].find((o) => o.textContent.includes('${MOD_NAME}'));

    // Switch to Author preset -> verify live diff changes
    card.querySelector('.cs-preset-btn[data-preset="author"]').click();
    await sleep(80);
    const authorText = document.getElementById('codestyle-preview-output').textContent;

    // Flip master Auto-style toggle OFF -> paused banner & 0 changes
    const master = document.getElementById('codestyle-master-toggle');
    master.click();
    await sleep(80);
    const pausedVisible = !document.getElementById('codestyle-paused-banner').hidden;
    const pausedBadge = document.getElementById('codestyle-diff-stat').textContent.trim();
    const pausedText = document.getElementById('codestyle-preview-output').textContent;
    master.click();
    await sleep(80);

    // Save custom preset -> Rename -> verify active custom pill
    document.getElementById('codestyle-preset-save-as').click();
    await sleep(50);
    const nameIn = document.getElementById('codestyle-preset-name-input');
    nameIn.value = 'Live QA Style';
    document.getElementById('codestyle-preset-name-confirm').click();
    await sleep(120);
    const savedPill = !!card.querySelector('.cs-preset-btn[data-preset="custom:live-qa-style"]');

    // Rename custom preset
    document.getElementById('codestyle-preset-rename').click();
    await sleep(50);
    nameIn.value = 'Live QA Renamed';
    document.getElementById('codestyle-preset-name-confirm').click();
    await sleep(120);
    const renamedLabel = card.querySelector('.cs-preset-btn[data-preset="custom:live-qa-style"] span')?.textContent?.trim();

    // Click a setting label -> pops straight to its dedicated slide without toggling checkbox
    const alignCard = card.querySelector('.cs-rule-card[data-rule-code="align-declarations"]');
    const alignBefore = alignCard?.querySelector('input[type="checkbox"]')?.checked;
    alignCard?.querySelector('.cs-rule-select-btn')?.click();
    await sleep(60);
    const alignAfter = alignCard?.querySelector('input[type="checkbox"]')?.checked;
    const alignSelected = slideSel.options[slideSel.selectedIndex]?.textContent?.includes('Align');
    const hasResizeHandle = !!document.getElementById('codestyle-resize-handle');

    // Toggle Whitespace glyphs + test Japanese CJK alignment live in sandbox under Author preset
    document.getElementById('codestyle-toggle-ws').click();
    await sleep(50);
    const hasWsGlyph = !!card.querySelector('.cs-ws-glyph');
    document.getElementById('codestyle-toggle-ws').click();

    document.getElementById('codestyle-toggle-sandbox').click();
    await sleep(40);
    const sandbox = document.getElementById('codestyle-sandbox-input');
    sandbox.value = 'Sub Demo()\\nDim a As Long\\nDim 合計金額 As Double\\nEnd Sub';
    sandbox.dispatchEvent(new Event('input', { bubbles: true }));
    await sleep(220);
    const cjkPreviewText = document.getElementById('codestyle-preview-output').textContent;
    document.getElementById('codestyle-toggle-sandbox').click();

    return {
      presetIds,
      ruleCount,
      slideMoved: slide0 !== slide1,
      hasActiveModuleSlide: !!activeOpt,
      hasResizeHandle,
      labelJumpedWithoutToggle: alignBefore === alignAfter && alignSelected,
      pausedVisible,
      pausedBadge,
      diffChangedOnToggle: authorText !== pausedText,
      savedPill,
      renamedLabel,
      hasWsGlyph,
      cjkAligned:
        cjkPreviewText.includes('Dim a        As Long') &&
        cjkPreviewText.includes('Dim 合計金額 As Double'),
    };
  })()`);

  check(
    "#570 Code Style modal exposes 3 presets, 24 per-rule slides + Active Module, resize handle, label-click jump, master toggle, CJK sandbox, and Custom Preset Save/Rename",
    JSON.stringify(modalAudit.presetIds) === JSON.stringify(["default", "author", "minimal"]) &&
      modalAudit.ruleCount === 24 &&
      modalAudit.slideMoved &&
      modalAudit.hasActiveModuleSlide &&
      modalAudit.hasResizeHandle &&
      modalAudit.labelJumpedWithoutToggle &&
      modalAudit.pausedVisible &&
      modalAudit.diffChangedOnToggle &&
      modalAudit.savedPill &&
      modalAudit.renamedLabel === "Live QA Renamed" &&
      modalAudit.hasWsGlyph &&
      modalAudit.cjkAligned,
    JSON.stringify(modalAudit),
  );

  // Verify custom preset persisted to C# host settings!
  await wait(250);
  const persisted = await api.settings();
  check(
    "#570 Custom preset round-trips and persists cleanly in C# ProductSettings",
    persisted.codeStyle?.preset === "custom:live-qa-style" &&
      persisted.codeStyle?.customPresets?.["live-qa-style"]?.name === "Live QA Renamed",
    JSON.stringify({
      preset: persisted.codeStyle?.preset,
      custom: persisted.codeStyle?.customPresets?.["live-qa-style"]?.name,
    }),
  );

  // Delete the custom preset cleanly inside modal, close modal
  await api.ask(`document.getElementById('codestyle-preset-delete')?.click()`);
  await wait(200);
  await api.act("closeDialogs");
  await wait(150);

  // --- 3. Live Format Document under Default and Author + Live VBA Execution ---
  console.log("\n=== 3. Live Format Document (Default & Author) + VBA Execution ===");
  await setCodeStyleJson({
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
  await api.act("format");
  await wait(350);
  const defaultFormatted = await readEditorText();
  check(
    "#570 Default preset formats indentation, keywords, and spaces while keeping Rem, Let, unaligned Dim, and compact comments",
    defaultFormatted &&
      !defaultFormatted.includes("\t") &&
      defaultFormatted.includes("Option Explicit") &&
      defaultFormatted.includes("    Dim a As Long") &&
      defaultFormatted.includes("    Dim MontantÉté As Double") &&
      defaultFormatted.includes("    Let a = 10") &&
      defaultFormatted.includes("MontantÉté = a * 2 + 5 'calc") &&
      defaultFormatted.includes("Rem Calculate total"),
    defaultFormatted?.slice(0, 320),
  );

  await setCodeStyleJson({
    enabled: true,
    preset: "author",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel", "word", "powerpoint", "access"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });
  await api.act("format");
  await wait(350);
  const authorFormatted = await readEditorText();
  check(
    "#570 Author preset formats Rem->apostrophe, drops Let, collapses single-line If, spaces comments, and aligns accented Dim block",
    authorFormatted &&
      !authorFormatted.includes("\t") &&
      authorFormatted.includes("' Calculate total") &&
      !authorFormatted.includes("Let a") &&
      authorFormatted.includes("MontantÉté = a * 2 + 5 ' calc") &&
      authorFormatted.includes("If MontantÉté > 20 Then gWitness = CLng(MontantÉté)") &&
      authorFormatted.includes("    Dim a          As Long") &&
      authorFormatted.includes("    Dim MontantÉté As Double"),
    authorFormatted,
  );

  // Sync and execute RunWitness in real Excel to prove formatted VBA compiles & runs identically!
  await wait(500);
  const runOut = await api.immediate(`${MOD_NAME}.RunWitness`);
  const evalOut = await api.immediate(`?${MOD_NAME}.gWitness`);
  check(
    "#570 Author-formatted accented VBA module compiles and executes identically in live Excel (gWitness=25)",
    !runOut?.failed && !evalOut?.failed && String(evalOut?.text ?? "").trim() === "25",
    JSON.stringify({ runOut, evalOut }),
  );

  // --- 4. Selective On-Enter Auto-Styling Live ---
  console.log("\n=== 4. Selective On-Enter Auto-Styling ===");
  const enterBase = [
    "Option Explicit",
    "",
    "Public Sub EnterTest()",
    "    Dim x As Long",
    "    Dim longCounter As Long",
    "    ",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD_NAME, enterBase, project.projectId, { by: "developer" });
  await until(
    "EnterTest loaded in Monaco",
    async () => {
      const t = await readEditorText();
      return t && t.includes("EnterTest") ? t : null;
    },
    8000,
  );

  // 4a. Only `spacing` active on Enter -> typing `x=1+2` then pressing Enter formats it to `x = 1 + 2`
  await setCodeStyleJson({
    enabled: true,
    preset: "author",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: ["spacing"] },
  });
  await api.caret(6, { module: MOD_NAME, column: 5, project: project.projectId });
  await api.act("focusEditor");
  await api.type("x=1+2");
  await wait(80);
  await api.act("press", { key: "Enter" });
  await wait(300);
  const afterEnterSpacing = await readEditorText();
  check(
    "#570 Selective Enter auto-styling formats committed line when spacing is opted in",
    afterEnterSpacing && afterEnterSpacing.includes("    x = 1 + 2"),
    afterEnterSpacing,
  );

  // 4b. Turn `spacing` OFF in lineCommitRules -> typing `x=3+4` then pressing Enter leaves it untouched
  await setCodeStyleJson({
    enabled: true,
    preset: "author",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [] },
  });
  await api.caret(7, { module: MOD_NAME, column: 5, project: project.projectId });
  await api.act("focusEditor");
  await api.type("x=3+4");
  await wait(80);
  await api.act("press", { key: "Enter" });
  await wait(300);
  const afterEnterOff = await readEditorText();
  check(
    "#570 Turning off spacing in lineCommitRules leaves newly committed line untouched on Enter",
    afterEnterOff && afterEnterOff.includes("x=3+4"),
    afterEnterOff,
  );

  // 4c. Master enabled=false disables Format Document completely (even though Author preset would align Dim x / Dim longCounter)
  await setCodeStyleJson({
    enabled: false,
    preset: "author",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: true, onQuickFix: true, lineCommitRules: ["spacing"] },
  });
  const beforeDisabledFmt = await readEditorText();
  await api.act("format");
  await wait(250);
  const afterDisabledFmt = await readEditorText();
  check(
    "#570 Master Auto-style rules toggle OFF prevents Format Document from altering code",
    beforeDisabledFmt === afterDisabledFmt &&
      afterDisabledFmt.includes("    Dim x As Long") &&
      !afterDisabledFmt.includes("    Dim x           As Long"),
    JSON.stringify({ same: beforeDisabledFmt === afterDisabledFmt }),
  );

  // --- 5. Format-on-Save Handshake Live ---
  console.log("\n=== 5. Format-on-Save Handshake ===");
  const saveSkeleton = ["Option Explicit", "Sub SaveDemo()", "", "End Sub"].join(CRLF);
  await api.writeModule(MOD_NAME, saveSkeleton, project.projectId, { by: "developer" });
  await until(
    "SaveDemo loaded",
    async () => {
      const t = await readEditorText();
      return t && t.includes("SaveDemo") ? t : null;
    },
    8000,
  );
  await setCodeStyleJson({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
  });
  // Type unindented, unspaced VBA directly in Monaco so the buffer is dirty before Save
  await api.caret(3, { module: MOD_NAME, column: 1, project: project.projectId });
  await api.act("focusEditor");
  await api.type("dim q as long");
  await api.act("press", { key: "Enter" });
  await api.type("q=7+8");
  await wait(120);
  await api.command("save");
  const afterSave = await until(
    "format-on-save applied to active module",
    async () => {
      const t = await readEditorText();
      return t && t.includes("    Dim q As Long") && t.includes("    q = 7 + 8") ? t : null;
    },
    10000,
  );
  check(
    "#570 Format-on-Save triggers formatBeforeSave handshake and formats active module cleanly",
    !!afterSave && afterSave.includes("    Dim q As Long") && afterSave.includes("    q = 7 + 8"),
    afterSave,
  );

  // --- 6. Non-English Live UI Rendering (Japanese + Arabic RTL) ---
  console.log("\n=== 6. Non-English Live UI Rendering (Japanese & Arabic RTL) ===");
  await switchLanguage("ja", "ltr");
  await api.act("codeStyle");
  await until("Japanese Code Style modal open", () => api.ask(`!!document.getElementById('codestyle-card')`), 8000);
  const jaModal = await api.ask(`({
    title: document.querySelector('#codestyle-head .cs-head-title')?.textContent?.trim(),
    master: document.querySelector('.cs-master-toggle span')?.textContent?.trim(),
    saveAs: document.getElementById('codestyle-preset-save-as')?.textContent?.trim(),
    previewDir: document.getElementById('codestyle-preview-output')?.dir,
  })`);
  check(
    "#570 Code Style modal localizes cleanly in Japanese",
    /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaModal.title ?? "") &&
      /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaModal.master ?? "") &&
      /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaModal.saveAs ?? "") &&
      jaModal.previewDir === "ltr",
    JSON.stringify(jaModal),
  );
  await api.act("closeDialogs");
  await wait(120);

  await switchLanguage("ar", "rtl");
  await api.act("codeStyle");
  await until("Arabic RTL Code Style modal open", () => api.ask(`!!document.getElementById('codestyle-card')`), 8000);
  const arModal = await api.ask(`({
    docDir: document.documentElement.dir,
    title: document.querySelector('#codestyle-head .cs-head-title')?.textContent?.trim(),
    master: document.querySelector('.cs-master-toggle span')?.textContent?.trim(),
    previewDir: document.getElementById('codestyle-preview-output')?.dir,
    sandboxDir: document.getElementById('codestyle-sandbox-input')?.dir,
    codePillDir: document.querySelector('#codestyle-card .cs-rule-code')?.dir,
  })`);
  check(
    "#570 Code Style modal localizes cleanly in Arabic RTL while keeping VBA preview/sandbox/pills LTR",
    arModal.docDir === "rtl" &&
      /[\u0600-\u06FF]/.test(arModal.title ?? "") &&
      /[\u0600-\u06FF]/.test(arModal.master ?? "") &&
      arModal.previewDir === "ltr" &&
      arModal.sandboxDir === "ltr" &&
      arModal.codePillDir === "ltr",
    JSON.stringify(arModal),
  );
  await api.act("closeDialogs");
} finally {
  console.log("\n=== Cleanup ===");
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api
    .pane("close", { module: MOD_NAME, project: project.projectId, answer: "discard" })
    .catch(() => {});
  await api.component("remove", { name: MOD_NAME, project: project.projectId }).catch(() => {});
  await api
    .settings({
      language: originalLanguage,
      theme: originalTheme,
      formatIndentSize: originalIndent,
      codeStyle: originalCodeStyle ? JSON.stringify(originalCodeStyle) : "null",
    })
    .catch(() => {});
  await api.command("save").catch(() => {});
}

process.exitCode = done();
