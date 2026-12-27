/*
 * Comprehensive live Excel custom integration suite for:
 *   - Multi-module Regions pane (nested depths, colon/unnamed/Rem/#region syntax, unclosed outer
 *     guard, ScopeSelect narrowing + Show All, filter + Show All, cross-module jump, per-region
 *     fold/unfold sync, Fold All / Unfold All, live typing refresh, Format Document preservation).
 *   - Outline pane multi-depth Region grouping (default expanded, procedure-internal nested
 *     regions, manual collapse, Collapse All / Expand All, cursor-follow deepest highlight,
 *     filtering, sorting, multi-depth keyboard navigation).
 *   - Non-English live verification across Japanese (ja), Arabic (ar, full RTL layout & geometry),
 *     German (de), and live Excel pseudolocale audit on real populated panes (Regions, Outline,
 *     Changes full view, Toolbar Folding flyout, Profiler, and Break Mode Locals inline edit +
 *     localized context menus & VBE runtime errors).
 *
 * Uses disposable modules inside the open fixture workbook and restores all state on exit.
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

console.log(`Live custom multi-language integration suite on project: ${project.project}\n`);

const MOD_ALPHA = "RegionsLiveAlpha";
const MOD_BETA = "RegionsLiveBeta";
const MOD_EMPTY = "RegionsLiveEmpty";
const ALL_DISPOSABLE = [MOD_ALPHA, MOD_BETA, MOD_EMPTY];

const initialSettings = await api.settings();
const originalLanguage = initialSettings.language ?? "en";

async function until(what, predicate, budgetMs = 20000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const answer = await predicate();
    if (answer) return answer;
    await wait(200);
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
  await wait(200);
}

async function isStopped() {
  const mode = (await api.breakpoints()).mode ?? (await api.state()).debugMode;
  return mode === "break";
}

// Note: CP1252-safe non-ASCII characters (Résumé, Übersicht, Straße) compile cleanly on
// English Windows VBA while exercising non-ASCII identifiers, labels, and column math.
const alphaCode = [
  "Option Explicit", // 1
  "Private Type AlphaRec", // 2
  "    Code As Long", // 3
  "    Title As String", // 4
  "End Type", // 5
  "", // 6
  "Rem @Region Legacy Rem Block", // 7
  "Private Const LEGACY_VER As Long = 1", // 8
  "Rem @End Region", // 9
  "", // 10
  "'@Region: Résumé Helpers", // 11
  "Public Sub AlphaCalc()", // 12
  "    '@Region Setup", // 13
  "    Dim counter As Long", // 14
  "    Dim résumé As Long", // 15
  "    Dim label As String", // 16
  "    '@Region Init Values", // 17
  "    counter = 10", // 18
  "    résumé = 5", // 19
  "    label = \"Straße\"", // 20
  "    '@End Region", // 21
  "    '@End Region", // 22
  "    Debug.Print \"ALPHA:\" & counter & \"|\" & résumé & \"|\" & label", // 23
  "End Sub", // 24
  "", // 25
  "Private Function AlphaHelper(ByVal v As Long) As Long", // 26
  "    AlphaHelper = v * 2", // 27
  "End Function", // 28
  "'@End Region", // 29
  "", // 30
  "'@Region", // 31 (unnamed region)
  "Public Sub UnnamedProc()", // 32
  "    Dim z As Long", // 33
  "    z = 1", // 34
  "End Sub", // 35
  "'@End Region", // 36
  "", // 37
  "'@Region Unclosed Outer Should Not Indent", // 38
  "'#region Closed Inside Unclosed", // 39
  "Public Sub StillDepthZero()", // 40
  "    Dim k As Long", // 41
  "    k = 2", // 42
  "End Sub", // 43
  "'#endregion", // 44
].join(CRLF);

const betaCode = [
  "Option Explicit", // 1
  "'#region Übersicht Calculations", // 2
  "Public Sub BetaRun()", // 3
  "    Dim i As Long", // 4
  "    For i = 1 To 500", // 5
  "        BetaStep", // 6
  "    Next i", // 7
  "End Sub", // 8
  "Private Sub BetaStep()", // 9
  "    Dim n As Long", // 10
  "    n = 1 + 1", // 11
  "End Sub", // 12
  "'#endregion", // 13
].join(CRLF);

const emptyCode = [
  "Option Explicit", // 1
  "Public Sub NoRegionsHere()", // 2
  "    Dim plain As Long", // 3
  "    plain = 0", // 4
  "End Sub", // 5
].join(CRLF);

try {
  await api.guard(true);
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await switchLanguage("en", "ltr");

  for (const mod of ALL_DISPOSABLE) {
    await api.component("remove", { name: mod, project: project.projectId }).catch(() => {});
  }
  await wait(300);

  for (const [mod, code] of [
    [MOD_ALPHA, alphaCode],
    [MOD_BETA, betaCode],
    [MOD_EMPTY, emptyCode],
  ]) {
    const added = await api.component("add", {
      kind: "standard",
      name: mod,
      project: project.projectId,
    });
    check(`created disposable module ${mod}`, added.ok !== false, JSON.stringify(added));
    await api.writeModule(mod, code, project.projectId, { by: "developer" });
    await api.pane("open", { module: mod, project: project.projectId });
    await wait(250);
  }

  // Activate MOD_ALPHA.
  await api.pane("open", { module: MOD_ALPHA, project: project.projectId });
  await until("Alpha module active", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith(`/${MOD_ALPHA.toLowerCase()}`) ? ui : null;
  });

  const compiled = await api.compile();
  check("all three disposable modules compile cleanly", compiled.compiled !== false, JSON.stringify(compiled));

  // ---------------------------------------------------------------------------
  // Section 1: Multi-module Regions pane (English baseline)
  // ---------------------------------------------------------------------------
  console.log("\n[1/6] Multi-module Regions pane (English baseline)");
  await api.ask(`window.xlideBridge.shell.showPane('regions')`);
  await wait(300);

  const tabPlacement = await api.ask(`(() => {
    const bm = document.querySelector('.panel-tab[data-panel="bookmarks"]');
    const strip = bm?.closest('.dock-tabs');
    const panels = strip ? [...strip.querySelectorAll('.panel-tab')].map((t) => t.dataset.panel) : [];
    return {
      bmIdx: panels.indexOf('bookmarks'),
      regIdx: panels.indexOf('regions'),
      bmText: bm?.childNodes[0]?.textContent?.trim() ?? '',
      regText: document.querySelector('.panel-tab[data-panel="regions"]')?.childNodes[0]?.textContent?.trim() ?? '',
      badge: document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')?.textContent?.trim() ?? null,
    };
  })()`);
  check("Regions tab sits directly right of Bookmarks with title and count badge",
    tabPlacement.bmIdx >= 0 &&
    tabPlacement.regIdx === tabPlacement.bmIdx + 1 &&
    tabPlacement.regText === "Regions" &&
    Number(tabPlacement.badge) >= 7,
    JSON.stringify(tabPlacement));

  const regionsBaseline = await api.ask(`(() => {
    return [...document.querySelectorAll('#regions-list .region-row')].map((row) => ({
      module: row.dataset.regionModule ?? '',
      label: row.querySelector('.message')?.textContent?.trim() ?? '',
      unnamed: row.querySelector('.message')?.classList.contains('region-unnamed') ?? false,
      where: row.querySelector('.where')?.textContent?.trim() ?? '',
      depth: Number(row.style.getPropertyValue('--region-depth') || '0'),
      start: Number(row.dataset.regionStart || '0'),
      end: Number(row.dataset.regionEnd || '0'),
      hasToggle: !!row.querySelector('.region-fold-toggle'),
    }));
  })()`);

  const alphaRows = regionsBaseline.filter((r) => r.module === MOD_ALPHA);
  const betaRows = regionsBaseline.filter((r) => r.module === MOD_BETA);
  check("Regions pane lists all 6 Alpha regions (Rem, colon, nested, unnamed, closed-inside-unclosed depth 0)",
    alphaRows.length === 6 &&
    alphaRows[0].label === "Legacy Rem Block" && alphaRows[0].depth === 0 &&
    alphaRows[1].label === "Résumé Helpers" && alphaRows[1].depth === 0 &&
    alphaRows[2].label === "Setup" && alphaRows[2].depth === 1 &&
    alphaRows[3].label === "Init Values" && alphaRows[3].depth === 2 &&
    alphaRows[4].label === "(unnamed region)" && alphaRows[4].unnamed === true && alphaRows[4].depth === 0 &&
    alphaRows[5].label === "Closed Inside Unclosed" && alphaRows[5].depth === 0 &&
    alphaRows.every((r) => r.hasToggle),
    JSON.stringify(alphaRows));

  check("Regions pane lists Beta region without active fold toggle while Alpha is active",
    betaRows.length === 1 &&
    betaRows[0].label === "Übersicht Calculations" &&
    betaRows[0].depth === 0 &&
    betaRows[0].hasToggle === false,
    JSON.stringify(betaRows));

  // Cross-module click jumps to Beta and moves fold toggle onto Beta row.
  await api.ask(`(() => {
    const betaRow = [...document.querySelectorAll('#regions-list .region-row')].find(
      (r) => r.dataset.regionModule === '${MOD_BETA}',
    );
    betaRow?.click();
  })()`);
  await until("clicking Beta region switches to Beta module", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith(`/${MOD_BETA.toLowerCase()}`) && ui.focus.line === 2
      ? ui
      : null;
  }, 8000);
  await wait(200);
  const afterBetaJump = await api.ask(`(() => {
    const betaToggle = !!document.querySelector('#regions-list .region-row[data-region-module="${MOD_BETA}"] .region-fold-toggle');
    const alphaToggle = !!document.querySelector('#regions-list .region-row[data-region-module="${MOD_ALPHA}"] .region-fold-toggle');
    return { betaToggle, alphaToggle };
  })()`);
  check("Clicking inactive module region switches tab, jumps to line 2, and moves inline fold toggle",
    afterBetaJump.betaToggle === true && afterBetaJump.alphaToggle === false,
    JSON.stringify(afterBetaJump));

  // ScopeSelect empty-in-scope + Show All when scoped to Current Module on empty module.
  await api.pane("open", { module: MOD_EMPTY, project: project.projectId });
  await until("Empty module active", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith(`/${MOD_EMPTY.toLowerCase()}`) ? ui : null;
  });
  await wait(200);
  const scopeEmptyTest = await api.ask(`(async () => {
    const sel = document.getElementById('regions-scope-module');
    sel.value = '@current';
    sel.dispatchEvent(new Event('change', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 120));
    const emptyText = document.querySelector('#regions-list .panel-empty')?.textContent?.trim() ?? '';
    const showAllBtn = document.querySelector('#regions-list .panel-empty button');
    showAllBtn?.click();
    await new Promise((r) => setTimeout(r, 120));
    const restoredCount = document.querySelectorAll('#regions-list .region-row').length;
    return { emptyText, hadShowAll: !!showAllBtn, restoredCount };
  })()`);
  check("ScopeSelect Current Module on empty module displays emptyInScope + working Show All reset",
    scopeEmptyTest.emptyText.includes(MOD_EMPTY) &&
    scopeEmptyTest.hadShowAll &&
    scopeEmptyTest.restoredCount >= 7,
    JSON.stringify(scopeEmptyTest));

  // Filter empty state + Show All reset.
  const filterEmptyTest = await api.ask(`(async () => {
    const input = document.getElementById('regions-filter');
    input.value = 'zzz_no_such_region';
    input.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 80));
    const emptyText = document.querySelector('#regions-list .panel-empty')?.textContent?.trim() ?? '';
    document.querySelector('#regions-list .panel-empty button')?.click();
    await new Promise((r) => setTimeout(r, 80));
    return { emptyText, clearedVal: input.value, restoredCount: document.querySelectorAll('#regions-list .region-row').length };
  })()`);
  check("Regions filter displays emptyFiltered + working Show All reset",
    filterEmptyTest.emptyText.includes("zzz_no_such_region") &&
    filterEmptyTest.clearedVal === "" &&
    filterEmptyTest.restoredCount >= 7,
    JSON.stringify(filterEmptyTest));

  // Jump back to Alpha, test Fold All button + Monaco Unfold All two-way sync + Live typing + Format Document.
  await api.ask(`(() => {
    const alphaRow = [...document.querySelectorAll('#regions-list .region-row')].find(
      (r) => r.dataset.regionModule === '${MOD_ALPHA}' && Number(r.dataset.regionStart) === 11,
    );
    alphaRow?.click();
  })()`);
  await until("switched back to Alpha line 11", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith(`/${MOD_ALPHA.toLowerCase()}`) && ui.focus.line === 11
      ? ui
      : null;
  }, 8000);
  await wait(250);

  const foldToolbarSync = await api.ask(`(async () => {
    document.getElementById('regions-fold-all')?.click();
    await new Promise((r) => setTimeout(r, 250));
    const afterFoldAll = [...document.querySelectorAll('#regions-list .region-row[data-region-module="${MOD_ALPHA}"] .region-fold-toggle')]
      .map((b) => ({ line: Number(b.dataset.startLine), pressed: b.getAttribute('aria-pressed'), icon: b.querySelector('.codicon')?.className ?? '' }));
    // Now unfold via Monaco editor action directly to prove onDidChangeHiddenAreas two-way sync.
    await window.xlideBridge.workspace.activeEditor().getAction('editor.unfoldAllMarkerRegions')?.run();
    await new Promise((r) => setTimeout(r, 250));
    const afterMonacoUnfold = [...document.querySelectorAll('#regions-list .region-row[data-region-module="${MOD_ALPHA}"] .region-fold-toggle')]
      .map((b) => ({ line: Number(b.dataset.startLine), pressed: b.getAttribute('aria-pressed'), icon: b.querySelector('.codicon')?.className ?? '' }));
    return { afterFoldAll, afterMonacoUnfold };
  })()`);
  check("Fold All button collapses every active region and Monaco Unfold All syncs chevrons back live",
    foldToolbarSync.afterFoldAll.length === 6 &&
    foldToolbarSync.afterFoldAll.every((b) => b.pressed === "true" && b.icon.includes("chevron-right")) &&
    foldToolbarSync.afterMonacoUnfold.every((b) => b.pressed === "false" && b.icon.includes("chevron-down")),
    JSON.stringify(foldToolbarSync));

  // Live typing a new region updates Regions pane badge & row list, then restoring removes it.
  const liveTypingResult = await api.ask(`(async () => {
    const beforeCount = document.querySelectorAll('#regions-list .region-row[data-region-module="${MOD_ALPHA}"]').length;
    const ed = window.xlideBridge.workspace.activeEditor();
    const model = ed.getModel();
    const lastLine = model.getLineCount();
    const lastCol = model.getLineMaxColumn(lastLine);
    model.pushEditOperations([], [{
      range: { startLineNumber: lastLine, startColumn: lastCol, endLineNumber: lastLine, endColumn: lastCol },
      text: "\\n'@Region Live Typed\\nDim liveVar As Long\\n'@End Region",
    }], () => null);
    await new Promise((r) => setTimeout(r, 350));
    const duringLabels = [...document.querySelectorAll('#regions-list .region-row[data-region-module="${MOD_ALPHA}"] .message')]
      .map((el) => el.textContent?.trim());
    // Restore original text via undo.
    model.undo();
    await new Promise((r) => setTimeout(r, 350));
    const afterUndoCount = document.querySelectorAll('#regions-list .region-row[data-region-module="${MOD_ALPHA}"]').length;
    return { beforeCount, hasLiveTyped: duringLabels.includes('Live Typed'), duringCount: duringLabels.length, afterUndoCount };
  })()`);
  check("Live typing a new '@Region updates Regions pane dynamically and undo removes it",
    liveTypingResult.hasLiveTyped &&
    liveTypingResult.duringCount === liveTypingResult.beforeCount + 1 &&
    liveTypingResult.afterUndoCount === liveTypingResult.beforeCount,
    JSON.stringify(liveTypingResult));

  // Format Document preserves all region directive syntaxes cleanly.
  const formatResult = await api.ask(`(async () => {
    const ed = window.xlideBridge.workspace.activeEditor();
    await ed.getAction('editor.action.formatDocument')?.run();
    await new Promise((r) => setTimeout(r, 200));
    const text = ed.getModel().getValue();
    return {
      hasColon: text.includes("'@Region: Résumé Helpers"),
      hasSetup: text.includes("    '@Region Setup"),
      hasInit: text.includes("    '@Region Init Values"),
      hasRem: text.includes("Rem @Region Legacy Rem Block"),
      hasHash: text.includes("'#region Closed Inside Unclosed"),
      hasHashEnd: text.includes("'#endregion"),
    };
  })()`);
  check("Format Document preserves '@Region, '#region, and Rem @Region directives cleanly",
    Object.values(formatResult).every(Boolean),
    JSON.stringify(formatResult));

  // ---------------------------------------------------------------------------
  // Section 2: Outline pane multi-depth Region grouping & interactions
  // ---------------------------------------------------------------------------
  console.log("\n[2/6] Outline pane multi-depth Region grouping & interactions");
  await api.ask(`window.xlideBridge.shell.showPane('outline')`);
  const outlineInit = await until("Outline shows Alpha region nodes", async () => {
    const rows = await api.ask(`(() => {
      return [...document.querySelectorAll('#outline-list .outline-row')].map((r) => ({
        name: r.querySelector('.outline-name')?.textContent?.trim() ?? '',
        detail: r.querySelector('.outline-detail')?.textContent?.trim() ?? '',
        isRegion: r.classList.contains('outline-region'),
        expanded: r.getAttribute('aria-expanded'),
        parent: r.dataset.outlineParent ?? null,
        key: r.dataset.outlineKey ?? '',
      }));
    })()`);
    return rows.some((r) => r.isRegion && r.name === "Résumé Helpers") ? rows : null;
  }, 10000);

  const resumeRegion = outlineInit.find((r) => r.isRegion && r.name === "Résumé Helpers");
  const unnamedOutline = outlineInit.find((r) => r.isRegion && r.name === "(unnamed region)");
  const remOutline = outlineInit.find((r) => r.isRegion && r.name === "Legacy Rem Block");
  const hashOutline = outlineInit.find((r) => r.isRegion && r.name === "Closed Inside Unclosed");
  check("Outline displays all 4 module-level regions expanded by default with L{start}-{end} spans",
    Boolean(resumeRegion && resumeRegion.expanded === "true" && /^L\d+-\d+$/.test(resumeRegion.detail)) &&
    Boolean(unnamedOutline && unnamedOutline.expanded === "true") &&
    Boolean(remOutline && remOutline.expanded === "true") &&
    Boolean(hashOutline && hashOutline.expanded === "true"),
    JSON.stringify(outlineInit.filter((r) => r.isRegion)));

  // Expand All -> reveals AlphaCalc -> Setup -> counter + Init Values; Collapse All -> collapses regions too.
  const outlineInteract = await api.ask(`(async () => {
    document.getElementById('outline-expand-all')?.click();
    await new Promise((r) => setTimeout(r, 120));
    const expandedNames = [...document.querySelectorAll('#outline-list .outline-row')].map((r) => ({
      name: r.querySelector('.outline-name')?.textContent?.trim() ?? '',
      isRegion: r.classList.contains('outline-region'),
      parent: r.dataset.outlineParent ?? null,
      key: r.dataset.outlineKey ?? '',
    }));

    // Cursor-follow onto Dim counter As Long (line 14) inside AlphaCalc -> Setup.
    const ed = window.xlideBridge.workspace.activeEditor();
    ed.setPosition({ lineNumber: 14, column: 9 });
    await new Promise((r) => setTimeout(r, 200));
    const currentName = document.querySelector('#outline-list .outline-row.current .outline-name')?.textContent?.trim() ?? '';

    // Manual collapse of Résumé Helpers keeps it collapsed even when moving caret.
    const resumeTwisty = [...document.querySelectorAll('#outline-list .outline-row')]
      .find((r) => r.querySelector('.outline-name')?.textContent?.trim() === 'Résumé Helpers')
      ?.querySelector('.outline-twisty');
    resumeTwisty?.click();
    await new Promise((r) => setTimeout(r, 100));
    const afterManualCollapse = [...document.querySelectorAll('#outline-list .outline-row')]
      .find((r) => r.querySelector('.outline-name')?.textContent?.trim() === 'Résumé Helpers')
      ?.getAttribute('aria-expanded');

    // Collapse All collapses every container including regions.
    document.getElementById('outline-collapse-all')?.click();
    await new Promise((r) => setTimeout(r, 100));
    const anyExpandedAfterCollapseAll = [...document.querySelectorAll('#outline-list .outline-row[aria-expanded="true"]')].length;

    // Expand All restores regions.
    document.getElementById('outline-expand-all')?.click();
    await new Promise((r) => setTimeout(r, 100));

    // Filter Outline by 'AlphaHelper': keeps Résumé Helpers + AlphaHelper, hides Legacy Rem Block.
    const filterEl = document.getElementById('outline-filter');
    filterEl.value = 'AlphaHelper';
    filterEl.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 120));
    const filteredNames = [...document.querySelectorAll('#outline-list .outline-row .outline-name')].map((e) => e.textContent?.trim());
    filterEl.value = '';
    filterEl.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 100));

    // Sort by name inside module-level region, then restore code sort.
    const sortEl = document.getElementById('outline-sort');
    sortEl.value = 'name';
    sortEl.dispatchEvent(new Event('change', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 100));
    const sortedTopNames = [...document.querySelectorAll('#outline-list .outline-row:not(.outline-child) .outline-name')].map((e) => e.textContent?.trim());
    sortEl.value = 'code';
    sortEl.dispatchEvent(new Event('change', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 100));

    // Keyboard nav: focus Résumé Helpers -> ArrowRight enters AlphaCalc -> ArrowLeft collapses AlphaCalc -> ArrowLeft returns to Résumé Helpers.
    const resumeRow = [...document.querySelectorAll('#outline-list .outline-row')]
      .find((r) => r.querySelector('.outline-name')?.textContent?.trim() === 'Résumé Helpers');
    resumeRow?.focus();
    const listEl = document.getElementById('outline-list');
    listEl.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }));
    const afterRight = document.activeElement?.querySelector?.('.outline-name')?.textContent?.trim() ?? '';
    listEl.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true }));
    const afterLeftCollapse = document.activeElement?.getAttribute?.('aria-expanded') ?? '';
    listEl.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true }));
    const afterLeftParent = document.activeElement?.querySelector?.('.outline-name')?.textContent?.trim() ?? '';

    return {
      hasSetupUnderCalc: expandedNames.some((n) => n.isRegion && n.name === 'Setup' && (n.parent ?? '').includes('Sub:alphacalc')),
      hasInitUnderSetup: expandedNames.some((n) => n.isRegion && n.name === 'Init Values' && (n.parent ?? '').includes('Region:setup')),
      hasCounterUnderSetup: expandedNames.some((n) => n.name === 'counter' && (n.parent ?? '').includes('Region:setup')),
      currentName,
      afterManualCollapse,
      anyExpandedAfterCollapseAll,
      filteredNames,
      sortedTopNames,
      afterRight,
      afterLeftCollapse,
      afterLeftParent,
    };
  })()`);

  check("Outline Expand All nests Setup -> counter & Init Values inside AlphaCalc",
    outlineInteract.hasSetupUnderCalc && outlineInteract.hasInitUnderSetup && outlineInteract.hasCounterUnderSetup,
    JSON.stringify({ s: outlineInteract.hasSetupUnderCalc, i: outlineInteract.hasInitUnderSetup, c: outlineInteract.hasCounterUnderSetup }));
  check("Outline cursor-follow highlights deepest local 'counter' inside nested Region -> Sub -> Region",
    outlineInteract.currentName === "counter",
    outlineInteract.currentName);
  check("Outline manual region collapse and Collapse All both collapse Region nodes cleanly",
    outlineInteract.afterManualCollapse === "false" && outlineInteract.anyExpandedAfterCollapseAll === 0,
    JSON.stringify({ manual: outlineInteract.afterManualCollapse, collapseAllOpen: outlineInteract.anyExpandedAfterCollapseAll }));
  check("Outline filter keeps parent Region visible for matching child procedure and hides unrelated regions",
    outlineInteract.filteredNames.includes("Résumé Helpers") &&
    outlineInteract.filteredNames.includes("AlphaHelper") &&
    !outlineInteract.filteredNames.includes("Legacy Rem Block"),
    JSON.stringify(outlineInteract.filteredNames));
  check("Outline multi-depth keyboard ArrowRight enters child, ArrowLeft collapses child, second ArrowLeft returns to parent Region",
    outlineInteract.afterRight === "AlphaCalc" &&
    outlineInteract.afterLeftCollapse === "false" &&
    outlineInteract.afterLeftParent === "Résumé Helpers",
    JSON.stringify({ afterRight: outlineInteract.afterRight, afterLeftCollapse: outlineInteract.afterLeftCollapse, afterLeftParent: outlineInteract.afterLeftParent }));

  // ---------------------------------------------------------------------------
  // Section 3: Japanese (ja) full non-English live check
  // ---------------------------------------------------------------------------
  console.log("\n[3/6] Japanese (ja) live localization check");
  await switchLanguage("ja", "ltr");

  // Check dock tabs, Regions pane UI, context menu, Outline pane, and Toolbar Folding menu in Japanese.
  await api.ask(`window.xlideBridge.shell.showPane('regions')`);
  await wait(200);
  const jaRegions = await api.ask(`(async () => {
    const tabRegions = document.querySelector('.panel-tab[data-panel="regions"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const tabBookmarks = document.querySelector('.panel-tab[data-panel="bookmarks"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const tabOutline = document.querySelector('.panel-tab[data-panel="outline"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const badge = document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')?.textContent?.trim() ?? null;
    const foldAllText = document.querySelector('#regions-fold-all > span:last-child')?.textContent?.trim() ?? '';
    const unfoldAllText = document.querySelector('#regions-unfold-all > span:last-child')?.textContent?.trim() ?? '';
    const filterPh = document.getElementById('regions-filter')?.getAttribute('placeholder') ?? '';
    const summaryText = document.getElementById('regions-summary')?.textContent?.trim() ?? '';
    const unnamedText = document.querySelector('#regions-list .region-row .region-unnamed')?.textContent?.trim() ?? '';
    const toggleTitle = document.querySelector('#regions-list .region-row .region-fold-toggle')?.title ?? '';
    // Trigger context menu on first Alpha region row.
    const firstRow = document.querySelector('#regions-list .region-row[data-region-module="${MOD_ALPHA}"]');
    const r = firstRow.getBoundingClientRect();
    firstRow.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: r.left + 12, clientY: r.top + 8 }));
    await new Promise((res) => setTimeout(res, 100));
    const ctxLabels = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent?.trim());
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await new Promise((res) => setTimeout(res, 60));

    // Check Outline in Japanese.
    window.xlideBridge.shell.showPane('outline');
    await new Promise((res) => setTimeout(res, 350));
    const outlineRows = [...document.querySelectorAll('#outline-list .outline-row.outline-region')].map((row) => ({
      name: row.querySelector('.outline-name')?.textContent?.trim() ?? '',
      detail: row.querySelector('.outline-detail')?.textContent?.trim() ?? '',
    }));

    // Check Toolbar Folding dropdown in Japanese.
    const foldGroupBtn = document.querySelector('#toolbar button[data-group="folding"]');
    foldGroupBtn?.click();
    await new Promise((res) => setTimeout(res, 100));
    const foldingLabels = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent?.trim());
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));

    return {
      tabRegions, tabBookmarks, tabOutline, badge,
      foldAllText, unfoldAllText, filterPh, summaryText, unnamedText, toggleTitle,
      ctxLabels, outlineRows, foldingLabels,
    };
  })()`);

  check("Japanese dock tab titles retitle in place while preserving Regions count badge",
    jaRegions.tabRegions === "領域" &&
    jaRegions.tabBookmarks === "ブックマーク" &&
    jaRegions.tabOutline === "アウトライン" &&
    Number(jaRegions.badge) >= 7,
    JSON.stringify({ tabRegions: jaRegions.tabRegions, tabBookmarks: jaRegions.tabBookmarks, tabOutline: jaRegions.tabOutline, badge: jaRegions.badge }));
  check("Japanese Regions pane buttons, placeholder, summary, unnamed label, and fold tooltip are fully localized",
    jaRegions.foldAllText === "すべて折りたたむ" &&
    jaRegions.unfoldAllText === "すべて展開" &&
    /領域/.test(jaRegions.filterPh) &&
    /領域/.test(jaRegions.summaryText) &&
    jaRegions.unnamedText === "(名前のない領域)" &&
    jaRegions.toggleTitle === "領域を折りたたむ",
    JSON.stringify({ foldAll: jaRegions.foldAllText, unfoldAll: jaRegions.unfoldAllText, ph: jaRegions.filterPh, sum: jaRegions.summaryText, unnamed: jaRegions.unnamedText, toggle: jaRegions.toggleTitle }));
  check("Japanese Regions context menu localizes all actions with zero raw English",
    jaRegions.ctxLabels.includes("領域を折りたたむ") &&
    jaRegions.ctxLabels.includes("すべての領域を折りたたむ") &&
    jaRegions.ctxLabels.includes("すべての領域を展開") &&
    !jaRegions.ctxLabels.some((l) => /Fold Region|Go To|Copy Name/i.test(l)),
    JSON.stringify(jaRegions.ctxLabels));
  check("Japanese Outline updates unnamed region label and line spans dynamically",
    jaRegions.outlineRows.some((r) => r.name === "(名前のない領域)") &&
    jaRegions.outlineRows.every((r) => /^行 \d+-\d+$/.test(r.detail)),
    JSON.stringify(jaRegions.outlineRows));
  check("Japanese Toolbar Folding dropdown displays localized Fold/Unfold All Regions",
    jaRegions.foldingLabels.some((l) => l.includes("すべての領域を折りたたむ")) &&
    jaRegions.foldingLabels.some((l) => l.includes("すべての領域を展開")),
    JSON.stringify(jaRegions.foldingLabels));

  // Changes full view in Japanese (#544).
  await api.ask(`window.xlideBridge.shell.showPane('changes')`);
  await api.act("changesPane", { file: project.project });
  await api.act("changesPane", { press: "refresh" });
  const jaDevRound = await until("Changes round in Japanese", async () => {
    const snap = await api.ui();
    return (snap.changes?.rounds ?? []).find(
      (r) => String(r.by).toLowerCase() === "developer" && (r.modules ?? []).some((m) => m.module === MOD_ALPHA),
    ) ?? null;
  }, 10000);
  await api.act("changesPane", { round: jaDevRound.round, module: MOD_ALPHA });
  await wait(250);
  await api.act("changesPane", { expand: true });
  await wait(250);
  const jaChangesFull = await api.ask(`(() => {
    const fullActors = [...document.querySelectorAll('#changes-full-list .changes-by')].map((el) => el.textContent?.trim());
    return { fullActors };
  })()`);
  check("Japanese Changes full view shows '開発者' and never raw 'developer'/'unattributed'",
    jaChangesFull.fullActors.includes("開発者") &&
    !jaChangesFull.fullActors.some((a) => /^(developer|unattributed)$/i.test(a ?? "")),
    JSON.stringify(jaChangesFull));

  // Profiler in Japanese (#547): 500x loop in BetaRun produces exact 500 calls, 0 Immediate leaks!
  await api.act("changesPane", { expand: false });
  await api.pane("open", { module: MOD_BETA, project: project.projectId });
  await until("Beta module active for Profiler", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith(`/${MOD_BETA.toLowerCase()}`) ? ui : null;
  });
  await api.ask(`(() => {
    window.xlideBridge.workspace.activeEditor().setPosition({ lineNumber: 3, column: 1 });
    window.xlideBridge.shell.showPane('profiler');
    document.querySelector('#immediate-clear')?.click();
  })()`);
  await wait(200);
  await api.ask(`document.getElementById('profiler-run')?.click()`);
  const jaProfResult = await until("Profiler finishes BetaRun 500x loop", async () => {
    const info = await api.ask(`(() => {
      const rows = [...document.querySelectorAll('#profiler-list .profiler-row')].map((el) => el.textContent?.trim() ?? '');
      const runBtn = document.getElementById('profiler-run');
      const runText = runBtn?.querySelector('span:last-child')?.textContent?.trim() ?? '';
      return { rows, disabled: !!runBtn?.disabled, runText };
    })()`);
    return !info.disabled && info.rows.some((r) => r.includes("BetaStep")) ? info : null;
  }, 25000);
  await wait(700);
  const jaProfImmAndSrc = await api.ask(`(() => {
    const immLines = [...document.querySelectorAll('#immediate-log .immediate-line')].map((el) => el.textContent ?? '');
    return {
      leaks: immLines.filter((l) => l.includes('[XLIDE_PROF')),
      sourceRestored: !window.xlideBridge.workspace.activeEditor().getModel().getValue().includes('xlProf'),
    };
  })()`);
  check("Japanese Profiler reports exact 500x calls on BetaStep with 0 Immediate leaks and clean source restore",
    jaProfResult.rows.some((r) => r.includes("BetaStep") && r.includes("500x")) &&
    jaProfImmAndSrc.leaks.length === 0 &&
    jaProfImmAndSrc.sourceRestored === true &&
    !/^Profile$/i.test(jaProfResult.runText),
    JSON.stringify({ rows: jaProfResult.rows, runText: jaProfResult.runText, ...jaProfImmAndSrc }));

  // Break Mode Locals inline edit & localized error in Japanese (#549).
  await api.pane("open", { module: MOD_ALPHA, project: project.projectId });
  await until("Alpha active for Break Mode", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith(`/${MOD_ALPHA.toLowerCase()}`) ? ui : null;
  });
  await api.command("clearAllBreakpoints").catch(() => {});
  await api.breakpoint(MOD_ALPHA, 23, { project: project.projectId, state: "on" });
  await wait(700);
  await api.caret(12, { module: MOD_ALPHA, project: project.projectId });
  await wait(350);
  await api.command("run");
  await until("AlphaCalc paused at line 23", isStopped, 15000);
  await api.ask(`window.xlideBridge.shell.showPane('locals')`);
  await until("Locals shows counter", async () => {
    return await api.ask(`(() => {
      const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
      return rows.some((r) => r.dataset.local === 'counter');
    })()`);
  }, 15000);

  const jaLocalsCtxAndErr = await api.ask(`(async () => {
    const row = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')].find((r) => r.dataset.local === 'counter');
    const rect = row.getBoundingClientRect();
    row.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: rect.left + 10, clientY: rect.top + 6 }));
    await new Promise((r) => setTimeout(r, 100));
    const ctxLabels = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent?.trim());
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await new Promise((r) => setTimeout(r, 80));
    // Trigger an invalid inline edit through the UI input (Type mismatch into Long counter).
    const valCell = row.querySelector('.locals-value-editable');
    valCell.click();
    await new Promise((r) => setTimeout(r, 60));
    const input = document.querySelector('#locals-table .locals-value-input');
    input.value = '"not_a_number"';
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
    await new Promise((r) => setTimeout(r, 700));
    const notice = document.getElementById('status-notice')?.textContent?.trim() ?? '';
    const counterRowAfter = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')]
      .find((r) => r.dataset.local === 'counter');
    const counterAfter = counterRowAfter?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim() ?? '';
    return { ctxLabels, notice, counterAfter };
  })()`);
  check("Japanese Break Mode Locals context menu shows '値を編集' and invalid edit displays localized Japanese Type mismatch",
    jaLocalsCtxAndErr.ctxLabels.includes("値を編集") &&
    /実行時エラー|型が一致しません/.test(jaLocalsCtxAndErr.notice) &&
    jaLocalsCtxAndErr.counterAfter === "10",
    JSON.stringify(jaLocalsCtxAndErr));

  // ---------------------------------------------------------------------------
  // Section 4: Arabic (ar) RTL live layout, geometry, Break Mode edit & Changes
  // ---------------------------------------------------------------------------
  console.log("\n[4/6] Arabic (ar) RTL live layout, geometry & Break Mode check");
  await switchLanguage("ar", "rtl");

  // Break Mode Locals context menu + localized Arabic error + valid inline edit in RTL!
  const arLocalsCheck = await api.ask(`(async () => {
    window.xlideBridge.shell.showPane('locals');
    await new Promise((r) => setTimeout(r, 150));
    const row = [...document.querySelectorAll('#locals-table .locals-row')].find((r) => r.dataset.local === 'counter');
    const rect = row.getBoundingClientRect();
    row.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: rect.left + 10, clientY: rect.top + 6 }));
    await new Promise((r) => setTimeout(r, 100));
    const ctxLabels = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent?.trim());
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await new Promise((r) => setTimeout(r, 60));

    // Invalid edit -> localized Arabic error notice.
    row.querySelector('.locals-value-editable').click();
    await new Promise((r) => setTimeout(r, 60));
    let input = document.querySelector('#locals-table .locals-value-input');
    input.value = '"not_a_number"';
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
    await new Promise((r) => setTimeout(r, 600));
    const errNotice = document.getElementById('status-notice')?.textContent?.trim() ?? '';

    // Valid edit counter -> 55 in Arabic RTL mode!
    const row2 = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')].find((r) => r.dataset.local === 'counter');
    row2.querySelector('.locals-value-editable').click();
    await new Promise((r) => setTimeout(r, 60));
    input = document.querySelector('#locals-table .locals-value-input');
    input.value = '55';
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
    await new Promise((r) => setTimeout(r, 700));
    const editedRow = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')]
      .find((r) => r.dataset.local === 'counter');
    const editedVal = editedRow?.querySelectorAll('[role="cell"]')[1]?.textContent?.trim() ?? '';
    return { ctxLabels, errNotice, editedVal };
  })()`);
  check("Arabic RTL Break Mode Locals shows 'تحرير القيمة', localizes Type mismatch in Arabic, and commits valid edit 55",
    arLocalsCheck.ctxLabels.includes("تحرير القيمة") &&
    /خطأ وقت التشغيل|عدم تطابق النوع/.test(arLocalsCheck.errNotice) &&
    arLocalsCheck.editedVal === "55",
    JSON.stringify(arLocalsCheck));

  // Resume execution and verify VBA printed ALPHA:55|5|Straße!
  await api.ask(`document.querySelector('#immediate-clear')?.click()`);
  await api.command("run");
  await until("AlphaCalc finished after Arabic RTL edit", async () => !(await isStopped()), 12000);
  const arRuntimeOut = await until("Immediate received ALPHA:55", async () => {
    const lines = await api.ask(`[...document.querySelectorAll('#immediate-log .immediate-line')].map((el) => el.textContent ?? '')`);
    return lines.find((l) => l.includes("ALPHA:55|5|Straße")) ?? null;
  }, 8000);
  check("VBA continued execution with Arabic-RTL-edited Local value (ALPHA:55|5|Straße)",
    Boolean(arRuntimeOut), arRuntimeOut);

  // Arabic RTL Regions pane + RTL chrome/empty direction + LTR code-tree indentation + Arabic Outline!
  await api.ask(`window.xlideBridge.shell.showPane('regions')`);
  await wait(250);
  const arRtlRegionsAndOutline = await api.ask(`(async () => {
    const dir = document.documentElement.dir;
    const tabRegions = document.querySelector('.panel-tab[data-panel="regions"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const tabBookmarks = document.querySelector('.panel-tab[data-panel="bookmarks"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const foldAllText = document.querySelector('#regions-fold-all > span:last-child')?.textContent?.trim() ?? '';
    const unfoldAllText = document.querySelector('#regions-unfold-all > span:last-child')?.textContent?.trim() ?? '';
    const unnamedText = document.querySelector('#regions-list .region-row .region-unnamed')?.textContent?.trim() ?? '';
    const toggleTitle = document.querySelector('#regions-list .region-row .region-fold-toggle')?.title ?? '';
    const d0 = document.querySelector('#regions-list .region-row[data-region-module="${MOD_ALPHA}"][data-region-start="11"]');
    const d1 = document.querySelector('#regions-list .region-row[data-region-module="${MOD_ALPHA}"][data-region-start="13"]');
    const d2 = document.querySelector('#regions-list .region-row[data-region-module="${MOD_ALPHA}"][data-region-start="17"]');
    const pLeft0 = parseFloat(getComputedStyle(d0).paddingLeft);
    const pLeft1 = parseFloat(getComputedStyle(d1).paddingLeft);
    const pLeft2 = parseFloat(getComputedStyle(d2).paddingLeft);
    const bodyRect = d0.querySelector('.body').getBoundingClientRect();
    const toggleRect = d0.querySelector('.region-fold-toggle').getBoundingClientRect();

    // Check RTL direction on Regions context menu and localized empty state.
    const r0 = d0.getBoundingClientRect();
    d0.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: r0.left + 12, clientY: r0.top + 8 }));
    await new Promise((r) => setTimeout(r, 100));
    const menuEl = document.querySelector('.menu-dropdown');
    const menuDir = menuEl ? getComputedStyle(menuEl).direction : '';
    const menuLabels = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent?.trim());
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await new Promise((r) => setTimeout(r, 60));

    const filterEl = document.getElementById('regions-filter');
    filterEl.value = 'zzz_rtl_empty_probe';
    filterEl.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 80));
    const emptyEl = document.querySelector('#regions-list .panel-empty');
    const emptyDir = emptyEl ? getComputedStyle(emptyEl).direction : '';
    const emptyText = emptyEl?.textContent?.trim() ?? '';
    filterEl.value = '';
    filterEl.dispatchEvent(new Event('input', { bubbles: true }));
    await new Promise((r) => setTimeout(r, 80));

    // Check Outline in Arabic RTL.
    window.xlideBridge.shell.showPane('outline');
    await new Promise((r) => setTimeout(r, 350));
    const outlineRegions = [...document.querySelectorAll('#outline-list .outline-row.outline-region')].map((row) => ({
      name: row.querySelector('.outline-name')?.textContent?.trim() ?? '',
      detail: row.querySelector('.outline-detail')?.textContent?.trim() ?? '',
      paddingLeft: parseFloat(getComputedStyle(row).paddingLeft),
    }));
    const outlineChild = document.querySelector('#outline-list .outline-row.outline-child');
    const outlineTop = document.querySelector('#outline-list .outline-row:not(.outline-child)');
    const outlineChildPL = outlineChild ? parseFloat(getComputedStyle(outlineChild).paddingLeft) : 0;
    const outlineTopPL = outlineTop ? parseFloat(getComputedStyle(outlineTop).paddingLeft) : 0;

    return {
      dir, tabRegions, tabBookmarks, foldAllText, unfoldAllText, unnamedText, toggleTitle,
      pLeft0, pLeft1, pLeft2,
      toggleAtEnd: toggleRect.left >= bodyRect.right - 2,
      menuDir, menuLabels, emptyDir, emptyText,
      outlineRegions, outlineTopPL, outlineChildPL,
    };
  })()`);

  check("Arabic RTL Regions pane localizes all UI, flows menus/empty states in RTL, and keeps code-row nesting aligned",
    arRtlRegionsAndOutline.dir === "rtl" &&
    arRtlRegionsAndOutline.menuDir === "rtl" &&
    arRtlRegionsAndOutline.emptyDir === "rtl" &&
    arRtlRegionsAndOutline.tabRegions === "المناطق" &&
    arRtlRegionsAndOutline.tabBookmarks === "الإشارات المرجعية" &&
    arRtlRegionsAndOutline.foldAllText === "طي الكل" &&
    arRtlRegionsAndOutline.unfoldAllText === "توسيع الكل" &&
    arRtlRegionsAndOutline.unnamedText === "(منطقة بلا اسم)" &&
    arRtlRegionsAndOutline.toggleTitle === "طي المنطقة" &&
    arRtlRegionsAndOutline.menuLabels.includes("طي المنطقة") &&
    arRtlRegionsAndOutline.menuLabels.includes("طي جميع المناطق") &&
    arRtlRegionsAndOutline.pLeft1 > arRtlRegionsAndOutline.pLeft0 &&
    arRtlRegionsAndOutline.pLeft2 > arRtlRegionsAndOutline.pLeft1 &&
    arRtlRegionsAndOutline.toggleAtEnd === true,
    JSON.stringify({
      dir: arRtlRegionsAndOutline.dir,
      menuDir: arRtlRegionsAndOutline.menuDir,
      emptyDir: arRtlRegionsAndOutline.emptyDir,
      menuLabels: arRtlRegionsAndOutline.menuLabels,
      pLefts: [arRtlRegionsAndOutline.pLeft0, arRtlRegionsAndOutline.pLeft1, arRtlRegionsAndOutline.pLeft2],
      toggleAtEnd: arRtlRegionsAndOutline.toggleAtEnd,
    }));

  check("Arabic RTL Outline localizes unnamed region, line spans, and preserves nested child indentation",
    arRtlRegionsAndOutline.outlineRegions.some((r) => r.name === "(منطقة بلا اسم)") &&
    arRtlRegionsAndOutline.outlineRegions.every((r) => /أسطر \d+-\d+/.test(r.detail)) &&
    arRtlRegionsAndOutline.outlineChildPL > arRtlRegionsAndOutline.outlineTopPL,
    JSON.stringify({
      outlineRegions: arRtlRegionsAndOutline.outlineRegions,
      topPL: arRtlRegionsAndOutline.outlineTopPL,
      childPL: arRtlRegionsAndOutline.outlineChildPL,
    }));

  // Changes full view in Arabic RTL (#544 live language switch while full view opens).
  await api.ask(`window.xlideBridge.shell.showPane('changes')`);
  await api.act("changesPane", { file: project.project });
  await api.act("changesPane", { press: "refresh" });
  await wait(300);
  await api.act("changesPane", { round: jaDevRound.round, module: MOD_ALPHA });
  await wait(200);
  await api.act("changesPane", { expand: true });
  await wait(200);
  const arChangesFull = await api.ask(`(() => {
    return [...document.querySelectorAll('#changes-full-list .changes-by')].map((el) => el.textContent?.trim());
  })()`);
  check("Arabic RTL Changes full view displays 'مطور' and zero raw English actor strings",
    arChangesFull.includes("مطور") &&
    !arChangesFull.some((a) => /^(developer|unattributed)$/i.test(a ?? "")),
    JSON.stringify(arChangesFull));

  // ---------------------------------------------------------------------------
  // Section 5: German (de) live language switch (RTL -> LTR return + live refresh while Changes full view is open!)
  // ---------------------------------------------------------------------------
  console.log("\n[5/6] German (de) live switch (RTL -> LTR & live open modal refresh)");
  await switchLanguage("de", "ltr");
  const deLiveCheck = await api.ask(`(async () => {
    const changesFullActors = [...document.querySelectorAll('#changes-full-list .changes-by')].map((el) => el.textContent?.trim());
    const tabRegions = document.querySelector('.panel-tab[data-panel="regions"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const tabBookmarks = document.querySelector('.panel-tab[data-panel="bookmarks"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const tabOutline = document.querySelector('.panel-tab[data-panel="outline"]')?.childNodes[0]?.textContent?.trim() ?? '';
    return { dir: document.documentElement.dir, changesFullActors, tabRegions, tabBookmarks, tabOutline };
  })()`);
  await api.act("changesPane", { expand: false });
  await api.ask(`window.xlideBridge.shell.showPane('regions')`);
  await wait(200);
  const deRegionsAndOutline = await api.ask(`(async () => {
    const foldAll = document.querySelector('#regions-fold-all > span:last-child')?.textContent?.trim() ?? '';
    const unfoldAll = document.querySelector('#regions-unfold-all > span:last-child')?.textContent?.trim() ?? '';
    const unnamed = document.querySelector('#regions-list .region-row .region-unnamed')?.textContent?.trim() ?? '';
    window.xlideBridge.shell.showPane('outline');
    await new Promise((r) => setTimeout(r, 350));
    const outlineDetails = [...document.querySelectorAll('#outline-list .outline-row.outline-region .outline-detail')].map((el) => el.textContent?.trim());
    return { foldAll, unfoldAll, unnamed, outlineDetails };
  })()`);

  check("German live switch flips dir back to LTR and retitles Regions/Bookmarks/Outline + Changes full view live",
    deLiveCheck.dir === "ltr" &&
    deLiveCheck.tabRegions === "Regionen" &&
    deLiveCheck.tabBookmarks === "Lesezeichen" &&
    deLiveCheck.tabOutline === "Gliederung" &&
    deLiveCheck.changesFullActors.includes("Entwickler") &&
    !deLiveCheck.changesFullActors.some((a) => /^(developer|unattributed)$/i.test(a ?? "")) &&
    deRegionsAndOutline.foldAll === "Alle einklappen" &&
    deRegionsAndOutline.unfoldAll === "Alle ausklappen" &&
    deRegionsAndOutline.unnamed === "(unbenannte Region)" &&
    deRegionsAndOutline.outlineDetails.every((d) => /^Zl\. \d+-\d+$/.test(d)),
    JSON.stringify({ ...deLiveCheck, ...deRegionsAndOutline }));

  // ---------------------------------------------------------------------------
  // Section 6: Live Excel pseudolocale audit on real populated surfaces
  // ---------------------------------------------------------------------------
  console.log("\n[6/6] Live Excel pseudolocale audit on real populated Regions, Outline, Changes, Folding");
  await switchLanguage("en", "ltr");
  const livePseudoAudit = await api.ask(`(async () => {
    window.xlideI18nDebug.enableMissTracking(true);
    window.xlideI18nDebug.clearMisses();
    window.xlideI18nDebug.setPseudolocale(true);
    await new Promise((r) => setTimeout(r, 250));

    const checkWrapped = (val) => typeof val === 'string' && val.includes('⟪') && val.includes('⟫');

    // 1. Regions pane populated with real modules + unnamed region
    window.xlideBridge.shell.showPane('regions');
    await new Promise((r) => setTimeout(r, 200));
    const regTab = document.querySelector('.panel-tab[data-panel="regions"]')?.childNodes[0]?.textContent?.trim() ?? '';
    const regFold = document.querySelector('#regions-fold-all > span:last-child')?.textContent?.trim() ?? '';
    const regUnfold = document.querySelector('#regions-unfold-all > span:last-child')?.textContent?.trim() ?? '';
    const regPh = document.getElementById('regions-filter')?.getAttribute('placeholder') ?? '';
    const regSum = document.getElementById('regions-summary')?.textContent?.trim() ?? '';
    const regUnnamed = document.querySelector('#regions-list .region-row .region-unnamed')?.textContent?.trim() ?? '';
    const regWhere = document.querySelector('#regions-list .region-row .where')?.textContent?.trim() ?? '';
    const regToggleTitle = document.querySelector('#regions-list .region-row .region-fold-toggle')?.title ?? '';

    // 2. Outline pane populated with real nested Regions
    window.xlideBridge.shell.showPane('outline');
    await new Promise((r) => setTimeout(r, 350));
    const outlineUnnamed = [...document.querySelectorAll('#outline-list .outline-row.outline-region .outline-name')]
      .map((el) => el.textContent?.trim() ?? '')
      .find((t) => t.includes('unnamed region')) ?? '';
    const outlineDetail = document.querySelector('#outline-list .outline-row.outline-region .outline-detail')?.textContent?.trim() ?? '';

    // 3. Toolbar Folding menu
    document.querySelector('#toolbar button[data-group="folding"]')?.click();
    await new Promise((r) => setTimeout(r, 100));
    const foldMenuLabels = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent?.trim() ?? '');
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));

    const misses = window.xlideI18nDebug.getMisses();
    window.xlideI18nDebug.setPseudolocale(false);
    window.xlideI18nDebug.enableMissTracking(false);

    return {
      allRegionsWrapped: [regTab, regFold, regUnfold, regPh, regSum, regUnnamed, regWhere, regToggleTitle].every(checkWrapped),
      allOutlineWrapped: checkWrapped(outlineUnnamed) && checkWrapped(outlineDetail),
      allFoldMenuWrapped: foldMenuLabels.length === 4 && foldMenuLabels.every(checkWrapped),
      samples: { regTab, regFold, regSum, regUnnamed, regWhere, outlineUnnamed, outlineDetail, foldMenuLabels },
      misses,
    };
  })()`);

  check("Live Excel pseudolocale wraps 100% of real populated Regions, Outline, and Folding menu text with 0 misses",
    livePseudoAudit.allRegionsWrapped &&
    livePseudoAudit.allOutlineWrapped &&
    livePseudoAudit.allFoldMenuWrapped &&
    livePseudoAudit.misses.monaco.length === 0 &&
    livePseudoAudit.misses.host.length === 0,
    JSON.stringify(livePseudoAudit));
} finally {
  console.log("\nCleaning up disposable modules and restoring settings...");
  await api.ask(`(() => { window.xlideI18nDebug?.setPseudolocale?.(false); window.xlideI18nDebug?.enableMissTracking?.(false); })()`).catch(() => {});
  await api.act("changesPane", { expand: false }).catch(() => {});
  await api.command("reset").catch(() => {});
  await api.command("clearAllBreakpoints").catch(() => {});
  await api.settings({ language: originalLanguage }).catch(() => {});
  for (const mod of ALL_DISPOSABLE) {
    await api.component("remove", { name: mod, project: project.projectId }).catch(() => {});
  }
  await api.guard(false).catch(() => {});
}

process.exit(done());
