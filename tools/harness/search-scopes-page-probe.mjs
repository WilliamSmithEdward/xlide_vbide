// Drives the BUILT editor page (ui/editor/dist) in a headless browser and verifies Selection
// scope, Procedure scope, Smart Auto-Scoping, Tracked Selection growth across Replace, Live
// Procedure Following, Code-Only filtering, Preserve Case, Live Replace Diff Preview,
// Multi-Cursor Select All, and narrow-pane single-line ellipsis (#439).
//
// Pass `--screenshots <dir>` to also capture PNG screenshots of the live search widget states.

import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { runPageProbe } from "./page-probe.mjs";

const shotFlag = process.argv.indexOf("--screenshots");
const shotDir = shotFlag >= 0 ? process.argv[shotFlag + 1] : null;

const DRIVE = `(async () => {
  try {
  const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
  const act = (name, args) => window.xlideUi.act(name, args ?? {});
  const state = () => window.xlideUi.state();
  const waitFor = async (until) => {
    for (let waited = 0; waited < 10000; waited += 60) {
      if (until()) return true;
      await sleep(60);
    }
    return false;
  };

  const checks = [];
  const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

  await waitFor(() => document.querySelectorAll('.tab').length >= 2);
  // Step out of demo break-mode highlight noise if desired and read model lines.
  const lineNumberContaining = (needle) => {
    const lines = document.querySelectorAll('.view-lines .view-line');
    // Read directly from Monaco via status/select probing: find line via xlideUi.
    for (let ln = 1; ln <= 80; ln++) {
      const res = act('select', { startLine: ln, endLine: ln });
      if (!res.did) break;
      act('search', { query: needle, scope: 'selection' });
      if (state().search.matches > 0) {
        act('search', { close: 1 });
        act('select', { clear: 1, line: 1 });
        return ln;
      }
    }
    act('search', { close: 1 });
    return -1;
  };

  const recalcLine = lineNumberContaining('Public Sub Recalculate');
  const forLine = lineNumberContaining('For rowIndex = 1 To 10');
  const nextLine = lineNumberContaining('Next rowIndex');
  const describeLine = lineNumberContaining('Public Function Describe');
  const constLine = lineNumberContaining('Private Const Banner');

  check('located demo landmarks in Module1',
    recalcLine > 0 && forLine > recalcLine && nextLine > forLine && describeLine > nextLine && constLine > 0,
    JSON.stringify({ constLine, recalcLine, forLine, nextLine, describeLine }));

  // ---- 1. Procedure scope: Sub Recalculate vs Function Describe vs (Declarations) ----
  act('select', { clear: 1, line: recalcLine + 2 });
  act('search', { query: 'If', scope: 'procedure', wholeWord: 1 });
  const inRecalc = state().search;
  check('procedure scope in Sub Recalculate counts only Recalculate matches and names the procedure',
    inRecalc.scope === 'procedure'
      && inRecalc.matches === 2
      && (inRecalc.scopeLabel || '').startsWith('In Sub Recalculate (lines '),
    JSON.stringify(inRecalc));

  await sleep(60);
  check('procedure scope paints visual .search-scope-range boundary in Monaco',
    document.querySelectorAll('.monaco-editor .search-scope-range').length > 0);

  // Move caret into Function Describe: live procedure following updates matches & badge automatically.
  act('select', { clear: 1, line: describeLine + 1 });
  const inDescribe = state().search;
  check('moving caret to Function Describe updates procedure scope live',
    inDescribe.matches === 2
      && (inDescribe.scopeLabel || '').startsWith('In Function Describe (lines '),
    JSON.stringify(inDescribe));

  // Move caret into (Declarations) above Sub Recalculate.
  act('select', { clear: 1, line: constLine });
  act('search', { query: 'Const', scope: 'procedure', wholeWord: 1 });
  const inDecl = state().search;
  check('caret in module header scopes Procedure search to (Declarations)',
    inDecl.matches === 4
      && (inDecl.scopeLabel || '').startsWith('In (Declarations) (lines '),
    JSON.stringify(inDecl));

  // ---- 2. Selection scope & Smart Auto-Scoping on multi-line selection ----
  act('search', { close: 1 });
  act('select', { startLine: forLine, endLine: nextLine });
  // Module has 7 occurrences of "total", while the selected For..Next loop has only 2.
  act('search', { query: 'total', scope: 'module', wholeWord: 1 });
  const moduleTotalsBefore = state().search.matches;
  act('search', { close: 1 });
  act('select', { startLine: forLine, endLine: nextLine });
  // Open with autoScope=true and withReplace=true (what Ctrl+H runs).
  act('search', { autoScope: 1, withReplace: 1 });
  const autoScoped = state().search;
  check('opening search over a multi-line selection auto-selects Selection scope',
    autoScoped.open && autoScoped.scope === 'selection' && autoScoped.replaceShown,
    JSON.stringify(autoScoped));

  act('search', { query: 'total', scope: 'selection', wholeWord: 1 });
  const selBefore = state().search;
  check('selection scope restricts matches strictly to selected lines (2 of ' + moduleTotalsBefore + ')',
    moduleTotalsBefore === 7 && selBefore.matches === 2 && (selBefore.scopeLabel || '').includes('In selection (4 lines'),
    JSON.stringify(selBefore));

  // Replace All inside selection with a 2-line replacement: tracked selection range grows with edits
  // and outside occurrences of "total" remain untouched!
  act('search', {
    query: 'total',
    scope: 'selection',
    wholeWord: 1,
    replacement: ['loopTotal', '        Rem bumped'].join(String.fromCharCode(10)),
    run: 'replaceAll',
  });
  const selExpandedLabel = state().search.scopeLabel || '';
  act('search', { query: 'total', scope: 'module', wholeWord: 1 });
  const remainingModuleTotals = state().search.matches;
  check('replaceAll inside Selection grows tracked range and leaves outside matches untouched',
    selExpandedLabel.includes('6 lines') && remainingModuleTotals === moduleTotalsBefore - 2,
    JSON.stringify({ selExpandedLabel, moduleTotalsBefore, remainingModuleTotals }));

  // ---- 3. Code-Only filter ({}) skips comments, Rem, and string literals ----
  const allHello = (act('search', { query: 'hello', scope: 'module', codeOnly: 0 }), state().search.matches);
  const codeHello = (act('search', { query: 'hello', scope: 'module', codeOnly: 1 }), state().search.matches);
  const allLegacy = (act('search', { query: 'legacy', scope: 'module', codeOnly: 0 }), state().search.matches);
  const codeLegacy = (act('search', { query: 'legacy', scope: 'module', codeOnly: 1 }), state().search.matches);
  check('codeOnly ignores string literals and Rem comments while keeping code matches',
    allHello === 1 && codeHello === 0 && allLegacy === 1 && codeLegacy === 0,
    JSON.stringify({ allHello, codeHello, allLegacy, codeLegacy }));

  // ---- 4. Preserve Case (AB) & Live Replace Diff Preview ----
  act('select', { clear: 1, line: describeLine + 2 });
  act('search', {
    query: 'describe',
    scope: 'procedure',
    codeOnly: 1,
    preserveCase: 1,
    replacement: 'formatTarget',
    run: 'findAll',
  });
  const delSpans = document.querySelectorAll('#search-widget-results .search-hit-del').length;
  const insTexts = [...document.querySelectorAll('#search-widget-results .search-hit-ins')].map((n) => n.textContent);
  check('Find All with Replace open renders live red/green Preserve Case diff previews',
    delSpans === 3 && insTexts.every((t) => t === 'FormatTarget'),
    JSON.stringify({ delSpans, insTexts }));

  act('search', {
    query: 'describe',
    scope: 'procedure',
    codeOnly: 1,
    preserveCase: 1,
    replacement: 'formatTarget',
    run: 'replaceAll',
  });
  act('search', { query: 'FormatTarget', scope: 'procedure', matchCase: 1 });
  check('Replace All with Preserve Case writes PascalCase FormatTarget for Describe',
    state().search.matches === 3,
    JSON.stringify(state().search));

  // ---- 5. Multi-cursor Select All Matches (Alt+Enter / run: selectAll) ----
  const selectedAll = act('search', { query: 'FormatTarget', scope: 'procedure', matchCase: 1, run: 'selectAll' });
  check('selectAll places multi-cursors across all scoped matches and closes widget so Escape frees cursors',
    selectedAll.did && !state().search.open,
    JSON.stringify({ selectedAll, open: state().search.open }));

  // ---- 6. Narrow-pane single-line ellipsis invariant (AGENTS.md) ----
  act('select', { clear: 1, line: recalcLine + 1 });
  act('search', { query: 'rowIndex', scope: 'procedure' });
  const shell = document.getElementById('shell');
  shell.style.right = Math.max(0, innerWidth - 460) + 'px';
  window.dispatchEvent(new Event('resize'));
  await sleep(120);
  const labelEl = document.querySelector('.search-scope-label');
  const range = document.createRange();
  range.selectNodeContents(labelEl);
  const lineBoxes = new Set([...range.getClientRects()].filter((r) => r.width > 0).map((r) => Math.round(r.top))).size;
  const labelStyle = getComputedStyle(labelEl);
  check('scope context label stays on a single ellipsized line when squeezed narrow',
    lineBoxes <= 1 && labelStyle.whiteSpace === 'nowrap' && labelStyle.textOverflow === 'ellipsis',
    JSON.stringify({ lineBoxes, whiteSpace: labelStyle.whiteSpace, textOverflow: labelStyle.textOverflow }));
  shell.style.right = '';
  window.dispatchEvent(new Event('resize'));
  await sleep(80);

  act('search', { close: 1 });
  await sleep(60);
  check('closing search clears scope decorations and hides scope bar',
    !state().search.open
      && document.querySelectorAll('.monaco-editor .search-scope-range').length === 0
      && document.querySelector('.search-scope-bar').hidden === true);

  // ---- 7. Issue #644: Empty Replace box & Ctrl+F never cross out Find All matches, and Project rows select exact match spans ----
  // 7a. Open Replace (Ctrl+H) with an EMPTY replacement box and run Find All in both Module and Project scopes.
  act('search', { autoScope: 1, withReplace: 1 });
  const replaceInputEl = document.querySelector('#search-widget textarea[aria-label*="Replace"]');
  if (replaceInputEl) {
    replaceInputEl.value = '';
    replaceInputEl.dispatchEvent(new Event('input', { bubbles: true }));
  }
  act('search', { query: 'total', scope: 'module', run: 'findAll' });
  const emptyReplaceLocalMarks = document.querySelectorAll('#search-widget-results mark.search-hit').length;
  const emptyReplaceLocalDels = document.querySelectorAll('#search-widget-results .search-hit-del').length;

  act('search', { query: 'demo', scope: 'project', run: 'findAll' });
  await sleep(80);
  const emptyReplaceProjMarks = document.querySelectorAll('#search-widget-results mark.search-hit').length;
  const emptyReplaceProjDels = document.querySelectorAll('#search-widget-results .search-hit-del').length;
  check('Find All with empty Replace box renders clean <mark> highlights without strikethrough in Module and Project scopes (#644)',
    state().search.replaceShown === true
      && state().search.replacement === ''
      && emptyReplaceLocalMarks > 0
      && emptyReplaceLocalDels === 0
      && emptyReplaceProjMarks === 2
      && emptyReplaceProjDels === 0,
    JSON.stringify({
      replaceShown: state().search.replaceShown,
      replacement: state().search.replacement,
      emptyReplaceLocalMarks,
      emptyReplaceLocalDels,
      emptyReplaceProjMarks,
      emptyReplaceProjDels,
    }));

  // 7b. Typing a replacement enables red/green diff preview; clearing it back to empty restores clean <mark> highlights;
  //     and pressing Ctrl+F (xlide.search.open) or Ctrl+Shift+F (xlide.search.project) or actions.find collapses Replace.
  act('search', { query: 'demo', scope: 'project', replacement: 'liveRep', run: 'findAll' });
  await sleep(80);
  const filledProjDels = document.querySelectorAll('#search-widget-results .search-hit-del').length;
  const filledProjIns = document.querySelectorAll('#search-widget-results .search-hit-ins').length;
  if (replaceInputEl) {
    replaceInputEl.value = '';
    replaceInputEl.dispatchEvent(new Event('input', { bubbles: true }));
  }
  const clearedProjDels = document.querySelectorAll('#search-widget-results .search-hit-del').length;
  const clearedProjMarks = document.querySelectorAll('#search-widget-results mark.search-hit').length;

  // Put non-empty replacement back, close widget, then invoke Ctrl+F (xlide.search.open) and menu actions.find.
  act('search', { query: 'total', scope: 'module', replacement: 'keptForCtrlH', run: 'findAll' });
  act('search', { close: 1 });
  act('editorAction', { id: 'xlide.search.open' });
  const afterCtrlF = state().search;
  act('search', { query: 'total', scope: 'module', run: 'findAll' });
  const afterCtrlFDels = document.querySelectorAll('#search-widget-results .search-hit-del').length;
  const afterCtrlFMarks = document.querySelectorAll('#search-widget-results mark.search-hit').length;

  // Re-open Replace (Ctrl+H) -> preserved replacement comes back; then Ctrl+Shift+F collapses Replace in Project scope.
  act('editorAction', { id: 'xlide.search.replace' });
  const afterCtrlH = state().search;
  act('editorAction', { id: 'xlide.search.project' });
  const afterCtrlShiftF = state().search;

  // Menu bar VbeCommands.Command.Find / Replace legacy Monaco IDs route to SearchWidget without opening .find-widget.
  window.xlideBridge.handle({ type: 'editorCommand', id: 'editor.action.startFindReplaceAction' });
  const afterMenuReplace = state().search.replaceShown;
  window.xlideBridge.handle({ type: 'editorCommand', id: 'actions.find' });
  const afterMenuFind = state().search.replaceShown;
  const monacoFindVisible = Boolean(document.querySelector('.monaco-editor .find-widget.visible'));

  check('Ctrl+F, Ctrl+Shift+F, and menu Find collapse Replace row and suppress stale replace diff previews (#644)',
    filledProjDels === 2
      && filledProjIns === 2
      && clearedProjDels === 0
      && clearedProjMarks === 2
      && afterCtrlF.open === true
      && afterCtrlF.replaceShown === false
      && afterCtrlFDels === 0
      && afterCtrlFMarks > 0
      && afterCtrlH.replaceShown === true
      && afterCtrlH.replacement === 'keptForCtrlH'
      && afterCtrlShiftF.scope === 'project'
      && afterCtrlShiftF.replaceShown === false
      && afterMenuReplace === true
      && afterMenuFind === false
      && monacoFindVisible === false,
    JSON.stringify({
      filledProjDels,
      filledProjIns,
      clearedProjDels,
      clearedProjMarks,
      afterCtrlF,
      afterCtrlFDels,
      afterCtrlFMarks,
      afterCtrlH,
      afterCtrlShiftF,
      afterMenuReplace,
      afterMenuFind,
      monacoFindVisible,
    }));

  // 7c. Multi-match line in Project scope: clicking each row selects its specific occurrence rather than the whole line.
  act('activate', { module: 'Module1', project: 'Book1.xlsm' });
  await sleep(60);
  const ed = window.xlideBridge.workspace.activeEditor();
  const modelLines = ed.getModel().getLinesContent();
  const multiLineNum = modelLines.findIndex((l) => (l.toLowerCase().match(/total/g) || []).length >= 2) + 1;
  const multiLineText = multiLineNum > 0 ? modelLines[multiLineNum - 1] : '';
  const firstTotalIdx = multiLineText.toLowerCase().indexOf('total');
  const secondTotalIdx = multiLineText.toLowerCase().indexOf('total', firstTotalIdx + 5);
  act('search', { withReplace: 0, query: 'total', scope: 'project', run: 'findAll' });
  await sleep(60);
  const activeProj = document.querySelector('.tab.active')?.dataset?.project || undefined;
  const pendingId = 9999;
  window.xlideBridge.handle({
    type: 'searchResult',
    id: pendingId,
    truncated: false,
    replaced: 0,
    matches: [
      {
        project: activeProj,
        module: 'Module1',
        line: multiLineNum,
        column: firstTotalIdx + 1,
        length: 5,
        preview: multiLineText,
      },
      {
        project: activeProj,
        module: 'Module1',
        line: multiLineNum,
        column: secondTotalIdx + 1,
        length: 5,
        preview: multiLineText,
      },
    ],
  });
  await sleep(60);
  const resultRows = [...document.querySelectorAll('#search-widget-results .search-row')];
  resultRows[0]?.click();
  const sel0 = ed.getSelection();
  const row0ActiveAfterClick = resultRows[0]?.classList.contains('active') && resultRows[0]?.getAttribute('aria-current') === 'true';
  resultRows[1]?.click();
  const sel1 = ed.getSelection();
  const row1ActiveAfterClick = resultRows[1]?.classList.contains('active') && !resultRows[0]?.classList.contains('active');
  await sleep(60);
  const projFindDecorations = document.querySelectorAll('.monaco-editor .findMatch, .monaco-editor .currentFindMatch').length;
  check('clicking multi-match Project search rows selects each individual match span, highlights active row, and paints editor decorations (#644)',
    firstTotalIdx >= 0
      && secondTotalIdx > firstTotalIdx
      && resultRows.length === 2
      && row0ActiveAfterClick
      && row1ActiveAfterClick
      && projFindDecorations > 0
      && sel0.startLineNumber === multiLineNum
      && sel0.startColumn === firstTotalIdx + 1
      && sel0.endColumn === firstTotalIdx + 6
      && sel1.startLineNumber === multiLineNum
      && sel1.startColumn === secondTotalIdx + 1
      && sel1.endColumn === secondTotalIdx + 6,
    JSON.stringify({ multiLineNum, firstTotalIdx, secondTotalIdx, row0ActiveAfterClick, row1ActiveAfterClick, projFindDecorations, sel0, sel1 }));

  // 7d. Long-line right-hand match windowing, white-space: pre preservation, Project F3/Next stepping, and per-row Dismiss / Replace (#644).
  const longSqlLine = '    SQL = "Select * from [Checking$] where vendor = [Contoso] and category = [Operations] and year = 2026" & totalSuffix';
  const farRightCol = longSqlLine.indexOf('totalSuffix') + 1;
  window.xlideBridge.handle({
    type: 'searchResult',
    id: pendingId + 1,
    truncated: false,
    replaced: 0,
    matches: [
      {
        project: 'Book1.xlsm',
        module: 'Module1',
        line: multiLineNum,
        column: firstTotalIdx + 1,
        length: 5,
        preview: multiLineText,
      },
      {
        project: 'Book1.xlsm',
        module: 'Module1',
        line: multiLineNum,
        column: secondTotalIdx + 1,
        length: 5,
        preview: multiLineText,
      },
      {
        project: 'Book1.xlsm',
        module: 'Module1',
        line: multiLineNum + 1,
        column: farRightCol,
        length: 5,
        preview: longSqlLine,
      },
    ],
  });
  await sleep(40);
  const rows3 = [...document.querySelectorAll('#search-widget-results .search-row')];
  const resultsEl = document.getElementById('search-widget-results');
  const resultsNoHorizontalOverflow = resultsEl.scrollWidth <= resultsEl.clientWidth;
  const activeDismissBtn = rows3[0]?.querySelector('[data-search-act="dismiss"]');
  const dismissRect = activeDismissBtn ? activeDismissBtn.getBoundingClientRect() : null;
  const resultsRect = resultsEl.getBoundingClientRect();
  const dismissFitsInResults = Boolean(dismissRect && dismissRect.width > 0 && dismissRect.right <= resultsRect.right);
  const farPreviewEl = rows3[2]?.querySelector('.search-preview');
  const farMarkEl = farPreviewEl?.querySelector('mark.search-hit');
  const widgetRect = document.getElementById('search-widget').getBoundingClientRect();
  const farMarkRect = farMarkEl ? farMarkEl.getBoundingClientRect() : null;
  const previewWhiteSpace = farPreviewEl ? getComputedStyle(farPreviewEl).whiteSpace : '';
  const counterAtStart = document.querySelector('#search-widget .search-widget-counter')?.textContent ?? '';

  // Step forward in Project scope via next (F3 / Down button): moves active row 0 -> 1 -> 2.
  act('search', { query: 'total', scope: 'project', run: 'next' });
  const counterAfterStep = document.querySelector('#search-widget .search-widget-counter')?.textContent ?? '';
  const activeIdxAfterStep = state().search.scopedCurrent;

  // Dismiss row 2 (far-right synthetic row) via per-row Remove button -> remaining rows drop from 3 to 2.
  rows3[2]?.querySelector('[data-search-act="dismiss"]')?.click();
  const countAfterDismiss = state().search.scopedMatches;

  // Per-row Replace & Dismiss in Module scope: dismiss 1 match in Module scope, verify match count decrements and Find All restores it.
  act('search', { withReplace: 1, query: 'total', scope: 'module', replacement: '  spacedTotal  ', run: 'findAll' });
  const localBeforeDismiss = state().search.matches;
  const localInsText = document.querySelector('#search-widget-results .search-hit-ins')?.textContent ?? '';
  document.querySelector('#search-widget-results .search-row [data-search-act="dismiss"]')?.click();
  const localAfterDismiss = state().search.matches;
  act('search', { withReplace: 0, query: 'total', scope: 'module', run: 'findAll' });
  const localRestoredByFindAll = state().search.matches;

  check('long-line matches stay visible in viewport, white-space:pre preserves spaces, Project F3 steps rows, and per-row Dismiss excludes hits (#644)',
    resultsNoHorizontalOverflow
      && dismissFitsInResults
      && Boolean(farPreviewEl && (farPreviewEl.textContent || '').startsWith('\u2026'))
      && farPreviewEl?.title === longSqlLine.trim()
      && Boolean(farMarkRect && farMarkRect.width > 0 && farMarkRect.right <= widgetRect.right)
      && previewWhiteSpace === 'pre'
      && counterAtStart === '1 of 3'
      && counterAfterStep === '2 of 3'
      && activeIdxAfterStep === 1
      && countAfterDismiss === 2
      && localInsText === '  spacedTotal  '
      && localAfterDismiss === localBeforeDismiss - 1
      && localRestoredByFindAll === localBeforeDismiss,
    JSON.stringify({
      resultsNoHorizontalOverflow,
      dismissFitsInResults,
      farText: farPreviewEl?.textContent ?? null,
      farTitleMatches: farPreviewEl?.title === longSqlLine.trim(),
      farMarkVisible: Boolean(farMarkRect && farMarkRect.right <= widgetRect.right),
      previewWhiteSpace,
      counterAtStart,
      counterAfterStep,
      activeIdxAfterStep,
      countAfterDismiss,
      localInsText,
      localBeforeDismiss,
      localAfterDismiss,
      localRestoredByFindAll,
    }));

  // 7e. Empty-replacement hover deletion preview, F3 scope/query retention, and live Project edit coordinate sync (#644).
  act('search', { withReplace: 1, query: 'total', scope: 'module', replacement: '', run: 'findAll' });
  const delDefaultCount = document.querySelectorAll('#search-widget-results mark.search-hit.search-hit-del').length;
  const firstRowReplaceBtn = document.querySelector('#search-widget-results .search-row [data-search-act="replace"]');
  firstRowReplaceBtn?.dispatchEvent(new PointerEvent('pointerenter', { bubbles: true }));
  const delRowHoverCount = document.querySelectorAll('#search-widget-results mark.search-hit.search-hit-del').length;
  firstRowReplaceBtn?.dispatchEvent(new PointerEvent('pointerleave', { bubbles: true }));
  const delAfterRowLeave = document.querySelectorAll('#search-widget-results mark.search-hit.search-hit-del').length;

  const groupReplaceBtn = document.querySelector('#search-widget-results .search-group [data-search-group-act="replace"]');
  groupReplaceBtn?.dispatchEvent(new PointerEvent('pointerenter', { bubbles: true }));
  const delGroupHoverCount = document.querySelectorAll('#search-widget-results mark.search-hit.search-hit-del').length;
  groupReplaceBtn?.dispatchEvent(new PointerEvent('pointerleave', { bubbles: true }));
  const delAfterGroupLeave = document.querySelectorAll('#search-widget-results mark.search-hit.search-hit-del').length;

  // F3 after closing a Project regex search preserves both 'project' scope and regex query text.
  act('search', { withReplace: 0, query: 'total+', regex: 1, scope: 'project', run: 'findAll' });
  await sleep(60);
  act('search', { close: 1 });
  act('editorAction', { id: 'xlide.search.next' });
  await sleep(60);
  const afterF3Reopen = state().search;

  // Live coordinate sync in Project scope when inserting a line above matches in the open editor.
  // F3 above navigated to the second demo match (Module2); reactivate Module1 before injecting and editing Module1.
  act('activate', { module: 'Module1', project: 'Book1.xlsm' });
  await sleep(60);
  act('search', { withReplace: 0, query: 'total', regex: 0, scope: 'project', run: 'findAll' });
  await sleep(60);
  const syncSearchId = 10999;
  window.xlideBridge.handle({
    type: 'searchResult',
    id: syncSearchId,
    truncated: false,
    replaced: 0,
    matches: [
      {
        project: activeProj,
        module: 'Module1',
        line: multiLineNum,
        column: firstTotalIdx + 1,
        length: 5,
        preview: multiLineText,
      },
    ],
  });
  await sleep(40);
  const lineBeforeInsert = Number(document.querySelector('#search-widget-results .search-line')?.textContent ?? '0');
  const nl = String.fromCharCode(10);
  ed.executeEdits('probe-live-sync', [{
    range: { startLineNumber: 1, startColumn: 1, endLineNumber: 1, endColumn: 1 },
    text: nl,
  }]);
  await sleep(240);
  const linesAfterInsert = [...document.querySelectorAll('#search-widget-results .search-line')].map((n) => Number(n.textContent));
  ed.trigger('probe', 'undo', null);
  await sleep(200);

  // Toggling Aa (Match Case) in Project scope invalidates stale Project results, counter, and editor decorations.
  document.querySelector('#search-widget .search-toggle')?.click();
  await sleep(40);
  const afterToggleStaleInvalidated = state().search;
  const staleDecosAfterToggle = document.querySelectorAll('.monaco-editor .findMatch, .monaco-editor .currentFindMatch').length;
  // Reset Aa back off.
  document.querySelector('#search-widget .search-toggle')?.click();

  // Ctrl+Shift+H inside the search widget switches to Project scope with Replace row expanded.
  act('search', { withReplace: 0, query: 'total', scope: 'module' });
  const findTextarea = document.querySelector('#search-widget textarea');
  findTextarea?.dispatchEvent(new KeyboardEvent('keydown', { key: 'H', code: 'KeyH', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true }));
  await sleep(60);
  const afterCtrlShiftHInWidget = state().search;

  check('empty-Replace hover previews deletion without default strikethrough, F3 preserves Project scope/regex, live edits shift Project match lines, stale Project results clear on query change, and Ctrl+Shift+H opens Project Replace (#644)',
    delDefaultCount === 0
      && delRowHoverCount === 1
      && delAfterRowLeave === 0
      && delGroupHoverCount > 1
      && delAfterGroupLeave === 0
      && afterF3Reopen.open === true
      && afterF3Reopen.scope === 'project'
      && afterF3Reopen.query === 'total+'
      && lineBeforeInsert === multiLineNum
      && linesAfterInsert.includes(multiLineNum + 1)
      && afterToggleStaleInvalidated.scopedMatches === -1
      && afterToggleStaleInvalidated.scopedCurrent === -1
      && staleDecosAfterToggle === 0
      && afterCtrlShiftHInWidget.scope === 'project'
      && afterCtrlShiftHInWidget.replaceShown === true,
    JSON.stringify({
      delDefaultCount,
      delRowHoverCount,
      delAfterRowLeave,
      delGroupHoverCount,
      delAfterGroupLeave,
      afterF3Reopen,
      lineBeforeInsert,
      linesAfterInsert,
      afterToggleStaleInvalidated,
      staleDecosAfterToggle,
      afterCtrlShiftHInWidget,
    }));

  act('search', { close: 1 });
  await sleep(40);

  return {
    pass: checks.every((c) => c.ok),
    landmarks: { constLine, recalcLine, forLine, nextLine, describeLine },
    checks,
  };
  } catch (err) {
    return {
      pass: false,
      checks: [{ name: 'drive execution', ok: false, detail: String((err && err.stack) || err) }],
    };
  }
})()`;

await runPageProbe({
  label: "xlide-search-scopes",
  drive: DRIVE,
  after: shotDir
    ? async ({ verdict, inPage, send, sessionId }) => {
        const capture = async (fileName, clipSelector) => {
          const box = clipSelector
            ? await inPage(`(() => {
              const el = document.querySelector(${JSON.stringify(clipSelector)});
              if (!el) return null;
              const r = el.getBoundingClientRect();
              return {
                x: Math.max(0, Math.floor(r.left - 24)),
                y: Math.max(0, Math.floor(r.top - 12)),
                width: Math.min(window.innerWidth, Math.ceil(r.width + 48)),
                height: Math.min(window.innerHeight, Math.ceil(r.height + 160)),
                scale: 1,
              };
            })()`)
            : null;
          const shot = await send(
            "Page.captureScreenshot",
            { format: "png", ...(box ? { clip: box } : {}) },
            sessionId,
          );
          writeFileSync(
            join(shotDir, fileName),
            Buffer.from(shot.data, "base64"),
          );
        };

        const { recalcLine, forLine, describeLine } = verdict.landmarks ?? {};

        // Screenshot 1: Procedure Scope active inside Sub Recalculate in Find-only mode with amber match highlights
        await inPage(`(async () => {
        window.xlideUi.act('search', { close: 1 });
        window.xlideUi.act('search', { withReplace: 0 });
        window.xlideUi.act('reveal', { line: ${recalcLine} });
        window.xlideUi.act('select', { clear: 1, line: ${recalcLine + 2} });
        window.xlideUi.act('search', { query: 'rowIndex', scope: 'procedure', codeOnly: 1, run: 'findAll' });
        await new Promise((r) => setTimeout(r, 150));
        return true;
      })()`);
        await capture("search_procedure_scope.png", ".editor-group");

        // Screenshot 2: Selection Scope + Replace Row + Preserve Case + Live Red/Green Diff Preview
        await inPage(`(async () => {
        window.xlideUi.act('search', { close: 1 });
        window.xlideUi.act('reveal', { line: ${forLine - 2} });
        window.xlideUi.act('select', { startLine: ${forLine}, endLine: ${forLine + 5} });
        window.xlideUi.act('search', {
          query: 'loopTotal',
          scope: 'selection',
          preserveCase: 1,
          replacement: 'batchSum',
          run: 'findAll',
        });
        await new Promise((r) => setTimeout(r, 150));
        return true;
      })()`);
        await capture("search_selection_diff_preview.png", ".editor-group");

        // Screenshot 3: Light theme Procedure + Preserve Case view
        await inPage(`(async () => {
        window.xlideUi.act('settings', { key: 'theme', value: 'light' });
        window.xlideUi.act('search', { close: 1 });
        window.xlideUi.act('reveal', { line: ${describeLine} });
        window.xlideUi.act('select', { clear: 1, line: ${describeLine + 1} });
        window.xlideUi.act('search', {
          query: 'formattarget',
          scope: 'procedure',
          codeOnly: 1,
          preserveCase: 1,
          replacement: 'describeNode',
          run: 'findAll',
        });
        await new Promise((r) => setTimeout(r, 200));
        return true;
      })()`);
        await capture("search_light_preserve_case.png", ".editor-group");
      }
    : undefined,
});
