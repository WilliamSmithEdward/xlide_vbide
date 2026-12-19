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
        writeFileSync(join(shotDir, fileName), Buffer.from(shot.data, "base64"));
      };

      const { recalcLine, forLine, describeLine } = verdict.landmarks ?? {};

      // Screenshot 1: Procedure Scope active inside Sub Recalculate in Find-only mode with amber match highlights
      await inPage(`(async () => {
        window.xlideUi.act('search', { close: 1 });
        window.xlideUi.act('search', { withReplace: 0 });
        const expand = document.querySelector('.search-widget-expand');
        if (expand && expand.getAttribute('aria-expanded') === 'true') expand.click();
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
