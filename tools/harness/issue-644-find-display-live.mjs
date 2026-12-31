/*
 * Live 64-bit Excel regression suite for issue #644:
 *   "Odd display of Find (ctrl-F) results: Why are some found strings highlighted and crossed out?"
 *
 * Reproduces @JimG740's exact multi-module SQL search scenario against the built add-in in a
 * real Excel host (zero SendKeys / foreground-focus dependencies):
 *   1. Opening Replace (Ctrl+H / xlide.search.replace) with an empty Replace input and running
 *      Find All in Project scope (with Code Only `{}` active) renders clean <mark class="search-hit">
 *      highlights with zero strikethrough (.search-hit-del = 0).
 *   2. Typing a replacement string turns on live red/green Preserve Case diff previews, and
 *      clearing the Replace box back to empty immediately restores clean Find highlights.
 *   3. Invoking Find (Ctrl+F / xlide.search.open, Ctrl+Shift+F / xlide.search.project, or native
 *      VBE menu Edit -> Find) collapses an expanded Replace row and suppresses any stale
 *      replacement diff preview while preserving the last replacement string for Ctrl+H.
 *   4. Clicking each individual result row on a multi-match line (`sqlQuery = sqlQuery & " WHERE " & sqlFilter`)
 *      in Project scope selects that specific matched occurrence in BOTH Monaco and the native
 *      VBE CodePane (`GetSelection`) rather than selecting the entire line.
 *
 * Run via:
 *   node tools\harness\run-live.mjs issue-644-find-display-live.mjs
 */

import { open, reporter, waitFor } from "./xlide-api.mjs";

const api = await open();
const { check, done } = reporter();

const projectInfo = await api.project();
const project = projectInfo.projectId;
const stamp = process.pid % 100000;
const modHelper = `RecurringHelper${stamp}`;
const modQueries = `TestSQLqueries${stamp}`;
const TOK_UPPER = `SQL${stamp}`;
const TOK_LOWER = `sql${stamp}`;

const HELPER_SRC = [
  "Option Explicit",
  "",
  "Public Sub LoadChecking()",
  `    Dim ${TOK_UPPER} As String, myarray As Variant`,
  `    ${TOK_UPPER} = "Select * from [Checking$] where ${TOK_LOWER} = 1"`,
  `    myarray = Array(ThisWorkbook.Name, ${TOK_UPPER}, ${TOK_UPPER})`,
  "End Sub",
  "",
].join("\r\n");

const QUERIES_SRC = [
  "Option Explicit",
  "",
  `Public Function BuildQuery(ByVal TableName As String, ByVal ${TOK_LOWER}Filter As String) As String`,
  `    Dim ${TOK_LOWER}Query As String`,
  `    ${TOK_LOWER}Query = "SELECT * FROM [" & TableName & "]"`,
  `    If ${TOK_LOWER}Filter <> "" Then`,
  `        ${TOK_LOWER}Query = ${TOK_LOWER}Query & " WHERE " & ${TOK_LOWER}Filter`,
  "    End If",
  `    BuildQuery = ${TOK_LOWER}Query`,
  "End Function",
  "",
].join("\r\n");

const added = [];

const readResultsDom = () =>
  api.ask(`(() => {
    const marks = [...document.querySelectorAll('#search-widget-results mark.search-hit')];
    const dels = [...document.querySelectorAll('#search-widget-results .search-hit-del')];
    const ins = [...document.querySelectorAll('#search-widget-results .search-hit-ins')];
    const rows = [...document.querySelectorAll('#search-widget-results .search-row')];
    const anyStrikeOnMarks = marks.some((m) => getComputedStyle(m).textDecorationLine.includes('line-through'));
    const monacoFindVisible = Boolean(document.querySelector('.monaco-editor .find-widget.visible'));
    return {
      rowCount: rows.length,
      markCount: marks.length,
      delCount: dels.length,
      insCount: ins.length,
      insTexts: ins.map((n) => n.textContent),
      anyStrikeOnMarks,
      monacoFindVisible,
    };
  })()`);

try {
  await api.component("add", { kind: "module", name: modHelper, project });
  added.push(modHelper);
  await api.writeModule(modHelper, HELPER_SRC, project);

  await api.component("add", { kind: "module", name: modQueries, project });
  added.push(modQueries);
  await api.writeModule(modQueries, QUERIES_SRC, project);

  await api.pane("open", { module: modQueries, project });
  await waitFor("TestSQLqueries active in UI", async () =>
    (await api.ui()).focus.model
      ?.toLowerCase()
      .endsWith(`/${modQueries.toLowerCase()}`),
  );

  // Code-only occurrences of TOK_LOWER (case-insensitive):
  // modHelper:
  //   line 4: Dim SQL... (1)
  //   line 5: SQL... = "Select ... sql... = 1" -> 1 in code, string literal ignored by codeOnly!
  //   line 6: Array(..., SQL..., SQL...) (2)
  // modQueries:
  //   line 3: ByVal sql...Filter (1)
  //   line 4: Dim sql...Query (1)
  //   line 5: sql...Query = ... (1)
  //   line 6: If sql...Filter <> "" Then (1)
  //   line 7: sql...Query = sql...Query & " WHERE " & sql...Filter (3)
  //   line 9: BuildQuery = sql...Query (1)
  // Total code-only matches across both modules = 4 + 8 = 12!

  // 1. Reproduce @JimG740's exact state: Replace row expanded with EMPTY Replace box + Project + Code Only + Find All
  await api.act("editorAction", { id: "xlide.search.replace" });
  await api.ask(`(() => {
    const rep = document.querySelector('#search-widget textarea[aria-label*="Replace"]');
    if (rep) {
      rep.value = '';
      rep.dispatchEvent(new Event('input', { bubbles: true }));
    }
    return true;
  })()`);
  await api.act("search", {
    query: TOK_LOWER,
    scope: "project",
    codeOnly: 1,
    matchCase: 0,
    run: "findAll",
  });
  await waitFor("host to return 12 code-only Project matches", async () =>
    (await api.ui()).search.scopedMatches === 12 ? true : null,
  );

  const stEmptyReplace = (await api.ui()).search;
  const domEmptyReplace = await readResultsDom();
  check(
    "Project Find All with empty Replace box renders 12 clean <mark> highlights and zero strikethroughs (#644)",
    stEmptyReplace.replaceShown === true &&
      stEmptyReplace.replacement === "" &&
      domEmptyReplace.rowCount === 12 &&
      domEmptyReplace.markCount === 12 &&
      domEmptyReplace.delCount === 0 &&
      domEmptyReplace.insCount === 0 &&
      domEmptyReplace.anyStrikeOnMarks === false,
    JSON.stringify({ stEmptyReplace, domEmptyReplace }),
  );

  // 2. Typing into Replace enables live Preserve Case red/green diff preview; clearing restores <mark> highlights
  await api.act("search", {
    query: TOK_LOWER,
    scope: "project",
    codeOnly: 1,
    preserveCase: 1,
    replacement: "qryToken",
    run: "findAll",
  });
  await waitFor("diff preview with non-empty replacement", async () => {
    const dom = await readResultsDom();
    return dom.delCount === 12 && dom.insCount === 12 ? dom : null;
  });
  const domFilledReplace = await readResultsDom();
  check(
    "non-empty Replace input shows live Preserve Case diff preview (QRYTOKEN for SQL, qrytoken for sql)",
    domFilledReplace.delCount === 12 &&
      domFilledReplace.insTexts.includes("QRYTOKEN") &&
      domFilledReplace.insTexts.includes("qrytoken"),
    JSON.stringify(domFilledReplace),
  );

  await api.ask(`(() => {
    const rep = document.querySelector('#search-widget textarea[aria-label*="Replace"]');
    if (rep) {
      rep.value = '';
      rep.dispatchEvent(new Event('input', { bubbles: true }));
    }
    return true;
  })()`);
  const domClearedReplace = await readResultsDom();
  check(
    "clearing Replace input back to empty immediately restores clean <mark> highlights without strikethrough",
    domClearedReplace.markCount === 12 &&
      domClearedReplace.delCount === 0 &&
      domClearedReplace.insCount === 0,
    JSON.stringify(domClearedReplace),
  );

  // 3. Put stale replacement in Replace, close widget, and open via Ctrl+F (xlide.search.open) and Ctrl+Shift+F
  await api.act("search", {
    query: TOK_LOWER,
    scope: "module",
    replacement: "staleReplacement",
    run: "findAll",
  });
  await api.act("search", { close: 1 });
  await api.act("editorAction", { id: "xlide.search.open" });
  const afterCtrlF = (await api.ui()).search;
  await api.act("search", {
    query: TOK_LOWER,
    scope: "module",
    codeOnly: 1,
    run: "findAll",
  });
  const domAfterCtrlF = await readResultsDom();
  check(
    "Ctrl+F (xlide.search.open) collapses Replace row and renders pure Find highlights despite preserved replacement",
    afterCtrlF.open === true &&
      afterCtrlF.replaceShown === false &&
      domAfterCtrlF.markCount === 8 &&
      domAfterCtrlF.delCount === 0,
    JSON.stringify({ afterCtrlF, domAfterCtrlF }),
  );

  // Re-open Replace (Ctrl+H) -> preserved replacement returns; then Ctrl+Shift+F switches to Project Find (Replace hidden)
  await api.act("editorAction", { id: "xlide.search.replace" });
  const afterCtrlH = (await api.ui()).search;
  await api.act("editorAction", { id: "xlide.search.project" });
  await api.act("search", {
    query: TOK_LOWER,
    scope: "project",
    codeOnly: 1,
    run: "findAll",
  });
  await waitFor("Project Find All after Ctrl+Shift+F", async () =>
    (await api.ui()).search.scopedMatches === 12 ? true : null,
  );
  const afterCtrlShiftF = (await api.ui()).search;
  const domAfterCtrlShiftF = await readResultsDom();
  check(
    "Ctrl+H preserves prior replacement text and Ctrl+Shift+F collapses Replace row in Project scope",
    afterCtrlH.replaceShown === true &&
      afterCtrlH.replacement === "staleReplacement" &&
      afterCtrlShiftF.scope === "project" &&
      afterCtrlShiftF.replaceShown === false &&
      domAfterCtrlShiftF.markCount === 12 &&
      domAfterCtrlShiftF.delCount === 0 &&
      domAfterCtrlShiftF.monacoFindVisible === false,
    JSON.stringify({ afterCtrlH, afterCtrlShiftF, domAfterCtrlShiftF }),
  );

  // 4. Multi-match line in Project scope (`        sql...Query = sql...Query & " WHERE " & sql...Filter`, line 7 of modQueries):
  //    clicking each of the 3 rows for line 7 selects that exact occurrence in Monaco AND native VBE!
  const tokLen = TOK_LOWER.length;
  const line7Text = `        ${TOK_LOWER}Query = ${TOK_LOWER}Query & " WHERE " & ${TOK_LOWER}Filter`;
  const expectedStarts = [
    line7Text.indexOf(TOK_LOWER) + 1,
    line7Text.indexOf(TOK_LOWER, line7Text.indexOf(TOK_LOWER) + tokLen) + 1,
    line7Text.lastIndexOf(TOK_LOWER) + 1,
  ];

  const clickedSpans = [];
  for (let hitIdx = 0; hitIdx < 3; hitIdx++) {
    const clicked = await api.ask(`(() => {
      const rows = [...document.querySelectorAll('#search-widget-results .search-row')]
        .filter((r) => r.dataset.copyLocation === '${modQueries}:7');
      if (rows.length !== 3 || !rows[${hitIdx}]) return { ok: false, count: rows.length };
      rows[${hitIdx}].click();
      const sel = window.xlideBridge.workspace.activeEditor().getSelection();
      return {
        ok: true,
        startLine: sel.startLineNumber,
        startCol: sel.startColumn,
        endLine: sel.endLineNumber,
        endCol: sel.endColumn,
      };
    })()`);
    await waitFor(
      `native VBE caret on ${modQueries}:7 col ${expectedStarts[hitIdx]}`,
      async () => {
        const below = await api.native();
        return below &&
          (below.activeModule ?? "").toLowerCase() ===
            modQueries.toLowerCase() &&
          below.caretLine === 7 &&
          below.caretColumn === expectedStarts[hitIdx]
          ? below
          : null;
      },
    );
    clickedSpans.push(clicked);
  }

  // Also click the 2nd match on multi-match line 6 of modHelper (cross-module jump + exact span selection!)
  const helperLine6 = `    myarray = Array(ThisWorkbook.Name, ${TOK_UPPER}, ${TOK_UPPER})`;
  const helperSecondStart = helperLine6.lastIndexOf(TOK_UPPER) + 1;
  await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#search-widget-results .search-row')]
      .filter((r) => r.dataset.copyLocation === '${modHelper}:6');
    if (rows[1]) rows[1].click();
    return rows.length;
  })()`);
  const crossModuleLanded = await waitFor(
    `cross-module jump to ${modHelper}:6 col ${helperSecondStart}`,
    async () => {
      const below = await api.native();
      const sel = await api.ask(`(() => {
        const s = window.xlideBridge.workspace.activeEditor().getSelection();
        return {
          model: window.xlideBridge.workspace.activeEditor().getModel()?.uri.toString() ?? '',
          startLine: s.startLineNumber,
          startCol: s.startColumn,
          endCol: s.endColumn,
        };
      })()`);
      return below &&
        (below.activeModule ?? "").toLowerCase() === modHelper.toLowerCase() &&
        below.caretLine === 6 &&
        below.caretColumn === helperSecondStart &&
        sel.model.toLowerCase().endsWith(`/${modHelper.toLowerCase()}`) &&
        sel.startLine === 6 &&
        sel.startCol === helperSecondStart &&
        sel.endCol === helperSecondStart + tokLen
        ? {
            below: {
              activeModule: below.activeModule,
              caretLine: below.caretLine,
              caretColumn: below.caretColumn,
            },
            sel,
          }
        : null;
    },
  );

  check(
    "clicking each multi-match Project row (same-module and cross-module) selects its exact match span in Monaco and native VBE (#644)",
    clickedSpans.length === 3 &&
      clickedSpans.every(
        (c, idx) =>
          c.ok &&
          c.startLine === 7 &&
          c.endLine === 7 &&
          c.startCol === expectedStarts[idx] &&
          c.endCol === expectedStarts[idx] + tokLen,
      ) &&
      Boolean(crossModuleLanded),
    JSON.stringify({ expectedStarts, tokLen, clickedSpans, crossModuleLanded }),
  );

  // 5. Project-scope editor .findMatch decorations, F3 / Next cross-module stepping, per-row Dismiss,
  //    per-row single Replace in Project scope, and Replace All respecting dismissed rows (#644).
  await api.pane("open", { module: modQueries, project });
  await waitFor(
    "TestSQLqueries active before selective replace test",
    async () =>
      (await api.ui()).focus.model
        ?.toLowerCase()
        .endsWith(`/${modQueries.toLowerCase()}`),
  );
  await api.act("search", {
    withReplace: 1,
    query: TOK_LOWER,
    scope: "project",
    codeOnly: 1,
    preserveCase: 0,
    replacement: `rpl${stamp}`,
    run: "findAll",
  });
  await waitFor("12 Project matches ready for selective replace", async () =>
    (await api.ui()).search.scopedMatches === 12 ? true : null,
  );

  // Verify editor decorations are painted in Project scope and stepping Next advances scopedCurrent 0 -> 1.
  const projDecoCount = await waitFor(
    "Project scope editor findMatch decorations painted",
    async () => {
      const n = await api.ask(
        `document.querySelectorAll('.monaco-editor .findMatch, .monaco-editor .currentFindMatch').length`,
      );
      return n > 0 ? n : null;
    },
  );
  const stepBefore = (await api.ui()).search.scopedCurrent;
  await api.act("search", {
    query: TOK_LOWER,
    scope: "project",
    codeOnly: 1,
    run: "next",
  });
  const stepAfter = (await api.ui()).search.scopedCurrent;

  // On multi-match line 7 (`sql...Query = sql...Query & " WHERE " & sql...Filter`):
  //   - Dismiss the 1st occurrence on line 7 via its per-row Remove button (12 -> 11 matches).
  //   - Click per-row Replace on the 2nd occurrence on line 7 (`= sql...Query` -> `= rpl...Query`),
  //     verifying ONLY that 1 occurrence rewrites (11 -> 10 remaining matches, dismissed 1st stays dismissed!).
  await api.ask(`(() => {
    const line7Rows = [...document.querySelectorAll('#search-widget-results .search-row')]
      .filter((r) => r.dataset.copyLocation === '${modQueries}:7');
    line7Rows[0]?.querySelector('[data-search-act="dismiss"]')?.click();
    return line7Rows.length;
  })()`);
  await waitFor(
    "Project scopedMatches to decrement to 11 after per-row Dismiss",
    async () => ((await api.ui()).search.scopedMatches === 11 ? true : null),
  );

  await api.ask(`(() => {
    const line7Rows = [...document.querySelectorAll('#search-widget-results .search-row')]
      .filter((r) => r.dataset.copyLocation === '${modQueries}:7');
    line7Rows[0]?.querySelector('[data-search-act="replace"]')?.click();
    return line7Rows.length;
  })()`);
  await waitFor(
    "single Project per-row Replace to rewrite 1 occurrence and leave 10 remaining",
    async () => {
      const s = (await api.ui()).search;
      return s.scopedMatches === 10 && s.scopedReplaced === 1 ? s : null;
    },
  );

  const queriesAfterSingle = (
    (await api.readModule(modQueries, project)).text ?? ""
  ).replace(/\r\n/g, "\n");
  const expectedLine7AfterSingle = `        ${TOK_LOWER}Query = rpl${stamp}Query & " WHERE " & ${TOK_LOWER}Filter`;

  // Now run Replace All across the project: all 10 remaining non-dismissed matches rewrite,
  // while the dismissed 1st occurrence on line 7 (`sql...Query = ...`) stays untouched!
  await api.act("search", {
    query: TOK_LOWER,
    scope: "project",
    codeOnly: 1,
    replacement: `rpl${stamp}`,
    run: "replaceAll",
  });
  await waitFor(
    "selective Project Replace All to replace the 10 non-dismissed matches",
    async () => {
      const s = (await api.ui()).search;
      return s.scopedMatches === 0 && s.scopedReplaced === 10 ? s : null;
    },
  );

  const queriesAfterAll = (
    (await api.readModule(modQueries, project)).text ?? ""
  ).replace(/\r\n/g, "\n");
  const helperAfterAll = (
    (await api.readModule(modHelper, project)).text ?? ""
  ).replace(/\r\n/g, "\n");
  const expectedLine7AfterAll = `        ${TOK_LOWER}Query = rpl${stamp}Query & " WHERE " & rpl${stamp}Filter`;

  check(
    "Project scope paints editor decorations, steps via Next/F3, replaces single rows in place, and skips dismissed rows on Replace All (#644)",
    projDecoCount > 0 &&
      stepBefore === 0 &&
      stepAfter === 1 &&
      queriesAfterSingle.includes(expectedLine7AfterSingle) &&
      queriesAfterAll.includes(expectedLine7AfterAll) &&
      helperAfterAll.includes(`Dim rpl${stamp} As String`) &&
      helperAfterAll.includes(`where ${TOK_LOWER} = 1"`),
    JSON.stringify({
      projDecoCount,
      stepBefore,
      stepAfter,
      hasLine7Single: queriesAfterSingle.includes(expectedLine7AfterSingle),
      hasLine7All: queriesAfterAll.includes(expectedLine7AfterAll),
      queriesAfterAll,
      helperAfterAll,
    }),
  );

  // 6. Per-module group Replace All in Project scope, named capture group ($<name>) parity in
  //    Project Replace, F3 Project-scope retention, and live active-module edit coordinate sync (#644).
  const RPL_TOK = `rpl${stamp}`;
  await api.act("search", {
    withReplace: 1,
    query: RPL_TOK,
    scope: "project",
    codeOnly: 1,
    regex: 0,
    replacement: `grp${stamp}`,
    run: "findAll",
  });
  // modHelper has 4 occurrences of rpl..., modQueries has 7 occurrences of rpl... = 11 total.
  await waitFor(
    "11 Project matches across modHelper and modQueries",
    async () => ((await api.ui()).search.scopedMatches === 11 ? true : null),
  );

  // Click per-group Replace All ONLY on modHelper's .search-group header:
  // modHelper's 4 occurrences rewrite to grp..., while modQueries's 7 matches STAY open in the list!
  await api.ask(`(() => {
    const groups = [...document.querySelectorAll('#search-widget-results .search-group')];
    const helperGroup = groups.find((g) => (g.textContent || '').toLowerCase().includes('${modHelper.toLowerCase()}'));
    helperGroup?.querySelector('[data-search-group-act="replace"]')?.click();
    return Boolean(helperGroup);
  })()`);
  await waitFor(
    "per-group Replace All on modHelper to replace 4 and leave 7 in modQueries",
    async () => {
      const s = (await api.ui()).search;
      return s.scopedMatches === 7 && s.scopedReplaced === 4 ? s : null;
    },
  );

  // Named capture group ($<name>) replacement in Project scope on modQueries:
  // (?<prefix>rpl...)(?<suffix>Query|Filter) -> $<prefix>_$<suffix>
  await api.act("search", {
    withReplace: 1,
    query: `(?<prefix>${RPL_TOK})(?<suffix>Query|Filter)`,
    regex: 1,
    scope: "project",
    codeOnly: 1,
    replacement: "$<prefix>_$<suffix>",
    run: "replaceAll",
  });
  await waitFor(
    "named capture group Project Replace All to rewrite all 7 matches in modQueries",
    async () => {
      const s = (await api.ui()).search;
      return s.scopedMatches === 0 && s.scopedReplaced === 7 ? s : null;
    },
  );
  const queriesAfterNamed = (
    (await api.readModule(modQueries, project)).text ?? ""
  ).replace(/\r\n/g, "\n");
  const helperAfterGroup = (
    (await api.readModule(modHelper, project)).text ?? ""
  ).replace(/\r\n/g, "\n");

  // Live edit coordinate sync in Project scope + F3 Project-scope retention:
  await api.pane("open", { module: modQueries, project });
  await waitFor("modQueries focused for live edit sync test", async () =>
    (await api.ui()).focus.model
      ?.toLowerCase()
      .endsWith(`/${modQueries.toLowerCase()}`),
  );
  await api.act("search", {
    withReplace: 1,
    query: `${RPL_TOK}_Filter`,
    regex: 0,
    scope: "project",
    codeOnly: 1,
    replacement: `flt${stamp}`,
    run: "findAll",
  });
  await waitFor("3 Filter matches in Project scope", async () =>
    (await api.ui()).search.scopedMatches === 3 ? true : null,
  );
  // Close search, press F3 (xlide.search.next) -> reopens in Project scope and steps!
  await api.act("search", { close: 1 });
  await api.act("editorAction", { id: "xlide.search.next" });
  const afterF3Scoped = await waitFor(
    "F3 to reopen Project search and load 3 matches",
    async () => {
      const s = (await api.ui()).search;
      return s.open && s.scope === "project" && s.scopedMatches === 3
        ? s
        : null;
    },
  );

  // Insert a comment line at line 1 of modQueries in Monaco while Project search results are open:
  // previously lines were [3, 6, 7]; after inserting 1 line at top, results must shift live to [4, 7, 8]!
  await api.ask(`(() => {
    const ed = window.xlideBridge.workspace.activeEditor();
    ed.executeEdits('live-644', [{
      range: { startLineNumber: 1, startColumn: 1, endLineNumber: 1, endColumn: 1 },
      text: "' live header note\\r\\n",
    }]);
    return true;
  })()`);
  const shiftedLines = await waitFor(
    "Project result row line numbers to shift to [4, 7, 8] after live edit",
    async () => {
      const lines = await api.ask(
        `[...document.querySelectorAll('#search-widget-results .search-line')].map((n) => Number(n.textContent))`,
      );
      return Array.isArray(lines) &&
        lines.length === 3 &&
        lines[0] === 4 &&
        lines[1] === 7 &&
        lines[2] === 8
        ? lines
        : null;
    },
  );

  // Click per-row Replace on the shifted first row (line 4, parameter `ByVal rpl..._Filter`)!
  await api.ask(`(() => {
    document.querySelector('#search-widget-results .search-row [data-search-act="replace"]')?.click();
    return true;
  })()`);
  await waitFor(
    "shifted single-row Project Replace to rewrite line 4 and leave 2 matches",
    async () => {
      const s = (await api.ui()).search;
      return s.scopedMatches === 2 && s.scopedReplaced === 1 ? s : null;
    },
  );
  const queriesAfterShiftedSingle = (
    (await api.readModule(modQueries, project)).text ?? ""
  ).replace(/\r\n/g, "\n");

  check(
    "per-group Replace All, named capture group ($<name>) Project Replace, F3 Project retention, and live edit coordinate sync all succeed (#644)",
    helperAfterGroup.includes(`Dim grp${stamp} As String`) &&
      queriesAfterNamed.includes(`Dim ${RPL_TOK}_Query As String`) &&
      queriesAfterNamed.includes(`ByVal ${RPL_TOK}_Filter As String`) &&
      !queriesAfterNamed.includes("$<prefix>") &&
      Boolean(afterF3Scoped) &&
      Array.isArray(shiftedLines) &&
      queriesAfterShiftedSingle.includes("' live header note") &&
      queriesAfterShiftedSingle.includes(`ByVal flt${stamp} As String`),
    JSON.stringify({
      helperHasGrp: helperAfterGroup.includes(`Dim grp${stamp} As String`),
      queriesNamedOk:
        queriesAfterNamed.includes(`Dim ${RPL_TOK}_Query As String`) &&
        !queriesAfterNamed.includes("$<prefix>"),
      afterF3Scoped,
      shiftedLines,
      shiftedSingleOk: queriesAfterShiftedSingle.includes(
        `ByVal flt${stamp} As String`,
      ),
    }),
  );

  await api.act("search", { close: 1 });
  const parity = await api.parityAll();
  check(
    "all open panes maintain 100% host/surface parity",
    parity.agreed === true,
    JSON.stringify(parity),
  );
} finally {
  for (const mod of added) {
    try {
      await api.component("remove", { name: mod, project });
    } catch {}
  }
}

done();
