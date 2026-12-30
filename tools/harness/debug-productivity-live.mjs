/*
 * Live Excel + VBE integration harness covering Break-Mode inline variable values, the
 * project-wide Breakpoints pane, curated built-in VBA productivity snippets, and 100%
 * localized workbench panes (Japanese check).
 *
 * Run against DebugFixture.xlsm:
 *   node tools\harness\debug-productivity-live.mjs
 */

import { open, reporter, wait } from "./xlide-api.mjs";

const api = await open({});
const home = await api.projectHolding("Runner", { prefer: /DebugFixture/i });
const project = home ? await api.project(home.project) : await api.project();
const { check, done } = reporter();

const MODULE = "Helper";
const originalModule = (await api.readModule(MODULE, project.projectId)).text ?? "";
const initialUi = await api.ui();
const originalLanguage = initialUi.settings?.language || "en";

try {
  await api.writeModule(
    MODULE,
    [
      "Option Explicit",
      "",
      "Public Sub DemoProductivity(ByVal total As Long)",
      "    Dim result As Long",
      "    result = total + 10",
      "    Debug.Print result",
      "End Sub",
      "",
    ].join("\r\n"),
    project.projectId,
  );
  await api.pane("open", { module: MODULE, project: project.projectId });
  await wait(800);

  // 1. Project-wide Breakpoints pane tracks live toggleBreakpoint and Clear All.
  await api.ask(`(() => { window.xlideBridge.toggleBreakpoint(5); return true; })()`);
  await wait(500);
  const bpAfterToggle = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#breakpoints-list .bookmark-row')]
      .map((r) => r.textContent?.trim() || '');
    return { count: rows.length, rows };
  })()`);
  check(
    "Breakpoints pane lists live breakpoint after toggleBreakpoint(5)",
    bpAfterToggle?.count >= 1 && bpAfterToggle.rows.some((r) => r.includes("Helper:5")),
    JSON.stringify(bpAfterToggle),
  );

  await api.ask(`(() => { document.getElementById('breakpoints-clear')?.click(); return true; })()`);
  await wait(500);
  const bpAfterClear = await api.ask(`document.querySelectorAll('#breakpoints-list .bookmark-row').length`);
  check("Breakpoints pane Clear All empties tracked breakpoints", bpAfterClear === 0, String(bpAfterClear));

  // 2. Break-Mode inline variable values render .xlide-inline-value DOM spans and clear on resume.
  const inlineCheck = await api.ask(`(async () => {
    const b = window.xlideBridge;
    b.handle({ type: 'setDebugState', mode: 'break' });
    b.handle({ type: 'setCurrentLine', line: 5 });
    b.handle({
      type: 'setLocals',
      stopped: true,
      context: 'Helper.DemoProductivity',
      rows: [
        { expression: 'total', value: '32', kind: 'Long', depth: 0 },
        { expression: 'result', value: '42', kind: 'Long', depth: 0 },
      ],
    });
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const model = b.hostActiveModel();
    const afters = model
      ? model
          .getAllDecorations()
          .filter((d) => d.options.after?.inlineClassName === 'xlide-inline-value')
          .map((d) => ({
            line: d.range.startLineNumber,
            content: d.options.after.content,
            showIfCollapsed: d.options.showIfCollapsed === true,
          }))
      : [];
    const domSpans = [...document.querySelectorAll('.monaco-editor .xlide-inline-value')].map(
      (el) => ({
        text: (el.textContent ?? '').replace(/\u00a0/g, ' '),
        width: Math.round(el.getBoundingClientRect().width),
      }),
    );
    const csRows = [...document.querySelectorAll('#callstack-list .bookmark-row')]
      .map((r) => r.textContent?.trim() || '');
    b.handle({ type: 'setDebugState', mode: 'design' });
    b.handle({ type: 'setCurrentLine', line: null });
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const afterLeave = model
      ? model.getAllDecorations().filter((d) => d.options.after?.inlineClassName === 'xlide-inline-value').length
      : -1;
    const domAfterLeave = document.querySelectorAll('.monaco-editor .xlide-inline-value').length;
    const csAfterLeave = document.querySelectorAll('#callstack-list .bookmark-row').length;
    return { afters, domSpans, afterLeave, domAfterLeave, csRows, csAfterLeave };
  })()`);
  check(
    "Break-Mode renders visible .xlide-inline-value DOM spans for active locals and clears on resume",
    Array.isArray(inlineCheck?.afters) &&
      inlineCheck.afters.some(
        (a) =>
          a.line === 5 &&
          a.showIfCollapsed === true &&
          a.content.includes("result = 42") &&
          a.content.includes("total = 32"),
      ) &&
      Array.isArray(inlineCheck?.domSpans) &&
      inlineCheck.domSpans.some(
        (s) => s.width > 0 && s.text.includes("result = 42") && s.text.includes("total = 32"),
      ) &&
      inlineCheck.afterLeave === 0 &&
      inlineCheck.domAfterLeave === 0,
    JSON.stringify(inlineCheck),
  );
  check(
    "Call Stack pane displays active Break-Mode frame and clears on resume",
    Array.isArray(inlineCheck?.csRows) &&
      inlineCheck.csRows.some((r) => r.includes("Helper:5") && r.includes("DemoProductivity")) &&
      inlineCheck.csAfterLeave === 0,
    JSON.stringify({ csRows: inlineCheck?.csRows, csAfterLeave: inlineCheck?.csAfterLeave }),
  );

  // 2b. Procedure doc-comment generator inserts Summary / @param above Sub header.
  const docResult = await api.ask(`(async () => {
    const e = window.xlideBridge.workspace.activeEditor();
    e.setPosition({ lineNumber: 4, column: 1 });
    await e.getAction('xlide.generateDocComment')?.run();
    return e.getModel().getValue();
  })()`);
  check(
    "Generate procedure doc comment inserts Summary and @param above DemoProductivity",
    typeof docResult === "string" &&
      docResult.includes("' Summary: DemoProductivity") &&
      docResult.includes("' @param total (Long)"),
    String(docResult).slice(0, 160),
  );

  // 2c. Workbook health audit modal opens cleanly with >=14px insets and closes cleanly.
  const healthModal = await api.ask(`(() => {
    window.xlideBridge.shell.openWorkbookHealth(() => {});
    const card = document.getElementById('health-card');
    if (!card) return { ok: false, reason: 'missing #health-card' };
    const r = card.getBoundingClientRect();
    const cs = getComputedStyle(card);
    const padL = cs.paddingLeft;
    const padT = cs.paddingTop;
    const kpis = card.querySelectorAll('.health-kpi').length;
    document.getElementById('health-close')?.click();
    return {
      ok: kpis === 5 && parseFloat(padL) >= 16 && parseFloat(padT) >= 16 && r.width > 200,
      kpis,
      padL,
      padT,
      w: Math.round(r.width),
    };
  })()`);
  check(
    "Workbook health audit modal opens with 5 KPI tiles and >=16px padding",
    Boolean(healthModal?.ok),
    JSON.stringify(healthModal),
  );

  // 2d. Call Hierarchy pane opens and builds Incoming/Outgoing trees for a live procedure.
  const chResult = await api.ask(`(async () => {
    const shown = window.xlideBridge.productivity?.showCallHierarchy('Helper', 'DemoProductivity', 'incoming');
    await new Promise((r) => setTimeout(r, 400));
    const rows = [...document.querySelectorAll('#callhierarchy-list .ch-row')].map((el) => el.textContent?.trim() || '');
    return { shown: Boolean(shown), count: rows.length, rows };
  })()`);
  check(
    "Call Hierarchy pane opens and renders live tree for Helper.DemoProductivity",
    Boolean(chResult?.shown && chResult.count >= 1 && chResult.rows.some((r) => r.includes("DemoProductivity"))),
    JSON.stringify(chResult),
  );

  // 2e. Module Dependency Graph modal opens with full-project SVG nodes (open + unopened modules) and >=16px padding.
  const depResult = await api.ask(`(async () => {
    await window.xlideBridge.productivity?.openDependencyGraph();
    const card = document.getElementById('depgraph-card');
    if (!card) return { ok: false, reason: 'missing #depgraph-card' };
    const cs = getComputedStyle(card);
    const padL = cs.paddingLeft;
    const padT = cs.paddingTop;
    const nodes = card.querySelectorAll('.depgraph-node').length;
    const hasSvg = Boolean(card.querySelector('.depgraph-svg'));
    document.getElementById('depgraph-close')?.click();
    return {
      ok: hasSvg && nodes >= 3 && parseFloat(padL) >= 16 && parseFloat(padT) >= 16,
      nodes,
      hasSvg,
      padL,
      padT,
    };
  })()`);
  check(
    "Module Dependency Graph modal renders full-project SVG nodes with >=16px padding",
    Boolean(depResult?.ok),
    JSON.stringify(depResult),
  );

  // 2f. Smart VBA Refactorings: Wrap Error Handler, Generate Class Properties, and Fix Option Explicit.
  const refactorResult = await api.ask(`(async () => {
    const e = window.xlideBridge.workspace.activeEditor();
    const m = e.getModel();
    const backup = m.getValue();
    try {
      m.setValue([
        'Private mAmount As Long',
        'Public Sub DemoRefactor()',
        '    Debug.Print mAmount',
        'End Sub',
      ].join('\\r\\n'));
      // 1) Fix missing Option Explicit
      const oeFixed = window.xlideBridge.productivity?.fixMissingOptionExplicit() ?? 0;
      const afterOE = m.getValue();
      // 2) Generate Property Get/Let from Private mAmount As Long (now line 2)
      e.setPosition({ lineNumber: 2, column: 1 });
      e.setSelection({ startLineNumber: 2, startColumn: 1, endLineNumber: 2, endColumn: 1 });
      await e.getAction('xlide.generateClassProperties')?.run();
      const afterProps = m.getValue();
      // 3) Wrap DemoRefactor in Error Handler (now line 4)
      e.setPosition({ lineNumber: 4, column: 1 });
      await e.getAction('xlide.wrapErrorHandler')?.run();
      const afterWrap = m.getValue();
      return {
        oeOk: oeFixed >= 1 && afterOE.startsWith('Option Explicit'),
        propsOk: afterProps.includes('Public Property Get Amount() As Long') && afterProps.includes('Public Property Let Amount('),
        wrapOk: afterWrap.includes('On Error GoTo ErrHandler') && afterWrap.includes('CleanExit:'),
      };
    } finally {
      m.setValue(backup);
    }
  })()`);
  check(
    "Smart VBA Refactorings apply Option Explicit, Property Get/Let, and Error Handler in live editor",
    Boolean(refactorResult?.oeOk && refactorResult?.propsOk && refactorResult?.wrapOk),
    JSON.stringify(refactorResult),
  );

  // 2g. Built-In Procedure Profiler instruments, runs live in Excel, displays hotspots, and restores cleanly.
  const profModule = [
    "Option Explicit",
    "",
    "Public Sub DemoProfiler()",
    "    Dim i As Long, s As Long",
    "    For i = 1 To 500",
    "        s = s + i",
    "    Next i",
    "End Sub",
  ].join("\r\n");
  await api.writeModule(MODULE, profModule, project.projectId);
  await wait(300);
  const profResult = await api.ask(`(async () => {
    const samples = await window.xlideBridge.productivity.profileActiveProcedure('DemoProfiler');
    const rows = [...document.querySelectorAll('#profiler-list .profiler-row')].map((el) => el.textContent?.trim() || '');
    const textAfter = window.xlideBridge.workspace.activeEditor().getModel().getValue();
    return {
      sampleCount: samples.length,
      rows,
      restoredClean: !textAfter.includes('[XLIDE_PROF]') && !textAfter.includes('xlProfT0_'),
    };
  })()`);
  check(
    "Procedure Profiler captures live Excel timings and restores original module cleanly",
    Boolean(profResult?.sampleCount >= 1 && profResult?.rows?.some((r) => r.includes("DemoProfiler")) && profResult?.restoredClean),
    JSON.stringify(profResult),
  );

  // 2h. Workbook Health includes live Complexity Hotspots section.
  const cxModal = await api.ask(`(async () => {
    window.xlideBridge.productivity?.openWorkbookHealth();
    for (let t = 0; t < 20 && !document.getElementById('health-card'); t++) {
      await new Promise((r) => setTimeout(r, 80));
    }
    const card = document.getElementById('health-card');
    const cxRows = [...(card?.querySelectorAll('#health-complexity .health-hotspot-row') ?? [])].map(
      (el) => el.textContent?.trim() || '',
    );
    document.getElementById('health-close')?.click();
    return { ok: cxRows.length >= 1 && cxRows.some((r) => r.includes('DemoProfiler')), cxRows };
  })()`);
  check(
    "Workbook Health modal renders live Complexity Hotspots section",
    Boolean(cxModal?.ok),
    JSON.stringify(cxModal),
  );

  // 2i. New Module from Template modal opens with 5 templates, >=16px padding, and live preview.
  const tplModal = await api.ask(`(() => {
    window.xlideBridge.productivity?.openModuleTemplates();
    const card = document.getElementById('template-card');
    if (!card) return { ok: false };
    const cs = getComputedStyle(card);
    const padL = cs.paddingLeft;
    const padT = cs.paddingTop;
    const count = card.querySelectorAll('.template-item').length;
    const previewEl = document.getElementById('template-preview');
    const preview = previewEl?.value || previewEl?.textContent || '';
    document.getElementById('template-close')?.click();
    return {
      ok: count === 5 && preview.includes('Option Explicit') && parseFloat(padL) >= 16 && parseFloat(padT) >= 16,
      count,
      padL,
      padT,
    };
  })()`);
  check(
    "New Module from Template modal renders 5 templates with Option Explicit preview and >=16px padding",
    Boolean(tplModal?.ok),
    JSON.stringify(tplModal),
  );

  // 2j. Project-Wide Bulk Replace modal previews live before/after diff rows and closes cleanly.
  const repModal = await api.ask(`(() => {
    window.xlideBridge.productivity?.openProjectReplace();
    const card = document.getElementById('projreplace-card');
    if (!card) return { ok: false };
    const cs = getComputedStyle(card);
    const padL = cs.paddingLeft;
    const padT = cs.paddingTop;
    const find = document.getElementById('projreplace-find');
    const rep = document.getElementById('projreplace-replace');
    find.value = 'DemoProfiler';
    rep.value = 'DemoProfilerRenamed';
    find.dispatchEvent(new Event('input', { bubbles: true }));
    const rows = card.querySelectorAll('.projreplace-row').length;
    document.getElementById('projreplace-close')?.click();
    return {
      ok: rows >= 1 && parseFloat(padL) >= 16 && parseFloat(padT) >= 16,
      rows,
      padL,
      padT,
    };
  })()`);
  check(
    "Project-Wide Bulk Replace modal previews live diff rows with >=16px padding",
    Boolean(repModal?.ok),
    JSON.stringify(repModal),
  );

  // 2k. Conditional Breakpoint rule pill & editor modal work live in Breakpoints pane.
  await api.ask(`(() => { window.xlideBridge.toggleBreakpoint(5); return true; })()`);
  await wait(300);
  const bpRuleCheck = await api.ask(`(() => {
    const applied = window.xlideBridge.productivity?.setBreakpointRule('Helper', 5, {
      condition: 'i = 10',
      hitCount: 2,
    });
    const pills = [...document.querySelectorAll('#breakpoints-list .bp-rule-pill')].map(
      (el) => el.textContent?.trim() || '',
    );
    document.querySelector('#breakpoints-list [data-bp-edit]')?.click();
    const card = document.getElementById('bp-rule-card');
    const cs = card ? getComputedStyle(card) : null;
    const padL = cs?.paddingLeft || '';
    document.getElementById('bp-rule-close')?.click();
    return { ok: Boolean(applied && pills.length >= 2 && parseFloat(padL) >= 16), pills, padL };
  })()`);
  await api.command("clearAllBreakpoints").catch(() => {});
  check(
    "Conditional Breakpoint rule pills and modal render cleanly in live Breakpoints pane",
    Boolean(bpRuleCheck?.ok),
    JSON.stringify(bpRuleCheck),
  );

  // 3. Localized Japanese Bookmarks, Breakpoints, Tags, and Tests panes render cleanly in Excel.
  await api.act("settings", { key: "language", value: "ja" });
  const jaReady = await (async () => {
    const deadline = Date.now() + 5000;
    while (Date.now() < deadline) {
      if ((await api.ask(`document.documentElement.lang`)) === "ja") return true;
      await wait(100);
    }
    return false;
  })();
  await wait(200);
  const jaPanes = await api.ask(`(() => {
    const re = /[\\u3040-\\u30FF\\u4E00-\\u9FFF]/;
    const bookmarksEmpty = document.querySelector('#bookmarks-list')?.textContent?.trim() || '';
    const breakpointsEmpty = document.querySelector('#breakpoints-list')?.textContent?.trim() || '';
    const tagsAllOpt = document.querySelector('#tags-kind option')?.textContent?.trim() || '';
    const testsChips = [...document.querySelectorAll('#tests-filters .filter-count')].map((el) => el.textContent?.trim() || '');
    return {
      bookmarksOk: re.test(bookmarksEmpty),
      breakpointsOk: re.test(breakpointsEmpty),
      tagsOk: re.test(tagsAllOpt),
      testsOk: testsChips.length >= 4 && testsChips.some((t) => re.test(t)),
      bookmarksEmpty,
      breakpointsEmpty,
      tagsAllOpt,
      testsChips,
    };
  })()`);
  check(
    "Bookmarks, Breakpoints, Tags, and Tests panes render localized Japanese in live Excel",
    jaReady && jaPanes?.bookmarksOk && jaPanes?.breakpointsOk && jaPanes?.tagsOk && jaPanes?.testsOk,
    JSON.stringify(jaPanes),
  );
} finally {
  await api.act("settings", { key: "language", value: originalLanguage }).catch(() => {});
  const restoreDeadline = Date.now() + 5000;
  while (Date.now() < restoreDeadline) {
    const lang = await api.ask(`document.documentElement.lang`).catch(() => "");
    if (lang === originalLanguage) break;
    await wait(100);
  }
  await api.writeModule(MODULE, originalModule, project.projectId).catch(() => {});
  await wait(250);
}

done();
