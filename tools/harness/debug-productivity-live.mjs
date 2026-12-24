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
const project = await api.project();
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

  // 2. Break-Mode inline variable values render .xlide-inline-value decorations and clear on resume.
  const inlineCheck = await api.ask(`(() => {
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
    const model = b.hostActiveModel();
    const afters = model
      ? model
          .getAllDecorations()
          .filter((d) => d.options.after?.inlineClassName === 'xlide-inline-value')
          .map((d) => ({ line: d.range.startLineNumber, content: d.options.after.content }))
      : [];
    const csRows = [...document.querySelectorAll('#callstack-list .bookmark-row')]
      .map((r) => r.textContent?.trim() || '');
    b.handle({ type: 'setDebugState', mode: 'design' });
    b.handle({ type: 'setCurrentLine', line: null });
    const afterLeave = model
      ? model.getAllDecorations().filter((d) => d.options.after?.inlineClassName === 'xlide-inline-value').length
      : -1;
    const csAfterLeave = document.querySelectorAll('#callstack-list .bookmark-row').length;
    return { afters, afterLeave, csRows, csAfterLeave };
  })()`);
  check(
    "Break-Mode renders .xlide-inline-value decorations for active locals and clears on resume",
    Array.isArray(inlineCheck?.afters) &&
      inlineCheck.afters.some(
        (a) => a.line === 5 && a.content.includes("result = 42") && a.content.includes("total = 32"),
      ) &&
      inlineCheck.afterLeave === 0,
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
