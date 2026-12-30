// Drives the BUILT editor page (ui/editor/dist) in a headless browser and verifies UserForm
// Designer empty/deferred state UX and Explorer Designer child row active highlighting (#632).
//
// Prints a JSON verdict {pass, checks} on stdout and exits nonzero when any check fails. NO
// BACKTICKS in the drive: it is spliced into a template literal.
import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  try {
    const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
    const act = (name, args) => window.xlideUi.act(name, args ?? {});
    const state = () => window.xlideUi.state();
    const waitFor = async (until, timeoutMs = 10000) => {
      for (let waited = 0; waited < timeoutMs; waited += 50) {
        if (until()) return true;
        await sleep(50);
      }
      return false;
    };

    const checks = [];
    const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

    await waitFor(() => document.querySelectorAll('.tab').length >= 2 && !!window.xlideUi, 15000);

    // Add a UserForm to Book1.xlsm and unfold it so its Designer child row is visible.
    const projects = [
      {
        name: 'Book1.xlsm',
        components: [
          { name: 'Sheet1', kind: 100 },
          { name: 'ThisWorkbook', kind: 100 },
          { name: 'formFindReplace', kind: 3 },
          { name: 'Module1', kind: 1 },
          { name: 'Module2', kind: 1 },
        ],
      },
    ];
    window.xlideBridge.shell.setProjects(projects, 'excel');
    act('expandProject', { project: 'Book1.xlsm', open: true });
    await waitFor(() => !!document.querySelector('[data-component="formFindReplace"]'));

    document.querySelector('[data-toggle="formFindReplace"][data-in-project="Book1.xlsm"]').click();
    await waitFor(() => !!document.querySelector('[data-designer-module="formFindReplace"]'));

    const parentRow = () =>
      document.querySelector('[data-component="formFindReplace"][data-in-project="Book1.xlsm"]');
    const designerRow = () =>
      document.querySelector('[data-designer-module="formFindReplace"][data-designer-project="Book1.xlsm"]');

    // 1. Clicking the Designer child row opens the [Design] tab AND moves .active onto the Designer row.
    designerRow().click();
    const designLanded = await waitFor(
      () =>
        state().workspace?.active?.module === 'formFindReplace' &&
        state().workspace?.active?.face === 'design',
    );
    await sleep(40);
    check(
      'clicking Explorer Designer row activates [Design] tab and highlights Designer child row instead of parent form row',
      designLanded &&
        designerRow()?.classList.contains('active') === true &&
        designerRow()?.getAttribute('aria-selected') === 'true' &&
        designerRow()?.getAttribute('aria-current') === 'page' &&
        parentRow()?.classList.contains('active') === false &&
        parentRow()?.classList.contains('selected') === false,
      {
        active: state().workspace?.active,
        designerClasses: designerRow()?.className ?? null,
        parentClasses: parentRow()?.className ?? null,
      },
    );

    // 2. Demo formMarkup populates visual canvas (.dc-form) and markup editor without notice overlay.
    const formDrawn = await waitFor(
      () =>
        !!document.querySelector('.designer-view[data-module="formFindReplace"] .dc-form') &&
        document.querySelector('.designer-view[data-module="formFindReplace"] .designer-notice')?.hidden === true,
    );
    const initialMarkup = act('designerMarkup', { module: 'formFindReplace' }).data;
    check(
      'Designer tab renders visual form canvas and <Form> markup when host publishes spec',
      formDrawn && typeof initialMarkup === 'string' && initialMarkup.includes('<Form formFindReplace'),
      { formDrawn, initialMarkup },
    );

    // 3. Manually folding the UserForm while [Design] is active falls back .active onto the collapsed parent row,
    //    and unfolding moves .active back onto the Designer child row.
    document.querySelector('[data-toggle="formFindReplace"][data-in-project="Book1.xlsm"]').click();
    await waitFor(() => !designerRow());
    check(
      'folding parent UserForm while [Design] is active highlights collapsed parent row',
      parentRow()?.classList.contains('active') === true,
      parentRow()?.className ?? null,
    );
    document.querySelector('[data-toggle="formFindReplace"][data-in-project="Book1.xlsm"]').click();
    await waitFor(() => !!designerRow());
    check(
      'unfolding parent UserForm restores .active highlight onto Designer child row',
      designerRow()?.classList.contains('active') === true &&
        parentRow()?.classList.contains('active') === false,
      { designerClasses: designerRow()?.className, parentClasses: parentRow()?.className },
    );

    // 4. Switching to a code tab moves .active off the Designer row (keep unfolded to verify row classes directly).
    act('settings', { key: 'explorerModuleAutoCollapse', value: 'keepOpen' });
    await waitFor(() => state().settings.explorerModuleAutoCollapse === 'keepOpen');
    act('activate', { module: 'Module1' });
    await waitFor(() => state().workspace?.active?.module === 'Module1' && !state().workspace?.active?.face);
    await sleep(30);
    check(
      'activating a code module clears .active from Designer child row and highlights the code module',
      designerRow()?.classList.contains('active') === false &&
        document.querySelector('[data-component="Module1"]')?.classList.contains('active') === true,
      {
        designerClasses: designerRow()?.className ?? null,
        mod1Classes: document.querySelector('[data-component="Module1"]')?.className ?? null,
      },
    );

    // 5. Deferred formMarkup (when a project or UserForm is running on initial open) surfaces a localized
    //    explanation in .designer-notice rather than a silent blank canvas, and clears automatically when
    //    the deferred formMarkup flushes.
    const nextProjects = [
      {
        name: 'Book1.xlsm',
        components: [...projects[0].components, { name: 'frmDeferred', kind: 3 }],
      },
    ];
    window.xlideBridge.shell.setProjects(nextProjects, 'excel');
    await waitFor(() => !!document.querySelector('[data-toggle="frmDeferred"]'));
    document.querySelector('[data-toggle="frmDeferred"][data-in-project="Book1.xlsm"]').click();
    await waitFor(() => !!document.querySelector('[data-designer-module="frmDeferred"]'));
    document.querySelector('[data-designer-module="frmDeferred"][data-designer-project="Book1.xlsm"]').click();
    await waitFor(
      () =>
        state().workspace?.active?.module === 'frmDeferred' &&
        state().workspace?.active?.face === 'design',
    );
    await sleep(40);
    // Simulate host deferral reply arriving for frmDeferred while a project/UserForm is running.
    window.xlideBridge.handle({
      type: 'formMarkup',
      moduleName: 'frmDeferred',
      project: 'Book1.xlsm',
      markup: null,
      reason: 'Cannot read form design while the project or a UserForm is running.',
    });
    await sleep(40);
    const deferredNotice = document.querySelector('.designer-view[data-module="frmDeferred"] .designer-notice');
    check(
      'deferred formMarkup shows localized running-project explanation instead of silent blank canvas',
      !!deferredNotice &&
        deferredNotice.hidden === false &&
        (deferredNotice.textContent || '').includes('Cannot read form design while the project or a UserForm is running.'),
      { hidden: deferredNotice?.hidden ?? null, text: deferredNotice?.textContent ?? null },
    );

    // Simulate FlushDeferredDesignerMarkup publishing the real spec once execution returns to Design Mode.
    window.xlideBridge.handle({
      type: 'formMarkup',
      moduleName: 'frmDeferred',
      project: 'Book1.xlsm',
      markup: '<Form frmDeferred 200x140 "Deferred Form">\\n    <Label lblReady 12,12 120x18 "Ready">\\n',
      reason: null,
      form: { caption: 'Deferred Form', width: 200, height: 140, insideWidth: 194, insideHeight: 116 },
      controls: [{ type: 'Label', name: 'lblReady', caption: 'Ready', left: 12, top: 12, width: 120, height: 18 }],
    });
    const flushed = await waitFor(
      () =>
        deferredNotice?.hidden === true &&
        !!document.querySelector('.designer-view[data-module="frmDeferred"] .dc-form'),
    );
    const flushedMarkup = act('designerMarkup', { module: 'frmDeferred' }).data;
    check(
      'flushing deferred formMarkup hides notice overlay and populates both visual canvas and markup editor',
      flushed && typeof flushedMarkup === 'string' && flushedMarkup.includes('<Form frmDeferred'),
      { flushed, flushedMarkup },
    );

    return { pass: checks.every((one) => one.ok), checks };
  } catch (err) {
    return {
      pass: false,
      checks: [{ name: 'unhandled exception', ok: false, detail: String(err && err.stack ? err.stack : err) }],
    };
  }
})()`;

await runPageProbe({ label: "xlide-designer-explorer", drive: DRIVE });
