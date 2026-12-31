// Drives the BUILT editor page (ui/editor/dist) in a headless browser and verifies Watch panel
// active context display, scope-mismatch highlighting, Design Mode watch persistence, row
// selection/deletion, Collection Immediate evaluation, and editor Watch actions (#636).
//
// Prints a JSON verdict {pass, checks} on stdout and exits nonzero when any check fails. NO
// BACKTICKS in the drive: it is spliced into a template literal.
import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  try {
    const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
    const waitFor = async (until, timeoutMs = 10000) => {
      for (let waited = 0; waited < timeoutMs; waited += 50) {
        if (until()) return true;
        await sleep(50);
      }
      return false;
    };

    const checks = [];
    const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

    await waitFor(() => document.querySelectorAll('.tab').length >= 1 && !!window.xlideBridge && !!window.xlideUi, 15000);
    window.xlideUi.act('closeDialogs', {});

    const watchTab = document.querySelector('.panel-tab[data-panel="watch"]');
    check('Watch panel tab exists', !!watchTab);
    watchTab.click();
    await waitFor(() => !document.getElementById('watch')?.hidden);

    // 1. Editor Watch actions registered on the active VBA editor
    const editor = window.xlideBridge.workspace?.activeEditor?.();
    const addWatchAction = editor?.getAction('xlide.addWatch');
    const quickWatchAction = editor?.getAction('xlide.quickWatch');
    check(
      'Editor registers Add Watch and Quick Watch actions',
      !!addWatchAction && !!quickWatchAction,
      JSON.stringify({ add: addWatchAction?.label ?? null, quick: quickWatchAction?.label ?? null }),
    );

    // 2. Break Mode Watch rendering with @JimG740 mismatched context vs active context
    const activeCtx = 'Bank_7_1.xlsm.ReadSQLData.test999';
    window.xlideBridge.shell.setWatches(
      true,
      [
        {
          expression: 'myarray',
          value: '<Expression not defined in context>',
          kind: 'Empty',
          context: 'ReadSQLData.GetTableData',
          depth: 0,
          nativeIndex: 0,
        },
        {
          expression: 'c',
          value: '',
          kind: 'Collection/Collection',
          context: 'ReadSQLData.test999',
          depth: 0,
          expandable: true,
          expanded: true,
          nativeIndex: 1,
        },
        {
          expression: 'Item 2',
          value: '"Object required"',
          kind: 'Variant/String',
          context: '',
          depth: 1,
          nativeIndex: 2,
        },
      ],
      activeCtx,
    );

    const watchContextEl = document.getElementById('watch-context');
    check(
      'Watch toolbar displays active paused procedure context in Break Mode',
      !!watchContextEl && !watchContextEl.hidden && watchContextEl.textContent === activeCtx,
      watchContextEl?.textContent ?? null,
    );

    const watchRows = () => [...document.querySelectorAll('#watch-table .watch-row:not(.locals-header)')];
    check('Watch table renders 3 rows (2 top-level + 1 child)', watchRows().length === 3, String(watchRows().length));

    const row0Cells = [...watchRows()[0].querySelectorAll('[role="cell"]')];
    const row1Cells = [...watchRows()[1].querySelectorAll('[role="cell"]')];
    check(
      'Mismatched Watch row marks sentinel value and highlights out-of-scope Context cell with tooltip',
      row0Cells[1]?.classList.contains('watch-value-sentinel') &&
        row0Cells[3]?.classList.contains('watch-context-mismatch') &&
        (row0Cells[3]?.getAttribute('title') ?? '').includes('ReadSQLData.GetTableData') &&
        (row0Cells[3]?.getAttribute('title') ?? '').includes(activeCtx),
      row0Cells[3]?.getAttribute('title') ?? null,
    );
    check(
      'Matching Watch row does not wear watch-context-mismatch',
      !row1Cells[3]?.classList.contains('watch-context-mismatch'),
      row1Cells[3]?.className ?? null,
    );

    // 3. Selection tracking and Edit/Delete actions aim at the selected top-level Watch row
    const recordedActions = [];
    const origHostAction = window.xlideBridge.hostAction.bind(window.xlideBridge);
    window.xlideBridge.hostAction = (cmd, args) => {
      recordedActions.push({ cmd, args });
      origHostAction(cmd, args);
    };

    watchRows()[1].click();
    check(
      'Clicking second top-level Watch row marks it selected',
      watchRows()[1].classList.contains('watch-selected') &&
        watchRows()[1].getAttribute('aria-selected') === 'true' &&
        !watchRows()[0].classList.contains('watch-selected'),
    );

    document.getElementById('watch-edit').click();
    check(
      'Watch Edit button targets selected row nativeIndex, expression, and context',
      recordedActions.length === 1 &&
        recordedActions[0].cmd === 'editWatchRow' &&
        recordedActions[0].args[0] === '1' &&
        recordedActions[0].args[1] === 'c' &&
        recordedActions[0].args[2] === 'ReadSQLData.test999',
      JSON.stringify(recordedActions[0] ?? null),
    );

    // 4. Right-click context menu on Collection child row offers Edit Watch, Delete Watch, and Evaluate in Immediate -> ? c.Item(2)
    watchRows()[2].dispatchEvent(
      new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 80, clientY: 80 }),
    );
    const menuItems = [...document.querySelectorAll('.menu-dropdown [role="menuitem"]')];
    const labels = menuItems.map((el) => (el.textContent ?? '').trim());
    check(
      'Watch context menu offers Edit Watch, Delete Watch, and Evaluate in Immediate',
      labels.includes('Edit Watch...') &&
        labels.includes('Delete Watch') &&
        labels.includes('Evaluate in Immediate'),
      JSON.stringify(labels),
    );
    const evalItem = menuItems.find((el) => (el.textContent ?? '').trim() === 'Evaluate in Immediate');
    evalItem?.dispatchEvent(new PointerEvent('pointerdown', { button: 0, bubbles: true }));
    evalItem?.dispatchEvent(new PointerEvent('pointerup', { button: 0, bubbles: true }));
    const immVal = window.xlideBridge.shell.immediateInput.editor.getValue();
    check(
      'Evaluate in Immediate on Collection child Item 2 qualifies to ? c.Item(2)',
      immVal === '? c.Item(2)',
      immVal,
    );

    // Switch back to Watch tab and test Delete button
    watchTab.click();
    recordedActions.length = 0;
    document.getElementById('watch-delete').click();
    check(
      'Watch Delete button dispatches deleteWatchRow for selected top-level watch',
      recordedActions.some(
        (a) => a.cmd === 'deleteWatchRow' && a.args[0] === '1' && a.args[1] === 'c',
      ),
      JSON.stringify(recordedActions),
    );

    // 4b. Watch inline runtime value editing: editable on in-scope lvalues/array slices, blocked on formulas and Collection items
    check(
      'Collection child Item 2 is not marked inline-editable in Watch',
      watchRows()[2]?.dataset.editable !== '1',
      watchRows()[2]?.dataset.editable ?? null,
    );

    const assignedCalls = [];
    const origSetLocalValue = window.xlideBridge.shell.debugPanels.handlers.setLocalValue;
    window.xlideBridge.shell.debugPanels.handlers.setLocalValue = async (expr, val) => {
      assignedCalls.push({ expr, val });
      return { ok: true };
    };
    window.xlideBridge.shell.setWatches(
      true,
      [
        {
          expression: 'counter > 40',
          value: 'True',
          kind: 'Boolean',
          context: 'ReadSQLData.test999',
          depth: 0,
          nativeIndex: 0,
        },
        {
          expression: 'myarray',
          value: '',
          kind: 'Variant/Variant(0 to 0, 0 to 1)',
          context: 'ReadSQLData.test999',
          depth: 0,
          expandable: true,
          expanded: true,
          nativeIndex: 1,
        },
        {
          expression: 'myarray(0)',
          value: '',
          kind: 'Variant(0 to 1)',
          context: '',
          depth: 1,
          expandable: true,
          expanded: true,
          nativeIndex: 2,
        },
        {
          expression: 'myarray(0,0)',
          value: '424',
          kind: 'Variant/Integer',
          context: '',
          depth: 2,
          nativeIndex: 3,
        },
      ],
      activeCtx,
    );
    check(
      'Formula watch counter > 40 is non-editable while expanded lvalue slice myarray(0,0) is inline-editable',
      watchRows()[0]?.dataset.editable !== '1' && watchRows()[3]?.dataset.editable === '1',
      JSON.stringify({ formula: watchRows()[0]?.dataset.editable, slice: watchRows()[3]?.dataset.editable }),
    );
    const editableCell = watchRows()[3].querySelector('.locals-value-editable');
    editableCell?.click();
    const editInput = watchRows()[3].querySelector('input.locals-value-input');
    if (editInput) {
      editInput.value = '425';
      editInput.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
    }
    await waitFor(() => assignedCalls.length === 1);
    window.xlideBridge.shell.debugPanels.handlers.setLocalValue = origSetLocalValue;
    check(
      'Inline value edit in Watch submits qualified VBA assignment myarray(0,0) = 425',
      assignedCalls.length === 1 &&
        assignedCalls[0].expr === 'myarray(0,0)' &&
        assignedCalls[0].val === '425',
      JSON.stringify(assignedCalls),
    );

    // 5. Design Mode Watch persistence: stopped=false with configured watches still renders rows
    window.xlideBridge.shell.setWatches(
      false,
      [
        {
          expression: 'myarray',
          value: '<Out of context>',
          kind: 'Variant/Empty',
          context: 'ReadSQLData.test999',
          depth: 0,
          nativeIndex: 0,
        },
      ],
      null,
    );
    check(
      'Design Mode hides paused context badge while keeping configured Watch rows visible and actionable',
      !!watchContextEl?.hidden &&
        watchRows().length === 1 &&
        !document.getElementById('watch-edit').disabled &&
        !document.getElementById('watch-delete').disabled,
      JSON.stringify({ hidden: watchContextEl?.hidden, count: watchRows().length }),
    );

    // Empty Design Mode disables Edit and Delete buttons
    window.xlideBridge.shell.setWatches(false, [], null);
    check(
      'Empty Design Mode disables Edit and Delete buttons and shows idle message',
      document.getElementById('watch-edit').disabled &&
        document.getElementById('watch-delete').disabled &&
        !!document.querySelector('#watch-table .locals-empty'),
    );

    // 6. Break-Mode localValue scope check: paused in host-active module's procedure must not leak outside it or into another module
    const hostModel = window.xlideBridge.hostActiveModel?.();
    const hostDoc = hostModel ? window.xlideBridge.documents?.idOf?.(hostModel) : null;
    if (hostModel && hostDoc) {
      const textLines = hostModel.getLinesContent();
      const procLineIdx = textLines.findIndex((l) =>
        /^\\s*(?:Public\\s+|Private\\s+)?(?:Sub|Function)\\s+(\\w+)/i.test(l),
      );
      const procMatch =
        procLineIdx >= 0
          ? textLines[procLineIdx].match(
              /^\\s*(?:Public\\s+|Private\\s+)?(?:Sub|Function)\\s+(\\w+)/i,
            )
          : null;
      const procName = procMatch?.[1] ?? 'Recalculate';
      window.xlideBridge.debug.setDebugState('break');
      window.xlideBridge.debug.setLocals(true, 'VBAProject.' + hostDoc.module + '.' + procName, [
        { expression: 'counter', value: '42', kind: 'Long', depth: 0 },
      ]);
      const inProc =
        procLineIdx >= 0 ? window.xlideBridge.localValue(hostModel, 'counter', procLineIdx + 2) : null;
      const outsideProc = window.xlideBridge.localValue(hostModel, 'counter', 2);
      // Also verify a different module in context blocks leakage even inside the same line number
      window.xlideBridge.debug.setLocals(true, 'VBAProject.OtherModule.' + procName, [
        { expression: 'counter', value: '42', kind: 'Long', depth: 0 },
      ]);
      const wrongModule =
        procLineIdx >= 0 ? window.xlideBridge.localValue(hostModel, 'counter', procLineIdx + 2) : null;
      check(
        'localValue resolves paused local inside active procedure and blocks cross-procedure and cross-module leaks',
        inProc?.value === '42' && outsideProc === null && wrongModule === null,
        JSON.stringify({ module: hostDoc.module, procName, inProc, outsideProc, wrongModule }),
      );
      window.xlideBridge.debug.setDebugState('design');
    }

    // 7. Locals sentinel value dimming parity with Watch (#636)
    window.xlideBridge.shell.setLocals(true, 'VBAProject.ReadSQLData.test999', [
      { expression: 'bad', value: '<unavailable>', kind: 'Variant', depth: 0 },
      { expression: 'emptyMod', value: '<No Variables>', kind: '', depth: 1 },
    ]);
    const localsSentinels = [...document.querySelectorAll('#locals-table .watch-value-sentinel')].length;
    check(
      'Locals pane applies sentinel dimming to <unavailable> and <No Variables> rows',
      localsSentinels === 2,
      JSON.stringify({ localsSentinels }),
    );
    window.xlideBridge.shell.setLocals(false, null, []);

    // 8. Immediate Free-Edit mode: onPaneShown focuses #immediate-buffer and Evaluate in Immediate seeds it (#636)
    const immModeToggle = document.getElementById('immediate-mode-toggle');
    const immBuffer = document.getElementById('immediate-buffer');
    const wasFreeEdit = immModeToggle?.getAttribute('aria-pressed') === 'true';
    if (!wasFreeEdit) {
      immModeToggle?.click();
    }
    immBuffer.value = '? 1 + 1\\n2';
    window.xlideBridge.shell.debugPanels.handlers.evaluateInImmediate('myarray(0, 0)');
    check(
      'Evaluate in Immediate seeds and focuses #immediate-buffer in Free-Edit mode',
      immBuffer.value === '? 1 + 1\\n2\\n? myarray(0, 0)' && document.activeElement === immBuffer,
      JSON.stringify({ value: immBuffer.value, activeId: document.activeElement?.id }),
    );
    if (!wasFreeEdit) {
      immModeToggle?.click();
    }

    return { pass: checks.every((one) => one.ok), checks };
  } catch (err) {
    return { pass: false, checks: [{ name: 'uncaught', ok: false, detail: String(err?.stack ?? err) }] };
  }
})()`;

await runPageProbe({ label: "xlide-watch-panel", drive: DRIVE });
