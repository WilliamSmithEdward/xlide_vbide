// Drives the BUILT editor page (ui/editor/dist) in a headless browser against the demo transport
// to verify custom keyboard shortcuts for Monaco EditorAction2 commands, specifically Go to
// Definition (editor.action.revealDefinition) and Quick Fix (editor.action.quickFix), plus every
// editable command in HOTKEY_CATALOG (#588).
//
// Prints a JSON verdict {pass, checks} on stdout and exits nonzero when any check fails. NO
// BACKTICKS in the drive: it is spliced into a template literal.
import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  try {
  const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
  const waitFor = async (until, timeoutMs = 8000) => {
    for (let waited = 0; waited < timeoutMs; waited += 50) {
      if (until()) return true;
      await sleep(50);
    }
    return false;
  };

  await waitFor(() => document.querySelectorAll('.tab').length >= 1 && !!window.xlideUi, 15000);
  await sleep(300);

  const probe = window.xlideUi;
  const checks = [];
  const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

  const focusEditor = () => {
    const ta = document.querySelector('.monaco-editor .native-edit-context, .monaco-editor textarea');
    if (ta) ta.focus();
  };

  const pressKey = (init) => {
    const ev = new KeyboardEvent('keydown', { ...init, bubbles: true, cancelable: true });
    (document.activeElement || document.body).dispatchEvent(ev);
    return ev;
  };

  const openHotkeysAll = async () => {
    probe.act('closeDialogs');
    await sleep(20);
    probe.act('toolbar', { command: 'openHotkeys' });
    await waitFor(() => !!document.querySelector('#hotkeys-list'), 3000);
    const allTab = [...document.querySelectorAll('.hotkeys-tab')].find((t) =>
      /^all$/i.test((t.textContent || '').trim()),
    );
    if (allTab) allTab.click();
    await sleep(30);
  };

  const resetAllHotkeys = async () => {
    await openHotkeysAll();
    const reset = document.querySelector('#hotkeys-reset-all');
    if (reset && !reset.disabled) {
      reset.click();
      await sleep(30);
    }
    probe.act('closeDialogs');
    await sleep(20);
  };

  const bindHotkey = async (id, keyInit) => {
    await openHotkeysAll();
    const reset = document.querySelector('#hotkeys-reset-all');
    if (reset && !reset.disabled) {
      reset.click();
      await sleep(20);
    }
    const row = document.querySelector('#hotkeys-list [data-hotkey-id="' + id + '"]');
    const keyBtn = row?.querySelector('.hotkeys-key-btn');
    if (!keyBtn) {
      probe.act('closeDialogs');
      return null;
    }
    keyBtn.click();
    await sleep(20);
    document.dispatchEvent(new KeyboardEvent('keydown', { ...keyInit, bubbles: true, cancelable: true }));
    await sleep(25);
    const saved =
      document.querySelector('#hotkeys-list [data-hotkey-id="' + id + '"] kbd')?.textContent?.trim() ??
      null;
    probe.act('closeDialogs');
    await sleep(20);
    return saved;
  };

  // 1. Bind Go to Definition (editor.action.revealDefinition) to Ctrl+Alt+D and verify real navigation.
  const boundDef = await bindHotkey('editor.action.revealDefinition', {
    key: 'd',
    code: 'KeyD',
    ctrlKey: true,
    altKey: true,
  });
  check('binds Go to Definition to Ctrl+Alt+D in Keyboard Shortcuts modal', boundDef === 'Ctrl+Alt+D', boundDef);

  // Place caret on Banner usage at Module1 line 18 (declared on line 5).
  probe.act('select', { clear: 1, line: 18, column: 22 });
  await sleep(30);
  focusEditor();

  // Displaced default Shift+F2 must be suppressed and must not navigate.
  const displacedShiftF2 = pressKey({ key: 'F2', code: 'F2', keyCode: 113, shiftKey: true });
  await sleep(120);
  check(
    'displaced default Shift+F2 is suppressed while remapped',
    displacedShiftF2.defaultPrevented && probe.state().focus.line === 18,
    { defaultPrevented: displacedShiftF2.defaultPrevented, line: probe.state().focus.line },
  );

  // Custom Ctrl+Alt+D must navigate to Banner declaration on line 5.
  const customDef = pressKey({ key: 'd', code: 'KeyD', keyCode: 68, ctrlKey: true, altKey: true });
  const jumpedLocal = await waitFor(() => probe.state().focus.line === 5, 3000);
  check(
    'custom Ctrl+Alt+D navigates Go to Definition to Banner declaration on line 5',
    customDef.defaultPrevented && jumpedLocal && probe.state().focus.line === 5,
    { defaultPrevented: customDef.defaultPrevented, focus: probe.state().focus },
  );

  // 2. Bind Go to Definition to F12 (Monaco default chord) and verify it navigates cleanly.
  const boundF12 = await bindHotkey('editor.action.revealDefinition', {
    key: 'F12',
    code: 'F12',
    keyCode: 123,
  });
  check('binds Go to Definition to F12 in Keyboard Shortcuts modal', boundF12 === 'F12', boundF12);

  probe.act('select', { clear: 1, line: 18, column: 22 });
  await sleep(30);
  focusEditor();
  const customF12 = pressKey({ key: 'F12', code: 'F12', keyCode: 123 });
  const jumpedF12 = await waitFor(() => probe.state().focus.line === 5, 3000);
  check(
    'custom F12 navigates Go to Definition to line 5',
    customF12.defaultPrevented && jumpedF12 && probe.state().focus.line === 5,
    { defaultPrevented: customF12.defaultPrevented, focus: probe.state().focus },
  );

  // 3. Reset to default and verify Shift+F2 works again.
  await resetAllHotkeys();
  probe.act('select', { clear: 1, line: 18, column: 22 });
  await sleep(30);
  focusEditor();
  pressKey({ key: 'F2', code: 'F2', keyCode: 113, shiftKey: true });
  const jumpedDefault = await waitFor(() => probe.state().focus.line === 5, 3000);
  check(
    'resetting shortcuts restores Shift+F2 Go to Definition navigation',
    jumpedDefault && probe.state().focus.line === 5,
    probe.state().focus,
  );

  // 4. Bind Quick Fix (editor.action.quickFix, also EditorAction2) to Ctrl+Alt+Q and verify dispatch.
  const boundQf = await bindHotkey('editor.action.quickFix', {
    key: 'q',
    code: 'KeyQ',
    ctrlKey: true,
    altKey: true,
  });
  check('binds Quick Fix to Ctrl+Alt+Q in Keyboard Shortcuts modal', boundQf === 'Ctrl+Alt+Q', boundQf);

  probe.act('select', { clear: 1, line: 11, column: 9 });
  await sleep(30);
  focusEditor();
  const displacedCtrlDot = pressKey({ key: '.', code: 'Period', ctrlKey: true });
  check(
    'displaced default Ctrl+. is suppressed while Quick Fix is remapped',
    displacedCtrlDot.defaultPrevented,
    displacedCtrlDot.defaultPrevented,
  );
  const customQf = pressKey({ key: 'q', code: 'KeyQ', ctrlKey: true, altKey: true });
  check(
    'custom Ctrl+Alt+Q handles Quick Fix dispatch cleanly',
    customQf.defaultPrevented,
    customQf.defaultPrevented,
  );
  pressKey({ key: 'Escape', code: 'Escape' });

  // 5. Sweep EVERY editable command in HOTKEY_CATALOG to guarantee no other EditorAction2 command silently drops.
  await openHotkeysAll();
  const allEditableIds = [...document.querySelectorAll('#hotkeys-list [data-hotkey-id]')]
    .filter((row) => !!row.querySelector('.hotkeys-key-btn'))
    .map((row) => row.dataset.hotkeyId);
  probe.act('closeDialogs');
  await sleep(20);

  const failedIds = [];
  for (const id of allEditableIds) {
    await bindHotkey(id, { key: 'm', code: 'KeyM', ctrlKey: true, altKey: true });
    focusEditor();
    const ev = pressKey({ key: 'm', code: 'KeyM', ctrlKey: true, altKey: true });
    if (!ev.defaultPrevented) {
      failedIds.push(id);
    }
    probe.act('closeDialogs');
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true, cancelable: true }));
    await sleep(8);
  }
  await resetAllHotkeys();

  check(
    'all editable commands in HOTKEY_CATALOG execute on custom shortcuts',
    allEditableIds.length >= 80 && failedIds.length === 0,
    { total: allEditableIds.length, failedIds },
  );

  return { pass: checks.every((one) => one.ok), checks };
  } catch (err) {
    return {
      pass: false,
      checks: [{ name: 'unhandled exception', ok: false, detail: String(err && err.stack ? err.stack : err) }],
    };
  }
})()`;

await runPageProbe({ label: "xlide-custom-hotkeys", drive: DRIVE });
