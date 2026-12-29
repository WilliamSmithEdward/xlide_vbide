// Break-mode deferred editing & Edit-and-Continue verification (#71, #607) in a real Excel host.
import { open, wait, waitFor } from './xlide-api.mjs';

const api = await open({ pid: Number(process.argv[2]) });
const phase = process.argv[3] ?? 'safe';
await waitFor('the disposable procedure to stop', async () =>
  (await api.state()).debugMode === 'break', { budgetMs: 30000 });
const original = await api.native();
if (original.activeModule !== 'Issue71Probe')
  throw new Error(`Stopped in ${original.activeModule}, not Issue71Probe`);

if (phase === 'reset') {
  // Add a structural edit (new Sub) while paused: writeback must stay deferred with ZERO popup while typing.
  const pending = await api.ask(`(() => {
    const model = window.xlideBridge.workspace.activeEditor()?.getModel();
    const old = model?.getValue();
    if (!old?.includes('Debug.Print 100')) return old;
    model.setValue(old + '\\r\\n\\r\\nPublic Sub BreakModeExtra()\\r\\nEnd Sub');
    return model.getValue();
  })()`);
  if (!pending?.includes('BreakModeExtra')) throw new Error(`Structural edit missing: ${pending}`);
  await wait(800);
  if (await api.ask(`!!document.getElementById('break-edit-backdrop')`))
    throw new Error('Reset modal interrupted typing while paused (#607)');
  if ((await api.state()).debugMode !== 'break') throw new Error('Structural edit reset VBA without consent');
  if ((await api.native({ text: true })).nativeText?.includes('BreakModeExtra'))
    throw new Error('Structural edit reached VBA before Reset');

  // Switching tabs must also preserve deferred edits with ZERO popup.
  await api.ask(`window.xlideBridge.activateModule('CleanModule')`);
  await waitFor('another module to open', async () =>
    (await api.state()).shownModule === 'CleanModule', { budgetMs: 5000 });
  await api.ask(`window.xlideBridge.activateModule('Issue71Probe')`);
  await waitFor('the pending module to reopen', async () =>
    (await api.state()).shownModule === 'Issue71Probe', { budgetMs: 5000 });
  const reopened = await api.ask(`window.xlideBridge.workspace.activeEditor()?.getModel()?.getValue()`);
  if (!reopened?.includes('BreakModeExtra'))
    throw new Error(`Deferred edit disappeared after tab switch: ${reopened}`);
  if (await api.ask(`!!document.getElementById('break-edit-backdrop')`))
    throw new Error('Reset modal appeared on tab switch (#607)');

  // Pressing Run (F5) is the moment the Reset modal appears.
  const run = await api.command('run');
  if (run.ran || (await api.state()).debugMode !== 'break')
    throw new Error(`Run used stale code while a structural edit was deferred: ${JSON.stringify(run)}`);
  await waitFor('the reset choice to appear on Run', async () =>
    await api.ask(`!!document.getElementById('break-edit-backdrop')`), { budgetMs: 10000 });
  const spacing = await api.ask(`(() => {
    const card = document.getElementById('break-edit-card');
    const buttons = card?.querySelector('.modal-buttons');
    return { padding: parseFloat(getComputedStyle(card).paddingLeft),
      buttonGap: parseFloat(getComputedStyle(buttons).marginTop) };
  })()`);
  if (spacing.padding < 16 || spacing.buttonGap < 12)
    throw new Error(`Reset dialog content is crowded: ${JSON.stringify(spacing)}`);

  // Clicking Keep Debugging allows uninterrupted further typing.
  await api.ask(`document.querySelector('#break-edit-card .modal-button.primary')?.click()`);
  await api.ask(`(() => {
    const model = window.xlideBridge.workspace.activeEditor()?.getModel();
    model.setValue(model.getValue().replace('BreakModeExtra', 'BreakModeExtra2'));
  })()`);
  await wait(800);
  if (await api.ask(`!!document.getElementById('break-edit-backdrop')`))
    throw new Error('Reset modal popped up again while typing after Keep Debugging (#607)');

  // Pressing Run again asks once more; Reset and Apply resets VBA and flushes the deferred edit.
  await api.command('run');
  await waitFor('the reset choice to reappear on Run', async () =>
    await api.ask(`!!document.getElementById('break-edit-backdrop')`), { budgetMs: 10000 });
  await api.ask(`document.querySelector('#break-edit-card .modal-button:not(.primary)')?.click()`);
  await waitFor('Reset to apply retained code', async () =>
    (await api.state()).debugMode === 'design'
      && (await api.native({ text: true })).nativeText?.includes('BreakModeExtra2'),
  { budgetMs: 10000 });
  console.log('PASS: deferred structural edit stayed silent during typing/tab-switch, prompted on Run, and applied on Reset.');
  process.exit(0);
}

const edited = await api.ask(`(() => {
  const model = window.xlideBridge.workspace.activeEditor()?.getModel();
  if (!model) return null;
  const old = model.getValue();
  if (!old.includes('Debug.Print 2')) return old;
  model.setValue(old.replace('Debug.Print 1', 'Debug.Print 10').replace('Debug.Print 2', 'Debug.Print 100'));
  return model.getValue();
})()`);
if (!edited?.includes('Debug.Print 100'))
  throw new Error(`The XLIDE editor did not accept the edit: ${edited}`);

await wait(600);
if ((await api.state()).debugMode !== 'break')
  throw new Error('Editing a statement while paused reset the debugger');

await api.ask(`(() => {
  const model = window.xlideBridge.workspace.activeEditor()?.getModel();
  model.setValue(model.getValue().replace('Debug.Print 100', 'Debug.Print 200\\n    Debug.Print 100'));
})()`);
await api.ask(`(() => {
  const model = window.xlideBridge.workspace.activeEditor()?.getModel();
  model.setValue(model.getValue().split(/\\r?\\n/).filter(line => !line.includes('Debug.Print 200')).join('\\r\\n'));
})()`);

await api.ask(`window.xlideBridge.activateModule('CleanModule')`);
await waitFor('another module to open', async () =>
  (await api.state()).shownModule === 'CleanModule', { budgetMs: 5000 });
await api.ask(`window.xlideBridge.activateModule('Issue71Probe')`);
await waitFor('the edited module to reopen', async () =>
  (await api.state()).shownModule === 'Issue71Probe', { budgetMs: 5000 });
const reopened = await api.ask(`window.xlideBridge.workspace.activeEditor()?.getModel()?.getValue()`);
if (!reopened?.includes('Debug.Print 100') || reopened.includes('Debug.Print 2'))
  throw new Error(`The edit reverted after switching modules: ${reopened}`);

// Pressing Run (F5) commits the deferred Edit-and-Continue edits and runs the updated code!
const ran = await api.command('run');
if (!ran.ran) throw new Error(`Continue was refused: ${JSON.stringify(ran)}`);
await waitFor('the changed statement to execute', async () => {
  const output = (await api.immediate()).text ?? '';
  return /(?:^|\r?\n)\s*100\s*(?:\r?\n|$)/.test(output);
}, { budgetMs: 10000 });
const output = (await api.immediate()).text ?? '';
if (/(?:^|\r?\n)\s*2\s*(?:\r?\n|$)/.test(output))
  throw new Error(`The old statement also executed: ${output}`);
await waitFor('the first run to finish', async () =>
  (await api.state()).debugMode === 'design', { budgetMs: 10000 });
console.log('PASS: deferred Edit-and-Continue statements survived tab switch, flushed on Continue, and executed.');
