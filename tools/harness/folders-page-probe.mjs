// Drives the BUILT editor page (ui/editor/dist) in a headless browser and walks the explorer's
// FOLDER LAYOUT against the page's demo transport (#23).
//
// The demo's Book1 carries two annotated modules - Module1 in "Sales.Import", SalesRow in
// "sales" - and two at the root, which is enough to ask everything the layout promises: the two
// tabs, the folders drawn before the modules, one folder for two spellings, one level of indent
// per folder, a folder that folds and says what it hides, the api that opens it again, the
// follow that unfolds a folded folder when the module being edited is inside it, the flat tree
// back on the other tab, and the caret's mark on the procedure row beneath the unfolded module.
//
// Prints a JSON verdict {pass, checks} on stdout and exits nonzero when any check fails.
// Everything goes through `xlideUi.act` and `xlideUi.state`, so the api a script would use is
// what is under test here alongside the feature. NO BACKTICKS in the drive: it is spliced into
// a template literal.

import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
  const act = (name, args) => window.xlideUi.act(name, args ?? {});
  const state = () => window.xlideUi.state();
  const tabs = () => [...document.querySelectorAll('.tab')].map((tab) => tab.dataset.module);
  const rows = () => [...document.querySelectorAll('#sidebar-tree > *')].map((row) =>
    row.dataset.folder !== undefined ? 'folder:' + row.dataset.folder
      : row.dataset.component ? 'module:' + row.dataset.component
      : row.dataset.procModule ? 'proc:' + row.textContent.trim()
      : row.dataset.project ? 'project:' + row.dataset.project
      : 'other');
  const depthOf = (selector) => document.querySelector(selector)?.style.getPropertyValue('--tree-depth') || '0';
  const waitFor = async (what, until) => {
    for (let waited = 0; waited < 10000; waited += 100) {
      if (until()) return true;
      await sleep(100);
    }
    return false;
  };

  const checks = [];
  const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

  // The demo publishes the tree a beat after load; nothing below means anything until it has.
  await waitFor('tabs', () => tabs().length >= 2);
  act('expandProject', { project: 'Book1.xlsm', open: true });
  await waitFor('rows', () => rows().includes('module:Module1'));

  // ---- the tabs ----
  const tabsDrawn = [...document.querySelectorAll('#explorer-views .explorer-view')];
  check('three layout tabs sit above the tree: Tree, Type, Folders (#631)',
    tabsDrawn.map((tab) => tab.textContent).join(',') === 'Tree,Type,Folders', tabsDrawn.map((tab) => tab.textContent).join(','));
  check('the tree layout is the one showing and its tab says so',
    state().explorer.view === 'tree' && tabsDrawn[0].getAttribute('aria-selected') === 'true',
    state().explorer.view + ' / ' + tabsDrawn[0].getAttribute('aria-selected'));
  check('the flat tree draws no folder rows', !rows().some((row) => row.startsWith('folder:')), rows().join(' '));
  check('the folders exist as data whichever layout is showing',
    state().explorer.projects[0].folders.map((one) => one.path).join(',') === 'Sales,Sales.Import',
    JSON.stringify(state().explorer.projects[0].folders));

  // ---- switching by the api, which is a settings change echoed back ----
  const asked = act('explorerView', { view: 'folders' });
  check('explorerView asks for the layout', asked.did, asked.detail);
  check('the folder layout lands on the echo', await waitFor('view', () => state().explorer.view === 'folders'), state().explorer.view);
  check('the Folders tab is now the selected one',
    tabsDrawn[2].getAttribute('aria-selected') === 'true' && tabsDrawn[0].getAttribute('aria-selected') === 'false');

  // ---- the shape ----
  const book1 = () => {
    const all = rows();
    const start = all.indexOf('project:Book1.xlsm');
    const end = all.indexOf('project:Book2.xlsm');
    return all.slice(start + 1, end < 0 ? undefined : end);
  };
  check('folders come first, parents before children, then the root modules by kind',
    book1().filter((row) => !row.startsWith('proc:')).join(' ')
      === 'folder:Sales folder:Sales.Import module:Module1 module:SalesRow module:Sheet1 module:ThisWorkbook',
    book1().join(' '));
  check('two spellings of one folder are one folder, spelled as the first module spelled it',
    document.querySelectorAll('[data-folder]').length === 2
      && document.querySelector('[data-folder="Sales"] .tree-folder-name').textContent === 'Sales');
  check('a module sits one level deeper per folder above it',
    depthOf('[data-component="Module1"]') === '2' && depthOf('[data-component="SalesRow"]') === '1'
      && depthOf('[data-component="Sheet1"]') === '0' && depthOf('[data-folder="Sales.Import"]') === '1',
    [depthOf('[data-component="Module1"]'), depthOf('[data-component="SalesRow"]'), depthOf('[data-component="Sheet1"]')].join(','));
  check('a folder row carries the annotation that makes it, as its tooltip',
    document.querySelector('[data-folder="Sales.Import"]').title === '\\'@Folder("Sales.Import")',
    document.querySelector('[data-folder="Sales.Import"]').title);
  check('the module rows keep the attributes the flat tree gives them',
    document.querySelector('[data-component="Module1"]').dataset.inProject === 'Book1.xlsm'
      && document.querySelector('[data-component="Module1"]').dataset.kind === '1');

  // ---- folding ----
  document.querySelector('[data-folder="Sales"]').click();
  await sleep(50);
  check('clicking a folder folds it and everything under it',
    !rows().includes('folder:Sales.Import') && !rows().includes('module:Module1') && !rows().includes('module:SalesRow'),
    rows().join(' '));
  check('a folded folder says how many modules it hides',
    document.querySelector('[data-folder="Sales"] .tree-kind')?.textContent === '2 modules'
      && document.querySelector('[data-folder="Sales"]').getAttribute('aria-expanded') === 'false',
    document.querySelector('[data-folder="Sales"]')?.textContent);
  check('the snapshot says which folders are shut',
    JSON.stringify(state().explorer.projects[0].folders) === JSON.stringify([
      { path: 'Sales', expanded: false, modules: 2 }, { path: 'Sales.Import', expanded: true, modules: 1 }]),
    JSON.stringify(state().explorer.projects[0].folders));

  const reopened = act('expandFolder', { project: 'Book1.xlsm', path: 'sales', open: true });
  check('expandFolder opens it again, by path without regard to case', reopened.did && rows().includes('module:Module1'), reopened.detail);
  const missing = act('expandFolder', { project: 'Book1.xlsm', path: 'Nowhere', open: true });
  check('and says so for a folder that does not exist', !missing.did, missing.detail);

  // ---- the follow ----
  // Default explorerFolderAutoCollapse is "keepOpen" (#562): moving to Module2 at the root leaves
  // Sales open instead of collapsing sibling folders.
  act('activate', { module: 'Module2' });
  await waitFor('active', () => state().explorer.active === 'Module2');
  check('default keepOpen leaves sibling folders expanded when activating a module outside them (#562)',
    rows().includes('module:Module1') && state().explorer.projects[0].folders.every((one) => one.expanded),
    JSON.stringify(state().explorer.projects[0].folders));

  // Manual folder fold, then returning to Module1 still opens ancestor folders needed to show it.
  act('expandFolder', { project: 'Book1.xlsm', path: 'Sales', open: false });
  act('activate', { module: 'Module1' });
  await waitFor('active', () => state().explorer.active === 'Module1');
  check('following the editor into a folded folder opens the folders above the module',
    rows().includes('module:Module1') && state().explorer.projects[0].folders.every((one) => one.expanded),
    rows().join(' '));

  // onEditorFollow (#562): automatic editor follow collapses non-ancestor folders while manual
  // folder clicks keep sibling folders open.
  act('settings', { key: 'explorerFolderAutoCollapse', value: 'onEditorFollow' });
  await waitFor('onEditorFollow', () => state().settings.explorerFolderAutoCollapse === 'onEditorFollow');
  act('activate', { module: 'Module2' });
  await waitFor('active', () => state().explorer.active === 'Module2');
  check('onEditorFollow collapses non-ancestor folders when editor follows another module (#562)',
    state().explorer.projects[0].folders.every((one) => !one.expanded),
    JSON.stringify(state().explorer.projects[0].folders));
  // Manually expanding Sales in onEditorFollow keeps Sales open when clicked directly
  document.querySelector('[data-folder="Sales"]').click();
  await sleep(50);
  check('onEditorFollow allows manually expanding a folder without collapsing it',
    state().explorer.projects[0].folders.find((one) => one.path === 'Sales')?.expanded === true,
    JSON.stringify(state().explorer.projects[0].folders));
  // Manually clicking a root module NAME (Sheet1) in Explorer under onEditorFollow keeps Sales open
  // even after the host echoes setModules -> setActive (#562).
  act('expandFolder', { project: 'Book1.xlsm', path: 'Sales.Import', open: true });
  document.querySelector('button.tree-item[data-component="Sheet1"][data-in-project="Book1.xlsm"]').click();
  await waitFor('Sheet1 active after manual click', () => state().explorer.active === 'Sheet1');
  await sleep(150);
  check('onEditorFollow keeps sibling folders open after manual module-name click in Explorer (#562)',
    state().explorer.projects[0].folders.every((one) => one.expanded),
    JSON.stringify(state().explorer.projects[0].folders));
  // Manually clicking a module CARET (Module1) in Explorer under onEditorFollow also keeps sibling folders open.
  document.querySelector('[data-toggle="Module1"][data-in-project="Book1.xlsm"]').click();
  await sleep(150);
  check('onEditorFollow keeps sibling folders open after manual module-caret click (#562)',
    state().explorer.projects[0].folders.every((one) => one.expanded) && state().explorer.unfolded?.module === 'Module1',
    JSON.stringify(state().explorer.projects[0].folders));
  act('settings', { key: 'explorerFolderAutoCollapse', value: 'keepOpen' });
  await waitFor('keepOpen', () => state().settings.explorerFolderAutoCollapse === 'keepOpen');
  act('activate', { module: 'Module1' });
  await waitFor('active', () => state().explorer.active === 'Module1');
  check('and the accordion unfolds the module there, under its folder',
    state().explorer.unfolded?.module === 'Module1' && rows().indexOf('proc:RecalculateSub') > rows().indexOf('module:Module1'),
    rows().join(' '));
  check('the procedure rows sit one level deeper than their module',
    depthOf('[data-proc-module="Module1"]') === '2', depthOf('[data-proc-module="Module1"]'));

  // ---- the caret's mark ----
  // Line 10 is Sub Recalculate's header; line 3 is Option Explicit's neighbour, in no procedure.
  act('select', { startLine: 12 });
  await sleep(50);
  const bar = () => document.getElementById('status-procedure').textContent;
  check('the status bar names the procedure the caret is in', bar() === 'Sub Recalculate', bar());
  check('and the snapshot reads the same', state().statusProcedure === 'Sub Recalculate', state().statusProcedure);
  const marked = () => [...document.querySelectorAll('.tree-proc.current')].map((row) => row.textContent.trim());
  check('the tree marks that procedure\\'s row, and only it',
    marked().join(',') === 'RecalculateSub' && document.querySelector('.tree-proc.current').getAttribute('aria-current') === 'location',
    marked().join(','));
  check('the snapshot names the marked row',
    state().explorer.currentProcedure?.name === 'Recalculate' && state().explorer.currentProcedure?.module === 'Module1',
    JSON.stringify(state().explorer.currentProcedure));
  act('select', { startLine: 3 });
  await sleep(50);
  check('above the first procedure the bar says (Declarations) and no row is marked',
    bar() === '(Declarations)' && marked().length === 0, bar() + ' / ' + marked().join(','));
  act('select', { startLine: 44 });
  await sleep(50);
  check('a later procedure moves the mark', bar() === 'Function Describe' && marked().join(',') === 'DescribeFunction', bar());

  // ---- back to the flat tree ----
  act('explorerView', { view: 'tree' });
  check('the tree layout comes back on the echo', await waitFor('view', () => state().explorer.view === 'tree'), state().explorer.view);
  check('and draws the flat list again, no folders, no indent',
    !rows().some((row) => row.startsWith('folder:')) && depthOf('[data-component="Module1"]') === '0'
      && book1().filter((row) => !row.startsWith('proc:')).join(' ') === 'module:Sheet1 module:ThisWorkbook module:Module1 module:SalesRow',
    book1().join(' '));
  check('the mark survives the layout', marked().join(',') === 'DescribeFunction', marked().join(','));
  const refused = act('explorerView', { view: 'sideways' });
  check('a layout that does not exist is refused', !refused.did, refused.detail);

  // ---- explorerModuleAutoCollapse (#579): always / onEditorFollow / keepOpen ----
  const unfoldedNames = () => (state().explorer.unfoldedModules ?? []).map((one) => one.module);
  check('default explorerModuleAutoCollapse is always (single-module accordion)',
    state().settings.explorerModuleAutoCollapse === 'always' && unfoldedNames().length <= 1,
    state().settings.explorerModuleAutoCollapse + ' / ' + unfoldedNames().join(','));

  // onEditorFollow: manual chevron/module clicks keep multiple modules expanded; editor follow collapses others.
  act('settings', { key: 'explorerModuleAutoCollapse', value: 'onEditorFollow' });
  await waitFor('module onEditorFollow', () => state().settings.explorerModuleAutoCollapse === 'onEditorFollow');
  document.querySelector('[data-toggle="SalesRow"][data-in-project="Book1.xlsm"]').click();
  await waitFor('Module1 and SalesRow both unfolded', () =>
    unfoldedNames().includes('Module1') && unfoldedNames().includes('SalesRow'));
  check('onEditorFollow keeps Module1 open when manually expanding SalesRow chevron (#579)',
    unfoldedNames().includes('Module1') && unfoldedNames().includes('SalesRow'),
    unfoldedNames().join(','));
  // Manual click on a module row in Explorer also preserves previously unfolded modules.
  document.querySelector('button.tree-item[data-component="Sheet1"][data-in-project="Book1.xlsm"]').click();
  await waitFor('Sheet1 active and unfolded', () =>
    state().explorer.active === 'Sheet1' && unfoldedNames().includes('Sheet1'));
  await sleep(120);
  check('onEditorFollow keeps previously expanded modules open after manual Explorer click (#579)',
    unfoldedNames().includes('Module1') && unfoldedNames().includes('SalesRow') && unfoldedNames().includes('Sheet1'),
    unfoldedNames().join(','));
  // Editor follow (tab switch via activate) collapses other modules and unfolds the active one.
  act('activate', { module: 'Module2' });
  await waitFor('Module2 active and sole unfolded', () =>
    state().explorer.active === 'Module2' && unfoldedNames().length === 1 && unfoldedNames()[0] === 'Module2');
  check('onEditorFollow collapses other modules when editor follows a tab switch (#579)',
    unfoldedNames().length === 1 && unfoldedNames()[0] === 'Module2',
    unfoldedNames().join(','));

  // keepOpen: both editor follow and manual clicks expand without collapsing others.
  act('settings', { key: 'explorerModuleAutoCollapse', value: 'keepOpen' });
  await waitFor('module keepOpen', () => state().settings.explorerModuleAutoCollapse === 'keepOpen');
  act('activate', { module: 'Module1' });
  await waitFor('Module2 and Module1 both unfolded on editor follow', () =>
    unfoldedNames().includes('Module2') && unfoldedNames().includes('Module1'));
  document.querySelector('[data-toggle="SalesRow"][data-in-project="Book1.xlsm"]').click();
  await waitFor('SalesRow unfolded beside Module1 and Module2', () => unfoldedNames().includes('SalesRow'));
  check('keepOpen auto-expands on editor follow without collapsing previously expanded modules (#579)',
    unfoldedNames().includes('Module1') && unfoldedNames().includes('Module2') && unfoldedNames().includes('SalesRow')
      && rows().includes('proc:RecalculateSub'),
    unfoldedNames().join(','));

  // Active procedure caret mark works cleanly while multiple modules are expanded, and clicking one
  // chevron collapses only that module.
  act('select', { startLine: 12 });
  await sleep(50);
  check('caret mark highlights only the active procedure when multiple modules are expanded (#579)',
    marked().join(',') === 'RecalculateSub',
    marked().join(','));
  document.querySelector('[data-toggle="SalesRow"][data-in-project="Book1.xlsm"]').click();
  await waitFor('SalesRow collapsed alone', () => !unfoldedNames().includes('SalesRow'));
  check('toggling one expanded module chevron collapses only that module (#579)',
    unfoldedNames().includes('Module1') && unfoldedNames().includes('Module2') && !unfoldedNames().includes('SalesRow'),
    unfoldedNames().join(','));

  // Collapse All button folds every expanded module even in keepOpen mode.
  document.querySelector('.explorer-collapse-btn').click();
  await waitFor('all modules collapsed by Collapse All', () => unfoldedNames().length === 0);
  check('Collapse All button folds all expanded modules even under keepOpen (#579)',
    unfoldedNames().length === 0 && state().explorer.unfolded === null,
    unfoldedNames().join(','));

  // Switching back to always trims multiple expanded modules down to one immediately.
  act('expandProject', { project: 'Book1.xlsm', open: true });
  await waitFor('Book1 expanded again', () => rows().includes('module:Module1'));
  document.querySelector('[data-toggle="Module1"][data-in-project="Book1.xlsm"]').click();
  await waitFor('Module1 re-unfolded', () => unfoldedNames().includes('Module1'));
  document.querySelector('[data-toggle="SalesRow"][data-in-project="Book1.xlsm"]').click();
  await waitFor('Module1 and SalesRow expanded again', () => unfoldedNames().length === 2);
  act('settings', { key: 'explorerModuleAutoCollapse', value: 'always' });
  await waitFor('switching back to always trims to single accordion', () =>
    state().settings.explorerModuleAutoCollapse === 'always' && unfoldedNames().length === 1);
  check('switching back to always collapses multiple expanded modules down to one (#579)',
    unfoldedNames().length === 1 && unfoldedNames()[0] === 'Module1',
    unfoldedNames().join(','));

  return { pass: checks.every((one) => one.ok), checks };
})()`;

await runPageProbe({ label: "xlide-folders", drive: DRIVE });
