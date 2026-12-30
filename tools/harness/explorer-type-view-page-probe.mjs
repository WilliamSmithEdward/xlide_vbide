// Drives the BUILT editor page (ui/editor/dist) in a headless browser and verifies the Explorer's
// Type view mode (#631): VBE-style type buckets (Microsoft Excel Objects / host-appropriate document
// objects, Forms, Modules, Class Modules), Tree behavior inside each group (sorting, procedures,
// UserForm Designer row, problem badges, filter matching), expand/collapse via mouse/keyboard/API,
// Collapse All, and auto-collapse following.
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
    const rows = () =>
      [...document.querySelectorAll('#sidebar-tree > *')].map((row) =>
        row.dataset.typeGroup
          ? 'type:' + row.dataset.typeGroup + ':' + (row.querySelector('.tree-folder-name')?.textContent?.trim() || '')
          : row.dataset.folder !== undefined
            ? 'folder:' + row.dataset.folder
            : row.dataset.designerModule
              ? 'designer:' + row.dataset.designerModule
              : row.dataset.component
                ? 'module:' + row.dataset.component
                : row.dataset.procModule
                  ? 'proc:' + (row.dataset.procName || row.textContent.trim())
                  : row.dataset.project
                    ? 'project:' + row.dataset.project
                    : 'other',
      );
    const depthOf = (selector) =>
      document.querySelector(selector)?.style.getPropertyValue('--tree-depth') || '0';

    const checks = [];
    const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

    await waitFor(() => document.querySelectorAll('.tab').length >= 2 && !!window.xlideUi, 15000);
    act('expandProject', { project: 'Book1.xlsm', open: true });
    await waitFor(() => rows().includes('module:Module1'));

    // 1. Tab bar shows Tree, Type, Folders in order and switching via tab/API works.
    const viewTabs = [...document.querySelectorAll('#explorer-views .explorer-view')];
    check(
      'Explorer header renders Tree, Type, and Folders tabs',
      viewTabs.map((t) => t.textContent?.trim()).join(',') === 'Tree,Type,Folders',
      viewTabs.map((t) => t.textContent?.trim()).join(','),
    );

    const switched = act('explorerView', { view: 'type' });
    check('explorerView accepts "type"', switched.did, switched.detail);
    const landed = await waitFor(() => state().explorer.view === 'type');
    check(
      'Type view activates and selects the Type tab',
      landed &&
        viewTabs[1].getAttribute('aria-selected') === 'true' &&
        viewTabs[0].getAttribute('aria-selected') === 'false' &&
        viewTabs[2].getAttribute('aria-selected') === 'false',
      { view: state().explorer.view, selected: viewTabs.map((t) => t.getAttribute('aria-selected')) },
    );

    // 2. Default demo host (unspecified) labels documents as "Document Objects", and '@Folder
    //    annotations on Module1/SalesRow do NOT turn into folder rows in Type view.
    const book1Rows = () => {
      const all = rows();
      const start = all.indexOf('project:Book1.xlsm');
      const end = all.indexOf('project:Book2.xlsm');
      return all.slice(start + 1, end < 0 ? undefined : end);
    };
    check(
      'Type view groups Book1 by component type regardless of @Folder annotations',
      book1Rows()
        .filter((r) => !r.startsWith('proc:'))
        .join(' ') ===
        'type:documents:Document Objects module:Sheet1 module:ThisWorkbook type:modules:Modules module:Module1 type:classModules:Class Modules module:SalesRow',
      book1Rows().join(' '),
    );
    check(
      'modules sit one level deeper under their type group and procedures sit at depth 1',
      depthOf('[data-component="Sheet1"]') === '1' &&
        depthOf('[data-component="Module1"]') === '1' &&
        depthOf('[data-proc-module="Module1"]') === '1',
      {
        sheet1: depthOf('[data-component="Sheet1"]'),
        module1: depthOf('[data-component="Module1"]'),
        proc: depthOf('[data-proc-module="Module1"]'),
      },
    );
    check(
      'problem badge remains rendered on Module1 inside Modules type group',
      document.querySelector('[data-component="Module1"] .tree-badge')?.textContent === '1',
      document.querySelector('[data-component="Module1"] .tree-badge')?.textContent ?? null,
    );

    // 3. Host-appropriate Document Objects labels across Excel, Word, PowerPoint, Access, plus Forms + Designer row.
    const sampleProjects = [
      {
        name: 'Book1.xlsm',
        components: [
          { name: 'Sheet1', kind: 100, caption: 'Dashboard' },
          { name: 'ThisWorkbook', kind: 100 },
          { name: 'frmEntry', kind: 3 },
          { name: 'Module1', kind: 1, folder: 'Sales.Import' },
          { name: 'AlphaMod', kind: 1 },
          { name: 'Module2', kind: 2, folder: 'sales' },
        ],
      },
      {
        name: 'Book2.xlsm',
        components: [
          { name: 'ThisWorkbook', kind: 100 },
          { name: 'Helpers', kind: 1 },
        ],
      },
    ];
    window.xlideBridge.shell.setProjects(sampleProjects, 'excel');
    await sleep(40);
    const excelDocLabel = document
      .querySelector('[data-type-group="documents"][data-type-group-project="Book1.xlsm"] .tree-folder-name')
      ?.textContent?.trim();
    check(
      'Excel host shows "Microsoft Excel Objects" and preserves Forms, Modules, Class Modules order',
      excelDocLabel === 'Microsoft Excel Objects' &&
        book1Rows()
          .filter((r) => !r.startsWith('proc:') && !r.startsWith('designer:'))
          .join(' ') ===
          'type:documents:Microsoft Excel Objects module:Sheet1 module:ThisWorkbook type:forms:Forms module:frmEntry type:modules:Modules module:AlphaMod module:Module1 type:classModules:Class Modules module:Module2',
      { excelDocLabel, rows: book1Rows() },
    );

    // Unfolding UserForm inside Forms type group shows Designer child row at depth 1.
    document.querySelector('[data-toggle="frmEntry"][data-in-project="Book1.xlsm"]').click();
    await waitFor(() => !!document.querySelector('[data-designer-module="frmEntry"]'));
    check(
      'UserForm inside Forms group unfolds its Designer child row at depth 1',
      book1Rows().includes('designer:frmEntry') &&
        depthOf('[data-designer-module="frmEntry"]') === '1',
      { hasDesigner: book1Rows().includes('designer:frmEntry'), depth: depthOf('[data-designer-module="frmEntry"]') },
    );

    // Snapshot reports typeGroups while preserving folders array intact.
    const snapBook1 = state().explorer.projects[0];
    check(
      'snapshot reports typeGroups metadata and preserves @Folder metadata',
      snapBook1.typeGroups.map((g) => g.id + ':' + g.label + ':' + g.modules).join(',') ===
        'documents:Microsoft Excel Objects:2,forms:Forms:1,modules:Modules:2,classModules:Class Modules:1' &&
        snapBook1.folders.map((f) => f.path).join(',') === 'Sales,Sales.Import',
      JSON.stringify({ typeGroups: snapBook1.typeGroups, folders: snapBook1.folders }),
    );

    // Verify Word, PowerPoint, and Access host document group labels.
    const hostLabels = {};
    for (const host of ['word', 'powerpoint', 'access', 'outlook']) {
      window.xlideBridge.shell.setProjects(sampleProjects, host);
      await sleep(20);
      hostLabels[host] =
        document
          .querySelector('[data-type-group="documents"][data-type-group-project="Book1.xlsm"] .tree-folder-name')
          ?.textContent?.trim() ?? null;
    }
    check(
      'Document Objects group adapts to Word, PowerPoint, Access, and Outlook hosts',
      hostLabels.word === 'Microsoft Word Objects' &&
        hostLabels.powerpoint === 'Microsoft PowerPoint Objects' &&
        hostLabels.access === 'Microsoft Access Class Objects' &&
        hostLabels.outlook === 'Microsoft Outlook Objects',
      hostLabels,
    );
    window.xlideBridge.shell.setProjects(sampleProjects, 'excel');
    await sleep(30);

    // 4. Expand / collapse by click, keyboard (ArrowLeft/ArrowRight/Enter), API, and Collapse All.
    const modGroup = () =>
      document.querySelector('[data-type-group="modules"][data-type-group-project="Book1.xlsm"]');
    modGroup().click();
    await sleep(30);
    check(
      'clicking a type group collapses it and shows module count badge',
      modGroup().getAttribute('aria-expanded') === 'false' &&
        modGroup().querySelector('.tree-kind')?.textContent === '2 modules' &&
        !book1Rows().includes('module:Module1'),
      { expanded: modGroup().getAttribute('aria-expanded'), text: modGroup().textContent },
    );

    // Keyboard ArrowRight expands collapsed type group and preserves focus.
    modGroup().focus();
    modGroup().dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true, cancelable: true }));
    await sleep(30);
    check(
      'ArrowRight expands collapsed type group and keeps focus on it',
      modGroup().getAttribute('aria-expanded') === 'true' &&
        document.activeElement === modGroup() &&
        book1Rows().includes('module:Module1'),
      { expanded: modGroup().getAttribute('aria-expanded'), active: document.activeElement?.dataset?.typeGroup },
    );

    // Keyboard ArrowLeft collapses expanded type group.
    modGroup().dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true, cancelable: true }));
    await sleep(30);
    check(
      'ArrowLeft collapses expanded type group',
      modGroup().getAttribute('aria-expanded') === 'false' && !book1Rows().includes('module:Module1'),
      modGroup().getAttribute('aria-expanded'),
    );

    // act('expandTypeGroup') opens it back cleanly and rejects absent groups.
    const reopened = act('expandTypeGroup', { project: 'Book1.xlsm', group: 'modules', open: true });
    const missingGroup = act('expandTypeGroup', { project: 'Book1.xlsm', group: 'designers', open: true });
    check(
      'expandTypeGroup opens existing group and refuses absent group',
      reopened.did && !missingGroup.did && book1Rows().includes('module:Module1'),
      { reopened, missingGroup },
    );

    // 5. Filter matching matches component name, sheet caption, AND type group label, without mutating collapse state.
    modGroup().click();
    await sleep(30);
    const filterInput = document.getElementById('explorer-filter');
    const setFilter = async (val) => {
      filterInput.value = val;
      filterInput.dispatchEvent(new Event('input', { bubbles: true }));
      await sleep(50);
    };

    // Match by type group label ("excel objects") reveals Sheet1 and ThisWorkbook under Microsoft Excel Objects.
    await setFilter('excel objects');
    check(
      'filter matches type group label ("excel objects") and shows grouped document matches',
      book1Rows().join(' ') ===
        'type:documents:Microsoft Excel Objects module:Sheet1 module:ThisWorkbook',
      book1Rows().join(' '),
    );

    // Match by module name inside a collapsed group forces group open temporarily.
    await setFilter('Module1');
    check(
      'filter forces collapsed type group open to display matching module',
      book1Rows()
        .filter((r) => !r.startsWith('proc:'))
        .join(' ') === 'type:modules:Modules module:Module1',
      book1Rows().join(' '),
    );

    // Clearing filter restores collapsed state of Modules group untouched.
    await setFilter('');
    check(
      'clearing filter restores pre-filter collapsed state of type groups',
      modGroup().getAttribute('aria-expanded') === 'false' && !book1Rows().includes('module:Module1'),
      modGroup().getAttribute('aria-expanded'),
    );

    // 6. Editor follow automatically expands a collapsed type group for the active module,
    //    and respects explorerFolderAutoCollapse = 'onEditorFollow'.
    // Switch away to Module2 (Class Modules) first so switching back to Module1 (Modules) is a real transition.
    act('activate', { module: 'Module2' });
    await waitFor(() => state().explorer.active === 'Module2');
    act('expandTypeGroup', { project: 'Book1.xlsm', group: 'modules', open: false });
    await sleep(30);
    act('activate', { module: 'Module1' });
    await waitFor(() => state().explorer.active === 'Module1');
    await sleep(40);
    check(
      'following an active module expands its collapsed type group',
      modGroup().getAttribute('aria-expanded') === 'true' && book1Rows().includes('module:Module1'),
      modGroup().getAttribute('aria-expanded'),
    );

    act('settings', { key: 'explorerFolderAutoCollapse', value: 'onEditorFollow' });
    await waitFor(() => state().settings.explorerFolderAutoCollapse === 'onEditorFollow');
    act('activate', { module: 'Module2' });
    await waitFor(() => state().explorer.active === 'Module2');
    await sleep(40);
    const groupsAfterFollow = state().explorer.projects[0].typeGroups;
    check(
      'onEditorFollow collapses sibling type groups when editor moves to another type bucket',
      groupsAfterFollow.find((g) => g.id === 'classModules')?.expanded === true &&
        groupsAfterFollow
          .filter((g) => g.id !== 'classModules')
          .every((g) => g.expanded === false),
      groupsAfterFollow,
    );
    act('settings', { key: 'explorerFolderAutoCollapse', value: 'keepOpen' });
    await waitFor(() => state().settings.explorerFolderAutoCollapse === 'keepOpen');

    // 7. Collapse All button folds open type groups and modules.
    act('expandTypeGroup', { project: 'Book1.xlsm', group: 'modules', open: true });
    document.querySelector('.explorer-collapse-btn').click();
    await sleep(40);
    check(
      'Collapse All folds expanded type groups and modules in Type view',
      state().explorer.projects[0].typeGroups.every((g) => !g.expanded) &&
        state().explorer.unfolded === null,
      state().explorer.projects[0].typeGroups,
    );

    // 8. Sort dropdown works across Tree, Type, and Folders views (both module and procedure order).
    const sortProjects = [
      {
        name: 'Book1.xlsm',
        components: [
          { name: 'ZetaSheet', kind: 100 },
          { name: 'AlphaSheet', kind: 100 },
          { name: 'BetaForm', kind: 3, folder: 'Mixed' },
          { name: 'Module1', kind: 1, folder: 'Mixed' },
          { name: 'AlphaClass', kind: 2, folder: 'Mixed' },
          { name: 'ZetaMod', kind: 1 },
        ],
      },
    ];
    window.xlideBridge.shell.setProjects(sortProjects, 'excel');
    act('expandProject', { project: 'Book1.xlsm', open: true });
    act('explorerView', { view: 'tree' });
    await waitFor(() => state().explorer.view === 'tree' && !!document.querySelector('[data-toggle="Module1"]'));
    document.querySelector('[data-toggle="Module1"]').click();
    await waitFor(() => rows().some((r) => r.startsWith('proc:')));

    const sortMatrix = {};
    for (const view of ['tree', 'type', 'folders']) {
      act('explorerView', { view });
      await waitFor(() => state().explorer.view === view);
      if (view === 'type') {
        for (const group of ['documents', 'forms', 'modules', 'classModules']) {
          act('expandTypeGroup', { project: 'Book1.xlsm', group, open: true });
        }
      }
      await sleep(30);
      sortMatrix[view] = {};
      for (const sort of ['code', 'name', 'kind', 'visibility']) {
        const select = document.getElementById('explorer-sort');
        select.value = sort;
        select.dispatchEvent(new Event('change', { bubbles: true }));
        await waitFor(() => state().explorer.sort === sort);
        await sleep(30);
        const cur = rows();
        sortMatrix[view][sort] = {
          items: cur.filter((r) => !r.startsWith('proc:') && !r.startsWith('project:')),
          procs: cur.filter((r) => r.startsWith('proc:')),
        };
      }
    }
    const expectedTypeSortItems =
      'type:documents:Microsoft Excel Objects module:AlphaSheet module:ZetaSheet type:forms:Forms module:BetaForm type:modules:Modules module:Module1 module:ZetaMod type:classModules:Class Modules module:AlphaClass';
    check(
      'Sort applies across Tree, Type, and Folders views for modules and unfolded procedures',
      sortMatrix.tree.code.items.join(' ') ===
        'module:AlphaSheet module:ZetaSheet module:BetaForm module:Module1 module:ZetaMod module:AlphaClass' &&
        sortMatrix.tree.name.items.join(' ') ===
          'module:AlphaClass module:AlphaSheet module:BetaForm module:Module1 module:ZetaMod module:ZetaSheet' &&
        sortMatrix.tree.code.procs.join(',') === 'proc:Recalculate,proc:Describe' &&
        sortMatrix.tree.name.procs.join(',') === 'proc:Describe,proc:Recalculate' &&
        sortMatrix.type.code.items.join(' ') === expectedTypeSortItems &&
        sortMatrix.type.name.items.join(' ') === expectedTypeSortItems &&
        sortMatrix.type.code.procs.join(',') === 'proc:Recalculate,proc:Describe' &&
        sortMatrix.type.name.procs.join(',') === 'proc:Describe,proc:Recalculate' &&
        sortMatrix.folders.code.items.join(' ') ===
          'folder:Mixed module:BetaForm module:Module1 module:AlphaClass module:AlphaSheet module:ZetaSheet module:ZetaMod' &&
        sortMatrix.folders.name.items.join(' ') ===
          'folder:Mixed module:AlphaClass module:BetaForm module:Module1 module:AlphaSheet module:ZetaMod module:ZetaSheet' &&
        sortMatrix.folders.code.procs.join(',') === 'proc:Recalculate,proc:Describe' &&
        sortMatrix.folders.name.procs.join(',') === 'proc:Describe,proc:Recalculate' &&
        sortMatrix.type.kind.procs.join(',') === 'proc:Recalculate,proc:Describe' &&
        sortMatrix.type.visibility.procs.length === 2,
      sortMatrix,
    );

    // 9. Outline header uses consistent two-line layout matching Explorer (Sort + actions on row 1, filter + module on row 2).
    const outlineTab = [...document.querySelectorAll('.panel-tab')].find((t) => t.dataset.panel === 'outline');
    if (outlineTab) outlineTab.click();
    await sleep(60);
    const oSortLabel = document.querySelector('#outline-actions .explorer-sort-label');
    const oSort = document.getElementById('outline-sort');
    const oExpand = document.getElementById('outline-expand-all');
    const oCollapse = document.getElementById('outline-collapse-all');
    const oFilter = document.getElementById('outline-filter');
    const oMod = document.getElementById('outline-module');
    const oRows = [...document.querySelectorAll('#outline-actions > .explorer-views-top')];
    const r0 = oSort?.getBoundingClientRect();
    const r1 = oFilter?.getBoundingClientRect();
    const rMod = oMod?.getBoundingClientRect();
    check(
      'Outline header renders two stacked rows with Sort label + dropdown + actions above filter + module',
      oRows.length === 2 &&
        oSortLabel?.textContent?.trim() === 'Sort' &&
        !!oSort &&
        !!oExpand &&
        !!oCollapse &&
        !!oFilter &&
        !!oMod &&
        r0 &&
        r1 &&
        r0.width > 60 &&
        r1.width > 60 &&
        r1.top >= r0.bottom - 1 &&
        (!rMod || rMod.width === 0 || Math.abs(rMod.top - r1.top) < 10),
      {
        rows: oRows.length,
        sortLabel: oSortLabel?.textContent?.trim() ?? null,
        sortRect: r0 ? { top: Math.round(r0.top), bottom: Math.round(r0.bottom), width: Math.round(r0.width) } : null,
        filterRect: r1 ? { top: Math.round(r1.top), bottom: Math.round(r1.bottom), width: Math.round(r1.width) } : null,
        modRect: rMod ? { top: Math.round(rMod.top), width: Math.round(rMod.width), text: oMod?.textContent } : null,
      },
    );

    return { pass: checks.every((one) => one.ok), checks };
  } catch (err) {
    return {
      pass: false,
      checks: [{ name: 'unhandled exception', ok: false, detail: String(err && err.stack ? err.stack : err) }],
    };
  }
})()`;

await runPageProbe({ label: "xlide-explorer-type-view", drive: DRIVE });
