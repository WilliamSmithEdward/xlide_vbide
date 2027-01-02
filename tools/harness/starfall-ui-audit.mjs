// Headless UI/UX regression probe for the StarfallCSS migration (#513).
//
// Audits computed StarfallCSS token resolution, modal inset padding (>= 16px per AGENTS.md),
// single-line truncation, and zero page errors across Dark, Light, High Contrast Dark,
// High Contrast Light, and Royal Blue themes.
//
// Prints a JSON verdict {pass, checks} on stdout and exits nonzero on failure.

import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
  const act = (name, args) => window.xlideUi.act(name, args ?? {});
  const checks = [];
  const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

  const tabs = () => [...document.querySelectorAll('.tab')];
  for (let waited = 0; tabs().length < 2 && waited < 20000; waited += 200) await sleep(200);

  // 1. Verify StarfallCSS semantic token bridge AND actual painted html/body/code-bar surfaces
  //    resolve to XLIDE's live theme ground across 5 themes (catching any unlayered OS dark/light overrides).
  const expectedGrounds = [
    ['dark', '#1e1e1e', 'rgb(30, 30, 30)'],
    ['light', '#ffffff', 'rgb(255, 255, 255)'],
    ['high-contrast-dark', '#000000', 'rgb(0, 0, 0)'],
    ['high-contrast-light', '#ffffff', 'rgb(255, 255, 255)'],
    ['royal-blue', '#0b1f3d', 'rgb(11, 31, 61)'],
  ];
  for (const [theme, expectedBg, expectedRgb] of expectedGrounds) {
    act('settings', { key: 'theme', value: theme });
    await sleep(60);
    const rootStyle = getComputedStyle(document.documentElement);
    const bodyStyle = getComputedStyle(document.body);
    const codeBar = document.querySelector('.code-bar');
    const codeBarBg = codeBar ? getComputedStyle(codeBar).backgroundColor : null;
    const sfBg = rootStyle.getPropertyValue('--sf-color-bg').trim().toLowerCase();
    const sfText = rootStyle.getPropertyValue('--sf-color-text').trim();
    const sfPrimary = rootStyle.getPropertyValue('--sf-color-primary').trim();
    const sfAccent = rootStyle.getPropertyValue('--sf-color-accent').trim();
    const htmlBg = rootStyle.backgroundColor;
    const bodyBg = bodyStyle.backgroundColor;
    const ok =
      sfBg === expectedBg
      && htmlBg === expectedRgb
      && bodyBg === expectedRgb
      && (!codeBar || codeBarBg === expectedRgb)
      && sfText.length > 0
      && sfPrimary.length > 0
      && sfAccent.length > 0;
    check(
      'StarfallCSS tokens and painted ground match XLIDE in theme ' + theme,
      ok,
      JSON.stringify({ sfBg, expectedBg, htmlBg, bodyBg, codeBarBg, sfText, sfPrimary, sfAccent }),
    );
  }

  // Restore dark theme for modal and layout checks.
  act('settings', { key: 'theme', value: 'dark' });
  await sleep(60);

  // 2. Verify Settings modal card insets and viewport containment.
  act('settings');
  await sleep(80);
  const settingsCard = document.getElementById('settings-card');
  const settingsTitle = document.querySelector('#settings-head > span');
  if (settingsCard && settingsTitle) {
    const cardRect = settingsCard.getBoundingClientRect();
    const titleRect = settingsTitle.getBoundingClientRect();
    const leftInset = Math.round(titleRect.left - cardRect.left);
    const topInset = Math.round(titleRect.top - cardRect.top);
    check(
      'Settings modal stays within viewport and insets header cleanly',
      leftInset >= 12 && topInset >= 10 && cardRect.left >= 0 && cardRect.right <= window.innerWidth + 1,
      JSON.stringify({ leftInset, topInset, width: Math.round(cardRect.width), vw: window.innerWidth }),
    );
  } else {
    check('Settings modal opens cleanly', false, 'settings card not visible');
  }
  act('closeDialogs');
  await sleep(60);

  // 3. Verify Remove confirmation alertdialog receives >= 16px padding (AGENTS.md invariant).
  act('expandProject', { project: 'Book1.xlsm', open: true });
  for (let waited = 0; !document.querySelector('[data-component="Module1"]') && waited < 6000; waited += 100) {
    await sleep(100);
  }
  act('treeMenu', { module: 'Module1' });
  act('chooseMenuItem', { label: 'Remove' });
  await sleep(80);
  const alertCard = document.querySelector('#remove-confirm-backdrop:not([hidden]) .modal-card[role="alertdialog"]');
  if (alertCard) {
    const cs = getComputedStyle(alertCard);
    const padMin = Math.min(
      parseFloat(cs.paddingTop),
      parseFloat(cs.paddingRight),
      parseFloat(cs.paddingBottom),
      parseFloat(cs.paddingLeft),
    );
    check(
      'Remove alertdialog has >= 16px padding on all sides',
      padMin >= 16,
      JSON.stringify({ pt: cs.paddingTop, pr: cs.paddingRight, pb: cs.paddingBottom, pl: cs.paddingLeft }),
    );
  } else {
    check('Remove alertdialog opens cleanly', false, 'alertdialog card not visible');
  }
  act('answerRemoveConfirm', { choice: 'Cancel' });
  await sleep(60);

  // 4. Verify editor tabs and Explorer rows stay single-line (no wrapping).
  const tabWrap = tabs().some((t) => {
    const label = t.querySelector('.tab-label');
    return label && getComputedStyle(label).whiteSpace !== 'nowrap';
  });
  check('Editor tab labels keep single-line nowrap', !tabWrap, 'tabs=' + tabs().length);

  // 4b. Verify core StarfallCSS DRY primitives resolve live styles in the DOM.
  const probeHost = document.createElement('div');
  probeHost.style.position = 'fixed';
  probeHost.style.left = '-9999px';
  probeHost.innerHTML =
    '<button id="sf-p-btn" data-sf="xl-btn primary">OK</button>' +
    '<span id="sf-p-badge" data-sf="xl-badge error">3</span>' +
    '<div id="sf-p-modal" data-sf="xl-modal-backdrop"><div id="sf-p-card" role="alertdialog" data-sf="xl-modal-card"><button id="sf-p-close" data-sf="xl-modal-close">x</button>Alert</div></div>';
  document.body.appendChild(probeHost);
  try {
    const btnCs = getComputedStyle(document.getElementById('sf-p-btn'));
    const badgeCs = getComputedStyle(document.getElementById('sf-p-badge'));
    const cardCs = getComputedStyle(document.getElementById('sf-p-card'));
    const closeCs = getComputedStyle(document.getElementById('sf-p-close'));
    check(
      'Core xl-btn primary resolves live theme brand background and nowrap',
      btnCs.whiteSpace === 'nowrap' && btnCs.backgroundColor === 'rgb(0, 102, 173)' && btnCs.color === 'rgb(255, 255, 255)',
      JSON.stringify({ bg: btnCs.backgroundColor, fg: btnCs.color, ws: btnCs.whiteSpace }),
    );
    check(
      'Core xl-badge error resolves pill radius and danger background',
      badgeCs.borderRadius === '999px' && badgeCs.color === 'rgb(255, 255, 255)',
      JSON.stringify({ bg: badgeCs.backgroundColor, fg: badgeCs.color, br: badgeCs.borderRadius }),
    );
    check(
      'Core xl-modal-card alertdialog enforces 16px inset padding and xl-modal-close 24px box',
      cardCs.paddingTop === '16px'
        && cardCs.paddingRight === '16px'
        && cardCs.paddingBottom === '16px'
        && cardCs.paddingLeft === '16px'
        && closeCs.width === '24px'
        && closeCs.height === '24px',
      JSON.stringify({ pt: cardCs.paddingTop, pr: cardCs.paddingRight, pb: cardCs.paddingBottom, pl: cardCs.paddingLeft, cw: closeCs.width, ch: closeCs.height }),
    );
  } finally {
    probeHost.remove();
  }

  // 4c. Verify Milestone 3 Shell Chrome (toolbar, brand, toolbar buttons, status bar) render cleanly via StarfallCSS.
  const tbCs = getComputedStyle(document.getElementById('toolbar'));
  const stCs = getComputedStyle(document.getElementById('status'));
  const firstToolBtn = document.querySelector('#toolbar .toolbar-button');
  const firstToolBtnCs = firstToolBtn ? getComputedStyle(firstToolBtn) : null;
  check(
    'Milestone 3 Shell Chrome #toolbar, .toolbar-button, and #status render via StarfallCSS',
    tbCs.display === 'flex'
      && tbCs.overflow === 'hidden'
      && stCs.display === 'flex'
      && firstToolBtnCs?.width === '26px'
      && firstToolBtnCs?.height === '24px',
    JSON.stringify({ tbDisplay: tbCs.display, stDisplay: stCs.display, btnW: firstToolBtnCs?.width, btnH: firstToolBtnCs?.height }),
  );

  // 4d. Verify Milestone 4 Dock System & Splitters render cleanly via StarfallCSS.
  const dockLeft = document.getElementById('dock-left');
  const dockLeftSplitter = document.getElementById('dock-left-splitter');
  const dockGroup = document.querySelector('.dock-group');
  const dockClose = document.querySelector('.dock-close');
  const dockCloseGlyph = dockClose ? dockClose.querySelector('.codicon') : null;
  const dockLeftCs = dockLeft ? getComputedStyle(dockLeft) : null;
  const splitterCs = dockLeftSplitter ? getComputedStyle(dockLeftSplitter) : null;
  const groupCs = dockGroup ? getComputedStyle(dockGroup) : null;
  const closeCs = dockClose ? getComputedStyle(dockClose) : null;
  const closeRect = dockClose ? dockClose.getBoundingClientRect() : null;
  const glyphRect = dockCloseGlyph ? dockCloseGlyph.getBoundingClientRect() : null;
  const closeCentered = !!(closeRect && glyphRect
    && Math.abs((glyphRect.left + glyphRect.width / 2) - (closeRect.left + closeRect.width / 2)) <= 1
    && Math.abs((glyphRect.top + glyphRect.height / 2) - (closeRect.top + closeRect.height / 2)) <= 1);
  check(
    'Milestone 4 Dock containers, splitters, and dock groups render via StarfallCSS',
    dockLeftCs?.display === 'flex'
      && splitterCs?.width === '5px'
      && splitterCs?.cursor === 'ew-resize'
      && groupCs?.display === 'grid',
    JSON.stringify({ dockDisplay: dockLeftCs?.display, splitterW: splitterCs?.width, cursor: splitterCs?.cursor, groupDisplay: groupCs?.display }),
  );
  check(
    'Milestone 4 Dock close button centers its icon with zero padding',
    (closeCs?.display === 'flex' || closeCs?.display === 'inline-flex')
      && closeCs?.paddingLeft === '0px'
      && closeCs?.paddingRight === '0px'
      && closeCentered,
    JSON.stringify({ display: closeCs?.display, pl: closeCs?.paddingLeft, pr: closeCs?.paddingRight, closeRect, glyphRect }),
  );

  // 4e. Verify Milestone 5 Workbench Panels render cleanly via StarfallCSS.
  const panelTab = document.querySelector('.panel-tab');
  const propHeader = document.getElementById('properties-object');
  const propList = document.getElementById('properties-list');
  const panelTabCs = panelTab ? getComputedStyle(panelTab) : null;
  const propHeaderCs = propHeader ? getComputedStyle(propHeader) : null;
  const propListCs = propList ? getComputedStyle(propList) : null;
  check(
    'Milestone 5 Workbench panel tabs, properties header, and scroll lists render via StarfallCSS',
    (panelTabCs?.display === 'flex' || panelTabCs?.display === 'inline-flex')
      && panelTabCs?.whiteSpace === 'nowrap'
      && propHeaderCs?.display === 'flex'
      && propListCs?.overflowY === 'auto',
    JSON.stringify({ tabDisplay: panelTabCs?.display, tabWs: panelTabCs?.whiteSpace, propHeaderDisplay: propHeaderCs?.display, propListOverflowY: propListCs?.overflowY }),
  );

  // 4f. Verify Milestone 6 Modals & Floating Search Widget render cleanly via StarfallCSS.
  const searchWidget = document.getElementById('search-widget');
  const searchWidgetCs = searchWidget ? getComputedStyle(searchWidget) : null;
  check(
    'Milestone 6 Floating Search Widget uses StarfallCSS xl-search-widget',
    searchWidget?.dataset.sf === 'xl-search-widget'
      && searchWidgetCs?.position === 'absolute'
      && searchWidgetCs?.zIndex === '40',
    JSON.stringify({ sf: searchWidget?.dataset.sf, pos: searchWidgetCs?.position, z: searchWidgetCs?.zIndex }),
  );

  // 4g. Verify Milestone 7 Specialized Surfaces (Changes & SCM panels) render cleanly via StarfallCSS.
  const changesPane = document.getElementById('changes');
  const scmPane = document.getElementById('scm');
  const changesActions = document.getElementById('changes-actions');
  const scmActions = document.getElementById('scm-actions');
  check(
    'Milestone 7 Changes & SCM panels use StarfallCSS xl-panel and xl-panel-bar',
    changesPane?.dataset.sf === 'xl-panel'
      && scmPane?.dataset.sf === 'xl-panel'
      && changesActions?.dataset.sf === 'xl-panel-bar wide-end'
      && scmActions?.dataset.sf === 'xl-panel-bar wide-end',
    JSON.stringify({ ch: changesPane?.dataset.sf, scm: scmPane?.dataset.sf, chAct: changesActions?.dataset.sf, scmAct: scmActions?.dataset.sf }),
  );

  // 4h. Verify Explorer top controls (#explorer-views) and sibling panel headers never collapse when lists overflow (#525).
  const explorerViews = document.getElementById('explorer-views');
  const explorerFilter = document.getElementById('explorer-filter');
  const sidebarTree = document.getElementById('sidebar-tree');
  if (explorerViews && explorerFilter && sidebarTree) {
    const filler = document.createElement('div');
    filler.style.height = '4000px';
    filler.style.flex = '0 0 auto';
    sidebarTree.appendChild(filler);
    try {
      const viewsCs = getComputedStyle(explorerViews);
      const viewsRect = explorerViews.getBoundingClientRect();
      const filterRect = explorerFilter.getBoundingClientRect();
      check(
        'Explorer top controls stay unclipped when tree overflows (#525)',
        viewsCs.flexShrink === '0' && viewsRect.height >= 44 && filterRect.height >= 20,
        JSON.stringify({ flexShrink: viewsCs.flexShrink, viewsH: viewsRect.height, filterH: filterRect.height }),
      );
    } finally {
      filler.remove();
    }
  } else {
    check('Explorer top controls exist (#525)', false, 'missing explorer DOM nodes');
  }
  const nonShrinkingHeaders = [
    'problems-filters',
    'locals-context',
    'immediate-native-banner',
    'scm-notice',
    'scm-message',
  ];
  const headerShrinkBad = nonShrinkingHeaders
    .map((id) => {
      const el = document.getElementById(id);
      return el ? { id, flexShrink: getComputedStyle(el).flexShrink } : { id, flexShrink: 'missing' };
    })
    .filter((entry) => entry.flexShrink !== '0');
  const testsListCs = getComputedStyle(document.getElementById('tests-list'));
  const scmDiffCs = getComputedStyle(document.getElementById('scm-diff'));
  check(
    'Panel header/banner siblings keep flex-shrink: 0 and scroll lists keep min-height: 0 (#525)',
    headerShrinkBad.length === 0 && testsListCs.minHeight === '0px' && scmDiffCs.minHeight === '0px',
    JSON.stringify({ headerShrinkBad, testsMinH: testsListCs.minHeight, scmDiffMinH: scmDiffCs.minHeight }),
  );

  // 4i. Generic workbench pane parity sweep: audit EVERY [data-sf="xl-panel"] automatically so
  //     newly added panes cannot drift in toolbar height, button labels, empty states, or rows.
  const allPanels = [...document.querySelectorAll('[data-sf="xl-panel"]')];
  const barFailures = [];
  const dupBtnFailures = [];
  const emptyFailures = [];
  const rowFailures = [];
  for (const panel of allPanels) {
    const pid = panel.id || '(unnamed)';
    const bar = panel.querySelector('[data-sf^="xl-panel-bar"]');
    if (bar) {
      const sfTokens = (bar.dataset.sf || '').split(/\\s+/);
      const isCompact = sfTokens.includes('compact') || sfTokens.includes('bottom');
      const barCs = getComputedStyle(bar);
      if (!isCompact && parseFloat(barCs.minHeight) < 30) {
        barFailures.push({ pid, minHeight: barCs.minHeight });
      }
      for (const btn of bar.querySelectorAll('button')) {
        const text = (btn.textContent || '').replace(/\\s+/g, ' ').trim();
        // Catch duplicated labels like "Add Add" or "Edit Edit" from broken text-node replacement.
        if (text.length >= 4) {
          const dupMatch = text.match(/^(.+?)\\s+\\1$/);
          if (dupMatch) {
            dupBtnFailures.push({ pid, id: btn.id || null, text });
          }
        }
      }
    }
    const list = panel.querySelector('[data-sf^="xl-panel-list"]');
    if (list) {
      const children = [...list.children];
      if (children.length === 1 && !children[0].matches('[role="listitem"], [role="treeitem"], [role="row"]')) {
        const el = children[0];
        const cs = getComputedStyle(el);
        const padL = parseFloat(cs.paddingLeft);
        const padT = parseFloat(cs.paddingTop);
        const fgColor = getComputedStyle(document.body).color;
        const isMuted = cs.color !== fgColor || parseFloat(cs.opacity) < 0.95;
        if (el.dataset.sf !== 'xl-panel-empty' || padL < 8 || padT < 8 || !isMuted) {
          emptyFailures.push({ pid, sf: el.dataset.sf || null, cls: el.className, padL, padT, color: cs.color, fgColor });
        }
      }
      for (const row of list.querySelectorAll('[role="listitem"], [role="treeitem"]')) {
        const cs = getComputedStyle(row);
        if (cs.display !== 'flex' || cs.cursor !== 'pointer') {
          rowFailures.push({ pid, cls: row.className, display: cs.display, cursor: cs.cursor });
        }
      }
    }
  }
  check(
    'All xl-panel toolbars share uniform min-height and have no duplicated button text',
    allPanels.length >= 6 && barFailures.length === 0 && dupBtnFailures.length === 0,
    JSON.stringify({ panels: allPanels.length, barFailures, dupBtnFailures }),
  );
  check(
    'All xl-panel-list empty states use Starfall xl-panel-empty with padding and muted opacity',
    emptyFailures.length === 0,
    JSON.stringify({ emptyFailures }),
  );
  check(
    'All xl-panel-list interactive rows use flex layout and pointer cursor',
    rowFailures.length === 0,
    JSON.stringify({ rowFailures }),
  );

  // 4j. Verify shared StarfallCSS xl-modal-card tool resizable variant & xl-resize-handle resolve live.
  const dryProbeHost = document.createElement('div');
  dryProbeHost.style.position = 'fixed';
  dryProbeHost.style.left = '-9999px';
  dryProbeHost.innerHTML =
    '<div id="sf-p-tool" data-sf="xl-modal-card tool resizable">' +
    '<div class="modal-head"><span>Tool</span></div>' +
    '<div id="sf-p-grip" data-sf="xl-resize-handle"></div>' +
    '</div>';
  document.body.appendChild(dryProbeHost);
  try {
    const toolCs = getComputedStyle(document.getElementById('sf-p-tool'));
    const gripCs = getComputedStyle(document.getElementById('sf-p-grip'));
    check(
      'Shared xl-modal-card tool resizable variant and xl-resize-handle resolve cleanly',
      toolCs.paddingTop === '16px'
        && toolCs.display === 'flex'
        && toolCs.position === 'relative'
        && gripCs.position === 'absolute'
        && gripCs.cursor === 'nwse-resize',
      JSON.stringify({ pad: toolCs.paddingTop, display: toolCs.display, pos: toolCs.position, gripPos: gripCs.position, cursor: gripCs.cursor }),
    );
  } finally {
    dryProbeHost.remove();
  }

  // 4k. Verify the "+" toolbar custom-command picker opens with a visible, non-collapsed command list.
  const trayAddBtn = document.querySelector('.toolbar-tray-add');
  if (trayAddBtn) {
    trayAddBtn.click();
    await sleep(60);
    const pickerList = document.querySelector('#toolbar-tray-picker .toolbar-tray-picker-list');
    const pickerRows = document.querySelectorAll('#toolbar-tray-picker .toolbar-tray-picker-row');
    const listH = pickerList ? Math.round(pickerList.getBoundingClientRect().height) : 0;
    check(
      'Toolbar "+" command picker renders a visible, non-collapsed list of commands',
      listH >= 120 && pickerRows.length >= 10,
      JSON.stringify({ listH, rows: pickerRows.length }),
    );
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    await sleep(40);
  } else {
    check('Toolbar "+" command picker button exists', false, 'missing .toolbar-tray-add');
  }

  // 4l. Verify Find toolbar flyout uses CSS subgrid so labels never collide with the shortcut column.
  const findGroupBtn = document.querySelector('#toolbar button[data-group="find"]');
  if (findGroupBtn) {
    findGroupBtn.click();
    await sleep(60);
    const flyout = document.querySelector('.toolbar-flyout[data-group="find"]');
    const flyoutCs = flyout ? getComputedStyle(flyout) : null;
    const captions = flyout ? [...flyout.querySelectorAll('.menu-caption')] : [];
    const shortcuts = flyout ? [...flyout.querySelectorAll('.menu-shortcut')] : [];
    const maxCapRight = captions.reduce((m, el) => Math.max(m, el.getBoundingClientRect().right), 0);
    const minKeyLeft = shortcuts.reduce((m, el) => Math.min(m, el.getBoundingClientRect().left), Infinity);
    const shortcutTexts = shortcuts.map((el) => (el.textContent || '').trim());
    const flyoutItems = flyout ? [...flyout.querySelectorAll('.menu-item:not(.disabled)')] : [];
    const flyoutItemsPointer = flyoutItems.length >= 5 && flyoutItems.every((el) => getComputedStyle(el).cursor === 'pointer');
    check(
      'Find toolbar flyout aligns labels and shortcuts in non-overlapping subgrid columns',
      flyoutCs?.display === 'grid'
        && shortcuts.length === captions.length
        && shortcuts.length >= 5
        && shortcutTexts.includes('Ctrl+Shift+H')
        && minKeyLeft >= maxCapRight + 16
        && flyoutItemsPointer,
      JSON.stringify({
        display: flyoutCs?.display,
        captions: captions.length,
        shortcuts: shortcutTexts,
        gapPx: Math.round(minKeyLeft - maxCapRight),
        flyoutItemsPointer,
      }),
    );
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    await sleep(40);
  } else {
    check('Find toolbar group button exists', false, 'missing button[data-group="find"]');
  }

  // 4c. Verify zero non-Monaco controls inherit Edge's black UA focus outline in Dark mode
  //     (via StarfallCSS 1.7 includeFocusReset + --sf-color-focus) and verify interactive cursor
  //     consistency across all visible enabled controls (selects, buttons, checkboxes, tabs, menus).
  act('settings', { key: 'theme', value: 'dark' });
  await sleep(60);
  const sfFocusToken = getComputedStyle(document.documentElement).getPropertyValue('--sf-color-focus').trim().toLowerCase();
  const badFocusOutlines = [];
  const badCursors = [];
  for (const el of [...document.querySelectorAll('select, button, input, textarea, summary, a, [tabindex]')]) {
    if (el.closest('.monaco-editor')) continue;
    if (el.getClientRects().length === 0) continue;
    const st0 = getComputedStyle(el);
    if (st0.display === 'none' || st0.visibility === 'hidden') continue;
    el.focus();
    const s = getComputedStyle(el);
    if (
      s.outlineStyle === 'auto'
      || s.outlineColor === 'rgb(0, 0, 0)'
      || s.outlineColor === 'rgb(16, 16, 16)'
    ) {
      badFocusOutlines.push({
        tag: el.tagName.toLowerCase(),
        id: el.id || null,
        cls: typeof el.className === 'string' ? el.className : '',
        style: s.outlineStyle,
        color: s.outlineColor,
      });
    }
    const isPointerControl =
      el.matches('select, button, summary, a[href], input[type="checkbox"], input[type="radio"], input[type="color"], [role="button"], [role="tab"], [role="menuitem"]')
      && !el.disabled
      && el.getAttribute('aria-disabled') !== 'true'
      && !el.classList.contains('disabled')
      && !el.classList.contains('current')
      && !el.classList.contains('tests-install-ok');
    const allowedCursor = st0.cursor === 'pointer' || (el.classList.contains('settings-more') && st0.cursor === 'help');
    if (isPointerControl && !allowedCursor) {
      badCursors.push({
        tag: el.tagName.toLowerCase(),
        id: el.id || null,
        cls: typeof el.className === 'string' ? el.className : '',
        cursor: st0.cursor,
      });
    }
  }
  // Explicitly verify Outline's sort <select> ("As in code"), Explorer's sort <select>, and
  // Settings modal <select>/checkbox/button controls all compute cursor: pointer (or help on ?).
  const outlineSelect = document.querySelector('#outline-actions .outline-select');
  if (outlineSelect && getComputedStyle(outlineSelect).cursor !== 'pointer') {
    badCursors.push({
      tag: 'select',
      id: outlineSelect.id || null,
      cls: outlineSelect.className,
      cursor: getComputedStyle(outlineSelect).cursor,
    });
  }
  const explorerSortSelect = document.querySelector('.explorer-sort select');
  if (explorerSortSelect && getComputedStyle(explorerSortSelect).cursor !== 'pointer') {
    badCursors.push({
      tag: 'select',
      id: explorerSortSelect.id || null,
      cls: explorerSortSelect.className,
      cursor: getComputedStyle(explorerSortSelect).cursor,
    });
  }
  act('settings');
  await sleep(80);
  for (const el of [...document.querySelectorAll('#settings-card select, #settings-card input[type="checkbox"], #settings-card button')]) {
    if (el.getClientRects().length === 0 || el.disabled) continue;
    const st = getComputedStyle(el);
    if (st.display === 'none' || st.visibility === 'hidden') continue;
    const allowed = st.cursor === 'pointer' || (el.classList.contains('settings-more') && st.cursor === 'help');
    if (!allowed) {
      badCursors.push({
        tag: el.tagName.toLowerCase(),
        id: el.id || null,
        cls: typeof el.className === 'string' ? el.className : '',
        cursor: st.cursor,
      });
    }
  }
  act('closeDialogs');
  await sleep(40);

  // 4d-theme. Verify Theme Editor section headings never vertically clip inside scrolling .theme-controls.
  const openThemesBtn = document.querySelector('#toolbar button[data-command="openThemes"]');
  if (openThemesBtn) {
    openThemesBtn.click();
    await sleep(80);
  }
  const editorDebugTab = document.querySelectorAll('#theme-card .theme-tab')[1];
  if (editorDebugTab) {
    editorDebugTab.click();
    await sleep(60);
    const themeControls = document.querySelector('#theme-card .theme-controls');
    if (themeControls) {
      // Constrain height temporarily so .theme-controls must scroll and flex-shrink bugs surface immediately.
      const prevMaxH = themeControls.style.maxHeight;
      themeControls.style.maxHeight = '180px';
      const heads = [...themeControls.querySelectorAll('.theme-section-head')];
      const clippedHeads = heads.map((el) => {
        const cs = getComputedStyle(el);
        return {
          text: (el.textContent || '').trim(),
          flexShrink: cs.flexShrink,
          clientH: el.clientHeight,
          scrollH: el.scrollHeight,
        };
      }).filter((h) => h.flexShrink !== '0' || h.scrollH > h.clientH + 1 || h.clientH < 14);
      themeControls.style.maxHeight = prevMaxH;
      check(
        'Theme Editor section headings never vertically clip when controls overflow',
        heads.length >= 4 && clippedHeads.length === 0,
        JSON.stringify({ totalHeads: heads.length, clippedHeads }),
      );
    } else {
      check('Theme Editor controls container exists', false, 'missing .theme-controls');
    }
  } else {
    check('Theme Editor Editor & Debug tab opens cleanly', false, 'missing editor tab');
  }
  act('closeDialogs');
  await sleep(40);
  check(
    'Zero non-Monaco controls render black or UA-auto focus outlines in Dark mode',
    sfFocusToken === '#3794ff' && badFocusOutlines.length === 0,
    JSON.stringify({ sfFocusToken, badFocusOutlines }),
  );
  check(
    'All visible enabled interactive controls (selects, buttons, checkboxes, tabs, menus) use pointer cursor',
    badCursors.length === 0,
    JSON.stringify(badCursors),
  );

  // 4d-theme-align. Verify Theme Editor Git Decorations & Comment Tags rows align vertically (#569).
  for (const theme of ['dark', 'light']) {
    act('settings', { key: 'theme', value: theme });
    await sleep(50);
    const openThemesAlignBtn = document.querySelector('#toolbar button[data-command="openThemes"]');
    if (openThemesAlignBtn) {
      openThemesAlignBtn.click();
      await sleep(70);
    }
    const gitTagsTab = document.querySelectorAll('#theme-card .theme-tab')[3];
    if (gitTagsTab) {
      gitTagsTab.click();
      await sleep(50);
      const rows = [...document.querySelectorAll('#theme-card .theme-color-row')];
      const byCol = new Map();
      const previewWidths = [];
      for (const row of rows) {
        const colKey = Math.round(row.getBoundingClientRect().left / 40) * 40;
        let bucket = byCol.get(colKey);
        if (!bucket) {
          bucket = { sw: [], hx: [], pr: [] };
          byCol.set(colKey, bucket);
        }
        const swatch = row.querySelector('.theme-swatch-wrap, input[type="color"]');
        const hex = row.querySelector('.theme-hex-input');
        const preview = row.querySelector('.theme-preview-git, .theme-preview-tag');
        if (swatch) bucket.sw.push(Math.round(swatch.getBoundingClientRect().left));
        if (hex) bucket.hx.push(Math.round(hex.getBoundingClientRect().left));
        if (preview) {
          const r = preview.getBoundingClientRect();
          bucket.pr.push(Math.round(r.left));
          previewWidths.push(Math.round(r.width));
        }
      }
      const spread = (arr) => (arr.length ? Math.max(...arr) - Math.min(...arr) : 999);
      const colSpreads = [...byCol.entries()].map(([col, b]) => ({
        col,
        sw: spread(b.sw),
        hx: spread(b.hx),
        pr: spread(b.pr),
      }));
      const aligned =
        rows.length === 9
        && colSpreads.length >= 1
        && colSpreads.every((c) => c.sw <= 1 && c.hx <= 1 && c.pr <= 1)
        && spread(previewWidths) <= 1;
      check(
        'Theme Editor Git & Tags controls align across every row in ' + theme + ' theme (#569)',
        aligned,
        JSON.stringify({ rows: rows.length, colSpreads, previewWidths }),
      );
    } else {
      check('Theme Editor Git & Tags tab exists in ' + theme + ' theme (#569)', false, 'missing tab 3');
    }
    act('closeDialogs');
    await sleep(40);
  }
  act('settings', { key: 'theme', value: 'dark' });
  await sleep(50);

  // 4e-codestyle. Verify Code Style toolbar button placement (immediately right of Theme,
  //               not in Settings flyout) and Code Style modal (#570): 3 built-in presets,
  //               master Auto-style toggle, custom preset Save As/Delete, 24 rules, slideshow preview,
  //               Settings launcher, cursor consistency, and clean focus outlines.
  const csToolbarBtn = document.querySelector('#toolbar button[data-command="openCodeStyle"]');
  const themeToolbarBtn = document.querySelector('#toolbar button[data-command="openThemes"]');
  const adjacentToTheme =
    !!csToolbarBtn
    && !!themeToolbarBtn
    && themeToolbarBtn.nextElementSibling === csToolbarBtn;
  const moreGroupBtn = document.querySelector('#toolbar button[data-group="more"]');
  let absentFromMoreMenu = false;
  if (moreGroupBtn) {
    moreGroupBtn.click();
    await sleep(50);
    absentFromMoreMenu = !document.querySelector('.toolbar-flyout [data-command="openCodeStyle"]');
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await sleep(30);
  }
  check(
    'Code Style button sits immediately to the right of Theme on the toolbar and not in Settings menu',
    adjacentToTheme && absentFromMoreMenu,
    JSON.stringify({ adjacentToTheme, absentFromMoreMenu }),
  );
  act('settings');
  await sleep(70);
  const openCsFromSettings = document.getElementById('setting-open-codeStyle');
  if (openCsFromSettings) {
    openCsFromSettings.click();
    await sleep(100);
  }
  const csCard = document.getElementById('codestyle-card');
  const csHead = document.getElementById('codestyle-head');
  if (csCard && csHead) {
    const cardRect = csCard.getBoundingClientRect();
    const headTitle = csHead.querySelector('.cs-head-title');
    const titleRect = headTitle ? headTitle.getBoundingClientRect() : null;
    const presetBtns = [...csCard.querySelectorAll('.cs-preset-btn')];
    const presetIds = presetBtns.map((b) => b.dataset.preset);
    const ruleCards = [...csCard.querySelectorAll('.cs-rule-card')];
    const slideSelect = document.getElementById('codestyle-slide-select');
    const slideNext = document.getElementById('codestyle-slide-next');
    const hasResizeHandle = !!document.getElementById('codestyle-resize-handle');
    const initialSlide = slideSelect ? slideSelect.value : null;
    if (slideNext) {
      slideNext.click();
      await sleep(50);
    }
    const nextSlide = slideSelect ? slideSelect.value : null;
    // Clicking a rule label pops straight to that rule's slide without toggling its checkbox.
    const alignCard = csCard.querySelector('.cs-rule-card[data-rule-code="align-declarations"]');
    const alignCbBefore = alignCard?.querySelector('input[type="checkbox"]')?.checked ?? null;
    alignCard?.querySelector('.cs-rule-select-btn')?.click();
    await sleep(50);
    const alignCbAfter = alignCard?.querySelector('input[type="checkbox"]')?.checked ?? null;
    const alignSlideSelected =
      slideSelect && slideSelect.options[slideSelect.selectedIndex]?.textContent?.includes('Align');
    const hasFocusLabel = !!csCard.querySelector('.cs-focus-label');
    const hasFocusPills = csCard.querySelectorAll('.cs-focus-chip').length >= 1;
    const hasPreviewCue = !!csCard.querySelector('.cs-preview-cue');
    // Verify every visible <select> stays flex/inline-flex (never colliding with Starfall 'inline' utility).
    const badSelectDisplays = [];
    if (CSS.supports('appearance', 'base-select')) {
      for (const sel of [...document.querySelectorAll('select')]) {
        if (sel.getClientRects().length === 0) continue;
        const d = getComputedStyle(sel).display;
        if (d !== 'inline-flex' && d !== 'flex') {
          badSelectDisplays.push({ id: sel.id || null, cls: sel.className, display: d });
        }
      }
    }
    const fullBtn = presetBtns.find((b) => b.dataset.preset === 'full');
    if (fullBtn) {
      fullBtn.click();
      await sleep(60);
    }
    const diffFull = document.getElementById('codestyle-preview-output')?.textContent ?? '';
    const masterToggle = document.getElementById('codestyle-master-toggle');
    if (masterToggle) {
      masterToggle.click();
      await sleep(50);
    }
    const pausedVisible = !document.getElementById('codestyle-paused-banner')?.hidden;
    const diffPaused = document.getElementById('codestyle-preview-output')?.textContent ?? '';
    if (masterToggle) {
      masterToggle.click();
      await sleep(50);
    }
    // Save a custom preset via inline name bar and then delete it cleanly.
    document.getElementById('codestyle-preset-save-as')?.click();
    await sleep(40);
    const nameInput = document.getElementById('codestyle-preset-name-input');
    if (nameInput) {
      nameInput.value = 'Audit Style';
      document.getElementById('codestyle-preset-name-confirm')?.click();
      await sleep(60);
    }
    const hasCustomPill = !!csCard.querySelector('.cs-preset-btn[data-preset="custom:audit-style"]');
    if (hasCustomPill) {
      document.getElementById('codestyle-preset-delete')?.click();
      await sleep(50);
    }
    const customDeleted = !csCard.querySelector('.cs-preset-btn[data-preset="custom:audit-style"]');
    const defaultBtn = csCard.querySelector('.cs-preset-btn[data-preset="default"]');
    if (defaultBtn) {
      defaultBtn.click();
      await sleep(50);
    }
    // Check inline Host libraries inside identifier-case card (Word toggle cases 'document' -> 'Document')
    const idCard = csCard.querySelector('.cs-rule-card[data-rule-code="identifier-case"]');
    idCard?.querySelector('.cs-rule-select-btn')?.click();
    await sleep(40);
    const idBeforeWord = document.getElementById('codestyle-preview-output')?.textContent ?? '';
    const wordChip = [...(idCard?.querySelectorAll('.cs-chip-check') ?? [])].find((c) => c.textContent?.trim() === 'Word');
    const wordCb = wordChip?.querySelector('input[type="checkbox"]');
    if (wordCb) {
      wordCb.click();
      await sleep(50);
    }
    const idAfterWord = document.getElementById('codestyle-preview-output')?.textContent ?? '';
    const hostLibraryLiveChanged = idBeforeWord.includes('As document') && idAfterWord.includes('As Document');
    // Check declaration-placement disables hoist checkbox when position switches to aboveUsage
    const declCard = csCard.querySelector('.cs-rule-card[data-rule-code="declaration-placement"]');
    const declPosSelInRule = declCard?.querySelector('select');
    const declHoistCbBefore = declCard?.querySelector('.cs-rule-options input[type="checkbox"]')?.disabled ?? null;
    if (declPosSelInRule) {
      declPosSelInRule.value = 'aboveUsage';
      declPosSelInRule.dispatchEvent(new Event('change', { bubbles: true }));
      await sleep(50);
    }
    const declCardAfter = csCard.querySelector('.cs-rule-card[data-rule-code="declaration-placement"]');
    const declHoistDisabledOnAboveUsage = !!declCardAfter?.querySelector('.cs-rule-options input[type="checkbox"]')?.disabled;
    // Check Rules tab per-rule triggers (On Save / On Enter / Problems / On Quick Fix on align-declarations),
    // disabled inactive triggers preserving saved check state, Global tab (6 slides, no Auto-Style section),
    // JSON import/export, bulk All/None controls, and Reset to Preset.
    const hasCatSelect = !!document.getElementById('codestyle-cat-select');
    const hasRuleSaveSpacing = !!document.getElementById('codestyle-rule-save-spacing');
    const hasRuleProblemMaxLen = !!document.getElementById('codestyle-rule-problem-max-line-length');
    const noSaveOnReportOnly = !document.getElementById('codestyle-rule-save-max-line-length');
    // Inactive rule trigger (rem-comments under Default) is disabled; checking an active rule trigger
    // (spacing On Enter) persists its checkmark when spacing is disabled and re-enabled.
    const inactiveRemCb = document.getElementById('codestyle-rule-enter-rem-comments');
    const inactiveRemDisabled = !!inactiveRemCb?.disabled && !!inactiveRemCb?.closest('.cs-chip-check')?.classList.contains('disabled');
    const spacingEnterCb = document.getElementById('codestyle-rule-enter-spacing');
    if (spacingEnterCb && !spacingEnterCb.checked) {
      spacingEnterCb.click();
      await sleep(40);
    }
    document.getElementById('codestyle-rule-toggle-spacing')?.click();
    await sleep(50);
    const spacingWhileOff = document.getElementById('codestyle-rule-enter-spacing');
    const enterCheckPersistedWhileDisabled = !!spacingWhileOff?.checked && !!spacingWhileOff?.disabled;
    document.getElementById('codestyle-rule-toggle-spacing')?.click();
    await sleep(50);
    const spacingRestored = document.getElementById('codestyle-rule-enter-spacing');
    const enterCheckActiveAfterReenable = !!spacingRestored?.checked && !spacingRestored?.disabled;
    // Switch to Global tab: confirm it holds only Global Formatting + Typing (no legacy Auto-Style checkboxes)
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(50);
    const hasGlobalPanel = !document.getElementById('codestyle-global-panel')?.hidden;
    const globalTabHasNoAutoStyle =
      !document.getElementById('codestyle-auto-save') &&
      !document.getElementById('codestyle-auto-enter') &&
      !document.getElementById('codestyle-auto-quickfix');
    const globalTabLabel = document.getElementById('codestyle-tab-global')?.textContent?.trim() ?? '';
    // Verify consistent input widths/heights & right-edge alignment across Global Formatting numeric inputs
    const indentInputEl = document.getElementById('codestyle-indent-width');
    const tabInputEl = document.getElementById('codestyle-tab-width');
    const indentRect = indentInputEl?.getBoundingClientRect();
    const tabRect = tabInputEl?.getBoundingClientRect();
    const numInputsAligned =
      !!indentRect &&
      !!tabRect &&
      Math.round(indentRect.width) === 56 &&
      Math.round(tabRect.width) === 56 &&
      Math.round(indentRect.height) === 26 &&
      Math.round(tabRect.height) === 26 &&
      Math.abs(indentRect.right - tabRect.right) <= 1;
    // Verify vertical divider splitter exists, has ew-resize cursor, and resizes config pane via keyboard + resets on dblclick
    const splitterEl = document.getElementById('codestyle-body-splitter');
    const configPaneEl = csCard.querySelector('[data-sf~="@config-pane"]');
    const splitCursor = splitterEl ? getComputedStyle(splitterEl).cursor : null;
    const splitWidthBefore = configPaneEl ? Math.round(configPaneEl.getBoundingClientRect().width) : 0;
    if (splitterEl) {
      splitterEl.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }));
      await sleep(40);
    }
    const splitWidthWidened = configPaneEl ? Math.round(configPaneEl.getBoundingClientRect().width) : 0;
    if (splitterEl) {
      splitterEl.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
      await sleep(40);
    }
    const splitWidthReset = configPaneEl ? Math.round(configPaneEl.getBoundingClientRect().width) : 0;
    const hasFormatActiveBtn = !!document.getElementById('codestyle-format-active');
    const hasSandboxBtn = !!document.getElementById('codestyle-toggle-sandbox');
    const splitterResizesCleanly =
      splitCursor === 'ew-resize' && splitWidthWidened > splitWidthBefore && splitWidthReset === 468;
    // Verify dedicated Import / Export tab (Export JSON, Copy JSON, Load File..., Import JSON validation + apply)
    document.getElementById('codestyle-tab-io')?.click();
    await sleep(50);
    const hasIoPanel = !document.getElementById('codestyle-io-panel')?.hidden;
    const exportArea = document.getElementById('codestyle-export-textarea');
    const exportBtn = document.getElementById('codestyle-export-json');
    const copyBtn = document.getElementById('codestyle-copy-json');
    const loadFileBtn = document.getElementById('codestyle-import-file-btn');
    const importArea = document.getElementById('codestyle-import-textarea');
    const importApply = document.getElementById('codestyle-import-apply');
    const hasJsonShare =
      hasIoPanel &&
      !!exportArea?.readOnly &&
      exportArea.value.includes('"xlide-codestyle"') &&
      !!exportBtn &&
      exportBtn.textContent?.trim() === 'Export JSON' &&
      !!copyBtn &&
      !!loadFileBtn &&
      !!importArea &&
      !!importApply;
    const exportBtnFits = !!exportBtn && exportBtn.scrollWidth <= exportBtn.clientWidth + 1;
    let importRejectedBad = false;
    let importAppliedValid = false;
    if (importArea && importApply) {
      importArea.value = '{not valid json';
      importArea.dispatchEvent(new Event('input', { bubbles: true }));
      importApply.click();
      await sleep(40);
      importRejectedBad = importArea.value === '{not valid json';
      importArea.value = JSON.stringify({ format: 'xlide-codestyle', version: 2, schemaVersion: 2, preset: 'minimal', indentWidth: 2 });
      importArea.dispatchEvent(new Event('input', { bubbles: true }));
      importApply.click();
      await sleep(50);
      const afterExportArea = document.getElementById('codestyle-export-textarea');
      importAppliedValid = !!afterExportArea?.value.includes('"indentWidth": 2');
    }
    // Return to Default cleanly before remaining global slide checks
    csCard.querySelector('.cs-preset-btn[data-preset="default"]')?.click();
    await sleep(40);
    document.getElementById('codestyle-reset-preset')?.click();
    await sleep(50);
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(40);
    const globalSlideRows = [...csCard.querySelectorAll('.cs-global-row[data-slide-id]')];
    const uniqueGlobalSlideIds = new Set(globalSlideRows.map((r) => r.dataset.slideId));
    const slideOptGroups = slideSelect ? slideSelect.querySelectorAll('optgroup').length : 0;
    const slideOptionCount = slideSelect ? slideSelect.options.length : 0;
    // Clicking a Global label pops straight to its dedicated slide and changing updates the preview.
    const blockLayoutRow = csCard.querySelector('.cs-global-row[data-slide-id="typing-block-layout"]');
    blockLayoutRow?.querySelector('.cs-global-label-btn')?.click();
    await sleep(50);
    const blockSlideSelected =
      slideSelect && Number(slideSelect.value) >= 27 && blockLayoutRow?.classList.contains('previewed');
    const previewBeforeBlock = document.getElementById('codestyle-preview-output')?.textContent ?? '';
    const blockLayoutSel = document.getElementById('codestyle-block-layout');
    if (blockLayoutSel) {
      blockLayoutSel.value = 'compact';
      blockLayoutSel.dispatchEvent(new Event('change', { bubbles: true }));
      await sleep(60);
    }
    const previewAfterBlock = document.getElementById('codestyle-preview-output')?.textContent ?? '';
    const blockPreviewChanged = previewBeforeBlock !== previewAfterBlock;
    const blockSelFits = !!blockLayoutSel && blockLayoutSel.scrollWidth <= blockLayoutSel.clientWidth + 1;
    // Switch back to Rules tab: verify On Quick Fix on align-declarations card + Reset to Preset
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(40);
    const selectAllLabel = document.getElementById('codestyle-commit-all')?.textContent?.trim();
    const alignToggle = document.getElementById('codestyle-rule-toggle-align-declarations');
    const resetBtn = document.getElementById('codestyle-reset-preset');
    let resetActivatedOnTrigger = false;
    let qfCheckedOnAlignRule = false;
    if (alignToggle && resetBtn) {
      if (!alignToggle.checked) {
        alignToggle.click();
        await sleep(50);
      }
      const qfCb = document.getElementById('codestyle-rule-quickfix-align-declarations');
      if (qfCb && !qfCb.disabled) {
        qfCb.click();
        await sleep(60);
        resetActivatedOnTrigger = !resetBtn.disabled;
        qfCheckedOnAlignRule = !!document.getElementById('codestyle-rule-quickfix-align-declarations')?.checked;
      }
      resetBtn.click();
      await sleep(60);
    }
    const resetClearedAfterClick = !!resetBtn && resetBtn.disabled;
    const csBadCursors = [];
    for (const el of [...csCard.querySelectorAll('select, button, input[type="checkbox"]')]) {
      if (el.getClientRects().length === 0 || el.disabled) continue;
      const st = getComputedStyle(el);
      if (st.display === 'none' || st.visibility === 'hidden') continue;
      if (st.cursor !== 'pointer' && !(el.classList.contains('cs-info-btn') && st.cursor === 'help')) {
        csBadCursors.push({ tag: el.tagName.toLowerCase(), id: el.id || null, cls: el.className, cursor: st.cursor });
      }
    }
    check(
      'Code Style modal is resizable, selects render flex, clicking rule/global labels pops to dedicated slides, and controls pass (#570)',
      !!titleRect
        && Math.round(titleRect.left - cardRect.left) >= 12
        && cardRect.left >= 0
        && cardRect.right <= window.innerWidth + 1
        && hasResizeHandle
        && JSON.stringify(presetIds) === JSON.stringify(['default', 'full', 'minimal'])
        && ruleCards.length === 27
        && uniqueGlobalSlideIds.size === 6
        && slideOptGroups === 4
        && slideOptionCount >= 36
        && blockSlideSelected
        && blockPreviewChanged
        && initialSlide !== nextSlide
        && alignCbBefore === alignCbAfter
        && alignSlideSelected
        && hasFocusLabel
        && hasFocusPills
        && hasPreviewCue
        && badSelectDisplays.length === 0
        && pausedVisible
        && diffFull !== diffPaused
        && hasCustomPill
        && customDeleted
        && hasCatSelect
        && hasRuleSaveSpacing
        && hasRuleProblemMaxLen
        && noSaveOnReportOnly
        && hasGlobalPanel
        && globalTabHasNoAutoStyle
        && globalTabLabel === 'Global'
        && numInputsAligned
        && splitterResizesCleanly
        && !hasFormatActiveBtn
        && !hasSandboxBtn
        && hasJsonShare
        && exportBtnFits
        && blockSelFits
        && hostLibraryLiveChanged
        && declHoistCbBefore === false
        && declHoistDisabledOnAboveUsage
        && inactiveRemDisabled
        && enterCheckPersistedWhileDisabled
        && enterCheckActiveAfterReenable
        && importRejectedBad
        && importAppliedValid
        && selectAllLabel === 'All'
        && resetActivatedOnTrigger
        && qfCheckedOnAlignRule
        && resetClearedAfterClick
        && csBadCursors.length === 0,
      JSON.stringify({
        presetIds,
        rules: ruleCards.length,
        globalSlides: uniqueGlobalSlideIds.size,
        slideOptGroups,
        slideOptionCount,
        blockSlideSelected,
        blockPreviewChanged,
        hasResizeHandle,
        hasCatSelect,
        hasRuleSaveSpacing,
        hasRuleProblemMaxLen,
        noSaveOnReportOnly,
        initialSlide,
        nextSlide,
        alignCbUnchanged: alignCbBefore === alignCbAfter,
        alignSlideSelected,
        hasFocusLabel,
        hasFocusPills,
        hasPreviewCue,
        badSelectDisplays,
        pausedVisible,
        diffChanged: diffFull !== diffPaused,
        hasCustomPill,
        customDeleted,
        hasGlobalPanel,
        globalTabHasNoAutoStyle,
        globalTabLabel,
        numInputsAligned,
        splitterResizesCleanly,
        hasFormatActiveBtn,
        hasSandboxBtn,
        splitWidthBefore,
        splitWidthWidened,
        splitWidthReset,
        hasJsonShare,
        exportBtnFits,
        blockSelFits,
        hostLibraryLiveChanged,
        declHoistCbBefore,
        declHoistDisabledOnAboveUsage,
        inactiveRemDisabled,
        enterCheckPersistedWhileDisabled,
        enterCheckActiveAfterReenable,
        importRejectedBad,
        importAppliedValid,
        selectAllLabel,
        resetActivatedOnTrigger,
        qfCheckedOnAlignRule,
        resetClearedAfterClick,
        csBadCursors,
      }),
    );

    // 4b. Verify #673 Vanilla Default auto-rules on Rules tab, per-rule Save/Enter/Problems bulk bar,
    //     (i) info tooltip + Escape + Light contrast, 1-click All/None recovery, and master pause gating.
    csCard.querySelector('.cs-preset-btn[data-preset="default"]')?.click();
    await sleep(40);
    document.getElementById('codestyle-reset-preset')?.click();
    await sleep(50);
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(50);
    const commitCountText = document.getElementById('codestyle-commit-count')?.textContent?.trim() ?? '';
    const saveCountText = document.getElementById('codestyle-save-count')?.textContent?.trim() ?? '';
    const problemCountText = document.getElementById('codestyle-problem-count')?.textContent?.trim() ?? '';
    const selectAllDisabledAtDefault = !!document.getElementById('codestyle-commit-all')?.disabled;
    const infoBtn = document.getElementById('codestyle-commit-info');
    const infoTip = document.getElementById('codestyle-commit-info-detail');
    infoBtn?.click();
    await sleep(40);
    const tipVisible = !!infoTip && !infoTip.hidden && infoBtn?.getAttribute('aria-expanded') === 'true';
    const tipRect = infoTip?.getBoundingClientRect();
    const tipInBounds =
      !!tipRect &&
      tipRect.left >= 0 &&
      tipRect.top >= 0 &&
      tipRect.right <= window.innerWidth + 1 &&
      tipRect.bottom <= window.innerHeight + 1;
    // Escape while tooltip is open closes ONLY the tooltip, not the modal!
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    await sleep(40);
    const escClosedOnlyTip =
      !!document.getElementById('codestyle-card') &&
      !!document.getElementById('codestyle-commit-info-detail')?.hidden &&
      document.getElementById('codestyle-commit-info')?.getAttribute('aria-expanded') === 'false';
    // On Enter None -> All 1-click recovery
    document.getElementById('codestyle-commit-none')?.click();
    await sleep(50);
    const clearAllTurnedOffEnter =
      document.getElementById('codestyle-rule-enter-spacing')?.checked === false &&
      document.getElementById('codestyle-commit-count')?.textContent?.trim() === '0 / 4' &&
      document.getElementById('codestyle-commit-none')?.disabled === true &&
      document.getElementById('codestyle-commit-all')?.disabled === false;
    document.getElementById('codestyle-commit-all')?.click();
    await sleep(50);
    const selectAllRecovered =
      document.getElementById('codestyle-rule-enter-spacing')?.checked === true &&
      document.getElementById('codestyle-commit-count')?.textContent?.trim() === '4 / 4' &&
      document.getElementById('codestyle-commit-all')?.disabled === true;
    // On Save & Problems bulk All -> None round-trip
    document.getElementById('codestyle-save-all')?.click();
    await sleep(40);
    const saveAllOk = document.getElementById('codestyle-rule-save-spacing')?.checked === true;
    document.getElementById('codestyle-save-none')?.click();
    await sleep(40);
    const saveNoneOk = document.getElementById('codestyle-rule-save-spacing')?.checked === false;
    document.getElementById('codestyle-problem-all')?.click();
    await sleep(40);
    const problemAllOk = document.getElementById('codestyle-rule-problem-spacing')?.checked === true;
    document.getElementById('codestyle-problem-none')?.click();
    await sleep(40);
    const problemNoneOk = document.getElementById('codestyle-rule-problem-spacing')?.checked === false;
    // Master pause disables trigger checkboxes & bulk buttons while keeping (i) and Global indentWidth enabled
    document.getElementById('codestyle-master-toggle')?.click();
    await sleep(50);
    const pausedRulesGatesOk =
      !!document.getElementById('codestyle-rule-save-spacing')?.disabled &&
      !!document.getElementById('codestyle-rule-enter-spacing')?.disabled &&
      !!document.getElementById('codestyle-rule-problem-spacing')?.disabled &&
      !!document.getElementById('codestyle-commit-all')?.disabled &&
      !!document.getElementById('codestyle-commit-none')?.disabled &&
      !!document.getElementById('codestyle-save-all')?.disabled &&
      !!document.getElementById('codestyle-problem-all')?.disabled &&
      !document.getElementById('codestyle-commit-info')?.disabled;
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(40);
    const pausedGlobalGatesOk =
      !!document.getElementById('codestyle-tab-width')?.disabled &&
      !document.getElementById('codestyle-indent-width')?.disabled;
    const pausedGatesOk = pausedRulesGatesOk && pausedGlobalGatesOk;
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(40);
    document.getElementById('codestyle-master-toggle')?.click();
    await sleep(50);
    // Light theme tooltip contrast check (must not fall back to dark #252526 background!)
    act('settings', { key: 'theme', value: 'light' });
    await sleep(70);
    document.getElementById('codestyle-commit-info')?.click();
    await sleep(40);
    const lightTipBg = getComputedStyle(document.getElementById('codestyle-commit-info-detail')).backgroundColor;
    const lightTipFg = getComputedStyle(document.getElementById('codestyle-commit-info-detail')).color;
    const bgMatch = lightTipBg.match(/[0-9]+/g);
    const fgMatch = lightTipFg.match(/[0-9]+/g);
    const lightTipContrastOk =
      !!bgMatch &&
      bgMatch.length >= 3 &&
      !!fgMatch &&
      fgMatch.length >= 3 &&
      (Number(bgMatch[0]) + Number(bgMatch[1]) + Number(bgMatch[2])) / 3 > 180 &&
      (Number(fgMatch[0]) + Number(fgMatch[1]) + Number(fgMatch[2])) / 3 < 90;
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    await sleep(30);
    act('settings', { key: 'theme', value: 'dark' });
    await sleep(60);
    check(
      'Code Style #673 Vanilla Default (4/4), per-rule Save/Enter/Problems bar, (i) tooltip Escape & Light contrast, and pause gating pass',
      commitCountText === '4 / 4' &&
        saveCountText.startsWith('0 / ') &&
        problemCountText.startsWith('0 / ') &&
        selectAllDisabledAtDefault &&
        tipVisible &&
        tipInBounds &&
        escClosedOnlyTip &&
        clearAllTurnedOffEnter &&
        selectAllRecovered &&
        saveAllOk &&
        saveNoneOk &&
        problemAllOk &&
        problemNoneOk &&
        pausedGatesOk &&
        lightTipContrastOk,
      JSON.stringify({
        commitCountText,
        saveCountText,
        problemCountText,
        selectAllDisabledAtDefault,
        tipVisible,
        tipInBounds,
        escClosedOnlyTip,
        clearAllTurnedOffEnter,
        selectAllRecovered,
        saveAllOk,
        saveNoneOk,
        problemAllOk,
        problemNoneOk,
        pausedGatesOk,
        lightTipBg,
        lightTipFg,
        lightTipContrastOk,
      }),
    );
  } else {
    check('Code Style modal opens cleanly from Settings (#570)', false, 'missing #codestyle-card');
  }
  act('closeDialogs');
  await sleep(40);

  // 5. Verify zero uncaught page errors in boot ring.
  const consoleRing = Array.isArray(window.__xlideConsole) ? window.__xlideConsole : [];
  const uncaught = consoleRing.filter((line) => typeof line === 'string' && /^(UNCAUGHT|UNHANDLED REJECTION):/.test(line));
  check('Zero uncaught page errors', uncaught.length === 0, JSON.stringify(uncaught));

  return { pass: checks.every((c) => c.ok), checks };
})()`;

await runPageProbe({
  drive: DRIVE,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) =>
      verdict.checks.push({ name, ok: !!ok, detail: detail ?? null });
    const moveMouse = async (x, y) => {
      await send(
        "Input.dispatchMouseEvent",
        { type: "mouseMoved", x, y },
        sessionId,
      );
    };
    const clickMouse = async (x, y) => {
      await moveMouse(x, y);
      await send(
        "Input.dispatchMouseEvent",
        { type: "mousePressed", x, y, button: "left", clickCount: 1 },
        sessionId,
      );
      await send(
        "Input.dispatchMouseEvent",
        { type: "mouseReleased", x, y, button: "left", clickCount: 1 },
        sessionId,
      );
    };

    // 6. Verify gear menu ("more") omits redundant items (each lives on its dedicated surface).
    const moreRows = await inPage(`(() => {
      const btn = document.querySelector('#toolbar button[data-group="more"]');
      if (!btn) return null;
      btn.click();
      const ids = [...document.querySelectorAll('.toolbar-flyout[data-group="more"] .menu-item')]
        .map((r) => r.dataset.command);
      document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
      return ids;
    })()`);
    check(
      "Gear menu omits nativeVbeOptions, openModuleTemplates, and toggleNativeImmediate",
      Array.isArray(moreRows) &&
        moreRows.length > 0 &&
        !moreRows.includes("nativeVbeOptions") &&
        !moreRows.includes("openModuleTemplates") &&
        !moreRows.includes("toggleNativeImmediate"),
      JSON.stringify(moreRows),
    );

    // 7. Verify customizable <select> uses base-select with pointer cursor and single menu highlight on hover.
    const outlineRect = await inPage(`(async () => {
      const tab = [...document.querySelectorAll('.panel-tab')].find((t) => t.dataset.panel === 'outline');
      if (tab) tab.click();
      await new Promise((r) => setTimeout(r, 80));
      const sel = document.querySelector('#outline-actions .outline-select');
      if (!sel) return null;
      const r = sel.getBoundingClientRect();
      return { x: r.left, y: r.top, w: r.width, h: r.height, appearance: getComputedStyle(sel).appearance };
    })()`);
    if (outlineRect && outlineRect.appearance === "base-select") {
      await clickMouse(
        outlineRect.x + outlineRect.w / 2,
        outlineRect.y + outlineRect.h / 2,
      );
      await new Promise((r) => setTimeout(r, 120));
      const opt1Rect = await inPage(`(() => {
        const sel = document.querySelector('#outline-actions .outline-select');
        const r = sel?.options[1]?.getBoundingClientRect();
        return r ? { x: r.left, y: r.top, w: r.width, h: r.height } : null;
      })()`);
      if (opt1Rect && opt1Rect.w > 0) {
        await moveMouse(
          opt1Rect.x + opt1Rect.w / 2,
          opt1Rect.y + opt1Rect.h / 2,
        );
        await new Promise((r) => setTimeout(r, 100));
      }
      const hoverState = await inPage(`(() => {
        const sel = document.querySelector('#outline-actions .outline-select');
        const s0 = getComputedStyle(sel.options[0]);
        const s1 = getComputedStyle(sel.options[1]);
        return {
          open: sel.matches(':open'),
          opt0Bg: s0.backgroundColor,
          opt1Hover: sel.options[1].matches(':hover'),
          opt1Cursor: s1.cursor,
          opt1Bg: s1.backgroundColor,
          opt1Color: s1.color,
        };
      })()`);
      check(
        "Customizable select dropdown uses pointer cursor and single menu selection highlight",
        hoverState.open &&
          hoverState.opt1Hover &&
          hoverState.opt1Cursor === "pointer" &&
          hoverState.opt1Bg === "rgb(9, 71, 113)" &&
          hoverState.opt1Color === "rgb(255, 255, 255)" &&
          hoverState.opt0Bg === "rgba(0, 0, 0, 0)",
        JSON.stringify(hoverState),
      );
      await clickMouse(600, 300);
      await new Promise((r) => setTimeout(r, 60));
    } else {
      check(
        "Customizable select uses base-select appearance",
        false,
        JSON.stringify(outlineRect),
      );
    }

    // 8. Verify Settings Native VBE Options button hovers blue (non-destructive) while Reset all stays red.
    await inPage(`window.xlideUi.act('settings')`);
    await new Promise((r) => setTimeout(r, 100));
    const headerBtns = await inPage(`(() => {
      const n = document.getElementById('settings-native-options')?.getBoundingClientRect();
      const r = document.getElementById('settings-reset-all')?.getBoundingClientRect();
      return {
        nativeBtn: n ? { x: n.left, y: n.top, w: n.width, h: n.height } : null,
        resetBtn: r ? { x: r.left, y: r.top, w: r.width, h: r.height } : null,
      };
    })()`);
    if (headerBtns?.nativeBtn) {
      await moveMouse(
        headerBtns.nativeBtn.x + headerBtns.nativeBtn.w / 2,
        headerBtns.nativeBtn.y + headerBtns.nativeBtn.h / 2,
      );
      await new Promise((r) => setTimeout(r, 80));
      const nativeHover = await inPage(`(() => {
        const el = document.getElementById('settings-native-options');
        const cs = getComputedStyle(el);
        return { hover: el.matches(':hover'), color: cs.color, borderColor: cs.borderColor, cursor: cs.cursor };
      })()`);
      check(
        "Settings Native VBE Options button hovers blue (non-destructive)",
        nativeHover.hover &&
          nativeHover.color === "rgb(55, 148, 255)" &&
          nativeHover.borderColor === "rgb(55, 148, 255)" &&
          nativeHover.cursor === "pointer",
        JSON.stringify(nativeHover),
      );
    } else {
      check(
        "Settings Native VBE Options button exists",
        false,
        "missing #settings-native-options",
      );
    }
    if (headerBtns?.resetBtn) {
      await moveMouse(
        headerBtns.resetBtn.x + headerBtns.resetBtn.w / 2,
        headerBtns.resetBtn.y + headerBtns.resetBtn.h / 2,
      );
      await new Promise((r) => setTimeout(r, 80));
      const resetHover = await inPage(`(() => {
        const el = document.getElementById('settings-reset-all');
        const cs = getComputedStyle(el);
        return { hover: el.matches(':hover'), color: cs.color, borderColor: cs.borderColor };
      })()`);
      check(
        "Settings Reset all settings button keeps red destructive hover",
        resetHover.hover &&
          resetHover.color === "rgb(241, 76, 76)" &&
          resetHover.borderColor === "rgb(190, 17, 0)",
        JSON.stringify(resetHover),
      );
    } else {
      check(
        "Settings Reset all settings button exists",
        false,
        "missing #settings-reset-all",
      );
    }
    await inPage(`window.xlideUi.act('closeDialogs')`);

    // 9. Verify primary modal button hover shifts decisively from rest color and lights up accent rim.
    await inPage(`(() => {
      const btn = document.querySelector('#toolbar button[data-command="openThemes"]');
      if (btn) btn.click();
    })()`);
    await new Promise((r) => setTimeout(r, 120));
    const closeBtnInfo = await inPage(`(() => {
      const btn = [...document.querySelectorAll('#theme-card .modal-button.primary')]
        .find((b) => b.getBoundingClientRect().width > 0);
      if (!btn) return null;
      const r = btn.getBoundingClientRect();
      const cs = getComputedStyle(btn);
      return {
        x: r.left,
        y: r.top,
        w: r.width,
        h: r.height,
        restBg: cs.backgroundColor,
        restBorder: cs.borderTopColor,
      };
    })()`);
    if (closeBtnInfo) {
      await moveMouse(
        closeBtnInfo.x + closeBtnInfo.w / 2,
        closeBtnInfo.y + closeBtnInfo.h / 2,
      );
      await new Promise((r) => setTimeout(r, 80));
      const hoverInfo = await inPage(`(() => {
        const btn = [...document.querySelectorAll('#theme-card .modal-button.primary')]
          .find((b) => b.getBoundingClientRect().width > 0);
        const cs = getComputedStyle(btn);
        return {
          hover: btn.matches(':hover'),
          hoverBg: cs.backgroundColor,
          hoverBorder: cs.borderTopColor,
          hoverColor: cs.color,
        };
      })()`);
      check(
        "Primary blue modal button hover shifts decisively with accent border",
        hoverInfo.hover &&
          closeBtnInfo.restBg === "rgb(0, 102, 173)" &&
          hoverInfo.hoverBg === "rgb(0, 84, 148)" &&
          hoverInfo.hoverBorder === "rgb(55, 148, 255)" &&
          hoverInfo.hoverColor === "rgb(255, 255, 255)",
        JSON.stringify({ ...closeBtnInfo, ...hoverInfo }),
      );
    } else {
      check(
        "Theme Editor primary Close button exists",
        false,
        "missing #theme-card .modal-button.primary",
      );
    }
    await inPage(`window.xlideUi.act('closeDialogs')`);

    // 10. Verify Code Bar Object/Procedure dropdowns stay flex and pin ::picker-icon inside inline-end (#575).
    const codeBarSelects = await inPage(`(() => {
      const supportsBaseSelect = CSS.supports('appearance', 'base-select');
      const inspectAll = () => [...document.querySelectorAll('.code-bar select')].map((sel) => {
        const r = sel.getBoundingClientRect();
        const cs = getComputedStyle(sel);
        const pi = getComputedStyle(sel, '::picker-icon');
        return {
          cls: sel.className,
          sf: sel.dataset.sf || '',
          display: cs.display,
          direction: cs.direction,
          w: r.width,
          h: r.height,
          piPos: pi.position,
          piLeft: parseFloat(pi.left),
          piTop: parseFloat(pi.top),
          piHeight: parseFloat(pi.height),
        };
      });
      const ltr = inspectAll();
      const prevDir = document.documentElement.getAttribute('dir');
      document.documentElement.setAttribute('dir', 'rtl');
      const rtl = inspectAll();
      if (prevDir === null) document.documentElement.removeAttribute('dir');
      else document.documentElement.setAttribute('dir', prevDir);
      return { supportsBaseSelect, ltr, rtl };
    })()`);
    const codeBarSelectOk = (list) =>
      list.length >= 2 &&
      list.every(
        (s) =>
          (s.display === "flex" || s.display === "inline-flex") &&
          s.direction === "ltr" &&
          !/\binline\b/.test(s.sf) &&
          (!codeBarSelects.supportsBaseSelect ||
            (s.piPos === "absolute" &&
              s.piLeft > s.w / 2 &&
              s.piTop >= 0 &&
              s.piTop + s.piHeight <= s.h)),
      );
    check(
      "Code Bar selects keep flex layout and pin ::picker-icon inside inline-end in LTR and RTL (#575)",
      codeBarSelectOk(codeBarSelects.ltr) &&
        codeBarSelectOk(codeBarSelects.rtl),
      JSON.stringify(codeBarSelects),
    );

    // 11. Verify Update Available modal renders formatted Markdown notes safely in Dark, Light, narrow, and RTL (#581).
    const updateNotesAudit = await inPage(`(async () => {
      const sampleNotes = [
        "Version 1.10.5. Patch release upgrading to StarfallCSS \`1.8.4\`.",
        "",
        "## Highlights",
        "- **StarfallCSS 1.8.4 Upgrade & CI Gates.** Upgraded \`starfallcss\` to \`1.8.4\` with [Issues](https://github.com/WilliamSmithEdward/xlide_vbide/issues) and [bad](javascript:alert(1)).",
        "  - Nested bullet with *emphasis* and xlide_vbide identifier.",
        "- Raw HTML <script>alert(1)</script> stays escaped.",
        "",
        "\`\`\`vba",
        "Sub Check()",
        "    Debug.Print 1",
        "End Sub",
        "\`\`\`",
        "",
        "Download **xlide-setup.exe** for the Windows installer.",
      ].join("\\n");
      const openState = (phase) => {
        window.xlideBridge.handle({
          type: "setUpdate",
          open: true,
          state: {
            phase,
            installed: "1.10.4",
            developmentBuild: false,
            loadedFrom: null,
            host: "Excel",
            feed: "https://api.github.com/repos/WilliamSmithEdward/xlide_vbide/releases/latest",
            checkedAt: "2026-12-28T12:00:00Z",
            manual: true,
            version: "1.10.5",
            tag: "v1.10.5",
            publishedAt: "2026-12-28T12:00:00Z",
            notes: sampleNotes,
            page: "https://github.com/WilliamSmithEdward/xlide_vbide/releases/tag/v1.10.5",
            size: 1024,
            received: 0,
            path: null,
            pid: 0,
            exitCode: null,
            failure: null,
            skippedVersion: phase === "skipped" ? "1.10.5" : null,
          },
        });
      };
      const inspect = () => {
        const card = document.getElementById("update-card");
        const notes = document.getElementById("update-notes");
        if (!card || !notes) return null;
        const cardRect = card.getBoundingClientRect();
        const notesRect = notes.getBoundingClientRect();
        const pre = notes.querySelector("pre.update-notes-pre");
        const firstCode = notes.querySelector("code");
        return {
          tag: notes.tagName,
          sf: notes.dataset.sf || "",
          notesDir: notes.getAttribute("dir"),
          h4: notes.querySelectorAll("h4").length,
          ul: notes.querySelectorAll("ul").length,
          li: notes.querySelectorAll("li").length,
          strong: notes.querySelectorAll("strong").length,
          code: notes.querySelectorAll("code").length,
          pre: notes.querySelectorAll("pre.update-notes-pre").length,
          linkButtons: notes.querySelectorAll("button.update-notes-link").length,
          forbidden: notes.querySelectorAll("a, script, img, iframe").length,
          hasRawBold: (notes.textContent || "").includes("**"),
          hasRawTick: (notes.textContent || "").includes("\`"),
          hasEscapedScript: (notes.textContent || "").includes("<script>alert(1)</script>"),
          codeDir: firstCode ? firstCode.getAttribute("dir") : null,
          preDir: pre ? pre.getAttribute("dir") : null,
          cardOverflowX: Math.round(card.scrollWidth - card.clientWidth),
          notesFitsCard: notesRect.right <= cardRect.right + 1 && notesRect.left >= cardRect.left - 1,
          notesBg: getComputedStyle(notes).backgroundColor,
        };
      };

      openState("available");
      const darkLtr = inspect();
      const prevDir = document.documentElement.getAttribute("dir");
      document.documentElement.setAttribute("dir", "rtl");
      const darkRtl = inspect();
      if (prevDir === null) document.documentElement.removeAttribute("dir");
      else document.documentElement.setAttribute("dir", prevDir);

      window.xlideUi.act("settings", { key: "theme", value: "light" });
      await new Promise((r) => setTimeout(r, 80));
      openState("skipped");
      const lightSkipped = inspect();
      window.xlideUi.act("settings", { key: "theme", value: "dark" });
      await new Promise((r) => setTimeout(r, 80));
      window.xlideUi.act("closeDialogs");
      return { darkLtr, darkRtl, lightSkipped };
    })()`);
    const notesOk = (r) =>
      r &&
      r.tag === "DIV" &&
      r.sf === "xl-update-notes" &&
      r.notesDir === "auto" &&
      r.h4 === 1 &&
      r.ul === 2 &&
      r.li === 3 &&
      r.strong >= 2 &&
      r.code >= 3 &&
      r.pre === 1 &&
      r.linkButtons === 1 &&
      r.forbidden === 0 &&
      !r.hasRawBold &&
      !r.hasRawTick &&
      r.hasEscapedScript &&
      r.codeDir === "ltr" &&
      r.preDir === "ltr" &&
      r.cardOverflowX <= 0 &&
      r.notesFitsCard;
    check(
      "Update Available modal formats Markdown safely in available & skipped phases across Dark, Light, and RTL (#581)",
      notesOk(updateNotesAudit.darkLtr) &&
        notesOk(updateNotesAudit.darkRtl) &&
        notesOk(updateNotesAudit.lightSkipped) &&
        updateNotesAudit.darkLtr.notesBg === "rgb(30, 30, 30)" &&
        updateNotesAudit.lightSkipped.notesBg === "rgb(255, 255, 255)",
      JSON.stringify(updateNotesAudit),
    );

    // 12. Verify zero card/tab geometry jump across tabs and filters in Dark, Light, RTL, and narrow viewports (#583).
    const measureStableModals = async (envLabel) =>
      await inPage(`(async () => {
        const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
        const rectOf = (el) => {
          const r = el.getBoundingClientRect();
          return { x: Math.round(r.left * 10) / 10, y: Math.round(r.top * 10) / 10, w: Math.round(r.width * 10) / 10, h: Math.round(r.height * 10) / 10 };
        };
        const maxDelta = (a, b) => Math.max(Math.abs(a.x - b.x), Math.abs(a.y - b.y), Math.abs(a.w - b.w), Math.abs(a.h - b.h));

        const auditTabbedModal = async ({ openCmd, cardId, tabSel, filterId }) => {
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          window.xlideUi.act("toolbar", { command: openCmd });
          await sleep(80);
          const card = document.getElementById(cardId);
          if (!card) return { ok: false, reason: "missing #" + cardId };
          const tabs = [...card.querySelectorAll(tabSel)];
          if (tabs.length < 2) return { ok: false, reason: "fewer than 2 tabs in #" + cardId };

          const baseCard = rectOf(card);
          const baseTabs = tabs.map(rectOf);
          let worstCardDelta = 0;
          let worstTabDelta = 0;

          const checkNow = () => {
            worstCardDelta = Math.max(worstCardDelta, maxDelta(baseCard, rectOf(card)));
            const curTabs = [...card.querySelectorAll(tabSel)];
            for (let i = 0; i < Math.min(baseTabs.length, curTabs.length); i += 1) {
              worstTabDelta = Math.max(worstTabDelta, maxDelta(baseTabs[i], rectOf(curTabs[i])));
            }
          };

          for (const tab of tabs) {
            tab.click();
            await sleep(25);
            checkNow();
          }
          tabs[0].click();
          await sleep(25);
          checkNow();

          if (filterId) {
            const input = document.getElementById(filterId);
            if (input) {
              input.value = "zzzz-no-match-583";
              input.dispatchEvent(new Event("input", { bubbles: true }));
              await sleep(25);
              checkNow();
              input.value = "";
              input.dispatchEvent(new Event("input", { bubbles: true }));
              await sleep(25);
              checkNow();
            }
          }

          const fitsViewport = baseCard.x >= -1 && baseCard.y >= -1 && baseCard.x + baseCard.w <= window.innerWidth + 1 && baseCard.y + baseCard.h <= window.innerHeight + 1;
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          return {
            ok: worstCardDelta === 0 && worstTabDelta === 0 && fitsViewport,
            tabs: tabs.length,
            worstCardDelta,
            worstTabDelta,
            fitsViewport,
            card: baseCard,
          };
        };

        const hotkeys = await auditTabbedModal({
          openCmd: "openHotkeys",
          cardId: "hotkeys-card",
          tabSel: ".hotkeys-tab",
          filterId: "hotkeys-filter",
        });
        const themes = await auditTabbedModal({
          openCmd: "openThemes",
          cardId: "theme-card",
          tabSel: ".theme-tab",
          filterId: null,
        });
        const settings = await auditTabbedModal({
          openCmd: "openSettings",
          cardId: "settings-card",
          tabSel: ".settings-tab",
          filterId: "settings-filter",
        });
        const codestyle = await auditTabbedModal({
          openCmd: "openCodeStyle",
          cardId: "codestyle-card",
          tabSel: ".cs-subtab",
          filterId: null,
        });

        // Also audit filterable tool modals (Analysis Rules & Snippets) on desktop.
        const auditFilterModal = async ({ openCmd, cardId, filterId, extraToggleId }) => {
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          window.xlideUi.act("toolbar", { command: openCmd });
          await sleep(80);
          const card = document.getElementById(cardId);
          const input = document.getElementById(filterId);
          if (!card || !input) return { ok: false, reason: "missing #" + cardId };
          const baseCard = rectOf(card);
          const baseInput = rectOf(input);
          let worstCardDelta = 0;
          let worstInputDelta = 0;
          const checkNow = () => {
            worstCardDelta = Math.max(worstCardDelta, maxDelta(baseCard, rectOf(card)));
            worstInputDelta = Math.max(worstInputDelta, maxDelta(baseInput, rectOf(input)));
          };
          input.value = "zzzz-no-match-583";
          input.dispatchEvent(new Event("input", { bubbles: true }));
          await sleep(25);
          checkNow();
          if (extraToggleId) {
            const toggle = document.getElementById(extraToggleId);
            if (toggle) {
              toggle.click();
              await sleep(25);
              checkNow();
              toggle.click();
              await sleep(25);
              checkNow();
            }
          }
          input.value = "";
          input.dispatchEvent(new Event("input", { bubbles: true }));
          await sleep(25);
          checkNow();
          const fitsViewport = baseCard.x >= -1 && baseCard.y >= -1 && baseCard.x + baseCard.w <= window.innerWidth + 1 && baseCard.y + baseCard.h <= window.innerHeight + 1;
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          return { ok: worstCardDelta === 0 && worstInputDelta === 0 && fitsViewport, worstCardDelta, worstInputDelta, fitsViewport };
        };

        const analysisRules = await auditFilterModal({
          openCmd: "openAnalysisRules",
          cardId: "analysis-rules-card",
          filterId: "analysis-rules-search",
          extraToggleId: null,
        });
        const snippets = await auditFilterModal({
          openCmd: "openSnippets",
          cardId: "snippets-card",
          filterId: "snippets-filter",
          extraToggleId: "snippet-builtins-toggle",
        });

        // Quick Open (Ctrl+P): top-anchored so typing/clearing never moves the search input or top edge.
        const auditQuickOpen = async () => {
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "p", code: "KeyP", ctrlKey: true, bubbles: true, cancelable: true }));
          await sleep(60);
          const card = document.getElementById("quickopen-card");
          const input = document.getElementById("quickopen-input");
          if (!card || !input) return { ok: false, reason: "missing #quickopen-card" };
          const baseCard = rectOf(card);
          const baseInput = rectOf(input);
          let worstTopDelta = 0;
          let worstInputDelta = 0;
          const checkTop = () => {
            const cur = rectOf(card);
            worstTopDelta = Math.max(worstTopDelta, Math.abs(baseCard.x - cur.x), Math.abs(baseCard.y - cur.y), Math.abs(baseCard.w - cur.w));
            worstInputDelta = Math.max(worstInputDelta, maxDelta(baseInput, rectOf(input)));
          };
          input.value = "zzzz-no-match-583";
          input.dispatchEvent(new Event("input", { bubbles: true }));
          await sleep(25);
          checkTop();
          input.value = "";
          input.dispatchEvent(new Event("input", { bubbles: true }));
          await sleep(25);
          checkTop();
          const fitsViewport = baseCard.x >= -1 && baseCard.y >= -1 && baseCard.x + baseCard.w <= window.innerWidth + 1 && baseCard.y + baseCard.h <= window.innerHeight + 1;
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          return { ok: worstTopDelta === 0 && worstInputDelta === 0 && fitsViewport, worstTopDelta, worstInputDelta, fitsViewport, card: baseCard };
        };

        // Find All References: fixed default height so filtering and zoom never jump the card or filter bar.
        const auditReferences = async () => {
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          await window.xlideUi.act("references", { word: "Dim", open: "1" });
          await sleep(80);
          const card = document.getElementById("references-card");
          const input = document.getElementById("references-filter");
          if (!card || !input || input.hidden) return { ok: false, reason: "missing #references-card or hidden filter" };
          const baseCard = rectOf(card);
          const baseInput = rectOf(input);
          let worstCardDelta = 0;
          let worstInputDelta = 0;
          const checkNow = () => {
            worstCardDelta = Math.max(worstCardDelta, maxDelta(baseCard, rectOf(card)));
            worstInputDelta = Math.max(worstInputDelta, maxDelta(baseInput, rectOf(input)));
          };
          input.value = "zzzz-no-match-583";
          input.dispatchEvent(new Event("input", { bubbles: true }));
          await sleep(25);
          checkNow();
          input.value = "";
          input.dispatchEvent(new Event("input", { bubbles: true }));
          await sleep(25);
          checkNow();
          document.getElementById("references-zoom-in")?.click();
          await sleep(25);
          checkNow();
          document.getElementById("references-zoom-reset")?.click();
          await sleep(25);
          checkNow();
          const fitsViewport = baseCard.x >= -1 && baseCard.y >= -1 && baseCard.x + baseCard.w <= window.innerWidth + 1 && baseCard.y + baseCard.h <= window.innerHeight + 1;
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          return { ok: worstCardDelta === 0 && worstInputDelta === 0 && fitsViewport, worstCardDelta, worstInputDelta, fitsViewport, card: baseCard };
        };

        // Power Query Database Wizard: fixed height so switching connector kinds never jumps the card, dropdown, or footer buttons.
        const auditPqDbWizard = async () => {
          window.xlideUi.act("closeDialogs");
          await sleep(20);
          const prevHref = window.location.pathname + window.location.search + window.location.hash;
          try {
            const url = new URL(window.location.href);
            url.searchParams.set("pq", "1");
            history.replaceState(null, "", url.pathname + url.search + url.hash);
            await window.xlideUi.act("powerQuery", { press: "refreshList" });
            window.xlideUi.act("powerQuery", { press: "openModal" });
            let pqModal = null;
            for (let waited = 0; waited < 2000 && !pqModal; waited += 50) {
              pqModal = document.getElementById("pq-modal");
              if (!pqModal) await sleep(50);
            }
            const dbBtn = pqModal?.querySelectorAll(".pq-modal-head-actions button")[1];
            if (!dbBtn) return { ok: false, reason: "missing Add Database button in #pq-modal" };
            dbBtn.click();
            let card = null;
            for (let waited = 0; waited < 1000 && !card; waited += 40) {
              card = document.getElementById("pq-db-wizard-card");
              if (!card) await sleep(40);
            }
            const select = document.getElementById("pq-db-kind");
            const buttons = card?.querySelector(".modal-buttons");
            const head = card?.querySelector(".modal-head");
            const body = card?.querySelector(".pq-db-wizard-body");
            if (!card || !select || !buttons || !head || !body) return { ok: false, reason: "missing #pq-db-wizard-card controls" };
            const baseCard = rectOf(card);
            const baseSelect = rectOf(select);
            const baseButtons = rectOf(buttons);
            const headRect = rectOf(head);
            const bodyRect = rectOf(body);
            const headAligned = Math.abs(headRect.y - baseCard.y) <= 2 && bodyRect.y >= headRect.y + headRect.h + 6;
            let worstCardDelta = 0;
            let worstSelectDelta = 0;
            let worstButtonsDelta = 0;
            for (const opt of [...select.options]) {
              select.value = opt.value;
              select.dispatchEvent(new Event("change", { bubbles: true }));
              await sleep(20);
              worstCardDelta = Math.max(worstCardDelta, maxDelta(baseCard, rectOf(card)));
              worstSelectDelta = Math.max(worstSelectDelta, maxDelta(baseSelect, rectOf(select)));
              worstButtonsDelta = Math.max(worstButtonsDelta, maxDelta(baseButtons, rectOf(buttons)));
            }
            const fitsViewport = baseCard.x >= -1 && baseCard.y >= -1 && baseCard.x + baseCard.w <= window.innerWidth + 1 && baseCard.y + baseCard.h <= window.innerHeight + 1;
            card.querySelector(".modal-close")?.click();
            await sleep(25);
            window.xlideUi.act("powerQuery", { press: "closeModal" });
            await sleep(25);
            return {
              ok: worstCardDelta === 0 && worstSelectDelta === 0 && worstButtonsDelta === 0 && headAligned && fitsViewport,
              connectors: select.options.length,
              worstCardDelta,
              worstSelectDelta,
              worstButtonsDelta,
              headAligned,
              fitsViewport,
              card: baseCard,
            };
          } finally {
            history.replaceState(null, "", prevHref);
            window.xlideUi.act("closeDialogs");
            await sleep(20);
          }
        };

        const quickOpen = await auditQuickOpen();
        const references = await auditReferences();
        const pqDbWizard = await auditPqDbWizard();

        return { env: ${JSON.stringify(envLabel)}, hotkeys, themes, settings, codestyle, analysisRules, snippets, quickOpen, references, pqDbWizard };
      })()`);

    const envDarkLtr = await measureStableModals("dark-ltr-desktop");

    await inPage(
      `(async () => { window.xlideUi.act("settings", { key: "theme", value: "light" }); await new Promise((r) => setTimeout(r, 80)); })()`,
    );
    const envLightLtr = await measureStableModals("light-ltr-desktop");

    await inPage(
      `(async () => { window.xlideUi.act("settings", { key: "theme", value: "dark" }); document.documentElement.setAttribute("dir", "rtl"); await new Promise((r) => setTimeout(r, 80)); })()`,
    );
    const envDarkRtl = await measureStableModals("dark-rtl-desktop");
    await inPage(`document.documentElement.removeAttribute("dir")`);

    await send(
      "Emulation.setDeviceMetricsOverride",
      { width: 480, height: 720, deviceScaleFactor: 1, mobile: false },
      sessionId,
    );
    const envNarrow = await measureStableModals("dark-ltr-narrow-480x720");
    await send("Emulation.clearDeviceMetricsOverride", {}, sessionId);

    const allStable = (r) =>
      r &&
      r.hotkeys.ok &&
      r.themes.ok &&
      r.settings.ok &&
      r.codestyle.ok &&
      r.analysisRules.ok &&
      r.snippets.ok &&
      r.quickOpen.ok &&
      r.references.ok &&
      r.pqDbWizard.ok;
    check(
      "Tabbed and filterable modals keep 0px card/tab/filter jump across Dark, Light, RTL, and narrow 480x720 viewports (#583)",
      allStable(envDarkLtr) &&
        allStable(envLightLtr) &&
        allStable(envDarkRtl) &&
        allStable(envNarrow),
      JSON.stringify({ envDarkLtr, envLightLtr, envDarkRtl, envNarrow }),
    );

    // 13. Verify delayed automatic startup Update Available popups coordinate cleanly with standing modals,
    //     synchronous modal handoffs, stale transitions, manual checks, and closeDialogs cancellation (#584).
    const updateCoordAudit = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      const backdrops = () => document.querySelectorAll(".modal-backdrop").length;
      const sendUpdate = (phase, open, manual) => {
        window.xlideBridge.handle({
          type: "setUpdate",
          open,
          state: {
            phase,
            installed: "1.10.5",
            developmentBuild: false,
            loadedFrom: null,
            host: "Excel",
            feed: "https://api.github.com/repos/WilliamSmithEdward/xlide_vbide/releases/latest",
            checkedAt: "2026-12-28T12:00:00Z",
            manual,
            version: "1.10.6",
            tag: "v1.10.6",
            publishedAt: "2026-12-28T12:00:00Z",
            notes: "## Update\\n- Coordinated startup update.",
            page: "https://github.com/WilliamSmithEdward/xlide_vbide/releases/tag/v1.10.6",
            size: 1024,
            received: 0,
            path: null,
            pid: 0,
            exitCode: null,
            failure: null,
            skippedVersion: null,
          },
        });
      };

      // A. Deferred behind Settings, survives synchronous Settings -> Code Style handoff, opens once Code Style closes.
      window.xlideUi.act("closeDialogs");
      await sleep(30);
      window.xlideUi.act("toolbar", { command: "openSettings" });
      await sleep(60);
      sendUpdate("available", true, false);
      sendUpdate("available", true, false); // duplicate auto-update
      await sleep(40);
      const noStackOnSettings = !document.getElementById("update-card") && backdrops() === 1;

      document.getElementById("setting-open-codeStyle")?.click();
      await sleep(70);
      const survivedHandoff = !!document.getElementById("codestyle-card") && !document.getElementById("update-card") && backdrops() === 1;

      document.getElementById("codestyle-close")?.click();
      await sleep(80);
      const openedAfterDrain = !!document.getElementById("update-card") && backdrops() === 1;

      document.getElementById("update-close")?.click();
      await sleep(60);
      const stayedClosedAfterDismiss = !document.getElementById("update-card") && backdrops() === 0;

      // B. Stale transition (available -> skipped) clears deferred open so closing Settings opens nothing.
      window.xlideUi.act("toolbar", { command: "openSettings" });
      await sleep(60);
      sendUpdate("available", true, false);
      sendUpdate("skipped", false, false);
      document.getElementById("settings-close")?.click();
      await sleep(60);
      const staleSkippedCleared = !document.getElementById("update-card") && backdrops() === 0;

      // C. closeDialogs cancels pending deferred auto-update so harness is never interrupted afterward.
      window.xlideUi.act("toolbar", { command: "openSettings" });
      await sleep(60);
      sendUpdate("available", true, false);
      window.xlideUi.act("closeDialogs");
      await sleep(60);
      const cancelClearedDeferred = !document.getElementById("update-card") && backdrops() === 0;

      // D. Manual check (manual: true) opens immediately even when another modal is open.
      window.xlideUi.act("toolbar", { command: "openSettings" });
      await sleep(60);
      sendUpdate("available", true, false);
      sendUpdate("available", true, true);
      await sleep(50);
      const manualOpenedImmediately = !!document.getElementById("update-card");
      window.xlideUi.act("closeDialogs");
      await sleep(40);
      const cleanAfterAll = !document.getElementById("update-card") && backdrops() === 0;

      return {
        noStackOnSettings,
        survivedHandoff,
        openedAfterDrain,
        stayedClosedAfterDismiss,
        staleSkippedCleared,
        cancelClearedDeferred,
        manualOpenedImmediately,
        cleanAfterAll,
      };
    })()`);
    check(
      "Delayed automatic Update Available popups defer behind standing modals/handoffs, clear on skip/closeDialogs, and open immediately when manual (#584)",
      updateCoordAudit &&
        updateCoordAudit.noStackOnSettings &&
        updateCoordAudit.survivedHandoff &&
        updateCoordAudit.openedAfterDrain &&
        updateCoordAudit.stayedClosedAfterDismiss &&
        updateCoordAudit.staleSkippedCleared &&
        updateCoordAudit.cancelClearedDeferred &&
        updateCoordAudit.manualOpenedImmediately &&
        updateCoordAudit.cleanAfterAll,
      JSON.stringify(updateCoordAudit),
    );

    // 14. Verify UserForm Designer split divider (.designer-splitter) renders a visible, contrasting
    //     full-span track, axis resize cursors, hover/active-drag feedback, and readable collapse
    //     chevron hover contrast across Dark, Light, High Contrast, palettes, stacked/beside, and RTL (#633).
    const mouse = (type, x, y, extra = {}) =>
      send(
        "Input.dispatchMouseEvent",
        { type, x: Math.round(x), y: Math.round(y), button: "left", ...extra },
        sessionId,
      );
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

    await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideUi.act("closeDialogs");
      window.xlideBridge.handle({
        type: "setModules",
        modules: ["Module1", "Module2", "UserForm1"],
        projects: ["Book1.xlsm", "Book1.xlsm", "Book1.xlsm"],
        faces: [null, null, "design"],
        active: "UserForm1",
        activeProject: "Book1.xlsm",
        activeFace: "design",
        dirty: [false, false, false],
      });
      await pause(60);
      window.xlideBridge.handle({
        type: "formMarkup",
        moduleName: "UserForm1",
        project: "Book1.xlsm",
        markup: '<Form Name="UserForm1" Caption="Find and Replace" Width="260" Height="160">\\n  <CommandButton Name="OkButton" Caption="OK" Left="172" Top="100" Width="72" Height="24" />\\n</Form>',
        reason: null,
        form: { width: 260, height: 160, caption: "Find and Replace", innerWidth: 248, innerHeight: 132 },
        controls: [
          { name: "OkButton", kind: "CommandButton", container: "", left: 172, top: 100, width: 72, height: 24, caption: "OK" },
        ],
      });
      await pause(80);
    })()`);

    const inspectDesignerSplitter = async (
      theme,
      expectMinEdgeContrast,
      rtl = false,
    ) =>
      await inPage(`(async () => {
        const pause = (ms) => new Promise((r) => setTimeout(r, ms));
        window.xlideUi.act("settings", { key: "theme", value: ${JSON.stringify(theme)} });
        if (${rtl ? "true" : "false"}) document.documentElement.setAttribute("dir", "rtl");
        else document.documentElement.removeAttribute("dir");
        await pause(70);

        const parseRgba = (str) => {
          const m = str && str.match(/rgba?\\(\\s*([\\d.]+)\\s*,\\s*([\\d.]+)\\s*,\\s*([\\d.]+)(?:\\s*,\\s*([\\d.]+))?\\s*\\)/i);
          if (!m) return null;
          return { r: Number(m[1]), g: Number(m[2]), b: Number(m[3]), a: m[4] === undefined ? 1 : Number(m[4]) };
        };
        const composite = (fg, bg) => {
          const a = fg.a;
          return {
            r: fg.r * a + bg.r * (1 - a),
            g: fg.g * a + bg.g * (1 - a),
            b: fg.b * a + bg.b * (1 - a),
            a: 1,
          };
        };
        const lum = (c) => {
          const ch = [c.r, c.g, c.b].map((v) => {
            const u = v / 255;
            return u <= 0.03928 ? u / 12.92 : ((u + 0.055) / 1.055) ** 2.4;
          });
          return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2];
        };
        const contrast = (a, b) => {
          const l1 = lum(a);
          const l2 = lum(b);
          return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
        };

        const view = document.querySelector('.designer-view[data-module="UserForm1"]');
        const splitter = view?.querySelector(".designer-splitter");
        const canvasHalf = view?.querySelector(".designer-canvas-half");
        if (!view || !splitter || !canvasHalf) return { ok: false, reason: "missing designer DOM" };

        const ensureMode = async (wantStacked) => {
          const isStacked = view.classList.contains("stacked");
          if (isStacked !== wantStacked) {
            splitter.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
            await pause(50);
          }
        };

        const sample = (mode) => {
          const vr = view.getBoundingClientRect();
          const sr = splitter.getBoundingClientRect();
          const viewBg = parseRgba(getComputedStyle(view).backgroundColor) || { r: 30, g: 30, b: 30, a: 1 };
          const cs = getComputedStyle(splitter);
          const rawTrack = parseRgba(cs.backgroundColor) || { r: 0, g: 0, b: 0, a: 0 };
          const track = composite(rawTrack, viewBg);
          const edgeColorStr = mode === "stacked" ? cs.borderTopColor : cs.borderLeftColor;
          const rawEdge = parseRgba(edgeColorStr) || { r: 0, g: 0, b: 0, a: 0 };
          const edge = composite(rawEdge, viewBg);
          const trackVisible = rawTrack.a > 0 && (Math.abs(track.r - viewBg.r) + Math.abs(track.g - viewBg.g) + Math.abs(track.b - viewBg.b)) >= 12;
          const edgeContrast = Math.round(contrast(edge, viewBg) * 100) / 100;
          const bordersOk =
            mode === "stacked"
              ? cs.borderTopWidth === "1px" && cs.borderBottomWidth === "1px" && cs.borderLeftWidth === "0px" && cs.borderRightWidth === "0px"
              : cs.borderLeftWidth === "1px" && cs.borderRightWidth === "1px" && cs.borderTopWidth === "0px" && cs.borderBottomWidth === "0px";
          const spanOk =
            mode === "stacked"
              ? Math.abs(sr.width - vr.width) <= 1 && Math.round(sr.height) === 6 && cs.cursor === "ns-resize"
              : Math.abs(sr.height - vr.height) <= 1 && Math.round(sr.width) === 6 && cs.cursor === "ew-resize";
          return {
            trackBg: cs.backgroundColor,
            edgeColor: edgeColorStr,
            edgeContrast,
            borders: [cs.borderTopWidth, cs.borderRightWidth, cs.borderBottomWidth, cs.borderLeftWidth].join(" "),
            cursor: cs.cursor,
            rect: { w: Math.round(sr.width), h: Math.round(sr.height), vw: Math.round(vr.width), vh: Math.round(vr.height) },
            ok: trackVisible && bordersOk && spanOk && edgeContrast >= ${expectMinEdgeContrast},
          };
        };

        await ensureMode(true);
        const stacked = sample("stacked");
        await ensureMode(false);
        const beside = sample("beside");
        await ensureMode(true);
        document.documentElement.removeAttribute("dir");
        return { theme: ${JSON.stringify(theme)}, rtl: ${rtl ? "true" : "false"}, stacked, beside, ok: stacked.ok && beside.ok };
      })()`);

    await mouse("mouseMoved", 4, 4);
    await sleep(30);

    const splitterThemes = [];
    for (const [theme, minEdge] of [
      ["dark", 3.0],
      ["light", 3.0],
      ["high-contrast-dark", 4.5],
      ["high-contrast-light", 4.5],
      ["royal-blue", 3.0],
      ["solarized-light", 3.0],
    ]) {
      splitterThemes.push(await inspectDesignerSplitter(theme, minEdge, false));
    }
    splitterThemes.push(await inspectDesignerSplitter("dark", 3.0, true));
    splitterThemes.push(await inspectDesignerSplitter("light", 3.0, true));

    // Verify real pointer hover over splitter track vs collapse button, active drag feedback,
    // all 4 collapsed orientation x half combinations (0px overhang, hidden grip, disabled resize/flip,
    // full-pane expansion), RTL beside drag/keyboard direction, and SCM splitter grip promotion.
    const auditSplitterInteractions = async (theme) => {
      const boxes = await inPage(`(async () => {
        const pause = (ms) => new Promise((r) => setTimeout(r, ms));
        window.xlideUi.act("settings", { key: "theme", value: ${JSON.stringify(theme)} });
        await pause(70);
        const view = document.querySelector('.designer-view[data-module="UserForm1"]');
        const splitter = view.querySelector(".designer-splitter");
        const collapseMarkup = view.querySelector(".designer-collapse-markup");
        if (!view.classList.contains("stacked")) {
          splitter.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
          await pause(50);
        }
        const sr = splitter.getBoundingClientRect();
        const cr = collapseMarkup.getBoundingClientRect();
        const mr = view.querySelector(".designer-markup-half").getBoundingClientRect();
        const probe = document.createElement("div");
        probe.style.background = "var(--sf-color-accent)";
        probe.style.color = "var(--sf-color-on-brand)";
        document.body.appendChild(probe);
        const accentRgb = getComputedStyle(probe).backgroundColor;
        const onBrandRgb = getComputedStyle(probe).color;
        probe.style.background = "var(--sf-color-brand)";
        const brandRgb = getComputedStyle(probe).backgroundColor;
        probe.remove();
        return {
          restTrackBg: getComputedStyle(splitter).backgroundColor,
          accentRgb,
          brandRgb,
          onBrandRgb,
          // Pick a spot on the splitter far to the left of the centered collapse buttons & grip.
          trackPt: { x: sr.left + 28, y: sr.top + sr.height / 2 },
          btnPt: { x: cr.left + cr.width / 2, y: cr.top + cr.height / 2 },
          markupH: mr.height,
        };
      })()`);

      // 1) Hover the splitter track away from the collapse buttons.
      await mouse("mouseMoved", boxes.trackPt.x, boxes.trackPt.y);
      await sleep(50);
      const trackHover = await inPage(`(() => {
        const splitter = document.querySelector('.designer-view[data-module="UserForm1"] .designer-splitter');
        const grip = splitter.querySelector(".designer-splitter-grip");
        const scs = getComputedStyle(splitter);
        const gcs = getComputedStyle(grip);
        return { bg: scs.backgroundColor, gripBg: gcs.backgroundColor, gripOpacity: Number(gcs.opacity) };
      })()`);

      // 2) Drag the splitter upward by 36px and verify .dragging class + accent highlight mid-drag + resized markup height.
      await mouse("mousePressed", boxes.trackPt.x, boxes.trackPt.y, {
        buttons: 1,
        clickCount: 1,
      });
      await mouse("mouseMoved", boxes.trackPt.x, boxes.trackPt.y - 36, {
        buttons: 1,
      });
      await sleep(40);
      const midDrag = await inPage(`(() => {
        const view = document.querySelector('.designer-view[data-module="UserForm1"]');
        const splitter = view.querySelector(".designer-splitter");
        return {
          hasDragging: splitter.classList.contains("dragging"),
          bg: getComputedStyle(splitter).backgroundColor,
          markupH: view.querySelector(".designer-markup-half").getBoundingClientRect().height,
        };
      })()`);
      await mouse("mouseReleased", boxes.trackPt.x, boxes.trackPt.y - 36, {
        clickCount: 1,
      });
      await sleep(40);

      // 3) Hover the collapse button (re-measuring its rect after the 36px drag above!):
      //    button highlights with readable brand/on-brand colors while splitter track returns to rest.
      const btnPtAfterDrag = await inPage(`(() => {
        const cr = document.querySelector('.designer-view[data-module="UserForm1"] .designer-collapse-markup').getBoundingClientRect();
        return { x: cr.left + cr.width / 2, y: cr.top + cr.height / 2 };
      })()`);
      await mouse("mouseMoved", btnPtAfterDrag.x, btnPtAfterDrag.y);
      await sleep(50);
      const btnHover = await inPage(`(() => {
        const view = document.querySelector('.designer-view[data-module="UserForm1"]');
        const splitter = view.querySelector(".designer-splitter");
        const btn = view.querySelector(".designer-collapse-markup");
        const bcs = getComputedStyle(btn);
        return {
          splitterBg: getComputedStyle(splitter).backgroundColor,
          btnBg: bcs.backgroundColor,
          btnFg: bcs.color,
        };
      })()`);

      // 4) Collapse and restore both halves across both stacked and beside orientations:
      //    - grip hidden, aria-disabled="true", tabIndex === -1, default cursor
      //    - remaining half expands to full view span - 6px (even after --designer-markup-size was set!)
      //    - both 15x15px collapse buttons stay 100% contained within .designer-view (0px overhang)
      //    - dblclick and Enter/Arrow* keydowns on splitter are ignored while collapsed
      const collapseCheck = await inPage(`(async () => {
        const pause = (ms) => new Promise((r) => setTimeout(r, ms));
        const view = document.querySelector('.designer-view[data-module="UserForm1"]');
        const splitter = view.querySelector(".designer-splitter");
        const grip = splitter.querySelector(".designer-splitter-grip");
        const btnMarkup = view.querySelector(".designer-collapse-markup");
        const btnCanvas = view.querySelector(".designer-collapse-canvas");
        const markupHalf = view.querySelector(".designer-markup-half");
        const canvasHalf = view.querySelector(".designer-canvas-half");
        const cases = [];

        for (const mode of ["stacked", "beside"]) {
          const isStacked = view.classList.contains("stacked");
          if ((mode === "stacked") !== isStacked) {
            splitter.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
            await pause(50);
          }
          for (const [which, btn, otherBtn, otherHalf] of [
            ["markup", btnMarkup, btnCanvas, canvasHalf],
            ["canvas", btnCanvas, btnMarkup, markupHalf],
          ]) {
            btn.click();
            await pause(45);
            const vr = view.getBoundingClientRect();
            const sr = splitter.getBoundingClientRect();
            const or = otherHalf.getBoundingClientRect();
            const br = btn.getBoundingClientRect();
            const inside = (r) =>
              r.width >= 14 &&
              r.height >= 14 &&
              r.left >= vr.left - 0.5 &&
              r.right <= vr.right + 0.5 &&
              r.top >= vr.top - 0.5 &&
              r.bottom <= vr.bottom + 0.5;
            const otherBtnHidden = getComputedStyle(otherBtn).display === "none";
            const viewSpan = mode === "stacked" ? vr.height : vr.width;
            const otherSpan = mode === "stacked" ? or.height : or.width;
            const splitSpan = mode === "stacked" ? sr.height : sr.width;
            const ariaDisabled = splitter.getAttribute("aria-disabled") === "true" && splitter.tabIndex === -1;
            const gripHidden = getComputedStyle(grip).display === "none";
            const cursorDefault = getComputedStyle(splitter).cursor === "default";

            // Attempt dblclick + Enter + Arrow resize while collapsed; none may mutate orientation or state.
            splitter.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
            for (const key of ["Enter", "ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"]) {
              splitter.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }));
            }
            await pause(30);
            const modeUnchanged = view.classList.contains("stacked") === (mode === "stacked");
            const stillCollapsed = view.classList.contains("hide-" + which);

            btn.click();
            await pause(45);
            const restored =
              !view.classList.contains("hide-markup") &&
              !view.classList.contains("hide-canvas") &&
              splitter.getAttribute("aria-disabled") === null &&
              splitter.tabIndex === 0 &&
              getComputedStyle(grip).display !== "none" &&
              getComputedStyle(otherBtn).display !== "none";

            cases.push({
              caseId: mode + ":" + which,
              ok:
                ariaDisabled &&
                gripHidden &&
                otherBtnHidden &&
                cursorDefault &&
                Math.round(splitSpan) === 6 &&
                Math.abs(otherSpan - (viewSpan - 6)) <= 2 &&
                inside(br) &&
                modeUnchanged &&
                stillCollapsed &&
                restored,
              otherSpan: Math.round(otherSpan),
              expectedSpan: Math.round(viewSpan - 6),
              insideBtn: inside(br),
              otherBtnHidden,
            });
          }
        }
        if (!view.classList.contains("stacked")) {
          splitter.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
          await pause(40);
        }
        return { allOk: cases.every((c) => c.ok), cases };
      })()`);

      await mouse("mouseMoved", 4, 4);
      await sleep(30);

      return {
        theme,
        trackHoverOk:
          trackHover.bg === boxes.accentRgb &&
          trackHover.gripBg === "rgb(255, 255, 255)" &&
          trackHover.gripOpacity >= 0.85,
        dragOk:
          midDrag.hasDragging &&
          midDrag.bg === boxes.accentRgb &&
          midDrag.markupH >= boxes.markupH + 20,
        btnHoverOk:
          btnHover.btnBg === boxes.brandRgb &&
          btnHover.btnFg === boxes.onBrandRgb &&
          btnHover.splitterBg === boxes.restTrackBg,
        collapseOk: collapseCheck.allOk,
        detail: { boxes, trackHover, midDrag, btnHover, collapseCheck },
      };
    };

    const interactLight = await auditSplitterInteractions("light");
    const interactDark = await auditSplitterInteractions("dark");

    // 5) Verify RTL (<html dir="rtl">) beside-mode chevrons, keyboard ArrowRight/ArrowLeft, and pointer drag
    //    stay aligned with .designer-view's physical LTR isolation, plus #scm-splitter .dragging grip promotion.
    const rtlAndScmParity = await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      document.documentElement.setAttribute("dir", "rtl");
      await pause(40);
      const view = document.querySelector('.designer-view[data-module="UserForm1"]');
      const splitter = view.querySelector(".designer-splitter");
      const markupHalf = view.querySelector(".designer-markup-half");
      const canvasHalf = view.querySelector(".designer-canvas-half");
      if (view.classList.contains("stacked")) {
        splitter.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
        await pause(50);
      }
      const mr0 = markupHalf.getBoundingClientRect();
      const cr0 = canvasHalf.getBoundingClientRect();
      const markupOnLeft = mr0.left < cr0.left;
      const mSvg = new DOMMatrixReadOnly(getComputedStyle(view.querySelector(".designer-collapse-markup svg")).transform);
      const cSvg = new DOMMatrixReadOnly(getComputedStyle(view.querySelector(".designer-collapse-canvas svg")).transform);
      // rotate(-90deg) -> b = -1 (points left toward markupHalf); rotate(90deg) -> b = +1 (points right toward canvasHalf).
      const chevronsPointAtTargets = mSvg.b < -0.9 && cSvg.b > 0.9;

      splitter.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true }));
      await pause(30);
      const mrAfterArrow = markupHalf.getBoundingClientRect().width;
      const arrowGrewRight = Math.round(mrAfterArrow - mr0.width) === 24;

      const sr = splitter.getBoundingClientRect();
      const sx = sr.left + sr.width / 2;
      const sy = sr.top + 16;
      splitter.dispatchEvent(new PointerEvent("pointerdown", { pointerId: 7, button: 0, buttons: 1, clientX: sx, clientY: sy, bubbles: true, cancelable: true }));
      window.dispatchEvent(new PointerEvent("pointermove", { pointerId: 7, button: 0, buttons: 1, clientX: sx + 32, clientY: sy, bubbles: true, cancelable: true }));
      const mrAfterDrag = markupHalf.getBoundingClientRect().width;
      window.dispatchEvent(new PointerEvent("pointerup", { pointerId: 7, button: 0, buttons: 0, clientX: sx + 32, clientY: sy, bubbles: true, cancelable: true }));
      await pause(30);
      const dragGrewRight = Math.round(mrAfterDrag - mrAfterArrow) >= 28;

      splitter.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }));
      document.documentElement.removeAttribute("dir");
      await pause(30);

      // Verify #scm-splitter toggles .dragging and promotes #scm-grip to white >= 0.85 opacity.
      const scmSplitter = document.getElementById("scm-splitter");
      const scmGrip = document.getElementById("scm-grip");
      const probe = document.createElement("div");
      probe.style.background = "var(--sf-color-accent)";
      document.body.appendChild(probe);
      const accentRgb = getComputedStyle(probe).backgroundColor;
      probe.remove();
      scmSplitter.dispatchEvent(new PointerEvent("pointerdown", { pointerId: 8, button: 0, buttons: 1, clientX: 100, clientY: 100, bubbles: true, cancelable: true }));
      const scmDragging = scmSplitter.classList.contains("dragging");
      const scmBg = getComputedStyle(scmSplitter).backgroundColor;
      const scmGripCs = getComputedStyle(scmGrip);
      const scmGripBg = scmGripCs.backgroundColor;
      const scmGripOpacity = scmGripCs.opacity;
      const scmGripOk = scmGripBg === "rgb(255, 255, 255)" && Number(scmGripOpacity) >= 0.85;
      window.dispatchEvent(new PointerEvent("pointerup", { pointerId: 8, button: 0, buttons: 0, clientX: 100, clientY: 100, bubbles: true, cancelable: true }));
      const scmReleased = !scmSplitter.classList.contains("dragging");

      return {
        rtlBesideOk: markupOnLeft && chevronsPointAtTargets && arrowGrewRight && dragGrewRight,
        scmParityOk: scmDragging && scmBg === accentRgb && scmGripOk && scmReleased,
        detail: { markupOnLeft, chevronsPointAtTargets, arrowGrewRight, dragGrewRight, scmDragging, scmBg, accentRgb, scmGripBg, scmGripOpacity, scmReleased },
      };
    })()`);

    // Verify tab unsaved-dot visibility, 9px sizing, hover swap choreography, and workbench
    // codicon sizing (#658: Monaco's base codicon.css must stay inside @layer sf.reset).
    await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideUi.act("settings", { key: "theme", value: "dark" });
      window.xlideBridge.handle({
        type: "setModules",
        modules: ["ThisWorkbook", "Module1"],
        projects: ["Book1.xlsm", "Book1.xlsm"],
        active: "ThisWorkbook",
        activeProject: "Book1.xlsm",
        activeFace: null,
        dirty: [false, true],
      });
      await pause(80);
    })()`);

    await send("Input.dispatchMouseEvent", { type: "mouseMoved", x: 10, y: 300 }, sessionId);
    await sleep(60);
    const tabDotBeforeHover = await inPage(`(() => {
      const cleanTab = document.querySelector('.tab[data-module="ThisWorkbook"]');
      const dirtyTab = document.querySelector('.tab[data-module="Module1"]');
      const cleanDot = cleanTab?.querySelector('.tab-dirty');
      const cleanClose = cleanTab?.querySelector('.tab-close');
      const dirtyDot = dirtyTab?.querySelector('.tab-dirty');
      const dirtyClose = dirtyTab?.querySelector('.tab-close');
      const emptyIcon = document.querySelector('#empty-view .codicon, .empty-view .codicon');
      const dockCloseIcon = document.querySelector('.dock-close .codicon');
      const rect = dirtyTab?.getBoundingClientRect();
      return {
        cleanHidden: cleanDot?.hidden === true,
        cleanDotDisplay: cleanDot ? getComputedStyle(cleanDot).display : null,
        cleanDotWidth: cleanDot ? cleanDot.getBoundingClientRect().width : null,
        cleanCloseDisplay: cleanClose ? getComputedStyle(cleanClose).display : null,
        cleanCloseFontSize: cleanClose ? getComputedStyle(cleanClose).fontSize : null,
        dirtyHidden: dirtyDot?.hidden === false,
        dirtyDotDisplay: dirtyDot ? getComputedStyle(dirtyDot).display : null,
        dirtyDotFontSize: dirtyDot ? getComputedStyle(dirtyDot).fontSize : null,
        dirtyDotWidth: dirtyDot ? dirtyDot.getBoundingClientRect().width : null,
        dirtyCloseDisplay: dirtyClose ? getComputedStyle(dirtyClose).display : null,
        emptyIconFontSize: emptyIcon ? getComputedStyle(emptyIcon).fontSize : null,
        dockCloseFontSize: dockCloseIcon ? getComputedStyle(dockCloseIcon).fontSize : null,
        dirtyCenter: rect ? { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 } : null,
      };
    })()`);

    let tabDotHovered = null;
    if (tabDotBeforeHover?.dirtyCenter) {
      await send(
        "Input.dispatchMouseEvent",
        { type: "mouseMoved", x: tabDotBeforeHover.dirtyCenter.x, y: tabDotBeforeHover.dirtyCenter.y },
        sessionId,
      );
      await sleep(80);
      tabDotHovered = await inPage(`(() => {
        const dirtyTab = document.querySelector('.tab[data-module="Module1"]');
        const dirtyDot = dirtyTab?.querySelector('.tab-dirty');
        const dirtyClose = dirtyTab?.querySelector('.tab-close');
        return {
          dirtyDotDisplay: dirtyDot ? getComputedStyle(dirtyDot).display : null,
          dirtyCloseDisplay: dirtyClose ? getComputedStyle(dirtyClose).display : null,
          dirtyCloseOpacity: dirtyClose ? getComputedStyle(dirtyClose).opacity : null,
        };
      })()`);
      await send("Input.dispatchMouseEvent", { type: "mouseMoved", x: 10, y: 300 }, sessionId);
      await sleep(50);
    }

    // Transition dirty -> clean (simulating Save) and verify dot disappears cleanly.
    const tabDotAfterSave = await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideBridge.handle({
        type: "setModules",
        modules: ["ThisWorkbook", "Module1"],
        projects: ["Book1.xlsm", "Book1.xlsm"],
        active: "ThisWorkbook",
        activeProject: "Book1.xlsm",
        activeFace: null,
        dirty: [false, false],
      });
      await pause(80);
      const savedTab = document.querySelector('.tab[data-module="Module1"]');
      const savedDot = savedTab?.querySelector('.tab-dirty');
      return {
        hasDirtyClass: savedTab?.classList.contains('dirty') === true,
        savedDotHidden: savedDot?.hidden === true,
        savedDotDisplay: savedDot ? getComputedStyle(savedDot).display : null,
        savedDotWidth: savedDot ? savedDot.getBoundingClientRect().width : null,
      };
    })()`);

    // Bug #6 (#670): verify dirty tabs never leak Private Use Area glyph U+EA71 into the
    // Chromium AXTree / Windows UIA accessible name, across English and Japanese locales,
    // VBA/Designer/Power Query faces, and problem badges.
    await send("Accessibility.enable", {}, sessionId);
    const readTabAxNames = async () => {
      const tree = await send("Accessibility.getFullAXTree", {}, sessionId);
      const nodes = Array.isArray(tree?.nodes) ? tree.nodes : [];
      return nodes
        .filter((n) => n?.role?.value === "tab" && !n.ignored)
        .map((n) => String(n?.name?.value ?? ""));
    };
    const puaRe = /[\uE000-\uF8FF]/;

    const a11yEn = await (async () => {
      await inPage(`(async () => {
        const pause = (ms) => new Promise((r) => setTimeout(r, ms));
        window.xlideUi.act("settings", { key: "language", value: "en" });
        window.xlideBridge.handle({
          type: "setModules",
          modules: ["ThisWorkbook", "Module1", "UserForm1", "SalesQuery"],
          projects: ["Book1.xlsm", "Book1.xlsm", "Book1.xlsm", "Book1.xlsm"],
          faces: [null, null, "design", "pq"],
          active: "Module1",
          activeProject: "Book1.xlsm",
          activeFace: null,
          dirty: [false, true, false, false],
        });
        window.xlideBridge.workspace.setFaceDirty(
          { module: "UserForm1", project: "Book1.xlsm", face: "design" },
          true,
        );
        window.xlideBridge.workspace.setFaceDirty(
          { module: "SalesQuery", project: "Book1.xlsm", face: "pq" },
          true,
        );
        await pause(100);
      })()`);
      const dom = await inPage(`(() => {
        return [...document.querySelectorAll('.tab')].map((tab) => ({
          module: tab.dataset.module,
          face: tab.dataset.face || null,
          dirty: tab.classList.contains('dirty'),
          dotAriaHidden: tab.querySelector('.tab-dirty')?.getAttribute('aria-hidden') ?? null,
          ariaLabel: tab.getAttribute('aria-label'),
        }));
      })()`);
      const axNames = await readTabAxNames();
      return { dom, axNames };
    })();

    const a11yJa = await (async () => {
      await inPage(`(async () => {
        const pause = (ms) => new Promise((r) => setTimeout(r, ms));
        window.xlideUi.act("settings", { key: "language", value: "ja" });
        await pause(100);
      })()`);
      const axNames = await readTabAxNames();
      await inPage(`(async () => {
        const pause = (ms) => new Promise((r) => setTimeout(r, ms));
        window.xlideUi.act("settings", { key: "language", value: "en" });
        await pause(80);
      })()`);
      return { axNames };
    })();

    check(
      "Dirty tabs keep .tab-dirty aria-hidden=true and expose clean localized AXTree names without PUA U+EA71 (#670)",
      a11yEn.dom.length >= 4 &&
        a11yEn.dom.every((row) => row.dotAriaHidden === "true") &&
        a11yEn.axNames.length >= 4 &&
        a11yEn.axNames.every((name) => !puaRe.test(name)) &&
        a11yEn.axNames.some((name) => name === "ThisWorkbook") &&
        a11yEn.axNames.some((name) => name.includes("Module1") && name.includes("Unsaved changes")) &&
        a11yEn.axNames.some((name) => name.includes("UserForm1") && name.includes("Unapplied form designer")) &&
        a11yEn.axNames.some((name) => name.includes("SalesQuery") && name.includes("Unapplied Power Query")) &&
        a11yJa.axNames.length >= 4 &&
        a11yJa.axNames.every((name) => !puaRe.test(name)) &&
        a11yJa.axNames.some((name) => name.includes("Module1") && !name.includes("Unsaved changes")),
      JSON.stringify({ a11yEn, a11yJa }),
    );

    check(
      "Clean tabs hide .tab-dirty, dirty tabs swap close box for 9px dot and restore close box on hover, and workbench codicons keep StarfallCSS sizes (#658)",
      tabDotBeforeHover?.cleanHidden === true &&
        tabDotBeforeHover?.cleanDotDisplay === "none" &&
        tabDotBeforeHover?.cleanDotWidth === 0 &&
        tabDotBeforeHover?.cleanCloseDisplay !== "none" &&
        tabDotBeforeHover?.cleanCloseFontSize === "13px" &&
        tabDotBeforeHover?.dirtyHidden === true &&
        tabDotBeforeHover?.dirtyDotDisplay !== "none" &&
        tabDotBeforeHover?.dirtyDotFontSize === "9px" &&
        tabDotBeforeHover?.dirtyDotWidth > 0 &&
        tabDotBeforeHover?.dirtyCloseDisplay === "none" &&
        tabDotBeforeHover?.emptyIconFontSize === "44px" &&
        tabDotBeforeHover?.dockCloseFontSize === "13px" &&
        tabDotHovered?.dirtyDotDisplay === "none" &&
        tabDotHovered?.dirtyCloseDisplay !== "none" &&
        tabDotHovered?.dirtyCloseOpacity === "1" &&
        tabDotAfterSave?.hasDirtyClass === false &&
        tabDotAfterSave?.savedDotHidden === true &&
        tabDotAfterSave?.savedDotDisplay === "none" &&
        tabDotAfterSave?.savedDotWidth === 0,
      JSON.stringify({ tabDotBeforeHover, tabDotHovered, tabDotAfterSave }),
    );

    // Restore demo tabs and dark theme cleanly.
    await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideUi.act("settings", { key: "theme", value: "dark" });
      window.xlideBridge.handle({
        type: "setModules",
        modules: ["Module1", "Module2"],
        projects: ["Book1.xlsm", "Book1.xlsm"],
        active: "Module1",
        activeProject: "Book1.xlsm",
        activeFace: null,
        dirty: [false, false],
      });
      await pause(50);
    })()`);

    check(
      "UserForm Designer split divider renders >= 3:1 contrasting borders across themes, full-pane collapse without overhang, RTL beside resize parity, and SCM splitter grip parity (#633)",
      splitterThemes.every((t) => t.ok) &&
        interactLight.trackHoverOk &&
        interactLight.dragOk &&
        interactLight.btnHoverOk &&
        interactLight.collapseOk &&
        interactDark.trackHoverOk &&
        interactDark.dragOk &&
        interactDark.btnHoverOk &&
        interactDark.collapseOk &&
        rtlAndScmParity.rtlBesideOk &&
        rtlAndScmParity.scmParityOk,
      JSON.stringify({
        failedThemes: splitterThemes.filter((t) => !t.ok),
        interactLight: {
          trackHoverOk: interactLight.trackHoverOk,
          dragOk: interactLight.dragOk,
          btnHoverOk: interactLight.btnHoverOk,
          collapseOk: interactLight.collapseOk,
        },
        interactDark: {
          trackHoverOk: interactDark.trackHoverOk,
          dragOk: interactDark.dragOk,
          btnHoverOk: interactDark.btnHoverOk,
          collapseOk: interactDark.collapseOk,
        },
        rtlAndScmParity,
      }),
    );

    // Verify #bp-rule-card (Breakpoint Condition / Hit Count / Logpoint modal, #637) keeps >= 14px
    // inset padding, single-line nowrap labels/title/buttons without overflow clipping, static header,
    // and viewport containment across Dark, Light, Dark RTL, and Narrow 480x720.
    const bpRuleAudit = await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      const openRuleModal = async () => {
        document.querySelector('.panel-tab[data-panel="breakpoints"]')?.click();
        await pause(40);
        const editBtn = document.querySelector('#breakpoints [data-bp-edit="0"]');
        editBtn?.click();
        await pause(40);
        return document.getElementById("bp-rule-card");
      };
      const measureEnv = async (theme, rtl) => {
        window.xlideUi.act("settings", { key: "theme", value: theme });
        if (rtl) document.documentElement.setAttribute("dir", "rtl");
        else document.documentElement.removeAttribute("dir");
        await pause(40);
        const card = await openRuleModal();
        if (!card) return { ok: false, reason: "no-card" };
        const cr = card.getBoundingClientRect();
        const cs = getComputedStyle(card);
        const head = card.querySelector(".modal-head");
        const headPos = head ? getComputedStyle(head).position : "";
        const title = card.querySelector(".health-title, .modal-title");
        const tr = title?.getBoundingClientRect();
        const labels = [...card.querySelectorAll(".bp-rule-field label")];
        const btns = [...card.querySelectorAll(".modal-button")];
        const nowrapOk =
          Boolean(title) &&
          getComputedStyle(title).whiteSpace === "nowrap" &&
          labels.every((l) => getComputedStyle(l).whiteSpace === "nowrap") &&
          btns.every((b) => getComputedStyle(b).whiteSpace === "nowrap");
        const padOk =
          Number.parseFloat(cs.paddingTop) >= 14 &&
          Number.parseFloat(cs.paddingRight) >= 14 &&
          Number.parseFloat(cs.paddingBottom) >= 14 &&
          Number.parseFloat(cs.paddingLeft) >= 14;
        const insetOk =
          Boolean(tr) &&
          tr.top - cr.top >= 12 &&
          (rtl ? cr.right - tr.right >= 12 : tr.left - cr.left >= 12);
        const fitsViewport =
          cr.left >= -1 &&
          cr.top >= -1 &&
          cr.right <= window.innerWidth + 1 &&
          cr.bottom <= window.innerHeight + 1;
        const cond = document.getElementById("bp-rule-condition");
        const saveBtn = document.getElementById("bp-rule-save");
        const baseCardRect = card.getBoundingClientRect();
        const baseHeadRect = head?.getBoundingClientRect();
        const baseSaveRect = saveBtn?.getBoundingClientRect();
        if (cond && saveBtn) {
          cond.value = "flag = (";
          saveBtn.click();
          await pause(30);
        }
        const errBox = document.getElementById("bp-rule-error");
        const errShown = Boolean(errBox && !errBox.hidden);
        const errCardRect = card.getBoundingClientRect();
        const errHeadRect = head?.getBoundingClientRect();
        const errSaveRect = saveBtn?.getBoundingClientRect();
        const zeroShiftOnError =
          errShown &&
          Math.round(Math.abs(errCardRect.top - baseCardRect.top)) === 0 &&
          Math.round(Math.abs(errCardRect.height - baseCardRect.height)) === 0 &&
          Boolean(baseHeadRect && errHeadRect && Math.round(Math.abs(errHeadRect.top - baseHeadRect.top)) === 0) &&
          Boolean(baseSaveRect && errSaveRect && Math.round(Math.abs(errSaveRect.top - baseSaveRect.top)) === 0);
        if (cond) {
          cond.value = "x > 0";
          cond.dispatchEvent(new Event("input", { bubbles: true }));
        }
        cond?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
        await pause(30);
        const closedOnEnter = !document.getElementById("bp-rule-card");
        return {
          ok:
            nowrapOk &&
            padOk &&
            insetOk &&
            fitsViewport &&
            headPos === "static" &&
            zeroShiftOnError &&
            closedOnEnter,
          headPos,
          nowrapOk,
          padOk,
          insetOk,
          fitsViewport,
          zeroShiftOnError,
          closedOnEnter,
          w: Math.round(cr.width),
          h: Math.round(cr.height),
        };
      };
      const dark = await measureEnv("dark", false);
      const light = await measureEnv("light", false);
      const rtl = await measureEnv("dark", true);
      document.documentElement.removeAttribute("dir");
      window.xlideUi.act("settings", { key: "theme", value: "dark" });
      return { dark, light, rtl };
    })()`);

    await send(
      "Emulation.setDeviceMetricsOverride",
      { width: 480, height: 720, deviceScaleFactor: 1, mobile: false },
      sessionId,
    );
    const bpRuleNarrow = await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      document.querySelector('.panel-tab[data-panel="breakpoints"]')?.click();
      await pause(40);
      document.querySelector('#breakpoints [data-bp-edit="0"]')?.click();
      await pause(50);
      const card = document.getElementById("bp-rule-card");
      if (!card) return { ok: false, reason: "no-card-narrow" };
      const cr = card.getBoundingClientRect();
      const saveBtn = document.getElementById("bp-rule-save");
      const cond = document.getElementById("bp-rule-condition");
      const baseSave = saveBtn?.getBoundingClientRect();
      if (cond && saveBtn) {
        cond.value = "flag = (";
        saveBtn.click();
        await pause(30);
      }
      const errCard = card.getBoundingClientRect();
      const errSave = saveBtn?.getBoundingClientRect();
      const zeroShift =
        Math.round(Math.abs(errCard.top - cr.top)) === 0 &&
        Math.round(Math.abs(errCard.height - cr.height)) === 0 &&
        Boolean(baseSave && errSave && Math.round(Math.abs(errSave.top - baseSave.top)) === 0);
      const fits = cr.left >= 0 && cr.right <= window.innerWidth + 1 && cr.bottom <= window.innerHeight + 1;
      document.getElementById("bp-rule-close")?.click();
      await pause(30);
      return {
        ok: fits && zeroShift && !document.getElementById("bp-rule-card"),
        zeroShift,
        w: Math.round(cr.width),
        vw: window.innerWidth,
      };
    })()`);
    await send("Emulation.clearDeviceMetricsOverride", {}, sessionId);

    check(
      "Breakpoint Rule modal (#bp-rule-card) preserves >= 14px inset padding, static header, single-line nowrap, Enter submit, and viewport fit across Dark, Light, RTL, and 480x720 (#637)",
      Boolean(
        bpRuleAudit?.dark?.ok &&
        bpRuleAudit?.light?.ok &&
        bpRuleAudit?.rtl?.ok &&
        bpRuleNarrow?.ok,
      ),
      JSON.stringify({ bpRuleAudit, bpRuleNarrow }),
    );

    // Verify Module Dependency Graph modal (#depgraph-card) maximize/restore, 0px frame/controls
    // stability across All / 1-hop / 2-hop toggles, Dark/Light/RTL, and narrow 480x720 containment.
    const depGraphAudit = await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      const runEnv = async (theme, rtl) => {
        window.xlideUi.act("settings", { key: "theme", value: theme });
        if (rtl) document.documentElement.setAttribute("dir", "rtl");
        else document.documentElement.removeAttribute("dir");
        await pause(40);
        await window.xlideBridge?.productivity?.openDependencyGraph?.();
        await pause(120);
        const card = document.getElementById("depgraph-card");
        if (!card) return { ok: false, reason: "no-depgraph-card" };
        const maxBtn = document.getElementById("depgraph-maximize");
        const handle = document.getElementById("depgraph-resize-handle");
        const head = card.querySelector(".modal-head");
        const headPos = head ? getComputedStyle(head).position : "";
        const normRect = card.getBoundingClientRect();
        // Manual zoom before maximizing should still auto-refit when maximizing.
        document.getElementById("depgraph-zoom-in")?.click();
        await pause(20);
        const manualZoomText = document.getElementById("depgraph-zoom-pct")?.textContent;
        maxBtn?.click();
        await pause(80);
        const maxRect = card.getBoundingClientRect();
        const maxZoomText = document.getElementById("depgraph-zoom-pct")?.textContent;
        const maxOk =
          card.classList.contains("modal-maximized") &&
          Boolean(handle?.hidden) &&
          maxBtn?.getAttribute("aria-pressed") === "true" &&
          maxZoomText !== manualZoomText &&
          Math.abs(maxRect.width - (window.innerWidth - 12)) <= 3 &&
          Math.abs(maxRect.height - (window.innerHeight - 12)) <= 3;

        // Focus first node and verify 0px frame/controls/footer shift across 1-hop / 2-hop / All.
        const firstNode = card.querySelector("g.depgraph-node");
        let hopZeroShift = true;
        if (firstNode) {
          firstNode.dispatchEvent(new MouseEvent("click", { bubbles: true, detail: 1 }));
          await pause(40);
          const baseCard = card.getBoundingClientRect();
          const baseHead = head.getBoundingClientRect();
          const baseFoot = card.querySelector(".depgraph-foot").getBoundingClientRect();
          const s1 = document.getElementById("depgraph-scope-1hop");
          const s2 = document.getElementById("depgraph-scope-2hop");
          const sAll = document.getElementById("depgraph-scope-all");
          for (const btn of [s1, s2, sAll]) {
            btn?.click();
            await pause(50);
            const c = card.getBoundingClientRect();
            const h = head.getBoundingClientRect();
            const f = card.querySelector(".depgraph-foot").getBoundingClientRect();
            if (
              Math.round(Math.abs(c.top - baseCard.top)) !== 0 ||
              Math.round(Math.abs(c.height - baseCard.height)) !== 0 ||
              Math.round(Math.abs(h.top - baseHead.top)) !== 0 ||
              Math.round(Math.abs(f.top - baseFoot.top)) !== 0
            ) {
              hopZeroShift = false;
            }
          }
        }

        // Verify 0px frame/header/tabbar/footer shift when switching Modules <-> Procedures tabs!
        let tabZeroShift = true;
        let procSvgA11yOk = true;
        const tabBar = document.getElementById("depgraph-tabbar");
        const tabProc = document.getElementById("depgraph-tab-procedures");
        const tabMod = document.getElementById("depgraph-tab-modules");
        if (tabBar && tabProc && tabMod) {
          const baseCard = card.getBoundingClientRect();
          const baseTabBar = tabBar.getBoundingClientRect();
          const baseFoot = card.querySelector(".depgraph-foot").getBoundingClientRect();
          for (const tabBtn of [tabProc, tabMod]) {
            tabBtn.click();
            await pause(50);
            if (tabBtn === tabProc) {
              const procSvg = document.querySelector("#depgraph-stage svg.procgraph-svg");
              if (
                procSvg &&
                (procSvg.getAttribute("dir") !== "ltr" ||
                  procSvg.getAttribute("role") !== "img" ||
                  !procSvg.getAttribute("aria-label"))
              ) {
                procSvgA11yOk = false;
              }
            }
            const c = card.getBoundingClientRect();
            const tb = tabBar.getBoundingClientRect();
            const f = card.querySelector(".depgraph-foot").getBoundingClientRect();
            if (
              Math.round(Math.abs(c.top - baseCard.top)) !== 0 ||
              Math.round(Math.abs(c.height - baseCard.height)) !== 0 ||
              Math.round(Math.abs(tb.top - baseTabBar.top)) !== 0 ||
              Math.round(Math.abs(tb.height - baseTabBar.height)) !== 0 ||
              Math.round(Math.abs(f.top - baseFoot.top)) !== 0
            ) {
              tabZeroShift = false;
            }
          }
        }
        maxBtn?.click();
        await pause(80);
        const restoredRect = card.getBoundingClientRect();
        const restoreOk =
          !card.classList.contains("modal-maximized") &&
          !handle?.hidden &&
          Math.abs(restoredRect.width - normRect.width) <= 2 &&
          Math.abs(restoredRect.height - normRect.height) <= 2;
        const stageDir = getComputedStyle(document.getElementById("depgraph-stage")).direction;
        document.getElementById("depgraph-close")?.click();
        await pause(40);
        return {
          ok: maxOk && restoreOk && hopZeroShift && tabZeroShift && procSvgA11yOk && headPos === "static" && stageDir === "ltr" && !document.getElementById("depgraph-card"),
          maxOk,
          restoreOk,
          hopZeroShift,
          tabZeroShift,
          procSvgA11yOk,
          headPos,
          stageDir,
        };
      };
      const dark = await runEnv("dark", false);
      const light = await runEnv("light", false);
      const rtl = await runEnv("dark", true);
      document.documentElement.removeAttribute("dir");
      window.xlideUi.act("settings", { key: "theme", value: "dark" });
      return { dark, light, rtl };
    })()`);

    await send(
      "Emulation.setDeviceMetricsOverride",
      { width: 480, height: 720, deviceScaleFactor: 1, mobile: false },
      sessionId,
    );
    const depGraphNarrow = await inPage(`(async () => {
      const pause = (ms) => new Promise((r) => setTimeout(r, ms));
      await window.xlideBridge?.productivity?.openDependencyGraph?.();
      await pause(100);
      const card = document.getElementById("depgraph-card");
      if (!card) return { ok: false, reason: "no-depgraph-narrow" };
      const cr = card.getBoundingClientRect();
      const stage = document.getElementById("depgraph-stage").getBoundingClientRect();
      const titleEl = card.querySelector(".modal-head-main .health-title");
      const titleIntact = titleEl ? titleEl.scrollWidth <= titleEl.clientWidth + 1 : false;
      const fitsNorm = cr.left >= -1 && cr.right <= window.innerWidth + 1 && cr.bottom <= window.innerHeight + 1 && stage.height > 80 && titleIntact;
      document.getElementById("depgraph-maximize")?.click();
      await pause(60);
      const mr = card.getBoundingClientRect();
      const fitsMax = mr.left >= -1 && mr.right <= window.innerWidth + 1 && mr.bottom <= window.innerHeight + 1;
      document.getElementById("depgraph-close")?.click();
      await pause(40);
      return { ok: fitsNorm && fitsMax && !document.getElementById("depgraph-card"), fitsNorm, fitsMax, titleIntact, w: Math.round(cr.width), vw: window.innerWidth };
    })()`);
    await send("Emulation.clearDeviceMetricsOverride", {}, sessionId);

    check(
      "Module Dependency Graph modal (#depgraph-card) supports maximize/restore with 0px shift across scopes, Dark/Light/RTL, and 480x720",
      Boolean(
        depGraphAudit?.dark?.ok &&
        depGraphAudit?.light?.ok &&
        depGraphAudit?.rtl?.ok &&
        depGraphNarrow?.ok,
      ),
      JSON.stringify({ depGraphAudit, depGraphNarrow }),
    );
  },
});
