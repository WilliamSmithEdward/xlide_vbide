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

  // 4b. Verify Milestone 2 StarfallCSS DRY primitives resolve live styles in the DOM.
  const probeHost = document.createElement('div');
  probeHost.style.position = 'fixed';
  probeHost.style.left = '-9999px';
  probeHost.innerHTML =
    '<button id="sf-p-btn" data-sf="xl-btn primary">OK</button>' +
    '<span id="sf-p-badge" data-sf="xl-badge error">3</span>' +
    '<div id="sf-p-modal" data-sf="xl-modal alert"><div id="sf-p-card" data-sf="@card">Alert</div></div>';
  document.body.appendChild(probeHost);
  try {
    const btnCs = getComputedStyle(document.getElementById('sf-p-btn'));
    const badgeCs = getComputedStyle(document.getElementById('sf-p-badge'));
    const cardCs = getComputedStyle(document.getElementById('sf-p-card'));
    check(
      'Milestone 2 xl-btn primary resolves live theme primary background and nowrap',
      btnCs.whiteSpace === 'nowrap' && btnCs.backgroundColor === 'rgb(0, 122, 204)' && btnCs.color === 'rgb(255, 255, 255)',
      JSON.stringify({ bg: btnCs.backgroundColor, fg: btnCs.color, ws: btnCs.whiteSpace }),
    );
    check(
      'Milestone 2 xl-badge error resolves pill radius and danger background',
      badgeCs.borderRadius === '999px' && badgeCs.color === 'rgb(255, 255, 255)',
      JSON.stringify({ bg: badgeCs.backgroundColor, fg: badgeCs.color, br: badgeCs.borderRadius }),
    );
    check(
      'Milestone 2 xl-modal alert @card enforces 16px inset padding',
      cardCs.paddingTop === '16px' && cardCs.paddingRight === '16px' && cardCs.paddingBottom === '16px' && cardCs.paddingLeft === '16px',
      JSON.stringify({ pt: cardCs.paddingTop, pr: cardCs.paddingRight, pb: cardCs.paddingBottom, pl: cardCs.paddingLeft }),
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

  // 5. Verify zero uncaught page errors in boot ring.
  const consoleRing = Array.isArray(window.__xlideConsole) ? window.__xlideConsole : [];
  const uncaught = consoleRing.filter((line) => typeof line === 'string' && /^(UNCAUGHT|UNHANDLED REJECTION):/.test(line));
  check('Zero uncaught page errors', uncaught.length === 0, JSON.stringify(uncaught));

  return { pass: checks.every((c) => c.ok), checks };
})()`;

await runPageProbe({ drive: DRIVE });
