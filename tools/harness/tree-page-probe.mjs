// Drives the BUILT editor page (ui/editor/dist) in a headless browser and walks the TREE'S ROW
// CONTROLS end to end against the page's demo transport.
//
// Two things live on a row and both are here, because they are one surface: the plus that adds to
// a workbook, and the menus that a right-click opens. The destructive one gets the most attention
// - the menu offers Remove on a module and not on a document, the box asks before anything goes,
// Cancel and Escape keep the module, and Remove takes it out of the tree AND out of the tab strip
// without raising the unsaved-changes question on the way.
//
// Prints a JSON verdict {pass, checks} on stdout and exits nonzero when any check fails.
//
// Everything goes through `xlideUi.act`, so the api a script would use is what is under test
// here alongside the feature. No dependencies: Node's own http server serves the dist, Edge
// provides the browser, and the DevTools protocol runs over Node's global WebSocket.


import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
  const act = (name, args) => window.xlideUi.act(name, args ?? {});
  const tabs = () => [...document.querySelectorAll('.tab')].map((tab) => tab.dataset.module);
  const rows = () => [...document.querySelectorAll('[data-component]')]
    .map((one) => one.dataset.component);
  const box = () => document.getElementById('remove-confirm-backdrop');
  const boxText = () => document.getElementById('remove-confirm-title')?.textContent ?? '';

  const checks = [];
  const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

  // The demo publishes the tree a beat after load; nothing below means anything until it has.
  for (let waited = 0; tabs().length < 2 && waited < 20000; waited += 200) await sleep(200);
  act('expandProject', { project: 'Book1.xlsm', open: true });
  for (let waited = 0; !rows().includes('Module1') && waited < 10000; waited += 200) await sleep(200);
  check('the demo tree lists Book1 with Module1 in it', rows().includes('Module1'), rows().join(','));

  // THE PLUS ON EVERY WORKBOOK ROW.
  const plusButtons = [...document.querySelectorAll('.tree-project .tree-add')];
  const projectRows = [...document.querySelectorAll('.tree-project')];
  check('every workbook row carries a plus',
    projectRows.length >= 2 && plusButtons.length === projectRows.length,
    plusButtons.length + ' of ' + projectRows.length);

  check('the plus is out of sight until the row is wanted',
    getComputedStyle(plusButtons[0]).opacity === '0',
    getComputedStyle(plusButtons[0]).opacity);

  // Hidden by opacity and NOT by display or visibility, which is what keeps its space in the row
  // (no reflow as the pointer crosses the tree) and keeps it in the tab order.
  check('hiding it did not take it out of the layout',
    plusButtons[0].getBoundingClientRect().width === 24
      && getComputedStyle(plusButtons[0]).visibility === 'visible',
    getComputedStyle(plusButtons[0]).visibility + ', '
      + Math.round(plusButtons[0].getBoundingClientRect().width) + 'px wide');

  // The keyboard's way back to it. A pointer-only reveal would leave this at 0.
  //
  // AFTER THE FADE, not during it. getComputedStyle reports the value the transition has reached,
  // so reading it in the same tick as the focus reports the opacity it is coming FROM - 0, every
  // time, which reads exactly like a rule that does not work.
  plusButtons[0].focus();
  await sleep(200);
  check('focusing it brings it back for a keyboard',
    getComputedStyle(plusButtons[0]).opacity === '1',
    getComputedStyle(plusButtons[0]).opacity);
  plusButtons[0].blur();
  await sleep(200);

  const plus = plusButtons[0];
  const plusBox = plus.getBoundingClientRect();
  check('the plus meets the 24px target', plusBox.width >= 24 && plusBox.height >= 24,
    Math.round(plusBox.width) + 'x' + Math.round(plusBox.height));

  const rowBox = projectRows[0].getBoundingClientRect();
  check('the plus is right-aligned in its row',
    Math.abs(rowBox.right - plusBox.right) <= 6,
    'row right ' + Math.round(rowBox.right) + ', plus right ' + Math.round(plusBox.right));

  check('the plus is green, not the text colour',
    getComputedStyle(plus.querySelector('.codicon')).color
      !== getComputedStyle(projectRows[0]).color,
    getComputedStyle(plus.querySelector('.codicon')).color);

  /*
   * ALWAYS VISIBLE, at any pane width. The row used to be content-box, so it was the pane's width
   * PLUS its own padding, and the last ten pixels of it - where a right-aligned control sits -
   * hung off the edge into the tree's own horizontal scroll. The control was there and could not
   * be seen, which is worse than not having it.
   *
   * Checked against the SCROLLPORT rather than against the row, because the row was the thing
   * that was wrong.
   */
  const tree = projectRows[0].parentElement;
  const visible = () => {
    const port = tree.getBoundingClientRect();
    const button = tree.querySelector('.tree-add').getBoundingClientRect();
    return { inside: button.left >= port.left - 1 && button.right <= port.right + 1,
      detail: 'plus ' + Math.round(button.left) + '-' + Math.round(button.right)
        + ' in pane ' + Math.round(port.left) + '-' + Math.round(port.right) };
  };

  const wasWidth = tree.style.width;
  for (const width of ['420px', '260px', '190px', '150px']) {
    tree.style.width = width;
    const seen = visible();
    // No backticks in here: this whole drive is itself a template literal, and a nested one ends
    // it early. The error lands on a line that looks fine, which is why this note is here.
    check('the plus is on screen in a ' + width + ' pane', seen.inside, seen.detail);
  }
  tree.style.width = wasWidth;

  // A NAME TOO LONG FOR THE PANE MUST NOT PUSH THE PLUS OFF IT. The name is what gives way, and
  // the ellipsis is the browser's, so what is asserted is that the element is narrower than the
  // text it holds and the plus is still inside the row.
  const label = projectRows[0].querySelector('.tree-project-name');
  const wasName = label.textContent;
  label.textContent = 'A'.repeat(200) + 'Workbook_With_A_Very_Long_Name.xlsm';
  const squeezed = plus.getBoundingClientRect();
  const squeezedRow = projectRows[0].getBoundingClientRect();
  check('a long name truncates rather than pushing the plus out',
    label.scrollWidth > label.clientWidth && squeezed.right <= squeezedRow.right + 1,
    'name ' + label.scrollWidth + 'px in ' + label.clientWidth + 'px, plus right '
      + Math.round(squeezed.right) + ' vs row right ' + Math.round(squeezedRow.right));
  label.textContent = wasName;

  // AND IT OPENS THE RIGHT MENU. Pressed, not act()-ed: this is the one gesture with no api of its
  // own, because the api drives the menus and the button is what a person reaches for.
  plus.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
  const plusMenu = [...document.querySelectorAll('.menu-dropdown .menu-item')]
    .map((one) => (one.textContent ?? '').trim());
  check('the plus opens the component creation kinds and nothing else',
    plusMenu.join(' | ') === 'New Module | New Class Module | New UserForm | New Module from Template', plusMenu.join(' | '));
  check('pressing the plus did not also toggle the workbook shut',
    [...document.querySelectorAll('[data-component]')].length > 0,
    rows().join(','));
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));

  // WHAT THE MENU OFFERS, by the class of the thing clicked.
  const moduleMenu = act('treeMenu', { module: 'Module1' });
  check('right-clicking a module opens its menu', moduleMenu.did, moduleMenu.detail);
  check('a module can be removed', moduleMenu.detail.includes('Remove'), moduleMenu.detail);

  // AND OFFERS ONLY WHAT A CLICK CANNOT DO. Open and Close were both on here and both had a
  // shorter gesture: the row opens on a single click, the tab closes on its own box or Ctrl+W.
  check('it offers nothing a click already does',
    moduleMenu.detail === 'Rename... | Export File... | Copy Module Name | Show Module in Dependency Graph | New Module | New Class Module | New UserForm | New Module from Template | Remove... | Hide Problem Badges in Explorer',
    moduleMenu.detail);
  act('closeDialogs');
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));

  const sheetMenu = act('treeMenu', { module: 'Sheet1' });
  check('a document module offers export without Remove',
    sheetMenu.did
      && sheetMenu.detail === 'Rename... | Export File... | Copy Module Name | Show Module in Dependency Graph | New Module | New Class Module | New UserForm | New Module from Template | Hide Problem Badges in Explorer',
    sheetMenu.detail);
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));

  // THE WORKBOOK'S MENU IS THE PROJECT'S DIALOGS, and only those: adding a component is the
  // plus on the row, which is visible and one press, so the menu stopped carrying a second
  // copy of that list (2026-08-20).
  const bookMenu = act('treeMenu', { project: 'Book1.xlsm' });
  check('the workbook menu offers the dialogs a row cannot otherwise reach',
    bookMenu.did && bookMenu.detail === 'New Module | New Class Module | New UserForm | New Module from Template | References... | Project Properties... | Reference Map... | Project Health Audit | Module Dependency Graph | Ignore Project | Hide Problem Badges in Explorer', bookMenu.detail);
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));

  // NOTHING GOES WITHOUT THE QUESTION.
  act('treeMenu', { module: 'Module1' });
  const chose = act('chooseMenuItem', { label: 'Remove' });
  check('choosing Remove asks first', chose.did && !!box(), chose.detail);
  check('the question names the module', boxText().includes('Module1'), boxText());
  check('Cancel is what has focus', document.activeElement?.textContent === 'Cancel',
    document.activeElement?.textContent ?? 'nothing');
  const removeButtons = [...document.querySelectorAll('#remove-confirm-buttons button')]
    .map((one) => (one.textContent ?? '').trim());
  check('the remove modal offers Export and Remove alongside Remove and Cancel',
    removeButtons.join(' | ') === 'Remove | Export and Remove | Cancel',
    removeButtons.join(' | '));
  check('the module is still there while the question is up', rows().includes('Module1'));

  const cancelled = act('answerRemoveConfirm', { answer: 'cancel' });
  await sleep(150);
  check('Cancel keeps the module', cancelled.did && !box() && rows().includes('Module1'),
    rows().join(','));

  act('treeMenu', { module: 'Module1' });
  act('chooseMenuItem', { label: 'Remove' });
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
  await sleep(150);
  check('Escape keeps the module too', !box() && rows().includes('Module1'), rows().join(','));

  // AND THEN IT GOES, out of both lists.
  const before = tabs().length;
  act('treeMenu', { module: 'Module1' });
  act('chooseMenuItem', { label: 'Remove' });
  const removed = act('answerRemoveConfirm', { answer: 'remove' });
  await sleep(300);

  check('Remove answers that it did', removed.did, removed.detail);
  check('the module leaves the tree', !rows().includes('Module1'), rows().join(','));
  check('its tab goes with it', !tabs().includes('Module1') && tabs().length === before - 1,
    tabs().join(','));
  check('a dirty module does not also raise the save question',
    !document.getElementById('close-confirm-backdrop'));
  check('the rest of the tree is untouched',
    rows().includes('SalesRow') && rows().includes('ThisWorkbook'), rows().join(','));

  const gone = act('treeMenu', { module: 'Module1' });
  check('the tree really republished: there is no row left to right-click', !gone.did, gone.detail);

  /*
   * AND WITH SEVERAL WORKBOOKS, CLOSING THE LAST TAB STILL FOLDS THEM.
   *
   * The sole-project exception is checked in its own probe, against a books=1 query. NO BACKTICKS
   * in here, which this file already warns about further up and which I did anyway: the drive is
   * itself a template literal and a nested one ends it early. This is the half
   * it must not have cost: folding several away when nothing is open is real tidying, and the
   * exception is about one row, not about the rule.
   */
  const books = () => window.xlideUi.state().explorer.projects;
  check('the demo has more than one workbook', books().length > 1, books().length + '');

  for (const one of books()) { act('expandProject', { project: one.name, open: true }); }
  await sleep(400);

  for (let i = 0; i < 12 && document.querySelectorAll('.tab').length > 0; i++) {
    if (!act('closeActive').did) { act('answerCloseConfirm', { answer: 'discard' }); }
    await sleep(250);
  }
  await sleep(600);

  check('with several open, the last tab closing folds them all',
    books().every((one) => !one.expanded),
    books().map((one) => one.name + '=' + one.expanded).join(', ')
      + '  tabs left: ' + document.querySelectorAll('.tab').length
      + '  workspace reported empty: ' + document.getElementById('shell').classList.contains('empty'));

  return { pass: checks.every((one) => one.ok), checks };
})()`;

await runPageProbe({
  label: "xlide-tree",
  drive: DRIVE,
  after: async ({ verdict, inPage, send, sessionId }) => {
    /*
     * THE HOVER, driven for real.
     *
     * CSS :hover cannot be provoked from inside the page. Dispatching a mouseover event runs
     * JavaScript listeners and moves no pointer, so the selector never matches and a check written
     * that way passes or fails on something other than what it claims to measure. This moves the
     * actual mouse through the DevTools protocol, which is the only thing the engine treats as a
     * pointer being somewhere.
     */
    const point = JSON.parse(await inPage(`(() => {
      const row = document.querySelector('.tree-project');
      const box = row.getBoundingClientRect();
      // Over the NAME, not over the button: the point of hovering the row is that the whole row
      // arms it, so the measurement has to be taken somewhere the button is not.
      return JSON.stringify({ x: Math.round(box.left + 40), y: Math.round(box.top + box.height / 2) });
    })()`));

    const opacity = () => inPage(
      "getComputedStyle(document.querySelector('.tree-project .tree-add')).opacity");
    const settle = () => new Promise((done) => setTimeout(done, 300));

    await send("Input.dispatchMouseEvent",
      { type: "mouseMoved", x: point.x, y: point.y, buttons: 0 }, sessionId);
    await settle();
    const hovered = await opacity();

    await send("Input.dispatchMouseEvent", { type: "mouseMoved", x: 5, y: 5, buttons: 0 }, sessionId);
    await settle();
    const left = await opacity();

    verdict.checks.push(
      { name: "hovering the workbook NAME shows the plus", ok: hovered === "1", detail: hovered },
      { name: "and it goes again when the pointer leaves", ok: left === "0", detail: left });
  },
});
