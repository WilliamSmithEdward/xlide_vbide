/*
 * The bar, after the native menus went.
 *
 * The editor has ten menus and the surface shows one, which is not one of the editor's: Tools and
 * Add-Ins are composed into a single `xlide` menu with invented positions, and every other
 * top-level menu is suppressed outright. Three separate things can break here and only the third
 * is visible on screen:
 *
 *   1. a menu stops being suppressed, and a native menu reappears
 *   2. an item is suppressed that nothing else carries, and a capability is lost silently
 *   3. a synthetic position resolves to the WRONG control, so the menu reads right and runs
 *      something else
 *
 * The third is why this exists. A composition checked by reading it back through the code that
 * built it cannot see it; each position is resolved through `ControlAt` - the same call the
 * execute path makes - and checked against the id it should have landed on.
 *
 *   node tools\harness\menu-bar.mjs
 */

import { open, reporter, wait } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter();

/** The synthetic menu's position. Mirrors XlideMenuPosition in VbeMenus.cs. */
const XLIDE = 900;
const STRIDE = 1000;

console.log("the menu bar\n");

const bar = await api.menus();
const shown = (bar.items ?? []).filter((one) => !one.suppressed);
check("every one of the editor's own menus is suppressed",
  shown.length === 0,
  shown.map((one) => one.caption).join(", ") || "all eleven");

check("the ones named in the table are the ones on the bar",
  (bar.items ?? []).length >= 10, `${(bar.items ?? []).length} controls`);

// WHAT THE DEVELOPER SEES. The bar reply above is the editor's; this is the product's.
// `ask` hands back the VALUE, already unwrapped: a script that answers with
// JSON.stringify comes back as the object, not as a string to parse. Parsing it again is how a
// probe ends up reading undefined off "[object Object]".
const surface = await api.ask(`(() => {
  const bar = document.getElementById('menubar');
  const tops = [...bar.querySelectorAll('.menu-top')];
  return JSON.stringify({
    count: tops.length,
    label: tops[0] ? tops[0].getAttribute('aria-label') : null,
    text: tops[0] ? (tops[0].textContent || '').trim() : null,
    icon: tops[0] ? (tops[0].querySelector('.codicon') || {}).className || null : null,
    insideToolbar: !!bar.closest('#toolbar'),
    shellRows: getComputedStyle(document.getElementById('shell')).gridTemplateRows.split(' ').length,
  });
})()`);

check("the surface draws exactly one menu", surface.count === 1, `${surface.count}`);
check("it is an icon, not a word", surface.text === "" && /codicon-wrench/.test(surface.icon ?? ""),
  `text "${surface.text}", icon ${surface.icon}`);
check("it still has a name for anything that cannot see it", surface.label === "VBA", surface.label);
check("there is no menu bar row left: it lives on the toolbar", surface.insideToolbar);
check("and the shell has three rows, so the editor fills the window",
  surface.shellRows === 3, `${surface.shellRows} rows`);

console.log("\nthe xlide menu");

const menu = await api.menus([XLIDE]);
const items = menu.items ?? [];
for (const row of items) {
  console.log(`   ${String(row.index).padStart(5)}  id ${String(row.id).padEnd(6)} ${row.caption}`);
}

check("it is composed from both sources",
  items.some((one) => one.index < STRIDE) && items.some((one) => one.index >= STRIDE),
  `${items.length} items`);

// EVERY POSITION LEADS SOMEWHERE REAL. An id of 0 is ControlAt failing to resolve, which is what
// a broken translation looks like from here.
const lost = items.filter((one) => !one.id);
check("every synthetic position resolves to a real control", lost.length === 0,
  lost.map((one) => one.caption).join(", ") || `all ${items.length}`);

/*
 * AND TO THE RIGHT ONE. Each source is read directly and lined up against the composition: the
 * item at synthetic `rank * 1000 + i` must carry the same id as the item at position i of that
 * source's real menu. An off-by-one in the arithmetic passes every check above and fails this.
 */
const sources = [30007, 30038];
for (let rank = 0; rank < sources.length; rank++) {
  const at = (bar.items ?? []).find((one) => one.id === sources[rank])?.index;
  if (!at) {
    check(`source ${sources[rank]} is on the bar`, false, "not found");
    continue;
  }

  const real = await api.menus([at]);
  let matched = 0;
  let wrong = null;
  for (const row of (real.items ?? [])) {
    const synthetic = items.find((one) => one.index === (rank * STRIDE) + row.index);
    if (!synthetic) { continue; }
    if (synthetic.id === row.id) { matched += 1; } else { wrong ??= `${synthetic.caption} -> ${synthetic.id}, wanted ${row.id}`; }
  }

  check(`source ${sources[rank]} maps position for position`, wrong === null && matched > 0,
    wrong ?? `${matched} items`);
}

/*
 * AND IT RUNS THE RIGHT ONE.
 *
 * Everything above resolves positions; this executes one. Both bands of the arithmetic are driven
 * through the surface the way a click drives them, and the proof is the host's own line naming the
 * control id it invoked - not the dialog, which the xlide api's guard cancels within a couple of
 * seconds by design. Polling `dialogs` afterwards finds nothing and reads exactly like an item
 * that did not run (2026-08-09; the guard's own log line is what settled it).
 */
console.log("\nexecuted through the synthetic path");

for (const [label, wanted] of [["Macros", 930], ["Add-In Manager", 943]]) {
  const since = (await api.log({ max: 1 })).next;

  const opened = await api.act("menuBar");
  if (!opened.did) {
    check(`${label} could be reached`, false, opened.detail);
    continue;
  }

  const chose = await api.act("chooseMenuItem", { label });
  await new Promise((settle) => setTimeout(settle, 2500));

  const lines = (await api.log({ since })).lines ?? [];
  const ran = lines.find((line) => /menu: \[900,\d+\] executed \((\d+)\)/.test(line));
  const id = ran ? Number(ran.match(/executed \((\d+)\)/)[1]) : 0;

  check(`${label} runs control ${wanted}, not another`, id === wanted,
    ran ? `${ran.replace(/^.*menu:/, "menu:")}` : `nothing executed (${chose.detail})`);

  // The guard names the dialog it closed, which is the second, independent witness that the
  // control that ran was the one the menu said it was.
  const cleared = lines.find((line) => /cleared our dialog/.test(line));
  check(`${label} opened its own dialog`,
    cleared !== undefined && new RegExp(label.split(" ")[0], "i").test(cleared),
    cleared ? cleared.replace(/^.*cleared/, "cleared") : "the guard cleared nothing");

  await api.act("closeDialogs");
}

console.log("\nwhat left the menus and where it went");

// Asked of the act rather than scraped, so the answer is the strip's own list of what it drew.
// A command left out because its editor action was not bundled is absent from both, which is the
// point; a selector sweep would also have missed a renamed container or a restructured row and
// reported every command gone.
const strip = await api.act("toolbar");
const toolbar = (strip.data?.commands ?? []).map((one) => one.id);

for (const command of ["run", "break", "reset", "designMode", "save", "openSync"]) {
  check(`${command} is on the toolbar`, toolbar.includes(command));
}

console.log("\nwhat stands on the strip and what is under a face");

// The strip is short enough to be read at a glance because the commands reached for in a burst,
// or by key, are rows under six faces. What says a state by being greyed, or is pressed alone in
// the middle of something else, keeps a button of its own.
const listed = strip.data?.commands ?? [];
const groupOf = (id) => listed.find((one) => one.id === id)?.group ?? null;
const faces = await api.ask(`[...document.querySelectorAll('#toolbar button[data-group]')].map((b) => b.dataset.group).join(',')`);
check("the faces stand in reading order", faces === "stopped,find,lines,bookmarks,folding,more", faces);

for (const command of ["save", "undo", "redo", "compile", "run", "break", "reset", "designMode",
  "stepInto", "stepOver", "stepOut", "runToCursor", "toggleBreakpoint", "clearAllBreakpoints", "objectBrowser",
  "openSync", "openPowerQuery", "openAgent", "openPanes"]) {
  check(`${command} keeps its own button`, toolbar.includes(command) && groupOf(command) === null
    && await api.ask(`document.querySelector('#toolbar [data-command="${command}"]') !== null`));
}

for (const [group, ids] of Object.entries({
  stopped: ["setNextStatement", "showNextStatement", "callStack"],
  find: ["xlide.search.open", "xlide.search.replace", "xlide.projectReplace", "editor.action.gotoLine", "editor.action.quickCommand"],
  lines: ["editor.action.addCommentLine", "editor.action.removeCommentLine", "editor.action.commentLine",
    "editor.action.indentLines", "editor.action.outdentLines", "editor.action.formatDocument", "xlide.alignAs"],
  folding: [
    "editor.foldAll",
    "editor.unfoldAll",
    "editor.foldAllMarkerRegions",
    "editor.unfoldAllMarkerRegions",
  ],
  // Language picker (#438), Code snippets (#256), Reference map, Workbook Health, Dependency Graph, Module Templates, Native VBE / Immediate, and Analyzer Rules under the gear face.
  more: ["openSettings", "openLanguagePicker", "openAnalysisRules", "openSnippets", "openReferenceMap", "openWorkbookHealth", "openDepGraph", "openModuleTemplates", "restorePaneDefaults", "nativeVbeOptions", "switchToNativeVbe", "toggleNativeImmediate", "checkUpdates", "openHelp", "openSponsor"],
})) {
  const under = listed.filter((one) => one.group === group).map((one) => one.id);
  check(`the ${group} face holds its ${ids.length} rows in order`, under.join() === ids.join(), under.join());
}

const buttons = await api.ask(`document.querySelectorAll('#toolbar button[data-command], #toolbar button[data-group]').length`);
check("the strip is 27 buttons, down from 40", buttons === 27, String(buttons));

// The face of the commands that only exist while stopped is greyed with them: a face that
// opened onto four dead rows would be the click into silence the greying is there to prevent.
const stopped = await api.ask(`(() => { const b = document.querySelector('#toolbar [data-group="stopped"]');
  b.click(); return { disabled: b.disabled, open: document.querySelector('.toolbar-flyout') !== null }; })()`);
check("outside a break the stopped face is greyed and does not open", stopped.disabled && !stopped.open, JSON.stringify(stopped));
const refused = await api.act("toolbar", { command: "callStack" });
check("and act toolbar says why it pressed nothing", refused.did === false && /break/.test(refused.detail ?? ""), refused.detail);

// A row carries its key in the shortcut column, and a press through a row does what the button did.
await api.ask(`document.querySelector('#toolbar [data-group="find"]').click()`);
const rows = await api.ask(`[...document.querySelectorAll('.toolbar-flyout[data-group="find"] .menu-item')].map((r) => r.textContent.replace(/\\s+/g, ' ').trim()).join(' | ')`);
check("the find face's rows name their keys", /Find\s*Ctrl\+F/.test(rows) && /Go to line\s*Ctrl\+Shift\+G/.test(rows), rows);

// The row under the pointer is painted as the chosen one, and so is the row the arrow keys move
// to. By class rather than :focus: with the keyboard in the host the document has no focus, a
// focused row matches nothing, and every row was painted alike.
const painted = () => api.ask(`[...document.querySelectorAll('.toolbar-flyout[data-group="find"] .menu-item')]
  .map((r) => getComputedStyle(r).backgroundColor !== 'rgba(0, 0, 0, 0)' ? 1 : 0).join('')`);
await api.ask(`document.querySelectorAll('.toolbar-flyout[data-group="find"] .menu-item')[1]
  .dispatchEvent(new PointerEvent('pointerenter', { pointerType: 'mouse' }))`);
check("the row under the pointer is highlighted, and only it", /^010*$/.test(await painted()), await painted());
await api.ask(`document.querySelector('.toolbar-flyout[data-group="find"]')
  .dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }))`);
check("an arrow key moves the highlight to the next row", /^0010*$/.test(await painted()), await painted());

// A pointer crossing a group takes nothing from the editor. It used to focus the row it crossed:
// the keyboard left the editor, and the menu then stayed open after the pointer had gone,
// because an open group stays while the focus is in it.
await api.ask(`document.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))`);
await api.ask(`window.xlideBridge.workspace.activeEditor().focus()`);
const inEditor = () => api.ask(`document.activeElement?.closest('.monaco-editor') !== null`);
await api.ask(`document.querySelector('#toolbar [data-group="bookmarks"]')
  .dispatchEvent(new PointerEvent('pointerenter', { pointerType: 'mouse' }))`);
await wait(400);
const hovered = await api.ask(`(() => { const rows = [...document.querySelectorAll('.toolbar-flyout[data-group="bookmarks"] .menu-item')];
  rows[1]?.dispatchEvent(new PointerEvent('pointerenter', { pointerType: 'mouse' }));
  return { rows: rows.length, marked: rows[1]?.classList.contains('highlight') === true, titles: rows.filter((r) => r.title).length }; })()`);
check("a hovered face opens its rows and the pointer marks one", hovered.rows === 4 && hovered.marked, JSON.stringify(hovered));
check("the keyboard is still in the editor", await inEditor());
check("a row carries no tooltip repeating itself", hovered.titles === 0, `${hovered.titles} row(s) with a title`);
await api.ask(`document.querySelector('.toolbar-flyout')?.dispatchEvent(new PointerEvent('pointerleave', { pointerType: 'mouse' }))`);
await wait(600);
check("the rows close once the pointer has left", await api.ask(`document.querySelector('.toolbar-flyout') === null`));
check("and the keyboard is in the editor still", await inEditor());

// Chosen from the keyboard, the focus goes back to the face rather than falling to the page.
const keyed = await api.ask(`(() => { const face = document.querySelector('#toolbar [data-group="folding"]');
  face.focus(); face.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true }));
  const row = document.activeElement; const inRows = row?.closest('.toolbar-flyout') !== null;
  row?.click();
  const now = document.activeElement;
  return { inRows, held: now === face || now?.closest('.monaco-editor') !== null, at: now?.tagName + '.' + String(now?.className).slice(0, 30),
    open: document.querySelector('.toolbar-flyout') !== null }; })()`);
check("Down from a face moves into its rows", keyed.inRows, JSON.stringify(keyed));
// On the face, or in the editor when the command put it there itself (Fold does). Never the page.
check("a row run from the keyboard leaves the focus on the face or in the editor, closed", keyed.held && !keyed.open, JSON.stringify(keyed));
await api.ask(`window.xlideBridge.workspace.activeEditor().focus()`);

// At a narrow window the whole strip still fits, where 40 buttons (1217px) slid behind the edge arrows.
const fits = await api.ask(`(() => { const s = document.querySelector('#toolbar .toolbar-strip');
  const last = s.lastElementChild.getBoundingClientRect(), first = s.firstElementChild.getBoundingClientRect();
  return Math.round(last.right - first.left); })()`);
check("the strip's buttons span under 900px", fits < 900, `${fits}px`);

const found = await api.act("toolbar", { command: "xlide.search.open" });
check("act toolbar opens Find through its row", found.did && (await api.ui()).search?.open === true, found.detail);
await api.act("search", { close: true });

const settings = await api.act("toolbar", { command: "openSettings" });
check("act toolbar opens Settings through its row",
  settings.did && await api.ask(`document.querySelector('.modal-card') !== null`), settings.detail);
await api.act("closeDialogs");

process.exit(done());
