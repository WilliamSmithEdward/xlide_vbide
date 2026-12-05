/*
 * Pane defects found by reading, each red on the page before its fix: the Tests pane's outcome
 * chips from the keyboard, a module's Find All table outliving its scope, the Immediate prompt
 * taking the focus for output nobody asked it for, a value typed into a Properties row that has
 * a list, scroll listeners piling up on the Properties list, a search answer drawn under a scope
 * since left, the Panes menu's leftover listeners and lost focus, and Find standing over a
 * designer tab.
 *
 * Run against the debug fixture:
 *   node tools\harness\pane-keys.mjs
 */
import { open, wait, waitFor } from "./xlide-api.mjs";
const api = await open();
const project = await api.project();
const id = project.projectId;
let passed = 0, failed = 0;
const check = (name, ok, detail = "") => { ok ? passed++ : failed++; console.log(`  ${ok ? "ok  " : "FAIL"}  ${name}${detail ? `  -- ${String(detail).slice(0, 300)}` : ""}`); };
const ask = async (script) => { let v = await api.ask(script); while (typeof v === "string") { try { v = JSON.parse(v); } catch { break; } } return v; };
const show = (panel) => ask(`(document.querySelector('.panel-tab[data-panel="${panel}"]')?.click(), "shown")`);

/* ---- Tests: a chip pressed from the keyboard ---- */
await show("tests");
await wait(600);
const chip = await ask(`(() => {
  const chip = document.querySelector("#tests-filters .tests-filter");
  if (!chip) { return JSON.stringify({ none: true }); }
  const before = chip.getAttribute("aria-pressed");
  chip.focus();
  chip.click();                       // what Enter and Space make: a click with no pointer
  const after = chip.getAttribute("aria-pressed");
  if (after !== before) { chip.click(); }
  return JSON.stringify({ before, after, back: chip.getAttribute("aria-pressed") });
})()`);
check("Tests: Space on an outcome chip toggles it", chip.before !== chip.after && chip.back === chip.before, JSON.stringify(chip));

/* ---- Find: a module's Find All table does not outlive its scope ---- */
await api.pane("open", { module: "Runner", project: id });
await wait(800);
await api.act("search", { query: "counter", scope: "module", run: "findAll" });
await wait(800);
const rowsOf = `JSON.stringify({ rows: document.querySelectorAll("#search-widget-results > *").length,
  hidden: (document.querySelector("#search-widget-results")?.hidden ?? null),
  scope: document.querySelector("#search-widget select")?.value ?? null })`;
const inModule = await ask(rowsOf);
const moved = await ask(`(() => {
  const select = document.querySelector("#search-widget select");
  if (!select) { return JSON.stringify({ none: true }); }
  const other = [...select.options].map((o) => o.value).find((v) => v !== "module");
  select.value = other;
  select.dispatchEvent(new Event("change", { bubbles: true }));
  return ${rowsOf};
})()`);
check("Find: the module's match table is listed first", inModule.rows > 0 && inModule.hidden === false, JSON.stringify(inModule));
check("Find: and is gone once the scope is no longer the module", moved.scope !== "module" && (moved.rows === 0 || moved.hidden === true), JSON.stringify(moved));
await ask(`(() => { const select = document.querySelector("#search-widget select"); select.value = "module"; select.dispatchEvent(new Event("change", { bubbles: true })); document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true })); return "back"; })()`);
await api.act("search", { close: true }).catch(() => {});

/* ---- Immediate: output that arrives on its own leaves the focus alone ---- */
await show("immediate");
await wait(400);
await ask(`(() => { const input = window.xlideBridge.shell.immediateInput; input.setValue("x = 5"); input.submit(); return "sent"; })()`);
await wait(2500);
await api.act("focusEditor", {});
await wait(400);
const focus = await ask(`(() => {
  const where = () => { const at = document.activeElement; return at?.closest?.("#immediate") ? "immediate" : at?.closest?.(".editor-group") ? "editor" : (at?.tagName ?? "none"); };
  const before = where();
  window.xlideBridge.shell.appendImmediate("printed by something else", "result");
  return JSON.stringify({ before, after: where() });
})()`);
check("Immediate: a later line of output does not take the focus out of the editor", focus.before === "editor" && focus.after === "editor", JSON.stringify(focus));

/* ---- Properties: a value typed into a row that has a list ---- */
const sheet = (project.components ?? []).find((one) => /^Sheet/.test(one.name)) ?? { name: "Sheet1" };
await api.pane("open", { module: sheet.name, project: id });
await show("properties");
await wait(1500);
const field = `[...document.querySelectorAll("#properties-list .prop-cell input.prop-value")].find((one) => /^(True|False)$/.test(one.value))`;
const typed = await ask(`(() => {
  const input = ${field};
  if (!input) { return JSON.stringify({ none: true, rows: document.querySelectorAll("#properties-list input.prop-value").length }); }
  const label = input.getAttribute("aria-label");
  // Kept by the page: the later reads find the row by it without the name being written back into a script.
  window.__paneKeysRow = label;
  const before = input.value;
  input.focus();
  input.value = before === "True" ? "False" : "True";
  input.dispatchEvent(new Event("input", { bubbles: true }));
  input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
  return JSON.stringify({ label, before, typed: input.value });
})()`);
await wait(2500);
const landed = await ask(`(() => { const input = [...document.querySelectorAll("#properties-list input.prop-value")].find((one) => one.getAttribute("aria-label") === window.__paneKeysRow); return JSON.stringify({ value: input?.value ?? null }); })()`);
// A republish is what tells a committed value from one still sitting in the field: ask for one.
await api.pane("open", { module: "Runner", project: id });
await wait(800);
await api.pane("open", { module: sheet.name, project: id });
await wait(1800);
const held = await ask(`(() => { const input = [...document.querySelectorAll("#properties-list input.prop-value")].find((one) => one.getAttribute("aria-label") === window.__paneKeysRow); return JSON.stringify({ value: input?.value ?? null }); })()`);
check("Properties: True or False typed into a boolean row and entered is kept", !typed.none && held.value === typed.typed, JSON.stringify({ typed, landed, held }));
if (!typed.none && held.value === typed.typed) {
  await api.act("editProperty", { name: String(typed.label).replace(/ of .*$/, ""), value: typed.before });
  await wait(1200);
}

/* ---- Properties: a render adds no scroll listener of its own ---- */
// Every row with a list used to add one to the list element and never take it off: twelve
// renders left 396 standing on the old page.
await ask(`(() => {
  const list = document.querySelector("#properties-list");
  window.__paneKeysScrolls = 0;
  const real = list.addEventListener;
  list.addEventListener = function (type) { if (type === "scroll") { window.__paneKeysScrolls++; } return real.apply(this, arguments); };
  return "counting";
})()`);
for (const name of ["Sheet1", "ThisWorkbook", "Sheet1", "ThisWorkbook"]) {
  await ask(`(document.querySelector('#sidebar-tree [data-component="${name}"]')?.click(), "clicked")`);
  await wait(900);
}
const listeners = await ask(`(() => {
  const list = document.querySelector("#properties-list");
  delete list.addEventListener;
  return JSON.stringify({ rows: list.querySelectorAll("input.prop-value").length, scrolls: window.__paneKeysScrolls });
})()`);
check("Properties: four renders add no scroll listener to the list", listeners.rows > 0 && listeners.scrolls === 0, JSON.stringify(listeners));

/* ---- Find: an answer asked in a scope since left ---- */
// The answer is held in the page until the scope has moved on, which is the order a slow
// search over a large project gives it.
await api.pane("open", { module: "Runner" });
await wait(600);
await api.act("search", { open: true }).catch(() => {});
await wait(400);
await ask(`(() => {
  const widget = window.xlideBridge.searchWidget;
  const real = widget.showSearchResults;
  window.__paneKeysAnswer = null;
  widget.showSearchResults = function () { const args = arguments; window.__paneKeysAnswer = () => { widget.showSearchResults = real; real.apply(widget, args); }; };
  const scope = document.querySelector("#search-widget select");
  scope.value = "project";
  scope.dispatchEvent(new Event("change", { bubbles: true }));
  const input = document.querySelector("#search-widget input");
  input.value = "Sub";
  input.dispatchEvent(new Event("input", { bubbles: true }));
  input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
  return "asked";
})()`);
await wait(2500);
const late = await ask(`(() => {
  const widget = window.xlideBridge.searchWidget;
  const held = !!window.__paneKeysAnswer;
  const scope = document.querySelector("#search-widget select");
  scope.value = "all";
  scope.dispatchEvent(new Event("change", { bubbles: true }));
  window.__paneKeysAnswer?.();
  delete widget.showSearchResults;
  const results = document.querySelector("#search-widget-results");
  const drawn = { held, scope: scope.value, hidden: results?.hidden ?? null, text: (results?.textContent ?? "").slice(0, 60) };
  scope.value = "module";
  scope.dispatchEvent(new Event("change", { bubbles: true }));
  return JSON.stringify(drawn);
})()`);
check("Find: a project's answer arriving under All Projects is not drawn", late.held && late.hidden === true && late.text === "", JSON.stringify(late));

/* ---- Panes menu: closed by its button, and a row toggled ---- */
// Closing it by its own button took the menu off the page and left its two document listeners
// standing, so the next Escape anywhere was swallowed. A toggle redrew every row and dropped
// the focus out of the menu.
const panes = await ask(`(() => {
  const button = document.querySelector('#toolbar [data-command="openPanes"]');
  if (!button) { return JSON.stringify({ none: true }); }
  button.click();
  const opened = !!document.querySelector("#panes-menu");
  const row = document.querySelector('#panes-menu [data-pane="bookmarks"]') ?? document.querySelector("#panes-menu button:not([disabled])");
  const pane = row.dataset.pane;
  row.focus();
  row.click();
  const after = document.activeElement;
  const kept = !!after?.closest?.("#panes-menu") && after.dataset.pane === pane;
  document.querySelector('#panes-menu [data-pane="' + pane + '"]')?.click();
  button.click();
  const closed = !document.querySelector("#panes-menu");
  let heard = 0;
  const hear = () => { heard++; };
  document.body.addEventListener("keydown", hear);
  const key = new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true });
  document.body.dispatchEvent(key);
  document.body.removeEventListener("keydown", hear);
  return JSON.stringify({ opened, kept, closed, heard, prevented: key.defaultPrevented });
})()`);
check("Panes menu: a toggled row keeps the focus", panes.opened && panes.kept, JSON.stringify(panes));
check("Panes menu: closed by its button, it leaves the next Escape alone", panes.closed && panes.heard === 1 && panes.prevented === false, JSON.stringify(panes));

/* ---- Find: stood down over a designer tab ---- */
// It floats over the group's body and searches the group's editor, which a designer tab
// leaves underneath: left up, Replace All rewrote a module nobody could see.
const form = `KeysForm${process.pid}`;
await api.component("add", { kind: "form", name: form, project: id });
await wait(1500);
try {
  await api.pane("open", { module: "Runner" });
  await wait(600);
  await api.act("search", { open: true }).catch(() => {});
  await wait(400);
  const widget = `JSON.stringify({ hidden: document.querySelector("#search-widget")?.hidden ?? null })`;
  const overCode = await ask(widget);
  await api.pane("open", { module: form, face: "design" });
  await wait(2500);
  const overDesigner = await ask(widget);
  await api.act("activate", { module: "Runner" });
  await wait(1200);
  const backOverCode = await ask(widget);
  check("Find: stood down while a designer tab is the active one", overCode.hidden === false && overDesigner.hidden === true, JSON.stringify({ overCode, overDesigner }));
  check("Find: and back when the code is", backOverCode.hidden === false, JSON.stringify(backOverCode));
  await api.act("search", { close: true }).catch(() => {});
} finally {
  await api.pane("open", { module: "Runner" }).catch(() => {});
  await api.component("remove", { name: form, project: id }).catch(() => {});
}

/* ---- Tests: a run's stream of pictures is not one rebuild each ---- */
// The host sends the whole picture for every result that lands, and each rebuilt every row:
// 200 results over 200 rows were 200 rebuilds. A picture that says the run is over is drawn
// at once, whatever is waiting.
await show("tests");
await wait(800);
const stream = await ask(`(async () => {
  const bridge = window.xlideBridge;
  const list = document.querySelector("#tests-list");
  const row = (at, status) => ({ id: "Stream" + at, file: "Stream.xlsm", module: "StreamSuite", procedure: "Test" + at, line: 3 + at, status,
    message: null, durationMs: 0, output: [], tags: [], owner: null, requirement: null, timeoutMs: null, expectedError: null });
  const picture = (running, done) => ({ support: "installed", running, currentTest: null, ranAt: null,
    files: [{ file: "Stream.xlsm", support: "installed", tests: 200 }], rows: Array.from({ length: 200 }, (_, at) => row(at, at < done ? "passed" : "none")) });
  let rebuilt = 0;
  const real = list.replaceChildren;
  list.replaceChildren = function () { rebuilt++; return real.apply(this, arguments); };
  for (let done = 0; done < 200; done++) { bridge.testsChanged(picture(true, done)); }
  const during = rebuilt;
  bridge.testsChanged(picture(false, 200));
  const atEnd = rebuilt;
  const summary = document.querySelector("#tests-summary")?.textContent ?? "";
  await new Promise((later) => setTimeout(later, 200));
  delete list.replaceChildren;
  return JSON.stringify({ during, atEnd, after: rebuilt, rows: list.querySelectorAll(".tests-row").length, summary });
})()`);
check("Tests: 200 results streamed in are not 200 rebuilds, and the finished picture is drawn at once",
  stream.during <= 2 && stream.atEnd === stream.during + 1 && stream.after === stream.atEnd && stream.rows === 200 && /^200 passed/.test(stream.summary),
  JSON.stringify(stream));

/* ---- Tests: the tag filter's Clear leaves the keyboard in the list ---- */
// Clear takes itself away, since with nothing chosen there is nothing to clear. The focus it
// held fell to the page, where Escape closed nothing.
const tagged = await ask(`(async () => {
  const bridge = window.xlideBridge;
  const row = (at, tags) => ({ id: "Tag" + at, file: "Stream.xlsm", module: "TagSuite", procedure: "Test" + at, line: 3 + at, status: "none",
    message: null, durationMs: 0, output: [], tags, owner: null, requirement: null, timeoutMs: null, expectedError: null });
  bridge.testsChanged({ support: "installed", running: false, currentTest: null, ranAt: null,
    files: [{ file: "Stream.xlsm", support: "installed", tests: 3 }], rows: [row(0, ["fast"]), row(1, ["slow"]), row(2, [])] });
  await new Promise((later) => setTimeout(later, 150));
  const button = document.querySelector("#tests-tags");
  const popup = button.parentElement.querySelector(".tag-select-popup");
  button.click();
  const box = popup.querySelector('input[data-tag="fast"]');
  box.click();
  await new Promise((later) => setTimeout(later, 150));
  const clear = popup.querySelector(".tag-select-clear");
  clear?.focus();
  clear?.click();
  await new Promise((later) => setTimeout(later, 150));
  const inside = popup.contains(document.activeElement);
  const cleared = popup.querySelector(".tag-select-clear") === null && !popup.querySelector("input:checked");
  (document.activeElement ?? document.body).dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  return JSON.stringify({ hadClear: !!clear, cleared, inside, shut: popup.hidden, onButton: document.activeElement === button });
})()`);
check("Tests: the tag filter's Clear leaves the focus in the list, and Escape then closes it onto its button",
  tagged.hadClear && tagged.cleared && tagged.inside && tagged.shut && tagged.onButton, JSON.stringify(tagged));

/* ---- Tests and Locals: a redraw gives the focus back to the control it was on ---- */
// Both lists are rebuilt whole on every picture. Run pressed by key on one test, or a row
// expanded by key, left the focus on the page and the next Tab at the top.
const refocused = await ask(`(async () => {
  const bridge = window.xlideBridge;
  const row = (at, status) => ({ id: "Keep" + at, file: "Stream.xlsm", module: "KeepSuite", procedure: "Test" + at, line: 3 + at, status,
    message: null, durationMs: 0, output: [], tags: [], owner: null, requirement: null, timeoutMs: null, expectedError: null });
  const picture = (status) => ({ support: "installed", running: false, currentTest: null, ranAt: null,
    files: [{ file: "Stream.xlsm", support: "installed", tests: 3 }], rows: [row(0, "none"), row(1, status), row(2, "none")] });
  bridge.testsChanged(picture("none"));
  await new Promise((later) => setTimeout(later, 150));
  const run = () => document.querySelector('#tests-list [data-test="stream.xlsm!keep1"] .codicon-play');
  const first = run();
  first?.focus();
  bridge.testsChanged(picture("passed"));
  await new Promise((later) => setTimeout(later, 150));
  const tests = { had: !!first, redrawn: run() !== first, kept: document.activeElement === run() };

  document.querySelector('.panel-tab[data-panel="locals"]')?.click();
  await new Promise((later) => setTimeout(later, 300));
  const shell = bridge.shell;
  const locals = (expanded) => [{ expression: "book", value: "", kind: "Workbook", depth: 0, expandable: true, expanded },
    { expression: "count", value: "3", kind: "Long", depth: 0 }];
  shell.setLocals(true, "Keep.Proc", locals(false));
  const twisty = () => document.querySelector(".locals-toggle");
  const before = twisty();
  before?.focus();
  shell.setLocals(true, "Keep.Proc", locals(true));
  const local = { had: !!before, redrawn: twisty() !== before, kept: document.activeElement === twisty(),
    expanded: twisty()?.getAttribute("aria-expanded") };
  shell.setLocals(false, null, []);
  document.querySelector('.panel-tab[data-panel="tests"]')?.click();
  return JSON.stringify({ tests, local });
})()`);
check("Tests: a repaint leaves the focus on the Run button of the test it was on",
  refocused.tests.had && refocused.tests.redrawn && refocused.tests.kept, JSON.stringify(refocused.tests));
check("Locals: a redraw leaves the focus on the twisty of the row it was on",
  refocused.local.had && refocused.local.redrawn && refocused.local.kept && refocused.local.expanded === "true", JSON.stringify(refocused.local));

/* ---- Problems: a menu that waited on the host does not open on a pointer that moved on ---- */
// The row's fixes are asked of the host before the menu opens. A press in that time means the
// developer went on to something else, and the menu arrived at the old point all the same.
const flawed = `Flawed${process.pid}`;
await api.component("add", { kind: "module", name: flawed, project: id });
await wait(1200);
await api.writeModule(flawed, "Option Explicit\r\n\r\nPublic Sub Unused()\r\n    Dim never As Long\r\nEnd Sub\r\n", id);
await show("problems");
try {
  await waitFor("a finding in the new module", async () =>
    (await ask(`document.querySelectorAll('[data-line][data-code][data-module-name="${flawed}"]').length`)) > 0, { budgetMs: 20000 });
  const late = await ask(`(async () => {
    const handlers = window.xlideBridge.shell.handlers;
    const real = handlers.quickFixesFor;
    let answer = null;
    handlers.quickFixesFor = () => new Promise((resolve) => { answer = () => resolve([]); });
    const row = document.querySelector('[data-line][data-code][data-module-name="${flawed}"]');
    const menus = () => document.querySelectorAll(".menu-dropdown").length;
    const rightClick = () => row.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 320, clientY: 520 }));
    const settle = () => new Promise((later) => setTimeout(later, 120));
    try {
      rightClick();
      await settle();
      const waiting = menus();
      document.body.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
      answer?.();
      await settle();
      const afterPress = menus();
      rightClick();
      await settle();
      answer?.();
      await settle();
      const undisturbed = menus();
      document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      document.body.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
      await settle();
      return JSON.stringify({ waiting, afterPress, undisturbed, left: menus() });
    } finally {
      handlers.quickFixesFor = real;
    }
  })()`);
  check("Problems: a menu whose fixes answered after a press elsewhere does not open, and an undisturbed one does",
    late.waiting === 0 && late.afterPress === 0 && late.undisturbed === 1 && late.left === 0, JSON.stringify(late));
} finally {
  await api.component("remove", { name: flawed, project: id }).catch(() => {});
  await wait(800);
}

/* ---- Bookmarks: a removed module takes its marks with it ---- */
// A closed TAB keeps its marks, held until it is opened again. A module removed, renamed, or
// closed with its file left the same held marks listed, under no project, and a row went to
// whichever open project had a module of that name.
const marked = `Marked${process.pid}`;
await api.component("add", { kind: "module", name: marked, project: id });
await wait(1200);
await api.writeModule(marked, "Option Explicit\r\n\r\nPublic Sub Kept()\r\nEnd Sub\r\n", id);
await api.pane("open", { module: marked, project: id });
await wait(800);
await api.caret(3, { module: marked, project: id });
await wait(300);
await api.act("toolbar", { command: "xlide.bookmark.toggle" });
await wait(400);
const marksOf = async () => ((await api.ui()).bookmarksPane?.rows ?? []).filter((one) => one.module === marked).length;
const whileOpen = await marksOf();
await api.pane("close", { module: marked, project: id, answer: "discard" }).catch(() => {});
await wait(800);
const tabClosed = await marksOf();
await api.component("remove", { name: marked, project: id });
await wait(1500);
const removed = await marksOf();
check("Bookmarks: a closed tab keeps its mark, and a removed module takes it away",
  whileOpen === 1 && tabClosed === 1 && removed === 0, JSON.stringify({ whileOpen, tabClosed, removed }));

// The host's own picture back: showing the pane asks for it.
await show("bookmarks");
await show("tests");
await wait(1200);

/* ---- Menu bar: dismissed, it leaves the focus where it was ---- */
// A menu opens without taking the focus. Escape used to send it to the code editor whatever
// had it: the Immediate line, a Properties field.
await show("immediate");
await wait(600);
const where = `(() => { const at = document.activeElement; return at?.closest?.("#immediate") ? "immediate" : at?.closest?.(".monaco-editor") ? "editor" : (at?.tagName ?? "none"); })()`;
const menuOpened = await ask(`(() => {
  document.querySelector("#immediate textarea, #immediate input")?.focus();
  const top = document.querySelector("#menubar .menu-top");
  top?.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, cancelable: true }));
  return JSON.stringify({ bar: !!top, before: ${where} });
})()`);
await wait(900);
const menuClosed = await ask(`(() => {
  const open = document.querySelectorAll(".menu-dropdown").length;
  (document.activeElement ?? document.body).dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  return JSON.stringify({ open, left: document.querySelectorAll(".menu-dropdown").length, focus: ${where} });
})()`);
check("Menu bar: Escape closes a menu and leaves the focus on the Immediate line it was opened from",
  menuOpened.before === "immediate" && menuClosed.open === 1 && menuClosed.left === 0 && menuClosed.focus === "immediate",
  JSON.stringify({ menuOpened, menuClosed }));
await api.act("focusEditor").catch(() => {});

/* ---- Tab Order: the list follows its selection past the fold ---- */
const orderForm = `OrderForm${process.pid}`;
await api.component("add", { kind: "form", name: orderForm, project: id });
await wait(1500);
try {
  for (let at = 0; at < 24; at++) {
    await api.designerEdit("add", { module: orderForm, project: id, type: "commandButton", name: `Button${String(at).padStart(2, "0")}`,
      left: 6 + (at % 6) * 40, top: 6 + Math.floor(at / 6) * 24, width: 36, height: 18 });
  }
  await api.pane("open", { module: orderForm, face: "design" });
  await wait(2500);
  await ask(`([...document.querySelectorAll(".designer-taborder")].find((one) => one.offsetParent !== null)?.click(), "opened")`);
  await wait(800);
  const walked = await ask(`(() => {
    const list = document.querySelector(".taborder-row")?.parentElement;
    if (!list) { return JSON.stringify({ none: true }); }
    const rows = list.querySelectorAll(".taborder-row").length;
    const view = () => { const row = list.querySelector(".taborder-row.current"); const box = row?.getBoundingClientRect(), frame = list.getBoundingClientRect();
      return !!box && box.top >= frame.top - 1 && box.bottom <= frame.bottom + 1; };
    for (let press = 0; press < rows; press++) { list.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true })); }
    const bottom = view();
    for (let press = 0; press < rows; press++) { list.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowUp", bubbles: true, cancelable: true })); }
    const top = view();
    const overflows = list.scrollHeight > list.clientHeight + 1;
    [...document.querySelectorAll(".modal-buttons button")].find((one) => /close/i.test(one.textContent))?.click();
    return JSON.stringify({ rows, overflows, bottom, top });
  })()`);
  check("Tab Order: arrowed to the last of 24 rows and back, the selected row stays in view",
    walked.rows === 24 && walked.overflows && walked.bottom && walked.top, JSON.stringify(walked));
} finally {
  await api.act("activate", { module: "Runner" }).catch(() => {});
  await api.component("remove", { name: orderForm, project: id }).catch(() => {});
}

console.log(`\n${passed} passed, ${failed} failed`);
await api.dispose?.();
process.exit(failed === 0 ? 0 : 1);
