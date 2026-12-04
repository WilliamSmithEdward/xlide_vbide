/*
 * The code text's zoom (#201): Ctrl+wheel, three keys, and the status bar's figure.
 *
 * The wheel and the keys are sent as INPUT, through the page's DevTools protocol, because the
 * question is whether a real Ctrl+wheel reaches the page at all - the browser has a zoom of its
 * own on that gesture, which the host turns off - and whether the keys resolve to the actions.
 * A synthetic event dispatched from script would answer neither.
 *
 * What is read is the paint: the computed size of the lines the editor drew. And the store: a
 * zoom that is drawn but not written is gone at the next session.
 *
 * Run against the debug fixture:
 *   node tools\harness\editor-zoom.mjs
 */

import { open, reporter, wait, waitFor } from "./xlide-api.mjs";
import { connectToEditorPage, devtoolsPort, pageKeyboard, plainTyping } from "./page-keys.mjs";

const api = await open();
const project = await api.project();
const { check, done } = reporter();
const NAME = `Zoom${process.pid % 10000}`;
const CRLF = "\r\n";

const restore = await api.settings();
const restoreTyping = await plainTyping(api);
const page = await connectToEditorPage(devtoolsPort(api));
const keys = pageKeyboard(page);

const drawn = async () => {
  const found = await api.inspect(".editor-group .monaco-editor .view-lines", { styles: "font-size", max: 1 });
  return String((found.elements ?? [])[0]?.styles?.["font-size"] ?? "");
};
const reading = async () => (await api.act("zoom")).data ?? {};
const stored = async () => (await api.settings()).editorZoom;

/** Waits for the bar, the paint and the store to agree on a zoom, and answers whether they did. */
const settles = async (percent) => {
  const pixels = `${Math.round(13 * percent / 10) / 10}px`;
  const agreed = await waitFor(`${percent}% everywhere`, async () => {
    const now = await reading();
    return now.shown === `${percent}%` && (await drawn()) === pixels && (await stored()) === percent ? true : null;
  }, { budgetMs: 6000 }).catch(() => false);
  const now = await reading();
  return { agreed, detail: `bar ${now.shown}, drawn ${await drawn()}, stored ${await stored()}; wanted ${percent}% and ${pixels}` };
};

/**
 * The middles of the two places the pointer goes, in the page's own pixels. One fixed script and
 * a name to pick the answer by: a selector spliced into script text is code built from a value.
 */
const MIDDLES = `(() => {
  const middle = (element) => {
    const box = element.getBoundingClientRect();
    return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  };
  return JSON.stringify({
    code: middle(document.querySelector(".editor-group .monaco-editor")),
    tree: middle(document.querySelector("#sidebar-tree")),
  });
})()`;
const middleOf = async (place) => {
  const { result } = await page.send("Runtime.evaluate", { expression: MIDDLES, returnByValue: true });
  return JSON.parse(result.value)[place];
};

/** One notch of a real wheel at a point. Up is a negative delta, as the browser has it. */
const wheel = async (at, { up, ctrl }) => {
  // The pointer is put there first: a wheel sent to a place the pointer has never been is
  // dropped by the browser without a word (seen 2026-12-03, every notch lost).
  await page.send("Input.dispatchMouseEvent", { type: "mouseMoved", x: at.x, y: at.y });
  await wait(100);
  await page.send("Input.dispatchMouseEvent", {
    type: "mouseWheel", x: at.x, y: at.y, deltaX: 0, deltaY: up ? -100 : 100, modifiers: ctrl ? 2 : 0,
  });
  await wait(120);
};

try {
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => { });
  await api.component("add", { kind: "module", name: NAME, project: project.projectId });
  const lines = ["Option Explicit", ""];
  for (let i = 0; i < 200; i++) {
    lines.push(`Public Sub Step${i}()`, "End Sub", "");
  }
  await api.writeModule(NAME, lines.join(CRLF), project.projectId);
  await api.caret(1, { module: NAME, project: project.projectId, column: 1 });
  await waitFor("the page to be showing the module", async () =>
    ((await api.ui()).focus.model ?? "").toLowerCase().endsWith(`/${NAME.toLowerCase()}`));

  // The sizes below are 13 pixels times the zoom, which is only so at the default interface
  // text size: at any other the page is zoomed and the code is asked for less (#202).
  await api.settings({ editorZoom: 100, uiFontSize: 12 });
  const start = await settles(100);
  check("the bar shows the zoom the settings hold", start.agreed, start.detail);

  /* ---- the wheel -------------------------------------------------------------------------- */

  // The editor's own box: the lines' element is as tall as the module, so its middle is off screen.
  const overCode = await middleOf("code");
  const firstLineDrawn = async () => (await page.send("Runtime.evaluate", {
    expression: `document.querySelector(".editor-group .monaco-editor .line-numbers")?.textContent ?? ""`,
    returnByValue: true,
  })).result.value;

  await wheel(overCode, { up: true, ctrl: true });
  await wheel(overCode, { up: true, ctrl: true });
  const wheeled = await settles(120);
  check("Ctrl+wheel up over the code zooms in, a step a notch", wheeled.agreed, wheeled.detail);

  await wheel(overCode, { up: false, ctrl: true });
  const back = await settles(110);
  check("Ctrl+wheel down zooms out", back.agreed, back.detail);

  // Asked after the notch DOWN: the module opens at its first line, where a wheel turned up has
  // nowhere to scroll to and would pass this whether or not the editor also took the event.
  const first = await firstLineDrawn();
  check("and does not scroll the code as well", first === "1", `first line number drawn: ${first}`);

  await wheel(overCode, { up: false, ctrl: false });
  await wait(300);
  check("the wheel without Ctrl leaves the zoom alone", (await reading()).setting === 110, JSON.stringify(await reading()));
  await api.caret(1, { module: NAME, project: project.projectId, column: 1 });

  const overTree = await middleOf("tree");
  await wheel(overTree, { up: true, ctrl: true });
  await wait(300);
  check("Ctrl+wheel over the Project Explorer leaves the zoom alone",
    (await reading()).setting === 110, JSON.stringify(await reading()));

  /* ---- the keys ---------------------------------------------------------------------------- */

  await api.act("focusEditor");
  await keys.press("=", { ctrl: true });
  const keyedIn = await settles(120);
  check("Ctrl+= zooms in", keyedIn.agreed, keyedIn.detail);

  await keys.press("-", { ctrl: true });
  await keys.press("-", { ctrl: true });
  const keyedOut = await settles(100);
  check("Ctrl+- zooms out", keyedOut.agreed, keyedOut.detail);

  await api.settings({ editorZoom: 170 });
  await settles(170);
  await api.act("focusEditor");
  await keys.press("0", { ctrl: true });
  const reset = await settles(100);
  check("Ctrl+0 returns to 100%", reset.agreed, reset.detail);

  const typed = await api.readModule(NAME, project.projectId);
  check("and none of the keys typed into the module",
    (typed.text ?? "").startsWith("Option Explicit\r\n\r\nPublic Sub Step0()"), JSON.stringify((typed.text ?? "").slice(0, 60)));

  /* ---- the status bar ---------------------------------------------------------------------- */

  const plus = await api.act("zoom", { how: "in" });
  const plussed = await settles(110);
  check("the bar's plus zooms in", plus.did && plussed.agreed, `${plus.detail}; ${plussed.detail}`);

  const minus = await api.act("zoom", { how: "out" });
  const minussed = await settles(100);
  check("the bar's minus zooms out", minus.did && minussed.agreed, `${minus.detail}; ${minussed.detail}`);

  const menu = await api.act("zoom", { how: "menu" });
  const rows = menu.data?.rows ?? [];
  check("clicking the figure lists the levels, with the one in force ticked",
    menu.did && rows.some((one) => one.label === "200%")
      && rows.filter((one) => one.checked).map((one) => one.label).join() === "100%",
    rows.map((one) => `${one.label}${one.checked ? "*" : ""}`).join(" "));

  const chosen = await api.act("chooseMenuItem", { label: "150%" });
  const picked = await settles(150);
  check("and choosing one sets it", chosen.did !== false && picked.agreed, `${chosen.detail}; ${picked.detail}`);

  await api.act("zoom", { how: "in" });
  const stepped = await settles(160);
  check("a step from a level off the step lands on the next multiple", stepped.agreed, stepped.detail);

  /* ---- the ends ---------------------------------------------------------------------------- */

  await api.settings({ editorZoom: 300 });
  await settles(300);
  const atTop = await api.act("zoom", { how: "in" });
  check("the plus is disabled at the largest zoom", atTop.did === false && /disabled/.test(atTop.detail), atTop.detail);

  await api.settings({ editorZoom: 50 });
  await settles(50);
  const atBottom = await api.act("zoom", { how: "out" });
  check("the minus is disabled at the smallest", atBottom.did === false && /disabled/.test(atBottom.detail), atBottom.detail);

  /* ---- the floor under a large interface text size ----------------------------------------- */

  // The code is asked for less by however much the interface was scaled up, and the editor
  // draws nothing under 6 pixels: at size 20 that is 77%, and every level under it drew alike.
  await api.settings({ uiFontSize: 20, editorZoom: 100 });
  await wait(600);
  const walk = [];
  for (let step = 0; step < 8; step++) {
    const out = await api.act("zoom", { how: "out" });
    if (!out.did) { break; }
    await wait(350);
    walk.push(await reading());
  }
  const sizes = walk.map((one) => one.fontSize);
  check("at interface size 20, every step out draws the code smaller",
    sizes.length > 0 && sizes.every((size, at) => size < (at === 0 ? Infinity : sizes[at - 1])) && sizes.at(-1) >= 6,
    walk.map((one) => `${one.shown} ${one.fontSize}px`).join(", "));

  await api.settings({ editorZoom: 50 });
  await wait(600);
  const under = await reading();
  check("a stored level under the floor shows the level it is drawn at, and stays stored",
    under.setting === 50 && under.shown !== "50%"
      && Math.abs(13 * parseInt(under.shown, 10) / 100 / (20 / 12) - under.fontSize) < 0.06,
    JSON.stringify(under));

  await api.act("zoom", { how: "in" });
  await wait(350);
  const lifted = await reading();
  check("and one step in from there draws larger", lifted.fontSize > under.fontSize, JSON.stringify(lifted));
} finally {
  page.socket.close();
  await api.settings({ editorZoom: restore.editorZoom ?? 100, uiFontSize: restore.uiFontSize ?? 12 }).catch(() => { });
  await restoreTyping();
  await api.pane("close", { module: NAME, project: project.projectId, answer: "discard" }).catch(() => { });
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => { });
}

done();
