/*
 * Where an editor tab ends up after three gestures that used to leave the strip wrong, with a
 * real pointer (the reasons are drop-page-probe.mjs's).
 *
 * A TREE ROW DROPPED JUST RIGHT OF ITS OWN TAB landed one place further along: the index was
 * counted with the tab still in the strip and used after it had been taken out.
 *
 * A REORDER CARRIED OFF THE STRIP AND RELEASED OVER NOTHING left the strip in the dragged
 * order while the group kept the old one: the redraw meant to put it back compared a key the
 * drag had not changed, and did nothing.
 *
 * A STRIP REDRAWN MID-DRAG (the active tab, a count or a dirty mark changing) holds a fresh
 * element for the dragged tab beside the one being dragged, and the drop adopted both.
 */
import { runPageProbe } from "./page-probe.mjs";

const ORDER = `(() => ({
  shown: [...document.querySelectorAll(".group-tabs .tab")].map((tab) => tab.dataset.module),
  held: window.xlideUi.state().workspace.groups.map((group) => group.tabs.map((tab) => tab.module)),
}))()`;

const RECTS = `(() => {
  const rect = (el) => { const r = el.getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width, h: r.height }; };
  const tabs = [...document.querySelectorAll(".group-tabs .tab")];
  const row = document.querySelector('#sidebar-tree [data-component="Module1"]');
  return {
    tabs: Object.fromEntries(tabs.map((tab) => [tab.dataset.module, rect(tab)])),
    row: row ? rect(row) : null,
    height: window.innerHeight,
  };
})()`;

const DRIVE = `(async () => {
  const checks = [];
  const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
  for (let waited = 0; waited < 20000; waited += 200) {
    if (document.querySelectorAll(".tab").length >= 2) { break; }
    await sleep(200);
  }
  const held = window.xlideUi.state().workspace.groups.map((group) => group.tabs.map((tab) => tab.module));
  checks.push({ name: "the demo page opens Module1 and Module2 in one group",
    ok: JSON.stringify(held) === JSON.stringify([["Module1", "Module2"]]), detail: JSON.stringify(held) });
  return { pass: checks.every((one) => one.ok), checks };
})()`;

await runPageProbe({
  label: "xlide-tab-order",
  drive: DRIVE,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const mouse = (type, x, y, extra = {}) => send("Input.dispatchMouseEvent",
      { type, x: Math.round(x), y: Math.round(y), button: "left", ...extra }, sessionId);
    const settle = () => new Promise((done) => setTimeout(done, 150));
    const middle = (box) => ({ x: box.x + box.w / 2, y: box.y + box.h / 2 });
    const same = (left, right) => JSON.stringify(left) === JSON.stringify(right);

    // --- a tree row dropped just right of its own tab ------------------------------------
    let at = await inPage(RECTS);
    const row = middle(at.row);
    const between = { x: at.tabs.Module1.x + at.tabs.Module1.w + 2, y: at.tabs.Module1.y + at.tabs.Module1.h / 2 };
    await mouse("mousePressed", row.x, row.y, { buttons: 1, clickCount: 1 });
    await mouse("mouseMoved", row.x + 12, row.y, { buttons: 1 });
    await mouse("mouseMoved", between.x, between.y, { buttons: 1 });
    await settle();
    await mouse("mouseReleased", between.x, between.y, { clickCount: 1 });
    await settle();
    let order = await inPage(ORDER);
    verdict.checks.push({
      name: "Module1's row dropped just right of Module1's tab leaves the order alone",
      ok: same(order.held, [["Module1", "Module2"]]) && same(order.shown, ["Module1", "Module2"]),
      detail: JSON.stringify(order),
    });

    // --- a reorder carried off the strip and released over nothing ------------------------
    at = await inPage(RECTS);
    const first = at.tabs[order.shown[0]];
    const second = at.tabs[order.shown[1]];
    const grab = middle(second);
    const before = await inPage(ORDER);
    await mouse("mousePressed", grab.x, grab.y, { buttons: 1, clickCount: 1 });
    await mouse("mouseMoved", grab.x - 12, grab.y, { buttons: 1 });
    await mouse("mouseMoved", first.x + 4, grab.y, { buttons: 1 });
    await settle();
    const dragged = await inPage(ORDER);
    verdict.checks.push({ name: "mid-drag the strip shows the tab in its new place",
      ok: !same(dragged.shown, before.shown), detail: JSON.stringify(dragged.shown) });
    // Down onto the status bar: no strip, no group, no editor.
    await mouse("mouseMoved", first.x + 4, at.height - 3, { buttons: 1 });
    await settle();
    await mouse("mouseReleased", first.x + 4, at.height - 3, { clickCount: 1 });
    await settle();
    order = await inPage(ORDER);
    verdict.checks.push({
      name: "released over nothing, the strip shows the order the group holds",
      ok: same(order.shown, order.held[0]) && same(order.held, before.held),
      detail: JSON.stringify(order),
    });

    // --- a strip redrawn mid-drag ---------------------------------------------------------
    at = await inPage(RECTS);
    const one = at.tabs[order.shown[0]];
    const two = at.tabs[order.shown[1]];
    const hold = middle(two);
    await mouse("mousePressed", hold.x, hold.y, { buttons: 1, clickCount: 1 });
    await mouse("mouseMoved", hold.x - 12, hold.y, { buttons: 1 });
    await mouse("mouseMoved", one.x + one.w / 2 + 6, hold.y, { buttons: 1 });
    await settle();
    // Whichever tab is not the active one becomes it: the strip's key changes and it is rebuilt.
    await inPage(`(() => {
      const tabs = [...document.querySelectorAll(".group-tabs .tab")];
      window.__stripBefore = tabs;
      const idle = tabs.find((tab) => !tab.classList.contains("active"));
      window.xlideUi.act("activate", { module: idle.dataset.module });
      return idle.dataset.module;
    })()`);
    await settle();
    const rebuilt = await inPage(`(() => {
      const now = new Set(document.querySelectorAll(".group-tabs .tab"));
      return window.__stripBefore.filter((tab) => !now.has(tab)).length;
    })()`);
    verdict.checks.push({ name: "the strip was rebuilt under the drag",
      ok: rebuilt > 0, detail: `${rebuilt} element(s) replaced` });
    await mouse("mouseMoved", one.x + 4, hold.y, { buttons: 1 });
    await settle();
    await mouse("mouseReleased", one.x + 4, hold.y, { clickCount: 1 });
    await settle();
    order = await inPage(ORDER);
    const flat = order.held.flat();
    verdict.checks.push(
      { name: "after a strip redrawn mid-drag, the group holds each tab once",
        ok: flat.length === 2 && new Set(flat).size === 2, detail: JSON.stringify(order.held) },
      { name: "and the strip shows each once",
        ok: order.shown.length === 2 && new Set(order.shown).size === 2, detail: JSON.stringify(order.shown) });

    verdict.pass = verdict.checks.every((one) => one.ok);
  },
});
