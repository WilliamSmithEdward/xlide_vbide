/*
 * Dragging a tool pane with a real pointer: the two landings that went wrong.
 *
 * UNDER A NEIGHBOUR. A drop names its group by a path into the side's tree. Taking the pane
 * out of a group that held nothing else prunes that group and renumbers what is left, and the
 * path was resolved after the removal: Explorer dropped on the bottom edge of Properties
 * joined Properties' tabs instead of becoming a group underneath it (2026-12-04).
 *
 * NOWHERE. The drag moves the tab into each strip it crosses, to show where it would land. A
 * release over nothing left it in the last strip crossed, in a group that did not hold it, and
 * a click on it there blanked that group.
 *
 * A real pointer through Input.dispatchMouseEvent, for the reasons drop-page-probe.mjs gives.
 */
import { runPageProbe } from "./page-probe.mjs";

const DRIVE = `(async () => {
  const checks = [];
  const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });
  const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
  for (let waited = 0; waited < 20000; waited += 200) {
    if (document.querySelector('#dock-left .panel-tab[data-panel="explorer"]')
      && document.querySelector('#dock-bottom .panel-tab[data-panel="immediate"]')) { break; }
    await sleep(200);
  }
  const groups = [...document.querySelectorAll("#dock-left .dock-group")]
    .map((group) => [...group.querySelectorAll(".dock-tabs .panel-tab")].map((tab) => tab.dataset.panel));
  check("the left side starts as Explorer over Properties",
    JSON.stringify(groups) === JSON.stringify([["explorer"], ["properties", "outline"]]), JSON.stringify(groups));
  return { pass: checks.every((one) => one.ok), checks };
})()`;

/** Each side's groups, top to bottom, as the tabs their strips hold. */
const LAYOUT = `(() => {
  const side = (id) => [...document.querySelectorAll("#" + id + " .dock-group")]
    .map((group) => [...group.querySelectorAll(".dock-tabs .panel-tab")].map((tab) => tab.dataset.panel));
  return { left: side("dock-left"), bottom: side("dock-bottom") };
})()`;

const rectOf = (selector) => `(() => {
  const r = document.querySelector(${JSON.stringify(selector)})?.getBoundingClientRect();
  return r ? { x: r.x, y: r.y, w: r.width, h: r.height } : null;
})()`;

await runPageProbe({
  label: "xlide-pane-drag",
  drive: DRIVE,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const mouse = (type, x, y, extra = {}) => send("Input.dispatchMouseEvent",
      { type, x: Math.round(x), y: Math.round(y), button: "left", ...extra }, sessionId);
    const settle = () => new Promise((done) => setTimeout(done, 150));
    const middle = (box) => ({ x: box.x + box.w / 2, y: box.y + box.h / 2 });

    // --- under a neighbour ---------------------------------------------------------------
    const explorer = middle(await inPage(rectOf('#dock-left .panel-tab[data-panel="explorer"]')));
    const properties = await inPage(`(() => {
      const group = [...document.querySelectorAll("#dock-left .dock-group")]
        .find((one) => one.querySelector('.panel-tab[data-panel="properties"]'));
      const r = group.querySelector(".dock-body").getBoundingClientRect();
      return { x: r.x, y: r.y, w: r.width, h: r.height };
    })()`);
    const over = middle(properties);

    await mouse("mousePressed", explorer.x, explorer.y, { buttons: 1, clickCount: 1 });
    await mouse("mouseMoved", explorer.x + 12, explorer.y + 12, { buttons: 1 });
    await mouse("mouseMoved", over.x, over.y, { buttons: 1 });
    await settle();
    const petal = await inPage(rectOf(".drop-petal-bottom"));
    verdict.checks.push({ name: "over Properties the compass offers its bottom edge", ok: !!petal && petal.w > 0, detail: JSON.stringify(petal) });
    const onPetal = middle(petal ?? properties);
    await mouse("mouseMoved", onPetal.x, onPetal.y, { buttons: 1 });
    await settle();
    await mouse("mouseReleased", onPetal.x, onPetal.y, { clickCount: 1 });
    await settle();

    const under = await inPage(LAYOUT);
    verdict.checks.push({
      name: "Explorer dropped on Properties' bottom edge is a group under it",
      ok: JSON.stringify(under.left) === JSON.stringify([["properties", "outline"], ["explorer"]]),
      detail: JSON.stringify(under.left),
    });

    // --- nowhere -------------------------------------------------------------------------
    const immediate = middle(await inPage(rectOf('#dock-bottom .panel-tab[data-panel="immediate"]')));
    const strip = await inPage(`(() => {
      const r = document.querySelector("#dock-left .dock-tabs").getBoundingClientRect();
      return { x: r.x, y: r.y, w: r.width, h: r.height };
    })()`);
    const across = { x: strip.x + strip.w - 6, y: strip.y + strip.h / 2 };

    await mouse("mousePressed", immediate.x, immediate.y, { buttons: 1, clickCount: 1 });
    await mouse("mouseMoved", immediate.x + 12, immediate.y - 12, { buttons: 1 });
    await mouse("mouseMoved", across.x, across.y, { buttons: 1 });
    await settle();
    const carried = await inPage(LAYOUT);
    verdict.checks.push({
      name: "mid-drag the tab sits in the strip it is over",
      ok: carried.left[0]?.includes("immediate") === true,
      detail: JSON.stringify(carried.left),
    });

    // Up into the menu bar, which is no pane and no editor: a release there lands nowhere.
    await mouse("mouseMoved", across.x + 200, 4, { buttons: 1 });
    await settle();
    await mouse("mouseReleased", across.x + 200, 4, { clickCount: 1 });
    await settle();

    const released = await inPage(LAYOUT);
    verdict.checks.push(
      {
        name: "released over nothing, the tab is back in its own strip",
        ok: released.bottom.some((group) => group.includes("immediate"))
          && !released.left.some((group) => group.includes("immediate")),
        detail: JSON.stringify(released),
      },
      {
        name: "and the left side is as the first drop left it",
        ok: JSON.stringify(released.left) === JSON.stringify(under.left),
        detail: JSON.stringify(released.left),
      });

    verdict.pass = verdict.checks.every((one) => one.ok);
  },
});
