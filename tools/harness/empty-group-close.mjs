/*
 * The way out of an empty editor group.
 *
 * A split is saved with the page and comes back empty, held open for the next document opened
 * in it. That is on purpose, and it had no off switch: the group stood until a tab had been
 * dragged in and out of it again. Its strip now carries a close control, shown exactly while
 * the group is empty, held open, and not the only one.
 *
 * Run against the debug fixture:
 *   node tools\harness\empty-group-close.mjs
 */

import { open, reporter, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const project = await api.project();
const { check, done } = reporter();
const id = project.projectId;

const groups = async () => ((await api.ui()).workspace?.groups ?? [])
  .map((group) => ({ tabs: (group.tabs ?? []).length, closable: group.closable === true }));
const closers = async () => {
  let said = await api.ask(`JSON.stringify([...document.querySelectorAll(".editor-group")].map((group) => {
    const button = group.querySelector(".group-close");
    const box = button?.getBoundingClientRect();
    return { there: !!button, shown: !!button && !button.hidden && box.width > 0, width: box?.width ?? 0, height: box?.height ?? 0 };
  }))`);
  while (typeof said === "string") { try { said = JSON.parse(said); } catch { break; } }
  return said;
};
const settled = (label, wanted) => waitFor(label, async () => {
  const now = await groups();
  return wanted(now) ? now : null;
}, { budgetMs: 8000 }).catch(() => groups());

/** One group: every empty one a run or a session before this left standing is closed. */
const clear = async () => {
  for (let attempt = 0; attempt < 8; attempt++) {
    const closed = await api.act("closeEmptyGroup").catch(() => ({ did: false }));
    if (!closed.did) { break; }
  }
};

try {
  await clear();
  await api.pane("open", { module: "Helper", project: id });
  await api.pane("open", { module: "Runner", project: id });
  await wait(1000);
  await api.act("split", { direction: "right" });
  const split = await settled("two groups", (now) => now.length === 2);
  check("a split makes a second group", split.length === 2, JSON.stringify(split));
  check("and no group with a tab in it offers to close", split.every((one) => !one.closable)
    && (await closers()).every((one) => !one.shown), JSON.stringify(split));

  // The page loads again: the arrangement comes back, the tabs gather in one group.
  await api.reload();
  await wait(3000);
  const back = await settled("the saved split", (now) => now.length === 2);
  const empty = back.filter((one) => one.tabs === 0);
  check("the saved split comes back with an empty group", back.length === 2 && empty.length === 1, JSON.stringify(back));
  check("which the state calls closable, and the group with the tabs is not",
    empty.every((one) => one.closable) && back.filter((one) => one.tabs > 0).every((one) => !one.closable),
    JSON.stringify(back));

  const drawn = await closers();
  const shown = drawn.filter((one) => one.shown);
  check("its strip shows the close control, a target of 24px or more",
    shown.length === 1 && shown[0].width >= 24 && shown[0].height >= 24, JSON.stringify(drawn));

  await api.ask(`(document.querySelector(".group-close:not([hidden])")?.click(), "clicked")`);
  const closed = await settled("one group", (now) => now.length === 1);
  check("a click on it closes the group", closed.length === 1 && closed[0].tabs > 0, JSON.stringify(closed));
  check("and the group left over has no control to close it", (await closers()).every((one) => !one.shown), JSON.stringify(await closers()));

  const refused = await api.act("closeEmptyGroup");
  check("the api's closeEmptyGroup refuses when there is nothing to close", refused.did === false, refused.detail);

  await api.reload();
  await wait(3000);
  const after = await groups();
  check("the closed group stays gone when the page loads again", after.length === 1, JSON.stringify(after));

  // The api's own route, on a second saved split.
  await api.act("split", { direction: "down" });
  await settled("two groups again", (now) => now.length === 2);
  await api.reload();
  await wait(3000);
  await settled("the second saved split", (now) => now.length === 2);
  const byApi = await api.act("closeEmptyGroup");
  const gone = await settled("one group again", (now) => now.length === 1);
  check("closeEmptyGroup closes it as the click does", byApi.did === true && gone.length === 1, `${byApi.detail}; ${JSON.stringify(gone)}`);
} finally {
  // One group, whatever a failed check left standing.
  await clear();
}

done();
