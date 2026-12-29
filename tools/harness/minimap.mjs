/*
 * The minimap switch (#283).
 *
 * The minimap is a setting, `minimap`, one for every editor group. This drives the three ways to
 * flip it - Toggle Minimap in the command palette (`editorAction xlide.toggleMinimap`), the
 * settings dialog's switch, and the settings route - and reads `ui.minimap`, what each group's
 * editor actually laid out:
 *
 *   - hidden from one group, is it hidden in every group?
 *   - is a group split off afterwards hidden too?
 *   - does the choice survive a reload of the page, and reach the settings file?
 *   - does the dialog's switch bring it back everywhere?
 *
 * It splits the workspace and leaves one group behind it, adds a module of its own and takes it
 * away again, and puts the developer's switch back.
 *
 * Run against the debug fixture:
 *   node tools\harness\minimap.mjs
 */

import { open, reporter, scratchModule, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const projects = (await api.ui()).explorer?.projects ?? [];
const debugProject = projects.find((one) => one.modules?.some((m) => m.name === "Helper"));
const project = debugProject ?? await api.project();
const { check, done } = reporter();
const id = project.projectId ?? project.name;

const minimapNow = async () => (await api.ui()).minimap;
const groupCount = async () => ((await api.ui()).workspace?.groups ?? []).length;
const said = (minimap) => `setting ${minimap.setting}; groups ${minimap.groups.map((g) => `${g.enabled ? "on" : "off"}/${g.width}px`).join(", ")}`;
const everywhere = (on) => (minimap) => minimap.groups.length > 0 && minimap.setting === on
  && minimap.groups.every((group) => group.enabled === on && (on ? group.width > 0 : group.width === 0));
const settled = (label, wanted) => waitFor(label, async () => {
  const now = await minimapNow();
  return wanted(now) ? now : null;
}, { budgetMs: 10000, pollMs: 250 }).catch(() => minimapNow());

/** One group: the empty ones a reload leaves standing are closed. */
const clear = async () => {
  for (let attempt = 0; attempt < 8; attempt++) {
    const closed = await api.act("closeEmptyGroup").catch(() => ({ did: false }));
    if (!closed.did) { break; }
  }
};

const switchWas = (await api.settings()).minimap;
const scratch = `MinimapProbe${process.pid % 100000}`;
const scratchPane = scratchModule(api, id, scratch);

try {
  console.log("the minimap switch\n");

  // From one group: a reload gathers the tabs into one and leaves the others empty to close.
  await api.reload();
  await wait(3000);
  await clear();
  await api.settings({ minimap: true });
  await api.pane("open", { module: "Helper", project: id });
  await api.pane("open", { module: "Runner", project: id });
  await wait(1000);
  await api.act("split", { direction: "right" });
  await waitFor("two groups", async () => (await groupCount()) === 2 || null, { budgetMs: 8000 });

  const shown = await settled("the minimap in both groups", everywhere(true));
  check("on, every group draws the minimap", everywhere(true)(shown) && shown.groups.length === 2, said(shown));

  // ---- the command palette ----
  const toggled = await api.act("editorAction", { id: "xlide.toggleMinimap" });
  const hidden = await settled("the minimap gone from both groups", everywhere(false));
  check("Toggle Minimap hides it in every group, not only the one it ran in",
    toggled.did === true && everywhere(false)(hidden) && hidden.groups.length === 2, `${toggled.detail}; ${said(hidden)}`);
  check("and the settings file has it off", (await api.settings()).minimap === false);

  // ---- a group made afterwards ----
  // A split takes the active tab into the new group, so the active group needs a second one: a
  // module of this run's own, since one already open elsewhere is only shown where it is.
  await api.component("add", { kind: "module", name: scratch, project: id });
  await api.pane("open", { module: scratch, project: id });
  await wait(1000);
  await api.act("split", { direction: "down" });
  await waitFor("three groups", async () => (await groupCount()) === 3 || null, { budgetMs: 8000 });
  const third = await settled("the new group without a minimap", (now) => now.groups.length === 3 && everywhere(false)(now));
  check("a group split off afterwards has none either", third.groups.length === 3 && everywhere(false)(third), said(third));

  // ---- a reload ----
  await api.reload();
  await wait(3000);
  const reloaded = await settled("the reloaded page without a minimap", everywhere(false));
  check("after a reload it is still hidden in every group", everywhere(false)(reloaded), said(reloaded));

  // ---- the dialog's switch ----
  const viaPage = await api.act("settings", { key: "minimap", value: "true" });
  const back = await settled("the minimap back in every group", everywhere(true));
  check("the dialog's switch brings it back in every group", viaPage.did === true && everywhere(true)(back), `${viaPage.detail}; ${said(back)}`);
  check("and the settings file has it on", (await api.settings()).minimap === true);

  // ---- the route ----
  await api.settings({ minimap: false });
  const byRoute = await settled("the route's off reaching the page", everywhere(false));
  check("the settings route reaches every group too", everywhere(false)(byRoute), said(byRoute));
} finally {
  await api.settings({ minimap: switchWas }).catch((error) => console.log(`  (the switch was left as it was: ${error.message})`));
  await scratchPane.dispose();
  await api.reload().catch(() => {});
  await wait(3000);
  await clear();
}

process.exit(done());
