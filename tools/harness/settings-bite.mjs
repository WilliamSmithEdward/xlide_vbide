/*
 * Does every setting actually change what the editor does?
 *
 * WHY THIS EXISTS. On 2026-08-09 the export mode dropdown was found to have never reached the plan
 * at all: the control rebuilt itself and discarded the selection four lines before it was read, so
 * choosing "Delete them" did nothing and the dropdown snapped back on its own. Nothing caught it
 * because the api passes the mode as an argument and never touches the control. A setting that
 * saves correctly and changes nothing is a defect this product has already had.
 *
 * Of seven settings, two were named in any harness file before this. Three of the others govern
 * Enter and could not be driven at all until `act("press")` arrived the same day.
 *
 * Each is set BOTH WAYS and the behaviour observed. The stored value is not the subject: a setting
 * that round-trips through the store and reaches nothing is exactly what is being looked for.
 *
 *   node tools\harness\settings-bite.mjs
 */
import { open, reporter, scratchModule, waitFor, waitUntilStable } from "./xlide-api.mjs";

const api = await open();
const project = await api.project();
const name = `Bite${process.pid}`;

const { check, done } = reporter();
const scratch = scratchModule(api, project.projectId, name);

const live = async () =>
  ((await api.readModule(name, project.projectId, { live: true })).text ?? "")
    .split(/\r?\n/);

/**
 * Seeds the module, puts the caret at the end of a line, and presses Enter.
 *
 * THE SEED WAIT IS WHAT KEEPS THE REST HONEST. This is called six times against the same module,
 * so at the moment the write goes out the module still holds the PREVIOUS run's result - which
 * already has the extra line Enter is about to add. Wait only for "a line appeared" and it is
 * satisfied by the leftovers before the seed has even landed, and the suite compares two settings
 * by reading the same stale text twice. So the seed is waited for as a whole text first, and only
 * then does the line count mean anything.
 */
async function enterOn(source, line) {
  const seed = source.join("\n").trim();

  await api.writeModule(name, source.join("\r\n"), project.projectId);
  await waitFor("the seed to be the module's whole text", async () =>
    (await live()).join("\n").trim() === seed);

  await api.caret(line, { module: name, project: project.projectId, column: source[line - 1].length + 1 });
  await waitFor("the caret to reach the end of the line Enter is pressed on", async () => {
    const focus = (await api.ui()).focus;
    return focus?.line === line && focus?.column === source[line - 1].length + 1;
  });

  await api.act("press", { key: "Enter" });
  // A line appeared, which is neutral about WHAT was built - that is what the checks compare.
  await waitFor("Enter to add a line", async () => (await live()).length > source.length);
  return live();
}

const restore = await api.settings();
let made = false;

try {
  await api.component("add", { kind: "module", name, project: project.projectId });
  made = true;
  await api.writeModule(name, "Option Explicit\r\n", project.projectId);
  await waitFor("the new module to hold its first line", async () =>
    ((await api.readModule(name, project.projectId)).text ?? "").includes("Option Explicit"));

  await api.pane("open", { module: name, project: project.projectId });
  await waitFor("the module to be the one on screen", async () =>
    (await api.ui()).focus.model?.toLowerCase().endsWith(`/${name.toLowerCase()}`));

  /*
   * THE OPENER MUST NOT ALREADY HAVE ITS CLOSER. Smart Enter builds a block when there is one to
   * build; pressing Enter on a Sub that already has its End Sub below it is an ordinary newline,
   * and both layouts then look identical. The first version of this check measured exactly that
   * and reported a working setting dead.
   */
  const opener = ["Option Explicit", "", "Public Sub Go()", ""];
  await api.settings({ blockLayout: "comfy" });
  const comfy = (await enterOn(opener, 3)).slice(2, 8).join("|");
  await api.settings({ blockLayout: "compact" });
  const compact = (await enterOn(opener, 3)).slice(2, 8).join("|");
  check("blockLayout changes the block smart Enter builds", comfy !== compact,
    `comfy ${JSON.stringify(comfy)} and compact ${JSON.stringify(compact)} are the same`);

  const comment = ["Option Explicit", "", "' a comment", ""];
  await api.settings({ continueCommentOnNewline: true });
  const continued = (await enterOn(comment, 3))[3] ?? "";
  await api.settings({ continueCommentOnNewline: false });
  const bare = (await enterOn(comment, 3))[3] ?? "";
  check("continueCommentOnNewline decides whether the next line is a comment",
    continued.trimStart().startsWith("'") && !bare.trimStart().startsWith("'"),
    `on gave ${JSON.stringify(continued)}, off gave ${JSON.stringify(bare)}`);

  const padded = ["Option Explicit", "", "'    padded", ""];
  await api.settings({ continueCommentOnNewline: true, mirrorCommentSpacing: true });
  const mirrored = (await enterOn(padded, 3))[3] ?? "";
  await api.settings({ mirrorCommentSpacing: false });
  const unmirrored = (await enterOn(padded, 3))[3] ?? "";
  check("mirrorCommentSpacing repeats the spaces after the apostrophe",
    mirrored !== unmirrored && mirrored.length > unmirrored.length,
    `on gave ${JSON.stringify(mirrored)}, off gave ${JSON.stringify(unmirrored)}`);

  const explorer = {};
  for (const on of [true, false]) {
    await api.settings({ treeFollowsEditor: on });
    await waitFor(`treeFollowsEditor to read back as ${on}`, async () =>
      (await api.settings()).treeFollowsEditor === on);

    await api.pane("open", { module: name, project: project.projectId });
    // Settled rather than slept on, and stability is a different question from whether the two
    // snapshots DIFFER, which is what the check below asks.
    explorer[String(on)] = JSON.stringify(
      await waitUntilStable(async () => (await api.ui()).explorer));
  }

  check("treeFollowsEditor changes what the explorer shows",
    explorer.true !== explorer.false,
    "the explorer snapshot was identical with it on and off");

  /*
   * insertOptionExplicit is observed at the only place it acts: the birth of a module. Both
   * ways, on the LIVE text, because the stored value is not the subject. The restore path's
   * refusal to seed is pinned from the other side, by change-log.mjs's exact-text restores.
   */
  // Read WITHOUT live: the live read serves the page's open documents, and a just-born module
  // has no tab yet. The default read answers the host's own code module, which is the subject.
  const seeded = `${name}Seeded`;
  await api.settings({ insertOptionExplicit: true });
  await api.component("add", { kind: "module", name: seeded, project: project.projectId });
  const born = ((await api.readModule(seeded, project.projectId)).text ?? "");
  check("insertOptionExplicit on: a module xlide creates is born with the line",
    born.trim() === "Option Explicit", JSON.stringify(born));
  await api.component("remove", { name: seeded, project: project.projectId });

  await api.settings({ insertOptionExplicit: false });
  await api.component("add", { kind: "module", name: seeded, project: project.projectId });
  const unseeded = ((await api.readModule(seeded, project.projectId)).text ?? "");
  check("insertOptionExplicit off: a module xlide creates is born empty",
    unseeded.trim() === "", JSON.stringify(unseeded));
  await api.component("remove", { name: seeded, project: project.projectId });

  /*
   * editorZoom is read off the PAINT: the computed size of the lines the editor drew, which
   * is the only place a size is a size (#184). Both ways, and through the page's own update too,
   * since the dialog is how a person changes it.
   */
  await api.pane("open", { module: name, project: project.projectId });
  const drawnSize = async () => {
    const found = await api.inspect(".editor-group .monaco-editor .view-lines", { styles: "font-size", max: 1 });
    return String((found.elements ?? [])[0]?.styles?.["font-size"] ?? "");
  };
  await api.settings({ editorZoom: 100 });
  await waitFor("the code to be drawn at 13px, which is 100%", async () => (await drawnSize()) === "13px");
  await api.settings({ editorZoom: 150 });
  const large = await waitFor("the code to be drawn at 19.5px",
    async () => ((await drawnSize()) === "19.5px" ? "19.5px" : null)).catch(() => null);
  check("editorZoom changes the size the code is drawn at", large === "19.5px",
    `asked for 150% and the lines are drawn at ${JSON.stringify(await drawnSize())}`);

  const dialled = await api.act("settings", { key: "editorZoom", value: 200 });
  const viaPage = await waitFor("the dialog's change to be drawn",
    async () => ((await drawnSize()) === "26px" ? "26px" : null)).catch(() => null);
  check("and the dialog's own change reaches the paint and the store",
    dialled.did && viaPage === "26px" && (await api.settings()).editorZoom === 200,
    `${dialled.detail}; drawn ${JSON.stringify(await drawnSize())}, stored ${(await api.settings()).editorZoom}`);

  await api.settings({ editorZoom: 4000 });
  check("a zoom outside the range is held to the range",
    (await api.settings()).editorZoom === 300, String((await api.settings()).editorZoom));
  await api.settings({ editorZoom: restore.editorZoom ?? 100 });

  /*
   * THERE ARE SIX SETTINGS, not seven. `formatCanonicalKeywords` was removed on 2026-08-09 after
   * this suite could not find a way to observe it.
   *
   * It reached the formatter and was conditional there, but two paths canonicalise keywords before
   * the formatter is ever asked and neither consults a setting: the HOST respells them as it takes
   * a module, and the page recases every touched line 200ms after it settles. Typing
   * `public sub go()` with the switch OFF still produced `Public Sub go()`.
   *
   * So the switch promised what it could not deliver. Formatting still respells, always. If a
   * `formatCanonicalKeywords` row ever comes back to the dialog, this comment is the reason to
   * ask what changed underneath it first.
   */
  const known = Object.keys(await api.settings());
  check("no setting has appeared that nothing here exercises",
    !known.includes("formatCanonicalKeywords"),
    `settings answers ${JSON.stringify(known)}. A new one needs a row above, or a reason here.`);

  /*
   * CHANGING ONE SETTING MUST NOT MOVE ANOTHER, and this is checked through the PAGE.
   *
   * Everything above drives `api.settings`, which is the host route: it reads the stored settings
   * and replaces one field, so it cannot express the defect. The page posts what it believes the
   * whole settings object to be, and its post was one field short - syncEngine was never in it -
   * so choosing any other setting reset the developer's sync planner to the shipped default. Two
   * separate copies of the same six keys, neither referring to the other, and no test that
   * crossed the two paths.
   */
  await api.settings({ syncEngine: "builtIn" });
  await waitFor("the planner to read back as builtIn", async () =>
    (await api.settings()).syncEngine === "builtIn");

  const nudged = await api.act("settings", { key: "formatIndentSize", value: 3 });
  check("one setting can be changed the way the dialog changes it", nudged.did, nudged.detail);

  await waitFor("the indent size to come back as 3", async () =>
    (await api.settings()).formatIndentSize === 3);

  const after = await api.settings();
  check("and changing it left the sync planner where the developer put it",
    after.syncEngine === "builtIn",
    `syncEngine is ${JSON.stringify(after.syncEngine)} after a page-side change to a different setting`);

  // ---- two changes inside one round trip ----
  // The dialog built each post from the settings as last echoed, so the second of two changes
  // made before the first echo carried the first one's old value and took it back.
  await api.act("settings");
  await waitFor("the settings dialog", async () => String(await api.ask(`String(!!document.querySelector("#settings-card"))`)).includes("true"), { budgetMs: 4000 });
  let pair = await api.ask(`(() => {
    const boxes = ["continueCommentOnNewline", "mirrorCommentSpacing"].map((key) => document.querySelector("#setting-" + key));
    const before = boxes.map((box) => box.checked);
    for (const box of boxes) { box.click(); }
    return JSON.stringify({ before, clicked: boxes.map((box) => box.checked) });
  })()`);
  while (typeof pair === "string") { pair = JSON.parse(pair); }
  await waitUntilStable(async () => JSON.stringify(await api.settings()), { quiet: 5, budgetMs: 5000 }).catch(() => {});
  const both = await api.settings();
  check("two settings changed before the first echo are both kept",
    both.continueCommentOnNewline === !pair.before[0] && both.mirrorCommentSpacing === !pair.before[1],
    JSON.stringify({ before: pair.before, held: [both.continueCommentOnNewline, both.mirrorCommentSpacing] }));
  await api.ask(`(document.querySelector("#settings-close")?.click(), "closed")`);

} finally {
  await api.settings(restore).catch(() => {});
  await api.component("remove", { name: `${name}Seeded`, project: project.projectId }).catch(() => {});
  if (made) {
    await scratch.dispose();
  }

  process.exitCode = done();
}
