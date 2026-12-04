/*
 * Unloading the add-in in the Add-In Manager and loading it again brings the editor back (#209).
 *
 * The Add-In Manager's Loaded box sets the add-in's `Connect` property. Cleared, the host calls
 * OnDisconnection(UserClosed) and the session goes. Ticked again in the same Excel, the host
 * calls OnConnection with the mode AfterStartup and NEVER calls OnStartupComplete, because its
 * startup completed long ago. Everything that brings the editor up hung off that second call, so
 * the add-in was connected and nothing appeared.
 *
 * The gesture is made by VBA in the workbook, started by Application.OnTime: it cannot be made
 * through the api, because the door that would carry the request is part of what unloads. Both
 * halves are scheduled while the door is still up, a few seconds apart: one macro clears
 * `Connect` and the other sets it again, as the two clicks do.
 *
 * NEEDS "Trust access to the VBA project object model", which is what lets workbook code reach
 * Application.VBE. The suite says so and stops when it is off, rather than failing.
 *
 * Run against the debug fixture:
 *   node tools\harness\addin-reconnect.mjs
 */

import { open, reporter, wait, waitFor } from "./xlide-api.mjs";

let api = await open();
const project = await api.project();
const { check, done } = reporter();
const CRLF = "\r\n";
const NAME = `Reconnect${process.pid % 10000}`;

const MACROS = [
  "Option Explicit",
  "",
  "Private Function XlideAddIn() As Object",
  "    Dim one As Object",
  "    For Each one In Application.VBE.AddIns",
  "        If LCase$(one.ProgId) = \"xlide.vbeaddin\" Then Set XlideAddIn = one",
  "    Next one",
  "End Function",
  "",
  "Public Sub XlideUnload()",
  "    XlideAddIn.Connect = False",
  "End Sub",
  "",
  "Public Sub XlideLoad()",
  "    XlideAddIn.Connect = True",
  "End Sub",
];

const trusted = await api.immediate("? Application.VBE.AddIns.Count");
if (trusted.failed) {
  console.log(`  skipped: workbook code cannot reach Application.VBE here (${trusted.text}).`);
  console.log("  Turn on Trust access to the VBA project object model to run this suite.");
  process.exit(0);
}

/** Whether the door answers, asked of a fresh connection each time: the old one died with it. */
const doorUp = async () => {
  try {
    const fresh = await open();
    const state = await fresh.state();
    return state ? fresh : null;
  } catch {
    return null;
  }
};

await api.component("add", { kind: "module", name: NAME, project: project.projectId });
await api.writeModule(NAME, MACROS.join(CRLF), project.projectId);

try {
  const before = await api.doctor();
  check("the editor is up before anything is unloaded", before.engineUp === true && before.surfaceReady === true, JSON.stringify(before.findings ?? []));

  /* ---- unload ---------------------------------------------------------------------------------- */

  // Both scheduled now, and answered before either runs: the lines that ask are served by the
  // session that is about to go, and once it has gone nothing of ours is left to ask the second.
  await api.immediate(`Application.OnTime Now + TimeValue("00:00:03"), "'${project.projectId}'!${NAME}.XlideUnload"`);
  await api.immediate(`Application.OnTime Now + TimeValue("00:00:12"), "'${project.projectId}'!${NAME}.XlideLoad"`);
  const gone = await waitFor("the door to go with the session", async () => (await doorUp()) === null,
    { budgetMs: 10000 }).then(() => true).catch(() => false);
  check("unloading the add-in takes the editor down", gone);

  /* ---- load again ------------------------------------------------------------------------------ */

  const back = await waitFor("the door to answer again", doorUp, { budgetMs: 40000 }).catch(() => null);
  check("loading it again brings the door back", back !== null);

  if (back) {
    api = back;
    const after = await waitFor("the session to be healthy again", async () => {
      const doctor = await api.doctor();
      return doctor.engineUp === true && doctor.surfaceReady === true && doctor.ghostReadersUp === true ? doctor : null;
    }, { budgetMs: 30000 }).catch(() => null);
    check("and the editor is healthy: engine up, page ready, readers up", after !== null,
      after === null ? JSON.stringify((await api.doctor().catch(() => ({}))).findings ?? "no answer") : "");

    const shown = await waitFor("the page to show a module", async () =>
      ((await api.ui()).focus?.model ?? "").length > 0, { budgetMs: 15000 }).then(() => true).catch(() => false);
    check("with a module on screen", shown);

    await wait(500);
    const found = await api.problems().then((one) => Array.isArray(one.findings)).catch(() => false);
    check("and the analysis answering", found);
  }
} finally {
  await api.pane("close", { module: NAME, project: project.projectId, answer: "discard" }).catch(() => { });
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => { });
}

done();
