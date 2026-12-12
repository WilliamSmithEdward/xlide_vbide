/*
 * Code snippets: a keyword the developer chooses, offered in the completion list and expanded
 * into the code it stands for (#256).
 *
 * WHAT IS CHECKED IS THE MODULE'S TEXT. A snippet that is stored and never offered, or offered
 * and never expanded, leaves the module holding the keyword. So the accept goes through the
 * completion list as it is drawn - `act("snippets", {accept})` types the keyword, asks for the
 * list, and accepts the keyword's row - and the answer is read back out of the module.
 *
 * THE LIST IS THE DEVELOPER'S. It lives in the per-user store, so this suite puts back whatever
 * list it found. Run it under XLIDE_TEST_PREFERENCES_ROOT, as the gate does, and it never sees
 * a real one.
 *
 *   node tools\harness\snippets.mjs
 */
import { open, reporter, waitFor } from "./xlide-api.mjs";

const api = await open();
const project = await api.project();
const name = `Snip${process.pid}`;
const KEY = `zq${process.pid}loop`;

const { check, done } = reporter();

const SOURCE = [
  "Option Explicit",
  "",
  "Public Sub Uses()",
  "    ",
  "End Sub",
  "",
].join("\r\n");

const BODY = [
  "Dim ${1:rst} As Object",
  "Do Until $1.EOF",
  "    $0",
  "    $1.MoveNext",
  "Loop",
].join("\n");

const moduleText = async () => ((await api.readModule(name, project.projectId)).text ?? "").replace(/\r\n/g, "\n");
const listed = async () => (await api.act("snippets")).data?.snippets ?? [];

const before = await listed();
let made = false;

try {
  await api.component("add", { kind: "module", name, project: project.projectId });
  made = true;
  await api.writeModule(name, SOURCE, project.projectId);
  await waitFor("the seed to reach the module", async () => (await moduleText()).includes("Public Sub Uses()"));
  await api.pane("open", { module: name, project: project.projectId });
  await waitFor("the module to be the one on screen", async () =>
    (await api.ui()).focus.model?.toLowerCase().endsWith(`/${name.toLowerCase()}`));

  // ---- the list, and what it refuses ----

  const saved = await api.act("snippets", {
    set: JSON.stringify([...before, { keyword: KEY, description: "A loop over a recordset", body: BODY }]),
  });
  check("a snippet is saved", saved.did, saved.detail);
  check("and the list holds it", (await listed()).some((one) => one.keyword === KEY && one.body === BODY),
    JSON.stringify(await listed()));

  const twice = await api.act("snippets", {
    set: JSON.stringify([{ keyword: KEY, body: "x" }, { keyword: KEY.toUpperCase(), body: "y" }]),
  });
  check("two snippets with one keyword are refused, in words", !twice.did && /already uses/.test(twice.detail ?? ""),
    twice.detail);
  check("and a refused list changes nothing", (await listed()).some((one) => one.body === BODY),
    JSON.stringify(await listed()));

  // ---- offered and expanded, in the module ----

  await api.caret(4, { module: name, column: 5, project: project.projectId });
  const accepted = await api.act("snippets", { accept: KEY });
  check("the completion list offers the keyword, first, and accepts it", accepted.did, accepted.detail);

  await waitFor("the snippet's code to reach the module", async () =>
    (await moduleText()).includes("Do Until rst.EOF"), { budgetMs: 12000 }).catch(() => {});

  const text = await moduleText();
  check("the keyword is replaced by the snippet's code, indented where it was typed",
    text.includes([
      "Public Sub Uses()",
      "    Dim rst As Object",
      "    Do Until rst.EOF",
      "        ",
      "        rst.MoveNext",
      "    Loop",
      "End Sub",
    ].join("\n")) && !text.includes(KEY),
    text);

  // ---- not offered where a keyword is only a word ----

  await api.writeModule(name, ["Option Explicit", "", "Public Sub Uses()", "    ' note", "End Sub", ""].join("\r\n"), project.projectId);
  await waitFor("the comment line to be on screen", async () =>
    (((await api.readModule(name, project.projectId, { live: true })).text ?? "").replace(/\r\n/g, "\n")).includes("    ' note\nEnd Sub"));
  await api.caret(4, { module: name, column: 11, project: project.projectId });
  const inComment = await api.act("snippets", { accept: KEY });
  check("a keyword typed in a comment is not offered", !inComment.did, inComment.detail);
  check("and stays as typed", (await waitFor("the typed keyword to reach the module", async () =>
    (await moduleText()).includes(`' note${KEY}`), { budgetMs: 8000 }).then(() => true).catch(() => false)),
    await moduleText());

  // ---- the dialog ----

  const opened = await api.act("toolbar", { command: "openSnippets" });
  const up = (await api.ui()).dialogs.map((one) => one.title);
  check("the snippets dialog opens from the toolbar", opened.did && up.includes("Code snippets"),
    JSON.stringify({ opened, up }));
  await api.act("closeDialogs");
  check("and closes", !(await api.ui()).dialogs.some((one) => one.title === "Code snippets"));
} finally {
  await api.act("snippets", { set: JSON.stringify(before) }).catch(() => {});
  check("the list is put back as it was found", (await listed()).length === before.length,
    JSON.stringify(await listed()));

  if (made) {
    await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
    await api.component("remove", { name, project: project.projectId }).catch(() => {});
  }

  process.exitCode = done();
}
