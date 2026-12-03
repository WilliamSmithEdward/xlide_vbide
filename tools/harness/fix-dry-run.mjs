/*
 * A quick fix the engine would not stand behind is withheld from the lightbulb (#187).
 *
 * The engine tries each fix on a copy of the text and analyses the copy; a fix that would leave
 * an error the module does not have arrives marked withheld, with the reason. engine/test's
 * fix-dry-run.mjs holds the rule. What only the live product can answer is whether that verdict
 * survives the trip - engine, host, page - and reaches the two places a fix is offered: the
 * lightbulb, and a finding's right-click in the Problems pane.
 *
 * Both cases were compiled by the VBE when the defects were found (2026-12-03): the Call
 * continued over two lines gets `Helper(1, _)` from the fix, which the VBE refuses, and the
 * same Call on one line gets `Helper(1, 2)`, which it compiles.
 *
 * Run against the debug fixture:
 *   node tools\harness\fix-dry-run.mjs
 */

import { open, reporter, waitFor } from "./xlide-api.mjs";

const api = await open();
const project = await api.project();
const { check, done } = reporter();
const CRLF = "\r\n";
const NAME = `Dry${process.pid % 10000}`;
const FIX = "Add parentheses to Call argument list";

const HELPER = [
  "Option Explicit",                                        // 1
  "",                                                       // 2
  "Private Sub Helper(ByVal a As Long, ByVal b As Long)",   // 3
  "    Debug.Print a + b",                                  // 4
  "End Sub",                                                // 5
  "",                                                       // 6
  "Public Sub Main()",                                      // 7
];
const CONTINUED = [...HELPER, "    Call Helper 1, _", "        2", "End Sub"];   // the Call is line 8
const ONE_LINE = [...HELPER, "    Call Helper 1, 2", "End Sub"];

const titles = (answer) => (answer.data ?? []).map((one) => one.title);

// The name the page knows the project by: the file's, which is what a finding's row carries.
// Read off the page's own name for the model on screen, `xlide:/<file>/<module>`.
const bookOnScreen = async () => decodeURIComponent(((await api.ui()).focus.model ?? "").split("/")[1] ?? "");

/**
 * Writes the module and answers the finding the fix belongs to, once it is reported: its line
 * and column are where the squiggle is, which is where a lightbulb has to be asked.
 */
async function seed(lines) {
  await api.writeModule(NAME, lines.join(CRLF), project.projectId);
  await api.caret(8, { module: NAME, project: project.projectId, column: 5 });
  await waitFor("the page to be showing the module", async () =>
    ((await api.ui()).focus.model ?? "").toLowerCase().endsWith(`/${NAME.toLowerCase()}`));
  return waitFor("the Call's finding to be reported", async () =>
    ((await api.problems()).findings ?? []).find((one) =>
      (one.module ?? "").toLowerCase() === NAME.toLowerCase() && one.code === "call-requires-parens") ?? null,
    { budgetMs: 20000 });
}

try {
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => { });
  await api.component("add", { kind: "module", name: NAME, project: project.projectId });

  /* ---- the fix that would break the line -------------------------------------------------- */

  const at = await seed(CONTINUED);

  const broken = await waitFor("the lightbulb to answer for the finding", async () => {
    const answer = await api.act("quickFixes", { line: at.line, column: at.column });
    return titles(answer).length > 0 || (answer.withheld ?? []).some((one) => one.title === FIX) ? answer : null;
  }, { budgetMs: 15000 });
  const withheld = (broken.withheld ?? []).find((one) => one.title === FIX);
  check("the lightbulb does not offer a fix that would leave a new error",
    !titles(broken).includes(FIX), titles(broken).join(" | ") || "(none)");
  check("and lists it as withheld, with the error it would leave",
    withheld !== undefined && /invalid-line-continuation/.test(String(withheld.refused)),
    withheld?.refused ?? `withheld: ${JSON.stringify(broken.withheld ?? [])}`);
  check("the finding's other entries are still there",
    titles(broken).some((one) => one.startsWith("Suppress 'call-requires-parens'")),
    titles(broken).join(" | ") || "(none)");

  const fromPane = await api.act("problemFixes", {
    module: NAME, project: await bookOnScreen(), line: at.line, column: at.column,
  });
  const paneTitles = (fromPane.data ?? fromPane.fixes ?? []).map((one) => one.title ?? one);
  check("the Problems pane's right-click does not offer it either",
    fromPane.did !== false && !paneTitles.includes(FIX), `${fromPane.detail ?? ""} ${paneTitles.join(" | ")}`);

  /* ---- the same fix where it works ----------------------------------------------------------- */

  const then = await seed(ONE_LINE);

  const sound = await waitFor("the fix to be offered on the one-line Call", async () => {
    const answer = await api.act("quickFixes", { line: then.line, column: then.column });
    return titles(answer).includes(FIX) ? answer : null;
  }, { budgetMs: 15000 }).catch(() => null);
  check("the same fix is offered where it leaves the line compiling",
    sound !== null, sound === null ? "not offered" : titles(sound).join(" | "));
  check("and is not listed as withheld there",
    sound !== null && !(sound.withheld ?? []).some((one) => one.title === FIX),
    JSON.stringify(sound?.withheld ?? []));
} finally {
  await api.pane("close", { module: NAME, project: project.projectId, answer: "discard" }).catch(() => { });
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => { });
}

done();
