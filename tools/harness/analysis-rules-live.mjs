/*
 * Machine-wide analyzer rule settings on the LIVE product: the catalog over the door, an
 * override moving the Problems pane, the settings file carrying it, the refusal for an illegal
 * move, the lightbulb's machine-wide entry, and the inline-suppression writer - the same
 * mechanism the rules modal and the problems pane's menu run.
 *
 * Every wait names the state it waits FOR, and a timeout is a failure, never a settle.
 *
 * Run against the debug fixture:
 *   node tools\harness\analysis-rules-live.mjs
 */

import { open, reporter, wait } from "./xlide-api.mjs";
import { readFileSync } from "node:fs";
import { join } from "node:path";

const api = await open();
const project = await api.project();
const { check, done } = reporter();
const CRLF = "\r\n";
const NAME = `Rules${process.pid % 10000}`;

/** A module's text as the HOST holds it, once it satisfies the predicate or the budget is out. */
async function hostTextWhen(module, predicate, budgetMs = 15000) {
  const until = Date.now() + budgetMs;
  let text = "";
  do {
    text = (await api.readModule(module, project.projectId)).text ?? "";
    if (predicate(text)) {
      return text;
    }
    await wait(200);
  } while (Date.now() < until);
  return text;
}

async function problemsFor(module, expected) {
  let rows = [];
  const until = Date.now() + 25000;
  while (Date.now() < until) {
    await wait(600);
    const now = (await api.problems().catch(() => ({ findings: [] }))).findings ?? [];
    rows = now.filter((one) => (one.module ?? "").toLowerCase() === module.toLowerCase());
    if (expected(rows)) { return { rows, arrived: true }; }
  }
  return { rows, arrived: false };
}

const codes = (rows) => rows.map((one) => one.code).sort().join(",") || "(none)";
const settingsFile = () => join(process.env.XLIDE_TEST_PREFERENCES_ROOT ?? process.env.LOCALAPPDATA, "xlide_vbide", "settings.json");
const settingsText = () => {
  try { return readFileSync(settingsFile(), "utf8"); } catch { return ""; }
};

try {
  await api.command("reset").catch(() => {});
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name: NAME, project: project.projectId });

  // A clean slate, whatever an interrupted earlier run left standing.
  await api.analysis({ rule: "option-explicit-missing", severity: "default" }).catch(() => {});

  /* ---- the catalog over the door -------------------------------------------------------------- */

  const catalog = await api.analysis();
  check("the catalog reaches the door, from the bundled analyzer",
    (catalog.rules ?? []).length >= 100, `${(catalog.rules ?? []).length} rule(s)`);
  check("and it names the settings file the choices persist in",
    String(catalog.settingsPath ?? "").toLowerCase().endsWith("settings.json"),
    catalog.settingsPath);

  /* ---- an override moves the pane -------------------------------------------------------------- */

  // No Option Explicit, deliberately: the one finding is the style rule the owner named. ONE,
  // which is why `n` is read - the analyzer's 8.3.0 dead-code rules report a variable that is
  // only assigned, and a second finding here means the pane never empties when the rule under
  // test is turned off, which is what two checks below are about (2026-09-17).
  await api.writeModule(NAME, [
    "Public Sub Go()", "    Dim n As Long", "    n = 1", "    Debug.Print n", "End Sub",
  ].join(CRLF), project.projectId);
  const before = await problemsFor(NAME,
    (rows) => rows.some((one) => one.code === "option-explicit-missing"));
  check("the style finding reaches the pane", before.arrived, codes(before.rows));

  const turnedOff = await api.analysis({ rule: "option-explicit-missing", severity: "off" });
  check("turning it off answers in words",
    /off everywhere on this machine/.test(String(turnedOff.detail)), turnedOff.detail);
  check("and the reply's catalog row carries the standing override",
    turnedOff.rules.find((one) => one.code === "option-explicit-missing")?.override === "off");

  const after = await problemsFor(NAME, (rows) => rows.length === 0);
  check("the pane empties without the module being touched", after.arrived, codes(after.rows));

  check("the settings file in user space carries the choice",
    settingsText().includes('"option-explicit-missing": "off"'),
    settingsFile());

  /* ---- the lightbulb's machine-wide entry ------------------------------------------------------ */

  // A second module still showing the finding needs the rule back on first.
  const restored = await api.analysis({ rule: "option-explicit-missing", severity: "default" });
  check("clearing answers in words",
    /back to its default/.test(String(restored.detail)), restored.detail);
  const back = await problemsFor(NAME,
    (rows) => rows.some((one) => one.code === "option-explicit-missing"));
  check("and the finding comes back - nothing was suppressed in the code", back.arrived,
    codes(back.rows));

  await api.pane("open", { module: NAME, project: project.projectId });
  await wait(800);
  // AT (1,1), where the module-scoped finding anchors. The first run aimed at column 8 and the
  // marker's zero-width span at column 1 did not touch the word there, so the whole provider
  // answered nothing and the check measured the probe's aim rather than the product.
  const fixes = await api.act("quickFixes", { line: 1, column: 1 });
  const titles = (fixes.data ?? []).map((one) => one.title);
  check("the lightbulb offers the machine-wide switch beside the inline one",
    titles.some((title) => /Turn off '.*option-explicit-missing.*' on this machine/.test(title)),
    titles.join(" | ").slice(0, 140));

  /* ---- illegal moves are refused in words ------------------------------------------------------ */

  const illegal = await api.analysis({ rule: "undeclared-variable", severity: "off" });
  check("an error rule cannot be turned off, and the refusal names the legal move",
    /cannot be 'off'/.test(String(illegal.detail)) && /warning/.test(String(illegal.detail)),
    illegal.detail);

  const unknown = await api.analysis({ rule: "no-such-rule", severity: "off" });
  check("an unknown rule is refused by name",
    /is not an analyzer rule/.test(String(unknown.detail)), unknown.detail);

  /* ---- the inline writer, the problems menu's mechanism ---------------------------------------- */

  const suppressed = await api.analysis({
    module: NAME, line: 1, code: "option-explicit-missing", project: project.projectId,
  });
  check("the inline writer answers in words", /suppressed option-explicit-missing/.test(String(suppressed.detail)),
    suppressed.detail);

  const text = (await api.readModule(NAME, project.projectId)).text ?? "";
  check("the directive is the FILE one, because the rule is module-scoped",
    text.startsWith("' @xlide-analysis-disable-file option-explicit-missing"),
    JSON.stringify(text.split(/\r?\n/)[0]));

  const gone = await problemsFor(NAME, (rows) => rows.length === 0);
  check("and the pane empties from the comment alone", gone.arrived, codes(gone.rows));

  /* ---- a fix writes what it says, against the text the page holds ------------------------------ */

  // The insertion is the page's edit; the recase that follows it is the HOST's answer, computed
  // from the shadow the page's change messages rebuild. When the recase overtook the change
  // carrying the insertion, the host answered from the previous text and `Option Explicit` was
  // written as `Option Explicit()`, which does not compile - on the reporter's module the
  // procedure header it sat above was eaten with it (xlide_vbide#25 and #27, lessons.md 83).
  // The caret goes on the finding's line first, because the recase this raced is the one that
  // fires as the caret leaves a line.
  //
  // THE FIRST LINE MUST BE LONGER THAN `Option Explicit`, and a header when it is cut to that
  // length. The stale answer is the new line 1's span read out of the OLD text, so with a first
  // line of 15 characters or fewer there is nothing to cut and the bug cannot appear: written
  // as `Public Sub Go()` this section passed against the very build it was written to catch.
  // `Public Sub Recalculate()` cut to 15 is `Public Sub Reca`, a bare header, which is what the
  // header completion answers with `()`.
  await api.writeModule(NAME, [
    "Public Sub Recalculate()", "    Dim n As Long", "    n = 1", "    Debug.Print n", "End Sub",
  ].join(CRLF), project.projectId);
  const needing = await problemsFor(NAME,
    (rows) => rows.some((one) => one.code === "option-explicit-missing"));
  check("the module needs Option Explicit again", needing.arrived, codes(needing.rows));

  await api.pane("open", { module: NAME, project: project.projectId });
  await api.caret(1, { module: NAME, column: 1, project: project.projectId });
  const added = await api.act("problemFixes", {
    module: NAME, project: project.projectId, line: 1, column: 1, title: "Add Option Explicit",
  });
  check("the Add Option Explicit fix runs from the finding", added.did === true, added.detail);

  // THE WHOLE TEXT, not the first line: the race has written both `Option Explicit()` and a
  // first line with the procedure header underneath it eaten, and one equality catches either.
  //
  // AND A BLANK LINE UNDER THE STATEMENT, which is how a declarations section reads: the fix
  // used to insert the statement and one line ending, landing it directly on the procedure
  // header (xlide_vscode#75, fixed in the analyzer's 8.2.1 and carried here by the engine this
  // repository packages). A module whose first line is already blank keeps the one it has.
  const expected = [
    "Option Explicit", "", "Public Sub Recalculate()", "    Dim n As Long", "    n = 1",
    "    Debug.Print n", "End Sub",
  ].join(CRLF);
  const written = await hostTextWhen(NAME, (one) => /Option Explicit/i.test(one));
  check("and the host holds exactly Option Explicit above the code it was inserted over",
    written.trimEnd() === expected, JSON.stringify(written.slice(0, 160)));

  /* ---- an information rule is DRAWN as information ------------------------------------------- */

  // The pane and the editor read the same finding by different paths, and for a long time they
  // disagreed about one word. The analyzer calls its third severity `information`; the page's
  // marker map knew only `info` and fell back to ERROR, so every information finding was a red
  // squiggle on code that is perfectly valid - `event-handler-module-scope` since it arrived, and
  // then all four dead-code rules from 8.3.0, which put an error on every unused variable in a
  // project (2026-09-19). The pane was right only by luck: its grouping has a default arm.
  //
  // So this asks the EDITOR, through the same getModelMarkers call that draws the squiggle.
  await api.writeModule(NAME, [
    "Option Explicit", "", "Public Sub Dead()", "    Dim neverUsed As Long", "End Sub",
  ].join(CRLF), project.projectId);

  const informational = await problemsFor(NAME,
    (rows) => rows.some((one) => one.code === "unused-variable"));
  check("an unused local is reported, and the host calls it information",
    informational.rows.some((one) => one.code === "unused-variable" && one.severity === "information"),
    codes(informational.rows));

  await api.pane("open", { module: NAME, project: project.projectId });
  let drawn = null;
  const drawnBy = Date.now() + 15000;
  while (Date.now() < drawnBy) {
    const at = await api.revealing({ line: 4, column: 12 });
    drawn = (at?.squiggles ?? []).find((one) => one.code === "unused-variable") ?? null;
    if (drawn) { break; }
    await wait(300);
  }
  check("and the EDITOR draws it as information, not as an error",
    drawn?.severity === "info", drawn ? `drawn as ${drawn.severity}` : "no squiggle on the line");

  // AND IT IS FADED, which is the difference between forty findings reading as forty mistakes
  // and forty lines reading as doing nothing. The analyzer tags its dead-code rules
  // `unnecessary`, the engine attaches that per finding, the shim carries it on the marker and
  // monaco fades the range from its own editorUnnecessaryCode.opacity. Asked of the RENDERED
  // line, because every one of those four links has to hold for the developer to see anything.
  const faded = await api.ask(`JSON.stringify((() => {
    const ranges = [...document.querySelectorAll('.monaco-editor .squiggly-inline-unnecessary')];
    const first = ranges[0] ?? null;
    return {
      names: ranges.map((one) => (one.textContent ?? '').trim()),
      opacity: first ? getComputedStyle(first).opacity : null,
    };
  })())`);
  const fade = typeof faded === "string" ? JSON.parse(faded) : faded;
  check("and the range is faded, not merely marked",
    (fade?.names ?? []).some((one) => /neverUsed/i.test(one)) && Number(fade?.opacity) < 1,
    `${JSON.stringify(fade?.names ?? [])} at opacity ${fade?.opacity}`);

  // The api says the same thing the surface draws, so an agent listing findings can tell dead
  // code from a mistake without a table of rule names of its own.
  const tagged = (await api.problems(NAME)).findings ?? [];
  check("and the problems route carries the tag the surface drew",
    tagged.some((one) => one.code === "unused-variable" && one.tag === "unnecessary"),
    JSON.stringify(tagged.map((one) => `${one.code}:${one.tag ?? "-"}`)));
} finally {
  await api.analysis({ rule: "option-explicit-missing", severity: "default" }).catch(() => {});
  await api.command("reset").catch(() => {});
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => {});
}

process.exit(done());
