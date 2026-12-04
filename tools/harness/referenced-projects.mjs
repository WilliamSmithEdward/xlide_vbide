/*
 * A project that references ANOTHER VBA PROJECT is told what that project offers (#207).
 *
 * A workbook that references an .xlam, a Word document and its template: the Public names of
 * the referenced project's standard modules compile in the referencing one, and they are in no
 * type library. Every one of them was reported `Variable not defined`. engine/test's
 * referenced-projects.mjs holds the rule; what only a real host can answer is whether the VBE's
 * own reference is read as a project, pointed at the right open file, and followed when that
 * file's code changes while the referencing module is left alone.
 *
 * The suite makes its own library: a new workbook saved beside the temp files, its project
 * named LibProject, referenced from the fixture. It removes the reference, closes the library
 * without saving and deletes the file when it is done.
 *
 * Run against the debug fixture:
 *   node tools\harness\referenced-projects.mjs
 */

import { rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { open, reporter, waitFor } from "./xlide-api.mjs";

const api = await open();
const project = await api.project();
const { check, done } = reporter();
const CRLF = "\r\n";
const TAG = process.pid % 10000;
const NAME = `UsesLib${TAG}`;
const LIB_FILE = `XlideLib${TAG}.xlsm`;
const LIB_PATH = join(tmpdir(), LIB_FILE);
const USER_BOOK = project.projectId;

const say = async (line) => {
  const answer = await api.immediate(line);
  if (answer.failed) { throw new Error(`${line}: ${answer.text}`); }
  return answer;
};

const LIBRARY = [
  "Option Explicit",
  "Public CURRENT_BOOK_ID As Long",
  "",
  "Public Function LibTwice(ByVal n As Long) As Long",
  "    LibTwice = n * 2",
  "End Function",
];
const LATER = ["", "Public Function LibLater() As Long", "    LibLater = 4", "End Function"];

const USES = [
  "Option Explicit",                                        // 1
  "",                                                       // 2
  "Public Sub SetBook()",                                   // 3
  "    CURRENT_BOOK_ID = 1",                                // 4
  "    Debug.Print LibTwice(CURRENT_BOOK_ID)",              // 5
  "    Debug.Print LibProject.LibGlobals.CURRENT_BOOK_ID",  // 6
  "    Debug.Print LibLater()",                             // 7
  "End Sub",                                                // 8
];

const errorsOf = async () => ((await api.problems()).findings ?? [])
  .filter((one) => (one.module ?? "") === NAME && one.severity === "error");
const said = (findings) => findings.map((one) => `line ${one.line} ${one.code}`).join(" | ") || "(no errors)";

/** Waits until the using module's errors are exactly on these lines, and answers what stood. */
async function errorsOn(lines) {
  const wanted = JSON.stringify(lines);
  let last = [];
  await waitFor(`errors on ${wanted}`, async () => {
    last = await errorsOf();
    return JSON.stringify(last.map((one) => one.line).sort((a, b) => a - b)) === wanted;
  }, { budgetMs: 20000 }).catch(() => null);
  return last;
}

let library = null;
let referenced = false;

try {
  await say(`Workbooks.Add.SaveAs "${LIB_PATH}", 52`);
  await say(`Workbooks("${LIB_FILE}").VBProject.Name = "LibProject"`);
  library = await waitFor("the library to be an open project", async () =>
    ((await api.projects()).projects ?? []).find((one) => (one.project ?? "").toLowerCase() === LIB_FILE.toLowerCase()));

  await api.component("add", { kind: "module", name: "LibGlobals", project: library.projectId });
  await api.writeModule("LibGlobals", LIBRARY.join(CRLF), library.projectId);

  await say(`Workbooks("${USER_BOOK}").VBProject.References.AddFromFile "${LIB_PATH}"`);
  referenced = true;

  await api.component("add", { kind: "module", name: NAME, project: project.projectId });
  await api.writeModule(NAME, USES.join(CRLF), project.projectId);
  await api.caret(4, { module: NAME, project: project.projectId, column: 5 });

  /* ---- the reference, as the host reads it ---------------------------------------------------- */

  const row = ((await api.project(project.projectId)).references ?? []).find((one) => one.name === "LibProject");
  check("the reference is read as a project, with the file it points at",
    row?.project === true && (row?.path ?? "").toLowerCase() === LIB_PATH.toLowerCase(), JSON.stringify(row));

  /* ---- what the referencing project is told --------------------------------------------------- */

  const first = await errorsOn([7]);
  check("the library's Public variable and function are defined, bare and qualified",
    !first.some((one) => one.line >= 4 && one.line <= 6), said(first));
  check("and a name the library does not have is still not defined",
    first.some((one) => one.line === 7 && one.code === "undeclared-variable"), said(first));

  /* ---- the library changes, the referencing module does not ----------------------------------- */

  await api.writeModule("LibGlobals", [...LIBRARY, ...LATER].join(CRLF), library.projectId);
  const gained = await errorsOn([]);
  check("the library gains the function, and the error clears with the using module untouched",
    gained.length === 0, said(gained));

  await api.caret(4, { module: NAME, project: project.projectId, column: 5 });
  const compiled = await api.compile({ waitMs: 8000 });
  check("and the VBE compiles the same text", compiled.compiled === true, JSON.stringify(compiled.errors ?? compiled).slice(0, 200));

  await api.writeModule("LibGlobals", LIBRARY.join(CRLF), library.projectId);
  const lost = await errorsOn([7]);
  check("the library loses it again, and the error is back",
    lost.some((one) => one.line === 7), said(lost));
} finally {
  await api.pane("close", { module: NAME, project: project.projectId, answer: "discard" }).catch(() => { });
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => { });
  if (referenced) {
    await api.immediate(`Workbooks("${USER_BOOK}").VBProject.References.Remove Workbooks("${USER_BOOK}").VBProject.References("LibProject")`).catch(() => { });
  }

  if (library) {
    await api.file("close", { project: library.project, saveChanges: 0 }).catch(() => { });
  }

  await rm(LIB_PATH, { force: true }).catch(() => { });
}

done();
