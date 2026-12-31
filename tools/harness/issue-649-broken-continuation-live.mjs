/*
 * Live 64-bit Excel end-to-end regression suite for issue #649:
 *   "String concatenation without line continuation does not raise an error"
 *   (upstream analyzer xlide_vscode v14.1.8 / #1949)
 *
 * Runs against a real Excel host with the built XLIDE add-in and real analyzer engine (zero
 * SendKeys or foreground-focus dependencies). Verifies:
 *   1. Exact reporter module-level repro (`Const str As String = "text 1 "` / `    "text 2 "`)
 *      surfaces a live error finding on line 3 (`malformed-statement`) in both `api.problems()`
 *      and Monaco's editor markers.
 *   2. Exact in-procedure repro, line continuation missing `&` (`"text 1 " _` / `"text 2 "`), and
 *      bare leading `& "dangling"` all surface live error findings in Problems.
 *   3. Fixing to valid `"text 1 " & _` / `"text 2 "` plus valid line numbers (`10`, `If True Then 10`)
 *      retires all error diagnostics to 0 and compiles/executes cleanly in Immediate
 *      (`GetJoined649()` returns `"text 1 text 2 "`).
 *   4. Full Monaco / VBE CodeModule / analyzer engine parity (`api.parityAll().agreed === true`).
 */

import { open, reporter, scratchModule, wait } from "./xlide-api.mjs";

const api = await open({});
const project = await api.project();
const projectId = project.projectId;
const { check, done } = reporter();

async function waitFor(what, predicate, { budgetMs = 20000, pollMs = 150 } = {}) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const answer = await predicate();
    if (answer) {
      return answer;
    }
    await wait(pollMs);
  }
  throw new Error(`timed out waiting for ${what}`);
}

const getProblems = async (modName) => (await api.problems(modName)).findings ?? [];

const readErrorSquigglesAt = async (line, column) => {
  const at = await api.revealing({ line, column });
  return (at?.squiggles ?? []).filter((s) => s.severity === "error");
};

const modName = `BrokenCont649_${process.pid}`;
const scratch = scratchModule(api, projectId, modName);

console.log(`issue #649 live Excel broken string continuation check (${modName})\n`);

try {
  await api.component("add", { kind: "module", name: modName, project: projectId });
  await api.pane("open", { module: modName, project: projectId });
  await waitFor(`${modName} shown`, async () => {
    const st = await api.state();
    return st.shownModule?.toLowerCase() === modName.toLowerCase() ? st : null;
  });

  // 1. Exact reporter repro at module level: `Const str As String = "text 1 "` / `    "text 2 "`
  const brokenModuleLevel = [
    "Option Explicit",
    'Const str As String = "text 1 "',
    '    "text 2 "',
    "",
  ].join("\r\n");

  await api.writeModule(modName, brokenModuleLevel, projectId);
  const modErrors = await waitFor("module-level broken continuation error in Problems", async () => {
    const rows = await getProblems(modName);
    const hit = rows.find((r) => r.severity === "error" && r.line === 3 && r.code === "malformed-statement");
    return hit ? rows : null;
  });
  const modSquiggles = await waitFor("Monaco error squiggle on line 3", async () => {
    const s = await readErrorSquigglesAt(3, 6);
    return s.some((one) => one.code === "malformed-statement") ? s : null;
  });
  check(
    'exact reporter module-level repro (`Const str = "text 1 "` / `"text 2 "`) raises error on line 3 in Problems and editor squiggles',
    modErrors.some((r) => r.severity === "error" && r.line === 3 && r.code === "malformed-statement")
      && modSquiggles.some((s) => s.severity === "error" && s.code === "malformed-statement" && /text 2/.test(s.message)),
    JSON.stringify({ modErrors, modSquiggles }),
  );

  // 2. In-procedure repro, missing-`&` continuation (`"text 1 " _` / `"text 2 "`), and bare leading `&`.
  const brokenInProc = [
    "Option Explicit",
    "Public Sub Demo649()",
    '    Const a As String = "text 1 "',
    '        "text 2 "',
    '    Const b As String = "part 1 " _',
    '        "part 2 "',
    '    & "dangling"',
    "    Debug.Print a & b",
    "End Sub",
    "",
  ].join("\r\n");

  await api.writeModule(modName, brokenInProc, projectId);
  const procErrors = await waitFor("in-procedure broken continuation errors in Problems", async () => {
    const rows = (await getProblems(modName)).filter((r) => r.severity === "error");
    const lines = new Set(rows.map((r) => r.line));
    return lines.has(4) && (lines.has(5) || lines.has(6)) && lines.has(7) ? rows : null;
  });
  check(
    'in-procedure bare string (line 4), missing-& continuation (lines 5-6), and leading `&` (line 7) all raise live Problems errors',
    procErrors.some((r) => r.line === 4)
      && procErrors.some((r) => r.line === 5 || r.line === 6)
      && procErrors.some((r) => r.line === 7),
    JSON.stringify(procErrors.map((r) => ({ line: r.line, code: r.code, message: r.message }))),
  );

  // 3. Valid `& _` continuation + valid line numbers: zero errors AND compiles/runs in Immediate.
  const validSource = [
    "Option Explicit",
    'Private Const Joined649 As String = "text 1 " & _',
    '    "text 2 "',
    "",
    "Public Function GetJoined649() As String",
    "    Dim outVal As String",
    "    If True Then 10",
    "10  outVal = Joined649",
    "    GetJoined649 = outVal",
    "End Function",
    "",
  ].join("\r\n");

  await api.writeModule(modName, validSource, projectId);
  const cleanAfterFix = await waitFor("zero error diagnostics after fixing to & _", async () => {
    const rows = (await getProblems(modName)).filter((r) => r.severity === "error");
    const sq2 = await readErrorSquigglesAt(2, 10);
    const sq3 = await readErrorSquigglesAt(3, 6);
    return rows.length === 0 && sq2.length === 0 && sq3.length === 0 ? { rows, sq2, sq3 } : null;
  });
  check(
    'valid `"text 1 " & _` continuation and line number (`10`, `If True Then 10`) retire all error diagnostics to 0',
    cleanAfterFix.rows.length === 0 && cleanAfterFix.sq2.length === 0 && cleanAfterFix.sq3.length === 0,
    JSON.stringify(cleanAfterFix),
  );

  const evalRes = await api.immediate(`? ${modName}.GetJoined649()`);
  check(
    'fixed module compiles and evaluates GetJoined649() = "text 1 text 2 " in live Excel Immediate',
    evalRes.ran === true && evalRes.failed === false && String(evalRes.text ?? "").includes("text 1 text 2 "),
    JSON.stringify(evalRes),
  );

  // 4. Full Monaco / VBE CodeModule / analyzer engine parity.
  const parity = await api.parityAll();
  check(
    "full surface / VBE / engine parity holds across all open panes",
    parity.agreed === true,
    JSON.stringify(parity),
  );
} finally {
  await scratch.dispose().catch(() => {});
  await api.pane("close", { module: modName, project: projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name: modName, project: projectId }).catch(() => {});
}

process.exit(done());
