/*
 * Live Excel regression suite for issue #614:
 *   "Inconsistent and incorrect quantity of references (CodeLens)?"
 *
 * Verifies against the built add-in in a real Excel host:
 *   1. Contributor's exact scenario: GiveMeTwo (returns 2) alone shows "no references"
 *      (non-clickable); adding Calculate = GiveMeTwo() updates GiveMeTwo to "1 reference"
 *      and shows "no references" on Calculate.
 *   2. Clicking "1 reference" above GiveMeTwo opens #references-card with heading
 *      "1 reference to GiveMeTwo..." and exactly 1 row (the Calculate call site),
 *      excluding both the declaration and the self return-slot write `GiveMeTwo = 2`.
 *   3. Recursive function Fact shows "1 reference" and opens 1 row (RHS recursive call).
 *   4. Object-returning Function (`Set GetObj = d`) and Property Get (`Label = m_label`)
 *      exclude their internal return-slot writes.
 *   5. Explicit Find All References (Shift+F12) still includes declaration and return writes.
 *   6. F2 Rename on GiveMeTwo still renames declaration, return-slot write, and call site.
 */

import { open, reporter, scratchModule, waitFor } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter();
const project = await api.project();

const stamp = process.pid % 100000;
const modName = `Issue614Mod${stamp}`;
const clsName = `Issue614Cls${stamp}`;
const GIVE_ME_TWO = `GiveMeTwo${stamp}`;
const CALCULATE = `Calculate${stamp}`;
const FACT = `Fact${stamp}`;
const GET_OBJ = `GetObj${stamp}`;
const RENAMED = `GiveMeThree${stamp}`;

const MODULE_STEP1 = [
  "Option Explicit", // 1
  "", // 2
  `Public Function ${GIVE_ME_TWO}() As Long`, // 3
  `    ${GIVE_ME_TWO} = 2`, // 4
  "End Function", // 5
].join("\r\n");

const MODULE_STEP2 = [
  "Option Explicit", // 1
  "", // 2
  `Public Function ${GIVE_ME_TWO}() As Long`, // 3
  `    ${GIVE_ME_TWO} = 2`, // 4
  "End Function", // 5
  "", // 6
  `Public Function ${CALCULATE}() As Long`, // 7
  `    ${CALCULATE} = ${GIVE_ME_TWO}()`, // 8
  "End Function", // 9
  "", // 10
  `Public Function ${FACT}(ByVal n As Long) As Long`, // 11
  "    If n <= 1 Then", // 12
  `        ${FACT} = 1`, // 13
  "    Else", // 14
  `        ${FACT} = n * ${FACT}(n - 1)`, // 15
  "    End If", // 16
  "End Function", // 17
  "", // 18
  `Public Function ${GET_OBJ}() As Object`, // 19
  "    Dim d As Object", // 20
  `    Set ${GET_OBJ} = d`, // 21
  "End Function", // 22
].join("\r\n");

const CLASS_SOURCE = [
  "Option Explicit", // 1
  "Private m_label As String", // 2
  "", // 3
  "Public Property Get Label() As String", // 4
  "    Label = m_label", // 5
  "End Property", // 6
].join("\r\n");

const lensesNow = async () => (await api.ui()).lenses;
const titleOf = (lenses, line) =>
  lenses.planned.find((lens) => lens.line === line && lens.kind === "references")?.title ?? null;
const drawnAt = (lenses, line) => lenses.drawn.find((row) => row.line === line)?.titles ?? [];

const settled = (what, predicate = () => true) =>
  waitFor(
    what,
    async () => {
      const lenses = await lensesNow();
      return lenses.planned.length > 0 &&
        lenses.planned.every((lens) => lens.title !== null) &&
        predicate(lenses)
        ? lenses
        : null;
    },
    { budgetMs: 20000, pollMs: 250 },
  );

const readReferencesModal = async () => {
  const raw = await api.ask(`JSON.stringify({
    open: Boolean(document.querySelector("#references-card")),
    heading: document.querySelector("#references-title")?.textContent ?? "",
    rows: [...document.querySelectorAll("#references-body .references-row")].map((row) => ({
      module: row.dataset.module,
      line: Number(row.dataset.line),
      text: row.textContent?.trim() ?? "",
    })),
  })`);
  return typeof raw === "string" ? JSON.parse(raw) : raw;
};

const switchWas = (await api.settings()).codeLens;
const mod = scratchModule(api, project.projectId, modName);
const cls = scratchModule(api, project.projectId, clsName);

try {
  console.log("issue #614 CodeLens references live verification\n");
  await api.settings({ codeLens: true });

  await api.component("add", { kind: "module", name: modName, project: project.projectId });
  await api.writeModule(modName, MODULE_STEP1, project.projectId);
  await api.pane("open", { module: modName, project: project.projectId });

  // 1. Single unused function with return-slot assignment: "no references" and non-clickable.
  const step1 = await settled(
    "GiveMeTwo alone to resolve to no references",
    (now) => titleOf(now, 3) === "no references" && drawnAt(now, 3).includes("no references"),
  );
  check(
    "GiveMeTwo alone shows 'no references' (self return write excluded)",
    titleOf(step1, 3) === "no references",
    String(titleOf(step1, 3)),
  );
  const pressZero = await api.act("lens", { line: 3, title: "no references" });
  check("GiveMeTwo 'no references' lens is non-clickable", pressZero.did === false, pressZero.detail);
  const zeroModal = await readReferencesModal();
  check("clicking 'no references' opens no references dialog", zeroModal.open === false);

  // Check DOM element is <span> (no <a>, no misleading tooltip).
  const zeroDom = await api.ask(`JSON.stringify((() => {
    const dec = [...document.querySelectorAll(".codelens-decoration")].find((d) => (d.textContent || "").includes("no references"));
    return {
      hasAnchor: Boolean(dec?.querySelector("a")),
      spanText: dec?.querySelector("span")?.textContent ?? "",
      spanTitle: dec?.querySelector("span")?.getAttribute("title"),
    };
  })())`);
  const parsedZeroDom = typeof zeroDom === "string" ? JSON.parse(zeroDom) : zeroDom;
  check(
    "'no references' renders as a plain <span> without anchor or action tooltip",
    parsedZeroDom.hasAnchor === false &&
      parsedZeroDom.spanText === "no references" &&
      parsedZeroDom.spanTitle === null,
    JSON.stringify(parsedZeroDom),
  );

  // 2. Add Calculate = GiveMeTwo(), recursive Fact, and Set GetObj = d.
  await api.writeModule(modName, MODULE_STEP2, project.projectId);
  const step2 = await settled(
    "step 2 lenses to settle",
    (now) =>
      titleOf(now, 3) === "1 reference" &&
      titleOf(now, 7) === "no references" &&
      titleOf(now, 11) === "1 reference" &&
      titleOf(now, 19) === "no references",
  );
  check("GiveMeTwo updates to '1 reference' once called by Calculate", titleOf(step2, 3) === "1 reference", String(titleOf(step2, 3)));
  check("Calculate shows 'no references' despite Calculate = GiveMeTwo()", titleOf(step2, 7) === "no references", String(titleOf(step2, 7)));
  check("Recursive Fact shows '1 reference' (RHS recursive read only)", titleOf(step2, 11) === "1 reference", String(titleOf(step2, 11)));
  check("Object-returning GetObj shows 'no references' despite Set GetObj = d", titleOf(step2, 19) === "no references", String(titleOf(step2, 19)));

  // 3. Click "1 reference" on GiveMeTwo -> modal heading and row count match 1:1.
  const pressedOne = await api.act("lens", { line: 3, title: "1 reference" });
  check("GiveMeTwo '1 reference' lens is clickable", pressedOne.did === true, pressedOne.detail);
  const modalGiveMeTwo = await waitFor(
    "GiveMeTwo references modal to open",
    async () => {
      const m = await readReferencesModal();
      return m.open ? m : null;
    },
    { budgetMs: 8000, pollMs: 150 },
  );
  check(
    "GiveMeTwo modal shows '1 reference to ...' and only the Calculate call on line 8",
    modalGiveMeTwo.heading === `1 reference to ${GIVE_ME_TWO}` &&
      modalGiveMeTwo.rows.length === 1 &&
      modalGiveMeTwo.rows[0].module === modName &&
      modalGiveMeTwo.rows[0].line === 8,
    JSON.stringify(modalGiveMeTwo),
  );
  await api.act("closeDialogs");

  // 4. Click "1 reference" on Fact -> modal shows only the recursive call on line 15.
  const pressedFact = await api.act("lens", { line: 11, title: "1 reference" });
  check("Fact '1 reference' lens is clickable", pressedFact.did === true, pressedFact.detail);
  const modalFact = await waitFor(
    "Fact references modal to open",
    async () => {
      const m = await readReferencesModal();
      return m.open ? m : null;
    },
    { budgetMs: 8000, pollMs: 150 },
  );
  check(
    "Fact modal shows '1 reference to ...' and only the recursive call on line 15",
    modalFact.heading === `1 reference to ${FACT}` &&
      modalFact.rows.length === 1 &&
      modalFact.rows[0].module === modName &&
      modalFact.rows[0].line === 15,
    JSON.stringify(modalFact),
  );
  await api.act("closeDialogs");

  // 5. Explicit Find All References (Shift+F12) still includes declaration + return write + call.
  const shiftF12 = (await api.act("references", { word: GIVE_ME_TWO })).data ?? [];
  check(
    "Shift+F12 on GiveMeTwo still lists declaration (line 3), return write (line 4), and call (line 8)",
    JSON.stringify(shiftF12.map((r) => r.line)) === JSON.stringify([3, 4, 8]),
    JSON.stringify(shiftF12.map((r) => `${r.module}:${r.line}:${r.kind ?? ""}`)),
  );

  // 6. Property Get in a class module excludes Label = m_label.
  await api.component("add", { kind: "class", name: clsName, project: project.projectId });
  await api.writeModule(clsName, CLASS_SOURCE, project.projectId);
  await api.pane("open", { module: clsName, project: project.projectId });
  const clsLenses = await settled(
    "Property Get Label lens to settle",
    (now) => titleOf(now, 4) === "no references",
  );
  check(
    "Unused Property Get Label shows 'no references' despite Label = m_label",
    titleOf(clsLenses, 4) === "no references",
    String(titleOf(clsLenses, 4)),
  );

  // 7. F2 Rename on GiveMeTwo still updates declaration, return-slot write, and call site.
  await api.pane("open", { module: modName, project: project.projectId });
  const renameResult = await api.act("rename", { word: GIVE_ME_TWO, newName: RENAMED });
  check("Rename GiveMeTwo succeeds", renameResult.did === true, renameResult.detail);
  const afterRename = await waitFor(
    "GiveMeTwo rename to land in module source",
    async () => {
      const text = (await api.readModule(modName, project.projectId)).text ?? "";
      return text.includes(`Public Function ${RENAMED}()`) ? text : null;
    },
    { budgetMs: 10000, pollMs: 250 },
  );
  check(
    "Rename updated declaration, return-slot assignment, and Calculate call site",
    afterRename.includes(`Public Function ${RENAMED}() As Long`) &&
      afterRename.includes(`${RENAMED} = 2`) &&
      afterRename.includes(`${CALCULATE} = ${RENAMED}()`) &&
      !afterRename.includes(GIVE_ME_TWO),
    afterRename,
  );
} finally {
  await api.act("closeDialogs").catch(() => {});
  await api.settings({ codeLens: switchWas }).catch(() => {});
  await cls.dispose();
  await mod.dispose();
}

process.exit(done());
