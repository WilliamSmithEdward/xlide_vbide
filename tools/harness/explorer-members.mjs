/*
 * The explorer's members of an unfolded module (#92): Enums and Types listed beside the
 * procedures, the three orders the header's Sort picks, and a property's Get, Let and Set kept
 * together under every one. Read off the drawn tree, the way a developer reads it.
 *
 *   node tools\harness\explorer-members.mjs
 */

import { open, reporter, wait } from "./xlide-api.mjs";

const api = await open({});
const project = await api.project();
const { check, done } = reporter();
const NAME = `MembersWitness${process.pid % 10000}`;
const CRLF = "\r\n";

const rows = async () => await api.ask(`[...document.querySelectorAll('.tree-proc')]
  .filter((row) => row.dataset.procModule === ${JSON.stringify(NAME)})
  .map((row) => \`\${row.querySelector('.tree-proc-kind')?.textContent?.trim() ?? ''} \${row.querySelector('.tree-proc-name')?.textContent?.trim() ?? ''}\`.trim())`) ?? [];

async function sortBy(sort) {
  const asked = await api.act("explorerSort", { sort });
  const deadline = Date.now() + 5000;
  while (Date.now() < deadline && (await api.ui()).explorer?.sort !== sort) { await wait(150); }
  await wait(400);
  return asked;
}

console.log("the explorer's module members, read off the tree\n");
const before = (await api.ui()).explorer?.sort ?? "code";

try {
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name: NAME, project: project.projectId });
  await api.writeModule(NAME, [
    "Option Explicit", "",
    "Private mTotal As Long", "",
    "Public Property Let Total(ByVal value As Long)", "    mTotal = value", "End Property", "",
    "Public Enum Colour", "    Red", "    Green", "End Enum", "",
    "Public Sub run()", "End Sub", "",
    "Private Type Point", "    X As Double", "    Y As Double", "End Type", "",
    "Public Function Area() As Double", "End Function", "",
    "Public Property Get Total() As Long", "    Total = mTotal", "End Property", "",
    "Public Sub Apply()", "End Sub",
  ].join(CRLF), project.projectId);
  await wait(1200);
  await api.pane("open", { module: NAME, project: project.projectId });
  await wait(800);
  // A TOGGLE, and opening the pane may already have unfolded it: the tree follows the editor.
  await wait(800);
  if ((await api.ui()).explorer?.unfolded?.module !== NAME) {
    await api.act("unfoldModule", { module: NAME });
  }

  await sortBy("code");
  let drawn = await rows();
  for (let tries = 0; drawn.length < 7 && tries < 20; tries += 1) { await wait(250); drawn = await rows(); }
  check("as in code: Enums and Types are listed, a property's legs together where the first stood",
    JSON.stringify(drawn) === JSON.stringify([
      "Get Total", "Let Total", "Enum Colour", "Sub run", "Type Point", "Function Area", "Sub Apply"]),
    JSON.stringify(drawn));

  await sortBy("name");
  drawn = await rows();
  check("by name is alphabetical",
    JSON.stringify(drawn) === JSON.stringify([
      "Sub Apply", "Function Area", "Enum Colour", "Type Point", "Sub run", "Get Total", "Let Total"]),
    JSON.stringify(drawn));

  await sortBy("kind");
  drawn = await rows();
  check("by kind: Enums, Types, Subs, Functions, Properties",
    JSON.stringify(drawn) === JSON.stringify([
      "Enum Colour", "Type Point", "Sub Apply", "Sub run", "Function Area", "Get Total", "Let Total"]),
    JSON.stringify(drawn));

  await sortBy("visibility");
  drawn = await rows();
  check("by visibility: Public members before Private members",
    JSON.stringify(drawn) === JSON.stringify([
      "Enum Colour", "Sub Apply", "Sub run", "Function Area", "Get Total", "Let Total", "Type Point"]),
    JSON.stringify(drawn));

  await sortBy("kind");
  const settings = await api.settings();
  check("the order is a setting the host holds", settings.explorerSort === "kind", JSON.stringify(settings.explorerSort));

  const glyphs = await api.ask(`[...document.querySelectorAll('.tree-proc')]
    .filter((row) => row.dataset.procModule === ${JSON.stringify(NAME)})
    .map((row) => [...(row.querySelector('.codicon')?.classList ?? [])].find((c) => c.startsWith('codicon-')))`);
  check("each kind wears its own glyph",
    JSON.stringify(glyphs) === JSON.stringify([
      "codicon-symbol-enum", "codicon-symbol-structure", "codicon-symbol-method", "codicon-symbol-method",
      "codicon-symbol-method", "codicon-symbol-property", "codicon-symbol-property"]),
    JSON.stringify(glyphs));

  const locks = await api.ask(`[...document.querySelectorAll('.tree-proc')]
    .filter((row) => row.dataset.procModule === ${JSON.stringify(NAME)})
    .map((row) => [...(row.querySelector('.member-vis-lock')?.classList ?? [])].find((c) => c.startsWith('member-vis-') && c !== 'member-vis-lock'))`);
  check("each member wears its color-coded visibility padlock",
    JSON.stringify(locks) === JSON.stringify([
      "member-vis-public", "member-vis-private", "member-vis-public", "member-vis-public",
      "member-vis-public", "member-vis-public", "member-vis-public"]),
    JSON.stringify(locks));

  // ---- the caret's mark moves; the rows stay -----------------------------------------------
  // A caret that crosses into another procedure moves one mark. It used to redraw every row of
  // the tree, which in a module of thousands of procedures stalled each such move. The rows are
  // stamped, the caret is walked through three procedures, and the stamps must still be there.
  const walk = await api.ask(`(async () => {
    const editor = window.xlideBridge.workspace.activeEditor();
    const mine = () => [...document.querySelectorAll('.tree-proc')]
      .filter((row) => row.dataset.procModule === ${JSON.stringify(NAME)});
    const labelOf = (one) => \`\${one.querySelector('.tree-proc-kind')?.textContent?.trim() ?? ''} \${one.querySelector('.tree-proc-name')?.textContent?.trim() ?? ''}\`.trim();
    for (const row of mine()) { row.dataset.witness = "kept"; }
    const seen = [];
    for (const name of ["Sub Apply", "Function Area", "Sub run"]) {
      const row = mine().find((one) => labelOf(one) === name);
      editor.setPosition({ lineNumber: Number(row.dataset.procLine) + 1, column: 1 });
      await new Promise((resolve) => setTimeout(resolve, 300));
      const marked = [...document.querySelectorAll('.tree-proc.current')];
      seen.push({
        name, marked: marked.map(labelOf),
        current: [...document.querySelectorAll('.tree-proc[aria-current]')].map(labelOf),
        kept: mine().filter((one) => one.dataset.witness === "kept").length, rows: mine().length,
      });
    }
    return JSON.stringify(seen);
  })()`);
  const steps = typeof walk === "string" ? JSON.parse(walk) : walk ?? [];
  check("the caret's procedure is the one row marked, and the one a reader is told is current",
    steps.length === 3 && steps.every((step) => step.marked.join() === step.name && step.current.join() === step.name),
    JSON.stringify(steps));
  check("moving the mark keeps the rows that were drawn",
    steps.length === 3 && steps.every((step) => step.rows === 7 && step.kept === 7), JSON.stringify(steps));

  // ---- a sheet's tab name beside its code name (#98) --------------------------------------
  // Renamed through Excel, the way a developer renames a tab, and read after a return to the
  // editor, which is the only moment the tree re-reads the names.
  const sheetRow = async () => await api.ask(`(() => {
    const row = [...document.querySelectorAll('.tree-item[data-kind="100"]')]
      .find((one) => one.dataset.component === "Sheet1");
    return row ? row.textContent.trim() : null;
  })()`);
  const tabBefore = String((await api.immediate('?ThisWorkbook.Worksheets(1).Name')).text ?? "").trim();
  check("a sheet's row shows its tab name in brackets",
    (await sheetRow())?.startsWith(`Sheet1 (${tabBefore})`) === true, JSON.stringify(await sheetRow()));
  const workbookRow = await api.ask(`[...document.querySelectorAll('.tree-item[data-kind="100"]')]
    .filter((one) => !/[(]/.test(one.textContent)).map((one) => one.dataset.component)`);
  check("the workbook's own module shows no bracket", (workbookRow ?? []).includes("ThisWorkbook"), JSON.stringify(workbookRow));
  try {
    await api.immediate('ThisWorkbook.Worksheets(1).Name = "Storage"');
    await api.ask("window.xlideBridge.surfaceFocused()");
    let renamed = null;
    for (let tries = 0; tries < 20 && !(renamed ?? "").startsWith("Sheet1 (Storage)"); tries += 1) {
      await wait(250);
      renamed = await sheetRow();
    }
    check("a tab renamed in Excel shows once the developer is back in the editor",
      (renamed ?? "").startsWith("Sheet1 (Storage)"), JSON.stringify(renamed));
  } finally {
    await api.immediate(`ThisWorkbook.Worksheets(1).Name = "${tabBefore}"`).catch(() => {});
    await api.ask("window.xlideBridge.surfaceFocused()").catch(() => {});
  }
} finally {
  await sortBy(before).catch(() => {});
  await api.component("remove", { name: NAME, project: project.projectId }).catch(() => {});
}

process.exit(done());
