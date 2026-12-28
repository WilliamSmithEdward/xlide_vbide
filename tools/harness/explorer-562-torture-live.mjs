/*
 * Exhaustive live Excel torture test for Issue #562 (Explorer procedure unfolding and folder
 * auto-collapse).
 *
 * Drives REAL Excel with two workbooks open simultaneously:
 *   - DebugFixture.xlsm (no '@Folder annotations -> kind-fallback folders: Documents, Modules, Class Modules)
 *   - FolderFixture.xlsm (explicit '@Folder annotations: Accounts, Accounts.Billing, Accounts.Billing.Reminders, Accounts.Ledger, Shared)
 *
 * Exercises real DOM pointerdown/pointerup/click events on module carets ([data-toggle]),
 * module names (button.tree-item), folder rows (.tree-folder), project rows (.tree-project),
 * editor tabs (.tab), keyboard navigation, ignored projects, rapid clicking, project refreshes,
 * Settings UI persistence, and tricky VBA syntax (bare `End`, colon statements, `#If`,
 * continuations, syntax errors, and JimG740's Reconcile-style module shape).
 */

import { open, reporter, wait } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter();
const CRLF = "\r\n";

const projectsResp = await api.projects();
const projectRows = projectsResp.projects ?? [];
const DEBUG_BOOK = projectRows.find((p) => /debugfixture/i.test(p.project ?? ""));
const FOLDER_BOOK = projectRows.find((p) => /folderfixture/i.test(p.project ?? ""));

if (!DEBUG_BOOK || !FOLDER_BOOK) {
  console.log(
    `FAIL expected both DebugFixture.xlsm and FolderFixture.xlsm open; found: ${JSON.stringify(
      projectRows.map((p) => p.project),
    )}`,
  );
  process.exit(1);
}

const DEBUG_NAME = DEBUG_BOOK.project;
const FOLDER_NAME = FOLDER_BOOK.project;
const DEBUG_ID = DEBUG_BOOK.projectId;
const FOLDER_ID = FOLDER_BOOK.projectId;

console.log(`Live Explorer #562 Torture Suite: ${DEBUG_NAME} + ${FOLDER_NAME}\n`);

const initialSettings = await api.settings();
const DISPOSABLE_MODS = [
  { project: DEBUG_ID, name: "ReconcileLike562", kind: "module" },
  { project: DEBUG_ID, name: "CondComp562", kind: "module" },
  { project: DEBUG_ID, name: "BrokenSyntax562", kind: "module" },
  { project: DEBUG_ID, name: "ClassSample562", kind: "class" },
  { project: DEBUG_ID, name: "SiblingAlpha562", kind: "module" },
  { project: DEBUG_ID, name: "SiblingBeta562", kind: "module" },
];

async function until(what, predicate, budgetMs = 10000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const val = await predicate();
    if (val) return val;
    await wait(120);
  }
  return false;
}

async function setExplorerSettings(patch) {
  await api.settings(patch);
  const ok = await until(
    `settings ${JSON.stringify(patch)}`,
    async () => {
      const ui = await api.ui();
      const s = ui?.settings;
      if (!s) return false;
      for (const [k, v] of Object.entries(patch)) {
        if (k === "ignoredProjects") continue;
        if (s[k] !== v) return false;
      }
      return true;
    },
    6000,
  );
  await wait(80);
  return ok;
}

/** Dispatches a realistic primary mouse press + release + click sequence on a DOM selector. */
async function mouseClick(selector, description) {
  return await api.ask(`(() => {
    const el = document.querySelector(${JSON.stringify(selector)});
    if (!el) return { found: false, desc: ${JSON.stringify(description)} };
    el.scrollIntoView({ block: 'nearest' });
    const r = el.getBoundingClientRect();
    const cx = Math.round(r.left + r.width / 2);
    const cy = Math.round(r.top + r.height / 2);
    const opts = { bubbles: true, cancelable: true, button: 0, buttons: 1, clientX: cx, clientY: cy, pointerId: 1, pointerType: 'mouse', isPrimary: true };
    el.dispatchEvent(new PointerEvent('pointerdown', opts));
    el.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 0, buttons: 1, clientX: cx, clientY: cy }));
    el.dispatchEvent(new PointerEvent('pointerup', { ...opts, buttons: 0 }));
    el.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true, button: 0, buttons: 0, clientX: cx, clientY: cy }));
    el.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, button: 0, buttons: 0, clientX: cx, clientY: cy }));
    return { found: true, tag: el.tagName, cls: el.className, cx, cy, w: Math.round(r.width), h: Math.round(r.height) };
  })()`);
}

async function readDomTree() {
  return await api.ask(`(() => {
    const tree = document.getElementById('sidebar-tree');
    if (!tree) return null;
    const rows = [...tree.children].map((el) => {
      const r = el.getBoundingClientRect();
      if (el.dataset.project !== undefined) {
        return { kind: 'project', project: el.dataset.project, expanded: el.getAttribute('aria-expanded') === 'true', ignored: el.classList.contains('ignored'), h: Math.round(r.height) };
      }
      if (el.dataset.folder !== undefined) {
        return { kind: 'folder', project: el.dataset.folderProject, path: el.dataset.folder, expanded: el.getAttribute('aria-expanded') === 'true', kindFallback: el.dataset.kindFolder === 'true', h: Math.round(r.height) };
      }
      if (el.dataset.procModule !== undefined) {
        return { kind: 'proc', project: el.dataset.procProject, module: el.dataset.procModule, name: el.dataset.procName, procKind: el.dataset.procKind, line: Number(el.dataset.procLine), h: Math.round(r.height), text: el.textContent.trim() };
      }
      if (el.dataset.component !== undefined) {
        return { kind: 'module', project: el.dataset.inProject, module: el.dataset.component, expanded: el.getAttribute('aria-expanded') === 'true', active: el.classList.contains('active'), selected: el.classList.contains('selected'), h: Math.round(r.height) };
      }
      return { kind: 'other', cls: el.className, text: el.textContent.trim() };
    });
    return {
      rows,
      procCount: rows.filter((r) => r.kind === 'proc').length,
      tabs: [...document.querySelectorAll('.tab')].map((t) => ({ module: t.dataset.module, project: t.dataset.project ?? null, active: t.classList.contains('active') })),
      lenses: [...document.querySelectorAll('.codelens-decoration')].map((l) => l.textContent.trim()),
    };
  })()`);
}

async function folderMapOf(projectName) {
  const ui = await api.ui();
  const proj = ui.explorer.projects.find((p) => p.name === projectName);
  return Object.fromEntries((proj?.folders ?? []).map((f) => [f.path, f.expanded]));
}

async function expandAllFolders(projectName) {
  await api.act("expandProject", { project: projectName, open: true });
  const ui = await api.ui();
  const proj = ui.explorer.projects.find((p) => p.name === projectName);
  for (const f of proj?.folders ?? []) {
    await api.act("expandFolder", { project: projectName, path: f.path, open: true });
  }
  await wait(80);
}

async function waitForProcs(projectName, moduleName, minCount = 1, budgetMs = 8000) {
  const ok = await until(
    `procs for ${projectName}!${moduleName}`,
    async () => {
      const dom = await readDomTree();
      const procs = dom.rows.filter(
        (r) =>
          r.kind === "proc" &&
          r.project?.toLowerCase() === projectName.toLowerCase() &&
          r.module?.toLowerCase() === moduleName.toLowerCase(),
      );
      return procs.length >= minCount ? procs : false;
    },
    budgetMs,
  );
  return ok || [];
}

try {
  // ---- Setup disposable modules mimicking JimG740's real-world workbook patterns ----
  for (const spec of DISPOSABLE_MODS) {
    await api.component("remove", { name: spec.name, project: spec.project }).catch(() => {});
    await api.component("add", { kind: spec.kind, name: spec.name, project: spec.project });
  }

  // 1. ReconcileLike562: mirrors the exact VBA patterns visible in JimG740's screenshot
  //    (untyped module-level Private/Public vars, variable sharing module name prefix,
  //     colon-separated statements, On Error Resume Next, Call, bare `End` inside If, multiple procs)
  await api.writeModule(
    "ReconcileLike562",
    [
      "Option Explicit",
      "Private rsp",
      "Public reconcileFlag",
      "Public SearchVersion As String",
      "Public objConnection As Object",
      "",
      "Sub DoesStatementExist()",
      "    Dim lastrow As Long",
      "    Dim Title As String",
      "    Dim FileExists As Boolean",
      "    Dim response As Long",
      "    On Error Resume Next",
      "    lastrow = 0: lastrow = 10",
      "    On Error GoTo 0",
      "    If lastrow = 0 Then",
      "        FileExists = False",
      "        Call HelperStep",
      "        'Response check",
      "        If response = 0 Then",
      "            End",
      "        End If",
      "        lastrow = 1",
      "    End If",
      "    rsp = vbYes",
      "End Sub",
      "",
      "Private Sub HelperStep()",
      "    Dim x As Long",
      "    x = 1",
      "End Sub",
      "",
      "Public Function ComputeDelta(ByVal a As Long, ByVal b As Long) As Long",
      "    ComputeDelta = a - b",
      "End Function",
    ].join(CRLF),
    DEBUG_ID,
  );

  // 2. CondComp562: #If VBA7 conditional declarations + line continuation headers
  await api.writeModule(
    "CondComp562",
    [
      "Option Explicit",
      "#If VBA7 Then",
      "    Private Declare PtrSafe Function GetTickCount Lib \"kernel32\" () As Long",
      "#Else",
      "    Private Declare Function GetTickCount Lib \"kernel32\" () As Long",
      "#End If",
      "",
      "Public Const MAX_RETRIES As Long = 3",
      "",
      "Public Enum RunState",
      "    Idle = 0",
      "    Active = 1",
      "End Enum",
      "",
      "Public Sub MultiLineHeader( _",
      "    ByVal firstArg As String, _",
      "    ByVal secondArg As Long _",
      ")",
      "    Debug.Print firstArg, secondArg",
      "End Sub",
      "",
      "Friend Function NextTick() As Long",
      "    NextTick = GetTickCount()",
      "End Function",
    ].join(CRLF),
    DEBUG_ID,
  );

  // 3. BrokenSyntax562: malformed code mid-edit (unclosed If, missing End Sub on one proc)
  await api.writeModule(
    "BrokenSyntax562",
    [
      "Option Explicit",
      "",
      "Public Sub BeforeBroken()",
      "    Dim k As Long",
      "    If k = 1 Then",
      "        k = 2",
      "End Sub",
      "",
      "Public Function AfterBroken() As Long",
      "    AfterBroken = 42",
      "End Function",
    ].join(CRLF),
    DEBUG_ID,
  );

  // 4. ClassSample562: Class module in kind-fallback folder "Class Modules"
  await api.writeModule(
    "ClassSample562",
    [
      "Option Explicit",
      "Private mAmount As Double",
      "",
      "Public Property Get Amount() As Double",
      "    Amount = mAmount",
      "End Property",
      "",
      "Public Property Let Amount(ByVal value As Double)",
      "    mAmount = value",
      "End Property",
      "",
      "Public Sub ResetAmount()",
      "    mAmount = 0#",
      "End Sub",
    ].join(CRLF),
    DEBUG_ID,
  );

  // 5. SiblingAlpha562 & SiblingBeta562: clean standard modules
  await api.writeModule(
    "SiblingAlpha562",
    [
      "Option Explicit",
      "Public Sub AlphaOne()",
      "End Sub",
      "Public Function AlphaTwo() As Long",
      "    AlphaTwo = 2",
      "End Function",
    ].join(CRLF),
    DEBUG_ID,
  );
  await api.writeModule(
    "SiblingBeta562",
    [
      "Option Explicit",
      "Public Sub BetaOne()",
      "End Sub",
    ].join(CRLF),
    DEBUG_ID,
  );

  // Wait for analysis engine to be ready and projects published with all disposable modules
  await until(
    "all disposable modules published in Explorer",
    async () => {
      const ui = await api.ui();
      const dbg = ui.explorer.projects.find((p) => p.name === DEBUG_NAME);
      return dbg && DISPOSABLE_MODS.every((m) => dbg.modules.some((x) => x.name === m.name));
    },
    15000,
  );
  await wait(800);

  // Check engine status first!
  const engineStatus = await api.ask("window.xlideBridge?.analysisStatus?.() ?? 'unknown'");
  console.log(`Engine analysis status: ${engineStatus}`);
  check("analysis engine is ready", engineStatus === "ready", String(engineStatus));

  // =========================================================================
  // PART 1: UNFOLDING PROCEDURES IN FOLDERS VIEW (KIND-FALLBACK + EXPLICIT)
  // =========================================================================
  console.log("\n--- Part 1: Unfolding procedures in Folders view ---");
  await setExplorerSettings({
    explorerView: "folders",
    explorerFolderAutoCollapse: "keepOpen",
    treeFollowsEditor: true,
    explorerSort: "code",
  });
  await expandAllFolders(DEBUG_NAME);
  await expandAllFolders(FOLDER_NAME);

  // 1A. Click caret on UNOPENED ReconcileLike562 (kind-fallback "Modules" folder)
  const clickRecCaret = await mouseClick(
    `[data-toggle="ReconcileLike562"][data-in-project="${DEBUG_NAME}"]`,
    "caret on unopened ReconcileLike562",
  );
  const recProcs = await waitForProcs(DEBUG_NAME, "ReconcileLike562", 3);
  check(
    "1A: clicking caret on unopened ReconcileLike562 unfolds all 3 procedures visibly in DOM",
    clickRecCaret.found &&
      recProcs.length === 3 &&
      recProcs.every((p) => p.h > 0) &&
      recProcs.map((p) => p.name).join(",") === "DoesStatementExist,HelperStep,ComputeDelta",
    `click=${JSON.stringify(clickRecCaret)} procs=${JSON.stringify(recProcs.map((p) => `${p.name}(h=${p.h})`))}`,
  );

  // 1B. Click caret again to fold ReconcileLike562
  await mouseClick(
    `[data-toggle="ReconcileLike562"][data-in-project="${DEBUG_NAME}"]`,
    "fold caret on ReconcileLike562",
  );
  await wait(150);
  const afterFoldDom = await readDomTree();
  check(
    "1B: clicking down caret folds ReconcileLike562 procedures cleanly",
    afterFoldDom.rows.filter((r) => r.kind === "proc" && r.module === "ReconcileLike562").length === 0 &&
      afterFoldDom.rows.find((r) => r.kind === "module" && r.module === "ReconcileLike562")?.expanded === false,
    JSON.stringify(afterFoldDom.rows.find((r) => r.kind === "module" && r.module === "ReconcileLike562")),
  );

  // 1C. Click module NAME on ReconcileLike562 (opens tab + unfolds procedures)
  const clickRecName = await mouseClick(
    `button.tree-item[data-component="ReconcileLike562"][data-in-project="${DEBUG_NAME}"]`,
    "module name ReconcileLike562",
  );
  const recProcsOpen = await waitForProcs(DEBUG_NAME, "ReconcileLike562", 3);
  await wait(800);
  const domAfterRecName = await readDomTree();
  check(
    "1C: clicking module name ReconcileLike562 opens tab AND keeps 3 visible procedures",
    clickRecName.found &&
      recProcsOpen.length === 3 &&
      domAfterRecName.rows.filter((r) => r.kind === "proc" && r.module === "ReconcileLike562").length === 3,
    `procsAfterWait=${domAfterRecName.rows.filter((r) => r.kind === "proc" && r.module === "ReconcileLike562").length} lenses=${JSON.stringify(domAfterRecName.lenses)}`,
  );

  // 1D. Click caret on CondComp562 (#If VBA7 + continuation header + Const/Enum)
  await mouseClick(`[data-toggle="CondComp562"][data-in-project="${DEBUG_NAME}"]`, "caret CondComp562");
  const condProcs = await waitForProcs(DEBUG_NAME, "CondComp562", 2);
  check(
    "1D: CondComp562 (#If VBA7 + multiline header + Enum + Const) unfolds members",
    condProcs.some((p) => p.name === "MultiLineHeader") && condProcs.some((p) => p.name === "NextTick"),
    JSON.stringify(condProcs.map((p) => `${p.procKind} ${p.name}`)),
  );

  // 1E. Click caret on BrokenSyntax562 (unclosed If)
  await mouseClick(`[data-toggle="BrokenSyntax562"][data-in-project="${DEBUG_NAME}"]`, "caret BrokenSyntax562");
  const brokenProcs = await waitForProcs(DEBUG_NAME, "BrokenSyntax562", 2);
  check(
    "1E: BrokenSyntax562 (syntax error / unclosed If) still unfolds its procedures",
    brokenProcs.some((p) => p.name === "BeforeBroken") && brokenProcs.some((p) => p.name === "AfterBroken"),
    JSON.stringify(brokenProcs.map((p) => `${p.procKind} ${p.name}`)),
  );

  // 1F. Click caret on ClassSample562 (in kind-fallback "Class Modules" folder)
  await mouseClick(`[data-toggle="ClassSample562"][data-in-project="${DEBUG_NAME}"]`, "caret ClassSample562");
  const classProcs = await waitForProcs(DEBUG_NAME, "ClassSample562", 3);
  check(
    "1F: ClassSample562 in Class Modules folder unfolds Property Get/Let + Sub",
    classProcs.length === 3,
    JSON.stringify(classProcs.map((p) => `${p.procKind} ${p.name}`)),
  );

  // 1G. Click caret AND module name with treeFollowsEditor = FALSE
  await setExplorerSettings({ treeFollowsEditor: false });
  await mouseClick(`[data-toggle="SiblingAlpha562"][data-in-project="${DEBUG_NAME}"]`, "caret SiblingAlpha562 treeFollows=false");
  const alphaProcsOff = await waitForProcs(DEBUG_NAME, "SiblingAlpha562", 2);
  check(
    "1G-caret: clicking caret unfolds procedures when treeFollowsEditor=false",
    alphaProcsOff.length === 2,
    JSON.stringify(alphaProcsOff.map((p) => p.name)),
  );

  await mouseClick(`button.tree-item[data-component="SiblingBeta562"][data-in-project="${DEBUG_NAME}"]`, "name SiblingBeta562 treeFollows=false");
  const betaProcsOff = await waitForProcs(DEBUG_NAME, "SiblingBeta562", 1);
  await wait(800);
  const domBetaOff = await readDomTree();
  check(
    "1G-name: clicking module name unfolds procedures and stays unfolded when treeFollowsEditor=false",
    betaProcsOff.length === 1 &&
      domBetaOff.rows.filter((r) => r.kind === "proc" && r.module === "SiblingBeta562").length === 1,
    `procs=${JSON.stringify(domBetaOff.rows.filter((r) => r.kind === "proc" && r.module === "SiblingBeta562").map((p) => p.name))}`,
  );

  // 1H. Explicit @Folder module in FolderFixture.xlsm (Ledger in Accounts.Ledger)
  await mouseClick(`[data-toggle="Ledger"][data-in-project="${FOLDER_NAME}"]`, "caret Ledger in FolderFixture");
  const ledgerProcs = await waitForProcs(FOLDER_NAME, "Ledger", 1);
  check(
    "1H: clicking caret on explicit @Folder module Ledger unfolds procedures",
    ledgerProcs.length >= 1,
    JSON.stringify(ledgerProcs.map((p) => p.name)),
  );

  // 1I. IGNORED project: ignore FolderFixture.xlsm, then click caret on UNOPENED Invoice AND click name on Posting!
  console.log("\n--- Part 1I: Ignored project unfolding ---");
  await setExplorerSettings({ treeFollowsEditor: true, ignoredProjects: FOLDER_NAME });
  await until(
    "FolderFixture marked ignored in Explorer",
    async () => (await api.ui()).explorer.projects.find((p) => p.name === FOLDER_NAME)?.ignored === true,
    8000,
  );
  await expandAllFolders(FOLDER_NAME);
  await mouseClick(`[data-toggle="Invoice"][data-in-project="${FOLDER_NAME}"]`, "caret unopened Invoice in ignored project");
  const invProcs = await waitForProcs(FOLDER_NAME, "Invoice", 1);
  check(
    "1I-caret: clicking caret on UNOPENED module in IGNORED project unfolds procedures",
    invProcs.length >= 1,
    JSON.stringify(invProcs.map((p) => p.name)),
  );

  await mouseClick(`button.tree-item[data-component="Posting"][data-in-project="${FOLDER_NAME}"]`, "name Posting in ignored project");
  const postProcs = await waitForProcs(FOLDER_NAME, "Posting", 1);
  await wait(1000);
  const postDom = await readDomTree();
  check(
    "1I-name: clicking module NAME in IGNORED project opens AND keeps procedures unfolded",
    postProcs.length >= 1 &&
      postDom.rows.filter((r) => r.kind === "proc" && r.module === "Posting" && r.project === FOLDER_NAME).length >= 1,
    `postProcs=${JSON.stringify(postProcs.map((p) => p.name))} afterWait=${postDom.rows.filter((r) => r.kind === "proc" && r.module === "Posting").length}`,
  );
  // Restore ignoredProjects before Part 2
  await setExplorerSettings({ ignoredProjects: "" });
  await until(
    "FolderFixture un-ignored",
    async () => (await api.ui()).explorer.projects.find((p) => p.name === FOLDER_NAME)?.ignored === false,
    8000,
  );

  // =========================================================================
  // PART 2: FOLDER AUTO-COLLAPSE MATRIX (keepOpen / onEditorFollow / always)
  // =========================================================================
  console.log("\n--- Part 2: Folder auto-collapse torture matrix ---");

  for (const [bookLabel, bookName, modA, folderA, modB, folderB] of [
    ["Kind-Fallback (DebugFixture)", DEBUG_NAME, "ReconcileLike562", "Modules", "ClassSample562", "Class Modules"],
    ["Explicit @Folder (FolderFixture)", FOLDER_NAME, "Ledger", "Accounts.Ledger", "Helpers", "Shared"],
  ]) {
    for (const treeFollows of [true, false]) {
      for (const collapseMode of ["keepOpen", "onEditorFollow", "always"]) {
        console.log(`\n  [Matrix] ${bookLabel} | treeFollows=${treeFollows} | folderAutoCollapse=${collapseMode}`);
        await setExplorerSettings({
          explorerView: "folders",
          treeFollowsEditor: treeFollows,
          explorerFolderAutoCollapse: collapseMode,
        });

        // Open both modA and modB so tabs exist, with modA active first, and ensure modB starts folded!
        await api.pane("open", { module: modB, project: bookName });
        await wait(300);
        await api.pane("open", { module: modA, project: bookName });
        await until("modA active", async () => (await api.ui()).explorer.active === modA, 5000);
        if ((await api.ui()).explorer.unfolded?.module?.toLowerCase() === modB.toLowerCase()) {
          await mouseClick(`[data-toggle="${modB}"][data-in-project="${bookName}"]`, `pre-fold ${modB}`);
          await wait(150);
        }
        await expandAllFolders(bookName);
        const beforeFolders = await folderMapOf(bookName);

        // --- 2A: Click MODULE CARET ([data-toggle]) on modB (in folderB) while folderA is open ---
        await mouseClick(`[data-toggle="${modB}"][data-in-project="${bookName}"]`, `caret ${modB}`);
        await wait(600);
        const afterCaretFolders = await folderMapOf(bookName);
        const expectedAOnCaret = collapseMode !== "always";
        check(
          `2A [${bookLabel}] tf=${treeFollows} mode=${collapseMode}: clicking CARET on ${modB} (${folderB}) -> ${folderA} expanded=${expectedAOnCaret}`,
          afterCaretFolders[folderA] === expectedAOnCaret && afterCaretFolders[folderB] === true,
          `before=${JSON.stringify(beforeFolders)} after=${JSON.stringify(afterCaretFolders)}`,
        );

        // Re-expand all folders before 2B
        await expandAllFolders(bookName);
        await api.pane("open", { module: modA, project: bookName });
        await until("modA active again", async () => (await api.ui()).explorer.active === modA, 5000);
        await expandAllFolders(bookName);

        // --- 2B: Click MODULE NAME (button.tree-item) on modB (in folderB) while folderA is open ---
        // Wait 1200ms so the host setModules -> setActive echo has definitely landed!
        await mouseClick(`button.tree-item[data-component="${modB}"][data-in-project="${bookName}"]`, `name ${modB}`);
        await until("modB active after name click", async () => (await api.ui()).explorer.active === modB, 5000);
        await wait(800);
        const afterNameFolders = await folderMapOf(bookName);
        // Under keepOpen AND onEditorFollow, manual Explorer clicks must NOT collapse sibling folders!
        // Under always, sibling folders collapse.
        const expectedAOnName = collapseMode !== "always";
        check(
          `2B [${bookLabel}] tf=${treeFollows} mode=${collapseMode}: clicking NAME on ${modB} (${folderB}) -> ${folderA} expanded=${expectedAOnName}`,
          afterNameFolders[folderA] === expectedAOnName && afterNameFolders[folderB] === true,
          `after=${JSON.stringify(afterNameFolders)}`,
        );

        // --- 2B-proc: Clicking a PROCEDURE row inside modA after peeking its caret ---
        await expandAllFolders(bookName);
        if ((await api.ui()).explorer.unfolded?.module?.toLowerCase() !== modA.toLowerCase()) {
          await mouseClick(`[data-toggle="${modA}"][data-in-project="${bookName}"]`, `peek caret ${modA}`);
        }
        const modAProcs = await waitForProcs(bookName, modA, 1);
        await expandAllFolders(bookName);
        if (modAProcs.length > 0) {
          await mouseClick(`.tree-proc[data-proc-module="${modA}"][data-proc-project="${bookName}"]`, `proc row ${modA}`);
          await until("modA active after proc click", async () => (await api.ui()).explorer.active === modA, 5000);
          await wait(600);
          const afterProcFolders = await folderMapOf(bookName);
          const expectedBOnProc = collapseMode !== "always";
          check(
            `2B-proc [${bookLabel}] tf=${treeFollows} mode=${collapseMode}: clicking PROCEDURE row in ${modA} (${folderA}) -> ${folderB} expanded=${expectedBOnProc}`,
            afterProcFolders[folderB] === expectedBOnProc && afterProcFolders[folderA] === true,
            `after=${JSON.stringify(afterProcFolders)}`,
          );
          // Re-activate modB for 2C tab switch
          await api.pane("open", { module: modB, project: bookName });
          await until("modB active before 2C", async () => (await api.ui()).explorer.active === modB, 5000);
        }

        // Re-expand all folders before 2C
        await expandAllFolders(bookName);

        // --- 2C: Switch EDITOR TAB (.tab) from modB back to modA (pure editor follow, NOT clicking Explorer) ---
        await mouseClick(`.tab[data-module="${modA}"]`, `tab ${modA}`);
        await until("modA active via tab", async () => (await api.ui()).explorer.active === modA, 5000);
        await wait(600);
        const afterTabFolders = await folderMapOf(bookName);
        const expectedBOnTab = !treeFollows || collapseMode === "keepOpen";
        check(
          `2C [${bookLabel}] tf=${treeFollows} mode=${collapseMode}: switching EDITOR TAB to ${modA} (${folderA}) -> ${folderB} expanded=${expectedBOnTab}`,
          afterTabFolders[folderB] === expectedBOnTab && (treeFollows ? afterTabFolders[folderA] === true : true),
          `after=${JSON.stringify(afterTabFolders)}`,
        );

        // --- 2D: Clicking a FOLDER CARET/ROW directly ---
        await expandAllFolders(bookName);
        await mouseClick(`.tree-folder[data-folder="${folderB}"][data-folder-project="${bookName}"] .tree-twisty`, `folder caret ${folderB}`);
        await wait(200);
        const afterFoldClick = await folderMapOf(bookName);
        await mouseClick(`.tree-folder[data-folder="${folderB}"][data-folder-project="${bookName}"] .tree-twisty`, `folder caret reopen ${folderB}`);
        await wait(200);
        const afterReopenClick = await folderMapOf(bookName);
        check(
          `2D [${bookLabel}] tf=${treeFollows} mode=${collapseMode}: clicking FOLDER caret toggles ${folderB} without collapsing ${folderA}`,
          afterFoldClick[folderB] === false &&
            afterFoldClick[folderA] === true &&
            afterReopenClick[folderB] === true &&
            afterReopenClick[folderA] === true,
          `fold=${JSON.stringify(afterFoldClick)} reopen=${JSON.stringify(afterReopenClick)}`,
        );
      }
    }
  }

  // =========================================================================
  // PART 3: MULTI-PROJECT & SETPROJECTS REFRESH & RAPID CLICK TORTURE
  // =========================================================================
  console.log("\n--- Part 3: Multi-project, setProjects interference, rapid clicks, and Settings UI ---");

  // 3A. Manual caret unfold on modB while modA is active, THEN force a setProjects push!
  await setExplorerSettings({
    explorerView: "folders",
    treeFollowsEditor: true,
    explorerFolderAutoCollapse: "keepOpen",
  });
  await expandAllFolders(DEBUG_NAME);
  await expandAllFolders(FOLDER_NAME);
  await api.pane("open", { module: "ReconcileLike562", project: DEBUG_NAME });
  await until("ReconcileLike562 active", async () => (await api.ui()).explorer.active === "ReconcileLike562", 5000);
  await wait(400);

  // User peeks at ClassSample562 via caret (active tab is still ReconcileLike562!)
  await mouseClick(`[data-toggle="ClassSample562"][data-in-project="${DEBUG_NAME}"]`, "peek ClassSample562 caret");
  const peekProcs = await waitForProcs(DEBUG_NAME, "ClassSample562", 3);
  check("3A-before: peeking ClassSample562 via caret unfolds 3 procs while ReconcileLike562 stays active",
    peekProcs.length === 3 && (await api.ui()).explorer.active === "ReconcileLike562",
    `peekProcs=${peekProcs.length}`);

  // Trigger a genuine NON-activating PublishProjects change (renaming a worksheet tab in Excel
  // and returning focus, which republishes setProjects without changing the active code tab!).
  const origSheetTab = String((await api.immediate("?ThisWorkbook.Worksheets(1).Name")).text ?? "").trim();
  const tempSheetTab = "Ping562";
  try {
    await api.immediate(`ThisWorkbook.Worksheets(1).Name = "${tempSheetTab}"`);
    await api.ask("window.xlideBridge.surfaceFocused()");
    await until(
      "sheet caption change published via setProjects",
      async () => {
        const captions = await api.ask(
          "[...document.querySelectorAll('.tree-caption')].map((el) => el.textContent ?? '')",
        );
        return Array.isArray(captions) && captions.some((caption) => caption.includes(tempSheetTab));
      },
      8000,
    );
    await wait(400);
    const afterRefreshUi = await api.ui();
    const afterRefreshDom = await readDomTree();
    check(
      "3A-after: background setProjects push does NOT yank manually unfolded ClassSample562 back to active ReconcileLike562",
      afterRefreshUi.explorer.unfolded?.module === "ClassSample562" &&
        afterRefreshDom.rows.filter((r) => r.kind === "proc" && r.module === "ClassSample562").length === 3,
      `unfolded=${JSON.stringify(afterRefreshUi.explorer.unfolded)} domProcs=${afterRefreshDom.rows.filter((r) => r.kind === "proc").map((p) => `${p.module}.${p.name}`).join(",")}`,
    );

    // 3B. Same non-activating setProjects push under onEditorFollow: must NOT collapse sibling folders either!
    await setExplorerSettings({ explorerFolderAutoCollapse: "onEditorFollow" });
    await expandAllFolders(DEBUG_NAME);
    if ((await api.ui()).explorer.unfolded?.module !== "ClassSample562") {
      await mouseClick(`[data-toggle="ClassSample562"][data-in-project="${DEBUG_NAME}"]`, "peek ClassSample562 under onEditorFollow");
      await waitForProcs(DEBUG_NAME, "ClassSample562", 3);
    }
    await api.immediate(`ThisWorkbook.Worksheets(1).Name = "${origSheetTab}"`);
    await api.ask("window.xlideBridge.surfaceFocused()");
    await until(
      "sheet caption restored via setProjects",
      async () => {
        const captions = await api.ask(
          "[...document.querySelectorAll('.tree-caption')].map((el) => el.textContent ?? '')",
        );
        return Array.isArray(captions) && captions.some((caption) => caption.includes(origSheetTab));
      },
      8000,
    );
    await wait(400);
    const foldersAfterRefresh = await folderMapOf(DEBUG_NAME);
    check(
      "3B: background setProjects push under onEditorFollow keeps sibling folders open and keeps peeked module unfolded",
      foldersAfterRefresh["Modules"] === true &&
        foldersAfterRefresh["Class Modules"] === true &&
        (await api.ui()).explorer.unfolded?.module === "ClassSample562",
      `${JSON.stringify(foldersAfterRefresh)} unfolded=${JSON.stringify((await api.ui()).explorer.unfolded)}`,
    );
  } finally {
    if (origSheetTab) {
      await api.immediate(`ThisWorkbook.Worksheets(1).Name = "${origSheetTab}"`).catch(() => {});
      await api.ask("window.xlideBridge.surfaceFocused()").catch(() => {});
    }
  }

  // 3C. Multi-project caret click: clicking caret in FolderFixture while DebugFixture is expanded
  await setExplorerSettings({ explorerFolderAutoCollapse: "keepOpen", treeFollowsEditor: true });
  await expandAllFolders(DEBUG_NAME);
  await expandAllFolders(FOLDER_NAME);
  await mouseClick(`[data-toggle="Helpers"][data-in-project="${FOLDER_NAME}"]`, "caret Helpers in FolderFixture");
  await wait(500);
  const uiMultiKeep = await api.ui();
  check(
    "3C-keepOpen: clicking caret in FolderFixture keeps DebugFixture project expanded",
    uiMultiKeep.explorer.projects.find((p) => p.name === DEBUG_NAME)?.expanded === true &&
      uiMultiKeep.explorer.projects.find((p) => p.name === FOLDER_NAME)?.expanded === true,
    JSON.stringify(uiMultiKeep.explorer.projects.map((p) => ({ name: p.name, expanded: p.expanded }))),
  );

  // 3D. Rapid caret clicking across 6 modules in quick succession
  await setExplorerSettings({ explorerFolderAutoCollapse: "keepOpen", treeFollowsEditor: true });
  await expandAllFolders(DEBUG_NAME);
  const rapidTargets = [
    "ReconcileLike562",
    "CondComp562",
    "BrokenSyntax562",
    "ClassSample562",
    "SiblingAlpha562",
    "ReconcileLike562",
  ];
  for (const mod of rapidTargets) {
    await mouseClick(`[data-toggle="${mod}"][data-in-project="${DEBUG_NAME}"]`, `rapid caret ${mod}`);
    await wait(60);
  }
  const finalRapidProcs = await waitForProcs(DEBUG_NAME, "ReconcileLike562", 3);
  check(
    "3D: rapid caret clicking settles on final module with all 3 procedures rendered",
    finalRapidProcs.length === 3,
    JSON.stringify(finalRapidProcs.map((p) => p.name)),
  );

  // 3E. Newly added module populated with code immediately updates unfolded Explorer procedures
  //     (even though it was initially unfolded while empty right after component("add")!)
  const FRESH_MOD = "FreshInstant562";
  await api.component("remove", { name: FRESH_MOD, project: DEBUG_ID }).catch(() => {});
  await api.component("add", { kind: "module", name: FRESH_MOD, project: DEBUG_ID });
  await until(
    "FreshInstant562 row exists in DOM",
    async () =>
      (await api.ask(`Boolean(document.querySelector('[data-toggle="${FRESH_MOD}"][data-in-project="${DEBUG_NAME}"]'))`)),
    8000,
  );
  await api.writeModule(
    FRESH_MOD,
    ["Option Explicit", "Public Sub InstantOne()", "End Sub", "Public Function InstantTwo() As Long", "    InstantTwo = 7", "End Function"].join(CRLF),
    DEBUG_ID,
  );
  if ((await api.ui()).explorer.unfolded?.module !== FRESH_MOD) {
    await mouseClick(`[data-toggle="${FRESH_MOD}"][data-in-project="${DEBUG_NAME}"]`, "instant caret FreshInstant562");
  }
  const freshProcs = await waitForProcs(DEBUG_NAME, FRESH_MOD, 2);
  check(
    "3E: freshly created module populated after add auto-refreshes unfolded procedures in Explorer",
    freshProcs.length === 2 && freshProcs.map((p) => p.name).join(",") === "InstantOne,InstantTwo",
    JSON.stringify(freshProcs.map((p) => p.name)),
  );

  // 3E-live-edit: Editing the open unfolded module to add a third Sub updates Explorer procedures live
  await api.writeModule(
    FRESH_MOD,
    [
      "Option Explicit",
      "Public Sub InstantOne()",
      "End Sub",
      "Public Function InstantTwo() As Long",
      "    InstantTwo = 7",
      "End Function",
      "Private Sub InstantThree()",
      "End Sub",
    ].join(CRLF),
    DEBUG_ID,
  );
  const freshProcs3 = await waitForProcs(DEBUG_NAME, FRESH_MOD, 3);
  check(
    "3E-live-edit: adding a new Sub to an unfolded module updates Explorer procedures automatically",
    freshProcs3.length === 3 && freshProcs3.map((p) => p.name).join(",") === "InstantOne,InstantTwo,InstantThree",
    JSON.stringify(freshProcs3.map((p) => p.name)),
  );
  await api.component("remove", { name: FRESH_MOD, project: DEBUG_ID }).catch(() => {});

  // 3E-fallback: Simulate host outline failure on an open module to verify client local fallback
  // still renders procedures instead of an empty unfolded chevron
  await api.pane("open", { module: "ReconcileLike562", project: DEBUG_NAME });
  await until("ReconcileLike562 open", async () => (await api.ui()).explorer.active === "ReconcileLike562", 5000);
  const localFallbackCheck = await api.ask(`(async () => {
    const bridge = window.xlideBridge;
    const origAsk = bridge.pending.outlines.ask.bind(bridge.pending.outlines);
    bridge.lang.clearCaches();
    bridge.pending.outlines.ask = () => Promise.resolve(null);
    try {
      const procs = await bridge.requestOutline('ReconcileLike562', ${JSON.stringify(DEBUG_NAME)});
      return { count: procs?.length ?? -1, names: (procs ?? []).map((p) => p.name) };
    } finally {
      bridge.pending.outlines.ask = origAsk;
      bridge.lang.clearCaches();
    }
  })()`);
  check(
    "3E-fallback: when host outline returns null/times out, open module still returns local fallback procedures",
    localFallbackCheck?.count === 3 &&
      localFallbackCheck.names.join(",") === "DoesStatementExist,HelperStep,ComputeDelta",
    JSON.stringify(localFallbackCheck),
  );

  // 3F. Clicking a module caret when pointerdown was on caret vs slightly beside caret, and checking Settings UI select
  await api.ask(`(() => {
    window.xlideBridge?.openSettings?.();
  })()`);
  const settingsSelectExists = await until(
    "settings modal explorerFolderAutoCollapse select",
    async () =>
      await api.ask(`(() => {
        const sel = document.getElementById('setting-explorerFolderAutoCollapse');
        return sel ? { value: sel.value, options: [...sel.options].map((o) => o.value) } : null;
      })()`),
    5000,
  );
  check(
    "3F-ui: Settings modal shows explorerFolderAutoCollapse with keepOpen/onEditorFollow/always",
    settingsSelectExists &&
      JSON.stringify(settingsSelectExists.options) === JSON.stringify(["keepOpen", "onEditorFollow", "always"]),
    JSON.stringify(settingsSelectExists),
  );
  // Change via the Settings UI select directly
  await api.ask(`(() => {
    const sel = document.getElementById('setting-explorerFolderAutoCollapse');
    if (sel) {
      sel.value = 'always';
      sel.dispatchEvent(new Event('change', { bubbles: true }));
    }
  })()`);
  const echoedAlways = await until(
    "Settings UI change echoed to host",
    async () => (await api.settings()).explorerFolderAutoCollapse === "always",
    5000,
  );
  await api.ask(`(() => {
    const sel = document.getElementById('setting-explorerFolderAutoCollapse');
    if (sel) {
      sel.value = 'keepOpen';
      sel.dispatchEvent(new Event('change', { bubbles: true }));
    }
    document.querySelector('#settings-close, .modal-close')?.click();
  })()`);
  const echoedKeepOpen = await until(
    "Settings UI keepOpen echoed to host",
    async () => (await api.settings()).explorerFolderAutoCollapse === "keepOpen",
    5000,
  );
  check(
    "3F-roundtrip: Settings UI select persists always -> keepOpen through host settings.json",
    echoedAlways && echoedKeepOpen,
    `always=${echoedAlways} keepOpen=${echoedKeepOpen}`,
  );

  // 3G. Inspect recent shim log lines mentioning outline
  const outlineLog = await api.log({ match: "outline:", max: 30 });
  const failedLines = (outlineLog.lines ?? []).filter((l) => /failed|-> 0 procedure/i.test(l));
  console.log(`\nShim outline log summary: ${(outlineLog.lines ?? []).length} entries, ${failedLines.length} zero/failed`);
  if (failedLines.length > 0) {
    console.log("  Zero/failed outline log entries:");
    for (const line of failedLines.slice(0, 10)) {
      console.log("   ", line);
    }
  }
} finally {
  for (const spec of DISPOSABLE_MODS) {
    await api.component("remove", { name: spec.name, project: spec.project }).catch(() => {});
  }
  await api.component("remove", { name: "TempRefresh562", project: DEBUG_ID }).catch(() => {});
  await api.component("remove", { name: "FreshInstant562", project: DEBUG_ID }).catch(() => {});
  await api
    .settings({
      explorerView: initialSettings.explorerView,
      explorerSort: initialSettings.explorerSort,
      treeFollowsEditor: initialSettings.treeFollowsEditor,
      explorerFolderAutoCollapse: initialSettings.explorerFolderAutoCollapse,
      ignoredProjects: (initialSettings.ignoredProjects ?? []).join(";"),
    })
    .catch(() => {});
}

process.exit(done());
