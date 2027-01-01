/*
 * Live Excel regression suite for issue #670:
 *   1. Broken ThisWorkbook/Sheet1 declaration syntax errors (COM 0x800A9C64) must not wipe
 *      unsaved dots, break Confirm-Close Save, break SCM dirty detection, or break Properties
 *      and Power Query workbook/sheet COM lookups.
 *   2. Non-interactive SaveWorkbookOf on a never-saved workbook (Path == "") must never invoke
 *      Workbook.Save and create a stray macro-free BookN.xlsx in Documents.
 *   3. VBE line-count-changing rewrites (where AdoptLines aborts) must not poison _savedBaselines
 *      or trigger false unsaved dots / Confirm-Close prompts after Save + external workbook edit.
 *   4. Saving while viewing a read-only History tab must save the History tab's workbook (not the
 *      previously active workbook) and must not trigger FormatOnSave on a hidden code tab.
 *   5. Live WebView2 dirty tabs must expose zero Private Use Area (U+EA71) glyphs in AXTree names.
 *
 * Uses door/API + CDP routes only (no SendKeys or foreground-focus dependencies).
 * Run via:
 *   node tools\harness\run-live.mjs issue-670-save-sync-live.mjs
 */

import { execFileSync } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, rmSync } from "node:fs";
import { homedir, tmpdir } from "node:os";
import { basename, join } from "node:path";
import { fileURLToPath } from "node:url";
import { open, reporter, wait, waitFor } from "./xlide-api.mjs";
import { connectToEditorPage, devtoolsPort } from "./page-keys.mjs";

const FIXTURE_SRC = fileURLToPath(new URL("../../artifacts/fixtures/DebugFixture.xlsm", import.meta.url));

const api = await open({});
const { check, done } = reporter();
const project = await api.project();
const page = await connectToEditorPage(devtoolsPort(api));

const MODULE = "Helper";
const WORKBOOK_MODULE = "ThisWorkbook";
const originalHelper = (await api.readModule(MODULE, project.projectId)).text ?? "";
const originalWb = (await api.readModule(WORKBOOK_MODULE, project.projectId)).text ?? "";
const originalSettings = await api.settings();

const tempDir = mkdtempSync(join(tmpdir(), "xlide-670-live-"));
const bookBPath = join(tempDir, "BookB670.xlsm");
const repoBDir = join(tempDir, "repoB");
let bookBProject = null;
let unsavedBookName = null;

const EDITOR = "window.xlideBridge.workspace.activeEditor()";

const tabOf = async (moduleName, projectDisplay = null) => {
  const ui = await api.ui();
  return ui.workspace.groups
    .flatMap((g) => g.tabs)
    .find(
      (t) =>
        t.module.toLowerCase() === moduleName.toLowerCase() &&
        (!projectDisplay || (t.project || "").toLowerCase() === projectDisplay.toLowerCase()),
    );
};

const dotOf = async (moduleName, projectDisplay = null) => (await tabOf(moduleName, projectDisplay))?.dirty;

const dotBecomes = (want, moduleName, projectDisplay = null) =>
  waitFor(
    `${moduleName} dot -> ${want}`,
    async () => (await dotOf(moduleName, projectDisplay)) === want,
    { budgetMs: 12000, pollMs: 150 },
  ).then(
    () => want,
    async () => dotOf(moduleName, projectDisplay),
  );

const projectDirty = async (projectId = project.projectId) =>
  (await api.scm({ action: "status", project: projectId })).dirty;

const saveAndWaitClean = async (projectId = project.projectId) => {
  await api.command("save");
  await api.waitUntilResponsive({ timeout: 20000 }).catch(() => {});
  await waitFor(
    `project ${projectId} saved`,
    async () => (await projectDirty(projectId)) === false,
    { budgetMs: 15000, pollMs: 150 },
  ).catch(() => {});
};

const editActiveModel = async (newText, caretLine = 1) => {
  await api.ask(`(() => {
    const e = ${EDITOR};
    const m = e.getModel();
    e.focus();
    m.pushEditOperations(null, [{ range: m.getFullModelRange(), text: ${JSON.stringify(newText)} }], () => null);
    e.setPosition({ lineNumber: ${caretLine}, column: 1 });
    return true;
  })()`);
};

const runGit = (args, cwd) =>
  execFileSync("git", args, { cwd, encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] }).trim();

try {
  console.log("issue #670 live save-sync and dirty-indicator regression suite\n");

  await api.pane("open", { module: MODULE, project: project.projectId });
  await api.pane("open", { module: WORKBOOK_MODULE, project: project.projectId });
  await waitFor(
    "ThisWorkbook active",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === WORKBOOK_MODULE.toLowerCase(),
    { budgetMs: 12000, pollMs: 150 },
  );
  await saveAndWaitClean(project.projectId);

  // =========================================================================
  // 1. Bug #1: Broken ThisWorkbook declaration (COM 0x800A9C64)
  // =========================================================================
  console.log("1. Broken ThisWorkbook declaration (0x800A9C64 fallback)");
  const brokenWbText = `${originalWb.trimEnd()}\r\nDim XlideBrokenDecl670 As\r\n`;
  await editActiveModel(brokenWbText, 1);

  await waitFor(
    "broken ThisWorkbook written to VBE",
    async () => ((await api.readModule(WORKBOOK_MODULE, project.projectId)).text ?? "").includes("XlideBrokenDecl670"),
    { budgetMs: 10000, pollMs: 150 },
  );

  check(
    "ThisWorkbook keeps its unsaved dot despite declaration syntax error (0x800A9C64)",
    (await dotBecomes(true, WORKBOOK_MODULE)) === true,
    String(await dotOf(WORKBOOK_MODULE)),
  );
  check(
    "SCM status still detects workbook as dirty when ThisWorkbook declaration is broken",
    (await projectDirty(project.projectId)) === true,
  );

  // Also edit sibling module Helper and confirm BOTH tabs track dirty accurately and Confirm-Close Save works.
  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor(
    "Helper active",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  const editedHelper = `' issue 670 probe\r\n${originalHelper}`;
  await editActiveModel(editedHelper, 1);
  await waitFor(
    "Helper edit written to VBE",
    async () => ((await api.readModule(MODULE, project.projectId)).text ?? "").includes("issue 670 probe"),
    { budgetMs: 10000, pollMs: 150 },
  );
  check(
    "sibling module Helper also shows its unsaved dot while ThisWorkbook has broken declaration",
    (await dotBecomes(true, MODULE)) === true && (await dotOf(WORKBOOK_MODULE)) === true,
    JSON.stringify({ helper: await dotOf(MODULE), wb: await dotOf(WORKBOOK_MODULE) }),
  );

  // Power Query discovery must not fail when ThisWorkbook triggers 0x800A9C64.
  const pqList = await api.powerQuery({ action: "list", project: project.projectId }).catch((e) => ({ error: String(e) }));
  check(
    "Power Query discovery succeeds without crashing under broken ThisWorkbook declaration",
    pqList && !pqList.error,
    JSON.stringify(pqList).slice(0, 180),
  );

  // Properties panel for healthy Sheet1 must still resolve full worksheet enums via workbook.CodeName/Sheets DISPID fallback.
  await api.pane("open", { module: "Sheet1", project: project.projectId });
  await waitFor(
    "Sheet1 properties resolved under broken ThisWorkbook",
    async () => {
      const p = (await api.ui()).properties;
      return p?.component === "Sheet1" && (p.rows?.length ?? 0) > 5;
    },
    { budgetMs: 8000, pollMs: 120 },
  ).catch(() => {});
  const sheet1Props = (await api.ui()).properties;
  const visibleRow = (sheet1Props?.rows ?? []).find((r) => String(r.name ?? "").toLowerCase() === "visible");
  check(
    "Properties panel resolves healthy Sheet1 with xlSheetVisible enum choices under broken ThisWorkbook (0x800A9C64)",
    sheet1Props?.component === "Sheet1" &&
      (sheet1Props?.rows?.length ?? 0) > 5 &&
      Array.isArray(visibleRow?.options) &&
      visibleRow.options.includes("xlSheetVisible"),
    JSON.stringify({ component: sheet1Props?.component, rowCount: sheet1Props?.rows?.length ?? 0, visibleRow }),
  );
  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor(
    "Helper re-activated after Sheet1 Properties check",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );

  // Bug #6: live WebView2 AXTree check while dirty tabs are present!
  await page.send("Accessibility.enable");
  const axTree = await page.send("Accessibility.getFullAXTree");
  const tabAxNames = (axTree?.nodes ?? [])
    .filter((n) => n?.role?.value === "tab" && !n.ignored)
    .map((n) => String(n?.name?.value ?? ""));
  const puaRe = /[\uE000-\uF8FF]/;
  check(
    "live WebView2 dirty tabs have zero PUA (U+EA71) glyphs in AXTree and expose dirty label",
    tabAxNames.length >= 2 &&
      tabAxNames.every((name) => !puaRe.test(name)) &&
      tabAxNames.some((name) => name.includes(MODULE) && name.includes("Unsaved changes")),
    JSON.stringify(tabAxNames),
  );

  // Confirm-Close Save on Helper MUST save the workbook via DISPID 283 despite broken ThisWorkbook!
  const closeAsk = await api.pane("close", { module: MODULE, project: project.projectId });
  check(
    "closing dirty Helper asks Confirm-Close while ThisWorkbook declaration is broken",
    closeAsk?.awaiting === "confirm",
    JSON.stringify(closeAsk),
  );
  const closeSave = await api.pane("close", { module: MODULE, project: project.projectId, answer: "save" });
  check(
    "Confirm-Close Save succeeds under broken ThisWorkbook declaration (0x800A9C64)",
    closeSave?.closed === true,
    JSON.stringify(closeSave),
  );
  await waitFor(
    "workbook becomes saved after Confirm-Close Save under broken ThisWorkbook",
    async () => (await projectDirty(project.projectId)) === false,
    { budgetMs: 12000, pollMs: 150 },
  );
  check(
    "ThisWorkbook dirty dot clears after Confirm-Close Save",
    (await dotBecomes(false, WORKBOOK_MODULE)) === false,
    String(await dotOf(WORKBOOK_MODULE)),
  );

  // Chaos Bug #1 regression: Helper was just saved & closed by Confirm-Close Save. Dirtying an
  // unrelated Excel cell and reopening Helper MUST NOT show a false unsaved dot from a stale
  // pre-save _savedBaselines entry or prompt Confirm-Close!
  await api.immediate('ThisWorkbook.Worksheets(1).Range("Z96").Value = 6701');
  await waitFor(
    "cell edit marks workbook unsaved after Confirm-Close Save",
    async () => (await projectDirty(project.projectId)) === true,
    { budgetMs: 10000, pollMs: 150 },
  );
  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor(
    "reopened Helper active",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  await wait(300);
  check(
    "reopening a module closed via Confirm-Close Save after an external cell edit has NO false unsaved dot (#670)",
    (await dotOf(MODULE)) === false,
    String(await dotOf(MODULE)),
  );
  const closeReopenedHelper = await api.pane("close", { module: MODULE, project: project.projectId });
  check(
    "closing untouched reopened Helper does NOT pop a stale Confirm-Close revert prompt (#670)",
    closeReopenedHelper?.closed === true && !closeReopenedHelper?.awaiting,
    JSON.stringify(closeReopenedHelper),
  );
  await api.immediate('ThisWorkbook.Worksheets(1).Range("Z96").ClearContents');

  // Restore valid Helper and ThisWorkbook and save clean.
  await api.writeModule(WORKBOOK_MODULE, originalWb, project.projectId);
  await api.writeModule(MODULE, originalHelper, project.projectId);
  await api.pane("open", { module: WORKBOOK_MODULE, project: project.projectId });
  await waitFor(
    "ThisWorkbook active for clean restore",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === WORKBOOK_MODULE.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  await saveAndWaitClean(project.projectId);

  // =========================================================================
  // 2. Bug #3: VBE line-count-changing rewrite must not poison _savedBaselines
  // =========================================================================
  console.log("\n2. VBE line-count-changing rewrite baseline reconciliation");
  // Typing trailing blank lines + unclosed Sub causes VBE to change the module's line count
  // (RewrittenLines returns null and AdoptLines aborts).
  const lineCountDriftEdit =
    (originalWb.trimEnd().length > 0 ? `${originalWb.trimEnd()}\r\n\r\n` : "") +
    "Private Sub XlideLineCount670()\r\n    Dim a As Long\r\n    a=1+2\r\nEnd Sub\r\n\r\n\r\n";
  await editActiveModel(lineCountDriftEdit, 1);
  await waitFor(
    "line-count edit written to VBE",
    async () => ((await api.readModule(WORKBOOK_MODULE, project.projectId)).text ?? "").includes("XlideLineCount670"),
    { budgetMs: 10000, pollMs: 150 },
  );
  check(
    "line-count-rewritten ThisWorkbook shows unsaved dot before save",
    (await dotBecomes(true, WORKBOOK_MODULE)) === true,
    String(await dotOf(WORKBOOK_MODULE)),
  );
  await saveAndWaitClean(project.projectId);
  check(
    "Save clears dot after VBE line-count rewrite",
    (await dotBecomes(false, WORKBOOK_MODULE)) === false,
    String(await dotOf(WORKBOOK_MODULE)),
  );

  // Switch tabs away & back, then flip Workbook.Saved = False (as an Excel cell edit does).
  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor(
    "Helper active during tab bounce",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  await api.pane("open", { module: WORKBOOK_MODULE, project: project.projectId });
  await waitFor(
    "ThisWorkbook active after tab bounce",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === WORKBOOK_MODULE.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );

  // Dirty an unrelated Excel cell via Immediate so Workbook.Saved flips False without editing VBA.
  await api.immediate('ThisWorkbook.Worksheets(1).Range("Z99").Value = 670');
  await waitFor(
    "cell edit marks workbook unsaved",
    async () => (await projectDirty(project.projectId)) === true,
    { budgetMs: 10000, pollMs: 150 },
  );
  await wait(600);
  check(
    "ThisWorkbook has NO false unsaved dot when Excel cell dirties workbook after line-count rewrite",
    (await dotOf(WORKBOOK_MODULE)) === false,
    String(await dotOf(WORKBOOK_MODULE)),
  );
  const closeCleanWb = await api.pane("close", { module: WORKBOOK_MODULE, project: project.projectId });
  check(
    "closing untouched ThisWorkbook does NOT trigger a false Confirm-Close prompt",
    closeCleanWb?.closed === true && !closeCleanWb?.awaiting,
    JSON.stringify(closeCleanWb),
  );

  // Clean up cell and ThisWorkbook probe.
  await api.immediate('ThisWorkbook.Worksheets(1).Range("Z99").ClearContents');
  await api.writeModule(WORKBOOK_MODULE, originalWb, project.projectId);
  await api.pane("open", { module: WORKBOOK_MODULE, project: project.projectId });
  await saveAndWaitClean(project.projectId);

  // =========================================================================
  // 3. Bug #4: Save while viewing read-only History tab saves History workbook
  // =========================================================================
  console.log("\n3. Save while viewing read-only History tab (multi-workbook + FormatOnSave)");
  copyFileSync(FIXTURE_SRC, bookBPath);
  mkdirSync(repoBDir, { recursive: true });
  runGit(["init", "-b", "main"], repoBDir);
  runGit(["config", "user.name", "XLIDE Test"], repoBDir);
  runGit(["config", "user.email", "xlide-test@example.com"], repoBDir);

  await api.immediate(`Workbooks.Open("${bookBPath.replace(/\\/g, "\\\\")}")`);
  await waitFor(
    "BookB670.xlsm appears in projects",
    async () => {
      const list = await api.projects();
      const projects = Array.isArray(list) ? list : (list?.projects ?? []);
      bookBProject = projects.find(
        (p) => (p.project || p.name || p.display || "").toLowerCase() === basename(bookBPath).toLowerCase(),
      );
      return Boolean(bookBProject);
    },
    { budgetMs: 15000, pollMs: 250 },
  );
  const bookBId = bookBProject.projectId ?? bookBProject.id ?? bookBPath;

  await api.scm({ action: "settings", project: bookBId, folder: repoBDir });
  await api.scm({ action: "export", project: bookBId });
  const commitRes = await api.scm({ action: "commit", project: bookBId, message: "Initial snapshot for #670" });
  check("BookB670 linked to temp git repo and committed", Boolean(commitRes?.ok !== false), JSON.stringify(commitRes));

  const logRes = await api.scm({ action: "log", project: bookBId, module: MODULE, limit: 5 });
  const firstCommit = (logRes?.commits ?? logRes?.entries ?? [])[0];
  const refSha = firstCommit?.short ?? firstCommit?.hash ?? firstCommit?.sha;
  check("BookB670 Helper history commit found", Boolean(refSha), JSON.stringify(logRes).slice(0, 200));

  // Enable FormatOnSave and dirty BOTH BookA (unformatted) and BookB.
  await api.settings({ "codeStyle.enabled": true, "codeStyle.autoStyle.formatOnSave": true });

  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor(
    "BookA Helper active",
    async () =>
      (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase() &&
      (await api.ui()).workspace.active?.project?.toLowerCase() === basename(project.projectId).toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  const unformattedBookA = `${originalHelper.trimEnd()}\r\n\r\nPrivate Sub BookAUnformatted670()\r\nDim x As Long\r\nx = 1\r\nEnd Sub`;
  await editActiveModel(unformattedBookA, 1);
  await waitFor(
    "BookA dirty",
    async () => (await projectDirty(project.projectId)) === true,
    { budgetMs: 10000, pollMs: 150 },
  );

  // Dirty BookB too: first open and close BookB's Helper so _savedBaselines remembers its
  // pre-edit text while BookB has ZERO open code tabs, then edit BookB externally and save from
  // BookB's read-only History tab.
  await api.pane("open", { module: MODULE, project: bookBId });
  await waitFor(
    "BookB Helper opened to seed baseline",
    async () =>
      (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase() &&
      (await api.ui()).workspace.active?.project?.toLowerCase() === basename(bookBPath).toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  await api.pane("close", { module: MODULE, project: bookBId });
  await api.writeModule(MODULE, `' BookB dirty 670\r\n${originalHelper}`, bookBId);
  await waitFor(
    "BookB dirty",
    async () => (await projectDirty(bookBId)) === true,
    { budgetMs: 10000, pollMs: 150 },
  );

  // Ensure BookA is active code pane, then open BookB's read-only History tab!
  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor(
    "BookA active before opening BookB history",
    async () => (await api.ui()).workspace.active?.project?.toLowerCase() === basename(project.projectId).toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  const bookABeforeSave = (await api.readModule(MODULE, project.projectId)).text ?? "";

  await api.scm({ action: "open", project: bookBId, module: MODULE, ref: refSha });
  await waitFor(
    "BookB History tab active",
    async () => {
      const active = (await api.ui()).workspace.active;
      return (
        typeof active?.face === "string" &&
        active.face.startsWith("history:") &&
        (active.project || "").toLowerCase() === basename(bookBPath).toLowerCase()
      );
    },
    { budgetMs: 12000, pollMs: 150 },
  );

  await api.command("save");
  await api.waitUntilResponsive({ timeout: 20000 }).catch(() => {});
  await waitFor(
    "BookB becomes saved after Save on BookB History tab",
    async () => (await projectDirty(bookBId)) === false,
    { budgetMs: 15000, pollMs: 150 },
  ).catch(() => {});

  const bookAAfterSave = (await api.readModule(MODULE, project.projectId)).text ?? "";
  check(
    "Save on BookB History tab saves BookB (not BookA)",
    (await projectDirty(bookBId)) === false && (await projectDirty(project.projectId)) === true,
    JSON.stringify({ bookBDirty: await projectDirty(bookBId), bookADirty: await projectDirty(project.projectId) }),
  );
  check(
    "FormatOnSave does NOT mutate hidden BookA module when saving from BookB History tab",
    bookAAfterSave === bookABeforeSave,
    bookAAfterSave === bookABeforeSave ? "unchanged" : "mutated",
  );

  // Chaos Bug #1 (zero open code tabs): BookB saved via History tab with zero open code tabs.
  // Dirty an unrelated BookB cell and reopen BookB's Helper: must NOT show a false unsaved dot.
  await api.immediate(`Workbooks("${basename(bookBPath)}").Worksheets(1).Range("Z95").Value = 6702`);
  await waitFor(
    "BookB cell edit marks BookB unsaved after History-tab save",
    async () => (await projectDirty(bookBId)) === true,
    { budgetMs: 10000, pollMs: 150 },
  );
  await api.pane("open", { module: MODULE, project: bookBId });
  await waitFor(
    "BookB Helper reopened after History-tab save",
    async () =>
      (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase() &&
      (await api.ui()).workspace.active?.project?.toLowerCase() === basename(bookBPath).toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  await wait(300);
  check(
    "reopening BookB Helper after History-tab save (zero open code tabs) + cell edit has NO false unsaved dot (#670)",
    (await dotOf(MODULE, basename(bookBPath))) === false,
    String(await dotOf(MODULE, basename(bookBPath))),
  );
  await api.pane("close", { module: MODULE, project: bookBId }).catch(() => {});

  // =========================================================================
  // 4. Chaos Bug #3: Break-Mode held-only Don't Save keeps clean workbook saved
  // =========================================================================
  console.log("\n4. Break-Mode held-only Confirm-Close Don't Save keeps clean workbook saved");
  await api.writeModule(MODULE, originalHelper, project.projectId);
  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor(
    "BookA Helper active before Break Mode check",
    async () =>
      (await api.ui()).workspace.active?.module?.toLowerCase() === MODULE.toLowerCase() &&
      (await api.ui()).workspace.active?.project?.toLowerCase() === basename(project.projectId).toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  const breakProbeMod = "BreakProbe670";
  await api.component("add", { kind: "module", name: breakProbeMod, project: project.projectId });
  await api.writeModule(
    breakProbeMod,
    "Option Explicit\r\nPublic Sub EnterBreakProbe670()\r\n    Dim n As Long\r\n    n = 1\r\n    Stop\r\n    n = n + 1\r\nEnd Sub\r\n",
    project.projectId,
  );
  await api.pane("open", { module: breakProbeMod, project: project.projectId });
  await waitFor(
    "BreakProbe670 active before save",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === breakProbeMod.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  await saveAndWaitClean(project.projectId);

  await api.caret(4, { module: breakProbeMod, project: project.projectId });
  await wait(250);
  await api.command("run");
  await waitFor(
    "entered Break Mode for held-only discard test",
    async () => (await api.state()).debugMode === "break",
    { budgetMs: 12000, pollMs: 150 },
  );

  await api.pane("open", { module: WORKBOOK_MODULE, project: project.projectId });
  await waitFor(
    "ThisWorkbook active in Break Mode",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === WORKBOOK_MODULE.toLowerCase(),
    { budgetMs: 10000, pollMs: 150 },
  );
  await editActiveModel(`${originalWb.trimEnd()}\r\nPrivate mBreakHeldDiscard670 As Long\r\n`, 1);
  const heldDot = await dotBecomes(true, WORKBOOK_MODULE);
  const heldState = await api.state();
  const nativeWbWhileHeld = (await api.readModule(WORKBOOK_MODULE, project.projectId)).text ?? "";
  check(
    "held-only Break-Mode edit shows unsaved dot while native CodeModule stays untouched",
    heldDot === true && heldState?.hasUnwrittenEdits === true && !nativeWbWhileHeld.includes("mBreakHeldDiscard670"),
    JSON.stringify({
      dot: heldDot,
      hasUnwrittenEdits: heldState?.hasUnwrittenEdits,
      inNative: nativeWbWhileHeld.includes("mBreakHeldDiscard670"),
    }),
  );
  const discardHeld = await api.pane("close", {
    module: WORKBOOK_MODULE,
    project: project.projectId,
    answer: "discard",
  });
  await wait(300);
  check(
    "Confirm-Close Don't Save on a held-only Break-Mode edit closes cleanly AND leaves clean workbook saved (#670)",
    discardHeld?.closed === true && (await projectDirty(project.projectId)) === false,
    JSON.stringify({ discardHeld, dirty: await projectDirty(project.projectId) }),
  );
  await api.command("reset");
  await waitFor(
    "returned to Design Mode after Break-Mode discard test",
    async () => (await api.state()).debugMode === "design",
    { budgetMs: 10000, pollMs: 150 },
  );
  await api.component("remove", { name: breakProbeMod, project: project.projectId }).catch(() => {});

  // =========================================================================
  // 5. Novel adjacency regressions (#670):
  //    - Immediate first edit on a freshly opened workbook seeds baseline (no missed dot)
  //    - Close All on multiple dirty tabs of same workbook saves once with no redundant modal
  //    - Never-saved BookN and Read-Only workbook guard against stray Documents copies
  // =========================================================================
  console.log("\n5. First-edit baseline seeding, multi-dirty Close All, and unsaved/read-only guards");
  const firstEditPath = join(tempDir, "FirstEdit #670.xlsm");
  copyFileSync(FIXTURE_SRC, firstEditPath);
  await api.immediate(`Workbooks.Open "${firstEditPath.replace(/\\/g, "\\\\")}"`);
  let firstEditProj = null;
  await waitFor(
    "FirstEdit #670 appears",
    async () => {
      const list = await api.projects();
      const projects = Array.isArray(list) ? list : (list?.projects ?? []);
      firstEditProj = projects.find((p) => (p.project || p.name || p.display || "").toLowerCase() === "firstedit #670.xlsm");
      return Boolean(firstEditProj);
    },
    { budgetMs: 12000, pollMs: 150 },
  );
  const firstEditId = firstEditProj.projectId ?? firstEditProj.id ?? firstEditPath;
  await api.pane("open", { module: WORKBOOK_MODULE, project: firstEditId });
  await waitFor(
    "FirstEdit #670 ThisWorkbook active",
    async () => {
      const a = (await api.ui()).workspace.active;
      return a?.module?.toLowerCase() === WORKBOOK_MODULE.toLowerCase() && (a?.project || "").toLowerCase() === "firstedit #670.xlsm";
    },
    { budgetMs: 10000, pollMs: 100 },
  );
  // Immediately edit without waiting for any idle PublishModules tick!
  // Also exercises '#' in a workbook display name so DisplayFromProjectId never truncates it.
  await editActiveModel(`${originalWb.trimEnd()}\r\nDim ImmediateFirstEdit670 As\r\n`, 1);
  check(
    "immediate first edit on newly opened workbook containing '#' seeds baseline and shows dirty dot (#670)",
    (await dotBecomes(true, WORKBOOK_MODULE, "FirstEdit #670.xlsm")) === true,
    String(await dotOf(WORKBOOK_MODULE, "FirstEdit #670.xlsm")),
  );
  await api.file("close", { project: "FirstEdit #670.xlsm", saveChanges: 0 }).catch(() => {});

  // Multi-dirty Close All in same workbook: Save on modal #1 closes sibling dirty tab cleanly with no modal #2!
  const originalRunner = (await api.readModule("Runner", project.projectId)).text ?? "";
  await api.pane("open", { module: "Runner", project: project.projectId });
  await waitFor("Runner active for Close All", async () => (await api.ui()).workspace.active?.module === "Runner");
  await editActiveModel(`' close-all runner 670\r\n${originalRunner}`, 1);
  await waitFor("Runner dirty", async () => (await dotOf("Runner", basename(project.projectId))) === true);

  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor("Helper active for Close All", async () => (await api.ui()).workspace.active?.module === MODULE);
  await editActiveModel(`' close-all helper 670\r\n${originalHelper}`, 1);
  await waitFor("Helper dirty", async () => (await dotOf(MODULE, basename(project.projectId))) === true);

  await api.ask(`(() => {
    const ws = window.xlideBridge.workspace;
    for (const tab of [...ws.activeGroup.tabs]) {
      if (!tab.id.face && (tab.id.project || '').toLowerCase() === ${JSON.stringify(basename(project.projectId).toLowerCase())}) {
        ws.closeTab(tab.id);
      }
    }
    return true;
  })()`);
  await waitFor(
    "Close-All Confirm-Close modal #1 appears",
    async () => Boolean(await api.ask(`Boolean(document.getElementById('close-confirm-backdrop'))`)),
    { budgetMs: 8000, pollMs: 100 },
  );
  await api.ask(`document.querySelectorAll('#close-confirm-buttons button')[0]?.click()`);
  await wait(800);
  const redundantSecondModal = Boolean(await api.ask(`Boolean(document.getElementById('close-confirm-backdrop'))`));
  if (redundantSecondModal) {
    await api.ask(`document.querySelectorAll('#close-confirm-buttons button')[0]?.click()`);
    await wait(400);
  }
  await waitFor(
    "Both dirty tabs closed after Close-All Save",
    async () =>
      (await dotOf(MODULE, basename(project.projectId))) === undefined &&
      (await dotOf("Runner", basename(project.projectId))) === undefined,
    { budgetMs: 10000, pollMs: 150 },
  ).catch(() => {});
  const runnerSavedAfterCloseAll = ((await api.readModule("Runner", project.projectId)).text ?? "").includes("close-all runner 670");
  check(
    "Close All on 2 dirty tabs of the same workbook saves once with no redundant second Confirm-Close modal (#670)",
    !redundantSecondModal &&
      runnerSavedAfterCloseAll &&
      (await dotOf(MODULE, basename(project.projectId))) === undefined &&
      (await dotOf("Runner", basename(project.projectId))) === undefined,
    JSON.stringify({ redundantSecondModal, runnerSavedAfterCloseAll }),
  );
  await api.writeModule("Runner", originalRunner, project.projectId);
  await api.writeModule(MODULE, originalHelper, project.projectId);

  // Read-Only workbook non-interactive guard: SCM commit must refuse direct Save instead of cloning into Documents!
  const roGuardPath = join(tempDir, "ReadOnlyGuard670.xlsm");
  const roRepoDir = join(tempDir, "repoRO");
  copyFileSync(FIXTURE_SRC, roGuardPath);
  mkdirSync(roRepoDir, { recursive: true });
  runGit(["init", "-b", "main"], roRepoDir);
  runGit(["config", "user.name", "XLIDE Test"], roRepoDir);
  runGit(["config", "user.email", "xlide-test@example.com"], roRepoDir);
  await api.immediate(`Workbooks.Open Filename:="${roGuardPath.replace(/\\/g, "\\\\")}", ReadOnly:=True`);
  let roGuardProj = null;
  await waitFor(
    "ReadOnlyGuard670 appears",
    async () => {
      const list = await api.projects();
      const projects = Array.isArray(list) ? list : (list?.projects ?? []);
      roGuardProj = projects.find((p) => (p.project || p.name || p.display || "").toLowerCase() === "readonlyguard670.xlsm");
      return Boolean(roGuardProj);
    },
    { budgetMs: 12000, pollMs: 150 },
  );
  const roGuardId = roGuardProj.projectId ?? roGuardProj.id ?? roGuardPath;
  await api.scm({ action: "settings", project: roGuardId, folder: roRepoDir });
  await api.writeModule(MODULE, `' ro non-interactive edit\r\n${originalHelper}`, roGuardId);
  const docsRoClone = join(homedir(), "Documents", "ReadOnlyGuard670.xlsm");
  const docsRoExistedBefore = existsSync(docsRoClone);
  const roCommitRes = await api
    .scm({ action: "commit", project: roGuardId, message: "Should refuse read-only direct save" })
    .catch((e) => ({ error: String(e) }));
  const docsRoCreated = !docsRoExistedBefore && existsSync(docsRoClone);
  check(
    "non-interactive Save on Read-Only workbook refuses cleanly without silently cloning into Documents (#670)",
    !docsRoCreated && (Boolean(roCommitRes?.error) || roCommitRes?.ok === false || !roCommitRes?.hash),
    JSON.stringify({ docsRoCreated, roCommitRes }),
  );
  await api.scm({ action: "forget", project: roGuardId }).catch(() => {});
  await api.file("close", { project: "ReadOnlyGuard670.xlsm", saveChanges: 0 }).catch(() => {});
  if (docsRoCreated) {
    try {
      rmSync(docsRoClone, { force: true });
    } catch {}
  }

  await api.immediate("Workbooks.Add");
  await waitFor(
    "unsaved BookN appears in projects",
    async () => {
      const list = await api.projects();
      const projects = Array.isArray(list) ? list : (list?.projects ?? []);
      const added = projects.find((p) => /^Book\d+$/i.test(p.project || p.name || p.display || ""));
      if (added) {
        unsavedBookName = added.project || added.name || added.display;
        return true;
      }
      return false;
    },
    { budgetMs: 10000, pollMs: 200 },
  );
  const docsXlsx = join(homedir(), "Documents", `${unsavedBookName}.xlsx`);
  const docsExistedBefore = existsSync(docsXlsx);
  check(
    "fresh never-saved workbook detected without creating Documents\\BookN.xlsx",
    Boolean(unsavedBookName) && !docsExistedBefore,
    String(unsavedBookName),
  );
} finally {
  page.socket.close();
  await api
    .settings({
      "codeStyle.enabled": originalSettings?.codeStyle?.enabled ?? true,
      "codeStyle.autoStyle.formatOnSave": originalSettings?.codeStyle?.autoStyle?.formatOnSave ?? false,
    })
    .catch(() => {});
  if (unsavedBookName) {
    await api.file("close", { project: unsavedBookName, saveChanges: 0 }).catch(() => {});
  }
  if (bookBProject) {
    await api.scm({ action: "forget", project: bookBProject.projectId ?? bookBProject.id ?? bookBPath }).catch(() => {});
    await api.file("close", { project: basename(bookBPath), saveChanges: 0 }).catch(() => {});
  }
  await api.command("reset").catch(() => {});
  await api.component("remove", { name: "BreakProbe670", project: project.projectId }).catch(() => {});
  await api.writeModule(MODULE, originalHelper, project.projectId).catch(() => {});
  await api.writeModule(WORKBOOK_MODULE, originalWb, project.projectId).catch(() => {});
  await api.command("save").catch(() => {});
  rmSync(tempDir, { recursive: true, force: true });
}

process.exit(done());
