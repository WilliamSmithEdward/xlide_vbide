/*
 * A code tab's unsaved dot, around a save (including rendered CSS visibility, #658).
 *
 * The dot is not Excel's Saved flag: that flag never goes back when an edit is undone to the
 * saved text. So the host keeps each module's text from the last moment the project read as
 * saved, and the dot is "the project is unsaved AND this module's text differs from that".
 * The whole thing rests on the kept text being the SAVED text, and it once was not: typing
 * reaches the editor at once and the module a pause later, the project still reads as saved in
 * between, and the kept text was taken from the editor in that gap. The first edit after a save
 * then showed no dot, and putting the text back to what was saved showed one (2026-11-28).
 *
 * Issue #658 also revealed that checking only the JS `tab.dirty` flag missed an unlayered
 * Monaco codicon.css cascade override that left `.tab-dirty` rendered on screen (`display: block`
 * at 16px beside `.tab-close`) on clean saved tabs. This suite verifies both host dirty state
 * AND actual rendered DOM visibility (`getComputedStyle`) across:
 *   - Helper: first edit after save, undo back to saved text, second edit, and save
 *   - ThisWorkbook: edit + Ctrl+S / toolbar Save button + VBE spacing rewrite (`adoptLines`)
 *     remaining clean with zero post-save re-dirty bounce
 *
 * Run against the debug fixture:
 *   node tools\harness\unsaved-dot.mjs
 */

import { open, reporter, wait, waitFor } from "./xlide-api.mjs";
import { connectToEditorPage, devtoolsPort, pageKeyboard, plainTyping } from "./page-keys.mjs";

const api = await open({});
const { check, done } = reporter();
const project = await api.project();
const MODULE = "Helper";
const WORKBOOK_MODULE = "ThisWorkbook";

const original = (await api.readModule(MODULE, project.projectId)).text ?? "";
const originalWb = (await api.readModule(WORKBOOK_MODULE, project.projectId)).text ?? "";
const page = await connectToEditorPage(devtoolsPort(api));
const keys = pageKeyboard(page);
const restoreTyping = await plainTyping(api);

const EDITOR = "window.xlideBridge.workspace.activeEditor()";
const dot = async (moduleName = MODULE) =>
  (await api.ui()).workspace.groups
    .flatMap((group) => group.tabs)
    .find((tab) => tab.module.toLowerCase() === moduleName.toLowerCase())?.dirty;
const dotDom = async (moduleName = MODULE) => {
  const answer = await api.ask(`(() => {
    const tab = [...document.querySelectorAll('.tab')].find(
      (el) => (el.dataset.module || '').toLowerCase() === ${JSON.stringify(moduleName.toLowerCase())}
    );
    if (!tab) return JSON.stringify({ found: false });
    const dotEl = tab.querySelector('.tab-dirty');
    const closeEl = tab.querySelector('.tab-close');
    const dcs = dotEl ? getComputedStyle(dotEl) : null;
    const ccs = closeEl ? getComputedStyle(closeEl) : null;
    return JSON.stringify({
      found: true,
      hasDirtyClass: tab.classList.contains('dirty'),
      dotHiddenAttr: dotEl ? dotEl.hidden : null,
      dotDisplay: dcs ? dcs.display : null,
      dotFontSize: dcs ? dcs.fontSize : null,
      dotWidth: dotEl ? dotEl.getBoundingClientRect().width : null,
      closeDisplay: ccs ? ccs.display : null,
      closeFontSize: ccs ? ccs.fontSize : null,
    });
  })()`);
  return typeof answer === "string" ? JSON.parse(answer) : answer;
};
const projectUnsaved = async () => (await api.scm({ action: "status", project: project.projectId })).dirty;
const firstLine = async () => {
  const answer = await api.ask(`JSON.stringify({ value: ${EDITOR}.getModel().getLineContent(1) })`);
  return (typeof answer === "string" ? JSON.parse(answer) : answer).value;
};
const moduleFirstLine = async (moduleName = MODULE) =>
  ((await api.readModule(moduleName, project.projectId)).text ?? "").split(/\r?\n/)[0];

/** Waits for the dot to read `want`, and answers what it read last. */
const dotBecomes = (want, moduleName = MODULE) =>
  waitFor(`the dot on ${moduleName} to be ${want}`, async () => (await dot(moduleName)) === want, {
    budgetMs: 10000,
    pollMs: 150,
  }).then(() => want, async () => dot(moduleName));

/** Saves via host command and waits for the project to read as saved. */
const save = async () => {
  await api.command("save");
  await api.waitUntilResponsive({ timeout: 20000 }).catch(() => {});
  await waitFor("the project to read as saved", async () => (await projectUnsaved()) === false, {
    budgetMs: 15000,
    pollMs: 150,
  }).catch(() => {});
};

/** Clicks the toolbar Save (floppy disk) button in the editor DOM. */
const clickToolbarSave = async () => {
  const clicked = await api.ask(`(() => {
    const btn = document.querySelector('button.toolbar-button[data-command="save"]');
    if (!btn || btn.disabled) return false;
    btn.click();
    return true;
  })()`);
  await api.waitUntilResponsive({ timeout: 20000 }).catch(() => {});
  await waitFor("toolbar Save to clean the project", async () => (await projectUnsaved()) === false, {
    budgetMs: 15000,
    pollMs: 150,
  }).catch(() => {});
  return Boolean(clicked);
};

try {
  console.log("the unsaved dot, around a save\n");

  await api.pane("open", { module: MODULE, project: project.projectId });
  await waitFor("the module to be on screen", async () => (await api.ui()).workspace.active?.module === MODULE, {
    budgetMs: 15000,
    pollMs: 250,
  });
  const wasFirst = await firstLine();

  await save();
  check("after a save the project reads as saved", (await projectUnsaved()) === false);
  check("and the tab carries no dot", (await dotBecomes(false)) === false, String(await dot()));
  const cleanDom = await dotDom(MODULE);
  check(
    "clean tab hides .tab-dirty in computed CSS and keeps .tab-close visible at 13px (#658)",
    cleanDom.found === true &&
      cleanDom.hasDirtyClass === false &&
      cleanDom.dotHiddenAttr === true &&
      cleanDom.dotDisplay === "none" &&
      cleanDom.dotWidth === 0 &&
      cleanDom.closeDisplay !== "none" &&
      cleanDom.closeFontSize === "13px",
    JSON.stringify(cleanDom),
  );

  // ---- the first edit after the save ----
  await api.ask(`(() => { const e = ${EDITOR}; e.focus(); e.setPosition({ lineNumber: 1, column: 1 }); return 1; })()`);
  await wait(200);
  await keys.press("'");
  check("a key typed goes into the editor", (await firstLine()) === `'${wasFirst}`, JSON.stringify(await firstLine()));
  const written = await waitFor(
    "the key to reach the module",
    async () => (await moduleFirstLine()) === `'${wasFirst}`,
    { budgetMs: 10000, pollMs: 200 },
  ).then(() => true, () => false);
  check("and into the project's module", written, JSON.stringify(await moduleFirstLine()));
  check("which leaves the project unsaved", (await projectUnsaved()) === true);
  check("the first edit after a save shows the dot", (await dotBecomes(true)) === true, String(await dot()));
  const dirtyDom = await dotDom(MODULE);
  check(
    "dirty tab renders 9px .tab-dirty and hides .tab-close in its slot (#658)",
    dirtyDom.found === true &&
      dirtyDom.hasDirtyClass === true &&
      dirtyDom.dotHiddenAttr === false &&
      dirtyDom.dotDisplay !== "none" &&
      dirtyDom.dotFontSize === "9px" &&
      dirtyDom.dotWidth > 0 &&
      dirtyDom.closeDisplay === "none",
    JSON.stringify(dirtyDom),
  );

  // ---- taken back ----
  await keys.press("Backspace");
  const back = await waitFor(
    "the module to hold the saved text again",
    async () => (await moduleFirstLine()) === wasFirst,
    { budgetMs: 10000, pollMs: 200 },
  ).then(() => true, () => false);
  check("taking the key back puts the module's text back", back && (await firstLine()) === wasFirst, JSON.stringify(await moduleFirstLine()));
  check(
    "and clears the dot, though the project still reads as unsaved",
    (await dotBecomes(false)) === false && (await projectUnsaved()) === true,
    `dot ${await dot()}, project unsaved ${await projectUnsaved()}`,
  );

  // ---- and again, through a save ----
  await keys.press("'");
  check("a second edit shows the dot again", (await dotBecomes(true)) === true, String(await dot()));
  await save();
  check("a save clears it", (await dotBecomes(false)) === false, String(await dot()));
  await keys.press("Backspace");
  check("and an edit to what was just saved shows it", (await dotBecomes(true)) === true, String(await dot()));
  await save();
  check("saving restored Helper clears its dot", (await dotBecomes(false)) === false, String(await dot()));

  // ---- ThisWorkbook via toolbar Save button and VBE spacing rewrite (issue #658) ----
  await api.pane("open", { module: WORKBOOK_MODULE, project: project.projectId });
  await waitFor(
    "ThisWorkbook to be active",
    async () => (await api.ui()).workspace.active?.module?.toLowerCase() === WORKBOOK_MODULE.toLowerCase(),
    { budgetMs: 15000, pollMs: 200 },
  );
  const wbEdit =
    (originalWb.trimEnd().length > 0 ? `${originalWb.trimEnd()}\r\n\r\n` : "") +
    "Private Sub XlideIssue658Probe()\r\n    dim probeVal As Long\r\n    probeVal=1+2\r\nEnd Sub";
  await api.ask(`(() => {
    const e = ${EDITOR};
    const m = e.getModel();
    e.focus();
    m.pushEditOperations(null, [{ range: m.getFullModelRange(), text: ${JSON.stringify(wbEdit)} }], () => null);
    e.setPosition({ lineNumber: 1, column: 1 });
    return true;
  })()`);
  check(
    "editing ThisWorkbook shows its unsaved dot",
    (await dotBecomes(true, WORKBOOK_MODULE)) === true,
    String(await dot(WORKBOOK_MODULE)),
  );
  const toolbarClicked = await clickToolbarSave();
  check("toolbar Save button dispatches Save cleanly", toolbarClicked);
  check(
    "toolbar Save clears ThisWorkbook dot",
    (await dotBecomes(false, WORKBOOK_MODULE)) === false,
    String(await dot(WORKBOOK_MODULE)),
  );
  // Wait past the 400ms write timer and 500ms cache TTL to verify VBE adoptLines does not
  // bounce a redundant write back into CodeModule and re-dirty the workbook (#658).
  await wait(1200);
  const wbAfterDom = await dotDom(WORKBOOK_MODULE);
  check(
    "ThisWorkbook stays saved and its .tab-dirty remains display:none after VBE adoptLines settles (#658)",
    (await projectUnsaved()) === false &&
      wbAfterDom.found === true &&
      wbAfterDom.hasDirtyClass === false &&
      wbAfterDom.dotHiddenAttr === true &&
      wbAfterDom.dotDisplay === "none" &&
      wbAfterDom.dotWidth === 0,
    JSON.stringify({ projectUnsaved: await projectUnsaved(), wbAfterDom }),
  );
} finally {
  page.socket.close();
  await restoreTyping();
  await api.writeModule(MODULE, original, project.projectId).catch(() => {});
  await api.writeModule(WORKBOOK_MODULE, originalWb, project.projectId).catch(() => {});
  await api.command("save").catch(() => {});
}

process.exit(done());
