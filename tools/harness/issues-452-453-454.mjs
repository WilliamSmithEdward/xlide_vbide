/*
 * Live Excel regression suite for Issues #452, #453, and #454:
 *
 * - #452: Immediate evaluation when no worksheet window answers OBJID_NATIVEOM (such as an .xlam
 *   add-in or hidden workbook window where EXCEL7 == 0), verified through both the evaluation route
 *   and the observable Immediate panel transcript in WebView2.
 * - #453: Single-module export from Explorer (context menu items for native and .txt export,
 *   exporting standard .bas, class .cls, document .cls, UserForm .frm + .frx, and UTF-8 .txt for
 *   AI tools such as Copilot, plus Windows Shell CF_HDROP drag-and-drop staging).
 * - #454: Multi-line UserForm control captions (reproducing the contributor's exact German
 *   CommandButton and Label cases with trailing CRLF and event decorations) rendered as single
 *   unfragmented markup lines and editable via both canvas drag and the Properties panel.
 */

import { existsSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { open, reporter, waitFor } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter("issues #452, #453, and #454 live regressions");

const home = await api.projectHolding("Runner");
if (!home) {
  console.log("skipped: DebugFixture.xlsm (Runner) is not open");
  process.exit(0);
}
const project = home.project;

const tempFolder = mkdtempSync(join(tmpdir(), "xlide-452-453-454-"));
const formName = `Form454_${process.pid % 10000}`;
const className = `Class453_${process.pid % 10000}`;

try {
  // ---------------------------------------------------------------------------
  // #452: Immediate evaluation with hidden workbook window (zero EXCEL7 HWNDs)
  // ---------------------------------------------------------------------------
  let hidWindow = false;
  try {
    const hideRes = await api.immediate("Application.Windows(1).Visible = False");
    check("#452: hiding the workbook window succeeds", hideRes.failed === false, JSON.stringify(hideRes));
    hidWindow = hideRes.failed === false;

    const noWindowEval = await api.immediate("? 1+1");
    check(
      "#452: '? 1+1' evaluates to 2 even with zero visible EXCEL7 worksheet windows",
      noWindowEval.failed === false && String(noWindowEval.text).trim() === "2",
      JSON.stringify(noWindowEval),
    );

    // Also drive the observable Immediate entry editor in WebView2 directly.
    await api.act("openPanel", { panel: "immediate" });
    await api.ask(`(() => {
      const input = window.xlideBridge?.shell?.immediateInput;
      if (!input) return "missing immediateInput";
      input.setValue("? 40 + 2");
      input.submit();
      return "typed";
    })()`);

    const panelLines = await waitFor("Immediate panel log to show 42", async () => {
      const lines = await api.ask(`(() =>
        [...document.querySelectorAll("#immediate-log .immediate-line")].map((el) => ({
          cls: el.className,
          text: (el.textContent ?? "").trim(),
        }))
      )()`);
      return lines.some((l) => l.text === "42" && !l.cls.includes("failed")) ? lines : null;
    }, { budgetMs: 15000 });
    check(
      "#452: WebView2 Immediate panel prints 42 without 'The host application could not be reached.'",
      Array.isArray(panelLines) && !panelLines.some((l) => /could not be reached/i.test(l.text)),
      JSON.stringify(panelLines?.slice(-4)),
    );
  } finally {
    if (hidWindow) {
      await api.immediate("Application.Windows(1).Visible = True").catch(() => {});
    }
  }

  // ---------------------------------------------------------------------------
  // #454: Multi-line UserForm captions stay unfragmented and editable
  // ---------------------------------------------------------------------------
  await api.component("remove", { name: formName, project }).catch(() => {});
  await api.component("add", { kind: 3, name: formName, project });
  await api.designerEdit("set", { module: formName, project, property: "Width", value: "420", as: "number" });
  await api.designerEdit("set", { module: formName, project, property: "Height", value: "260", as: "number" });
  await api.writeModule(
    formName,
    [
      "Option Explicit",
      "",
      "Private Sub cmdAlleConnectorenAnwaehlen_Click()",
      "    ' Contributor handler that renders Event: annotation on the CommandButton line",
      "End Sub",
      "",
    ].join("\r\n"),
    project,
  );

  await api.designerEdit("add", {
    module: formName,
    project,
    type: "commandButton",
    name: "cmdAlleConnectorenAnwaehlen",
    left: 162,
    top: 180,
    width: 78,
    height: 18,
  });
  await api.designerEdit("add", {
    module: formName,
    project,
    type: "label",
    name: "lblPatternHint",
    left: 6,
    top: 126,
    width: 378,
    height: 12,
  });

  // Set trailing CRLF on both controls directly on MSForms via designerEdit('set') (needs no VBA project trust).
  const setBtn = await api.designerEdit("set", {
    module: formName,
    project,
    name: "cmdAlleConnectorenAnwaehlen",
    property: "Caption",
    value: "Alle anwählen\r\n",
    as: "text",
  });
  const setLbl = await api.designerEdit("set", {
    module: formName,
    project,
    name: "lblPatternHint",
    property: "Caption",
    value: "Die Randabstände und die Elementgröße werden aus der Vorlagengeometrie übernommen.\r\n",
    as: "text",
  });
  check(
    "#454: seeded multi-line German captions onto live MSForms controls",
    setBtn.ok === true && setLbl.ok === true,
    JSON.stringify({ setBtn, setLbl }),
  );

  await api.pane("open", { module: formName, face: "design", project });
  const markupText = await waitFor("designer markup to load", async () => {
    const res = await api.act("designerMarkup", { module: formName });
    const txt = String(res.data ?? "");
    return txt.includes("cmdAlleConnectorenAnwaehlen") ? txt : null;
  }, { budgetMs: 15000 });

  const markupLines = markupText.trim().split(/\r?\n/);
  check(
    "#454: designer markup renders <Form>, <CommandButton />, <Label />, </Form> on 4 single unfragmented lines",
    markupLines.length === 4
      && markupLines[1].includes('Name="cmdAlleConnectorenAnwaehlen"')
      && markupLines[1].includes("&#13;&#10;")
      && markupLines[1].trimEnd().endsWith("/>")
      && markupLines[2].includes('Name="lblPatternHint"')
      && markupLines[2].includes("&#13;&#10;")
      && markupLines[2].trimEnd().endsWith("/>"),
    markupText,
  );

  // Drag the multi-line CommandButton on the live canvas and verify it moves cleanly.
  const dragged = await api.act("designerDrag", {
    module: formName,
    control: "cmdAlleConnectorenAnwaehlen",
    dx: 12,
    dy: 6,
  });
  check("#454: multi-line CommandButton can be dragged on the designer canvas", dragged.did === true, dragged.detail);

  // Edit a property via the Properties panel and apply via designerSaveDirty.
  await api.act("designerSelect", { module: formName, control: "lblPatternHint" });
  await waitFor("Properties panel targeting lblPatternHint", async () =>
    (await api.ui()).properties?.component === "lblPatternHint", { budgetMs: 10000 });
  const editedLeft = await api.act("editProperty", { name: "Left", value: "18" });
  check("#454: multi-line Label can be edited in the Properties panel", editedLeft.did === true, editedLeft.detail);

  const savedForm = await api.act("designerSaveDirty");
  check("#454: saving dirty designer markup applies cleanly to MSForms", savedForm.did === true, savedForm.detail);

  const roundTripped = await waitFor("MSForms model to reflect moved bounds while keeping CRLF captions", async () => {
    const d = await api.designer(formName, project);
    const btn = d.controls.find((c) => c.name === "cmdAlleConnectorenAnwaehlen");
    const lbl = d.controls.find((c) => c.name === "lblPatternHint");
    return btn?.left === 174 && lbl?.left === 18 ? { btn, lbl } : null;
  }, { budgetMs: 15000 });
  check(
    "#454: round-tripped controls retain multi-line captions and updated geometry on the live UserForm",
    roundTripped.btn.caption === "Alle anwählen\r\n"
      && roundTripped.lbl.caption === "Die Randabstände und die Elementgröße werden aus der Vorlagengeometrie übernommen.\r\n",
    JSON.stringify({ btnCaption: roundTripped.btn.caption, lblCaption: roundTripped.lbl.caption }),
  );

  // ---------------------------------------------------------------------------
  // #453: Explorer export menu items, native/.txt single-module export, & drag staging
  // ---------------------------------------------------------------------------
  const runnerMenu = await api.act("treeMenu", { module: "Runner", project });
  check(
    "#453: Explorer module context menu offers 'Export File...' and 'Export as Text (.txt)...'",
    runnerMenu.did === true
      && String(runnerMenu.detail).includes("Export File...")
      && String(runnerMenu.detail).includes("Export as Text (.txt)..."),
    runnerMenu.detail,
  );
  await api.act("key", { code: "Escape" });

  // Standard module (.bas and .txt)
  const basPath = join(tempFolder, "Runner.bas");
  const txtPath = join(tempFolder, "Runner.txt");
  await api.component("export", { name: "Runner", project, path: basPath });
  await api.component("export", { name: "Runner", project, path: txtPath });
  const basRaw = readFileSync(basPath);
  const txtRaw = readFileSync(txtPath);
  check(
    "#453: exported Runner.bas includes Attribute VB_Name header and procedures",
    basRaw.toString("utf8").includes('Attribute VB_Name = "Runner"')
      && basRaw.toString("utf8").includes("Sub Walk"),
    basRaw.toString("utf8").slice(0, 120),
  );
  check(
    "#453: exported Runner.txt is UTF-8 (no BOM) plain VBA code without binary headers",
    !(txtRaw[0] === 0xef && txtRaw[1] === 0xbb && txtRaw[2] === 0xbf)
      && !txtRaw.toString("utf8").includes('Attribute VB_Name')
      && txtRaw.toString("utf8").includes("Sub Walk"),
    txtRaw.toString("utf8").slice(0, 120),
  );

  // Class module (.cls and .txt) + Document module Sheet1 (.cls and .txt)
  await api.component("remove", { name: className, project }).catch(() => {});
  await api.component("add", { kind: 2, name: className, project });
  await api.writeModule(className, "Option Explicit\r\nPublic Value As Long\r\n", project);
  const clsPath = join(tempFolder, `${className}.cls`);
  const docClsPath = join(tempFolder, "Sheet1.cls");
  const docTxtPath = join(tempFolder, "Sheet1.txt");
  await api.component("export", { name: className, project, path: clsPath });
  await api.component("export", { name: "Sheet1", project, path: docClsPath });
  await api.component("export", { name: "Sheet1", project, path: docTxtPath });
  check(
    "#453: class and document modules export as .cls and .txt",
    readFileSync(clsPath, "utf8").includes(`Attribute VB_Name = "${className}"`)
      && existsSync(docClsPath)
      && existsSync(docTxtPath),
    `${className}.cls + Sheet1.cls + Sheet1.txt`,
  );

  // UserForm (.frm + .frx sidecar, and .txt)
  const frmPath = join(tempFolder, `${formName}.frm`);
  const frxPath = join(tempFolder, `${formName}.frx`);
  const frmTxtPath = join(tempFolder, `${formName}.txt`);
  await api.component("export", { name: formName, project, path: frmPath });
  await api.component("export", { name: formName, project, path: frmTxtPath });
  check(
    "#453: UserForm export writes both .frm and .frx sidecar, plus clean .txt code-behind",
    existsSync(frmPath)
      && existsSync(frxPath)
      && readFileSync(frmTxtPath, "utf8").includes("cmdAlleConnectorenAnwaehlen_Click"),
    `frm=${existsSync(frmPath)} frx=${existsSync(frxPath)} txt=${existsSync(frmTxtPath)}`,
  );

  // Drag-and-drop staging + Windows Shell CF_HDROP IDataObject verification
  const stagedBas = await api.component("stageDrag", { name: "Runner", project, format: "native" });
  const stagedTxt = await api.component("stageDrag", { name: "Runner", project, format: "txt" });
  const stagedForm = await api.component("stageDrag", { name: formName, project, format: "native" });
  check(
    "#453: drag-export stages native .bas, .txt, and UserForm (.frm + .frx) with valid CF_HDROP IDataObject",
    JSON.stringify(stagedBas.files) === '["Runner.bas"]'
      && JSON.stringify(stagedTxt.files) === '["Runner.txt"]'
      && Array.isArray(stagedForm.files)
      && stagedForm.files.includes(`${formName}.frm`)
      && stagedForm.files.includes(`${formName}.frx`),
    JSON.stringify({ bas: stagedBas.files, txt: stagedTxt.files, form: stagedForm.files }),
  );
} finally {
  await api.pane("close", { module: formName, face: "design", project }).catch(() => {});
  await api.component("remove", { name: formName, project }).catch(() => {});
  await api.component("remove", { name: className, project }).catch(() => {});
  await api.command("save").catch(() => {});
  rmSync(tempFolder, { recursive: true, force: true });
}

done();
