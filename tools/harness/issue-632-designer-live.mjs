/*
 * Issue #632 live Excel end-to-end regression suite:
 *   1. Cold-opened .xlsb UserForms with unloaded designers alongside locked ATPVBAEN.XLAM:
 *      selecting a cold .xlsb UserForm immediately reads all ~39 writable properties (rather
 *      than returning Count = 0, throwing COMException: Unexpected HRESULT, or staying stuck on
 *      the previously selected Worksheet).
 *   2. Idle hidden ThunderDFrame in Design Mode (Load form + form.Hide, the standard VBA dialog
 *      pattern in PERSONAL.xlsb and add-ins):
 *      - Clicking Explorer's Designer child row opens [Design] with visual .dc-form canvas and
 *        multi-line <Form ...> markup immediately (not blank, not deferred indefinitely).
 *      - Properties pane switches immediately from Worksheet to UserForm with full properties.
 *      - Explorer highlights the Designer child row (.active) rather than leaving .active on
 *        the parent UserForm row.
 *      - Opening Designer on the hidden-loaded UserForm itself also materialises cleanly.
 *   3. Visible modeless UserForm guard (#563, #565) + deferred UX & auto-flush (#632):
 *      - While a visible modeless UserForm (.Show vbModeless) is on screen, opening another
 *        UserForm's Designer tab does NOT kill the running modeless form, surfaces the
 *        localized running-project notice in .designer-notice (never a silent blank canvas),
 *        and updates the Properties header to the target UserForm.
 *      - Closing the visible modeless form automatically flushes both the deferred Designer
 *        canvas/markup and the full UserForm properties without user intervention.
 *
 * Run against a live Excel instance with XLIDE loaded:
 *   node tools\harness\issue-632-designer-live.mjs
 */

import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { open, reporter, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const { check, done } = reporter();

const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "xlide-632-live-"));
const xlsbFile = "Personal632.xlsb";
const xlsbPath = path.join(tmpDir, xlsbFile);
const vbaEsc = (s) => s.replace(/"/g, '""');

const atpPath =
  "C:\\Program Files\\Microsoft Office\\root\\Office16\\Library\\Analysis\\ATPVBAEN.XLAM";
let openedAtp = false;

const readPropertiesState = () =>
  api.ask(`(() => {
    const header = document.getElementById("properties-object")?.textContent?.trim() ?? "";
    const rows = [...document.querySelectorAll("#properties-list [data-prop-name], #properties-list .prop-row, #properties-list [role='listitem']")];
    return { header, count: rows.length };
  })()`);

const readDesignerDom = (moduleName) =>
  api.ask(`(() => {
    const root = document.querySelector('.designer-view[data-module="${moduleName}"]');
    if (!root) return null;
    const notice = root.querySelector(".designer-notice");
    const formEl = root.querySelector(".dc-form");
    const controls = [...root.querySelectorAll(".dc")].map((c) => c.dataset.control).filter(Boolean);
    return {
      hasForm: !!formEl,
      controls,
      noticeHidden: notice ? notice.hidden : true,
      noticeText: notice ? (notice.textContent || "").trim() : "",
    };
  })()`);

try {
  // 1. Build a real .xlsb workbook with 3 UserForms + controls + a helper macro, save it as .xlsb,
  //    close it, open locked ATPVBAEN.XLAM if installed, and reopen Personal632.xlsb cold from disk!
  const createRes = await api.immediate(
    `Application.DisplayAlerts = False : Set wb632 = Workbooks.Add : wb632.Sheets(1).Name = "DeletionLog" : wb632.SaveAs "${vbaEsc(xlsbPath)}", 50`,
  );
  check(
    "created scratch Personal632.xlsb workbook",
    !createRes.failed,
    createRes.text,
  );

  await waitFor(
    "Personal632.xlsb to appear in Explorer",
    async () =>
      ((await api.ui()).explorer?.projects ?? []).find(
        (p) => p.name.toLowerCase() === xlsbFile.toLowerCase(),
      ),
    { budgetMs: 15000 },
  );

  await api.component("add", {
    kind: 3,
    name: "UserFormFormat",
    project: xlsbFile,
  });
  await api.designerEdit("add", {
    module: "UserFormFormat",
    project: xlsbFile,
    type: "Label",
    name: "lblFmt",
    caption: "Format",
    left: 12,
    top: 12,
    width: 80,
    height: 18,
  });

  await api.component("add", {
    kind: 3,
    name: "formFindReplace",
    project: xlsbFile,
  });
  await api.designerEdit("add", {
    module: "formFindReplace",
    project: xlsbFile,
    type: "CommandButton",
    name: "cmdFind",
    caption: "Find Next",
    left: 120,
    top: 12,
    width: 72,
    height: 24,
  });

  await api.component("add", {
    kind: 3,
    name: "frmWhileRunning",
    project: xlsbFile,
  });
  await api.designerEdit("add", {
    module: "frmWhileRunning",
    project: xlsbFile,
    type: "Label",
    name: "lblWait",
    caption: "Deferred Check",
    left: 12,
    top: 12,
    width: 96,
    height: 18,
  });

  await api.component("add", {
    kind: 1,
    name: "ModHelper632",
    project: xlsbFile,
  });
  await api.writeModule(
    "ModHelper632",
    [
      "Option Explicit",
      "Public Function LoadAndHideFormatForm() As Long",
      "    Load UserFormFormat",
      "    UserFormFormat.Hide",
      "    LoadAndHideFormatForm = VBA.UserForms.Count",
      "End Function",
      "Public Sub ShowModelessFindForm()",
      "    formFindReplace.Show vbModeless",
      "End Sub",
      "Public Sub UnloadAll632()",
      "    On Error Resume Next",
      "    Unload formFindReplace",
      "    Unload UserFormFormat",
      "End Sub",
    ].join("\r\n"),
    xlsbFile,
  );

  // Close any open tabs for Personal632.xlsb, save it to disk, and close it so reopening is 100% cold!
  for (const mod of [
    "UserFormFormat",
    "formFindReplace",
    "frmWhileRunning",
    "ModHelper632",
  ]) {
    await api
      .pane("close", {
        module: mod,
        project: xlsbFile,
        face: "design",
        answer: "discard",
      })
      .catch(() => {});
    await api
      .pane("close", { module: mod, project: xlsbFile, answer: "discard" })
      .catch(() => {});
  }
  const close1 = await api.file("close", { project: xlsbFile, saveChanges: 1 });
  check(
    "saved and closed Personal632.xlsb for cold reopen",
    close1?.closed !== false,
    JSON.stringify(close1),
  );
  await waitFor(
    "Personal632.xlsb to close",
    async () =>
      !((await api.ui()).explorer?.projects ?? []).some(
        (p) => p.name.toLowerCase() === xlsbFile.toLowerCase(),
      ),
    { budgetMs: 15000 },
  );

  if (fs.existsSync(atpPath)) {
    const alreadyAtp = ((await api.ui()).explorer?.projects ?? []).some((p) =>
      p.name.toLowerCase().includes("atpvbaen"),
    );
    if (!alreadyAtp) {
      const atpRes = await api.immediate(`Workbooks.Open "${vbaEsc(atpPath)}"`);
      openedAtp = !atpRes.failed;
    }
  }

  // Reopen Personal632.xlsb COLD (none of its UserForm designers are loaded in VBE7 yet!).
  const reopen1 = await api.immediate(`Workbooks.Open "${vbaEsc(xlsbPath)}"`);
  check(
    "reopened Personal632.xlsb cold from disk",
    !reopen1.failed,
    reopen1.text,
  );
  await waitFor(
    "cold Personal632.xlsb in Explorer",
    async () =>
      ((await api.ui()).explorer?.projects ?? []).find(
        (p) => p.name.toLowerCase() === xlsbFile.toLowerCase(),
      ),
    { budgetMs: 15000 },
  );

  // Select Sheet1 ("DeletionLog" tab caption) first, then select cold unloaded formFindReplace!
  await api.act("expandProject", { project: xlsbFile, open: true });
  await api.ask(`(() => {
    document.querySelector('[data-component="Sheet1"][data-in-project="${xlsbFile}"]')?.click();
  })()`);
  await waitFor(
    "Properties pane showing Sheet1 Worksheet",
    async () => {
      const p = await readPropertiesState();
      return p.header.includes("Sheet1") && p.count >= 5 ? p : null;
    },
    { budgetMs: 10000 },
  );

  await api.ask(`(() => {
    document.querySelector('[data-component="formFindReplace"][data-in-project="${xlsbFile}"]')?.click();
  })()`);
  const coldProps = await waitFor(
    "Properties pane to read full unloaded .xlsb UserForm properties on first click",
    async () => {
      const p = await readPropertiesState();
      return p.header.includes("formFindReplace") && p.count >= 30 ? p : null;
    },
    { budgetMs: 10000 },
  ).catch(() => null);
  check(
    "cold-opened .xlsb UserForm publishes full Properties (>= 30 rows) without opening Designer tab first",
    coldProps !== null,
    JSON.stringify(await readPropertiesState()),
  );

  // 2. Close and reopen Personal632.xlsb cold AGAIN, run Load UserFormFormat + UserFormFormat.Hide
  //    so an idle hidden ThunderDFrame sits in EXCEL.EXE in Design Mode, select Sheet1, then click
  //    Explorer's Designer child row under formFindReplace!
  await api
    .pane("close", {
      module: "formFindReplace",
      project: xlsbFile,
      answer: "discard",
    })
    .catch(() => {});
  await api
    .pane("close", { module: "Sheet1", project: xlsbFile, answer: "discard" })
    .catch(() => {});
  await api.file("close", { project: xlsbFile, saveChanges: 0 });
  await waitFor(
    "Personal632.xlsb closed for cold hidden-ThunderDFrame repro",
    async () =>
      !((await api.ui()).explorer?.projects ?? []).some(
        (p) => p.name.toLowerCase() === xlsbFile.toLowerCase(),
      ),
    { budgetMs: 15000 },
  );
  await api.immediate(`Workbooks.Open "${vbaEsc(xlsbPath)}"`);
  await waitFor(
    "Personal632.xlsb reopened cold",
    async () =>
      ((await api.ui()).explorer?.projects ?? []).find(
        (p) => p.name.toLowerCase() === xlsbFile.toLowerCase(),
      ),
    { budgetMs: 15000 },
  );

  const loadHidden = await api.immediate(
    `? Application.Run("'${xlsbFile}'!ModHelper632.LoadAndHideFormatForm")`,
  );
  check(
    "Load + Hide leaves hidden UserForm instance loaded in VBA.UserForms (Count = 1) in Design Mode",
    !loadHidden.failed && String(loadHidden.text ?? "").trim() === "1",
    JSON.stringify({ loadHidden }),
  );

  // Wait past the 500ms post-launch/close grace window so we test steady-state Design Mode with hidden ThunderDFrame.
  await wait(700);

  await api.act("expandProject", { project: xlsbFile, open: true });
  await api.ask(`(() => {
    document.querySelector('[data-component="Sheet1"][data-in-project="${xlsbFile}"]')?.click();
  })()`);
  await waitFor(
    "Properties pane aimed at Sheet1 before clicking Designer",
    async () => (await readPropertiesState()).header.includes("Sheet1"),
    { budgetMs: 10000 },
  );

  // Unfold formFindReplace and click its Designer child row in Explorer!
  await api.ask(`(() => {
    const toggle = document.querySelector('[data-toggle="formFindReplace"][data-in-project="${xlsbFile}"]');
    const row = document.querySelector('[data-component="formFindReplace"][data-in-project="${xlsbFile}"]');
    if (toggle && row?.getAttribute("aria-expanded") !== "true") toggle.click();
  })()`);
  await waitFor(
    "Designer child row under formFindReplace",
    async () =>
      api.ask(
        `!!document.querySelector('[data-designer-module="formFindReplace"][data-designer-project="${xlsbFile}"]')`,
      ),
    { budgetMs: 10000 },
  );

  await api.ask(`(() => {
    document.querySelector('[data-designer-module="formFindReplace"][data-designer-project="${xlsbFile}"]')?.click();
  })()`);

  const designLoaded = await waitFor(
    "formFindReplace [Design] canvas and markup to render despite hidden ThunderDFrame",
    async () => {
      const dom = await readDesignerDom("formFindReplace");
      const markup = (
        await api.act("designerMarkup", { module: "formFindReplace" })
      ).data;
      return dom?.hasForm &&
        dom.controls.includes("cmdFind") &&
        dom.noticeHidden &&
        typeof markup === "string" &&
        markup.includes("formFindReplace") &&
        markup.includes("cmdFind")
        ? { dom, markup }
        : null;
    },
    { budgetMs: 15000 },
  ).catch(() => null);
  check(
    "clicking Explorer Designer row populates visual canvas and <Form> markup immediately when another form is hidden-loaded",
    designLoaded !== null,
    JSON.stringify({
      dom: await readDesignerDom("formFindReplace"),
      markup: (await api.act("designerMarkup", { module: "formFindReplace" }))
        .data,
    }),
  );

  const propsOnDesign = await waitFor(
    "Properties pane to switch from Sheet1 to formFindReplace (>= 30 properties)",
    async () => {
      const p = await readPropertiesState();
      return p.header.includes("formFindReplace") && p.count >= 30 ? p : null;
    },
    { budgetMs: 10000 },
  ).catch(() => null);
  check(
    "Properties pane switches from Sheet1 to formFindReplace with full UserForm properties",
    propsOnDesign !== null,
    JSON.stringify(await readPropertiesState()),
  );

  const rowHighlight = await api.ask(`(() => {
    const parent = document.querySelector('[data-component="formFindReplace"][data-in-project="${xlsbFile}"]');
    const child = document.querySelector('[data-designer-module="formFindReplace"][data-designer-project="${xlsbFile}"]');
    return {
      parentActive: parent?.classList.contains("active") ?? null,
      parentSelected: parent?.classList.contains("selected") ?? null,
      childActive: child?.classList.contains("active") ?? null,
      childAriaSelected: child?.getAttribute("aria-selected") ?? null,
      childAriaCurrent: child?.getAttribute("aria-current") ?? null,
    };
  })()`);
  check(
    "Explorer highlights the Designer child row (.active) rather than leaving .active on parent formFindReplace row",
    rowHighlight.childActive === true &&
      rowHighlight.childAriaSelected === "true" &&
      rowHighlight.childAriaCurrent === "page" &&
      rowHighlight.parentActive === false &&
      rowHighlight.parentSelected === false,
    JSON.stringify(rowHighlight),
  );

  // Also verify opening Designer on UserFormFormat (the hidden-loaded form itself!) works cleanly!
  await api.pane("open", {
    module: "UserFormFormat",
    project: xlsbFile,
    face: "design",
  });
  const selfHiddenLoaded = await waitFor(
    "UserFormFormat [Design] (the hidden-loaded form itself) to materialise",
    async () => {
      const dom = await readDesignerDom("UserFormFormat");
      const markup = (
        await api.act("designerMarkup", { module: "UserFormFormat" })
      ).data;
      return dom?.hasForm &&
        dom.controls.includes("lblFmt") &&
        typeof markup === "string" &&
        markup.includes("UserFormFormat")
        ? { dom, markup }
        : null;
    },
    { budgetMs: 15000 },
  ).catch(() => null);
  check(
    "opening Designer on the hidden-loaded UserForm itself materialises its canvas and <Form> markup",
    selfHiddenLoaded !== null,
    JSON.stringify(await readDesignerDom("UserFormFormat")),
  );

  // 3. Visible modeless UserForm guard (#563, #565) + deferred notice & auto-flush (#632):
  await api.ask(`(() => {
    document.querySelector('[data-component="Sheet1"][data-in-project="${xlsbFile}"]')?.click();
  })()`);
  await waitFor(
    "Properties back on Sheet1 before visible modeless form test",
    async () => (await readPropertiesState()).header.includes("Sheet1"),
    { budgetMs: 10000 },
  );

  const showModeless = await api.immediate(
    `Application.Run "'${xlsbFile}'!ModHelper632.ShowModelessFindForm"`,
  );
  const visibleCheck = await api.immediate("? formFindReplace.Visible");
  check(
    "launched visible modeless formFindReplace",
    !showModeless.failed && /True/i.test(String(visibleCheck.text ?? "")),
    JSON.stringify({ showModeless, visibleCheck }),
  );

  // While visible modeless formFindReplace stands on screen, open frmWhileRunning [Design] (never opened before!).
  await api.pane("open", {
    module: "frmWhileRunning",
    project: xlsbFile,
    face: "design",
  });
  const deferredState = await waitFor(
    "frmWhileRunning [Design] to show running-project notice while modeless form stands",
    async () => {
      const dom = await readDesignerDom("frmWhileRunning");
      return dom && !dom.noticeHidden && dom.noticeText.length > 0 ? dom : null;
    },
    { budgetMs: 10000 },
  ).catch(() => null);
  const stillVisible = await api.immediate(
    '? VBA.UserForms.Count & "|" & formFindReplace.Visible',
  );
  const deferredProps = await readPropertiesState();
  check(
    "opening Designer while a visible modeless UserForm runs preserves the running form (#563/#565), shows localized canvas notice, and switches Properties header",
    deferredState !== null &&
      deferredState.noticeText.includes(
        "Cannot read form design while the project or a UserForm is running.",
      ) &&
      /1\|True/i.test(String(stillVisible.text ?? "")) &&
      deferredProps.header.includes("frmWhileRunning"),
    JSON.stringify({
      deferredState,
      stillVisible: stillVisible.text,
      deferredProps,
    }),
  );

  // Unload the visible modeless form and verify automatic flush of both Designer canvas/markup and full Properties!
  await api.immediate(
    `Application.Run "'${xlsbFile}'!ModHelper632.UnloadAll632"`,
  );
  const autoFlushed = await waitFor(
    "frmWhileRunning [Design] and Properties to auto-flush after visible modeless form closes",
    async () => {
      const dom = await readDesignerDom("frmWhileRunning");
      const markup = (
        await api.act("designerMarkup", { module: "frmWhileRunning" })
      ).data;
      const props = await readPropertiesState();
      return dom?.hasForm &&
        dom.noticeHidden &&
        dom.controls.includes("lblWait") &&
        typeof markup === "string" &&
        markup.includes("frmWhileRunning") &&
        props.header.includes("frmWhileRunning") &&
        props.count >= 30
        ? { dom, props }
        : null;
    },
    { budgetMs: 15000 },
  ).catch(() => null);
  check(
    "closing the visible modeless UserForm automatically flushes deferred Designer canvas/markup and full UserForm properties",
    autoFlushed !== null,
    JSON.stringify({
      dom: await readDesignerDom("frmWhileRunning"),
      props: await readPropertiesState(),
    }),
  );
} finally {
  await api
    .immediate(
      `On Error Resume Next : Application.Run "'${xlsbFile}'!ModHelper632.UnloadAll632"`,
    )
    .catch(() => {});
  for (const mod of [
    "UserFormFormat",
    "formFindReplace",
    "frmWhileRunning",
    "ModHelper632",
    "Sheet1",
  ]) {
    await api
      .pane("close", {
        module: mod,
        project: xlsbFile,
        face: "design",
        answer: "discard",
      })
      .catch(() => {});
    await api
      .pane("close", { module: mod, project: xlsbFile, answer: "discard" })
      .catch(() => {});
  }
  await api
    .file("close", { project: xlsbFile, saveChanges: 0 })
    .catch(() => {});
  if (openedAtp) {
    await api
      .file("close", { project: "ATPVBAEN.XLAM", saveChanges: 0 })
      .catch(() => {});
  }
  try {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  } catch {
    // Ignore transient Windows file-handle release lag in temp dir.
  }
}

process.exit(done());
