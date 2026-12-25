/*
 * Live Excel regression suite for community bug fixes (#482, #489, #490, #492, #495, #497):
 *
 * - #497: Class modules with `@DefaultMember` / `@Enumerator` (VB_UserMemId = 0 / -4) do not raise
 *   false-positive `object-default-value` errors when indexed or iterated with `For Each`.
 * - #489: Pasted `Attribute VB_Name = "..."` lines in live code modules are flagged immediately as
 *   `vbe-attribute-line` errors in the Problems panel.
 * - #495: Search scoped to `project` and `all` finds matches across modules in the live WebView2 UI.
 * - #492: Stepping through `Select Case` keeps the `.xlide-current-line` highlight visible on `Case` lines.
 * - #482: Running tests does not leak temporary `XlideRun*` / `XlideTestDispatch` tabs into the workspace.
 * - #490: Calling a procedure with `MsgBox` + `Debug.Print` from the interactive Immediate panel
 *   preserves the `Debug.Print` output and never echoes the `MsgBox` text as an error.
 */

import { open, reporter, waitFor } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter("community bug fixes (#482, #489, #490, #492, #495, #497)");

const home = await api.projectHolding("Runner");
const projReply = home ? null : await api.projects();
const fallbackProj = (projReply?.projects ?? []).find(
  (p) => !p.locked && !/personal\.xlsb/i.test(p.project ?? p.name ?? ""),
);
const project = home?.project ?? fallbackProj?.project ?? fallbackProj?.name;
if (!project) {
  console.log("skipped: no unlocked VBA project is open");
  process.exit(0);
}

const tag = String(process.pid % 10000);
const dictClass = `FastDict497_${tag}`;
const mod497 = `Mod497_${tag}`;
const mod489 = `Mod489_${tag}`;
const mod495 = `Mod495_${tag}`;
const mod492 = `Mod492_${tag}`;
const mod490 = `Mod490_${tag}`;
const mod502 = `Mod502_${tag}`;
const mod496 = `Mod496_${tag}`;
const tests482 = `Tests482_${tag}`;
const searchToken = `XLIDE_SEARCH_PROBE_495_${tag}`;

const created = [];
let installedXlideAssert = false;

const addMod = async (kind, name, source) => {
  await api.component("remove", { name, project }).catch(() => {});
  await api.component("add", { kind, name, project });
  created.push(name);
  await api.writeModule(name, source, project);
};

const openAndWait = async (name) => {
  await api.pane("open", { module: name, project });
  await waitFor(
    `${name} focused`,
    async () => (await api.ui()).focus.model?.toLowerCase().endsWith(`/${name.toLowerCase()}`),
    { budgetMs: 8000 },
  );
};

const resetToDesign = async () => {
  await api.command("reset").catch(() => {});
  await waitFor("design mode after reset", async () => {
    const bp = await api.breakpoints().catch(() => null);
    return bp?.mode === "design" ? bp : null;
  }, { budgetMs: 8000 }).catch(() => {});
};

try {
  // ---------------------------------------------------------------------------
  // #497: Class with @DefaultMember / @Enumerator has no object-default-value error
  // ---------------------------------------------------------------------------
  await addMod("class", dictClass, [
    "Option Explicit",
    "Public Sub Add(ByVal Key As Variant, ByVal Value As Variant)",
    "End Sub",
    "'@DefaultMember",
    "Public Property Get Item(ByRef Key As Variant) As Variant",
    "    Item = Key",
    "End Property",
    "'@Enumerator",
    "Public Function NewEnum() As IUnknown",
    "    Set NewEnum = Nothing",
    "End Function",
  ].join("\r\n"));

  await addMod("module", mod497, [
    "Option Explicit",
    "Public Sub RunDictTest()",
    `    Dim dic As ${dictClass}`,
    "    Dim k As Variant",
    "    Dim sentinelUnused497 As Long",
    `    Set dic = New ${dictClass}`,
    '    dic.Add "abc", 123',
    '    Debug.Print dic("abc")',
    "    For Each k In dic",
    "        Debug.Print k",
    "    Next k",
    "End Sub",
  ].join("\r\n"));

  await openAndWait(mod497);
  const prob497 = await waitFor("analysis of Mod497 (sentinel unused variable)", async () => {
    const p = await api.problems(mod497);
    const list = p.findings ?? p.diagnostics ?? [];
    return list.some((d) => (d.message ?? "").includes("sentinelUnused497")) ? list : null;
  }, { budgetMs: 12000 });
  const badDefault497 = (prob497 ?? []).filter(
    (d) => d.code === "object-default-value",
  );
  check(
    "#497: class with @DefaultMember / @Enumerator produces zero object-default-value errors",
    badDefault497.length === 0,
    JSON.stringify(badDefault497),
  );

  // Remove before compiling/running later macros (since AddFromString does not import hidden Attributes).
  await api.component("remove", { name: mod497, project }).catch(() => {});
  await api.component("remove", { name: dictClass, project }).catch(() => {});

  // ---------------------------------------------------------------------------
  // #489: Pasted Attribute VB_Name = "..." flagged as error
  // ---------------------------------------------------------------------------
  await addMod("module", mod489, [
    `Attribute VB_Name = "${mod489}"`,
    "Option Explicit",
    "Public Sub Demo489()",
    `    Debug.Print "${searchToken}"`,
    "End Sub",
  ].join("\r\n"));

  await openAndWait(mod489);
  const hit489 = await waitFor("vbe-attribute-line error on line 1", async () => {
    const p = await api.problems(mod489);
    const list = p.findings ?? p.diagnostics ?? [];
    return list.find((x) => x.code === "vbe-attribute-line") ?? null;
  }, { budgetMs: 15000 });
  check(
    "#489: pasted Attribute VB_Name line is flagged as vbe-attribute-line error on line 1",
    hit489?.severity === "error" && (hit489?.line === 1 || hit489?.startLine === 1),
    JSON.stringify(hit489),
  );

  // Clean the invalid Attribute line so the workbook compiles for the debugger checks below.
  await api.writeModule(mod489, [
    "Option Explicit",
    "Public Sub Demo489()",
    `    Debug.Print "${searchToken}"`,
    "End Sub",
  ].join("\r\n"), project);

  // ---------------------------------------------------------------------------
  // #495: Search scoped to Project and All Projects in live WebView2 UI
  // ---------------------------------------------------------------------------
  await addMod("module", mod495, [
    "Option Explicit",
    "Public Sub Other495()",
    "End Sub",
  ].join("\r\n"));
  await openAndWait(mod495);

  await api.act("search", { query: searchToken, scope: "project", run: "findAll" });
  const projSearch = await waitFor("project search results", async () => {
    const s = (await api.ui()).search;
    return s && s.scope === "project" && s.scopedMatches > 0 ? s : null;
  }, { budgetMs: 12000 }).catch(() => null);
  check(
    "#495: Project-scoped search finds match across modules",
    (projSearch?.scopedMatches ?? 0) >= 1,
    JSON.stringify(projSearch),
  );

  await api.act("search", { query: searchToken, scope: "all", run: "findAll" });
  const allSearch = await waitFor("all-projects search results", async () => {
    const s = (await api.ui()).search;
    return s && s.scope === "all" && s.scopedMatches > 0 ? s : null;
  }, { budgetMs: 12000 }).catch(() => null);
  check(
    "#495: All-Projects search finds match across modules",
    (allSearch?.scopedMatches ?? 0) >= 1,
    JSON.stringify(allSearch),
  );

  await api.act("search", { close: true });

  // ---------------------------------------------------------------------------
  // #492: Execution line highlight stays visible on Case lines during stepping
  // ---------------------------------------------------------------------------
  await addMod("module", mod492, [
    "Option Explicit",
    "Public Sub StepSelectCase492()",
    "    Dim x As Long",
    "    x = 2",
    "    Stop",
    "    Select Case x",
    "        Case 1",
    "            x = 10",
    "        Case 2",
    "            x = 20",
    "        Case Else",
    "            x = 30",
    "    End Select",
    "End Sub",
  ].join("\r\n"));

  await openAndWait(mod492);
  await api.caret(4, { module: mod492, project });
  await new Promise((r) => setTimeout(r, 250));
  await api.command("run");
  await waitFor("break at Stop in Mod492", async () => {
    const bp = await api.breakpoints();
    return bp.mode === "break" ? bp : null;
  }, { budgetMs: 10000 });

  await api.command("stepOver");
  await waitFor("step to Select Case (line 6)", async () => {
    const n = await api.native();
    return n.caretLine === 6 ? n : null;
  }, { budgetMs: 8000 });

  await api.command("stepOver");
  const atCase1 = await waitFor("step to Case 1 (line 7)", async () => {
    const n = await api.native();
    return n.caretLine === 7 ? n : null;
  }, { budgetMs: 8000 });

  const hasCurrentLineHighlight = await waitFor("execution line highlight on Case 1", async () => {
    return await api.ask(`document.querySelector(".xlide-current-line") !== null`);
  }, { budgetMs: 4000 }).catch(() => false);

  check(
    "#492: stepping onto Case 1 reaches line 7 with .xlide-current-line highlight visible",
    atCase1?.caretLine === 7 && hasCurrentLineHighlight === true,
    `caretLine=${atCase1?.caretLine}, highlight=${hasCurrentLineHighlight}`,
  );

  await api.command("reset");
  await waitFor("return to design mode after #492", async () => {
    const bp = await api.breakpoints();
    return bp.mode === "design" ? bp : null;
  }, { budgetMs: 8000 });

  // ---------------------------------------------------------------------------
  // #482: Running tests does not leak ephemeral XlideRun* / XlideTestDispatch tabs
  // ---------------------------------------------------------------------------
  await addMod("module", tests482, [
    "'@TestModule",
    "Option Explicit",
    "'@TestMethod",
    "Public Sub Smoke482()",
    "    Dim x As Long: x = 1 + 1",
    "End Sub",
  ].join("\r\n"));

  await openAndWait(mod495);
  const existingTests = await api.tests({ file: project });
  if (existingTests?.support === "missing") {
    await api.tests({ action: "install", file: project });
    installedXlideAssert = true;
  }
  const testRes = await api.tests({ action: "run", file: project, module: tests482 });
  const openTabsAfterTests = await api.ask(`(() =>
    [...document.querySelectorAll(".tab-label")].map((el) => (el.textContent ?? "").trim())
  )()`);
  const leakedEphemeral = (openTabsAfterTests ?? []).filter(
    (t) => /^Xlide(Run|TestDispatch|ImmediateScratch)/i.test(t),
  );
  const smokeRow = (testRes?.rows ?? []).find((r) => r.procedure === "Smoke482");
  check(
    "#482: test run executes Smoke482 (passed) with zero ephemeral module tabs leaked",
    smokeRow?.status === "passed" && leakedEphemeral.length === 0,
    `status=${smokeRow?.status}, tabs=${JSON.stringify(openTabsAfterTests)}`,
  );

  // ---------------------------------------------------------------------------
  // #490: Immediate panel MsgBox + Debug.Print preserves Debug.Print output
  // ---------------------------------------------------------------------------
  await addMod("module", mod490, [
    "Option Explicit",
    "Public Sub Test490()",
    '    MsgBox "Testmsg490"',
    '    Debug.Print "Testdiag490"',
    "End Sub",
    "Public Sub Pause490()",
    "    Stop",
    "End Sub",
  ].join("\r\n"));

  await openAndWait(mod490);
  await api.caret(7, { module: mod490, project });
  await new Promise((r) => setTimeout(r, 250));
  await api.command("run");
  await waitFor("break at Stop in Mod490", async () => {
    const bp = await api.breakpoints();
    return bp.mode === "break" ? bp : null;
  }, { budgetMs: 10000 });

  await api.act("openPanel", { panel: "immediate" });
  await api.ask(`(() => {
    const input = window.xlideBridge?.shell?.immediateInput;
    if (!input) return "missing";
    input.setValue("Test490");
    input.submit();
    return "submitted";
  })()`);

  const immLines = await waitFor("Immediate log to show Testdiag490", async () => {
    const lines = await api.ask(`(() =>
      [...document.querySelectorAll("#immediate-log .immediate-line")].map((el) => ({
        cls: el.className,
        text: (el.textContent ?? "").trim(),
      }))
    )()`);
    return lines.some((l) => l.text.includes("Testdiag490")) ? lines : null;
  }, { budgetMs: 12000 });

  check(
    "#490: Immediate call prints Debug.Print 'Testdiag490' cleanly without echoing 'Testmsg490' as an error",
    Array.isArray(immLines)
      && immLines.some((l) => l.text.includes("Testdiag490") && !l.cls.includes("failed"))
      && !immLines.some((l) => l.text.includes("Testmsg490")),
    JSON.stringify(immLines?.slice(-6)),
  );

  await resetToDesign();

  // ---------------------------------------------------------------------------
  // #502: Quick Fix Declare for For / For Each + high-contrast focus highlight
  // ---------------------------------------------------------------------------
  await addMod("module", mod502, [
    "Option Explicit",
    "",
    "Public Sub Test502()",
    "    Dim iii As Long",
    "    iii = 1",
    "    For jjj = 1 To 10",
    "        iii = iii + jjj",
    "    Next jjj",
    "    For Each cellItem In Selection",
    "        Debug.Print cellItem",
    "    Next cellItem",
    "End Sub",
  ].join("\r\n"));

  await openAndWait(mod502);
  await waitFor("undeclared-variable diagnostics in Mod502", async () => {
    const p = await api.problems();
    const hits = (p.findings ?? []).filter((f) => f.module === mod502 && f.code === "undeclared-variable");
    return hits.length >= 2 ? hits : null;
  }, { budgetMs: 12000 });

  await api.caret(6, { column: 10, module: mod502, project });
  const fixesFor = await api.act("quickFixes", { line: 6, column: 10 });
  const forDeclare = (fixesFor.data ?? []).find((a) => a.title === "Declare 'jjj' As Long in this procedure");
  check(
    "#502: For loop counter offers Declare 'jjj' As Long quick fix live",
    Boolean(fixesFor.did && forDeclare?.isPreferred),
    JSON.stringify(fixesFor.data ?? fixesFor),
  );

  await api.caret(9, { column: 15, module: mod502, project });
  const fixesEach = await api.act("quickFixes", { line: 9, column: 15 });
  const eachDeclare = (fixesEach.data ?? []).find((a) => a.title === "Declare 'cellItem' As Variant in this procedure");
  check(
    "#502: For Each loop variable offers Declare 'cellItem' As Variant quick fix live",
    Boolean(fixesEach.did && eachDeclare?.isPreferred),
    JSON.stringify(fixesEach.data ?? fixesEach),
  );

  // Verify the live .action-widget focus highlight in high-contrast-dark uses menu selection colors (#26424c + #6fc3df), not low-contrast #0d171b
  const prevSettings = await api.settings();
  const prevTheme = prevSettings?.theme ?? "system";
  try {
    await api.settings({ theme: "high-contrast-dark" });
    await waitFor("high-contrast-dark palette applied", async () => {
      const p = await api.ask(`(() => document.documentElement.dataset.palette ?? "")()`);
      return p === "high-contrast-dark" ? p : null;
    }, { budgetMs: 6000 });
    // Probe the live CSS cascade inside .monaco-editor (including Monaco's injected .monaco-colors
    // stylesheet) for .action-widget .monaco-list .monaco-list-row.action.focused under high-contrast-dark.
    const focusStyle = await api.ask(`(() => {
      const editorEl = document.querySelector(".monaco-editor");
      if (!editorEl) return null;
      const widget = document.createElement("div");
      widget.className = "action-widget monaco-component";
      const list = document.createElement("div");
      list.className = "monaco-list keyboard-navigation";
      const row = document.createElement("div");
      row.className = "monaco-list-row action focused";
      list.appendChild(row);
      widget.appendChild(list);
      editorEl.appendChild(widget);
      try {
        const cs = getComputedStyle(row);
        return { bg: cs.backgroundColor, fg: cs.color, outlineColor: cs.outlineColor, outlineStyle: cs.outlineStyle };
      } finally {
        widget.remove();
      }
    })()`);
    check(
      "#502: Quick Fix focused row in high-contrast-dark has high-contrast selection background and focus ring",
      focusStyle?.bg === "rgb(38, 66, 76)" && focusStyle?.outlineColor === "rgb(111, 195, 223)",
      JSON.stringify(focusStyle),
    );
  } finally {
    await api.settings({ theme: prevTheme }).catch(() => {});
  }

  // ---------------------------------------------------------------------------
  // #496: Locals 2D array expansion keeps sibling depth clean (arr(1), arr(2), arr(3))
  // ---------------------------------------------------------------------------
  await addMod("module", mod496, [
    "Option Explicit",
    "Public Sub InspectArr496()",
    "    Dim arr(1 To 3, 1 To 2) As Long",
    "    Dim tailVal As Long",
    "    arr(1, 1) = 11: arr(1, 2) = 12",
    "    arr(2, 1) = 21: arr(2, 2) = 22",
    "    arr(3, 1) = 31: arr(3, 2) = 32",
    "    tailVal = 99",
    "    Stop",
    "End Sub",
  ].join("\r\n"));

  await openAndWait(mod496);
  await api.caret(3, { module: mod496, project });
  await new Promise((r) => setTimeout(r, 400));
  await api.command("run");
  await waitFor("break at Stop in Mod496", async () => {
    return (await api.state()).debugMode === "break" ? true : null;
  }, { budgetMs: 10000 });
  await api.act("openPanel", { panel: "locals" });

  const localRows = async () => (await api.locals()).rows ?? [];
  const toggleLocal = async (expression, depth) => {
    await waitFor(`locals UI synced before toggling ${expression}`, async () =>
      (await api.ask("document.querySelectorAll('#locals-table .locals-row:not(.locals-header)').length")) === (await localRows()).length,
      { budgetMs: 6000 });
    const clicked = await api.ask(`(() => {
      const row = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')].find((r) =>
        r.querySelector('.locals-toggle')?.getAttribute('aria-label')?.split(' ')[1] === ${JSON.stringify(expression)}
        && (r.querySelector('.locals-name')?.style.paddingInlineStart || r.querySelector('.locals-name')?.style.paddingLeft) === '${depth * 14}px');
      const btn = row?.querySelector('.locals-toggle');
      btn?.click();
      return !!btn;
    })()`);
    if (!clicked) throw new Error(`no expander for ${expression} at depth ${depth}`);
  };

  await waitFor("arr visible in Locals", async () =>
    (await localRows()).some((r) => r.depth === 0 && r.expression === "arr") ? true : null,
    { budgetMs: 8000 });
  await toggleLocal("arr", 0);
  await waitFor("arr(1..3) visible at depth 1", async () => {
    const rows = await localRows();
    return rows.some((r) => r.depth === 1 && r.expression === "arr(1)")
      && rows.some((r) => r.depth === 1 && r.expression === "arr(2)")
      && rows.some((r) => r.depth === 1 && r.expression === "arr(3)") ? rows : null;
  }, { budgetMs: 8000 });

  await toggleLocal("arr(1)", 1);
  const afterArr1 = await waitFor("arr(1,1) and arr(1,2) visible at depth 2 with arr(2) still depth 1", async () => {
    const rows = await localRows();
    const a11 = rows.find((r) => r.expression === "arr(1,1)");
    const a2 = rows.find((r) => r.expression === "arr(2)");
    return a11?.depth === 2 && a2 ? rows : null;
  }, { budgetMs: 8000 });

  await toggleLocal("arr(2)", 1);
  const afterArr2 = await waitFor("arr(2,1) and arr(2,2) visible at depth 2 with arr(3) still depth 1", async () => {
    const rows = await localRows();
    const a21 = rows.find((r) => r.expression === "arr(2,1)");
    const a3 = rows.find((r) => r.expression === "arr(3)");
    return a21?.depth === 2 && a3 ? rows : null;
  }, { budgetMs: 8000 });

  const shape496 = (afterArr2 ?? []).map((r) => `${r.depth}:${r.expression}=${r.value}`);
  check(
    "#496: expanding arr(1) and arr(2) keeps arr(1..3) at depth 1, arr(1,1..2)/arr(2,1..2) at depth 2, and tailVal at depth 0",
    afterArr1.find((r) => r.expression === "arr(2)")?.depth === 1
      && afterArr2.find((r) => r.expression === "arr(1)")?.depth === 1
      && afterArr2.find((r) => r.expression === "arr(1,1)")?.depth === 2
      && afterArr2.find((r) => r.expression === "arr(2)")?.depth === 1
      && afterArr2.find((r) => r.expression === "arr(2,1)")?.depth === 2
      && afterArr2.find((r) => r.expression === "arr(2,2)")?.depth === 2
      && afterArr2.find((r) => r.expression === "arr(3)")?.depth === 1
      && afterArr2.find((r) => r.expression === "tailVal")?.depth === 0,
    shape496.join(", "),
  );
  await resetToDesign();
} finally {
  await api.act("search", { close: true }).catch(() => {});
  await resetToDesign();
  if (installedXlideAssert) {
    await api.pane("close", { module: "XlideAssert", project, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: "XlideAssert", project }).catch(() => {});
  }
  for (const name of created.reverse()) {
    await api.component("remove", { name, project }).catch(() => {});
  }
}

done();
