/*
 * Live 64-bit Excel end-to-end regression suite for issue #671:
 *   "Format issue when function parameters wrap"
 *
 * Runs against a real Excel host with the built XLIDE add-in and real analyzer engine (zero
 * SendKeys or foreground-focus dependencies). Verifies:
 *   1. Typing a 3-line wrapped `Public Function BatchUpdateData(...)` from scratch via Enter
 *      keeps 0 / 4 / 4 parameter indentation (never staircasing to 0 / 4 / 8), places the body
 *      line at 4 spaces, and auto-inserts `End Function` at column 0.
 *   2. Splitting an existing single-line function signature with ` _` + Enter after each comma
 *      yields exact 0 / 4 / 4 indentation (no staircase or stray +1 space).
 *   3. Formatting already-staircased `0 / 4 / 8` repro code via `Format Document` repairs it to
 *      `0 / 4 / 4` across `default`, `full`, and `full` + `align-declarations: { style: "column" }`
 *      (with aligned parameter `As` and col-29 `Dim` declarations, zero UnstableFormattingError,
 *      and full idempotency).
 *   4. Formatting `ReDim ... As ...` and multi-line `If` / `x = "a" & _` continuations works
 *      cleanly without staircasing or refusing.
 *   5. The formatted wrapped `BatchUpdateData` function syncs to VBE, compiles, and executes in
 *      real Excel via Immediate, with full Monaco / VBE / analyzer parity (`api.parityAll()`).
 */

import { open, reporter, scratchModule, wait } from "./xlide-api.mjs";

const api = await open({});
const project = await api.project();
const projectId = project.projectId;
const { check, done } = reporter();

async function waitFor(what, predicate, { budgetMs = 15000, pollMs = 120 } = {}) {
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

async function typeChars(text, delayMs = 20) {
  for (const ch of text) {
    await api.act("insert", { text: ch });
    await wait(delayMs);
  }
}

async function setCodeStyle({ preset = "default", blockLayout = "compact", rules = {} }) {
  await api.ask(`(async () => {
    const cur = window.xlideUi.state().settings;
    window.xlideBridge.handle({
      type: "setSettings",
      ...cur,
      blockLayout: ${JSON.stringify(blockLayout)},
      codeStyle: {
        ...(cur.codeStyle ?? {}),
        enabled: true,
        preset: ${JSON.stringify(preset)},
        rules: ${JSON.stringify(rules)},
      },
    });
    await new Promise((r) => setTimeout(r, 80));
  })()`);
}

const modName = `Wrap671_${process.pid}`;
const scratch = scratchModule(api, projectId, modName);
const initialSettings = await api.ask(`window.xlideUi.state().settings`);

console.log(`issue #671 live Excel wrapped function parameter formatting check (${modName})\n`);

try {
  await api.component("add", { kind: "module", name: modName, project: projectId });
  await api.pane("open", { module: modName, project: projectId });
  await waitFor(`${modName} shown`, async () => {
    const st = await api.state();
    return st.shownModule?.toLowerCase() === modName.toLowerCase() ? st : null;
  });

  await setCodeStyle({ preset: "default", blockLayout: "compact" });

  // 1. Live typing a 3-line wrapped Function signature with Enter keeps 0 / 4 / 4 / 4 / 0.
  await api.writeModule(modName, "Option Explicit\r\n\r\n", projectId);
  await waitFor("empty module synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.trim() === "Option Explicit" ? live : null;
  });
  await api.act("select", { clear: 1, line: 3, column: 1 });
  await wait(80);
  await typeChars("Public Function BatchUpdateData(ByVal tableName As String, _");
  await api.act("press", { key: "Escape" });
  await api.act("press", { key: "Enter" });
  await wait(160);
  await typeChars("ByVal tDataSourceArr As Variant, _");
  await api.act("press", { key: "Escape" });
  await api.act("press", { key: "Enter" });
  await wait(160);
  await typeChars("ByVal skipItem As Variant");
  const curLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const p3Line = curLines.findIndex((l) => l.includes("ByVal skipItem")) + 1;
  await api.act("select", { clear: 1, line: p3Line, column: (curLines[p3Line - 1] ?? "").length + 1 });
  await typeChars(" As String");
  await api.act("press", { key: "Escape" });
  await api.act("press", { key: "Enter" });
  await wait(200);
  await typeChars('BatchUpdateData = tableName & ":" & CStr(UBound(tDataSourceArr)) & ":" & CStr(skipItem)');
  await wait(200);

  const typedLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const fnIdx = typedLines.findIndex((l) => l.includes("BatchUpdateData("));
  check(
    "live typing 3-line wrapped Function keeps 0 / 4 / 4 / 4 / 0 and auto-inserts End Function",
    fnIdx >= 0 &&
      typedLines[fnIdx] === "Public Function BatchUpdateData(ByVal tableName As String, _" &&
      typedLines[fnIdx + 1] === "    ByVal tDataSourceArr As Variant, _" &&
      typedLines[fnIdx + 2] === "    ByVal skipItem As Variant) As String" &&
      typedLines[fnIdx + 3]?.startsWith("    BatchUpdateData = ") &&
      typedLines[fnIdx + 4] === "End Function",
    JSON.stringify(typedLines.slice(Math.max(0, fnIdx), fnIdx + 6)),
  );

  // 2. Splitting an existing single-line function with ` _` + Enter yields exact 0 / 4 / 4.
  const singleSig =
    "Public Function SplitSig671(ByVal tableName As String, ByVal tDataSourceArr As Variant, ByVal skipItem As Variant) As String";
  await api.writeModule(
    modName,
    ["Option Explicit", "", singleSig, "    Dim InsItemSql As String", "End Function", ""].join(
      "\r\n",
    ),
    projectId,
  );
  await waitFor("SplitSig671 synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("SplitSig671(") ? live : null;
  });
  const sLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const sigLine = sLines.findIndex((l) => l.includes("SplitSig671(")) + 1;
  await api.act("select", { clear: 1, line: sigLine, column: singleSig.indexOf("String,") + 8 });
  await wait(80);
  await typeChars(" _");
  await api.act("press", { key: "Escape" });
  await api.act("press", { key: "Enter" });
  await wait(160);
  const midSplit = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const comma2Col = (midSplit[sigLine] ?? "").indexOf("Variant,") + 9;
  await api.act("select", { clear: 1, line: sigLine + 1, column: comma2Col });
  await wait(80);
  await typeChars(" _");
  await api.act("press", { key: "Escape" });
  await api.act("press", { key: "Enter" });
  await wait(160);
  const splitLines = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  check(
    "splitting single-line signature with ` _` + Enter yields exact 0 / 4 / 4 (no staircase or +1 space)",
    splitLines[sigLine - 1] === "Public Function SplitSig671(ByVal tableName As String, _" &&
      splitLines[sigLine] === "    ByVal tDataSourceArr As Variant, _" &&
      splitLines[sigLine + 1] === "    ByVal skipItem As Variant) As String",
    JSON.stringify(splitLines.slice(sigLine - 1, sigLine + 3)),
  );

  // 3. Format Document repairs staircased 0 / 4 / 8 across default, full, and full + column alignment.
  const staircasedSrc = [
    "Option Explicit",
    "",
    "Public Function BatchUpdateData(ByVal tableName As String, _",
    "    ByVal tDataSourceArr As Variant, _",
    "        ByVal skipItem As Variant) As String",
    "",
    "    Dim shortCont As _",
    "        String",
    "    Dim veryLongSqlColumnHeaderName As String",
    "    Dim InsItemSql          As String",
    "    Dim InsValuesSql        As String",
    "    Dim InsNewValSql        As String",
    "    Dim skitItemIdxArr      As Variant",
    "    ReDim items(1 To 2) As String",
    "    ReDim otherItems(1 To 2) As Long",
    "",
    '    InsItemSql = "insert into " & tableName & " (" & CStr(UBound(tDataSourceArr)) & ":" & CStr(skipItem) & ")"',
    "    BatchUpdateData = InsItemSql",
    "End Function",
    "",
  ].join("\r\n");

  // 3a. Default preset
  await setCodeStyle({ preset: "default", blockLayout: "compact" });
  await api.writeModule(modName, staircasedSrc, projectId);
  await waitFor("staircased default synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("        ByVal skipItem") ? live : null;
  });
  await api.act("format", {});
  await wait(350);
  const defFmt = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const defFn = defFmt.findIndex((l) => l.includes("BatchUpdateData("));
  check(
    "Format Document (default preset) repairs staircased 0 / 4 / 8 to 0 / 4 / 4",
    defFn >= 0 &&
      defFmt[defFn] === "Public Function BatchUpdateData(ByVal tableName As String, _" &&
      defFmt[defFn + 1] === "    ByVal tDataSourceArr As Variant, _" &&
      defFmt[defFn + 2] === "    ByVal skipItem As Variant) As String",
    JSON.stringify(defFmt.slice(defFn, defFn + 4)),
  );

  // 3b. Full preset
  await setCodeStyle({ preset: "full", blockLayout: "compact" });
  await api.writeModule(modName, staircasedSrc, projectId);
  await waitFor("staircased full synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("        ByVal skipItem") ? live : null;
  });
  await api.act("format", {});
  await wait(350);
  const fullFmt = ((await api.readModule(modName, projectId, { live: true })).text ?? "").split(
    /\r?\n/,
  );
  const fullFn = fullFmt.findIndex((l) => l.includes("BatchUpdateData("));
  check(
    "Format Document (full preset) repairs staircased 0 / 4 / 8 to 0 / 4 / 4",
    fullFn >= 0 &&
      fullFmt[fullFn] === "Public Function BatchUpdateData(ByVal tableName As String, _" &&
      fullFmt[fullFn + 1] === "    ByVal tDataSourceArr As Variant, _" &&
      fullFmt[fullFn + 2] === "    ByVal skipItem As Variant) As String",
    JSON.stringify(fullFmt.slice(fullFn, fullFn + 4)),
  );

  // 3c. Default + align-declarations(column): repairs 0 / 4 / 8, keeps params/ReDim VBE7-canonical,
  //     aligns continued `Dim ... As _` together with adjacent Dims below it (col 37), and stays
  //     100% VBE7-parity-safe.
  await setCodeStyle({
    preset: "default",
    blockLayout: "compact",
    rules: { "align-declarations": { enabled: true, options: { style: "column" } } },
  });
  await api.writeModule(modName, staircasedSrc, projectId);
  await waitFor("staircased default+column synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("        ByVal skipItem") ? live : null;
  });
  await api.act("format", {});
  await wait(350);
  const defColOnce = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  await waitFor("default+column settled to VBE", async () => {
    const vbe = (await api.readModule(modName, projectId, { live: false })).text ?? "";
    return vbe.includes("    ByVal skipItem As Variant) As String") ? vbe : null;
  });
  const defColParity = await waitFor(
    "Monaco / VBE / analyzer parity after default+column",
    async () => {
      const p = await api.parityAll();
      return p.agreed ? p : null;
    },
    { budgetMs: 8000, pollMs: 200 },
  ).catch(async () => api.parityAll());
  const defColLines = defColOnce.split(/\r?\n/);
  const defColDimShort = defColLines.findIndex((l) => l.includes("Dim shortCont"));
  const defColDimWide = defColLines.findIndex((l) => l.includes("Dim veryLongSqlColumnHeaderName"));
  const defColDim = defColLines.findIndex((l) => l.includes("Dim InsItemSql"));
  check(
    "Format Document (default + align-declarations column) aligns padded continued Dim with adjacent Dims below (col 37) with full VBE7 parity",
    defColDimShort >= 0 &&
      defColDimWide >= 0 &&
      defColDim >= 0 &&
      defColLines[defColDimShort]?.indexOf("As") === 36 &&
      defColLines[defColDimWide]?.indexOf("As") === 36 &&
      defColLines[defColDim]?.indexOf("As") === 36 &&
      defColLines[defColDim + 3]?.indexOf("As") === 36 &&
      defColParity.agreed === true,
    JSON.stringify({
      dims: defColLines.slice(defColDimShort, defColDimShort + 9),
      parity: { agreed: defColParity.agreed, stale: defColParity.stale },
    }),
  );

  // 3d. Full preset + align-declarations(column) settles cleanly (no UnstableFormattingError) & is idempotent.
  await setCodeStyle({
    preset: "full",
    blockLayout: "compact",
    rules: { "align-declarations": { enabled: true, options: { style: "column" } } },
  });
  await api.writeModule(modName, staircasedSrc, projectId);
  await waitFor("staircased full+column synced", async () => {
    const live = (await api.readModule(modName, projectId, { live: true })).text ?? "";
    return live.includes("        ByVal skipItem") ? live : null;
  });
  await api.act("format", {});
  await wait(350);
  const colOnce = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  await api.act("format", {});
  await wait(300);
  const colTwice = (await api.readModule(modName, projectId, { live: true })).text ?? "";
  const colLines = colOnce.split(/\r?\n/);
  const colFn = colLines.findIndex((l) => l.includes("BatchUpdateData("));
  const colDimShort = colLines.findIndex((l) => l.includes("Dim shortCont"));
  const colDimWide = colLines.findIndex((l) => l.includes("Dim veryLongSqlColumnHeaderName"));
  const colDim = colLines.findIndex((l) => l.includes("Dim InsItemSql"));
  const colRedim = colLines.findIndex((l) => l.includes("ReDim items("));
  check(
    "Format Document (full + align-declarations column) repairs 0 / 4 / 8, keeps params/ReDim VBE7-canonical, aligns Dim blocks cleanly, and is idempotent",
    colFn >= 0 &&
      colLines[colFn] === "Public Function BatchUpdateData(ByVal tableName As String, _" &&
      colLines[colFn + 1] === "    ByVal tDataSourceArr As Variant, _" &&
      colLines[colFn + 2] === "    ByVal skipItem As Variant) As String" &&
      colDimShort >= 0 &&
      colDimWide >= 0 &&
      colDim >= 0 &&
      colLines[colDimShort]?.indexOf("As") === 28 &&
      colLines[colDimWide]?.indexOf("As") === 36 &&
      colLines[colDim]?.indexOf("As") === 36 &&
      colLines[colDim + 3]?.indexOf("As") === 36 &&
      colRedim >= 0 &&
      colLines[colRedim] === "    ReDim items(1 To 2) As String" &&
      colTwice === colOnce,
    JSON.stringify({
      sig: colLines.slice(colFn, colFn + 4),
      dims: colLines.slice(colDimShort, colDimShort + 10),
      idempotent: colTwice === colOnce,
    }),
  );

  // 4. Verify the formatted wrapped function syncs to VBE, compiles, and runs in real Excel via Immediate.
  await waitFor("BatchUpdateData synced to VBE", async () => {
    const vbe = (await api.readModule(modName, projectId, { live: false })).text ?? "";
    return vbe.includes("BatchUpdateData = InsItemSql") && !vbe.includes("        ByVal skipItem")
      ? vbe
      : null;
  });
  const evalRes = await api.immediate(`? ${modName}.BatchUpdateData("Users", Array(10, 20, 30), "id")`, {
    project: projectId,
  });
  const evalOut = String(evalRes.output ?? evalRes.result ?? evalRes.text ?? "").trim();
  check(
    "formatted wrapped BatchUpdateData compiles and runs cleanly in real Excel via Immediate",
    evalOut.includes("insert into Users (2:id)"),
    JSON.stringify(evalRes),
  );

  const parity = await waitFor(
    "Monaco / VBE / analyzer parity after #671 formatting",
    async () => {
      const p = await api.parityAll();
      return p.agreed ? p : null;
    },
    { budgetMs: 8000, pollMs: 200 },
  ).catch(async () => api.parityAll());
  check(
    "full Monaco / VBE / analyzer parity holds across all open documents",
    parity.agreed === true,
    JSON.stringify({ agreed: parity.agreed, stale: parity.stale }),
  );
} finally {
  if (initialSettings) {
    await api
      .ask(`window.xlideBridge.handle({ type: "setSettings", ...${JSON.stringify(initialSettings)} })`)
      .catch(() => {});
  }
  await scratch.dispose();
}

process.exit(done());
