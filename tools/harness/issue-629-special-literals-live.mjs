/*
 * Issue #629: VBA special literals, Me, library qualifiers, glued $ functions,
 * Set/Is prioritization, As New, TypeOf Is, Implements, and # directives live verification.
 *
 * Verifies end-to-end inside a real Excel VBE host with the built WebView2 editor and
 * packaged xlide-engine.exe:
 *   1. Reporter's concrete cases: `SomeMethod Em` offers `Empty` without parens,
 *      `If a = ` / `If a = Em` offer Empty/Null/Nothing/True/False, and accepting
 *      `Empty` in Monaco syncs cleanly to VBE CodeModule and engineSource.
 *   2. Hover describes Empty, Null, Nothing, VBA.Left$ (including on the `$`), and VBA7.
 *   3. Space-triggered `Set obj = ` prioritizes Nothing + New; `If obj Is ` offers Nothing.
 *   4. `Dim x As N` prepends As New; `If TypeOf obj Is ` offers host/project types.
 *   5. `VBA.` offers Left, Strings, vbCrLf; `VBA.Collection` variable offers Add/Count/Item/Remove;
 *      `VBA.Left$` completes without `[Left$]` brackets and resolves signature help + hover.
 *   6. Line-start `#` triggers conditional directives, date-literal `a = #` stays quiet,
 *      accepting `#Const` does not double-hash, and `#If VB` / `#If MY` complete VBA7 / #Const.
 *   7. `Me` is offered and hovered in a class module, omitted in a standard module, and
 *      `Implements ` offers project classes.
 *   8. Full editor/VBE/engine parity (`parityAll()`) holds throughout.
 *
 * Run via:
 *   node tools\harness\run-live.mjs issue-629-special-literals-live.mjs
 */

import { open, reporter, scratchModule, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const projects = (await api.ui()).explorer?.projects ?? [];
const debugProject = projects.find((one) => one.modules?.some((m) => m.name === "Helper"));
const project = debugProject ?? (await api.project());
const { check, done } = reporter();
const projectId = project.projectId ?? project.name;

const suffix = String(process.pid % 100000);
const stdName = `SpecialStd${suffix}`;
const clsName = `SpecialCls${suffix}`;
const ifaceName = `ISpecial${suffix}`;

const stdScratch = scratchModule(api, projectId, stdName);
const clsScratch = scratchModule(api, projectId, clsName);
const ifaceScratch = scratchModule(api, projectId, ifaceName);

const CRLF = "\r\n";

const labelText = (item) =>
  typeof item?.label === "string" ? item.label : (item?.label?.label ?? "");

async function openAndFocusModule(moduleName) {
  await api.pane("open", { module: moduleName, project: projectId });
  await waitFor(
    `${moduleName} active in surface`,
    async () => {
      const ui = await api.ui();
      return ui.focus.model?.toLowerCase().endsWith(`/${moduleName.toLowerCase()}`) ? ui : null;
    },
    { budgetMs: 12000, pollMs: 150 },
  );
  await wait(250);
}

async function loadModuleIntoSurface(moduleName, lines, sentinel) {
  const text = lines.join(CRLF) + CRLF;
  await api.writeModule(moduleName, text, projectId);
  await openAndFocusModule(moduleName);
  const synced = await waitFor(
    `${moduleName} sentinel (${sentinel}) synced to surface`,
    async () => {
      const live = await api.readModule(moduleName, projectId, { live: true });
      const liveText = live.text ?? "";
      return liveText.includes(sentinel) ? liveText : null;
    },
    { budgetMs: 10000, pollMs: 150 },
  );
  await wait(250);
  return synced.replace(/\r\n/g, "\n").split("\n");
}

function findLineAndEndCol(lines, exactSubstr) {
  const lowerNeedle = exactSubstr.toLowerCase();
  const idx = lines.findIndex((line) => line.toLowerCase().includes(lowerNeedle));
  if (idx < 0) {
    throw new Error(`Could not find line containing: ${exactSubstr}`);
  }
  const col = lines[idx].toLowerCase().indexOf(lowerNeedle) + exactSubstr.length + 1;
  return { line: idx + 1, column: col };
}

function findLineAndNeedleCol(lines, exactSubstr, needle, offsetIntoNeedle = 1) {
  const lowerSubstr = exactSubstr.toLowerCase();
  const lowerNeedle = needle.toLowerCase();
  const idx = lines.findIndex((line) => line.toLowerCase().includes(lowerSubstr));
  if (idx < 0) {
    throw new Error(`Could not find line containing: ${exactSubstr}`);
  }
  const lowerLine = lines[idx].toLowerCase();
  const col = lowerLine.indexOf(lowerNeedle, lowerLine.indexOf(lowerSubstr)) + 1 + offsetIntoNeedle;
  return { line: idx + 1, column: col };
}

/** Ensures a line ends with a space in Monaco (VBE strips trailing spaces on writeModule). */
async function ensureTrailingSpace(lines, exactPrefix) {
  const lowerPrefix = exactPrefix.trimEnd().toLowerCase();
  const idx = lines.findIndex((line) => line.trimEnd().toLowerCase().endsWith(lowerPrefix));
  if (idx < 0) {
    throw new Error(`Could not find line ending with: ${exactPrefix}`);
  }
  const lineNumber = idx + 1;
  const current = lines[idx];
  if (current.endsWith(" ")) {
    return { line: lineNumber, column: current.length + 1 };
  }
  await api.act("select", { clear: 1, line: lineNumber, column: current.length + 1 });
  await api.type(" ");
  await wait(120);
  lines[idx] = current + " ";
  return { line: lineNumber, column: lines[idx].length + 1 };
}

function hoverText(res) {
  const contents = res?.data?.contents ?? [];
  return contents.map((c) => (typeof c === "string" ? c : (c?.value ?? ""))).join("\n");
}

try {
  console.log("issue #629: VBA special literals, Me, library qualifiers, $, and # directives\n");
  await api.guard(true, { forget: true });

  await api.component("add", { kind: "class", name: ifaceName, project: projectId });
  await api.writeModule(
    ifaceName,
    ["Option Explicit", "Public Sub Work()", "End Sub"].join(CRLF) + CRLF,
    projectId,
  );

  await api.component("add", { kind: "class", name: clsName, project: projectId });
  await api.component("add", { kind: "module", name: stdName, project: projectId });

  const stdTemplate = [
    "Option Explicit",
    "#Const MY_DEBUG = 1",
    "",
    "Public Sub SomeMethod(ByVal expression As Variant)",
    "End Sub",
    "",
    "Public Sub ProbeCases()",
    "    Dim a As Variant",
    "    Dim obj As Object",
    "    Dim col As VBA.Collection",
    "    SomeMethod Em",
    "    If a =",
    "    If a = Em",
    "    If a = Empty Then",
    "    a = Null",
    "    Set obj = Nothing",
    "    If obj Is",
    "    Set obj =",
    "    Dim x As N",
    "    If TypeOf obj Is",
    "    a = VBA.",
    "    col.",
    "    a = VBA.Left$",
    '    a = VBA.Left$("abc", 1)',
    "    a = VBA.Left$(",
    "    #",
    "    a = #",
    "    #If VB",
    "    #If MY",
    "#If VBA7 Then",
    "#End If",
    "    a = M",
    "End Sub",
  ];

  const stdLines = await loadModuleIntoSurface(stdName, stdTemplate, "Public Sub ProbeCases()");

  // 1. Reporter's exact repros: parenless call argument & comparison expression
  const parenlessPos = findLineAndEndCol(stdLines, "SomeMethod Em");
  const parenlessComp = await api.act("completions", parenlessPos);
  const parenlessLabels = (parenlessComp.data ?? []).map(labelText);
  check(
    "parenless Variant call argument offers Empty",
    parenlessLabels.includes("Empty"),
    parenlessLabels.slice(0, 8).join(", "),
  );

  const cmpAllPos = await ensureTrailingSpace(stdLines, "If a =");
  const cmpAllComp = await api.act("completions", cmpAllPos);
  const cmpAllLabels = (cmpAllComp.data ?? []).map(labelText);
  check(
    "comparison expression offers Empty, Null, Nothing, True, and False",
    ["Empty", "Null", "Nothing", "True", "False"].every((lit) => cmpAllLabels.includes(lit)),
    cmpAllLabels.filter((l) => ["Empty", "Null", "Nothing", "True", "False"].includes(l)).join(", "),
  );

  const cmpEmPos = findLineAndEndCol(stdLines, "If a = Em");
  const cmpEmComp = await api.act("completions", cmpEmPos);
  const cmpEmLabels = (cmpEmComp.data ?? []).map(labelText);
  check(
    "comparison expression with partial prefix Em offers Empty",
    cmpEmLabels.includes("Empty"),
    cmpEmLabels.slice(0, 8).join(", "),
  );

  // 2. Hovers on Empty, Null, Nothing
  const emptyHover = await api.act("hover", findLineAndNeedleCol(stdLines, "If a = Empty Then", "Empty", 2));
  const nullHover = await api.act("hover", findLineAndNeedleCol(stdLines, "a = Null", "Null", 2));
  const nothingHover = await api.act("hover", findLineAndNeedleCol(stdLines, "Set obj = Nothing", "Nothing", 2));
  check(
    "hover describes Empty, Null, and Nothing special literals",
    hoverText(emptyHover).includes("Empty As Variant") &&
      hoverText(nullHover).includes("Null As Variant") &&
      hoverText(nothingHover).includes("Nothing As Object"),
    JSON.stringify({
      empty: hoverText(emptyHover).slice(0, 60),
      null: hoverText(nullHover).slice(0, 60),
      nothing: hoverText(nothingHover).slice(0, 60),
    }),
  );

  // 3. Space-triggered object Is and Set assignment prioritization
  const isSpacePos = await ensureTrailingSpace(stdLines, "If obj Is");
  const isSpaceComp = await api.act("completions", { ...isSpacePos, trigger: " " });
  const isSpaceLabels = (isSpaceComp.data ?? []).map(labelText);
  check(
    "Space after object comparison Is offers Nothing",
    isSpaceLabels.length === 1 && isSpaceLabels[0] === "Nothing",
    JSON.stringify(isSpaceLabels),
  );

  const setSpacePos = await ensureTrailingSpace(stdLines, "Set obj =");
  const setSpaceComp = await api.act("completions", { ...setSpacePos, trigger: " " });
  const setSpaceLabels = (setSpaceComp.data ?? []).map(labelText);
  check(
    "Space after Set assignment offers Nothing and New",
    setSpaceLabels.includes("Nothing") && setSpaceLabels.includes("New"),
    JSON.stringify(setSpaceLabels),
  );

  // 4. As New and TypeOf ... Is
  const asNewPos = findLineAndEndCol(stdLines, "Dim x As N");
  const asNewComp = await api.act("completions", asNewPos);
  const asNewLabels = (asNewComp.data ?? []).map(labelText);
  check(
    "Dim x As N prepends As New keyword completion",
    asNewLabels[0] === "New",
    asNewLabels.slice(0, 6).join(", "),
  );

  const typeOfPos = await ensureTrailingSpace(stdLines, "If TypeOf obj Is");
  const typeOfComp = await api.act("completions", { ...typeOfPos, trigger: " " });
  const typeOfLabels = (typeOfComp.data ?? []).map(labelText);
  check(
    "Space after TypeOf <expr> Is offers host and project types",
    typeOfLabels.includes("Worksheet") && typeOfLabels.includes(clsName),
    typeOfLabels.slice(0, 8).join(", "),
  );

  // 5. VBA. library qualifiers, VBA.Collection, and VBA.Left$ completion/hover/signature
  const vbaDotPos = findLineAndEndCol(stdLines, "a = VBA.");
  const vbaDotComp = await api.act("completions", { ...vbaDotPos, trigger: "." });
  const vbaDotLabels = (vbaDotComp.data ?? []).map(labelText);
  check(
    "VBA. offers Left, Strings, and vbCrLf",
    ["Left", "Strings", "vbCrLf"].every((m) => vbaDotLabels.includes(m)),
    vbaDotLabels.slice(0, 12).join(", "),
  );

  const colDotPos = findLineAndEndCol(stdLines, "col.");
  const colDotComp = await api.act("completions", { ...colDotPos, trigger: "." });
  const colDotLabels = (colDotComp.data ?? []).map(labelText);
  check(
    "VBA.Collection variable offers Add, Count, Item, and Remove",
    ["Add", "Count", "Item", "Remove"].every((m) => colDotLabels.includes(m)),
    colDotLabels.join(", "),
  );

  const leftDollarPos = findLineAndEndCol(stdLines, "a = VBA.Left$");
  const leftDollarComp = await api.act("completions", leftDollarPos);
  const leftDollarLabels = (leftDollarComp.data ?? []).map(labelText);
  check(
    "VBA.Left$ offers Left$ completion without invalid brackets",
    leftDollarLabels.includes("Left$") && !leftDollarLabels.includes("[Left$]"),
    JSON.stringify(leftDollarLabels),
  );

  // Hover specifically right on the trailing `$` character of `VBA.Left$`!
  const leftDollarCharPos = findLineAndNeedleCol(stdLines, 'a = VBA.Left$("abc", 1)', "Left$", 4);
  const leftDollarHover = await api.act("hover", leftDollarCharPos);
  check(
    "hover right on the $ suffix of VBA.Left$ resolves the string function",
    hoverText(leftDollarHover).includes("Left$"),
    hoverText(leftDollarHover).slice(0, 90),
  );

  const leftSigPos = findLineAndEndCol(stdLines, "a = VBA.Left$(");
  const leftSig = await api.act("signature", leftSigPos);
  const sigLabel = leftSig?.data?.signatures?.[0]?.label ?? "";
  check(
    "signature help inside VBA.Left$( resolves Left$",
    leftSig.did && sigLabel.includes("Left$"),
    sigLabel,
  );

  // 6. Conditional compilation `#` directives, quiet date literal, `#If VB`/`#If MY`, VBA7 hover
  const hashLinePos = findLineAndEndCol(stdLines, "    #");
  const hashComp = await api.act("completions", { ...hashLinePos, trigger: "#" });
  const hashLabels = (hashComp.data ?? []).map(labelText);
  check(
    "line-start # triggers conditional compilation directives",
    hashLabels.includes("#Const") && hashLabels.some((l) => l.startsWith("#If")),
    hashLabels.join(", "),
  );

  const dateHashPos = findLineAndEndCol(stdLines, "a = #");
  const dateHashComp = await api.act("completions", { ...dateHashPos, trigger: "#" });
  check(
    "date-literal # stays quiet without firing directive popup",
    (dateHashComp.data ?? []).length === 0,
    `${(dateHashComp.data ?? []).length} item(s)`,
  );

  const condVbaPos = findLineAndEndCol(stdLines, "#If VB");
  const condVbaLabels = ((await api.act("completions", condVbaPos)).data ?? []).map(labelText);
  const condMyPos = findLineAndEndCol(stdLines, "#If MY");
  const condMyLabels = ((await api.act("completions", condMyPos)).data ?? []).map(labelText);
  const freshStdLines = ((await api.readModule(stdName, projectId, { live: true })).text ?? "")
    .replace(/\r\n/g, "\n")
    .split("\n");
  const vba7Hover = await api.act("hover", findLineAndNeedleCol(freshStdLines, "#If VBA7 Then", "VBA7", 2));
  const myDebugHover = await api.act("hover", findLineAndNeedleCol(freshStdLines, "#Const MY_DEBUG = 1", "MY_DEBUG", 2));
  check(
    "#If expression completes VBA7 and module #Const, and hovers VBA7 + MY_DEBUG",
    condVbaLabels.includes("VBA7") &&
      condMyLabels.includes("MY_DEBUG") &&
      hoverText(vba7Hover).includes("VBA7") &&
      hoverText(myDebugHover).includes("MY_DEBUG"),
    JSON.stringify({
      condVba: condVbaLabels.slice(0, 6),
      condMy: condMyLabels.slice(0, 6),
      vba7Hover: hoverText(vba7Hover).slice(0, 60),
      myDebugHover: hoverText(myDebugHover).slice(0, 60),
    }),
  );

  // 7. Me omitted in standard module, offered + hovered in class module, and Implements offers classes
  const stdMePos = findLineAndEndCol(stdLines, "a = M");
  const stdMeLabels = ((await api.act("completions", stdMePos)).data ?? []).map(labelText);
  check(
    "Me is omitted in standard module completions",
    !stdMeLabels.includes("Me"),
    stdMeLabels.filter((l) => l === "Me").join(", "),
  );

  const clsTemplate = [
    "Option Explicit",
    "Implements",
    "Public Sub SelfCheck()",
    "    Dim o As Object",
    "    Set o = M",
    "    Set o = Me",
    "End Sub",
  ];
  const clsLines = await loadModuleIntoSurface(clsName, clsTemplate, "Public Sub SelfCheck()");

  const clsMePos = findLineAndEndCol(clsLines, "Set o = M");
  const clsMeComp = await api.act("completions", clsMePos);
  const clsMeItem = (clsMeComp.data ?? []).find((one) => labelText(one) === "Me");
  const clsMeHover = await api.act("hover", findLineAndNeedleCol(clsLines, "Set o = Me", "Me", 1));
  const implPos = await ensureTrailingSpace(clsLines, "Implements");
  const implComp = await api.act("completions", { ...implPos, trigger: " " });
  const implLabels = (implComp.data ?? []).map(labelText);
  // Remove the probe's trailing space so VBE and Monaco settle in full parity on clsName.
  await api.act("press", { key: "Backspace" });
  await wait(150);
  check(
    "class module offers and hovers Me, and Implements offers project interfaces",
    Boolean(clsMeItem) &&
      hoverText(clsMeHover).includes("Me") &&
      implLabels.includes(ifaceName),
    JSON.stringify({
      meDetail: clsMeItem?.detail,
      meHover: hoverText(clsMeHover).slice(0, 60),
      hasIface: implLabels.includes(ifaceName),
    }),
  );

  // 8. Live Monaco completion acceptance + VBE/Engine parity check (Empty without parens,
  //    VBA.Left$ without [Left$] or double $, and #Const without double #).
  const acceptTemplate = [
    "Option Explicit",
    "",
    "Public Sub SomeMethod(ByVal expression As Variant)",
    "End Sub",
    "",
    "Public Sub AcceptVerify()",
    "    Dim s As String",
    "    SomeMethod Emp",
    "    s = VBA.Left$",
    "#Con",
    "End Sub",
  ];
  const acceptLines = await loadModuleIntoSurface(stdName, acceptTemplate, "Public Sub AcceptVerify()");

  async function triggerAndClickSuggestion(lineNumber, column, expectedLabel) {
    await api.act("select", { clear: 1, line: lineNumber, column });
    await api.act("editorAction", { id: "editor.action.triggerSuggest" });
    await waitFor(
      `suggest widget visible with ${expectedLabel}`,
      async () => {
        const rows = await api.ask(`(() => {
          const els = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")];
          const labels = els.map(el => el.querySelector(".label-name")?.textContent?.trim() ?? "");
          return labels.includes(${JSON.stringify(expectedLabel)}) ? labels : null;
        })()`);
        return rows;
      },
      { budgetMs: 8000, pollMs: 100 },
    );
    const clicked = await api.ask(`(() => {
      const els = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")];
      const match = els.find(el => (el.querySelector(".label-name")?.textContent?.trim() ?? "") === ${JSON.stringify(expectedLabel)});
      if (!match) return false;
      const r = match.getBoundingClientRect();
      const opts = { bubbles: true, cancelable: true, view: window, button: 0, buttons: 1, clientX: r.left + r.width / 2, clientY: r.top + r.height / 2 };
      match.dispatchEvent(new MouseEvent("mousedown", opts));
      match.dispatchEvent(new MouseEvent("mouseup", { ...opts, buttons: 0 }));
      match.dispatchEvent(new MouseEvent("click", { ...opts, buttons: 0 }));
      return true;
    })()`);
    await wait(350);
    // Leave snippet mode if a snippet placeholder became active (e.g., `#Const`).
    await api.act("press", { key: "Escape" });
    await wait(150);
    return clicked;
  }

  const empLineIdx = acceptLines.findIndex((l) => l.includes("SomeMethod Emp"));
  const clickedEmpty = await triggerAndClickSuggestion(
    empLineIdx + 1,
    acceptLines[empLineIdx].length + 1,
    "Empty",
  );

  const leftLineIdx = acceptLines.findIndex((l) => l.includes("s = VBA.Left$"));
  const clickedLeft = await triggerAndClickSuggestion(
    leftLineIdx + 1,
    acceptLines[leftLineIdx].length + 1,
    "Left$",
  );

  const constLineIdx = acceptLines.findIndex((l) => l.includes("#Con"));
  const clickedConst = await triggerAndClickSuggestion(
    constLineIdx + 1,
    acceptLines[constLineIdx].length + 1,
    "#Const",
  );

  const monacoAfterAccept = (await api.readModule(stdName, projectId, { live: true })).text ?? "";
  // Wait for host write-back settle, then check exact line text across Monaco, VBE CodeModule, and engineSource!
  const settledVbe = await waitFor(
    "accepted Empty, Left$, and #Const written back to VBE",
    async () => {
      const vbe = await api.readModule(stdName, projectId, { live: false });
      const txt = vbe.text ?? "";
      return txt.includes("SomeMethod Empty") && txt.includes("#Const ") ? txt : null;
    },
    { budgetMs: 12000, pollMs: 200 },
  ).catch((err) => {
    console.log("  debug monacoAfterAccept:\n" + monacoAfterAccept);
    throw err;
  });
  await wait(500);
  const monacoLive = (await api.readModule(stdName, projectId, { live: true })).text ?? "";
  const engineInfo = await api.engineSource(stdName, { text: true });
  const engineSrc = engineInfo?.engineText ?? "";
  const parity = await api.parityAll();

  check(
    "accepting Empty, VBA.Left$, and #Const in live Monaco produces exact code with full VBE/engine parity",
    clickedEmpty &&
      clickedLeft &&
      clickedConst &&
      monacoLive.includes("SomeMethod Empty") &&
      !monacoLive.includes("SomeMethod Empty(") &&
      monacoLive.includes("s = VBA.Left$") &&
      !monacoLive.includes("VBA.Left$$") &&
      !monacoLive.includes("[Left$]") &&
      monacoLive.includes("#Const ") &&
      !monacoLive.includes("##Const") &&
      settledVbe.includes("SomeMethod Empty") &&
      (!engineInfo?.engineHolds || engineSrc.includes("SomeMethod Empty")) &&
      Boolean(parity?.agreed),
    JSON.stringify({
      clicked: { clickedEmpty, clickedLeft, clickedConst },
      hasEmpty: monacoLive.includes("SomeMethod Empty"),
      hasLeftDollar: monacoLive.includes("s = VBA.Left$"),
      hasDoubleDollar: monacoLive.includes("VBA.Left$$"),
      hasDoubleHash: monacoLive.includes("##Const"),
      engineHolds: engineInfo?.engineHolds,
      engineHasEmpty: engineSrc.includes("SomeMethod Empty"),
      parityAgreed: parity?.agreed,
      parityStale: parity?.stale?.map((s) => s.module),
    }),
  );
} finally {
  await stdScratch.dispose();
  await clsScratch.dispose();
  await ifaceScratch.dispose();
}

process.exit(done() ? 1 : 0);
