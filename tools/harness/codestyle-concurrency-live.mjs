/*
 * Adversarial Live Excel Concurrency & Desync Torture Suite for Code Style (#570).
 *
 * Hammers every async boundary across Monaco, WebView2 IPC, C# Shim write-back debounce,
 * Native VBE CodeModule / commit-rewrite, Analyzer Engine incremental didChange, multi-tab
 * switching, settings echoes, Format-on-Save handshake, Quick Fix, locale loading, and
 * large-module formatting:
 *
 *   K01  Rapid 0ms Code Style modal checkbox/input clicks (lost-update / stale host echo race)
 *   K02  Overlapping triple Format-on-Save + immediate tab switch (wrong-module / double-save race)
 *   K03  Zero-delay Format Document + LF<->CRLF EOL + Undo/Redo + Format Selection storm
 *   K04  Mid-debounce rapid typing + Enter auto-style (17 rules) + immediate Format Document race
 *   K05  Multi-tab rapid ping-pong formatting + Undo/Redo across 3 open modules + Excel execution
 *   K06  Concurrent 10-way settings storm while Code Style modal is open
 *   K07  External host writeModule racing with Monaco Format Document + write-back settle check
 *   K08  Native VBE commit-rewrite vs all-17-rule Enter auto-style ping-pong loop check
 *   K09  Concurrent Quick Fix (Declare Variable + align) + immediate Enter + Format Document
 *   K10  Rapid Custom Preset Save As -> Edit -> Save -> Rename -> Import JSON -> Delete storm
 *   K11  Concurrent overlapping language switch storm (ja -> ar -> de -> he -> en) with modal open
 *   K12  Large ~650-line / 25-procedure module Format -> Undo -> Redo -> Format + perf + execution
 *
 * Run against DebugFixture.xlsm:
 *   node tools\harness\codestyle-concurrency-live.mjs
 */

import { open, reporter, wait } from "./xlide-api.mjs";

const api = await open({});
const { check, done } = reporter();
const CRLF = "\r\n";

const projectsResp = await api.projects();
const projectRows = projectsResp.projects ?? [];
const project =
  projectRows.find((one) => /debugfixture/i.test(one.project ?? "")) ??
  projectRows.find((one) => !/^personal\.xlsb$/i.test(one.project ?? "")) ??
  projectRows[0];

if (!project || /^personal\.xlsb$/i.test(project.project ?? "")) {
  console.log("FAIL no disposable fixture workbook is open (refusing to touch PERSONAL.XLSB)");
  process.exit(1);
}

console.log(`Live Excel Concurrency & Desync Torture Suite on project: ${project.project}\n`);

const MOD_A = "CsConcA";
const MOD_B = "CsConcB";
const MOD_C = "CsConcC";
const initialSettings = await api.settings();

const LINE_COMMIT_RULES = [
  "rem-comments",
  "comment-space",
  "let-keyword",
  "next-variable",
  "keyword-case",
  "identifier-case",
  "numeric-literals",
  "date-literals",
  "statement-form",
  "call-keyword",
  "split-statements",
  "one-declaration-per-line",
  "spacing",
  "wrap-lines",
  "align-declarations",
  "trailing-comments",
  "trailing-whitespace",
];

const normText = (t) => String(t ?? "").replace(/\r\n?/g, "\n").replace(/\s+$/, "");

async function until(what, predicate, budgetMs = 15000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const ans = await predicate();
    if (ans) return ans;
    await wait(90);
  }
  throw new Error(`timed out waiting for ${what}`);
}

const fullCfg = (overrides = {}) => ({
  enabled: true,
  preset: "full",
  indentWidth: 4,
  indentStyle: "space",
  tabWidth: 4,
  lineEnding: "crlf",
  hosts: ["excel", "word", "powerpoint", "access"],
  rules: {},
  autoStyle: {
    formatOnSave: false,
    onLineCommit: false,
    onQuickFix: false,
    lineCommitRules: [],
  },
  ...overrides,
});

async function setCodeStyle(cs) {
  await api.settings({ codeStyle: cs === null ? "null" : JSON.stringify(cs) });
  await until(
    "codeStyle echo",
    async () => {
      const pageCs = (await api.ui())?.settings?.codeStyle;
      if (!pageCs) return false;
      if (cs === null) return true;
      if (pageCs.enabled !== (cs.enabled !== false)) return false;
      if (cs.preset && pageCs.preset !== cs.preset) return false;
      if (cs.indentWidth && pageCs.indentWidth !== cs.indentWidth) return false;
      if (cs.lineEnding && pageCs.lineEnding !== cs.lineEnding) return false;
      if (cs.autoStyle) {
        if (Boolean(pageCs.autoStyle?.formatOnSave) !== Boolean(cs.autoStyle.formatOnSave)) {
          return false;
        }
        if (Boolean(pageCs.autoStyle?.onLineCommit) !== Boolean(cs.autoStyle.onLineCommit)) {
          return false;
        }
        if (Boolean(pageCs.autoStyle?.onQuickFix) !== Boolean(cs.autoStyle.onQuickFix)) {
          return false;
        }
      }
      return true;
    },
    8000,
  );
  await wait(30);
}

async function getLiveText(mod = MOD_A) {
  return (await api.readModule(mod, project.projectId, { live: true }))?.text ?? "";
}

async function getHostText(mod = MOD_A) {
  return (await api.readModule(mod, project.projectId))?.text ?? "";
}

async function waitForParity(
  what,
  { mod = MOD_A, budgetMs = 15000, checkCaret = false, expectAllPanes = true } = {},
) {
  let last = null;
  const settled = await until(
    `parity (${what})`,
    async () => {
      const [sync, below, engine, all, hostRead, liveRead] = await Promise.all([
        api.inSync(),
        api.native({ text: true }),
        api.engineSource(mod, { text: true }),
        api.parityAll(),
        api.readModule(mod, project.projectId),
        api.readModule(mod, project.projectId, { live: true }),
      ]);
      const hostNorm = normText(hostRead?.text);
      const liveNorm = normText(liveRead?.text);
      const hostMatchesLive = hostNorm === liveNorm;
      const nativeMatchesSurface = Boolean(
        sync?.agreed && below?.nativeContent === below?.surfaceContent,
      );
      const engineMatchesSurface =
        !engine?.engineHolds || engine.engineContent === engine.surfaceContent;
      const noTabs =
        !String(below?.nativeText ?? "").includes("\t") &&
        !String(below?.surfaceText ?? "").includes("\t");
      const allPanesAgree = !expectAllPanes || Boolean(all?.agreed);
      const nLine = String(sync?.nativeCaret ?? "").split(":")[0];
      const pLine = String(sync?.pageCaret ?? "").split(":")[0];
      const caretOk = !checkCaret || (Number(nLine) > 0 && nLine === pLine);

      last = {
        ok:
          nativeMatchesSurface &&
          hostMatchesLive &&
          engineMatchesSurface &&
          noTabs &&
          allPanesAgree &&
          caretOk,
        nativeMatchesSurface,
        hostMatchesLive,
        engineHolds: Boolean(engine?.engineHolds),
        engineMatchesSurface,
        noTabs,
        allPanesAgree,
        stalePanes: (all?.stale ?? []).map((p) => p.module),
        nativeModule: sync?.nativeModule,
        surfaceModule: sync?.surfaceModule,
        pageModule: sync?.pageModule,
        nativeLines: sync?.nativeLines,
        surfaceLines: sync?.surfaceLines,
        engineLines: engine?.engineLines,
        nativeCaret: sync?.nativeCaret,
        pageCaret: sync?.pageCaret,
        caretOk,
      };
      return last.ok ? last : null;
    },
    budgetMs,
  ).catch(() => null);
  return settled ?? last;
}

async function execImmediate(query) {
  const res = await api.immediate(query);
  return { failed: Boolean(res?.failed), value: String(res?.text ?? "").trim(), raw: res };
}

try {
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api.settings({ language: "en", theme: "dark" });

  // Clean up any leftover scratch modules from prior runs
  for (const name of [MOD_A, MOD_B, MOD_C]) {
    await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
    await api.component("remove", { name, project: project.projectId }).catch(() => {});
  }

  // Create and open all 3 disposable modules so multi-pane parity is exercised throughout
  for (const [name, ret] of [
    [MOD_A, 11],
    [MOD_B, 22],
    [MOD_C, 33],
  ]) {
    await api.component("add", { name, kind: "standard", project: project.projectId });
    await api.writeModule(
      name,
      ["Option Explicit", `Public Function Seed${name}() As Long`, `    Seed${name} = ${ret}`, "End Function"].join(CRLF),
      project.projectId,
      { by: "developer" },
    );
    await api.pane("open", { module: name, project: project.projectId });
    await wait(120);
  }
  await api.pane("open", { module: MOD_A, project: project.projectId });
  await until(
    "MOD_A active",
    async () => (await getLiveText(MOD_A)).includes(`Seed${MOD_A}`),
    8000,
  );

  // =========================================================================
  // K01: Rapid 0ms Code Style modal toggles (lost-update / stale host echo race)
  // =========================================================================
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [] },
  });
  await api.act("toolbar", { command: "openCodeStyle" });
  await until("K01 modal open", async () => api.ask(`!!document.getElementById('codestyle-card')`), 6000);
  await wait(80);

  const k01Targets = [
    "rem-comments",
    "comment-space",
    "let-keyword",
    "call-keyword",
    "collapse-if",
    "align-declarations",
  ];
  const k01Burst = await api.ask(`(() => {
    const codes = ['rem-comments', 'comment-space', 'let-keyword', 'call-keyword', 'collapse-if', 'align-declarations'];
    const clicked = [];
    for (const code of codes) {
      const cb = document.querySelector('.cs-rule-card[data-rule-code="' + code + '"] input[type="checkbox"]');
      if (cb && !cb.checked) {
        cb.click();
        clicked.push(code);
      }
    }
    document.getElementById('codestyle-tab-global')?.click();
    const indentEl = document.getElementById('codestyle-indent-width');
    if (indentEl) {
      indentEl.value = '6';
      indentEl.dispatchEvent(new Event('change', { bubbles: true }));
    }
    return { clicked };
  })()`);

  // Wait for host persistence to catch up after the 0ms burst
  const k01Host = await until(
    "K01 host caught up with all 6 rapid clicks + indent 6",
    async () => {
      const s = await api.settings();
      const cs = s.codeStyle;
      if (!cs || cs.indentWidth !== 6) return null;
      const rules = cs.rules ?? {};
      return k01Targets.every((code) => rules[code]?.enabled === true) ? cs : null;
    },
    8000,
  ).catch(async () => (await api.settings()).codeStyle);

  // Also wait an extra 350ms to verify no late stale echo reverts the UI!
  await wait(350);
  const k01UiAfter = await api.ask(`(() => {
    document.getElementById('codestyle-tab-rules')?.click();
    const codes = ['rem-comments', 'comment-space', 'let-keyword', 'call-keyword', 'collapse-if', 'align-declarations'];
    const checked = codes.filter((c) => document.querySelector('.cs-rule-card[data-rule-code="' + c + '"] input[type="checkbox"]')?.checked);
    document.getElementById('codestyle-tab-global')?.click();
    const indentVal = document.getElementById('codestyle-indent-width')?.value ?? '';
    return { checked, indentVal };
  })()`);
  await api.act("closeDialogs");
  await wait(80);
  check(
    "K01 Rapid 0ms burst of 6 rule clicks + indent change suffers ZERO lost updates from stale host echoes",
    k01Burst.clicked.length === k01Targets.length &&
      k01Host?.indentWidth === 6 &&
      k01Targets.every((c) => k01Host?.rules?.[c]?.enabled === true) &&
      k01UiAfter.checked.length === k01Targets.length &&
      k01UiAfter.indentVal === "6",
    JSON.stringify({ clicked: k01Burst.clicked, hostIndent: k01Host?.indentWidth, hostRules: k01Host?.rules, uiAfter: k01UiAfter }),
  );

  // =========================================================================
  // K02: Overlapping triple Format-on-Save + immediate tab switch
  // =========================================================================
  await setCodeStyle(
    fullCfg({
      autoStyle: { formatOnSave: true, onLineCommit: false, onQuickFix: false, lineCommitRules: [] },
    }),
  );
  const k02SeedA = [
    "Option Explicit",
    "Public Sub SaveRaceA()",
    "Dim x As Long",
    "Dim veryLongNameA As Double",
    "Let x = 7",
    "End Sub",
  ].join(CRLF);
  const k02SeedB = [
    "Option Explicit",
    "Public Function KeepUntouchedB() As Long",
    "Let KeepUntouchedB = 22",
    "End Function",
  ].join(CRLF);
  await api.writeModule(MOD_B, k02SeedB, project.projectId, { by: "developer" });
  await api.writeModule(MOD_A, k02SeedA, project.projectId, { by: "developer" });
  await api.pane("open", { module: MOD_A, project: project.projectId });
  await waitForParity("K02 seed MOD_A", { mod: MOD_A });

  // Fire 3 overlapping saves AND immediately switch active pane to MOD_B!
  await Promise.all([
    api.command("save"),
    api.command("save"),
    api.command("save"),
    (async () => {
      await wait(15);
      await api.pane("open", { module: MOD_B, project: project.projectId });
    })(),
  ]);
  await wait(500);
  const k02TextA = await getLiveText(MOD_A);
  const k02HostA = await getHostText(MOD_A);
  const k02TextB = await getLiveText(MOD_B);
  const k02HostB = await getHostText(MOD_B);
  await api.pane("open", { module: MOD_A, project: project.projectId });
  const k02ParityA = await waitForParity("K02 MOD_A after overlapping saves", { mod: MOD_A });
  check(
    "K02 Overlapping triple Format-on-Save + immediate tab switch formats MOD_A cleanly without corrupting MOD_B or stalling",
    k02TextA.includes("    Dim x             As Long") &&
      !k02TextA.includes("Let ") &&
      normText(k02HostA) === normText(k02TextA) &&
      k02TextB.includes("Let KeepUntouchedB = 22") &&
      normText(k02HostB) === normText(k02TextB) &&
      Boolean(k02ParityA?.ok),
    JSON.stringify({
      aFormatted: k02TextA.includes("Dim x             As Long") && !k02TextA.includes("Let "),
      bUntouched: k02TextB.includes("Let KeepUntouchedB = 22"),
      parityA: k02ParityA,
    }),
  );

  // =========================================================================
  // K03: Zero-delay Format Document + LF<->CRLF EOL + Undo/Redo + Format Selection storm
  // =========================================================================
  const k03Seed = [
    "Option Explicit",
    "Public Sub EolUndoStorm()",
    "Dim firstVar As Long",
    "Let firstVar = 1",
    "If firstVar = 1 Then",
    "    Exit Sub",
    "End If",
    "End Sub",
  ].join(CRLF);
  await api.writeModule(MOD_A, k03Seed, project.projectId, { by: "developer" });
  await waitForParity("K03 seed", { mod: MOD_A });

  // Format under LF, then IMMEDIATELY switch to CRLF Full, format, undo, redo, format selection, undo, redo
  await setCodeStyle(fullCfg({ lineEnding: "lf" }));
  await api.act("format");
  await setCodeStyle(fullCfg({ lineEnding: "crlf" }));
  await api.act("format");
  await api.act("undo");
  await api.act("undo", { redo: true });
  await api.act("select", { startLine: 3, endLine: 5 });
  await api.act("format", { selection: true });
  await api.act("format");
  // Wait past the 500ms EOL listener timeout to ensure no stale LF microtask/timer flips EOL back!
  await wait(650);
  const k03FinalText = await getLiveText(MOD_A);
  const k03Eol = await api.ask(`window.xlideBridge?.hostActiveModel?.()?.getEOL?.() ?? ''`);
  const k03Parity = await waitForParity("K03 EOL + Undo/Redo storm", { mod: MOD_A });
  check(
    "K03 Zero-delay LF->CRLF Format + Undo/Redo + Format Selection storm converges to CRLF with exact 3-way parity",
    k03Eol === "\r\n" &&
      k03FinalText.includes("If firstVar = 1 Then Exit Sub") &&
      !k03FinalText.includes("Let ") &&
      Boolean(k03Parity?.ok),
    JSON.stringify({ eol: JSON.stringify(k03Eol), parity: k03Parity }),
  );

  // =========================================================================
  // K04: Mid-debounce rapid typing + Enter auto-style (all 17 rules) + immediate Format Document
  // =========================================================================
  await setCodeStyle(
    fullCfg({
      autoStyle: {
        formatOnSave: false,
        onLineCommit: true,
        onQuickFix: false,
        lineCommitRules: [...LINE_COMMIT_RULES],
      },
    }),
  );
  const k04Seed = [
    "Option Explicit",
    "Public Function MidDebounceWitness() As Long",
    "    Dim a As Long",
    "    Dim b As Long",
    "    ",
    "End Function",
  ].join(CRLF);
  await api.writeModule(MOD_A, k04Seed, project.projectId, { by: "developer" });
  await waitForParity("K04 seed", { mod: MOD_A });

  await api.caret(5, { module: MOD_A, project: project.projectId, column: 5 });
  await wait(60);
  // Rapidly type 3 unformatted lines + Enter (plus Backspace to leave auto-continued comment),
  // then immediately run Format Document mid-debounce!
  await api.type("rem compute sum");
  await api.act("press", { key: "Enter" });
  await api.act("backspace");
  await api.type("let a=&h0a: let b=32'init   ");
  await api.act("press", { key: "Enter" });
  await api.type("MidDebounceWitness=a+b");
  await api.act("press", { key: "Enter" });
  await api.act("format");

  const k04Parity = await waitForParity("K04 mid-debounce format", { mod: MOD_A });
  const k04Text = await getLiveText(MOD_A);
  const k04Exec = await execImmediate(`?${MOD_A}.MidDebounceWitness()`);
  check(
    "K04 Mid-debounce typing + Enter auto-style (17 rules) + immediate Format Document keeps 3-way parity and executes to 42",
    k04Text.includes("' compute sum") &&
      k04Text.includes("a = &HA") &&
      k04Text.includes("b = 32") &&
      k04Text.includes("MidDebounceWitness = a + b") &&
      Boolean(k04Parity?.ok) &&
      !k04Exec.failed &&
      k04Exec.value === "42",
    JSON.stringify({ parity: k04Parity, exec: k04Exec, sample: k04Text.slice(0, 260) }),
  );

  // =========================================================================
  // K05: Multi-tab rapid ping-pong formatting + Undo/Redo across 3 open modules
  // =========================================================================
  await setCodeStyle(fullCfg());
  const makeUnformattedMod = (fnName, retVal) =>
    [
      `Public Function ${fnName}() As Long`,
      "Dim v As Long",
      `Let v = ${retVal}`,
      `If v > 0 Then`,
      `    ${fnName} = v`,
      "End If",
      "End Function",
    ].join(CRLF);

  await api.writeModule(MOD_A, makeUnformattedMod("PingA", 11), project.projectId, { by: "developer" });
  await api.writeModule(MOD_B, makeUnformattedMod("PingB", 22), project.projectId, { by: "developer" });
  await api.writeModule(MOD_C, makeUnformattedMod("PingC", 33), project.projectId, { by: "developer" });
  await wait(250);

  // Rapidly ping-pong across all 3 open tabs formatting, undoing, and redoing with zero settle pause!
  await api.pane("open", { module: MOD_A, project: project.projectId });
  await api.act("format");
  await api.pane("open", { module: MOD_B, project: project.projectId });
  await api.act("format");
  await api.pane("open", { module: MOD_C, project: project.projectId });
  await api.act("format");
  await api.pane("open", { module: MOD_A, project: project.projectId });
  await api.act("undo");
  await api.act("undo", { redo: true });
  await api.pane("open", { module: MOD_B, project: project.projectId });
  await api.act("format");
  await api.pane("open", { module: MOD_C, project: project.projectId });
  await api.act("format");
  await api.pane("open", { module: MOD_A, project: project.projectId });

  const k05ParityA = await waitForParity("K05 MOD_A", { mod: MOD_A });
  await api.pane("open", { module: MOD_B, project: project.projectId });
  const k05ParityB = await waitForParity("K05 MOD_B", { mod: MOD_B });
  await api.pane("open", { module: MOD_C, project: project.projectId });
  const k05ParityC = await waitForParity("K05 MOD_C", { mod: MOD_C });
  const [execA, execB, execC] = await Promise.all([
    execImmediate(`?${MOD_A}.PingA()`),
    execImmediate(`?${MOD_B}.PingB()`),
    execImmediate(`?${MOD_C}.PingC()`),
  ]);
  const [tA, tB, tC] = await Promise.all([getLiveText(MOD_A), getLiveText(MOD_B), getLiveText(MOD_C)]);
  check(
    "K05 Multi-tab rapid ping-pong formatting + Undo/Redo keeps all 3 modules isolated, 3-way synced, and returning 11/22/33",
    Boolean(k05ParityA?.ok && k05ParityB?.ok && k05ParityC?.ok) &&
      tA.startsWith("Option Explicit\r\n") &&
      tB.startsWith("Option Explicit\r\n") &&
      tC.startsWith("Option Explicit\r\n") &&
      tA.includes("If v > 0 Then PingA = v") &&
      tB.includes("If v > 0 Then PingB = v") &&
      tC.includes("If v > 0 Then PingC = v") &&
      execA.value === "11" &&
      execB.value === "22" &&
      execC.value === "33",
    JSON.stringify({
      pA: k05ParityA?.ok,
      pB: k05ParityB?.ok,
      pC: k05ParityC?.ok,
      vals: [execA.value, execB.value, execC.value],
    }),
  );

  // =========================================================================
  // K06: Concurrent 10-way settings storm while Code Style modal is open
  // =========================================================================
  await api.pane("open", { module: MOD_A, project: project.projectId });
  await api.act("toolbar", { command: "openCodeStyle" });
  await until("K06 modal open", async () => api.ask(`!!document.getElementById('codestyle-card')`), 6000);
  const k06ErrStart = await api.ask(`(() => { window.__k06Errs = []; window.__k06Listener = (e) => window.__k06Errs.push(String(e.message || e)); window.addEventListener('error', window.__k06Listener); return true; })()`);
  void k06ErrStart;

  const stormPromises = [
    api.settings({ codeStylePreset: "full" }),
    api.settings({ codeStylePreset: "minimal" }),
    api.settings({ formatIndentSize: 2 }),
    api.settings({ theme: "light" }),
    api.settings({ codeStyleEnabled: false }),
    api.settings({ codeStylePreset: "default" }),
    api.settings({ codeStyleEnabled: true }),
    api.settings({ formatIndentSize: 8 }),
    api.settings({ theme: "dark" }),
  ];
  await Promise.all(stormPromises);
  // Final authoritative state after the storm
  const k06FinalCfg = fullCfg({ indentWidth: 4 });
  await setCodeStyle(k06FinalCfg);
  await wait(250);
  const k06Host = await api.settings();
  const k06Page = await api.ui();
  const k06ModalState = await api.ask(`(() => {
    window.removeEventListener('error', window.__k06Listener);
    const errs = window.__k06Errs || [];
    const activePill = document.querySelector('#codestyle-card .cs-preset-btn[aria-checked="true"]')?.getAttribute('data-preset') ?? null;
    return { errs, activePill };
  })()`);
  await api.act("closeDialogs");
  check(
    "K06 Concurrent 10-way settings storm while Code Style modal is open converges cleanly with zero page errors",
    k06Host.codeStyle?.preset === "full" &&
      k06Host.codeStyle?.indentWidth === 4 &&
      k06Page.settings?.codeStyle?.preset === "full" &&
      k06Page.settings?.codeStyle?.indentWidth === 4 &&
      k06ModalState.activePill === "full" &&
      k06ModalState.errs.length === 0,
    JSON.stringify({ host: k06Host.codeStyle?.preset, page: k06Page.settings?.codeStyle?.preset, modal: k06ModalState }),
  );

  // =========================================================================
  // K07: External host writeModule racing with Monaco Format Document + settle check
  // =========================================================================
  await setCodeStyle(fullCfg());
  const k07V1 = [
    "Option Explicit",
    "Public Function RaceHostWrite() As Long",
    "Dim n As Long",
    "Let n = 100",
    "RaceHostWrite = n",
    "End Function",
  ].join(CRLF);
  const k07V2 = [
    "Option Explicit",
    "Public Function RaceHostWrite() As Long",
    "Dim n As Long",
    "Let n = 200",
    "RaceHostWrite = n",
    "End Function",
  ].join(CRLF);
  await api.writeModule(MOD_A, k07V1, project.projectId, { by: "developer" });
  await waitForParity("K07 seed", { mod: MOD_A });

  // Fire Format Document concurrently with an external writeModule, then format once more to establish deterministic final state
  await Promise.all([
    api.act("format"),
    api.writeModule(MOD_A, k07V2, project.projectId, { by: "developer" }),
  ]);
  await wait(250);
  await api.act("format");
  const k07Parity = await waitForParity("K07 after race", { mod: MOD_A });
  const logCursorBeforeQuiet = (await api.log({ max: 1 })).next;
  await wait(1600);
  const quietWrites = (
    (await api.log({ since: logCursorBeforeQuiet, match: `write: ${MOD_A} took`, max: 30 })).lines ?? []
  ).length;
  const k07Exec = await execImmediate(`?${MOD_A}.RaceHostWrite()`);
  check(
    "K07 External host writeModule racing with Monaco Format Document converges 3-way with zero ping-pong writes after settle",
    Boolean(k07Parity?.ok) && quietWrites === 0 && !k07Exec.failed && k07Exec.value === "200",
    JSON.stringify({ parityOk: k07Parity?.ok, quietWrites, exec: k07Exec }),
  );

  // =========================================================================
  // K08: Native VBE commit-rewrite vs all-17-rule Enter auto-style ping-pong check
  // =========================================================================
  await setCodeStyle(
    fullCfg({
      autoStyle: {
        formatOnSave: false,
        onLineCommit: true,
        onQuickFix: false,
        lineCommitRules: [...LINE_COMMIT_RULES],
      },
    }),
  );
  const k08Seed = [
    "Option Explicit",
    "Public Function CommitLoopProbe() As Long",
    "    Dim shortVar As Long",
    "    Dim muchLongerVar As Long",
    "    ",
    "End Function",
  ].join(CRLF);
  await api.writeModule(MOD_A, k08Seed, project.projectId, { by: "developer" });
  await waitForParity("K08 seed", { mod: MOD_A });
  await api.caret(5, { module: MOD_A, project: project.projectId, column: 5 });
  await wait(60);

  const k08LogStart = (await api.log({ max: 1 })).next;
  await api.type("rem loop guard");
  await api.act("press", { key: "Enter" });
  await api.act("backspace");
  await api.type("let shortVar=&h0f+1: let muchLongerVar=4'pair   ");
  await api.act("press", { key: "Enter" });
  await api.type("CommitLoopProbe=shortVar+muchLongerVar");
  await api.act("press", { key: "Enter" });

  const k08Parity = await waitForParity("K08 Enter all-17 settle", { mod: MOD_A });
  const k08HostState = await api.state();
  const k08PageCaretLine = Number(String(k08Parity?.pageCaret ?? "").split(":")[0]);
  const k08TotalWrites = (
    (await api.log({ since: k08LogStart, match: `write: ${MOD_A} took`, max: 50 })).lines ?? []
  ).length;
  const k08QuietStart = (await api.log({ max: 1 })).next;
  await wait(1600);
  const k08LateWrites = (
    (await api.log({ since: k08QuietStart, match: `write: ${MOD_A} took`, max: 30 })).lines ?? []
  ).length;
  const k08Exec = await execImmediate(`?${MOD_A}.CommitLoopProbe()`);
  check(
    "K08 Native VBE commit-rewrite + all-17-rule Enter auto-style settles without ping-pong loop, keeps host caret parity, and executes to 20",
    Boolean(k08Parity?.ok) &&
      k08HostState.caretLine === k08PageCaretLine &&
      k08TotalWrites <= 10 &&
      k08LateWrites === 0 &&
      !k08Exec.failed &&
      k08Exec.value === "20",
    JSON.stringify({
      parityOk: k08Parity?.ok,
      hostCaretLine: k08HostState.caretLine,
      pageCaretLine: k08PageCaretLine,
      totalWrites: k08TotalWrites,
      lateWrites: k08LateWrites,
      exec: k08Exec,
    }),
  );

  // =========================================================================
  // K09: Concurrent Quick Fix (Declare Variable + align) + immediate Enter + Format Document
  // =========================================================================
  await setCodeStyle(
    fullCfg({
      autoStyle: {
        formatOnSave: false,
        onLineCommit: true,
        onQuickFix: true,
        lineCommitRules: ["align-declarations", "spacing", "let-keyword"],
      },
    }),
  );
  const k09Seed = [
    "Option Explicit",
    "Public Function QfRace() As Long",
    "    Dim a As Long",
    "    Dim longerName As Long",
    "    a = 10",
    "    undeclaredVal = a + 5",
    "    QfRace = undeclaredVal",
    "End Function",
  ].join(CRLF);
  await api.writeModule(MOD_A, k09Seed, project.projectId, { by: "developer" });
  await waitForParity("K09 seed", { mod: MOD_A });
  const k09Hit = await until(
    "K09 undeclaredVal finding",
    async () => {
      const p = await api.problems(MOD_A);
      return (p.findings ?? []).find(
        (f) => f.code === "undeclared-variable" && String(f.message ?? "").includes("undeclaredVal"),
      );
    },
    12000,
  );
  const k09Fixes = await api.act("problemFixes", {
    module: MOD_A,
    project: k09Hit.project ?? project.project,
    line: k09Hit.line,
    column: k09Hit.column,
  });
  const k09Title = (k09Fixes.data ?? []).find((t) => /Declare 'undeclaredVal'/i.test(t));
  if (k09Title) {
    await api.act("problemFixes", {
      module: MOD_A,
      project: k09Hit.project ?? project.project,
      line: k09Hit.line,
      column: k09Hit.column,
      title: k09Title,
    });
  }
  // Immediately follow Quick Fix with Format Document without waiting for debounce!
  await api.act("format");
  const k09Parity = await waitForParity("K09 Quick Fix + immediate Format", { mod: MOD_A });
  const k09Text = await getLiveText(MOD_A);
  const k09DeclMatches = k09Text.match(/\bDim\s+undeclaredVal\b/gi) ?? [];
  const k09Exec = await execImmediate(`?${MOD_A}.QfRace()`);
  check(
    "K09 Quick Fix Declare Variable + immediate Format Document declares undeclaredVal exactly once, syncs 3-way, and executes to 15",
    Boolean(k09Title) &&
      k09DeclMatches.length === 1 &&
      Boolean(k09Parity?.ok) &&
      !k09Exec.failed &&
      k09Exec.value === "15",
    JSON.stringify({ declCount: k09DeclMatches.length, parityOk: k09Parity?.ok, exec: k09Exec }),
  );

  // =========================================================================
  // K10: Rapid Custom Preset CRUD + Import JSON Storm
  // =========================================================================
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [] },
    customPresets: {},
  });
  await api.act("toolbar", { command: "openCodeStyle" });
  await until("K10 modal open", async () => api.ask(`!!document.getElementById('codestyle-card')`), 6000);
  await wait(60);

  const k10Res = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    // 1. Save As "ConcPresetA"
    document.getElementById('codestyle-preset-save-as')?.click();
    const inp = document.getElementById('codestyle-preset-name-input');
    inp.value = 'ConcPresetA';
    document.getElementById('codestyle-preset-name-confirm')?.click();
    // 2. Immediately mutate rule + Save + Rename -> "ConcPresetB" without waiting for host echo!
    const remCb = document.querySelector('.cs-rule-card[data-rule-code="rem-comments"] input[type="checkbox"]');
    if (remCb && !remCb.checked) remCb.click();
    document.getElementById('codestyle-preset-save')?.click();
    document.getElementById('codestyle-preset-rename')?.click();
    const inp2 = document.getElementById('codestyle-preset-name-input');
    inp2.value = 'ConcPresetB';
    document.getElementById('codestyle-preset-name-confirm')?.click();
    // 3. Immediately import JSON in Import/Export tab, then delete the custom preset cleanly
    document.getElementById('codestyle-tab-io')?.click();
    const imp = document.getElementById('codestyle-import-textarea');
    imp.value = JSON.stringify({ preset: 'full', indentWidth: 2 });
    document.getElementById('codestyle-import-json')?.click();
    await sleep(60);
    // Select ConcPresetB pill and delete it
    const pillB = document.querySelector('#codestyle-card .cs-preset-btn[data-preset^="custom:"]');
    const pillBText = pillB?.textContent?.trim() ?? '';
    pillB?.click();
    document.getElementById('codestyle-preset-delete')?.click();
    await sleep(60);
    const remainingCustom = document.querySelectorAll('#codestyle-card .cs-preset-btn[data-preset^="custom:"]').length;
    return { pillBText, remainingCustom };
  })()`);

  const k10Host = await until(
    "K10 host converged with 0 custom presets",
    async () => {
      const s = await api.settings();
      const customCount = Object.keys(s.codeStyle?.customPresets ?? {}).length;
      return customCount === 0 ? s.codeStyle : null;
    },
    8000,
  ).catch(async () => (await api.settings()).codeStyle);
  await api.act("closeDialogs");
  check(
    "K10 Rapid Custom Preset Save As -> Edit -> Save -> Rename -> Import JSON -> Delete storm leaves zero ghost presets on host",
    k10Res.pillBText.includes("ConcPresetB") &&
      k10Res.remainingCustom === 0 &&
      Object.keys(k10Host?.customPresets ?? {}).length === 0,
    JSON.stringify({ k10Res, hostCustomKeys: Object.keys(k10Host?.customPresets ?? {}) }),
  );

  // =========================================================================
  // K11: Concurrent overlapping language switch storm while Code Style modal is open
  // =========================================================================
  await api.act("toolbar", { command: "openCodeStyle" });
  await until("K11 modal open", async () => api.ask(`!!document.getElementById('codestyle-card')`), 6000);
  await Promise.all([
    api.settings({ language: "ja" }),
    api.settings({ language: "ar" }),
    api.settings({ language: "de" }),
    api.settings({ language: "he" }),
  ]);
  await api.settings({ language: "en" });
  await until(
    "K11 converged back to en/ltr",
    async () => (await api.ask(`document.documentElement.lang + ':' + document.documentElement.dir`)) === "en:ltr",
    8000,
  );
  await wait(250);
  const k11State = await api.ask(`(() => {
    const title = document.querySelector('#codestyle-card [data-sf~="@head"]')?.textContent ?? '';
    return { lang: document.documentElement.lang, dir: document.documentElement.dir, title };
  })()`);
  await api.act("closeDialogs");
  check(
    "K11 Overlapping language switch storm (ja/ar/de/he -> en) with modal open converges cleanly to English LTR",
    k11State.lang === "en" && k11State.dir === "ltr" && k11State.title.includes("Code Style"),
    JSON.stringify(k11State),
  );

  // =========================================================================
  // K12: Large ~650-line / 25-procedure module Format -> Undo -> Redo -> Format + perf + execution
  // =========================================================================
  await setCodeStyle(fullCfg());
  const bigLines = [
    "public type BigItem",
    "Code as string",
    "Score as long",
    "end type",
    "",
    "public function BigTortureTotal() as long",
    "dim acc as long",
    "acc = 0",
  ];
  for (let p = 1; p <= 25; p++) {
    bigLines.push(`acc = acc + WorkerProc${p}(${p})`);
  }
  bigLines.push("BigTortureTotal = acc");
  bigLines.push("end function");
  bigLines.push("");
  for (let p = 1; p <= 25; p++) {
    bigLines.push(`rem worker procedure ${p} r\u00E9sum\u00E9`);
    bigLines.push(`private function WorkerProc${p}(byval n as long) as long`);
    bigLines.push("on error goto ErrP");
    bigLines.push(`dim i as long, sumP as long`);
    bigLines.push(`let sumP=0: let i=0`);
    bigLines.push("dim lateDecl as long");
    bigLines.push(`lateDecl = &h0001`);
    bigLines.push("for i=1 to 2 step 1");
    bigLines.push("if i=>1 and i=<2 then");
    bigLines.push("sumP=sumP+1'tick");
    bigLines.push("endif");
    bigLines.push("next i");
    bigLines.push("if n=0 then");
    bigLines.push("exit function");
    bigLines.push("endif");
    bigLines.push("#if VBA7 then");
    bigLines.push("sumP = sumP + lateDecl");
    bigLines.push("#endif");
    bigLines.push(`WorkerProc${p} = sumP + n`);
    bigLines.push("exit function");
    bigLines.push("ErrP:");
    bigLines.push(`WorkerProc${p} = -1`);
    bigLines.push("end function");
    bigLines.push("");
  }
  // Each WorkerProc(p) returns: sumP (2 from loop + 1 from lateDecl) + p = 3 + p.
  // Sum_{p=1..25} (3 + p) = 25*3 + 25*26/2 = 75 + 325 = 400!
  const k12Raw = bigLines.join(CRLF);
  await api.writeModule(MOD_A, k12Raw, project.projectId, { by: "developer" });
  await waitForParity("K12 seed large module", { mod: MOD_A, budgetMs: 20000 });
  const k12Before = await getLiveText(MOD_A);

  const t0 = Date.now();
  await api.act("format");
  const k12FormatMs = Date.now() - t0;
  const k12Formatted = await getLiveText(MOD_A);

  // Immediately fire Undo -> Redo -> idempotent second Format on the 650+ line module!
  await api.act("undo");
  await wait(80);
  const k12AfterUndo = await getLiveText(MOD_A);
  await api.act("undo", { redo: true });
  await wait(80);
  const k12AfterRedo = await getLiveText(MOD_A);
  await api.act("format");
  const k12AfterSecondFormat = await getLiveText(MOD_A);

  const k12Parity = await waitForParity("K12 large module 3-way parity", { mod: MOD_A, budgetMs: 25000 });
  const k12Exec = await execImmediate(`?${MOD_A}.BigTortureTotal()`);
  const k12LineCount = k12Formatted.split(/\r?\n/).length;
  check(
    "K12 Large ~650-line / 25-procedure module Format -> Undo -> Redo -> Format stays fast (<2500ms), idempotent, 3-way synced, and executes to 400",
    k12LineCount >= 600 &&
      k12FormatMs < 2500 &&
      k12Formatted.startsWith("Option Explicit\r\n") &&
      normText(k12AfterUndo) === normText(k12Before) &&
      normText(k12AfterRedo) === normText(k12Formatted) &&
      k12AfterSecondFormat === k12Formatted &&
      Boolean(k12Parity?.ok) &&
      !k12Exec.failed &&
      k12Exec.value === "400",
    JSON.stringify({
      lines: k12LineCount,
      formatMs: k12FormatMs,
      undoOk: normText(k12AfterUndo) === normText(k12Before),
      redoOk: normText(k12AfterRedo) === normText(k12Formatted),
      idempotent: k12AfterSecondFormat === k12Formatted,
      parityOk: k12Parity?.ok,
      exec: k12Exec,
    }),
  );
} finally {
  await api.ask(`window.localStorage.removeItem('xlide.codeStyle.splitWidth')`).catch(() => {});
  await api.act("closeDialogs").catch(() => {});
  for (const name of [MOD_A, MOD_B, MOD_C]) {
    await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
    await api.component("remove", { name, project: project.projectId }).catch(() => {});
  }
  await api
    .settings({
      language: initialSettings.language ?? "en",
      theme: initialSettings.theme ?? "dark",
      formatIndentSize: initialSettings.formatIndentSize ?? 4,
      blockLayout: initialSettings.blockLayout ?? "comfy",
      smartEnterOmitNextVariable: initialSettings.smartEnterOmitNextVariable ?? false,
      smartEnterAutoOnErrorGoto0: initialSettings.smartEnterAutoOnErrorGoto0 ?? false,
      continueCommentOnNewline: initialSettings.continueCommentOnNewline ?? true,
      mirrorCommentSpacing: initialSettings.mirrorCommentSpacing ?? true,
      insertOptionExplicit: initialSettings.insertOptionExplicit ?? true,
      declareVariablePosition: initialSettings.declareVariablePosition ?? "top",
      autoAlignAsKeywords: initialSettings.autoAlignAsKeywords ?? false,
      codeStyleWelcomeDismissed: initialSettings.codeStyleWelcomeDismissed ?? false,
      codeStyle:
        initialSettings.codeStyle !== null && initialSettings.codeStyle !== undefined
          ? JSON.stringify(initialSettings.codeStyle)
          : "null",
    })
    .catch(() => {});
}

process.exitCode = done();
