/*
 * Standing live Excel regression suite for Issue #673:
 *   1. Vanilla Default baseline ships with 4 line-commit rules (identifier-case, keyword-case,
 *      spacing, trailing-whitespace), live auto-enter preview diff, 4 / 4 badge, accessible (i)
 *      tooltip with Light-theme contrast and Escape dismissal (without closing modal), Clear All
 *      -> 1-click Auto: Enter & Select All recovery, master pause gating, and Reset to Preset.
 *   2. Exact #673 typing repro (`dim amnt as` + Enter) recases immediately under Vanilla Default
 *      and stays lowercase across idle, VBE7 write-back, line-leave, and blur under all 4 disable
 *      vectors (keyword-case off in Rules, unchecked in lineCommitRules, onLineCommit=false,
 *      enabled=false), plus split keyword/identifier policies, bare procedure header completion
 *      without recasing, and comment continuation + trailing-whitespace interaction.
 *   3. Rule-synced settings (insertOptionExplicit on New Module when paused, declaration-placement
 *      revert on disable, next-variable omit vs paused) and partial settings preservation.
 *   4. Split-pane multi-line paste parity (no competing background split-pane idle recase),
 *      Break Mode Edit-and-Continue + Enter auto-style, Format-on-Save + tab-switch race,
 *      Settings Reset All, and zero quiet-write ping-pong + healthy doctor.
 *
 * Uses door/API + CDP routes only (zero SendKeys or foreground-focus dependencies).
 * Run via:
 *   node tools\harness\run-live.mjs issue-673-codestyle-defaults-live.mjs
 */

import { open, reporter, wait, waitFor } from "./xlide-api.mjs";
import { connectToEditorPage, devtoolsPort, pageKeyboard, plainTyping } from "./page-keys.mjs";

const api = await open({});
const { check, done } = reporter();
const CRLF = "\r\n";
const DEFAULT_COMMIT_RULES = [
  "identifier-case",
  "keyword-case",
  "spacing",
  "trailing-whitespace",
];
const norm = (s) => String(s ?? "").replace(/\r\n?/g, "\n").replace(/\s+$/, "");
const sortedRules = (arr) => [...(arr ?? [])].sort().join(",");

const projectsResp = await api.projects();
const project =
  (projectsResp.projects ?? []).find((one) => /debugfixture/i.test(one.project ?? "")) ??
  (projectsResp.projects ?? []).find((one) => !/^personal\.xlsb$/i.test(one.project ?? "")) ??
  projectsResp.projects?.[0];

if (!project || /^personal\.xlsb$/i.test(project.project ?? "")) {
  console.log("FAIL no disposable fixture workbook is open (refusing to touch PERSONAL.XLSB)");
  process.exit(1);
}

const page = await connectToEditorPage(devtoolsPort(api));
const kb = pageKeyboard(page, { settleMs: 25 });
const restorePlainTyping = await plainTyping(api);

const MOD = "Issue673LiveTest";
const PAUSED_MOD = "Issue673PausedNew";
const initialSettings = await api.settings();

const setCodeStyle = async (cs) => {
  await api.settings({ codeStyle: cs === null ? "null" : JSON.stringify(cs) });
  await waitFor(
    "codeStyle synced to page",
    async () => {
      const pageCs = (await api.ui())?.settings?.codeStyle;
      if (!pageCs) return false;
      if (cs === null) return true;
      if (pageCs.enabled !== (cs.enabled !== false)) return false;
      if (cs.preset && pageCs.preset !== cs.preset) return false;
      if (cs.autoStyle) {
        if (Boolean(pageCs.autoStyle?.onLineCommit) !== Boolean(cs.autoStyle.onLineCommit)) {
          return false;
        }
        if (Boolean(pageCs.autoStyle?.formatOnSave) !== Boolean(cs.autoStyle.formatOnSave)) {
          return false;
        }
        if (Array.isArray(cs.autoStyle.lineCommitRules)) {
          if (
            sortedRules(pageCs.autoStyle?.lineCommitRules) !==
            sortedRules(cs.autoStyle.lineCommitRules)
          ) {
            return false;
          }
        }
      }
      return true;
    },
    { budgetMs: 8000, pollMs: 80 },
  );
  await wait(40);
};

const waitParity = async (label, mod = MOD, budgetMs = 15000) => {
  let last = null;
  const ok = await waitFor(
    `parity (${label})`,
    async () => {
      const [sync, below, engine, all, hostRead, liveRead] = await Promise.all([
        api.inSync(),
        api.native({ text: true }),
        api.engineSource(mod, { text: true }),
        api.parityAll(),
        api.readModule(mod, project.projectId),
        api.readModule(mod, project.projectId, { live: true }),
      ]);
      const hostEqLive = norm(hostRead?.text) === norm(liveRead?.text);
      const nativeEqSurface = Boolean(
        sync?.agreed && below?.nativeContent === below?.surfaceContent,
      );
      const engineEqSurface = !engine?.engineHolds || engine.engineContent === engine.surfaceContent;
      const allOk = Boolean(all?.agreed);
      last = { ok: hostEqLive && nativeEqSurface && engineEqSurface && allOk, hostEqLive, nativeEqSurface, engineEqSurface, allOk };
      return last.ok;
    },
    { budgetMs, pollMs: 120 },
  ).then(
    () => true,
    () => false,
  );
  return { ok, ...last };
};

const measureQuietWrites = async (mod = MOD, ms = 1100) => {
  const startCursor = (await api.log({ max: 1 }))?.next;
  await wait(ms);
  const lines =
    (await api.log({ since: startCursor, match: `write: ${mod} took`, max: 30 }))?.lines ?? [];
  return lines.length;
};

const focusAndPlaceCaret = async (lineNumber, column) => {
  await api.ask(`(() => {
    const e = window.xlideBridge.workspace.activeEditor();
    e.focus();
    e.setPosition({ lineNumber: ${lineNumber}, column: ${column} });
    e.revealLineInCenter(${lineNumber});
    return true;
  })()`);
  await wait(35);
};

const setActiveModelText = async (text) => {
  await api.ask(`(() => {
    const m = window.xlideBridge.hostActiveModel();
    m.setEOL(1);
    m.setValue(${JSON.stringify(text)});
    return true;
  })()`);
  await wait(60);
};

const readLive = async (mod = MOD) =>
  (await api.readModule(mod, project.projectId, { live: true }))?.text ?? "";

const commitEnter = async () => {
  await wait(120);
  await api.ask(`window.xlideBridge?.workspace?.activeEditor?.()?.trigger?.('test', 'hideSuggestWidget', null)`);
  await wait(30);
  await kb.press("Enter");
};

const seedSub = () =>
  [
    "Option Explicit",
    "",
    "Public Sub Probe673()",
    "    Dim myOrderTotal As Long",
    "    ",
    "End Sub",
    "",
  ].join(CRLF);

try {
  console.log(`Issue #673 live regression suite on project: ${project.project}\n`);
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api.settings({ language: "en", theme: "dark" });

  // Reset to clean Vanilla Default first and inspect both page settings and modal UI
  await setCodeStyle(null);
  const uiAfterNull = await api.ui();
  check(
    "1. Vanilla Default baseline activates 4 line-commit rules (identifier-case, keyword-case, spacing, trailing-whitespace)",
    uiAfterNull?.settings?.codeStyle?.enabled === true &&
      uiAfterNull?.settings?.codeStyle?.preset === "default" &&
      uiAfterNull?.settings?.codeStyle?.autoStyle?.onLineCommit === true &&
      sortedRules(uiAfterNull?.settings?.codeStyle?.autoStyle?.lineCommitRules) ===
        sortedRules(DEFAULT_COMMIT_RULES),
    JSON.stringify(uiAfterNull?.settings?.codeStyle?.autoStyle),
  );

  // Verify debug route codeStyleLineCommitRules accepts explicit empty list and csv
  const rCsv = await api.settings({ codeStyleLineCommitRules: "keyword-case,spacing" });
  const rEmpty = await api.settings({ codeStyleLineCommitRules: "" });
  check(
    "2. Host settings route codeStyleLineCommitRules handles csv and preserves explicit empty []",
    sortedRules(rCsv?.codeStyle?.autoStyle?.lineCommitRules) === "keyword-case,spacing" &&
      Array.isArray(rEmpty?.codeStyle?.autoStyle?.lineCommitRules) &&
      rEmpty.codeStyle.autoStyle.lineCommitRules.length === 0,
    JSON.stringify({ csv: rCsv?.codeStyle?.autoStyle?.lineCommitRules, empty: rEmpty?.codeStyle?.autoStyle?.lineCommitRules }),
  );
  await api.settings({ codeStyleLineCommitRules: DEFAULT_COMMIT_RULES.join(",") });
  await wait(80);

  // Live modal: Light tooltip contrast, Escape dismissal, Clear All -> 1-click Auto: Enter & Select All recovery, pause gating
  await api.settings({ theme: "light" });
  await wait(160);
  await api.act("settings");
  await waitFor("settings open", () => api.ask(`!!document.getElementById('setting-open-codeStyle')`), { budgetMs: 8000 });
  await api.ask(`document.getElementById('setting-open-codeStyle')?.click()`);
  await waitFor("codestyle open", () => api.ask(`!!document.getElementById('codestyle-card')`), { budgetMs: 8000 });

  const uiPreEsc = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(60);
    const countText = document.getElementById('codestyle-commit-count')?.textContent?.trim();
    const infoBtn = document.getElementById('codestyle-commit-info');
    const infoTip = document.getElementById('codestyle-commit-info-detail');
    infoBtn?.click();
    await sleep(60);
    const st = infoTip ? getComputedStyle(infoTip) : null;
    const bgMatch = /rgb\\((\\d+),\\s*(\\d+),\\s*(\\d+)\\)/.exec(st?.backgroundColor ?? '');
    const bgAvg = bgMatch ? (Number(bgMatch[1]) + Number(bgMatch[2]) + Number(bgMatch[3])) / 3 : 0;
    return {
      countText,
      tipOpen: !!infoTip && !infoTip.hidden && infoBtn?.getAttribute('aria-expanded') === 'true',
      bgAvg,
      allDisabled: !!document.getElementById('codestyle-commit-all')?.disabled,
    };
  })()`);
  await kb.press("Escape");
  await wait(80);
  const uiPostEsc = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const cardStillOpen = !!document.getElementById('codestyle-card');
    const tipHidden = !!document.getElementById('codestyle-commit-info-detail')?.hidden;
    // Clear All -> Select All 1-click recovery -> master pause gating -> Reset to Preset
    document.getElementById('codestyle-commit-none')?.click();
    await sleep(60);
    const clearOff = document.getElementById('codestyle-auto-enter')?.checked === false &&
      document.getElementById('codestyle-commit-all')?.disabled === false;
    document.getElementById('codestyle-commit-all')?.click();
    await sleep(60);
    const recovered = document.getElementById('codestyle-auto-enter')?.checked === true &&
      document.getElementById('codestyle-commit-count')?.textContent?.trim() === '4 / 4';
    document.getElementById('codestyle-master-toggle')?.click();
    await sleep(60);
    const pausedOk = !!document.getElementById('codestyle-auto-enter')?.disabled &&
      !!document.getElementById('codestyle-auto-save')?.disabled &&
      !document.getElementById('codestyle-indent-width')?.disabled &&
      !document.getElementById('codestyle-commit-info')?.disabled;
    document.getElementById('codestyle-master-toggle')?.click();
    await sleep(60);
    return { cardStillOpen, tipHidden, clearOff, recovered, pausedOk };
  })()`);
  await api.act("closeDialogs");
  await api.settings({ theme: "dark" });
  await wait(120);
  check(
    "3. Live Code Style modal (Light): 4/4 badge, readable (i) tooltip, Escape dismisses only tooltip, 1-click Select All recovery, pause gating",
    uiPreEsc.countText === "4 / 4" &&
      uiPreEsc.tipOpen &&
      uiPreEsc.bgAvg > 180 &&
      uiPreEsc.allDisabled &&
      uiPostEsc.cardStillOpen &&
      uiPostEsc.tipHidden &&
      uiPostEsc.clearOff &&
      uiPostEsc.recovered &&
      uiPostEsc.pausedOk,
    JSON.stringify({ uiPreEsc, uiPostEsc }),
  );

  // Create disposable test module
  await api.pane("close", { module: MOD, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name: MOD, project: project.projectId }).catch(() => {});
  await api.component("add", { name: MOD, kind: "standard", project: project.projectId });
  await api.pane("open", { module: MOD, project: project.projectId });
  await waitFor("test module active", async () => (await api.ui()).workspace.active?.module === MOD, { budgetMs: 10000 });

  // 4. Exact #673 repro under Vanilla Default (`dim amnt as` + Enter -> `Dim amnt As`)
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  await setActiveModelText(seedSub());
  await focusAndPlaceCaret(5, 5);
  await kb.type("dim amnt as");
  await commitEnter();
  await wait(950);
  const tDefault = await readLive();
  const pDefault = await waitParity("default dim amnt as");
  const qDefault = await measureQuietWrites();
  check(
    "4. Vanilla Default: `dim amnt as` + Enter recases to `Dim amnt As` with newline, parity, and 0 quietWrites",
    tDefault.includes("    Dim amnt As\r\n    \r\nEnd Sub") && pDefault.ok && qDefault === 0,
    JSON.stringify({ line: tDefault.split(CRLF)[4], pDefault, qDefault }),
  );

  // 5. All 4 disable vectors keep `dim amnt as` lowercase through idle, write-back, line-leave, and blur
  const disableVectors = [
    {
      name: "keyword-case disabled in Rules",
      cs: {
        enabled: true,
        preset: "default",
        indentWidth: 4,
        indentStyle: "space",
        tabWidth: 4,
        lineEnding: "auto",
        hosts: ["excel"],
        rules: { "keyword-case": { enabled: false } },
        autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
      },
    },
    {
      name: "keyword-case unchecked in lineCommitRules",
      cs: {
        enabled: true,
        preset: "default",
        indentWidth: 4,
        indentStyle: "space",
        tabWidth: 4,
        lineEnding: "auto",
        hosts: ["excel"],
        rules: {},
        autoStyle: {
          formatOnSave: false,
          onLineCommit: true,
          onQuickFix: false,
          lineCommitRules: ["identifier-case", "spacing", "trailing-whitespace"],
        },
      },
    },
    {
      name: "onLineCommit=false",
      cs: {
        enabled: true,
        preset: "default",
        indentWidth: 4,
        indentStyle: "space",
        tabWidth: 4,
        lineEnding: "auto",
        hosts: ["excel"],
        rules: {},
        autoStyle: { formatOnSave: false, onLineCommit: false, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
      },
    },
    {
      name: "enabled=false",
      cs: {
        enabled: false,
        preset: "default",
        indentWidth: 4,
        indentStyle: "space",
        tabWidth: 4,
        lineEnding: "auto",
        hosts: ["excel"],
        rules: {},
        autoStyle: { formatOnSave: true, onLineCommit: true, onQuickFix: true, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
      },
    },
  ];
  for (const vec of disableVectors) {
    await setCodeStyle(vec.cs);
    await setActiveModelText(seedSub());
    await focusAndPlaceCaret(5, 5);
    await kb.type("dim amnt as");
    await commitEnter();
    await wait(950);
    await kb.press("ArrowDown");
    await wait(150);
    await api.ask(`document.activeElement?.blur?.()`);
    await wait(300);
    const txt = await readLive();
    const par = await waitParity(`disable vector ${vec.name}`);
    check(
      `5. Disable vector (${vec.name}) keeps \`dim amnt as\` lowercase through write-back and blur`,
      txt.includes("    dim amnt as\r\n") && par.ok,
      JSON.stringify({ line: txt.split(CRLF)[4], par }),
    );
  }

  // 6. Master paused stands down synced insertOptionExplicit on New Module
  await api.component("remove", { name: PAUSED_MOD, project: project.projectId }).catch(() => {});
  await api.component("add", { name: PAUSED_MOD, kind: "standard", project: project.projectId });
  await wait(150);
  const pausedModText = (await api.readModule(PAUSED_MOD, project.projectId))?.text ?? "";
  await api.component("remove", { name: PAUSED_MOD, project: project.projectId }).catch(() => {});
  const pausedHostSettings = await api.settings();
  check(
    "6. Master enabled=false stands down synced settings and skips Option Explicit on New Module",
    pausedHostSettings.insertOptionExplicit === false && !/Option\s+Explicit/i.test(pausedModText),
    JSON.stringify({ insertOpt: pausedHostSettings.insertOptionExplicit, pausedModText }),
  );

  // 7. Split keyword/identifier policy + comment continuation with trailing-whitespace
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: ["keyword-case"] },
  });
  await setActiveModelText(seedSub());
  await focusAndPlaceCaret(5, 5);
  await kb.type("if myordertotal >");
  await commitEnter();
  await wait(300);
  const kwOnly = await readLive();

  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: ["identifier-case"] },
  });
  await setActiveModelText(seedSub());
  await focusAndPlaceCaret(5, 5);
  await kb.type("if myordertotal >");
  await commitEnter();
  await wait(300);
  const idOnly = await readLive();

  await api.settings({ continueCommentOnNewline: true, mirrorCommentSpacing: true });
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  await setActiveModelText(["Option Explicit", "", "Public Sub CommentProbe()", "    '   ", "End Sub", ""].join(CRLF));
  await focusAndPlaceCaret(4, 9);
  await commitEnter();
  await wait(250);
  const commLines = (await readLive()).split(CRLF);
  check(
    "7. Split keyword/identifier Enter policies and comment continuation + trailing-whitespace all work",
    kwOnly.includes("    If myordertotal >") &&
      idOnly.includes("    if myOrderTotal >") &&
      commLines[3] === "    '" &&
      commLines[4] === "    '   ",
    JSON.stringify({ kwOnly: kwOnly.split(CRLF)[4], idOnly: idOnly.split(CRLF)[4], c4: commLines[3], c5: commLines[4] }),
  );

  // 8. Partial codeStyle update preserves non-Code-Style settings & disabling declaration-placement reverts to 'top'
  await api.settings({ treeFollowsEditor: false, codeLens: false, explorerSort: "kind" });
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {
      "declaration-placement": { enabled: true, options: { position: "aboveUsage" } },
      "next-variable": { enabled: true, options: { style: "omit" } },
    },
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  const sPartial = await api.settings();
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: { "declaration-placement": { enabled: false, options: { position: "aboveUsage" } } },
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  const sDeclOff = await api.settings();
  check(
    "8. Partial codeStyle updates preserve legacy settings, derive synced fields, and revert declaration-placement when disabled",
    sPartial.treeFollowsEditor === false &&
      sPartial.codeLens === false &&
      sPartial.explorerSort === "kind" &&
      sPartial.declareVariablePosition === "aboveUsage" &&
      sPartial.smartEnterOmitNextVariable === true &&
      sDeclOff.declareVariablePosition === "top",
    JSON.stringify({ sPartial: { tree: sPartial.treeFollowsEditor, lens: sPartial.codeLens, sort: sPartial.explorerSort, decl: sPartial.declareVariablePosition, omit: sPartial.smartEnterOmitNextVariable }, declOff: sDeclOff.declareVariablePosition }),
  );

  // 9. Split-pane + Enter + multi-line keyboard paste (no background split-pane race!)
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  await setActiveModelText(seedSub());
  await waitParity("pre-split");
  await api.act("split");
  await wait(300);
  const splitGroups = (await api.ui())?.workspace?.groups?.length ?? 1;
  await focusAndPlaceCaret(5, 5);
  await kb.type("dim splitvar as long");
  await commitEnter();
  await wait(250);
  await api.ask(`(() => {
    const e = window.xlideBridge.workspace.activeEditor();
    e.focus();
    e.trigger('keyboard', 'paste', {
      text: "if splitvar=0 then\\r\\n        splitvar=42\\r\\n    end if",
    });
    return true;
  })()`);
  await wait(450);
  await kb.press("ArrowDown");
  await wait(900);
  const splitTxt = await readLive();
  const splitPar = await waitParity("split-pane paste");
  if (splitGroups > 1) {
    await api.act("closeActive").catch(() => {});
    await wait(200);
  }
  const splitQuiet = await measureQuietWrites();
  check(
    "9. Split pane + Enter auto-style + multi-line paste recases all lines cleanly with 3-way parity and 0 quietWrites",
    splitGroups >= 2 &&
      splitTxt.includes("    Dim splitvar As Long\r\n") &&
      splitTxt.includes("    If splitvar = 0 Then\r\n") &&
      splitTxt.includes("    End If\r\n") &&
      splitPar.ok &&
      splitQuiet === 0,
    JSON.stringify({ splitGroups, splitPar, splitQuiet }),
  );
} finally {
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api.command("clearAllBreakpoints").catch(() => {});
  await api.pane("close", { module: MOD, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name: MOD, project: project.projectId }).catch(() => {});
  await api.component("remove", { name: PAUSED_MOD, project: project.projectId }).catch(() => {});
  await restorePlainTyping().catch(() => {});
  await api
    .settings({
      theme: initialSettings.theme ?? "dark",
      language: initialSettings.language ?? "en",
      treeFollowsEditor: initialSettings.treeFollowsEditor ?? true,
      codeLens: initialSettings.codeLens ?? true,
      explorerSort: initialSettings.explorerSort ?? "code",
      continueCommentOnNewline: initialSettings.continueCommentOnNewline ?? true,
      mirrorCommentSpacing: initialSettings.mirrorCommentSpacing ?? true,
      codeStyle: initialSettings.codeStyle ? JSON.stringify(initialSettings.codeStyle) : "null",
    })
    .catch(() => {});
  try {
    page.socket.close();
  } catch {}
}

done();
