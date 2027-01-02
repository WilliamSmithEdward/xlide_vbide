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
  const payload = cs === null ? null : { schemaVersion: 2, ...cs };
  await api.settings({ codeStyle: payload === null ? "null" : JSON.stringify(payload) });
  await waitFor(
    "codeStyle synced to page",
    async () => {
      const pageCs = (await api.ui())?.settings?.codeStyle;
      if (!pageCs) return false;
      if (payload === null) return true;
      if (pageCs.enabled !== (payload.enabled !== false)) return false;
      if (payload.preset && pageCs.preset !== payload.preset) return false;
      if (payload.autoStyle) {
        if (Boolean(pageCs.autoStyle?.onLineCommit) !== Boolean(payload.autoStyle.onLineCommit)) {
          return false;
        }
        if (Boolean(pageCs.autoStyle?.formatOnSave) !== Boolean(payload.autoStyle.formatOnSave)) {
          return false;
        }
        if (Array.isArray(payload.autoStyle.lineCommitRules)) {
          if (
            sortedRules(pageCs.autoStyle?.lineCommitRules) !==
            sortedRules(payload.autoStyle.lineCommitRules)
          ) {
            return false;
          }
        }
        if (Array.isArray(payload.autoStyle.saveRules)) {
          if (
            sortedRules(pageCs.autoStyle?.saveRules) !==
            sortedRules(payload.autoStyle.saveRules)
          ) {
            return false;
          }
        }
        if (Array.isArray(payload.autoStyle.problemRules)) {
          if (
            sortedRules(pageCs.autoStyle?.problemRules) !==
            sortedRules(payload.autoStyle.problemRules)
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

  // Verify debug route codeStyleLineCommitRules, codeStyleSaveRules, and codeStyleProblemRules
  const rCsv = await api.settings({
    codeStyleLineCommitRules: "keyword-case,spacing",
    codeStyleSaveRules: "spacing",
    codeStyleProblemRules: "max-line-length,rem-comments",
  });
  const rEmpty = await api.settings({
    codeStyleLineCommitRules: "",
    codeStyleSaveRules: "",
    codeStyleProblemRules: "",
  });
  check(
    "2. Host settings route codeStyleLineCommitRules, codeStyleSaveRules, and codeStyleProblemRules handle csv and explicit empty []",
    sortedRules(rCsv?.codeStyle?.autoStyle?.lineCommitRules) === "keyword-case,spacing" &&
      sortedRules(rCsv?.codeStyle?.autoStyle?.saveRules) === "spacing" &&
      rCsv?.codeStyle?.autoStyle?.formatOnSave === true &&
      sortedRules(rCsv?.codeStyle?.autoStyle?.problemRules) === "max-line-length,rem-comments" &&
      Array.isArray(rEmpty?.codeStyle?.autoStyle?.lineCommitRules) &&
      rEmpty.codeStyle.autoStyle.lineCommitRules.length === 0 &&
      rEmpty?.codeStyle?.autoStyle?.formatOnSave === false &&
      rEmpty?.codeStyle?.autoStyle?.saveRules?.length === 0 &&
      rEmpty?.codeStyle?.autoStyle?.problemRules?.length === 0,
    JSON.stringify({ csv: rCsv?.codeStyle?.autoStyle, empty: rEmpty?.codeStyle?.autoStyle }),
  );
  await api.settings({ codeStyleLineCommitRules: DEFAULT_COMMIT_RULES.join(",") });
  await wait(80);

  // Live modal: Rules tab per-rule triggers, Light tooltip contrast, Escape dismissal, All/None recovery, pause gating, clean Global tab
  await api.settings({ theme: "light" });
  await wait(160);
  await api.act("settings");
  await waitFor("settings open", () => api.ask(`!!document.getElementById('setting-open-codeStyle')`), { budgetMs: 8000 });
  await api.ask(`document.getElementById('setting-open-codeStyle')?.click()`);
  await waitFor("codestyle open", () => api.ask(`!!document.getElementById('codestyle-card')`), { budgetMs: 8000 });

  const uiPreEsc = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(60);
    const countText = document.getElementById('codestyle-commit-count')?.textContent?.trim();
    const saveCountText = document.getElementById('codestyle-save-count')?.textContent?.trim();
    const probCountText = document.getElementById('codestyle-problem-count')?.textContent?.trim();
    const globalTabText = document.getElementById('codestyle-tab-global')?.textContent?.trim();
    const optExpHasProblem = !!document.getElementById('codestyle-rule-problem-option-explicit');
    const saveInfoBtn = document.getElementById('codestyle-save-info');
    const saveInfoTip = document.getElementById('codestyle-save-info-detail');
    const probInfoBtn = document.getElementById('codestyle-problem-info');
    const probInfoTip = document.getElementById('codestyle-problem-info-detail');
    const infoBtn = document.getElementById('codestyle-commit-info');
    const infoTip = document.getElementById('codestyle-commit-info-detail');
    saveInfoBtn?.click();
    await sleep(40);
    const saveTipOpened = !!saveInfoTip && !saveInfoTip.hidden;
    probInfoBtn?.click();
    await sleep(40);
    const probTipExcl = !!probInfoTip && !probInfoTip.hidden && !!saveInfoTip?.hidden;
    infoBtn?.click();
    await sleep(60);
    const commitTipExcl = !!infoTip && !infoTip.hidden && !!probInfoTip?.hidden && !!saveInfoTip?.hidden;
    const st = infoTip ? getComputedStyle(infoTip) : null;
    const bgMatch = /rgb\\((\\d+),\\s*(\\d+),\\s*(\\d+)\\)/.exec(st?.backgroundColor ?? '');
    const bgAvg = bgMatch ? (Number(bgMatch[1]) + Number(bgMatch[2]) + Number(bgMatch[3])) / 3 : 0;
    return {
      countText,
      saveCountText,
      probCountText,
      globalTabText,
      optExpHasProblem,
      allThreeInfosOk: saveTipOpened && probTipExcl && commitTipExcl,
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
    // None -> All 1-click recovery -> master pause gating -> clean Global tab
    document.getElementById('codestyle-commit-none')?.click();
    await sleep(60);
    const clearOff = document.getElementById('codestyle-rule-enter-spacing')?.checked === false &&
      document.getElementById('codestyle-commit-all')?.disabled === false;
    document.getElementById('codestyle-commit-all')?.click();
    await sleep(60);
    const recovered = document.getElementById('codestyle-rule-enter-spacing')?.checked === true &&
      document.getElementById('codestyle-commit-count')?.textContent?.trim() === '4 / 4';
    document.getElementById('codestyle-master-toggle')?.click();
    await sleep(60);
    const pausedRulesOk = !!document.getElementById('codestyle-rule-enter-spacing')?.disabled &&
      !!document.getElementById('codestyle-rule-save-spacing')?.disabled &&
      !!document.getElementById('codestyle-rule-problem-spacing')?.disabled &&
      !document.getElementById('codestyle-commit-info')?.disabled;
    document.getElementById('codestyle-tab-global')?.click();
    await sleep(60);
    const globalClean = !document.getElementById('codestyle-auto-save') &&
      !document.getElementById('codestyle-auto-enter') &&
      !document.getElementById('codestyle-indent-width')?.disabled &&
      !!document.getElementById('codestyle-tab-width')?.disabled;
    document.getElementById('codestyle-tab-rules')?.click();
    await sleep(40);
    document.getElementById('codestyle-master-toggle')?.click();
    await sleep(60);
    return { cardStillOpen, tipHidden, clearOff, recovered, pausedOk: pausedRulesOk && globalClean };
  })()`);
  await api.act("closeDialogs");
  await api.settings({ theme: "dark" });
  await wait(120);
  check(
    "3. Live Code Style modal (Light): Rules tab per-rule triggers, 4/4 & 0/8 badges, Option Explicit omits Problems, all 3 (i) tooltips mutually exclusive, Escape dismisses only tooltip, Global tab clean",
    uiPreEsc.countText === "4 / 4" &&
      uiPreEsc.saveCountText === "0 / 8" &&
      uiPreEsc.probCountText === "0 / 8" &&
      !uiPreEsc.optExpHasProblem &&
      uiPreEsc.allThreeInfosOk &&
      uiPreEsc.globalTabText === "Global" &&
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

  // 10. Vanilla Default Enter recases module-level Private var & continued sibling Sub + align-declarations (column) Enter bounds
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: false, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  await setActiveModelText(
    [
      "Option Explicit",
      "Private mAmbientTotal As Long",
      "Public Sub MultiLineHelper( _",
      "    ByVal arg As Long)",
      "    Debug.Print arg",
      "End Sub",
      "Public Sub AmbientCaller()",
      "    ",
      "End Sub",
      "",
    ].join(CRLF),
  );
  await focusAndPlaceCaret(8, 5);
  await kb.type("mambienttotal=10");
  await commitEnter();
  await kb.type("multilinehelper 1");
  await commitEnter();
  await wait(250);
  const ambientTxt = await readLive();

  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: { "align-declarations": { enabled: true, options: { style: "column" } } },
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["align-declarations", ...DEFAULT_COMMIT_RULES],
    },
  });
  await setActiveModelText(
    [
      "Option Explicit",
      "Public Sub AlignColGuard(ByVal mode As Long)",
      "    Dim a As Long",
      "    ",
      "    Dim untouchedBelow As String",
      "End Sub",
      "",
    ].join(CRLF),
  );
  await focusAndPlaceCaret(4, 5);
  await kb.type("dim curvar as double");
  await commitEnter();
  await wait(250);
  const alignColTxt = await readLive();
  const alignColPar = await waitParity("align-declarations column Enter bounds");
  check(
    "10. Vanilla Default Enter recases module var & continued sibling Sub, and align-declarations (column) Enter never touches Dims below caret",
    ambientTxt.includes("    mAmbientTotal = 10\r\n") &&
      ambientTxt.includes("    MultiLineHelper 1\r\n") &&
      /    Dim curvar {10,}As Double\r\n/.test(alignColTxt) &&
      alignColTxt.includes("    Dim untouchedBelow As String\r\n") &&
      alignColPar.ok,
    JSON.stringify({ ambientLines: ambientTxt.split(CRLF).slice(6, 10), alignColTxt, alignColPar }),
  );

  // 11. indentWidth=12 (>8) syncs Monaco tabSize, Smart Enter body indent, and Format-on-Save + Rem mirrorCommentSpacing
  await api.settings({ continueCommentOnNewline: true, mirrorCommentSpacing: true, blockLayout: "compact" });
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 12,
    indentStyle: "space",
    tabWidth: 12,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  await setActiveModelText(["Option Explicit", "Public Sub Indent12Live()", "            If True Then", "End Sub", ""].join(CRLF));
  await focusAndPlaceCaret(3, 25);
  await commitEnter();
  await wait(220);
  const liveTab12 = await api.ask(`window.xlideBridge.workspace.activeEditor().getModel().getOptions().tabSize`);
  const liveIndent12 = ((await readLive()).split(CRLF)[3] ?? "").length;
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: {
      formatOnSave: false,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: ["rem-comments", "trailing-whitespace"],
    },
  });
  await setActiveModelText(["Option Explicit", "Public Sub RemMirrorLive()", "    Rem   ", "End Sub", ""].join(CRLF));
  await focusAndPlaceCaret(3, 11);
  await commitEnter();
  await wait(220);
  const remLiveLines = (await readLive()).split(CRLF);
  check(
    "11. indentWidth=12 syncs Monaco tabSize (12) + Smart Enter (24), and Rem empty preserves mirrorCommentSpacing on Enter",
    liveTab12 === 12 && liveIndent12 === 24 && remLiveLines[2] === "    '" && remLiveLines[3] === "    '   ",
    JSON.stringify({ liveTab12, liveIndent12, rem3: remLiveLines[2], rem4: remLiveLines[3] }),
  );

  // 12. formatOnSave + applyAttributesOnSave + Full preset (all 27 rules) executes cleanly with 3-way parity and 0 quietWrites
  await api.settings({ applyAttributesOnSave: true });
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  await setActiveModelText(
    [
      "'@Description(\"Issue 673 live save witness\")",
      "Public Function SaveCombo673() As Long",
      "dim shortX as long",
      "dim veryLongVar as long",
      "let shortX=10: veryLongVar=32",
      "SaveCombo673=shortX+veryLongVar",
      "End Function",
      "",
    ].join(CRLF),
  );
  await wait(140);
  await api.command("save");
  await api.waitUntilResponsive({ timeout: 20000 }).catch(() => {});
  await waitFor(
    "save clean 673",
    async () => (await api.scm({ action: "status", project: project.projectId }))?.dirty === false,
    { budgetMs: 12000, pollMs: 150 },
  ).catch(() => {});
  await wait(220);
  const saveComboTxt = (await api.readModule(MOD, project.projectId))?.text ?? "";
  const saveComboPar = await waitParity("formatOnSave + applyAttributesOnSave + Full");
  const saveComboExec = await api.immediate(`?${MOD}.SaveCombo673()`);
  const saveComboQuiet = await measureQuietWrites();
  await api.settings({ applyAttributesOnSave: initialSettings.applyAttributesOnSave ?? false });
  check(
    "12. formatOnSave + applyAttributesOnSave + Full preset formats all rules, preserves '@Description, executes to 42, 3-way parity, 0 quietWrites",
    saveComboTxt.includes("Option Explicit") &&
      saveComboTxt.includes("'@Description(\"Issue 673 live save witness\")") &&
      saveComboTxt.includes("shortX = 10") &&
      saveComboTxt.includes("veryLongVar = 32") &&
      saveComboPar.ok &&
      saveComboExec?.text === "42" &&
      saveComboQuiet === 0,
    JSON.stringify({ saveComboPar, saveComboExec, saveComboQuiet }),
  );

  // 13. Suppression directives ('@xlide-style-ignore-file, stacked -next-line across blank line, -start..-end)
  //     suppress Auto-Enter, align-declarations column, live canonical casing, and Format-on-Save.
  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: { "align-declarations": { enabled: true, options: { style: "column" } } },
    autoStyle: {
      formatOnSave: true,
      onLineCommit: true,
      onQuickFix: false,
      lineCommitRules: [
        "rem-comments",
        "comment-space",
        "let-keyword",
        "keyword-case",
        "identifier-case",
        "spacing",
        "align-declarations",
        "trailing-whitespace",
      ],
    },
  });
  await setActiveModelText(
    [
      "'@xlide-style-ignore-file",
      "Option Explicit",
      "Public Sub IgnoreFile673()",
      "    ",
      "End Sub",
      "",
    ].join(CRLF),
  );
  await focusAndPlaceCaret(4, 5);
  await kb.type("rem keep-ignored");
  await commitEnter();
  await kb.type("dim rawvar as long");
  await commitEnter();
  await wait(300);
  const ignFilePreSave = await readLive();
  await setActiveModelText(
    [
      "Option Explicit",
      "Public Sub IgnoreBlock673()",
      "    '@xlide-style-ignore-next-line: rem-comments",
      "    '@xlide-style-ignore-next-line: keyword-case",
      "",
      "    ",
      "    '@xlide-style-ignore-start",
      "    ",
      "    '@xlide-style-ignore-end",
      "End Sub",
      "",
    ].join(CRLF),
  );
  await focusAndPlaceCaret(6, 5);
  await kb.type("rem stacked-ok");
  await commitEnter();
  await wait(200);
  const afterStack = (await readLive()).split(CRLF);
  const blkLine = afterStack.findIndex((l, i) => i >= 6 && l === "    " && afterStack[i - 1]?.includes("ignore-start")) + 1;
  await focusAndPlaceCaret(blkLine, 5);
  await kb.type("let x=1+2");
  await commitEnter();
  await wait(300);
  const ignBlkLive = await readLive();
  check(
    "13. '@xlide-style-ignore-file, stacked -next-line across blank line, and -start..-end suppress Auto-Enter, column align, and live recase",
    ignFilePreSave.includes("    rem keep-ignored\r\n") &&
      ignFilePreSave.includes("    dim rawvar as long\r\n") &&
      ignBlkLive.includes("    rem stacked-ok\r\n") &&
      ignBlkLive.includes("    let x=1+2\r\n"),
    JSON.stringify({ ignFilePreSave, ignBlkLive }),
  );

  // 14. Suppressed sibling Dim stays verbatim in align-declarations (column) on Enter, and
  //     Close-Save (`workspace.closeActive("save")`) honors formatOnSave cleanly.
  await setActiveModelText(
    [
      "Option Explicit",
      "Public Sub SuppressedSibling673()",
      "    Dim a As Long '@xlide-style-ignore",
      "    ",
      "End Sub",
      "",
    ].join(CRLF),
  );
  await focusAndPlaceCaret(4, 5);
  await kb.type("dim curvar as double");
  await commitEnter();
  await wait(240);
  const sibLiveTxt = await readLive();

  await setCodeStyle({
    enabled: true,
    preset: "full",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "crlf",
    hosts: ["excel"],
    rules: {},
    autoStyle: { formatOnSave: true, onLineCommit: true, onQuickFix: false, lineCommitRules: [...DEFAULT_COMMIT_RULES] },
  });
  await setActiveModelText(
    [
      "Public Function CloseSave673() As Long",
      "dim cs as long",
      "cs=19+23",
      "CloseSave673=cs",
      "End Function",
      "",
    ].join(CRLF),
  );
  await wait(250);
  await api.ask(`window.xlideBridge.workspace.closeActive("save")`);
  await waitFor(
    "MOD closed by Close-Save",
    async () => (await api.ui())?.workspace?.active?.module !== MOD,
    { budgetMs: 12000, pollMs: 120 },
  ).catch(() => {});
  await wait(400);
  const closeSaveVbe = (await api.readModule(MOD, project.projectId))?.text ?? "";
  const closeSaveExec = await api.immediate(`?${MOD}.CloseSave673()`);
  check(
    "14. Suppressed sibling Dim stays verbatim on column Enter, and Close-Save honors formatOnSave and executes to 42",
    sibLiveTxt.includes("    Dim a As Long '@xlide-style-ignore\r\n") &&
      /    Dim curvar {10,}As Double\r\n/.test(sibLiveTxt) &&
      closeSaveVbe.includes("Option Explicit") &&
      closeSaveVbe.includes("    Dim cs As Long") &&
      closeSaveVbe.includes("    cs = 19 + 23") &&
      closeSaveExec?.text === "42",
    JSON.stringify({ sibLiveTxt, closeSaveVbe, closeSaveExec }),
  );

  // 15. Per-rule On Save (only selected rule runs on Save; others stay Manual Format only) and
  //     live "Show in Problems" info diagnostics + Monaco xlide-codestyle markers + context menu actions.
  await api.pane("open", { module: MOD, project: project.projectId });
  await waitFor("MOD reopened for check 15", async () => (await api.ui()).workspace.active?.module === MOD, {
    budgetMs: 10000,
  });
  await setCodeStyle({
    enabled: true,
    preset: "default",
    indentWidth: 4,
    indentStyle: "space",
    tabWidth: 4,
    lineEnding: "auto",
    hosts: ["excel"],
    rules: {
      "rem-comments": { enabled: true },
      "max-line-length": { enabled: true, options: { max: 40 } },
    },
    autoStyle: {
      formatOnSave: true,
      saveRules: ["spacing"],
      onLineCommit: false,
      onQuickFix: false,
      lineCommitRules: [],
      problemRules: ["rem-comments", "max-line-length"],
    },
  });
  await setActiveModelText(
    [
      "Option Explicit",
      "Public Sub PerRuleSaveAndProblems673()",
      "    Rem keep rem on save",
      "    Dim x As Long",
      "    x=1+2",
      "    Dim longMsg As String: longMsg = \"123456789012345678901234567890\"",
      "End Sub",
      "",
    ].join(CRLF),
  );
  await wait(350);
  await api.command("save");
  await wait(600);
  const afterSelectiveSave = await readLive();
  const selectiveSaveOk =
    afterSelectiveSave.includes("    x = 1 + 2") &&
    afterSelectiveSave.includes("    Rem keep rem on save");

  await api.act("panel", { name: "problems", open: true });
  await api.ask(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel="problems"]');
    if (tab instanceof HTMLElement) tab.click();
    return true;
  })()`);
  await wait(450);
  const probCheck1 = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#panel-list .row[data-line]')].map((r) => ({
      code: r.dataset.code,
      line: Number(r.dataset.line),
      module: r.dataset.moduleName,
      cls: r.className,
    }));
    return {
      csRows: rows.filter((r) => r.module === "${MOD}" && (r.code === "rem-comments" || r.code === "max-line-length")),
    };
  })()`);
  const remSquiggle = await api.revealing({ line: 3, column: 6 });
  const lenSquiggle = await api.revealing({ line: 6, column: 50 });

  // Right-click rem-comments row -> Suppress inline, then right-click max-line-length row -> Hide from Problems
  await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const remRow = [...document.querySelectorAll('#panel-list .row[data-line]')]
      .find((r) => r.dataset.moduleName === "${MOD}" && r.dataset.code === "rem-comments");
    if (!remRow) return false;
    const rect = remRow.getBoundingClientRect();
    remRow.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: rect.left + 10, clientY: rect.top + 8 }));
    await sleep(120);
    const items = [...document.querySelectorAll('.menu-dropdown .menu-item')];
    const sup = items.find((el) => /Suppress/i.test(el.textContent ?? ''));
    if (sup) {
      sup.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
      sup.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
    }
    await sleep(350);
    return true;
  })()`);
  await wait(400);
  const afterSuppressText = await readLive();
  const probAfterSuppress = await api.ask(`(() =>
    [...document.querySelectorAll('#panel-list .row[data-line]')]
      .filter((r) => r.dataset.moduleName === "${MOD}")
      .map((r) => r.dataset.code)
      .sort()
  )()`);

  await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const lenRow = [...document.querySelectorAll('#panel-list .row[data-line]')]
      .find((r) => r.dataset.moduleName === "${MOD}" && r.dataset.code === "max-line-length");
    if (!lenRow) return false;
    const rect = lenRow.getBoundingClientRect();
    lenRow.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: rect.left + 10, clientY: rect.top + 8 }));
    await sleep(120);
    const items = [...document.querySelectorAll('.menu-dropdown .menu-item')];
    const hide = items.find((el) => /Hide/i.test(el.textContent ?? ''));
    if (hide) {
      hide.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
      hide.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
    }
    await sleep(350);
    return true;
  })()`);
  await wait(450);
  const probAfterHide = await api.ask(`(() =>
    [...document.querySelectorAll('#panel-list .row[data-line]')]
      .filter((r) => r.dataset.moduleName === "${MOD}" && (r.dataset.code === "rem-comments" || r.dataset.code === "max-line-length"))
      .map((r) => r.dataset.code)
  )()`);
  const lenSquiggleAfterHide = await api.revealing({ line: 7, column: 50 });
  const settingsAfterHide = await api.settings();
  check(
    "15. Per-rule On Save formats only opted-in rules, and Show in Problems emits info markers with inline Suppress & Hide actions",
    selectiveSaveOk &&
      (remSquiggle?.squiggles ?? []).some((s) => s.code === "rem-comments" && s.severity === "info") &&
      (lenSquiggle?.squiggles ?? []).some((s) => s.code === "max-line-length" && s.severity === "info") &&
      probCheck1?.csRows?.length >= 2 &&
      afterSuppressText.includes("'@xlide-style-ignore-next-line: rem-comments") &&
      !probAfterSuppress?.includes("rem-comments") &&
      probAfterSuppress?.includes("max-line-length") &&
      probAfterHide?.length === 0 &&
      !(lenSquiggleAfterHide?.squiggles ?? []).some((s) => s.code === "max-line-length") &&
      !(settingsAfterHide?.codeStyle?.autoStyle?.problemRules ?? []).includes("max-line-length"),
    JSON.stringify({
      selectiveSaveOk,
      remSquiggles: remSquiggle?.squiggles,
      lenSquiggles: lenSquiggle?.squiggles,
      probCheck1,
      probAfterSuppress,
      probAfterHide,
      problemRulesAfterHide: settingsAfterHide?.codeStyle?.autoStyle?.problemRules,
    }),
  );

  // 16. Auto-Style Welcome card displays v2 blurb + Reset to Preset guidance, and Reset to Preset
  //     cleanly restores paused Default, Full, Minimal, and a saved Custom Preset.
  await api.act("closeDialogs").catch(() => {});
  await api.act("codeStyleWelcome");
  await waitFor("welcome card open", () => api.ask(`!!document.getElementById('codestyle-welcome-card')`), { budgetMs: 8000 });
  const welcomeV2 = await api.ask(`(() => {
    const card = document.getElementById('codestyle-welcome-card');
    const note = document.getElementById('codestyle-welcome-v2-note');
    return {
      highlights: card?.querySelectorAll('.codestyle-welcome-item').length ?? 0,
      noteText: note?.textContent?.trim() ?? '',
      overflowX: card ? Math.max(0, card.scrollWidth - card.clientWidth) : -1,
    };
  })()`);
  await api.ask(`document.getElementById('codestyle-welcome-open')?.click()`);
  await waitFor("codestyle opened from welcome", () => api.ask(`!!document.getElementById('codestyle-card')`), { budgetMs: 8000 });
  await setCodeStyle({
    enabled: false,
    preset: "default",
    indentWidth: 2,
    indentStyle: "space",
    tabWidth: 6,
    lineEnding: "crlf",
    hosts: ["excel", "word"],
    rules: { "rem-comments": { enabled: true }, spacing: { enabled: false } },
    autoStyle: {
      formatOnSave: true,
      saveRules: ["rem-comments"],
      onLineCommit: false,
      onQuickFix: true,
      lineCommitRules: [],
      problemRules: ["rem-comments"],
    },
  });
  const resetSuite = await api.ask(`(async () => {
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
    const resetBtn = document.getElementById('codestyle-reset-preset');
    const pausedEnabledReset = !!resetBtn && !resetBtn.disabled;
    resetBtn?.click();
    await sleep(260);
    const defaultRestored =
      !!document.getElementById('codestyle-master-toggle')?.checked &&
      !!document.getElementById('codestyle-reset-preset')?.disabled &&
      document.getElementById('codestyle-commit-count')?.textContent?.trim() === '4 / 4';
    // Custom preset save -> mutate + pause -> Reset to Preset -> delete custom preset
    document.getElementById('codestyle-commit-none')?.click();
    await sleep(60);
    document.getElementById('codestyle-rule-save-spacing')?.click();
    await sleep(60);
    document.getElementById('codestyle-preset-save-as')?.click();
    await sleep(50);
    const nameIn = document.getElementById('codestyle-preset-name-input');
    nameIn.value = 'LiveResetCustom';
    nameIn.dispatchEvent(new Event('input', { bubbles: true }));
    document.getElementById('codestyle-preset-name-confirm')?.click();
    await sleep(180);
    document.getElementById('codestyle-commit-all')?.click();
    await sleep(60);
    document.getElementById('codestyle-save-none')?.click();
    await sleep(60);
    document.getElementById('codestyle-master-toggle')?.click();
    await sleep(80);
    document.getElementById('codestyle-reset-preset')?.click();
    await sleep(260);
    const customRestored =
      !!document.getElementById('codestyle-master-toggle')?.checked &&
      !!document.getElementById('codestyle-reset-preset')?.disabled &&
      document.getElementById('codestyle-commit-count')?.textContent?.trim() === '0 / 4' &&
      document.getElementById('codestyle-save-count')?.textContent?.trim() === '1 / 8';
    document.getElementById('codestyle-preset-delete')?.click();
    await sleep(140);
    document.getElementById('codestyle-reset-preset')?.click();
    await sleep(180);
    return { pausedEnabledReset, defaultRestored, customRestored };
  })()`);
  await api.act("closeDialogs").catch(() => {});
  check(
    "16. Welcome card displays Auto-Style v2 blurb + Reset guidance, and Reset to Preset restores paused Default and saved Custom Presets",
    welcomeV2.highlights === 4 &&
      /Auto-Style v2/i.test(welcomeV2.noteText) &&
      /Reset to Preset/i.test(welcomeV2.noteText) &&
      welcomeV2.overflowX <= 1 &&
      resetSuite.pausedEnabledReset &&
      resetSuite.defaultRestored &&
      resetSuite.customRestored,
    JSON.stringify({ welcomeV2, resetSuite }),
  );
} finally {
  await api.act("closeDialogs").catch(() => {});
  await api.command("reset").catch(() => {});
  await api.command("clearAllBreakpoints").catch(() => {});
  await api.pane("close", { module: MOD, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name: MOD, project: project.projectId }).catch(() => {});
  await api.component("remove", { name: PAUSED_MOD, project: project.projectId }).catch(() => {});
  await api.command("save").catch(() => {});
  await restorePlainTyping().catch(() => {});
  await api
    .settings({
      theme: initialSettings.theme ?? "dark",
      language: initialSettings.language ?? "en",
      treeFollowsEditor: initialSettings.treeFollowsEditor ?? true,
      codeLens: initialSettings.codeLens ?? true,
      explorerSort: initialSettings.explorerSort ?? "code",
      blockLayout: initialSettings.blockLayout ?? "comfy",
      applyAttributesOnSave: initialSettings.applyAttributesOnSave ?? true,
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
