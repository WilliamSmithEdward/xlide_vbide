/*
 * Live Excel integration test for semantic badges, optical centering, per-pane badge visibility
 * (right-click context menu + Settings "Badges" section), theme-controlled badge & diagnostic
 * status colors, severity-aware Problem badges (Problems tab, Explorer rows, Editor tabs), and
 * non-English localization (Japanese + Arabic RTL).
 *
 * Uses disposable modules inside the open fixture workbook and restores all settings on exit.
 */

import { writeFileSync } from "node:fs";
import path from "node:path";
import { open, reporter, wait } from "./xlide-api.mjs";
import { loopbackUrl } from "./loopback-url.mjs";
import { isEditorTarget } from "./cdp-targets.mjs";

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

console.log(`Live badge & theme integration suite on project: ${project.project}\n`);

// Connect a DevTools WebSocket for optional optical-centering screenshot capture.
const targets = await (
  await fetch(loopbackUrl(api.devtoolsPort, "/json"), { redirect: "error" })
).json();
const page = targets.find(isEditorTarget);
if (!page) {
  throw new Error("editor DevTools target not listed");
}
const socket = new WebSocket(page.webSocketDebuggerUrl);
await new Promise((resolve, reject) => {
  socket.onopen = resolve;
  socket.onerror = reject;
});
let cdpSeq = 0;
const cdpWaiting = new Map();
socket.onmessage = ({ data }) => {
  const msg = JSON.parse(data);
  if (msg.id && cdpWaiting.has(msg.id)) {
    const { resolve, reject } = cdpWaiting.get(msg.id);
    cdpWaiting.delete(msg.id);
    if (msg.error) reject(new Error(msg.error.message));
    else resolve(msg.result);
  }
};
const cdp = (method, params = {}) =>
  new Promise((resolve, reject) => {
    const id = ++cdpSeq;
    cdpWaiting.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });

const MOD_ERR = "BadgeLiveErr";
const MOD_WARN = "BadgeLiveWarn";
const MOD_INFO = "BadgeLiveInfo";
const ALL_DISPOSABLE = [MOD_ERR, MOD_WARN, MOD_INFO];

const initialSettings = await api.settings();
const originalLanguage = initialSettings.language ?? "en";
const originalTheme = initialSettings.theme ?? "dark";
const originalHiddenPaneBadges = Array.isArray(initialSettings.hiddenPaneBadges)
  ? initialSettings.hiddenPaneBadges
  : [];
const originalHideExplorer = initialSettings.explorerHideProblemBadges === true;
const originalHideTabs = initialSettings.editorHideTabProblemBadges === true;

async function until(what, predicate, budgetMs = 20000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const answer = await predicate();
    if (answer) return answer;
    await wait(200);
  }
  throw new Error(`timed out waiting for ${what}`);
}

async function switchLanguage(lang, expectedDir = "ltr") {
  await api.settings({ language: lang });
  await until(
    `language ${lang} (${expectedDir}) active`,
    async () => {
      const state = await api.ask(`({
        lang: document.documentElement.lang,
        dir: document.documentElement.dir || 'ltr',
      })`);
      return state.lang === lang && state.dir === expectedDir ? state : null;
    },
    12000,
  );
  await wait(200);
}

const errModuleCode = [
  "Option Explicit", // 1
  "", // 2
  "'@Region Setup", // 3
  "'TODO: Review error handling", // 4
  "Public Sub CauseError()", // 5
  "    undeclaredBadVar = 42", // 6 (error: undeclared variable)
  "End Sub", // 7
  "'@End Region", // 8
  "", // 9
  "'@Region Helpers", // 10
  "Public Sub HelperWork()", // 11
  "    Dim x As Long", // 12
  "    x = 7", // 13
  "End Sub", // 14
  "'@End Region", // 15
].join(CRLF);

const warnModuleCode = [
  "Public Function MissingReturn() As Long", // 1 (warning: missing Option Explicit + unassigned function return)
  "    Dim a, b As Long", // 2 (warning: implicit Variant)
  "    a = 1", // 3
  "    b = 2", // 4
  "    Debug.Print a + b", // 5
  "End Function", // 6
].join(CRLF);

const infoModuleCode = [
  "Option Explicit", // 1
  "", // 2
  "Public Sub OnlyInfo()", // 3
  "    Dim unusedCounter As Long", // 4 (info: unused variable)
  "    Debug.Print 1", // 5
  "End Sub", // 6
].join(CRLF);

try {
  // Clean start
  await api.act("closeDialogs").catch(() => {});
  await api.settings({
    language: "en",
    theme: "dark",
    hiddenPaneBadges: "",
    explorerHideProblemBadges: false,
    editorHideTabProblemBadges: false,
  });
  await wait(300);

  for (const modName of ALL_DISPOSABLE) {
    await api
      .pane("close", { module: modName, project: project.projectId, answer: "discard" })
      .catch(() => {});
    await api.component("remove", { name: modName, project: project.projectId }).catch(() => {});
  }
  await api.act("bookmark", { which: "clear" }).catch(() => {});
  await api.command("clearAllBreakpoints").catch(() => {});
  await wait(300);

  // Create disposable modules with distinct diagnostic severities (error, warning, info)
  await api.component("add", { kind: "standard", name: MOD_ERR, project: project.projectId });
  await api.writeModule(MOD_ERR, errModuleCode, project.projectId, { by: "developer" });
  await api.component("add", { kind: "standard", name: MOD_WARN, project: project.projectId });
  await api.writeModule(MOD_WARN, warnModuleCode, project.projectId, { by: "developer" });
  await api.component("add", { kind: "standard", name: MOD_INFO, project: project.projectId });
  await api.writeModule(MOD_INFO, infoModuleCode, project.projectId, { by: "developer" });

  // Open all 3 tabs so Explorer, Editor tabs, Regions, Tags, Bookmarks, Breakpoints, Problems all populate
  await api.pane("open", { module: MOD_INFO, project: project.projectId });
  await wait(300);
  await api.pane("open", { module: MOD_WARN, project: project.projectId });
  await wait(300);
  await api.pane("open", { module: MOD_ERR, project: project.projectId });
  await wait(500);

  // Add 2 bookmarks and 1 breakpoint in MOD_ERR
  await api.caret(5, 1, MOD_ERR, project.projectId);
  await api.act("bookmark", { which: "toggle" });
  await api.caret(12, 1, MOD_ERR, project.projectId);
  await api.act("bookmark", { which: "toggle" });
  await api.breakpoint(MOD_ERR, 13, { project: project.projectId, state: "on" });

  // Open Tags, Regions, and Problems panes so counts populate
  await api.act("openPane", { name: "tags" });
  await wait(400);
  await api.act("openPane", { name: "regions" });
  await wait(400);
  await api.act("openPane", { name: "problems" });
  await wait(400);

  // Wait for analyzer findings on BOTH modules (error in MOD_ERR, warning in MOD_WARN)
  let lastBadgeDebug = null;
  const badgesState = await until(
    "Explorer, Editor tab, and Pane tab badges populated",
    async () => {
      const snap = await api.ask(`(() => {
        const errTree = document.querySelector('.tree-item[data-component="${MOD_ERR}"] .tree-badge');
        const warnTree = document.querySelector('.tree-item[data-component="${MOD_WARN}"] .tree-badge');
        const infoTree = document.querySelector('.tree-item[data-component="${MOD_INFO}"] .tree-badge');
        const errTab = document.querySelector('.group-tabs .tab[data-module="${MOD_ERR}"] .tab-badge');
        const warnTab = document.querySelector('.group-tabs .tab[data-module="${MOD_WARN}"] .tab-badge');
        const infoTab = document.querySelector('.group-tabs .tab[data-module="${MOD_INFO}"] .tab-badge');
        const probBadge = document.querySelector('.panel-tab[data-panel="problems"] .tab-badge');
        const regBadge = document.querySelector('.panel-tab[data-panel="regions"] .tab-badge');
        const bmBadge = document.querySelector('.panel-tab[data-panel="bookmarks"] .tab-badge');
        const bpBadge = document.querySelector('.panel-tab[data-panel="breakpoints"] .tab-badge');
        const tagBadge = document.querySelector('.panel-tab[data-panel="tags"] .tab-badge');
        const info = (el) => {
          if (!el) return null;
          const cs = getComputedStyle(el);
          return {
            text: el.textContent.trim(),
            type: el.dataset.badgeType ?? null,
            bg: cs.backgroundColor,
            fg: cs.color,
            display: cs.display,
            alignItems: cs.alignItems,
            justifyContent: cs.justifyContent,
            height: cs.height,
            minWidth: cs.minWidth,
            lineHeight: cs.lineHeight,
            borderRadius: cs.borderRadius,
          };
        };
        return {
          errTree: info(errTree),
          warnTree: info(warnTree),
          infoTree: info(infoTree),
          errTab: info(errTab),
          warnTab: info(warnTab),
          infoTab: info(infoTab),
          problems: info(probBadge),
          regions: info(regBadge),
          bookmarks: info(bmBadge),
          breakpoints: info(bpBadge),
          tags: info(tagBadge),
        };
      })()`);
      lastBadgeDebug = snap;
      if (Object.values(snap).some((v) => v === null)) {
        return null;
      }
      return snap;
    },
    20000,
  ).catch((err) => {
    throw new Error(`${err.message}; last snapshot: ${JSON.stringify(lastBadgeDebug)}`);
  });

  // --- 1. Semantic badge types (no red on Bookmarks / Regions / Tags / Breakpoints) ---
  console.log("=== 1. Semantic badge colors & severity-aware Problem badges ===");
  check(
    "Bookmarks badge uses info type (blue, not red)",
    badgesState.bookmarks.type === "info" &&
      badgesState.bookmarks.bg === "rgb(0, 122, 204)" &&
      badgesState.bookmarks.fg === "rgb(255, 255, 255)",
    JSON.stringify(badgesState.bookmarks),
  );
  check(
    "Regions badge uses info type (blue, not red)",
    badgesState.regions.type === "info" &&
      badgesState.regions.bg === "rgb(0, 122, 204)" &&
      badgesState.regions.fg === "rgb(255, 255, 255)",
    JSON.stringify(badgesState.regions),
  );
  check(
    "Tags badge uses info type (blue, not red)",
    badgesState.tags.type === "info" && badgesState.tags.bg === "rgb(0, 122, 204)",
    JSON.stringify(badgesState.tags),
  );
  check(
    "Breakpoints badge uses debug type (debug orange, not red)",
    badgesState.breakpoints.type === "debug" &&
      badgesState.breakpoints.bg === "rgb(168, 71, 24)" &&
      badgesState.breakpoints.fg === "rgb(255, 255, 255)",
    JSON.stringify(badgesState.breakpoints),
  );
  check(
    "Problems pane badge uses error type when error findings are visible",
    badgesState.problems.type === "error" && badgesState.problems.bg === "rgb(190, 17, 0)",
    JSON.stringify(badgesState.problems),
  );
  check(
    "Explorer badge for error module uses error type (red)",
    badgesState.errTree.type === "error" && badgesState.errTree.bg === "rgb(190, 17, 0)",
    JSON.stringify(badgesState.errTree),
  );
  check(
    "Explorer badge for warning-only module uses warn type (yellow + dark fg)",
    badgesState.warnTree.type === "warn" &&
      badgesState.warnTree.bg === "rgb(229, 192, 40)" &&
      badgesState.warnTree.fg === "rgb(27, 27, 31)",
    JSON.stringify(badgesState.warnTree),
  );
  check(
    "Explorer badge for info-only module uses info type (blue + white fg)",
    badgesState.infoTree.type === "info" &&
      badgesState.infoTree.bg === "rgb(0, 122, 204)" &&
      badgesState.infoTree.fg === "rgb(255, 255, 255)",
    JSON.stringify(badgesState.infoTree),
  );
  check(
    "Editor tab badge for error module uses error type (red)",
    badgesState.errTab.type === "error" && badgesState.errTab.bg === "rgb(190, 17, 0)",
    JSON.stringify(badgesState.errTab),
  );
  check(
    "Editor tab badge for warning-only module uses warn type (yellow + dark fg)",
    badgesState.warnTab.type === "warn" &&
      badgesState.warnTab.bg === "rgb(229, 192, 40)" &&
      badgesState.warnTab.fg === "rgb(27, 27, 31)",
    JSON.stringify(badgesState.warnTab),
  );
  check(
    "Editor tab badge for info-only module uses info type (blue + white fg)",
    badgesState.infoTab.type === "info" &&
      badgesState.infoTab.bg === "rgb(0, 122, 204)" &&
      badgesState.infoTab.fg === "rgb(255, 255, 255)",
    JSON.stringify(badgesState.infoTab),
  );

  // Toggle Errors severity filter OFF in Problems pane -> Problems tab badge shifts dynamically to warn (yellow)!
  await api.ask(`(() => {
    const btn = document.querySelector('#problems-filters [data-severity-filter="errors"]');
    btn?.click();
  })()`);
  await wait(250);
  const warnOnlyProblems = await api.ask(`(() => {
    const b = document.querySelector('.panel-tab[data-panel="problems"] .tab-badge');
    if (!b) return null;
    const cs = getComputedStyle(b);
    return { text: b.textContent.trim(), type: b.dataset.badgeType, bg: cs.backgroundColor, fg: cs.color };
  })()`);
  check(
    "Problems tab badge dynamically switches to yellow warn color when only warnings/messages are shown",
    warnOnlyProblems !== null &&
      warnOnlyProblems.type === "warn" &&
      warnOnlyProblems.bg === "rgb(229, 192, 40)" &&
      warnOnlyProblems.fg === "rgb(27, 27, 31)",
    JSON.stringify(warnOnlyProblems),
  );
  // Toggle Warnings OFF too -> shifts dynamically to info (blue)!
  await api.ask(`(() => {
    const btn = document.querySelector('#problems-filters [data-severity-filter="warnings"]');
    btn?.click();
  })()`);
  await wait(250);
  const infoOnlyProblems = await api.ask(`(() => {
    const b = document.querySelector('.panel-tab[data-panel="problems"] .tab-badge');
    if (!b) return null;
    const cs = getComputedStyle(b);
    return { text: b.textContent.trim(), type: b.dataset.badgeType, bg: cs.backgroundColor, fg: cs.color };
  })()`);
  check(
    "Problems tab badge dynamically switches to blue info color when only info/messages are shown",
    infoOnlyProblems !== null &&
      infoOnlyProblems.type === "info" &&
      infoOnlyProblems.bg === "rgb(0, 122, 204)",
    JSON.stringify(infoOnlyProblems),
  );
  // Restore Errors & Warnings filters ON
  await api.ask(`(() => {
    document.querySelector('#problems-filters [data-severity-filter="errors"]')?.click();
    document.querySelector('#problems-filters [data-severity-filter="warnings"]')?.click();
  })()`);
  await wait(200);

  // --- 2. Optical centering & optional live screenshot capture ---
  console.log("\n=== 2. Badge optical centering ===");
  const centering = await api.ask(`(() => {
    const measure = (sel) => {
      const el = document.querySelector(sel);
      if (!el || !el.firstChild) return null;
      const box = el.getBoundingClientRect();
      const range = document.createRange();
      range.selectNodeContents(el.firstChild);
      const tbox = range.getBoundingClientRect();
      const cs = getComputedStyle(el);
      return {
        display: cs.display,
        alignItems: cs.alignItems,
        justifyContent: cs.justifyContent,
        height: cs.height,
        lineHeight: cs.lineHeight,
        borderRadius: cs.borderRadius,
        deltaY: Number(((tbox.top + tbox.height / 2) - (box.top + box.height / 2)).toFixed(2)),
        deltaX: Number(((tbox.left + tbox.width / 2) - (box.left + box.width / 2)).toFixed(2)),
        rect: { x: Math.round(box.left), y: Math.round(box.top), w: Math.round(box.width), h: Math.round(box.height) },
      };
    };
    return {
      regions: measure('.panel-tab[data-panel="regions"] .tab-badge'),
      explorerErr: measure('.tree-item[data-component="${MOD_ERR}"] .tree-badge'),
      explorerWarn: measure('.tree-item[data-component="${MOD_WARN}"] .tree-badge'),
      editorTab: measure('.group-tabs .tab[data-module="${MOD_ERR}"] .tab-badge'),
    };
  })()`);

  for (const [label, m] of Object.entries(centering)) {
    check(
      `Badge "${label}" uses centered flex pill with centered glyph`,
      m !== null &&
        (m.display === "inline-flex" || m.display === "flex") &&
        m.alignItems === "center" &&
        m.justifyContent === "center" &&
        m.height === "16px" &&
        m.borderRadius === "999px" &&
        Math.abs(m.deltaY) <= 1.5 &&
        Math.abs(m.deltaX) <= 1.5,
      JSON.stringify(m),
    );
  }

  // Save zoomed crops for visual inspection if BADGE_SCREENSHOT_DIR is provided
  if (process.env.BADGE_SCREENSHOT_DIR) {
    const rects = await api.ask(`(() => {
      const bmTab = document.querySelector('.panel-tab[data-panel="bookmarks"]')?.getBoundingClientRect();
      const bpTab = document.querySelector('.panel-tab[data-panel="breakpoints"]')?.getBoundingClientRect();
      const treeErr = document.querySelector('.tree-item[data-component="${MOD_ERR}"]')?.getBoundingClientRect();
      const treeWarn = document.querySelector('.tree-item[data-component="${MOD_WARN}"]')?.getBoundingClientRect();
      const treeInfo = document.querySelector('.tree-item[data-component="${MOD_INFO}"]')?.getBoundingClientRect();
      return { bmTab, bpTab, treeErr, treeWarn, treeInfo };
    })()`);
    const captureClip = async (filename, clip) => {
      const res = await cdp("Page.captureScreenshot", {
        format: "png",
        clip: { ...clip, scale: 3 },
      });
      writeFileSync(
        path.join(process.env.BADGE_SCREENSHOT_DIR, filename),
        Buffer.from(res.data, "base64"),
      );
    };
    if (rects.bmTab && rects.bpTab) {
      const left = Math.max(0, Math.floor(Math.min(rects.bmTab.left, rects.bpTab.left) - 12));
      const right = Math.ceil(Math.max(rects.bmTab.right, rects.bpTab.right) + 12);
      const top = Math.max(0, Math.floor(Math.min(rects.bmTab.top, rects.bpTab.top) - 6));
      const bottom = Math.ceil(Math.max(rects.bmTab.bottom, rects.bpTab.bottom) + 6);
      await captureClip("badges-pane-tabs.png", {
        x: left,
        y: top,
        width: Math.max(40, right - left),
        height: Math.max(24, bottom - top),
      });
    }
    const treeBoxes = [rects.treeErr, rects.treeWarn, rects.treeInfo].filter(Boolean);
    if (treeBoxes.length >= 2) {
      const left = Math.max(0, Math.floor(Math.min(...treeBoxes.map((b) => b.left))));
      const right = Math.ceil(Math.max(...treeBoxes.map((b) => b.right)));
      const top = Math.max(0, Math.floor(Math.min(...treeBoxes.map((b) => b.top)) - 4));
      const bottom = Math.ceil(Math.max(...treeBoxes.map((b) => b.bottom)) + 4);
      await captureClip("badges-explorer.png", {
        x: left,
        y: top,
        width: Math.max(40, right - left),
        height: Math.max(24, bottom - top),
      });
    }
  }

  // --- 3. Per-pane right-click Hide/Show badge + Settings "Badges" section ---
  console.log("\n=== 3. Per-pane badge visibility (context menu + Settings Badges section) ===");
  const rightClickRegions = await api.ask(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel="regions"]');
    const rect = tab.getBoundingClientRect();
    tab.dispatchEvent(new MouseEvent('contextmenu', {
      bubbles: true, cancelable: true, clientX: rect.left + 8, clientY: rect.top + 8,
    }));
    const items = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent.trim());
    return items;
  })()`);
  check(
    "Right-clicking Regions tab offers 'Hide badge' menu item",
    rightClickRegions.includes("Hide badge"),
    JSON.stringify(rightClickRegions),
  );

  // Click "Hide badge" via pointerdown + pointerup (how contextmenu.ts triggers items)
  await api.ask(`(() => {
    const item = [...document.querySelectorAll('.menu-dropdown .menu-item')].find((el) => el.textContent.trim() === 'Hide badge');
    if (item) {
      item.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
      item.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
    }
  })()`);
  const afterHide = await until(
    "regions badge hidden via context menu",
    async () => {
      const state = await api.ask(`({
        rootAttr: document.documentElement.dataset.hiddenPaneBadges ?? '',
        regionsDisplay: getComputedStyle(document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')).display,
        bookmarksDisplay: getComputedStyle(document.querySelector('.panel-tab[data-panel="bookmarks"] .tab-badge')).display,
      })`);
      return state.regionsDisplay === "none" ? state : null;
    },
    8000,
  );
  check(
    "Clicking 'Hide badge' hides ONLY Regions badge while keeping Bookmarks badge visible",
    afterHide.rootAttr.includes("regions") &&
      afterHide.regionsDisplay === "none" &&
      (afterHide.bookmarksDisplay === "flex" || afterHide.bookmarksDisplay === "inline-flex"),
    JSON.stringify(afterHide),
  );

  // Right-click Regions tab again -> offers "Show badge" -> restores badge
  const rightClickRegionsHidden = await api.ask(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel="regions"]');
    const rect = tab.getBoundingClientRect();
    tab.dispatchEvent(new MouseEvent('contextmenu', {
      bubbles: true, cancelable: true, clientX: rect.left + 8, clientY: rect.top + 8,
    }));
    const items = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent.trim());
    const showItem = [...document.querySelectorAll('.menu-dropdown .menu-item')].find((el) => el.textContent.trim() === 'Show badge');
    if (showItem) {
      showItem.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, button: 0 }));
      showItem.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0 }));
    }
    return items;
  })()`);
  check(
    "Right-clicking Regions tab while hidden offers 'Show badge'",
    rightClickRegionsHidden.includes("Show badge"),
    JSON.stringify(rightClickRegionsHidden),
  );
  const afterShow = await until(
    "regions badge restored via context menu",
    async () => {
      const d = await api.ask(
        `getComputedStyle(document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')).display`,
      );
      return d === "flex" || d === "inline-flex" ? d : null;
    },
    8000,
  );
  check("Clicking 'Show badge' restores Regions badge", afterShow === "flex" || afterShow === "inline-flex", afterShow);

  // Open Settings -> Badges category tab -> test Hide All, individual check, Show All
  await api.act("toolbar", { command: "openSettings" });
  await until("settings modal visible", () => api.ask(`!!document.getElementById('settings-card')`), 8000);
  const settingsBadges = await api.ask(`(() => {
    const tab = document.querySelector('#settings-card .settings-tab[data-settings-category="badges"]');
    tab?.click();
    const visibleRows = [...document.querySelectorAll('#settings-rows .settings-row')].filter((r) => !r.hidden);
    const paneInputs = [...document.querySelectorAll('#settings-rows input[data-pane-badge]')].map((el) => ({
      pane: el.dataset.paneBadge,
      checked: el.checked,
    }));
    return {
      tabText: tab?.textContent?.trim() ?? null,
      visibleRowCount: visibleRows.length,
      paneInputs,
      hasShowAll: !!document.getElementById('setting-pane-badges-show-all'),
      hasHideAll: !!document.getElementById('setting-pane-badges-hide-all'),
    };
  })()`);
  check(
    "Settings dialog has dedicated 'Badges' category with Explorer, Editor tab, and all 6 per-pane toggles",
    settingsBadges.tabText === "Badges" &&
      settingsBadges.visibleRowCount === 3 &&
      settingsBadges.paneInputs.length === 6 &&
      settingsBadges.paneInputs.every((p) => p.checked) &&
      settingsBadges.hasShowAll &&
      settingsBadges.hasHideAll,
    JSON.stringify(settingsBadges),
  );

  // Click Hide All -> verify all badges hidden
  await api.ask(`document.getElementById('setting-pane-badges-hide-all')?.click()`);
  const allHidden = await until(
    "all pane badges hidden via Settings Hide All",
    async () => {
      const st = await api.ask(`({
        regions: getComputedStyle(document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')).display,
        bookmarks: getComputedStyle(document.querySelector('.panel-tab[data-panel="bookmarks"] .tab-badge')).display,
        problems: getComputedStyle(document.querySelector('.panel-tab[data-panel="problems"] .tab-badge')).display,
        hideAllDisabled: document.getElementById('setting-pane-badges-hide-all')?.disabled,
      })`);
      return st.regions === "none" && st.bookmarks === "none" && st.problems === "none" ? st : null;
    },
    8000,
  );
  check(
    "Settings 'Hide all' hides all pane badges and disables Hide all button",
    allHidden.regions === "none" &&
      allHidden.bookmarks === "none" &&
      allHidden.problems === "none" &&
      allHidden.hideAllDisabled === true,
    JSON.stringify(allHidden),
  );

  // Re-enable ONLY Regions checkbox -> verify Regions shows while Bookmarks stays hidden
  await api.ask(`document.getElementById('setting-paneBadge-regions')?.click()`);
  const onlyRegions = await until(
    "only regions badge re-enabled via Settings checkbox",
    async () => {
      const st = await api.ask(`({
        regions: getComputedStyle(document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')).display,
        bookmarks: getComputedStyle(document.querySelector('.panel-tab[data-panel="bookmarks"] .tab-badge')).display,
      })`);
      return st.regions === "flex" || st.regions === "inline-flex" ? st : null;
    },
    8000,
  );
  check(
    "Toggling individual Regions checkbox in Settings shows Regions badge while keeping Bookmarks hidden",
    (onlyRegions.regions === "flex" || onlyRegions.regions === "inline-flex") &&
      onlyRegions.bookmarks === "none",
    JSON.stringify(onlyRegions),
  );

  // Click Show All -> all restored, close Settings
  await api.ask(`document.getElementById('setting-pane-badges-show-all')?.click()`);
  await until(
    "all pane badges restored via Show All",
    async () => {
      const d = await api.ask(
        `getComputedStyle(document.querySelector('.panel-tab[data-panel="bookmarks"] .tab-badge')).display`,
      );
      return d === "flex" || d === "inline-flex";
    },
    8000,
  );
  await api.act("closeDialogs");
  await wait(200);

  // --- 4. Theme Editor: Badges & Status controls + live preview + auto-contrast ---
  console.log("\n=== 4. Theme Editor badge colors & Diagnostics/status colors ===");
  await api.act("toolbar", { command: "openThemes" });
  await until("theme dialog visible", () => api.ask(`!!document.getElementById('theme-card')`), 8000);

  const themeTabInfo = await api.ask(`(() => {
    const tabs = [...document.querySelectorAll('#theme-card .theme-tab')];
    const badgesTab = tabs[2];
    badgesTab?.click();
    const headings = [...document.querySelectorAll('#theme-card .theme-section-head')].map((el) => el.textContent.trim());
    const labels = [...document.querySelectorAll('#theme-card .theme-color-label')].map((el) => el.textContent.trim());
    const previewBadges = document.querySelectorAll('#theme-card .theme-preview-badge').length;
    const previewIcons = document.querySelectorAll('#theme-card .theme-preview-status-icon').length;
    return {
      tabLabels: tabs.map((t) => t.textContent.trim()),
      headings,
      labels,
      previewBadges,
      previewIcons,
    };
  })()`);
  check(
    "Theme Editor exposes 'Badges & Status' tab with 5 badge color rows, 4 status rows, and live preview strip",
    themeTabInfo.tabLabels.includes("Badges & Status") &&
      themeTabInfo.headings.length === 2 &&
      themeTabInfo.labels.length === 9 &&
      themeTabInfo.previewBadges === 5 &&
      themeTabInfo.previewIcons === 4,
    JSON.stringify(themeTabInfo),
  );

  // Edit Info & count badge -> bright mint #00ffaa (must auto-compute dark foreground #1b1b1f!)
  // and edit Error status -> #ff3388
  const liveThemeUpdate = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#theme-card .theme-color-row')];
    const setRow = (labelText, hex) => {
      const row = rows.find((r) => r.querySelector('.theme-color-label')?.textContent?.trim() === labelText);
      const input = row?.querySelector('.theme-hex-input');
      if (!input) return false;
      input.value = hex;
      input.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    };
    const setInfo = setRow('Info & count badge', '#00ffaa');
    const setErr = setRow('Error', '#ff3388');
    const regCs = getComputedStyle(document.querySelector('.panel-tab[data-panel="regions"] .tab-badge'));
    const rootStyle = document.documentElement.style;
    return {
      setInfo,
      setErr,
      regionsBg: regCs.backgroundColor,
      regionsFg: regCs.color,
      errorVar: rootStyle.getPropertyValue('--vscode-editorError-foreground').trim(),
      badgeInfoFgVar: rootStyle.getPropertyValue('--xl-badge-info-fg').trim(),
    };
  })()`);
  check(
    "Editing badgeInfo & error in Theme Editor updates live Regions badge (with WCAG auto-dark text) and error token",
    liveThemeUpdate.setInfo &&
      liveThemeUpdate.setErr &&
      liveThemeUpdate.regionsBg === "rgb(0, 255, 170)" &&
      liveThemeUpdate.regionsFg === "rgb(27, 27, 31)" &&
      liveThemeUpdate.badgeInfoFgVar === "#1b1b1f" &&
      liveThemeUpdate.errorVar === "#ff3388",
    JSON.stringify(liveThemeUpdate),
  );

  // Close Theme Editor without saving -> verify theme cleanly restores original colors
  await api.act("closeDialogs");
  await wait(250);
  const restoredBg = await api.ask(
    `getComputedStyle(document.querySelector('.panel-tab[data-panel="regions"] .tab-badge')).backgroundColor`,
  );
  check(
    "Closing Theme Editor without saving restores original Regions badge color",
    restoredBg === "rgb(0, 122, 204)",
    restoredBg,
  );

  // --- 5. Non-English localization (Japanese + Arabic RTL) ---
  console.log("\n=== 5. Non-English localization (ja & ar RTL) ===");
  await switchLanguage("ja", "ltr");
  const jaCheck = await api.ask(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel="regions"]');
    const rect = tab.getBoundingClientRect();
    tab.dispatchEvent(new MouseEvent('contextmenu', {
      bubbles: true, cancelable: true, clientX: rect.left + 8, clientY: rect.top + 8,
    }));
    const menuItems = [...document.querySelectorAll('.menu-dropdown .menu-item')].map((el) => el.textContent.trim());
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    return { menuItems };
  })()`);
  check(
    "Japanese pane tab context menu localizes 'Hide badge' (contains Japanese script, not English)",
    jaCheck.menuItems.some((m) => /[\u3040-\u30FF\u4E00-\u9FFF]/.test(m) && /バッジ/.test(m)) &&
      !jaCheck.menuItems.includes("Hide badge"),
    JSON.stringify(jaCheck.menuItems),
  );

  await api.act("toolbar", { command: "openSettings" });
  await until("ja settings visible", () => api.ask(`!!document.getElementById('settings-card')`), 8000);
  const jaSettings = await api.ask(`(() => {
    const tab = document.querySelector('#settings-card .settings-tab[data-settings-category="badges"]');
    tab?.click();
    return {
      tabText: tab?.textContent?.trim() ?? '',
      showAll: document.getElementById('setting-pane-badges-show-all')?.textContent?.trim() ?? '',
      hideAll: document.getElementById('setting-pane-badges-hide-all')?.textContent?.trim() ?? '',
      paneRowLabel: document.querySelector('#setting-pane-badges-row .settings-label')?.textContent?.trim() ?? '',
    };
  })()`);
  check(
    "Japanese Settings 'Badges' tab and per-pane controls are localized",
    /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaSettings.tabText) &&
      /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaSettings.showAll) &&
      /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaSettings.hideAll) &&
      /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaSettings.paneRowLabel),
    JSON.stringify(jaSettings),
  );
  await api.act("closeDialogs");
  await wait(150);

  await api.act("toolbar", { command: "openThemes" });
  await until("ja themes visible", () => api.ask(`!!document.getElementById('theme-card')`), 8000);
  const jaThemes = await api.ask(`(() => {
    const tab = document.querySelectorAll('#theme-card .theme-tab')[2];
    tab?.click();
    const headings = [...document.querySelectorAll('#theme-card .theme-section-head')].map((el) => el.textContent.trim());
    const labels = [...document.querySelectorAll('#theme-card .theme-color-label')].map((el) => el.textContent.trim());
    return { tabText: tab?.textContent?.trim() ?? '', headings, labels };
  })()`);
  check(
    "Japanese Theme Editor 'Badges & Status' tab and all 9 color labels are localized",
    /[\u3040-\u30FF\u4E00-\u9FFF]/.test(jaThemes.tabText) &&
      jaThemes.headings.every((h) => /[\u3040-\u30FF\u4E00-\u9FFF]/.test(h)) &&
      jaThemes.labels.length === 9 &&
      jaThemes.labels.every((l) => /[\u3040-\u30FF\u4E00-\u9FFF]/.test(l)),
    JSON.stringify(jaThemes),
  );
  await api.act("closeDialogs");
  await wait(150);

  // Arabic RTL check
  await switchLanguage("ar", "rtl");
  await api.act("toolbar", { command: "openSettings" });
  await until("ar settings visible", () => api.ask(`!!document.getElementById('settings-card')`), 8000);
  const arSettings = await api.ask(`(() => {
    const tab = document.querySelector('#settings-card .settings-tab[data-settings-category="badges"]');
    tab?.click();
    return {
      dir: document.documentElement.dir,
      tabText: tab?.textContent?.trim() ?? '',
      paneRowLabel: document.querySelector('#setting-pane-badges-row .settings-label')?.textContent?.trim() ?? '',
    };
  })()`);
  check(
    "Arabic RTL Settings 'Badges' tab renders in RTL with Arabic copy",
    arSettings.dir === "rtl" &&
      /[\u0600-\u06FF]/.test(arSettings.tabText) &&
      /[\u0600-\u06FF]/.test(arSettings.paneRowLabel),
    JSON.stringify(arSettings),
  );
  await api.act("closeDialogs");
  await wait(150);
} finally {
  await api.act("closeDialogs").catch(() => {});
  await api.act("bookmark", { which: "clear" }).catch(() => {});
  await api.command("clearAllBreakpoints").catch(() => {});
  for (const modName of ALL_DISPOSABLE) {
    await api
      .pane("close", { module: modName, project: project.projectId, answer: "discard" })
      .catch(() => {});
    await api.component("remove", { name: modName, project: project.projectId }).catch(() => {});
  }
  await api
    .settings({
      language: originalLanguage,
      theme: originalTheme,
      hiddenPaneBadges: originalHiddenPaneBadges.join(","),
      explorerHideProblemBadges: originalHideExplorer,
      editorHideTabProblemBadges: originalHideTabs,
    })
    .catch(() => {});
  socket.close();
}

done();
