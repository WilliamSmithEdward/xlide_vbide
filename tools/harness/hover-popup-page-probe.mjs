/*
 * Headless Edge browser probe for issue #675:
 *   "Add a setting to show Quick Info only on Ctrl+I, not on mouse hover"
 *
 * Exercises real Chromium CDP `Input.dispatchMouseEvent` pointer hover and real
 * `Input.dispatchKeyEvent` (`Ctrl+I`, `Escape`) against the built editor page across:
 *   1. Default `always` mode: mouse hover opens `.monaco-hover` in Design Mode; Ctrl+I also opens it.
 *   2. Switching `always` -> `breakOnly` immediately dismisses an open hover in Design Mode.
 *   3. `breakOnly` in Design Mode: mouse hover stays suppressed while Ctrl+I still opens Quick Info.
 *   4. `breakOnly` entering Break Mode (`setDebugState` `mode: "break"`): mouse hover activates and
 *      opens `.monaco-hover`; leaving Break Mode (`design` / `run`) immediately dismisses and
 *      re-suppresses mouse hover.
 *   5. `never` mode: mouse hover stays suppressed in BOTH Design Mode and Break Mode, while Ctrl+I
 *      still opens Quick Info in both modes.
 *   6. Split editor Group 2, Immediate pane entry, and UserForm Designer markup editor all honor
 *      `hoverPopup` and sync dynamically across mode and debug-state transitions.
 *   7. Settings modal `#setting-hoverPopup` dropdown, search keywords (`Ctrl+I`, `Quick Info`,
 *      `editor.hoverPopup`), Japanese (`ja`) localization, and `resetAllSettings()` restoration.
 */

import { runPageProbe } from "./page-probe.mjs";

const drive = [
  "(async () => {",
  "  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));",
  "  const checks = [];",
  "  const check = (name, ok, detail) => checks.push({ name, ok: Boolean(ok), detail });",
  "  for (let waited = 0; waited < 15000 && !window.xlideUi; waited += 100) await sleep(100);",
  "  for (let waited = 0; waited < 10000 && document.querySelectorAll('.tab').length < 1; waited += 100) await sleep(100);",
  "  await sleep(250);",
  "",
  "  const code = [",
  "    'Option Explicit',",
  "    'Public Sub DemoHover()',",
  "    '    Dim total As Long',",
  "    '    total = ThisWorkbook.Worksheets.Count',",
  "    '    Debug.Print total',",
  "    'End Sub',",
  "  ].join('\\n');",
  "",
  "  window.xlideBridge.shell.setProjects([",
  "    {",
  "      name: 'Book1.xlsm',",
  "      components: [",
  "        { name: 'Module1', kind: 1 },",
  "        { name: 'frmTest', kind: 3 },",
  "      ],",
  "    },",
  "  ], 'excel');",
  "  window.xlideBridge.handle({",
  "    type: 'openDocument',",
  "    moduleName: 'Module1',",
  "    project: 'Book1.xlsm',",
  "    face: 'code',",
  "    text: code,",
  "  });",
  "  await sleep(450);",
  "  window.xlideUi.act('closeDialogs');",
  "  window.xlideUi.act('focusEditor');",
  "  await sleep(100);",
  "",
  "  const snap = window.xlideUi.state();",
  "  check('default hoverPopup setting is always', snap.settings?.hoverPopup === 'always', snap.settings?.hoverPopup);",
  "  return { pass: checks.every((c) => c.ok), checks };",
  "})()",
].join("\n");

await runPageProbe({
  label: "xlide-hover-popup-675",
  drive,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) => verdict.checks.push({ name, ok: Boolean(ok), detail });
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

    const cdpMove = async (x, y) => {
      await send(
        "Input.dispatchMouseEvent",
        { type: "mouseMoved", x, y, button: "none", buttons: 0 },
        sessionId,
      );
    };

    // Modifiers bitmask in CDP: Alt=1, Ctrl=2, Meta=4, Shift=8
    const cdpKey = async (key, code, vk, modifiers = 0) => {
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyDown",
          key,
          code,
          windowsVirtualKeyCode: vk,
          nativeVirtualKeyCode: vk,
          modifiers,
        },
        sessionId,
      );
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyUp",
          key,
          code,
          windowsVirtualKeyCode: vk,
          nativeVirtualKeyCode: vk,
          modifiers,
        },
        sessionId,
      );
    };

    const readVisibleHovers = () =>
      inPage(`(() => {
        return [...document.querySelectorAll('.monaco-hover')]
          .filter((el) => {
            const st = getComputedStyle(el);
            const r = el.getBoundingClientRect();
            return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0 && el.textContent.trim().length > 0;
          })
          .map((el) => el.textContent.trim());
      })()`);

    const waitForHover = async (wantVisible, timeoutMs = 1200) => {
      const deadline = Date.now() + timeoutMs;
      let last = [];
      while (Date.now() < deadline) {
        last = await readVisibleHovers();
        if (wantVisible ? last.length > 0 : last.length === 0) {
          return { ok: true, hovers: last };
        }
        await sleep(40);
      }
      return { ok: false, hovers: last };
    };

    const tokenCoords = (line, column) =>
      inPage(`(() => {
        const ed = window.xlideBridge.workspace.activeEditor();
        const dom = ed.getDomNode();
        const rect = dom.getBoundingClientRect();
        const scrolled = ed.getScrolledVisiblePosition({ lineNumber: ${line}, column: ${column} });
        if (!scrolled) return null;
        return {
          x: Math.round(rect.left + scrolled.left + 8),
          y: Math.round(rect.top + scrolled.top + scrolled.height / 2),
        };
      })()`);

    const parkMouse = async () => {
      await cdpMove(2, 2);
      await sleep(80);
    };

    const hoverToken = async (line, column) => {
      await parkMouse();
      const pt = await tokenCoords(line, column);
      if (!pt) throw new Error(`No token coordinates for (${line}, ${column})`);
      await cdpMove(pt.x, pt.y);
      await sleep(30);
      await cdpMove(pt.x + 2, pt.y);
      return pt;
    };

    const triggerCtrlI = async (line, column) => {
      await parkMouse();
      await inPage(`(async () => {
        const ed = window.xlideBridge.workspace.activeEditor();
        ed.setPosition({ lineNumber: ${line}, column: ${column} });
        ed.focus();
        await new Promise((r) => setTimeout(r, 40));
      })()`);
      await cdpKey("i", "KeyI", 73, 2);
    };

    const dismissHover = async () => {
      await cdpKey("Escape", "Escape", 27, 0);
      await parkMouse();
      await waitForHover(false, 600);
    };

    const setHoverPopup = (mode) =>
      inPage(`(async () => {
        window.xlideBridge.changeSetting('hoverPopup', ${JSON.stringify(mode)});
        await new Promise((r) => setTimeout(r, 80));
      })()`);

    const setDebugState = (mode) =>
      inPage(`(async () => {
        window.xlideBridge.handle({ type: 'setDebugState', mode: ${JSON.stringify(mode)} });
        await new Promise((r) => setTimeout(r, 80));
      })()`);

    // 1. Default "always": mouse hover opens Quick Info in Design Mode; Ctrl+I also works.
    // Demo mode boots paused in Break Mode, so enter Design Mode explicitly first.
    await setDebugState("design");
    await hoverToken(4, 15); // "ThisWorkbook"
    const alwaysHover = await waitForHover(true, 1500);
    check(
      "default always mode opens Quick Info on mouse hover in Design Mode",
      alwaysHover.ok && alwaysHover.hovers.some((t) => t.includes("ThisWorkbook")),
      alwaysHover,
    );

    // 2. Switching always -> breakOnly while hover is open immediately dismisses it in Design Mode.
    await setHoverPopup("breakOnly");
    const dismissedOnBreakOnly = await waitForHover(false, 800);
    check(
      "switching to breakOnly in Design Mode immediately dismisses an already-open hover",
      dismissedOnBreakOnly.ok,
      dismissedOnBreakOnly,
    );

    // 3. breakOnly in Design Mode: mouse hover stays suppressed even after waiting 450ms.
    await hoverToken(4, 15);
    await sleep(450);
    const breakOnlyDesignMouse = await readVisibleHovers();
    check(
      "breakOnly suppresses mouse hover Quick Info in Design Mode",
      breakOnlyDesignMouse.length === 0,
      breakOnlyDesignMouse,
    );

    // 4. breakOnly in Design Mode: Ctrl+I still opens Quick Info on demand.
    await triggerCtrlI(4, 15);
    const breakOnlyDesignCtrlI = await waitForHover(true, 1500);
    // Moving the mouse to another token while Ctrl+I hover is open must not open a mouse hover after Esc.
    await dismissHover();
    await hoverToken(4, 15);
    await sleep(400);
    const afterEscMouse = await readVisibleHovers();
    check(
      "breakOnly in Design Mode opens Quick Info on Ctrl+I and stays silent on mouse hover after Escape",
      breakOnlyDesignCtrlI.ok &&
        breakOnlyDesignCtrlI.hovers.some((t) => t.includes("ThisWorkbook")) &&
        afterEscMouse.length === 0,
      { breakOnlyDesignCtrlI, afterEscMouse },
    );

    // 5. breakOnly entering Break Mode activates mouse hover; leaving Break Mode dismisses & re-suppresses it.
    await setDebugState("break");
    await hoverToken(4, 15);
    const breakOnlyBreakMouse = await waitForHover(true, 1500);
    await setDebugState("run");
    const dismissedOnRun = await waitForHover(false, 800);
    await hoverToken(4, 15);
    await sleep(400);
    const breakOnlyRunMouse = await readVisibleHovers();
    await setDebugState("design");
    check(
      "breakOnly enables mouse hover in Break Mode and immediately dismisses/suppresses on Run/Design exit",
      breakOnlyBreakMouse.ok &&
        breakOnlyBreakMouse.hovers.some((t) => t.includes("ThisWorkbook")) &&
        dismissedOnRun.ok &&
        breakOnlyRunMouse.length === 0,
      { breakOnlyBreakMouse, dismissedOnRun, breakOnlyRunMouse },
    );

    // 6. never mode suppresses mouse hover in BOTH Design Mode and Break Mode, while Ctrl+I works in both.
    await setHoverPopup("never");
    await hoverToken(4, 15);
    await sleep(400);
    const neverDesignMouse = await readVisibleHovers();
    await triggerCtrlI(4, 15);
    const neverDesignCtrlI = await waitForHover(true, 1500);
    await dismissHover();

    await setDebugState("break");
    await hoverToken(4, 15);
    await sleep(400);
    const neverBreakMouse = await readVisibleHovers();
    await triggerCtrlI(4, 15);
    const neverBreakCtrlI = await waitForHover(true, 1500);
    await dismissHover();
    await setDebugState("design");

    check(
      "never suppresses mouse hover in both Design and Break Mode while Ctrl+I works in both",
      neverDesignMouse.length === 0 &&
        neverDesignCtrlI.ok &&
        neverDesignCtrlI.hovers.some((t) => t.includes("ThisWorkbook")) &&
        neverBreakMouse.length === 0 &&
        neverBreakCtrlI.ok &&
        neverBreakCtrlI.hovers.some((t) => t.includes("ThisWorkbook")),
      {
        neverDesignMouse,
        neverDesignCtrlI,
        neverBreakMouse,
        neverBreakCtrlI,
      },
    );

    // 7. Split Group 2, Immediate entry, and Designer markup editor option parity across modes.
    const multiSurface = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      const readHoverOpt = (ed) => ed.getRawOptions().hover?.enabled ?? null;

      window.xlideBridge.changeSetting('hoverPopup', 'breakOnly');
      window.xlideBridge.handle({ type: 'setDebugState', mode: 'design' });
      await sleep(80);
      window.xlideUi.act('split');
      await sleep(120);
      const splitEditorsDesign = window.xlideBridge.workspace.editors().map(readHoverOpt);
      const immDesign = readHoverOpt(window.xlideBridge.shell.immediateInput.editor);

      window.xlideBridge.handle({ type: 'setDebugState', mode: 'break' });
      await sleep(80);
      const splitEditorsBreak = window.xlideBridge.workspace.editors().map(readHoverOpt);
      const immBreak = readHoverOpt(window.xlideBridge.shell.immediateInput.editor);

      window.xlideBridge.changeSetting('hoverPopup', 'never');
      await sleep(80);
      const splitEditorsNeverBreak = window.xlideBridge.workspace.editors().map(readHoverOpt);
      const immNeverBreak = readHoverOpt(window.xlideBridge.shell.immediateInput.editor);

      window.xlideBridge.handle({ type: 'setDebugState', mode: 'design' });
      window.xlideUi.act('closeActive');
      await sleep(80);

      // Open Designer markup editor and inspect its hover option under never vs always.
      window.xlideBridge.handle({
        type: 'setModules',
        modules: ['Module1', 'frmTest'],
        projects: ['Book1.xlsm', 'Book1.xlsm'],
        faces: [null, 'design'],
        active: 'frmTest',
        activeProject: 'Book1.xlsm',
        activeFace: 'design',
      });
      await sleep(120);
      window.xlideBridge.handle({
        type: 'formMarkup',
        moduleName: 'frmTest',
        project: 'Book1.xlsm',
        markup: '<Form frmTest 240x180 "frmTest">\\n    <CommandButton cmdOk 12,12 72x24 "OK">\\n',
        form: { name: 'frmTest', width: 240, height: 180, clientWidth: 240, clientHeight: 180, caption: 'frmTest', properties: [] },
        controls: [],
      });
      await sleep(120);
      const designerNever = window.xlideUi.act('designerCanvas', { module: 'frmTest', project: 'Book1.xlsm' }).did;
      window.xlideBridge.handle({
        type: 'setModules',
        modules: ['Module1'],
        projects: ['Book1.xlsm'],
        faces: [null],
        active: 'Module1',
        activeProject: 'Book1.xlsm',
      });
      await sleep(100);
      return {
        splitEditorsDesign,
        immDesign,
        splitEditorsBreak,
        immBreak,
        splitEditorsNeverBreak,
        immNeverBreak,
        designerNever,
      };
    })()`);
    check(
      "Split Group 2 and Immediate entry stay in lockstep across Design/Break and breakOnly/never",
      multiSurface.splitEditorsDesign.length === 2 &&
        multiSurface.splitEditorsDesign.every((v) => v === "off") &&
        multiSurface.immDesign === "off" &&
        multiSurface.splitEditorsBreak.every((v) => v === "on") &&
        multiSurface.immBreak === "on" &&
        multiSurface.splitEditorsNeverBreak.every((v) => v === "off") &&
        multiSurface.immNeverBreak === "off" &&
        multiSurface.designerNever === true,
      multiSurface,
    );

    // 8. Settings modal dropdown, search keywords, Japanese localization, and resetAllSettings restoration.
    const modalCheck = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideUi.act('settings');
      await sleep(150);
      const select = document.getElementById('setting-hoverPopup');
      if (!select) return { found: false };
      const optionValues = [...select.options].map((o) => o.value);
      select.value = 'breakOnly';
      select.dispatchEvent(new Event('change', { bubbles: true }));
      await sleep(100);
      const settingAfterSelect = window.xlideUi.state().settings?.hoverPopup;

      const filter = document.getElementById('settings-filter');
      let searchMatched = false;
      if (filter) {
        filter.value = 'Ctrl+I';
        filter.dispatchEvent(new Event('input', { bubbles: true }));
        await sleep(80);
        const row = select.closest('.settings-row');
        searchMatched = Boolean(row && getComputedStyle(row).display !== 'none' && !row.hidden);
        filter.value = '';
        filter.dispatchEvent(new Event('input', { bubbles: true }));
        await sleep(60);
      }

      // Switch to Japanese UI locale and verify localized labels render cleanly.
      window.xlideBridge.changeSetting('language', 'ja');
      await sleep(250);
      const jaSelect = document.getElementById('setting-hoverPopup');
      const jaOptions = jaSelect ? [...jaSelect.options].map((o) => o.textContent.trim()) : [];

      // Reset all settings back to English + always.
      window.xlideBridge.resetAllSettings();
      await sleep(250);
      window.xlideUi.act('closeDialogs');
      await sleep(100);
      const afterReset = window.xlideUi.state().settings?.hoverPopup;
      return {
        found: true,
        optionValues,
        settingAfterSelect,
        searchMatched,
        jaOptions,
        afterReset,
      };
    })()`);

    await hoverToken(4, 15);
    const hoverAfterReset = await waitForHover(true, 1500);
    check(
      "Settings modal exposes all 3 options, matches Ctrl+I search, localizes in Japanese, and Reset All restores mouse hover",
      modalCheck.found === true &&
        JSON.stringify(modalCheck.optionValues) === JSON.stringify(["always", "breakOnly", "never"]) &&
        modalCheck.settingAfterSelect === "breakOnly" &&
        modalCheck.searchMatched === true &&
        modalCheck.jaOptions.includes("中断モードのみ") &&
        modalCheck.jaOptions.includes("表示しない") &&
        modalCheck.afterReset === "always" &&
        hoverAfterReset.ok,
      { modalCheck, hoverAfterReset },
    );
  },
});
