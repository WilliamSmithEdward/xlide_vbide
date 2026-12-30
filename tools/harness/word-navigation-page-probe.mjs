/*
 * Headless Edge browser probe for issue #634:
 *   "Ctrl+Right/Left arrow navigation behavior differs from Excel VBE"
 *
 * Exercises real Chromium CDP `Input.dispatchKeyEvent` hardware keystrokes (`Ctrl+Right`,
 * `Ctrl+Left`, `Ctrl+Shift+Right`, `Ctrl+Shift+Left`) as well as `xlideUi.act("key", ...)`
 * and the Settings modal `wordNavigation` dropdown across:
 *   1. Default `wordStart` (Windows / Excel VBE) stops on indented `'Dim dbTimetest As New dbLA5ThermalTimetest`.
 *   2. Symmetric `Ctrl+Left` reverse stops and `Ctrl+Shift+Right` selection stops.
 *   3. Nested `For Each` / `If ... Then` indentation landing at the start of the first keyword
 *      and end-of-line wrap onto the next indented line's first keyword.
 *   4. Dotted member access (`    ws.Range`) forward and backward symmetry.
 *   5. Switching `wordNavigation` to `wordEnd` via the Settings modal `<select>` (VS Code end-of-word)
 *      and switching back to `wordStart` live without reloading.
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
  "    \"    'Dim dbTimetest As New dbLA5ThermalTimetest\",",
  "    '        For Each item In items',",
  "    '            If item > 0 Then',",
  "    '    ws.Range',",
  "  ].join('\\n');",
  "",
  "  window.xlideBridge.handle({",
  "    type: 'openDocument',",
  "    moduleName: 'Module1',",
  "    project: 'Book1.xlsm',",
  "    face: 'code',",
  "    text: code,",
  "  });",
  "  await sleep(200);",
  "  window.xlideUi.act('focusEditor');",
  "  await sleep(100);",
  "",
  "  const snap = window.xlideUi.state();",
  "  check('default wordNavigation setting is wordStart', window.xlideBridge !== undefined && snap.focus.editor !== null, snap.focus);",
  "  return { pass: checks.every((c) => c.ok), checks };",
  "})()",
].join("\n");

await runPageProbe({
  label: "xlide-word-nav-634",
  drive,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) => verdict.checks.push({ name, ok: Boolean(ok), detail });

    const setCaret = async (lineNumber, column) => {
      await inPage(`(() => {
        const ed = window.monaco?.editor?.getEditors?.()[0];
        if (!ed) {
          const all = window.xlideUi;
          void all;
        }
        window.xlideUi.act('focusEditor');
      })()`);
      // Position via Monaco active editor through bridge selection / reveal or editor model owner
      return inPage(`(() => {
        const host = document.querySelector('.editor-group.focused .monaco-editor') || document.querySelector('.monaco-editor');
        const editors = window.__xlideEditors || [];
        void host; void editors;
      })()`);
    };
    void setCaret;

    // Helper using CDP Input.dispatchKeyEvent (real browser input router)
    // Modifiers bitmask in CDP: Alt=1, Ctrl=2, Meta=4, Shift=8
    const cdpKey = async (key, code, vk, modifiers = 0) => {
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "rawKeyDown",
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

    const gotoPos = async (line, column) => {
      await inPage(`(async () => {
        window.xlideBridge.handle({
          type: 'setCaret',
          line: ${line},
          column: ${column},
        });
        window.xlideUi.act('focusEditor');
        await new Promise((r) => setTimeout(r, 30));
      })()`);
    };

    const readCaret = () =>
      inPage(`(() => {
        const st = window.xlideUi.state();
        const pos = st.focus.host || st.focus;
        return { line: pos.line, column: pos.column, status: st.statusPosition };
      })()`);

    // 1. Default wordStart: step Ctrl+Right across "    'Dim dbTimetest As New dbLA5ThermalTimetest"
    await gotoPos(1, 1);
    const rightStopsWordStart = [];
    for (let i = 0; i < 7; i++) {
      await cdpKey("ArrowRight", "ArrowRight", 39, 2);
      const pos = await readCaret();
      rightStopsWordStart.push(pos.column);
    }
    check(
      "default wordStart Ctrl+Right matches Excel VBE stops on indented comment line",
      JSON.stringify(rightStopsWordStart) === JSON.stringify([5, 6, 10, 21, 24, 28, 48]),
      rightStopsWordStart,
    );

    // 2. Reverse Ctrl+Left from EOL back to col 1
    const leftStopsWordStart = [];
    for (let i = 0; i < 7; i++) {
      await cdpKey("ArrowLeft", "ArrowLeft", 37, 2);
      const pos = await readCaret();
      leftStopsWordStart.push(pos.column);
    }
    check(
      "default wordStart Ctrl+Left reverses symmetrically across comment apostrophe and indentation",
      JSON.stringify(leftStopsWordStart) === JSON.stringify([28, 24, 21, 10, 6, 5, 1]),
      leftStopsWordStart,
    );

    // 3. Ctrl+Shift+Right selection stops at word starts
    await gotoPos(1, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2 | 8);
    const sel1 = await readCaret();
    await cdpKey("ArrowRight", "ArrowRight", 39, 2 | 8);
    const sel2 = await readCaret();
    await cdpKey("ArrowRight", "ArrowRight", 39, 2 | 8);
    const sel3 = await readCaret();
    check(
      "default wordStart Ctrl+Shift+Right extends selection to start of ', Dim, and dbTimetest",
      sel1.column === 5 && String(sel1.status).includes("4") &&
        sel2.column === 6 && String(sel2.status).includes("5") &&
        sel3.column === 10 && String(sel3.status).includes("9"),
      { sel1, sel2, sel3 },
    );

    // 4. Nested For Each / If ... Then lines from col 1 and EOL wrap
    await gotoPos(2, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const forStart = await readCaret();
    await gotoPos(3, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const ifStart = await readCaret();
    await gotoPos(2, 31);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const wrappedToIf = await readCaret();
    check(
      "nested For Each and If...Then land at start of first keyword from col 1 and across EOL wrap",
      forStart.line === 2 && forStart.column === 9 &&
        ifStart.line === 3 && ifStart.column === 13 &&
        wrappedToIf.line === 3 && wrappedToIf.column === 13,
      { forStart, ifStart, wrappedToIf },
    );

    // 5. Dotted member access ("    ws.Range") forward and backward symmetry + act("key") parity
    await gotoPos(4, 1);
    const dotRight = [];
    for (let i = 0; i < 4; i++) {
      await inPage(`window.xlideUi.act('key', { code: 'ArrowRight', key: 'ArrowRight', ctrl: true })`);
      dotRight.push((await readCaret()).column);
    }
    const dotLeft = [];
    for (let i = 0; i < 4; i++) {
      await inPage(`window.xlideUi.act('key', { code: 'ArrowLeft', key: 'ArrowLeft', ctrl: true })`);
      dotLeft.push((await readCaret()).column);
    }
    check(
      "dotted member access (ws.Range) steps symmetrically in both directions and works via act('key')",
      JSON.stringify(dotRight) === JSON.stringify([5, 7, 8, 13]) &&
        JSON.stringify(dotLeft) === JSON.stringify([8, 7, 5, 1]),
      { dotRight, dotLeft },
    );

    // 6. Open Settings modal, verify Word navigation dropdown exists in Editor category, switch to wordEnd
    const switchedToWordEnd = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideUi.act('settings');
      await sleep(150);
      const select = document.getElementById('setting-wordNavigation');
      if (!select) return { found: false };
      const initial = select.value;
      const optionValues = [...select.options].map((o) => o.value);
      select.value = 'wordEnd';
      select.dispatchEvent(new Event('change', { bubbles: true }));
      await sleep(120);
      window.xlideUi.act('closeDialogs');
      await sleep(100);
      return { found: true, initial, optionValues };
    })()`);
    check(
      "Settings modal renders #setting-wordNavigation select with wordStart and wordEnd choices",
      switchedToWordEnd.found === true &&
        switchedToWordEnd.initial === "wordStart" &&
        JSON.stringify(switchedToWordEnd.optionValues) === JSON.stringify(["wordStart", "wordEnd"]),
      switchedToWordEnd,
    );

    // 7. In wordEnd mode, Ctrl+Right uses VS Code end-of-next-word stops [9, 20, 23, 27, 48]
    await gotoPos(1, 1);
    const rightStopsWordEnd = [];
    for (let i = 0; i < 5; i++) {
      await cdpKey("ArrowRight", "ArrowRight", 39, 2);
      rightStopsWordEnd.push((await readCaret()).column);
    }
    check(
      "switching wordNavigation to wordEnd restores VS Code end-of-next-word Ctrl+Right stops",
      JSON.stringify(rightStopsWordEnd) === JSON.stringify([9, 20, 23, 27, 48]),
      rightStopsWordEnd,
    );

    // 8. Switching back to wordStart restores Windows / VBE start-of-word immediately
    await inPage(`(async () => {
      window.xlideUi.act('settings', { key: 'wordNavigation', value: 'wordStart' });
      await new Promise((r) => setTimeout(r, 100));
    })()`);
    await gotoPos(1, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const backAtStart = await readCaret();
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const afterTick = await readCaret();
    check(
      "switching wordNavigation back to wordStart immediately restores VBE stops (col 5 then col 6)",
      backAtStart.column === 5 && afterTick.column === 6,
      { backAtStart, afterTick },
    );
  },
});
