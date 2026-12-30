/*
 * Headless Edge browser probe for issue #634:
 *   "Ctrl+Right/Left arrow navigation behavior differs from Excel VBE"
 *
 * Exercises real Chromium CDP `Input.dispatchKeyEvent` hardware keystrokes (`Ctrl+Right`,
 * `Ctrl+Left`, `Ctrl+Shift+Right`, `Ctrl+Shift+Left`) as well as `xlideUi.act("key", ...)`
 * and the Settings modal `wordNavigation` dropdown across:
 *   1. Default `wordStart` (Windows / Excel VBE) stops on indented `'Dim dbTimetest As New dbLA5ThermalTimetest`.
 *   2. Symmetric `Ctrl+Left` reverse stops and reversible `Ctrl+Shift+Right` / `Ctrl+Shift+Left` selections.
 *   3. Nested `For Each` / `If ... Then` indentation landing at the start of the first keyword
 *      and end-of-line wrap onto the next indented line's first keyword.
 *   4. Dotted member access (`    ws.Range("A1").Value`), compound operators (`:=`), XML doc comments
 *      (`'''`), Polish / accented Unicode identifiers (`'Zadeklaruj zmienną`, `ObliczWartość`), and
 *      indented whitespace-only blank lines.
 *   5. Multi-cursor (`insertCursorBelow`) simultaneous `Ctrl+Right` landing before the first token on
 *      3 differently indented lines (4, 8, and 12 spaces).
 *   6. Secondary Monaco surfaces: Split editor group 2, Immediate pane entry (`#immediate-input`),
 *      and UserForm Designer markup editor (`[Design]`).
 *   7. Custom keybinding precedence (`editorKeybindings`), Vim mode (`vimMode: true`) coexistence,
 *      Settings modal `<select>`, and `resetAllSettings` restoration.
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
  "    '    ws.Range(\"A1\").Value',",
  "    \"    'Zadeklaruj zmienną licznikWierszy As Long\",",
  "    '        ObliczWartość = licznikWierszy + 1',",
  "    \"    ''' Podsumowanie\",",
  "    '    Call Ustaw(wartość:=42)',",
  "    '        ',",
  "    '    End Sub',",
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
  "  check('default wordNavigation setting is wordStart', snap.settings?.wordNavigation === 'wordStart', snap.settings?.wordNavigation);",
  "  return { pass: checks.every((c) => c.ok), checks };",
  "})()",
].join("\n");

await runPageProbe({
  label: "xlide-word-nav-634",
  drive,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) => verdict.checks.push({ name, ok: Boolean(ok), detail });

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
      rightStopsWordStart.push((await readCaret()).column);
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
      leftStopsWordStart.push((await readCaret()).column);
    }
    check(
      "default wordStart Ctrl+Left reverses symmetrically across comment apostrophe and indentation",
      JSON.stringify(leftStopsWordStart) === JSON.stringify([28, 24, 21, 10, 6, 5, 1]),
      leftStopsWordStart,
    );

    // 3. Reversible Ctrl+Shift+Right and Ctrl+Shift+Left across dotted expression "    ws.Range(\"A1\").Value"
    await gotoPos(4, 1);
    const selForward = [];
    for (let i = 0; i < 4; i++) {
      await cdpKey("ArrowRight", "ArrowRight", 39, 2 | 8);
      const c = await readCaret();
      selForward.push({ col: c.column, status: c.status });
    }
    const selBackward = [];
    for (let i = 0; i < 4; i++) {
      await cdpKey("ArrowLeft", "ArrowLeft", 37, 2 | 8);
      const c = await readCaret();
      selBackward.push({ col: c.column, status: c.status });
    }
    check(
      "Ctrl+Shift+Right and Ctrl+Shift+Left expand and shrink selection symmetrically across ws.Range(",
      JSON.stringify(selForward.map((s) => s.col)) === JSON.stringify([5, 7, 8, 13]) &&
        String(selForward[2].status).includes("7") &&
        JSON.stringify(selBackward.map((s) => s.col)) === JSON.stringify([8, 7, 5, 1]) &&
        !String(selBackward[3].status).includes("selected"),
      { selForward, selBackward },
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

    // 5. Polish / accented Unicode identifiers, XML doc ''' comments, := named arg, and whitespace-only line
    await gotoPos(5, 1);
    const polishStops = [];
    for (let i = 0; i < 4; i++) {
      await cdpKey("ArrowRight", "ArrowRight", 39, 2);
      polishStops.push((await readCaret()).column);
    }
    await gotoPos(6, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const obliczStart = (await readCaret()).column;
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const afterOblicz = (await readCaret()).column;
    await gotoPos(7, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const xmlTicks = (await readCaret()).column;
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const xmlWord = (await readCaret()).column;
    await gotoPos(8, 16); // start of "wartość:=42)" (line length 27, maxColumn 28)
    const namedArgStops = [];
    for (let i = 0; i < 4; i++) {
      await cdpKey("ArrowRight", "ArrowRight", 39, 2);
      namedArgStops.push((await readCaret()).column);
    }
    await gotoPos(8, 28); // EOL of line 8 before whitespace-only line 9 ("        ", maxCol 9)
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const blankLineStop = await readCaret();
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const afterBlankStop = await readCaret();
    check(
      "Unicode/Polish identifiers, ''' doc comments, := named args, and whitespace-only lines navigate cleanly without splitting diacritics",
      JSON.stringify(polishStops) === JSON.stringify([5, 6, 17, 25]) &&
        obliczStart === 9 && afterOblicz === 23 &&
        xmlTicks === 5 && xmlWord === 9 &&
        JSON.stringify(namedArgStops) === JSON.stringify([23, 25, 27, 28]) &&
        blankLineStop.line === 9 && blankLineStop.column === 9 &&
        afterBlankStop.line === 10 && afterBlankStop.column === 5,
      { polishStops, obliczStart, afterOblicz, xmlTicks, xmlWord, namedArgStops, blankLineStop, afterBlankStop },
    );

    // 6. Multi-cursor: 3 cursors at col 1 on lines 1, 2, 3 (indented 4, 8, 12 spaces) -> 1 Ctrl+Right
    await inPage(`(() => {
      const ed = window.xlideBridge.workspace.activeEditor();
      ed.setSelections([
        { selectionStartLineNumber: 1, selectionStartColumn: 1, positionLineNumber: 1, positionColumn: 1 },
        { selectionStartLineNumber: 2, selectionStartColumn: 1, positionLineNumber: 2, positionColumn: 1 },
        { selectionStartLineNumber: 3, selectionStartColumn: 1, positionLineNumber: 3, positionColumn: 1 },
      ]);
      ed.focus();
    })()`);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2); // Ctrl+Right moves all 3 cursors to (1,5), (2,9), (3,13)
    const multiPositions = await inPage(`(() => {
      const ed = window.xlideBridge.workspace.activeEditor();
      const sels = (ed.getSelections() || []).map((s) => [s.positionLineNumber, s.positionColumn]);
      ed.setPosition({ lineNumber: 1, column: 1 });
      return sels;
    })()`);
    check(
      "multi-cursor Ctrl+Right moves all 3 cursors across 4/8/12-space indentation onto each line's first token",
      JSON.stringify(multiPositions) === JSON.stringify([[1, 5], [2, 9], [3, 13]]),
      multiPositions,
    );

    // 7. Split editor group 2, Immediate entry, and Designer markup editor
    await inPage(`(async () => {
      window.xlideUi.act('split');
      await new Promise((r) => setTimeout(r, 120));
    })()`);
    await gotoPos(1, 1);
    await inPage(`window.xlideUi.act('key', { target: 'editor', code: 'ArrowRight', key: 'ArrowRight', ctrl: true })`);
    const splitCol1 = (await readCaret()).column;
    await inPage(`window.xlideUi.act('key', { target: 'editor', code: 'ArrowRight', key: 'ArrowRight', ctrl: true })`);
    const splitCol2 = (await readCaret()).column;
    await inPage(`window.xlideUi.act('closeActive')`);

    // Immediate pane entry (#immediate-input Monaco instance)
    await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideBridge.shell.showImmediate();
      const immEd = window.xlideBridge.shell.immediateInput.editor;
      immEd.setValue("    'test word");
      immEd.setPosition({ lineNumber: 1, column: 1 });
      immEd.focus();
      await sleep(60);
    })()`);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const immCol1 = await inPage(`window.xlideBridge.shell.immediateInput.editor.getPosition()?.column ?? 0`);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const immCol2 = await inPage(`window.xlideBridge.shell.immediateInput.editor.getPosition()?.column ?? 0`);
    await inPage(`window.xlideBridge.shell.immediateInput.editor.setValue("")`);

    // Designer markup editor ([Design] tab)
    const designerCheck = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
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
      await sleep(140);
      const caretRes = window.xlideUi.act('designerCaret', { module: 'frmTest', project: 'Book1.xlsm', line: 2 });
      await sleep(50);
      const snap = window.xlideUi.act('designerCanvas', { module: 'frmTest', project: 'Book1.xlsm' }).data;
      return {
        found: Boolean(caretRes?.did && snap),
        initialLine: snap?.markupLine ?? 0,
        initialCol: snap?.markupColumn ?? 0,
      };
    })()`);
    const readDesignerCol = () =>
      inPage(
        `window.xlideUi.act('designerCanvas', { module: 'frmTest', project: 'Book1.xlsm' }).data?.markupColumn ?? 0`,
      );
    // designerCaret({ line: 2 }) places caret at (2, 1): `|    <CommandButton cmdOk ...>`
    await cdpKey("ArrowRight", "ArrowRight", 39, 2); // -> Col 5 before <
    const designerCol1 = await readDesignerCol();
    await cdpKey("ArrowRight", "ArrowRight", 39, 2); // -> Col 6 before CommandButton
    const designerCol2 = await readDesignerCol();
    await cdpKey("ArrowRight", "ArrowRight", 39, 2); // -> Col 20 before cmdOk
    const designerCol3 = await readDesignerCol();

    await inPage(`(async () => {
      window.xlideBridge.handle({
        type: 'setModules',
        modules: ['Module1'],
        projects: ['Book1.xlsm'],
        faces: [null],
        active: 'Module1',
        activeProject: 'Book1.xlsm',
      });
      await new Promise((r) => setTimeout(r, 120));
      window.xlideUi.act('closeDialogs');
      window.xlideUi.act('focusEditor');
      await new Promise((r) => setTimeout(r, 50));
    })()`);
    check(
      "Split Group 2, Immediate entry, and Designer markup editor all honor wordStart navigation",
      splitCol1 === 5 &&
        splitCol2 === 6 &&
        immCol1 === 5 &&
        immCol2 === 6 &&
        designerCheck.found === true &&
        designerCheck.initialLine === 2 &&
        designerCheck.initialCol === 1 &&
        designerCol1 === 5 &&
        designerCol2 === 6 &&
        designerCol3 === 20,
      {
        splitCol1,
        splitCol2,
        immCol1,
        immCol2,
        designerCheck,
        designerCol1,
        designerCol2,
        designerCol3,
      },
    );

    // 8. Custom editorKeybindings override takes precedence cleanly without double-firing word move
    const customHotkeyCheck = await inPage(`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      window.xlideBridge.changeSetting('editorKeybindings', { 'xlide.toggleWordWrap': 'Ctrl+Right' });
      await sleep(120);
      const kbAfterSet = window.xlideUi.state().settings?.editorKeybindings;
      window.xlideBridge.handle({ type: 'setCaret', line: 1, column: 1 });
      window.xlideUi.act('focusEditor');
      await sleep(40);
      window.xlideUi.act('key', { target: 'editor', code: 'ArrowRight', key: 'ArrowRight', ctrl: true });
      const colDuringCustom = (window.xlideUi.state().focus.host || window.xlideUi.state().focus).column;
      window.xlideBridge.changeSetting('editorKeybindings', {});
      await sleep(120);
      window.xlideUi.act('editorAction', { id: 'xlide.toggleWordWrap' });
      window.xlideBridge.handle({ type: 'setCaret', line: 1, column: 1 });
      window.xlideUi.act('focusEditor');
      await sleep(40);
      window.xlideUi.act('key', { target: 'editor', code: 'ArrowRight', key: 'ArrowRight', ctrl: true });
      const colAfterClear = (window.xlideUi.state().focus.host || window.xlideUi.state().focus).column;
      return { kbAfterSet, colDuringCustom, colAfterClear };
    })()`);
    check(
      "custom editorKeybindings bound to Ctrl+Right take precedence without moving caret, and clearing restores wordStart",
      customHotkeyCheck.colDuringCustom === 1 && customHotkeyCheck.colAfterClear === 5,
      customHotkeyCheck,
    );

    // 9. Vim mode coexistence
    await inPage(`(async () => {
      window.xlideUi.act('settings', { key: 'vimMode', value: true });
      await new Promise((r) => setTimeout(r, 120));
    })()`);
    await gotoPos(1, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const vimNormalCol1 = (await readCaret()).column;
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const vimNormalCol2 = (await readCaret()).column;
    await inPage(`(async () => {
      window.xlideUi.act('settings', { key: 'vimMode', value: false });
      await new Promise((r) => setTimeout(r, 100));
    })()`);
    check(
      "Vim mode allows Ctrl+Right to step through wordStart positions (col 5 then col 6)",
      vimNormalCol1 === 5 && vimNormalCol2 === 6,
      { vimNormalCol1, vimNormalCol2 },
    );

    // 10. Settings modal dropdown -> wordEnd -> Reset All Settings restores wordStart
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
    await gotoPos(1, 1);
    const rightStopsWordEnd = [];
    for (let i = 0; i < 5; i++) {
      await cdpKey("ArrowRight", "ArrowRight", 39, 2);
      rightStopsWordEnd.push((await readCaret()).column);
    }

    await inPage(`(async () => {
      window.xlideBridge.resetAllSettings();
      await new Promise((r) => setTimeout(r, 120));
    })()`);
    await gotoPos(1, 1);
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const afterReset1 = (await readCaret()).column;
    await cdpKey("ArrowRight", "ArrowRight", 39, 2);
    const afterReset2 = (await readCaret()).column;
    const resetSetting = await inPage(`window.xlideUi.state().settings?.wordNavigation`);

    check(
      "Settings modal switches to wordEnd [9,20,23,27,48] and Reset All Settings restores wordStart (col 5 then col 6)",
      switchedToWordEnd.found === true &&
        switchedToWordEnd.initial === "wordStart" &&
        JSON.stringify(rightStopsWordEnd) === JSON.stringify([9, 20, 23, 27, 48]) &&
        resetSetting === "wordStart" &&
        afterReset1 === 5 &&
        afterReset2 === 6,
      { switchedToWordEnd, rightStopsWordEnd, resetSetting, afterReset1, afterReset2 },
    );
  },
});
