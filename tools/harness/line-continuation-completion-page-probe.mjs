/*
 * Headless Edge browser probe for issue #650:
 *   "Autocomplete suggests 'ThisWorkbook' after typing & _"
 *
 * Verifies real Chromium CDP character-by-character keyboard input into Monaco across:
 *   1. Typing `Const str As String = "text 1 " & _` when the document contains `_`-bearing
 *      identifiers (`Ten_skoroszyt`, `my_var`, `Status_Open`) and user snippet `for_each`:
 *      the suggest widget must stay closed and Enter must insert an indented newline leaving
 *      `Const str As String = "text 1 " & _` intact.
 *   2. Chained multi-line continuations (`"text 2 " & _` + Enter + `"text 3"`) and trailing
 *      space after `_` (`& _ `) keep the suggest widget closed.
 *   3. Direct completion provider queries (`act("completions", ...)`) at `& _`, `&_`, `+ _`,
 *      `, _`, `= _`, `( _` return 0 suggestions.
 *   4. When the suggest widget is ALREADY open (e.g., after Ctrl+Space / triggerSuggest) showing
 *      `Ten_skoroszyt` / `Status_Open`, typing `_` dismisses the widget so Enter inserts a
 *      newline instead of accepting a suggestion.
 *   5. Typing identifiers and snippets containing `_` (`Ten_`, `my_`, `for_`) still opens the
 *      suggest widget with matching items.
 *   6. Typing `? "text 1 " & _` in the Immediate pane entry line keeps the suggest widget closed.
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
  "  window.xlideBridge.handle({",
  "    type: 'setUiState',",
  "    preferShared: true,",
  "    values: {",
  "      snippets: JSON.stringify({",
  "        items: [",
  "          { keyword: 'for_each', description: 'For Each loop', body: 'For Each $1 In $2\\n    $0\\nNext' },",
  "          { keyword: 'err_handler', description: 'Error handler', body: 'On Error GoTo ErrHandler\\n$0' },",
  "        ],",
  "      }),",
  "    },",
  "  });",
  "",
  "  const code = [",
  "    'Option Explicit',",
  "    '',",
  "    'Public Enum StatusKind',",
  "    '    Status_Open = 1',",
  "    '    Status_Closed = 2',",
  "    'End Enum',",
  "    '',",
  "    'Private Ten_skoroszyt As Object',",
  "    'Private my_var As String',",
  "    '',",
  "    'Public Sub Demo()',",
  "    '    ',",
  "    'End Sub',",
  "  ].join('\\n');",
  "",
  "  window.xlideBridge.shell.setProjects([",
  "    {",
  "      name: 'Book1.xlsm',",
  "      components: [{ name: 'Module1', kind: 1 }],",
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
  "  check('editor booted with Module1', (window.xlideUi.state().focus.model ?? '').endsWith('/Module1'), window.xlideUi.state().focus.model);",
  "  return { pass: checks.every((c) => c.ok), checks };",
  "})()",
].join("\n");

await runPageProbe({
  label: "xlide-line-continuation-650",
  drive,
  after: async ({ verdict, inPage, send, sessionId }) => {
    const check = (name, ok, detail) => verdict.checks.push({ name, ok: Boolean(ok), detail });
    const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

    const typeText = async (text, perCharDelayMs = 25) => {
      for (const ch of text) {
        await send("Input.insertText", { text: ch }, sessionId);
        await sleep(perCharDelayMs);
      }
    };

    const pressEnter = async () => {
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyDown",
          key: "Enter",
          code: "Enter",
          windowsVirtualKeyCode: 13,
          nativeVirtualKeyCode: 13,
          text: "\r",
        },
        sessionId,
      );
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyUp",
          key: "Enter",
          code: "Enter",
          windowsVirtualKeyCode: 13,
          nativeVirtualKeyCode: 13,
        },
        sessionId,
      );
    };

    const pressEscape = async () => {
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyDown",
          key: "Escape",
          code: "Escape",
          windowsVirtualKeyCode: 27,
          nativeVirtualKeyCode: 27,
        },
        sessionId,
      );
      await send(
        "Input.dispatchKeyEvent",
        {
          type: "keyUp",
          key: "Escape",
          code: "Escape",
          windowsVirtualKeyCode: 27,
          nativeVirtualKeyCode: 27,
        },
        sessionId,
      );
    };

    const readSuggest = () =>
      inPage(`(() => {
        const widgets = [...document.querySelectorAll('.suggest-widget.visible')];
        const labels = widgets.flatMap((w) =>
          [...w.querySelectorAll('.monaco-list-row .label-name')].map((el) => (el.textContent ?? '').trim()),
        );
        return { visible: widgets.length > 0, count: labels.length, labels: labels.slice(0, 10) };
      })()`);

    const readModelText = () =>
      inPage(`(() => window.xlideUi.state().focus.model ? window.xlideBridge.hostActiveModel()?.getValue() ?? '' : '')()`);

    const setCaret = async (line, column) => {
      await inPage(`(async () => {
        window.xlideBridge.handle({ type: 'setCaret', line: ${line}, column: ${column} });
        window.xlideUi.act('focusEditor');
        await new Promise((r) => setTimeout(r, 40));
      })()`);
    };

    // 1. Exact #650 repro: type `Const str As String = "text 1 " & _` and press Enter.
    await setCaret(12, 5);
    await typeText('Const str As String = "text 1 " & _');
    await sleep(300);
    const afterUnderscore = await readSuggest();
    check(
      'typing Const str As String = "text 1 " & _ keeps suggest widget closed',
      !afterUnderscore.visible,
      JSON.stringify(afterUnderscore),
    );

    await pressEnter();
    await sleep(200);
    await typeText('"text 2 " & _');
    await sleep(300);
    const afterSecondUnderscore = await readSuggest();
    check(
      'chained continuation "text 2 " & _ keeps suggest widget closed',
      !afterSecondUnderscore.visible,
      JSON.stringify(afterSecondUnderscore),
    );

    await pressEnter();
    await sleep(200);
    await typeText('"text 3"');
    await sleep(150);
    const modelAfterEnter = await readModelText();
    const expectedLine1 = '    Const str As String = "text 1 " & _';
    const expectedLine2 = '        "text 2 " & _';
    check(
      "pressing Enter after & _ preserves underscore and inserts indented continuation lines",
      modelAfterEnter.includes(expectedLine1) &&
        modelAfterEnter.includes(expectedLine2) &&
        modelAfterEnter.includes('"text 3"') &&
        !modelAfterEnter.includes("& Ten_skoroszyt") &&
        !modelAfterEnter.includes("& for_each"),
      modelAfterEnter.split(/\r?\n/).slice(10, 16).join(" | "),
    );

    // 2. Trailing space after `_` (`& _ `) must also keep suggest widget closed.
    await pressEnter();
    await sleep(100);
    await typeText('my_var = "a" & _ ');
    await sleep(300);
    const afterTrailingSpace = await readSuggest();
    check(
      "typing space after & _ keeps suggest widget closed",
      !afterTrailingSpace.visible,
      JSON.stringify(afterTrailingSpace),
    );

    // 3. Direct provider query (`act("completions", ...)`) returns 0 items on every continuation form.
    const directProbe = await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      const lines = [
        'Option Explicit',
        'Private Ten_skoroszyt As Object',
        'Private my_var As String',
        'Public Sub Probe()',
        '    Const str As String = "text 1 " & _',
        '    Const str2 As String = "text 1 " &_',
        '    my_var = "a" + _',
        '    MsgBox "a", _',
        '    my_var = _',
        '    Call Foo( _',
        'End Sub',
      ];
      model.setValue(lines.join('\\n'));
      await new Promise((r) => setTimeout(r, 80));
      const results = {};
      for (const ln of [5, 6, 7, 8, 9, 10]) {
        const col = model.getLineMaxColumn(ln);
        const res = await window.xlideUi.act('completions', { line: ln, column: col });
        results['line' + ln] = (res.data ?? []).length;
      }
      return results;
    })()`);
    check(
      "direct completion provider returns 0 suggestions on & _, &_, + _, , _, = _, ( _",
      Object.values(directProbe).every((n) => n === 0),
      JSON.stringify(directProbe),
    );

    // 4. Already-open suggest widget containing `_`-bearing items (`for_each`, `err_handler`)
    //    MUST dismiss automatically when user types `_`, so pressing real Enter inserts a
    //    newline instead of accepting `for_each` / `err_handler`!
    await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      model.setValue([
        'Option Explicit',
        'Private Ten_skoroszyt As Object',
        'Private my_var As String',
        'Public Sub Probe()',
        '    ',
        'End Sub',
      ].join('\\n'));
      window.xlideBridge.handle({ type: 'setCaret', line: 5, column: 5 });
      window.xlideUi.act('focusEditor');
      await new Promise((r) => setTimeout(r, 60));
      await window.xlideUi.act('editorAction', { id: 'editor.action.triggerSuggest' });
    })()`);
    await sleep(350);
    const openedBeforeUnderscore = await readSuggest();
    await typeText("_");
    await sleep(300);
    const afterTypingUnderscore = await readSuggest();
    await pressEnter();
    await sleep(150);
    const textAfterDismissEnter = await readModelText();
    check(
      "typing `_` dismisses an already-open suggest widget with `_`-bearing items so Enter inserts a newline",
      openedBeforeUnderscore.visible &&
        openedBeforeUnderscore.labels.includes("for_each") &&
        !afterTypingUnderscore.visible &&
        textAfterDismissEnter.includes("    _\n") &&
        !textAfterDismissEnter.includes("For Each"),
      JSON.stringify({
        openedBefore: openedBeforeUnderscore.labels,
        afterUnderscore: afterTypingUnderscore,
        snippet: textAfterDismissEnter.split(/\r?\n/).slice(3, 7),
      }),
    );

    // 5. Positive controls using the exact same CDP typing path: normal words (`Work`) and
    //    underscore-bearing identifiers/snippets (`for_`, `err_`) MUST still trigger quickSuggestions!
    const verifyPrefixSuggests = async (prefix) => {
      await inPage(`(async () => {
        const model = window.xlideBridge.hostActiveModel();
        model.setValue([
          'Option Explicit',
          'Private Ten_skoroszyt As Object',
          'Private my_var As String',
          'Public Sub Probe()',
          '    ',
          'End Sub',
        ].join('\\n'));
        window.xlideBridge.handle({ type: 'setCaret', line: 5, column: 5 });
        window.xlideUi.act('focusEditor');
        await new Promise((r) => setTimeout(r, 60));
      })()`);
      await typeText(prefix);
      await sleep(350);
      const state = await readSuggest();
      await pressEscape();
      await sleep(80);
      return state;
    };

    const workSuggest = await verifyPrefixSuggests("Work");
    check(
      "typing Work opens suggest widget with Worksheets (proving CDP typing triggers quickSuggestions)",
      workSuggest.visible && workSuggest.labels.includes("Worksheets"),
      JSON.stringify(workSuggest),
    );

    const snippetSuggest = await verifyPrefixSuggests("for_");
    check(
      "typing for_ still opens suggest widget with for_each snippet",
      snippetSuggest.visible && snippetSuggest.labels.includes("for_each"),
      JSON.stringify(snippetSuggest),
    );

    const errSnippetSuggest = await verifyPrefixSuggests("err_");
    check(
      "typing err_ still opens suggest widget with err_handler snippet",
      errSnippetSuggest.visible && errSnippetSuggest.labels.includes("err_handler"),
      JSON.stringify(errSnippetSuggest),
    );

    // 6. Manual Ctrl+Space / triggerSuggest right after `& _` stays completely closed (no
    //    `wordBasedSuggestions` plain-text fallback scraping words from comments/open tabs).
    await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      model.setValue([
        'Option Explicit',
        'Private Ten_skoroszyt As Object',
        'Private my_var As String',
        'Public Sub Probe()',
        '    Const str As String = "text 1 " & _',
        'End Sub',
      ].join('\\n'));
      window.xlideBridge.handle({ type: 'setCaret', line: 5, column: 40 });
      window.xlideUi.act('focusEditor');
      await new Promise((r) => setTimeout(r, 60));
      await window.xlideUi.act('editorAction', { id: 'editor.action.triggerSuggest' });
    })()`);
    await sleep(350);
    const manualOnCont = await readSuggest();
    await pressEnter();
    await sleep(150);
    const modelAfterManualEnter = await readModelText();
    check(
      "manual triggerSuggest right after `& _` offers 0 suggestions (wordBasedSuggestions off) and Enter inserts a newline",
      manualOnCont.count === 0 &&
        modelAfterManualEnter.includes('    Const str As String = "text 1 " & _\n'),
      JSON.stringify({ suggest: manualOnCont, snippet: modelAfterManualEnter.split(/\r?\n/).slice(3, 7) }),
    );

    // 7. Typing `_` inside an identifier (`for` -> popup open -> `_`) keeps the popup open,
    //    while selection-replace and multi-cursor `_` dismiss an open suggest widget.
    await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      model.setValue('Option Explicit\\nPublic Sub Probe()\\n    \\nEnd Sub\\n');
      window.xlideBridge.handle({ type: 'setCaret', line: 3, column: 5 });
      window.xlideUi.act('focusEditor');
      await new Promise((r) => setTimeout(r, 60));
    })()`);
    await typeText("for");
    await sleep(300);
    const forBefore = await readSuggest();
    await typeText("_");
    await sleep(300);
    const forAfter = await readSuggest();
    await pressEscape();
    await sleep(80);
    check(
      "typing `_` inside `for_` keeps an already-open suggest widget open",
      forBefore.visible && forAfter.visible && forAfter.labels.includes("for_each"),
      JSON.stringify({ before: forBefore.labels, after: forAfter.labels }),
    );

    await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      model.setValue('Option Explicit\\nPublic Sub Probe()\\n    s = "a" & x\\nEnd Sub\\n');
      window.xlideUi.act('select', { startLine: 3, startColumn: 15, endLine: 3, endColumn: 16 });
      await new Promise((r) => setTimeout(r, 60));
      await window.xlideUi.act('editorAction', { id: 'editor.action.triggerSuggest' });
    })()`);
    await sleep(300);
    await typeText("_");
    await sleep(250);
    const afterSelReplace = await readSuggest();
    check(
      "replacing a selection with `_` dismisses an open suggest widget",
      !afterSelReplace.visible,
      JSON.stringify(afterSelReplace),
    );

    await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      model.setValue('Option Explicit\\nPublic Sub Probe()\\n    \\n    \\nEnd Sub\\n');
      window.xlideUi.act('select', {
        ranges: [
          { startLine: 3, startColumn: 5, endLine: 3, endColumn: 5 },
          { startLine: 4, startColumn: 5, endLine: 4, endColumn: 5 },
        ],
      });
      await new Promise((r) => setTimeout(r, 60));
      await window.xlideUi.act('editorAction', { id: 'editor.action.triggerSuggest' });
    })()`);
    await sleep(300);
    const multiBefore = await readSuggest();
    await typeText("_");
    await sleep(250);
    const multiAfter = await readSuggest();
    check(
      "multi-cursor typing `_` dismisses an open suggest widget",
      multiBefore.visible && !multiAfter.visible,
      JSON.stringify({ before: multiBefore.visible, after: multiAfter }),
    );

    // 8. Enter after `& _ ` (trailing space) and With-block `.Caption = "a" & _` both indent cleanly.
    await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      model.setValue('Option Explicit\\nPublic Sub Probe()\\n    Const str As String = "a" & _ \\nEnd Sub\\n');
      window.xlideBridge.handle({ type: 'setCaret', line: 3, column: 35 });
      window.xlideUi.act('focusEditor');
      await new Promise((r) => setTimeout(r, 60));
    })()`);
    await pressEnter();
    await sleep(180);
    const trailIndent = await inPage(`(() => window.xlideBridge.hostActiveModel().getLineContent(4))()`);
    check(
      "pressing Enter after `& _ ` (trailing space) indents continuation line cleanly",
      trailIndent === "        ",
      JSON.stringify(trailIndent),
    );

    await inPage(`(async () => {
      const model = window.xlideBridge.hostActiveModel();
      model.setValue('Option Explicit\\nPublic Sub Probe()\\n    With Application\\n        .Caption = "a" & _\\n    End With\\nEnd Sub\\n');
      window.xlideBridge.handle({ type: 'setCaret', line: 4, column: 27 });
      window.xlideUi.act('focusEditor');
      await new Promise((r) => setTimeout(r, 60));
    })()`);
    await pressEnter();
    await sleep(180);
    const withIndent = await inPage(`(() => window.xlideBridge.hostActiveModel().getLineContent(5))()`);
    check(
      'pressing Enter after With-member `.Caption = "a" & _` indents without seeding a leading dot',
      withIndent === "            " && !withIndent.includes("."),
      JSON.stringify(withIndent),
    );

    // 9. Immediate pane entry line also suppresses suggestions on `? "text 1 " & _`.
    await inPage(`(async () => {
      window.xlideBridge.runEditorCommand('xlide.panel.immediate');
      await new Promise((r) => setTimeout(r, 120));
      const entry = window.xlideBridge.shell.immediateInput;
      entry.setValue('');
      entry.focus();
      await new Promise((r) => setTimeout(r, 60));
    })()`);
    await typeText('? "text 1 " & _');
    await sleep(300);
    const immediateSuggest = await readSuggest();
    check(
      'Immediate entry line keeps suggest widget closed after ? "text 1 " & _',
      !immediateSuggest.visible,
      JSON.stringify(immediateSuggest),
    );
  },
});
