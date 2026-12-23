// Regression tests for #502: "Declare '<var>' As <Type> in this procedure" quick fix
// for undeclared `For` and `For Each` loop variables.

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('declare-loop-variable');
const { check, done } = reporter();
const CRLF = '\r\n';

const MODULE = [
    'Option Explicit',
    '',
    'Sub TestCounted()',
    '    Dim iii As Long',
    '',
    '    iii = 1',
    '',
    '    For jjj = 1 To 10',
    '        iii = iii + jjj',
    '    Next jjj',
    'End Sub',
    '',
    'Sub TestForEach()',
    '    For Each cellItem In Selection',
    '        Debug.Print cellItem',
    '    Next cellItem',
    'End Sub',
    '',
    'Sub TestFloatLoop()',
    '    For frac = 0.5 To 5.5 Step 0.5',
    '        Debug.Print frac',
    '    Next frac',
    'End Sub',
    '',
    'Sub TestNested()',
    '    If True Then',
    '        For innerIdx = 1 To 3',
    '            Debug.Print innerIdx',
    '        Next innerIdx',
    '    End If',
    'End Sub',
    '',
    'Sub InlineFor(): For inlineIdx = 1 To 3: Next: End Sub',
    '',
    'Sub ColonDimFor()',
    '    Dim a As Long: For colonIdx = 1 To 5',
    '        Debug.Print colonIdx',
    '    Next colonIdx',
    'End Sub',
    '',
    'Sub StepDivFor()',
    '    For divIdx = 1 To 10 Step 1 / 2',
    '        Debug.Print divIdx',
    '    Next divIdx',
    'End Sub',
    '',
    'Sub SuffixFor()',
    '    For pctIdx% = 1 To 5',
    '        Debug.Print pctIdx%',
    '    Next pctIdx%',
    'End Sub',
].join(CRLF);

function applyEdits(source, edits) {
    const ordered = [...edits].sort((a, b) => b.start - a.start || b.end - a.end);
    let out = source;
    for (const edit of ordered) {
        out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
    }
    return out;
}

function spanOf(source, needle, fromIndex = 0) {
    const start = source.indexOf(needle, fromIndex);
    assert.ok(start >= 0, `needle not found: ${needle}`);
    return { start, end: start + needle.length };
}

try {
    await call('initialize', {});
    await call('project/open', {
        projectId: 'p1',
        generation: 1,
        modules: [{ moduleName: 'Module1', source: MODULE, type: 'standard' }],
    });

    const diagResult = await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 1,
        source: MODULE,
    });

    check('undeclared loop variables are diagnosed', () => {
        const undeclared = diagResult.diagnostics.filter((d) => d.code === 'undeclared-variable');
        assert.ok(
            undeclared.length >= 5,
            `expected >= 5 undeclared diagnostics, got ${undeclared.length}`,
        );
    });

    const forLineIdx = MODULE.indexOf('For jjj = 1 To 10');
    const jjjSpan = spanOf(MODULE, 'jjj', forLineIdx);
    const countedActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 1,
        source: MODULE,
        start: jjjSpan.start,
        end: jjjSpan.end,
    });

    let afterCountedFix = MODULE;
    check('For loop counter offers preferred Declare As Long under existing Dim', () => {
        const declare = countedActions.actions.find(
            (a) => a.title === "Declare 'jjj' As Long in this procedure",
        );
        assert.ok(declare, `actions: ${countedActions.actions.map((a) => a.title).join(' | ')}`);
        assert.equal(declare.isPreferred, true);
        assert.equal(countedActions.actions[0].title, declare.title);
        afterCountedFix = applyEdits(MODULE, declare.edits);
        assert.ok(
            afterCountedFix.includes(
                `    Dim iii As Long${CRLF}    Dim jjj As Long${CRLF}${CRLF}    iii = 1`,
            ),
            `unexpected edit result:\n${afterCountedFix.slice(0, 260)}`,
        );
    });

    await call('project/open', {
        projectId: 'p1',
        generation: 2,
        modules: [{ moduleName: 'Module1', source: afterCountedFix, type: 'standard' }],
    });
    const afterFixDiag = await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 2,
        source: afterCountedFix,
    });
    check('applying Declare As Long clears undeclared-variable for jjj', () => {
        const stillUndeclared = afterFixDiag.diagnostics.filter(
            (d) => d.code === 'undeclared-variable' && d.message.includes('jjj'),
        );
        assert.equal(
            stillUndeclared.length,
            0,
            `unexpected remaining diagnostics: ${JSON.stringify(stillUndeclared)}`,
        );
    });

    await call('project/open', {
        projectId: 'p1',
        generation: 3,
        modules: [{ moduleName: 'Module1', source: MODULE, type: 'standard' }],
    });
    await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
    });

    const forEachIdx = MODULE.indexOf('For Each cellItem In Selection');
    const cellItemSpan = spanOf(MODULE, 'cellItem', forEachIdx);
    const forEachActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: cellItemSpan.start,
        end: cellItemSpan.end,
    });

    check('For Each loop variable offers preferred Declare As Variant', () => {
        const declare = forEachActions.actions.find(
            (a) => a.title === "Declare 'cellItem' As Variant in this procedure",
        );
        assert.ok(declare, `actions: ${forEachActions.actions.map((a) => a.title).join(' | ')}`);
        assert.equal(declare.isPreferred, true);
        const edited = applyEdits(MODULE, declare.edits);
        assert.ok(
            edited.includes(
                `Sub TestForEach()${CRLF}    Dim cellItem As Variant${CRLF}    For Each cellItem In Selection`,
            ),
            `unexpected For Each edit`,
        );
    });

    const nextCellIdx = MODULE.indexOf('Next cellItem');
    const nextCellSpan = spanOf(MODULE, 'cellItem', nextCellIdx);
    const nextCellActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: nextCellSpan.start,
        end: nextCellSpan.end,
    });

    check(
        'Next <var> without an undeclared-variable diagnostic does not synthesize stray actions',
        () => {
            assert.equal(nextCellActions.actions.length, 0);
        },
    );

    const floatIdx = MODULE.indexOf('For frac = 0.5');
    const fracSpan = spanOf(MODULE, 'frac', floatIdx);
    const floatActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: fracSpan.start,
        end: fracSpan.end,
    });

    check('For loop with floating bounds infers Double', () => {
        const declare = floatActions.actions.find(
            (a) => a.title === "Declare 'frac' As Double in this procedure",
        );
        assert.ok(declare, `actions: ${floatActions.actions.map((a) => a.title).join(' | ')}`);
    });

    const nestedIdx = MODULE.indexOf('For innerIdx = 1');
    const nestedSpan = spanOf(MODULE, 'innerIdx', nestedIdx);
    const nestedActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: nestedSpan.start,
        end: nestedSpan.end,
    });

    check('For loop nested inside If offers Declare As Long', () => {
        const declare = nestedActions.actions.find(
            (a) => a.title === "Declare 'innerIdx' As Long in this procedure",
        );
        assert.ok(declare, `actions: ${nestedActions.actions.map((a) => a.title).join(' | ')}`);
    });

    const inlineIdx = MODULE.indexOf('For inlineIdx = 1');
    const inlineSpan = spanOf(MODULE, 'inlineIdx', inlineIdx);
    const inlineActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: inlineSpan.start,
        end: inlineSpan.end,
    });

    check('single-line Sub with For loop inserts inline Dim with colon', () => {
        const declare = inlineActions.actions.find(
            (a) => a.title === "Declare 'inlineIdx' As Long in this procedure",
        );
        assert.ok(declare, `actions: ${inlineActions.actions.map((a) => a.title).join(' | ')}`);
        const edited = applyEdits(MODULE, declare.edits);
        assert.ok(
            edited.includes(
                'Sub InlineFor(): Dim inlineIdx As Long: For inlineIdx = 1 To 3: Next: End Sub',
            ),
            `unexpected inline edit`,
        );
    });

    const colonIdx = MODULE.indexOf('For colonIdx = 1');
    const colonSpan = spanOf(MODULE, 'colonIdx', colonIdx);
    const colonActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: colonSpan.start,
        end: colonSpan.end,
    });
    check('Dim followed by colon and For inserts Dim above rather than inside loop', () => {
        const declare = colonActions.actions.find(
            (a) => a.title === "Declare 'colonIdx' As Long in this procedure",
        );
        assert.ok(declare, `actions: ${colonActions.actions.map((a) => a.title).join(' | ')}`);
        const edited = applyEdits(MODULE, declare.edits);
        assert.ok(
            edited.includes(
                `Sub ColonDimFor()${CRLF}    Dim colonIdx As Long${CRLF}    Dim a As Long: For colonIdx = 1 To 5`,
            ),
            `unexpected colon edit`,
        );
    });

    const divIdx = MODULE.indexOf('For divIdx = 1');
    const divSpan = spanOf(MODULE, 'divIdx', divIdx);
    const divActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: divSpan.start,
        end: divSpan.end,
    });
    check('For loop with Step 1 / 2 infers Double', () => {
        const declare = divActions.actions.find(
            (a) => a.title === "Declare 'divIdx' As Double in this procedure",
        );
        assert.ok(declare, `actions: ${divActions.actions.map((a) => a.title).join(' | ')}`);
    });

    const pctIdx = MODULE.indexOf('For pctIdx% = 1');
    const pctSpan = spanOf(MODULE, 'pctIdx', pctIdx);
    const pctActions = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 3,
        source: MODULE,
        start: pctSpan.start,
        end: pctSpan.end,
    });
    check('For loop with % suffix infers Integer', () => {
        const declare = pctActions.actions.find(
            (a) => a.title === "Declare 'pctIdx' As Integer in this procedure",
        );
        assert.ok(declare, `actions: ${pctActions.actions.map((a) => a.title).join(' | ')}`);
    });
} finally {
    await stop();
}

done();
