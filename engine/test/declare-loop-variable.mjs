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

    // ---- #539: Extend Declare quick fix to all remaining undeclared-variable patterns ----
    const PATTERNS_MODULE = [
        'Option Explicit',
        '',
        'Sub TestAllTwelvePatterns()',
        '    Dim a As Long',
        '    If x1 = 1 Then',
        '        Debug.Print 1',
        '    End If',
        '    Do While x2 < 5',
        '        Exit Do',
        '    Loop',
        '    Select Case x3',
        '        Case 1',
        '            Debug.Print 1',
        '    End Select',
        '    MsgBox x4',
        '    Cells(x5, 1).Value = 1',
        '    a = x6 + 1',
        '    If True Then x7 = 1',
        '    x8.Value = 1',
        '    With x9',
        '        .Value = 1',
        '    End With',
        '    x10(1) = 5',
        '    Line Input #1, x11',
        '    x12$ = "a"',
        'End Sub',
    ].join(CRLF);

    await call('project/open', {
        projectId: 'p1',
        generation: 4,
        modules: [{ moduleName: 'Module1', source: PATTERNS_MODULE, type: 'standard' }],
    });
    await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 4,
        source: PATTERNS_MODULE,
    });

    const expectedPatterns = [
        ['x1', 'Long', 'If x1 = 1 Then'],
        ['x2', 'Long', 'Do While x2 < 5'],
        ['x3', 'Long', 'Select Case x3'],
        ['x4', 'Variant', 'MsgBox x4'],
        ['x5', 'Long', 'Cells(x5, 1).Value = 1'],
        ['x6', 'Long', 'a = x6 + 1'],
        ['x7', 'Long', 'If True Then x7 = 1'],
        ['x8', 'Object', 'x8.Value = 1'],
        ['x9', 'Object', 'With x9'],
        ['x10', 'Variant', 'x10(1) = 5'],
        ['x11', 'String', 'Line Input #1, x11'],
        ['x12', 'String', 'x12$ = "a"'],
    ];

    for (const [varName, expectedType, anchor] of expectedPatterns) {
        const lineAt = PATTERNS_MODULE.indexOf(anchor);
        const varSpan = spanOf(PATTERNS_MODULE, varName, lineAt);
        const res = await call('textDocument/codeAction', {
            projectId: 'p1',
            documentKey: 'p1:Module1',
            moduleName: 'Module1',
            moduleType: 'standard',
            generation: 4,
            source: PATTERNS_MODULE,
            start: varSpan.start,
            end: varSpan.end,
        });
        check(`#539 ${anchor} offers Declare '${varName}' As ${expectedType} (not refused)`, () => {
            const title = `Declare '${varName}' As ${expectedType} in this procedure`;
            const declare = res.actions.find((a) => a.title === title);
            assert.ok(
                declare,
                `expected "${title}", got: ${res.actions.map((a) => `${a.title}${a.refused ? ` [REFUSED: ${a.refused}]` : ''}`).join(' | ')}`,
            );
            assert.equal(declare.refused, undefined, `unexpected refusal: ${declare.refused}`);
            assert.equal(declare.isPreferred, true);
        });
    }

    // ---- #540: Declare variable placement setting (top vs aboveUsage) ----
    const PLACEMENT_MODULE = [
        'Option Explicit',
        '',
        'Sub Sample()',
        '    Dim a As Long',
        '    a = 1',
        '    b = 2',
        '    Debug.Print b',
        'End Sub',
        '',
        'Sub NestedLoop()',
        '    If True Then',
        '        For idx = 1 To 5',
        '            Debug.Print idx',
        '        Next idx',
        '    End If',
        'End Sub',
        '',
        'Sub SelectArm(v As Long)',
        '    Select Case v',
        '        Case targetVal',
        '            Debug.Print v',
        '    End Select',
        'End Sub',
        '',
        'Sub Continued()',
        '    Dim total As Long',
        '    total = _',
        '        bonus + 1',
        'End Sub',
        '',
        'Sub SingleLineIf()',
        '    Dim a As Long',
        '    a = 1',
        '    If True Then flag = 1',
        'End Sub',
    ].join(CRLF);

    await call('project/open', {
        projectId: 'p1',
        generation: 5,
        modules: [{ moduleName: 'Module1', source: PLACEMENT_MODULE, type: 'standard' }],
    });
    await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
    });

    const bFirstSpan = spanOf(PLACEMENT_MODULE, 'b', PLACEMENT_MODULE.indexOf('    b = 2'));
    const bTopRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
        start: bFirstSpan.start,
        end: bFirstSpan.end,
        declareVariablePosition: 'top',
    });
    check('#540 default/top inserts Dim b below existing Dim a', () => {
        const declare = bTopRes.actions.find(
            (a) => a.title === "Declare 'b' As Long in this procedure",
        );
        assert.ok(declare);
        const edited = applyEdits(PLACEMENT_MODULE, declare.edits);
        assert.ok(
            edited.includes(
                `    Dim a As Long${CRLF}    Dim b As Long${CRLF}    a = 1${CRLF}    b = 2`,
            ),
            `unexpected top placement:\n${edited.slice(0, 160)}`,
        );
    });

    const bAboveRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
        start: bFirstSpan.start,
        end: bFirstSpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('#540 aboveUsage inserts Dim b directly above b = 2', () => {
        const declare = bAboveRes.actions.find(
            (a) => a.title === "Declare 'b' As Long in this procedure",
        );
        assert.ok(declare);
        assert.equal(declare.refused, undefined);
        const edited = applyEdits(PLACEMENT_MODULE, declare.edits);
        assert.ok(
            edited.includes(`    a = 1${CRLF}    Dim b As Long${CRLF}    b = 2`),
            `unexpected aboveUsage placement:\n${edited.slice(0, 160)}`,
        );
    });

    const bSecondSpan = spanOf(
        PLACEMENT_MODULE,
        'b',
        PLACEMENT_MODULE.indexOf('Debug.Print b') + 12,
    );
    const bSecondAboveRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
        start: bSecondSpan.start,
        end: bSecondSpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('#540 aboveUsage invoked on second usage still inserts above FIRST usage', () => {
        const declare = bSecondAboveRes.actions.find((a) => a.title.startsWith("Declare 'b' As "));
        assert.ok(declare);
        const edited = applyEdits(PLACEMENT_MODULE, declare.edits);
        assert.ok(
            edited.includes(`    a = 1${CRLF}    Dim b As `),
            `expected insertion above first usage b = 2:\n${edited.slice(0, 180)}`,
        );
    });

    const idxSpan = spanOf(PLACEMENT_MODULE, 'idx', PLACEMENT_MODULE.indexOf('For idx = 1 To 5'));
    const idxAboveRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
        start: idxSpan.start,
        end: idxSpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('#540 aboveUsage on nested For matches the For indentation', () => {
        const declare = idxAboveRes.actions.find(
            (a) => a.title === "Declare 'idx' As Long in this procedure",
        );
        assert.ok(declare);
        const edited = applyEdits(PLACEMENT_MODULE, declare.edits);
        assert.ok(
            edited.includes(
                `    If True Then${CRLF}        Dim idx As Long${CRLF}        For idx = 1 To 5`,
            ),
            `unexpected nested For aboveUsage edit`,
        );
    });

    const targetSpan = spanOf(
        PLACEMENT_MODULE,
        'targetVal',
        PLACEMENT_MODULE.indexOf('Case targetVal'),
    );
    const targetAboveRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
        start: targetSpan.start,
        end: targetSpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('#540 aboveUsage on Case arm lifts Dim above Select Case (valid VBA)', () => {
        const declare = targetAboveRes.actions.find(
            (a) => a.title === "Declare 'targetVal' As Variant in this procedure",
        );
        assert.ok(declare, `actions: ${targetAboveRes.actions.map((a) => a.title).join(' | ')}`);
        assert.equal(declare.refused, undefined);
        const edited = applyEdits(PLACEMENT_MODULE, declare.edits);
        assert.ok(
            edited.includes(
                `Sub SelectArm(v As Long)${CRLF}    Dim targetVal As Variant${CRLF}    Select Case v`,
            ),
            `unexpected Select Case aboveUsage edit`,
        );
    });

    const bonusSpan = spanOf(PLACEMENT_MODULE, 'bonus', PLACEMENT_MODULE.indexOf('bonus + 1'));
    const bonusAboveRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
        start: bonusSpan.start,
        end: bonusSpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check(
        '#540 aboveUsage inside line continuation inserts above start of logical statement',
        () => {
            const declare = bonusAboveRes.actions.find(
                (a) => a.title === "Declare 'bonus' As Long in this procedure",
            );
            assert.ok(declare);
            assert.equal(declare.refused, undefined);
            const edited = applyEdits(PLACEMENT_MODULE, declare.edits);
            assert.ok(
                edited.includes(
                    `    Dim total As Long${CRLF}    Dim bonus As Long${CRLF}    total = _`,
                ),
                `unexpected continuation aboveUsage edit`,
            );
        },
    );

    const flagSpan = spanOf(
        PLACEMENT_MODULE,
        'flag',
        PLACEMENT_MODULE.indexOf('If True Then flag = 1'),
    );
    const flagAboveRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 5,
        source: PLACEMENT_MODULE,
        start: flagSpan.start,
        end: flagSpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('#540 aboveUsage on single-line If inserts directly above If line', () => {
        const declare = flagAboveRes.actions.find(
            (a) => a.title === "Declare 'flag' As Long in this procedure",
        );
        assert.ok(declare);
        assert.equal(declare.refused, undefined);
        const edited = applyEdits(PLACEMENT_MODULE, declare.edits);
        assert.ok(
            edited.includes(`    a = 1${CRLF}    Dim flag As Long${CRLF}    If True Then flag = 1`),
            `unexpected single-line If aboveUsage edit`,
        );
    });

    // ---- Adjacency checks: boolean conditions, For bounds, and nested ElseIf/Case lifts ----
    const ADJ_MODULE = [
        'Option Explicit',
        '',
        'Sub BoolAndBounds()',
        '    Dim i As Long',
        '    If isReady Then',
        '        Debug.Print 1',
        '    ElseIf isRetry Then',
        '        Debug.Print 2',
        '    End If',
        '    For i = 1 To maxItems',
        '        Debug.Print i',
        '    Next i',
        'End Sub',
    ].join(CRLF);

    await call('project/open', {
        projectId: 'p1',
        generation: 6,
        modules: [{ moduleName: 'Module1', source: ADJ_MODULE, type: 'standard' }],
    });
    await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 6,
        source: ADJ_MODULE,
    });

    const isReadySpan = spanOf(ADJ_MODULE, 'isReady', ADJ_MODULE.indexOf('If isReady'));
    const isReadyRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 6,
        source: ADJ_MODULE,
        start: isReadySpan.start,
        end: isReadySpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('standalone If condition infers Boolean', () => {
        const declare = isReadyRes.actions.find(
            (a) => a.title === "Declare 'isReady' As Boolean in this procedure",
        );
        assert.ok(declare, `actions: ${isReadyRes.actions.map((a) => a.title).join(' | ')}`);
        assert.equal(declare.refused, undefined);
    });

    const isRetrySpan = spanOf(ADJ_MODULE, 'isRetry', ADJ_MODULE.indexOf('ElseIf isRetry'));
    const isRetryRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 6,
        source: ADJ_MODULE,
        start: isRetrySpan.start,
        end: isRetrySpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('ElseIf condition infers Boolean and lifts above enclosing If under aboveUsage', () => {
        const declare = isRetryRes.actions.find(
            (a) => a.title === "Declare 'isRetry' As Boolean in this procedure",
        );
        assert.ok(declare, `actions: ${isRetryRes.actions.map((a) => a.title).join(' | ')}`);
        assert.equal(declare.refused, undefined);
        const edited = applyEdits(ADJ_MODULE, declare.edits);
        assert.ok(
            edited.includes(
                `    Dim i As Long${CRLF}    Dim isRetry As Boolean${CRLF}    If isReady Then`,
            ),
            `unexpected ElseIf aboveUsage edit:\n${edited}`,
        );
    });

    const maxItemsSpan = spanOf(ADJ_MODULE, 'maxItems', ADJ_MODULE.indexOf('To maxItems'));
    const maxItemsRes = await call('textDocument/codeAction', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 6,
        source: ADJ_MODULE,
        start: maxItemsSpan.start,
        end: maxItemsSpan.end,
        declareVariablePosition: 'aboveUsage',
    });
    check('For loop upper bound infers Long and inserts above For under aboveUsage', () => {
        const declare = maxItemsRes.actions.find(
            (a) => a.title === "Declare 'maxItems' As Long in this procedure",
        );
        assert.ok(declare, `actions: ${maxItemsRes.actions.map((a) => a.title).join(' | ')}`);
        assert.equal(declare.refused, undefined);
        const edited = applyEdits(ADJ_MODULE, declare.edits);
        assert.ok(
            edited.includes(
                `    End If${CRLF}    Dim maxItems As Long${CRLF}    For i = 1 To maxItems`,
            ),
            `unexpected For bound aboveUsage edit:\n${edited}`,
        );
    });
} finally {
    await stop();
}

done();
