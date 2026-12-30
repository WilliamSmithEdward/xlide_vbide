// Proves the engine answers real analysis over a real pipe.
//
// Run against the bundle by default, or against the packaged executable:
//   node test/smoke.mjs
//   node test/smoke.mjs --exe

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, notify, stop } = await startEngine('smoke');
const { check, done } = reporter();

const BAD_MODULE = [
    'Option Explicit',
    '',
    'Sub Probe()',
    '    Dim n As Long',
    '    n = "oops"',
    'End Sub',
    '',
].join('\r\n');

// CLEAN MEANS CLEAN, and two checks below say so: no findings at all, and no quick fixes on
// offer. `n` is read for that reason - the analyzer's 8.3.0 dead-code rules report a variable
// that is assigned and never used (2026-09-17).
const GOOD_MODULE = [
    'Option Explicit',
    '',
    'Sub Fine()',
    '    Dim n As Long',
    '    n = 1',
    '    Debug.Print n',
    'End Sub',
    '',
].join('\r\n');

// Legal only because it is a class: Me, a Friend procedure, an event. Analysed as a standard
// module every line of it is an error, which is exactly the regression this pins.
const CLASS_MODULE = [
    'Option Explicit',
    '',
    'Public Event Renamed(ByVal newName As String)',
    '',
    'Private mName As String',
    '',
    'Friend Sub Adopt(ByVal name As String)',
    '    mName = name',
    '    RaiseEvent Renamed(mName)',
    'End Sub',
    '',
    'Public Property Get Name() As String',
    '    Name = mName',
    'End Property',
    '',
    'Public Sub Describe()',
    '    Debug.Print Me.Name',
    'End Sub',
    '',
].join('\r\n');

try {
    const hello = await call('initialize', {});
    check('initialize reports the engine', () => assert.equal(hello.engine, 'xlide'));

    const opened = await call('project/open', {
        projectId: 'Smoke',
        generation: 1,
        modules: [
            { moduleName: 'BadModule', source: BAD_MODULE, type: 'standard' },
            { moduleName: 'GoodModule', source: GOOD_MODULE, type: 'standard' },
            { moduleName: 'FineClass', source: CLASS_MODULE, type: 'class' },
        ],
    });
    check('project/open accepts the modules', () => assert.equal(opened.modules, 3));

    check('project/open names the project types and procedures', () => {
        assert.deepEqual(opened.types, ['FineClass']);
        assert.deepEqual(opened.procedures, ['Adopt', 'Describe', 'Fine', 'Name', 'Probe']);
    });

    const bad = await call('textDocument/diagnostics', {
        documentKey: 'Smoke/BadModule',
        projectId: 'Smoke',
        generation: 1,
        source: BAD_MODULE,
        moduleName: 'BadModule',
        moduleType: 'standard',
    });

    console.log(`  -> ${bad.diagnostics.length} diagnostic(s) on the bad module:`);
    for (const diagnostic of bad.diagnostics) {
        console.log(
            `     [${diagnostic.severity}] ${diagnostic.code ?? '(structural)'} ` +
                `at ${diagnostic.span.start}..${diagnostic.span.end}: ${diagnostic.message}`,
        );
    }

    check('assigning a string to a Long is reported', () => {
        assert.ok(bad.diagnostics.length > 0, 'expected at least one diagnostic');
    });

    check('the diagnostic points inside the module', () => {
        const first = bad.diagnostics[0];
        assert.ok(
            first.span.start >= 0 && first.span.end <= BAD_MODULE.length,
            `span ${first.span.start}..${first.span.end} outside 0..${BAD_MODULE.length}`,
        );
    });

    const good = await call('textDocument/diagnostics', {
        documentKey: 'Smoke/GoodModule',
        projectId: 'Smoke',
        generation: 1,
        source: GOOD_MODULE,
        moduleName: 'GoodModule',
        moduleType: 'standard',
    });

    console.log(`  -> ${good.diagnostics.length} diagnostic(s) on the clean module`);
    check('clean code produces no findings', () => assert.equal(good.diagnostics.length, 0));

    // The module kind must reach the rules: a class using Me, Friend, and an event is legal as
    // a class and one long error list as anything else.
    const fineClass = await call('textDocument/diagnostics', {
        documentKey: 'Smoke/FineClass',
        projectId: 'Smoke',
        generation: 1,
        source: CLASS_MODULE,
        moduleName: 'FineClass',
        moduleType: 'class',
    });

    console.log(`  -> ${fineClass.diagnostics.length} diagnostic(s) on the class module:`);
    for (const diagnostic of fineClass.diagnostics) {
        console.log(`     [${diagnostic.severity}] ${diagnostic.code}: ${diagnostic.message}`);
    }

    check('Me, Friend, and events are legal in a class module', () =>
        assert.equal(fineClass.diagnostics.length, 0),
    );

    const misfiledClass = await call('textDocument/diagnostics', {
        documentKey: 'Smoke/MisfiledClass',
        projectId: 'Smoke',
        generation: 1,
        source: CLASS_MODULE,
        moduleName: 'FineClass',
        moduleType: 'standard',
    });

    check('the same source as a standard module is the error list', () => {
        assert.ok(
            misfiledClass.diagnostics.some(
                (diagnostic) => diagnostic.code === 'me-outside-object-module',
            ),
            'expected me-outside-object-module for the standard kind',
        );
    });

    // Completions: members after a dot against the host model, and identifiers elsewhere.
    const memberSource = GOOD_MODULE.replace('    n = 1', '    ThisWorkbook.');
    const memberOffset = memberSource.indexOf('ThisWorkbook.') + 'ThisWorkbook.'.length;
    const memberAnswer = await call('textDocument/completion', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: memberSource,
        offset: memberOffset,
        moduleType: 'standard',
    });

    console.log(`  -> ${memberAnswer.items.length} member completion(s) after ThisWorkbook.`);
    check('ThisWorkbook. offers workbook members', () => {
        assert.ok(memberAnswer.items.length > 10, 'expected a member surface');
        assert.ok(
            memberAnswer.items.some((item) => item.label === 'Worksheets'),
            'expected Worksheets among the members',
        );
    });

    const identifierSource = GOOD_MODULE.replace('    n = 1', '    n = ');
    const identifierOffset = identifierSource.indexOf('    n = ') + '    n = '.length;
    const identifierAnswer = await call('textDocument/completion', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: identifierSource,
        offset: identifierOffset,
        moduleType: 'standard',
    });

    console.log(`  -> ${identifierAnswer.items.length} completion(s) at an expression position`);
    check('an expression position offers globals and the local', () => {
        assert.ok(
            identifierAnswer.items.some((item) => item.label === 'Application'),
            'expected the Application global',
        );
        assert.ok(
            identifierAnswer.items.some((item) => item.label === 'n'),
            'expected the local variable n',
        );
    });

    check('a procedure from the other module is offered', () => {
        assert.ok(
            identifierAnswer.items.some((item) => item.label === 'Probe'),
            'expected Probe from BadModule',
        );
    });

    // A class module's own name is a receiver: factory-style classes are addressed by name.
    const classReceiverSource = GOOD_MODULE.replace('    n = 1', '    FineClass.');
    const classReceiverOffset = classReceiverSource.indexOf('FineClass.') + 'FineClass.'.length;
    const classReceiver = await call('textDocument/completion', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: classReceiverSource,
        offset: classReceiverOffset,
        moduleType: 'standard',
    });

    console.log(`  -> ${classReceiver.items.length} member(s) after FineClass.`);
    check('a class name as receiver offers the class members', () => {
        assert.ok(
            classReceiver.items.some((item) => item.label === 'Describe'),
            'expected Describe among the members',
        );
        assert.ok(
            classReceiver.items.some((item) => item.label === 'Name'),
            'expected the Name property among the members',
        );
    });

    // didChange: the engine holds the live text, and a request carries an offset and nothing
    // else. The notification has no id and gets no answer; the pipe's order is the contract.
    const liveSource = GOOD_MODULE.replace('    n = 1', '    ThisWorkbook.');
    const liveDot = liveSource.indexOf('ThisWorkbook.') + 'ThisWorkbook.'.length;
    notify('textDocument/didChange', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: liveSource,
    });

    const offsetOnly = await call('textDocument/completion', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        offset: liveDot,
        moduleType: 'standard',
    });

    check('an offset-only completion answers from the live text', () => {
        assert.ok(
            offsetOnly.items.some((item) => item.label === 'Worksheets'),
            'expected Worksheets from the live dot',
        );
    });

    notify('textDocument/didChange', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        edits: [{ start: liveDot - 1, end: liveDot, text: '' }],
    });

    const afterEdit = await call('textDocument/completion', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        offset: liveDot - 1,
        moduleType: 'standard',
    });

    check('an edit notification moves the live text', () => {
        // The edit deleted the dot: an answer still offering members would prove the engine
        // held the old text.
        assert.ok(
            !afterEdit.items.some((item) => item.label === 'Worksheets'),
            'the dot is gone, so members must be too',
        );
    });

    // Hovers: the identifier under the cursor, described from the same project facts.
    const localHover = await call('textDocument/hover', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: GOOD_MODULE,
        offset: GOOD_MODULE.indexOf('n = 1'),
        moduleType: 'standard',
    });

    console.log(`  -> hover on the local: ${localHover.hover?.signature ?? '(none)'}`);
    check('hovering the local names its declaration', () => {
        assert.ok(localHover.hover, 'expected a hover');
        assert.ok(
            localHover.hover.signature.includes('n As Long'),
            `signature was '${localHover.hover.signature}'`,
        );
    });

    const globalHoverSource = GOOD_MODULE.replace('    n = 1', '    ThisWorkbook.Save');
    const globalHover = await call('textDocument/hover', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: globalHoverSource,
        offset: globalHoverSource.indexOf('ThisWorkbook') + 3,
        moduleType: 'standard',
    });

    console.log(`  -> hover on the global: ${globalHover.hover?.signature ?? '(none)'}`);
    check('hovering ThisWorkbook names the host global', () => {
        assert.ok(globalHover.hover, 'expected a hover');
        assert.ok(
            globalHover.hover.signature.includes('ThisWorkbook As Workbook'),
            `signature was '${globalHover.hover.signature}'`,
        );
    });

    const probeHoverSource = GOOD_MODULE.replace('    n = 1', '    Probe');
    const probeHover = await call('textDocument/hover', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: probeHoverSource,
        offset: probeHoverSource.indexOf('    Probe') + 6,
        moduleType: 'standard',
    });

    console.log(`  -> hover across modules: ${probeHover.hover?.signature ?? '(none)'}`);
    check('hovering a procedure from the other module names its home', () => {
        assert.ok(probeHover.hover, 'expected a hover');
        assert.ok(
            probeHover.hover.signature.includes('Sub Probe'),
            `signature was '${probeHover.hover.signature}'`,
        );
        assert.ok(
            probeHover.hover.details.some((detail) => detail.includes('BadModule')),
            `details were '${probeHover.hover.details.join('; ')}'`,
        );
    });

    const blankHover = await call('textDocument/hover', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: GOOD_MODULE,
        offset: GOOD_MODULE.indexOf('()') + 1,
        moduleType: 'standard',
    });

    check('hovering nothing answers null', () => assert.equal(blankHover.hover, null));

    // Signature help: the call tip inside an argument list.
    const runtimeCallSource = GOOD_MODULE.replace('    n = 1', '    MsgBox(');
    const runtimeTip = await call('textDocument/signatureHelp', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: runtimeCallSource,
        offset: runtimeCallSource.indexOf('MsgBox(') + 'MsgBox('.length,
        moduleType: 'standard',
    });

    console.log(`  -> call tip: ${runtimeTip.signature?.label ?? '(none)'}`);
    check('a runtime call shows its tip with the first parameter active', () => {
        assert.ok(runtimeTip.signature, 'expected a signature');
        assert.ok(
            runtimeTip.signature.label.includes('MsgBox'),
            `label was '${runtimeTip.signature.label}'`,
        );
        assert.ok(runtimeTip.signature.parameters.length > 0, 'expected parameters');
        assert.equal(runtimeTip.signature.activeParameter, 0);
    });

    const secondArgSource = GOOD_MODULE.replace('    n = 1', '    MsgBox "hi", ');
    const secondArgTip = await call('textDocument/signatureHelp', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: secondArgSource,
        offset: secondArgSource.indexOf(', ') + 2,
        moduleType: 'standard',
    });

    check('a parenless call advances the active parameter past the comma', () => {
        assert.ok(secondArgTip.signature, 'expected a signature');
        assert.equal(secondArgTip.signature.activeParameter, 1);
    });

    const noCallTip = await call('textDocument/signatureHelp', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: GOOD_MODULE,
        offset: GOOD_MODULE.indexOf('n = 1'),
        moduleType: 'standard',
    });

    check('outside any call there is no tip', () => assert.equal(noCallTip.signature, null));

    // Smart Enter: the block completion, header parens, and continuations the extension does.
    const applyEdits = (text, edits) =>
        [...edits]
            .sort((a, b) => b.start - a.start)
            .reduce(
                (out, edit) => out.slice(0, edit.start) + edit.text + out.slice(edit.end),
                text,
            );

    const subEnterSource = 'Option Explicit\r\n\r\nSub Test\r\n';
    const subEnter = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: subEnterSource,
        offset: subEnterSource.indexOf('Sub Test') + 'Sub Test'.length,
        moduleType: 'standard',
    });

    console.log(
        `  -> smart enter on Sub Test: ${subEnter.edits.length} edit(s), caret ${subEnter.caret}`,
    );
    check('Enter after Sub Test completes the parens and inserts End Sub', () => {
        const after = applyEdits(subEnterSource, subEnter.edits);
        assert.equal(after, 'Option Explicit\r\n\r\nSub Test()\r\n\r\n\t\r\n\r\nEnd Sub');
        assert.equal(
            after[subEnter.caret - 1],
            '\t',
            'caret should sit at the end of the body line',
        );
    });

    const withEnterSource = 'Sub Fine()\r\n    With Application\r\n\r\nEnd Sub\r\n';
    const withEnter = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: withEnterSource,
        offset: withEnterSource.indexOf('With Application') + 'With Application'.length,
        moduleType: 'standard',
    });

    check('Enter after With inserts End With and seeds the member dot', () => {
        const after = applyEdits(withEnterSource, withEnter.edits);
        assert.ok(after.includes('    End With'), `got: ${JSON.stringify(after)}`);
        assert.equal(after[withEnter.caret - 1], '.', 'caret should sit after the seeded dot');
    });

    const commentEnterSource = "' hello\r\n";
    const commentEnter = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: commentEnterSource,
        offset: commentEnterSource.indexOf("' hello") + "' hello".length,
        moduleType: 'standard',
    });

    check('Enter at the end of a comment continues the apostrophes', () => {
        assert.equal(commentEnter.edits.length, 1);
        assert.equal(commentEnter.edits[0].text, "' ");
    });

    const closedAheadSource = 'Sub Alpha\r\n\r\nEnd Sub\r\n';
    const closedAhead = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: closedAheadSource,
        offset: closedAheadSource.indexOf('Sub Alpha') + 'Sub Alpha'.length,
        moduleType: 'standard',
    });

    check('an already-closed block gets its parens and indent but no second closer', () => {
        const after = applyEdits(closedAheadSource, closedAhead.edits);
        assert.equal(after, 'Sub Alpha()\r\n\t\r\nEnd Sub\r\n');
    });

    const midlineSource = 'Sub Test\r\nleftover\r\n';
    const midline = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: midlineSource,
        offset: midlineSource.indexOf('Sub Test') + 'Sub Test'.length,
        moduleType: 'standard',
    });

    check('Enter that pushed text down owes nothing', () => assert.equal(midline.edits.length, 0));

    // Smart Enter regression tests: bare Next, one-word EndIf, nested For loops, and Next j, i.
    const bareNextSource = 'Sub LoopBare()\r\n    For i = 1 To 10\r\n\r\n    Next\r\nEnd Sub\r\n';
    const bareNext = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: bareNextSource,
        offset: bareNextSource.indexOf('For i = 1 To 10') + 'For i = 1 To 10'.length,
        moduleType: 'standard',
    });
    check('bare Next already closes For i = 1 To 10 without inserting a duplicate Next i', () => {
        const after = applyEdits(bareNextSource, bareNext.edits);
        assert.ok(
            !after.includes('Next i'),
            `unexpected duplicate closer: ${JSON.stringify(after)}`,
        );
    });

    const endIfSource = 'Sub CondOneWord()\r\n    If True Then\r\n\r\n    EndIf\r\nEnd Sub\r\n';
    const endIf = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: endIfSource,
        offset: endIfSource.indexOf('If True Then') + 'If True Then'.length,
        moduleType: 'standard',
    });
    check('one-word EndIf already closes If ... Then without inserting a duplicate End If', () => {
        const after = applyEdits(endIfSource, endIf.edits);
        assert.ok(
            !after.includes('End If'),
            `unexpected duplicate closer: ${JSON.stringify(after)}`,
        );
    });

    const nestedForSource =
        'Sub NestedFor()\r\n    For i = 1 To 10\r\n\r\n        For j = 1 To 5\r\n        Next j\r\nEnd Sub\r\n';
    const nestedFor = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: nestedForSource,
        offset: nestedForSource.indexOf('For i = 1 To 10') + 'For i = 1 To 10'.length,
        moduleType: 'standard',
    });
    check('outer For i wrapping closed inner For j still inserts Next i', () => {
        const after = applyEdits(nestedForSource, nestedFor.edits);
        assert.ok(
            after.includes('    Next i'),
            `expected outer Next i closer: ${JSON.stringify(after)}`,
        );
    });

    const multiNextSource =
        'Sub MultiNext()\r\n    For i = 1 To 10\r\n\r\n        For j = 1 To 5\r\n        Next j, i\r\nEnd Sub\r\n';
    const multiNext = await call('textDocument/smartEnter', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: multiNextSource,
        offset: multiNextSource.indexOf('For i = 1 To 10') + 'For i = 1 To 10'.length,
        moduleType: 'standard',
    });
    check(
        'multi-variable Next j, i closes both For loops without inserting a duplicate Next i',
        () => {
            const after = applyEdits(multiNextSource, multiNext.edits);
            assert.ok(
                !after.includes('    Next i'),
                `unexpected duplicate closer: ${JSON.stringify(after)}`,
            );
        },
    );

    // Canonical case: keywords respelled, identifiers matched to their declarations.
    const lowerLineSource = GOOD_MODULE.replace('    n = 1', '    dim m as long');
    const lowerLineStart = lowerLineSource.indexOf('    dim m as long');
    const lowerLine = await call('textDocument/canonicalCase', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: lowerLineSource,
        start: lowerLineStart,
        end: lowerLineStart + '    dim m as long'.length,
        moduleType: 'standard',
    });

    console.log(`  -> canonical case on the lower-case line: ${lowerLine.edits.length} edit(s)`);
    check('dim m as long recases to Dim m As Long', () => {
        assert.deepEqual(
            lowerLine.edits.map((edit) => edit.text),
            ['Dim', 'As', 'Long'],
        );
    });

    const runtimeCaseSource = GOOD_MODULE.replace('    n = 1', '    msgbox "hi"');
    const runtimeCaseEnd = runtimeCaseSource.indexOf('msgbox') + 'msgbox'.length;
    const runtimeCase = await call('textDocument/canonicalCase', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: runtimeCaseSource,
        start: runtimeCaseEnd,
        end: runtimeCaseEnd,
        single: true,
        moduleType: 'standard',
    });

    check('msgbox recases to MsgBox from the runtime surface', () => {
        assert.equal(runtimeCase.edits.length, 1);
        assert.equal(runtimeCase.edits[0].text, 'MsgBox');
    });

    const headerCaseSource = 'sub tester\r\n\r\nEnd Sub\r\n';
    const headerCase = await call('textDocument/canonicalCase', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: headerCaseSource,
        start: 0,
        end: 'sub tester'.length,
        completeHeader: true,
        moduleType: 'standard',
    });

    check('leaving a bare header recases it and completes the parens', () => {
        const after = applyEdits(headerCaseSource, headerCase.edits);
        assert.ok(after.startsWith('Sub tester()'), `got: ${JSON.stringify(after)}`);
    });

    const canonicalNoop = await call('textDocument/canonicalCase', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: GOOD_MODULE,
        start: GOOD_MODULE.indexOf('    Dim n As Long'),
        end: GOOD_MODULE.indexOf('    Dim n As Long') + '    Dim n As Long'.length,
        moduleType: 'standard',
    });

    check('an already-canonical line produces no edits', () =>
        assert.equal(canonicalNoop.edits.length, 0),
    );

    // Outline: the procedures under a module node, in declaration order, kinds spelled the way
    // the tree spells them.
    const seededOutline = await call('textDocument/outline', {
        projectId: 'Smoke',
        moduleName: 'FineClass',
    });

    console.log(
        `  -> outline of the seeded class: ${seededOutline.procedures.map((p) => `${p.kind} ${p.name}@${p.line}`).join(', ')}`,
    );
    check('the seeded class outlines its procedures in order', () => {
        assert.deepEqual(
            seededOutline.procedures.map((p) => `${p.kind} ${p.name}`),
            ['Sub Adopt', 'Property Get Name', 'Sub Describe'],
        );
        assert.ok(
            seededOutline.procedures.every((p) => p.line > 0),
            'expected 1-based lines',
        );
    });

    const liveOutline = await call('textDocument/outline', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: GOOD_MODULE.replace('Sub Fine()', 'Sub Renamed()'),
    });

    check('a live source outlines as it stands, not as it was seeded', () => {
        assert.deepEqual(
            liveOutline.procedures.map((p) => p.name),
            ['Renamed'],
        );
        assert.equal(liveOutline.procedures[0].line, 3);
    });

    const unknownOutline = await call('textDocument/outline', {
        projectId: 'Smoke',
        moduleName: 'NoSuchModule',
    });

    check('an unknown module outlines empty', () =>
        assert.equal(unknownOutline.procedures.length, 0),
    );

    // Loop iterator sync: renaming the For side renames the Next side.
    const loopSource =
        'Sub Fine()\r\n    For i = 1 To 3\r\n        n = 1\r\n    Next j\r\nEnd Sub\r\n';
    const loopSync = await call('textDocument/loopSync', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: loopSource,
        offset: loopSource.indexOf('For i') + 'For i'.length,
        moduleType: 'standard',
    });

    check('editing the For iterator renames its Next', () => {
        const after = applyEdits(loopSource, loopSync.edits);
        assert.ok(after.includes('Next i'), `got: ${JSON.stringify(after)}`);
    });

    // Quick fixes: resolved from the analyzer's own findings, which carry fix data the surface
    // never sees. Three mistakes, each with a different fix, in one module.
    const FIXABLE = [
        'Sub Broken()',
        // Collection's default member needs an index, so a bare Let cannot substitute for Set.
        // Range's parameterless default member permits Let and diagnoses uninitialized r instead.
        '    Dim r As New Collection',
        '    r = New Collection',
        '    Call Helper 1, 2',
        'End Sub',
        '',
    ].join('\r\n');

    await call('textDocument/diagnostics', {
        documentKey: 'Smoke/Fixable',
        projectId: 'Smoke',
        generation: 1,
        source: FIXABLE,
        moduleName: 'BadModule',
        moduleType: 'standard',
    });

    const wholeModule = await call('textDocument/codeAction', {
        projectId: 'Smoke',
        moduleName: 'BadModule',
        source: FIXABLE,
        moduleType: 'standard',
        start: 0,
        end: FIXABLE.length,
    });

    console.log(`  -> ${wholeModule.actions.length} quick fix(es) over the module:`);
    for (const action of wholeModule.actions) {
        console.log(`     "${action.title}" [${action.code}]`);
    }

    check('a missing Set is offered one', () => {
        const fix = wholeModule.actions.find((action) => action.code === 'set-required');
        assert.ok(fix, 'expected a set-required fix');
        assert.ok(
            applyEdits(FIXABLE, fix.edits).includes('Set r = New Collection'),
            'expected the fix to insert Set',
        );
    });

    check('a Call without parentheses is offered them', () => {
        const fix = wholeModule.actions.find(
            (action) =>
                action.code === 'call-requires-parens' && !action.title.startsWith('Suppress'),
        );
        assert.ok(fix, 'expected a call-requires-parens fix');
        assert.ok(
            applyEdits(FIXABLE, fix.edits).includes('Call Helper(1, 2)'),
            `got: ${JSON.stringify(applyEdits(FIXABLE, fix.edits))}`,
        );
    });

    check('a missing Option Explicit is offered one, and it is preferred', () => {
        const fix = wholeModule.actions.find((action) => action.title === 'Add Option Explicit');
        assert.ok(fix, 'expected an option-explicit-missing fix');
        assert.equal(fix.isPreferred, true);
    });

    check('every finding also offers to suppress itself', () => {
        assert.ok(
            wholeModule.actions.some((action) =>
                /^Suppress '.*\(set-required\)' on next line$/.test(action.title),
            ),
        );
    });

    // A caret rather than a selection: only the finding it sits in answers.
    const caret = FIXABLE.indexOf('r = New Collection') + 1;
    const atCaret = await call('textDocument/codeAction', {
        projectId: 'Smoke',
        moduleName: 'BadModule',
        source: FIXABLE,
        moduleType: 'standard',
        start: caret,
        end: caret,
    });

    check('a caret answers only the finding it sits in', () => {
        assert.ok(atCaret.actions.length > 0, 'expected fixes at the caret');
        assert.ok(
            atCaret.actions.every((action) => action.code === 'set-required'),
            `got codes: ${atCaret.actions.map((action) => action.code).join(', ')}`,
        );
    });

    // Text the diagnostics have never run against still gets fixes: a fix is an edit by offset,
    // so answering from findings made against older text would place it by arithmetic that has
    // stopped holding.
    const EDITED = FIXABLE.replace('Dim r As New Collection', 'Dim r As New Collection   ');
    const untouched = await call('textDocument/codeAction', {
        projectId: 'Smoke',
        moduleName: 'BadModule',
        source: EDITED,
        moduleType: 'standard',
        start: 0,
        end: EDITED.length,
    });

    check('never-analysed text is analysed rather than answered stale', () => {
        const fix = untouched.actions.find((action) => action.code === 'set-required');
        assert.ok(fix, 'expected a set-required fix against the edited text');
        assert.ok(
            applyEdits(EDITED, fix.edits).includes('Set r = New Collection'),
            `got: ${JSON.stringify(applyEdits(EDITED, fix.edits))}`,
        );
    });

    const clean = await call('textDocument/codeAction', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: GOOD_MODULE,
        moduleType: 'standard',
        start: 0,
        end: GOOD_MODULE.length,
    });

    check('code with nothing wrong offers no fixes', () => assert.equal(clean.actions.length, 0));

    // Semantic tokens: what a grammar cannot know. The class, the host global, and a local that
    // shadows a host global's name have to come out differently.
    const COLOURED = [
        'Option Explicit',
        '',
        'Sub Paint()',
        '    Dim maker As FineClass',
        '    Set maker = New FineClass',
        '    Application.Calculate',
        'End Sub',
        '',
    ].join('\r\n');

    const coloured = await call('textDocument/semanticTokens', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: COLOURED,
        moduleType: 'standard',
    });

    console.log(`  -> ${coloured.tokens.length} semantic token(s):`);
    for (const token of coloured.tokens) {
        console.log(
            `     ${token.type}${token.modifiers ? ` (${token.modifiers.join(',')})` : ''}` +
                ` ${JSON.stringify(COLOURED.slice(token.start, token.end))}`,
        );
    }

    check("the project's own class is coloured as a class", () => {
        const hits = coloured.tokens.filter(
            (token) => COLOURED.slice(token.start, token.end) === 'FineClass',
        );
        assert.equal(hits.length, 2, 'both mentions of FineClass');
        assert.ok(
            hits.every((token) => token.type === 'class'),
            `types were ${hits.map((token) => token.type).join(', ')}`,
        );
    });

    check('a host global is marked as one', () => {
        const hit = coloured.tokens.find(
            (token) => COLOURED.slice(token.start, token.end) === 'Application',
        );
        assert.ok(hit, 'expected Application');
        assert.equal(hit.type, 'variable');
        assert.deepEqual(hit.modifiers, ['defaultLibrary']);
    });

    check('tokens arrive in position order, which the surface encodes as deltas', () => {
        for (let i = 1; i < coloured.tokens.length; i++) {
            assert.ok(
                coloured.tokens[i].start >= coloured.tokens[i - 1].start,
                `token ${i} starts before token ${i - 1}`,
            );
        }
    });

    // A local declared with a host global's name is the developer's, not Excel's.
    const SHADOWED = COLOURED.replace('    Application.Calculate', '    Dim Application As Long');
    const shadowed = await call('textDocument/semanticTokens', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: SHADOWED,
        moduleType: 'standard',
    });

    check('a declaration of the same name stops it being a host global', () => {
        assert.ok(
            !shadowed.tokens.some(
                (token) =>
                    SHADOWED.slice(token.start, token.end) === 'Application' &&
                    token.modifiers?.includes('defaultLibrary'),
            ),
            'a shadowed name must not be marked as the host library',
        );
    });

    // Navigation: where a name is declared, and everywhere in THIS workbook it is used. The
    // workbook is the boundary — a second one holding the same names must not appear.
    const NAV_CALLER = [
        'Option Explicit',
        '',
        'Sub Drive()',
        '    Dim w As FineClass',
        '    Set w = New FineClass',
        '    w.Describe',
        '    Probe',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Elsewhere',
        generation: 1,
        modules: [{ moduleName: 'BadModule', source: BAD_MODULE, type: 'standard' }],
    });

    const memberDefinition = await call('textDocument/definition', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: NAV_CALLER,
        moduleType: 'standard',
        offset: NAV_CALLER.indexOf('w.Describe') + 4,
    });

    check('a class member reached through a receiver resolves to its own module', () => {
        assert.equal(memberDefinition.locations.length, 1);
        assert.equal(memberDefinition.locations[0].module, 'FineClass');
    });

    const typeDefinition = await call('textDocument/definition', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: NAV_CALLER,
        moduleType: 'standard',
        offset: NAV_CALLER.indexOf('As FineClass') + 4,
    });

    check('a type name resolves to the module that is the type', () => {
        assert.equal(typeDefinition.locations.length, 1);
        assert.equal(typeDefinition.locations[0].module, 'FineClass');
    });

    // GoodModule's caller exists only in unsaved text, which is the case that matters: an answer
    // computed from the seeded copy would miss the call and, once rename is built on it, would
    // leave that call behind.
    notify('textDocument/didChange', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: NAV_CALLER,
    });

    const uses = await call('textDocument/references', {
        projectId: 'Smoke',
        moduleName: 'BadModule',
        source: BAD_MODULE,
        moduleType: 'standard',
        offset: BAD_MODULE.indexOf('Sub Probe') + 5,
        includeDeclaration: true,
    });

    console.log(
        `  -> ${uses.locations.length} use(s) of Probe: ` +
            uses.locations
                .map((where) => `${where.module}:${where.line}:${where.column}`)
                .join(', '),
    );

    check('a procedure is found where it is declared and where it is called', () => {
        const modules = new Set(uses.locations.map((where) => where.module));
        assert.ok(modules.has('BadModule'), 'the declaration');
        assert.ok(modules.has('GoodModule'), 'the call from the other module, in unsaved text');
    });

    check('the other open workbook is not searched, though it holds the same module name', () => {
        // Elsewhere/BadModule declares Probe too. An answer naming it would be a rename waiting
        // to edit a workbook nobody asked about.
        assert.equal(
            uses.locations.filter((where) => where.module === 'BadModule').length,
            1,
            "exactly one BadModule, this project's",
        );
    });

    const withoutDeclaration = await call('textDocument/references', {
        projectId: 'Smoke',
        moduleName: 'BadModule',
        source: BAD_MODULE,
        moduleType: 'standard',
        offset: BAD_MODULE.indexOf('Sub Probe') + 5,
        includeDeclaration: false,
    });

    check('excluding the declaration drops exactly it', () =>
        assert.equal(withoutDeclaration.locations.length, uses.locations.length - 1),
    );

    // Every reference carries the line it sits on. The surface's own list renders TEXT rather
    // than editor models, and only a module with a tab open has a model — so sending the line is
    // what lets a use in a module nobody has opened be listed at all.
    check('every reference carries the line it sits on', () => {
        for (const where of uses.locations) {
            assert.ok(
                typeof where.preview === 'string' && where.preview.length > 0,
                `${where.module}:${where.line} came back with no line to show`,
            );
            assert.equal(where.preview, where.preview.trim(), 'the line is trimmed for a list');
        }
    });

    const nowhere = await call('textDocument/definition', {
        projectId: 'Smoke',
        moduleName: 'GoodModule',
        source: NAV_CALLER,
        moduleType: 'standard',
        offset: NAV_CALLER.indexOf('Option') + 2,
    });

    check('a keyword is not a symbol', () => assert.equal(nowhere.locations.length, 0));

    // Rename: the same set from every entry point.
    //
    // Asked at a qualified call, the member resolver answers with EVERY module declaring that
    // name, and a rename built straight on that went through all of them — renaming a procedure
    // in another module that merely shared a name (found live, 2026-08-06). Anchoring at the one
    // declaration is what fixed it, so the test that matters is that starting from a call site
    // and starting from the declaration reach exactly the same modules.
    const SHARED_A = [
        'Option Explicit',
        '',
        'Public Sub RunTotal()',
        '    Debug.Print "a"',
        'End Sub',
        '',
    ].join('\r\n');

    const SHARED_B = [
        'Option Explicit',
        '',
        'Public Sub RunTotal()',
        '    Debug.Print "b"',
        'End Sub',
        '',
    ].join('\r\n');

    const NAMES_A = [
        'Option Explicit',
        '',
        'Public Sub Test()',
        '    SharedA.RunTotal',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Shared',
        generation: 1,
        modules: [
            { moduleName: 'SharedA', source: SHARED_A, type: 'standard' },
            { moduleName: 'SharedB', source: SHARED_B, type: 'standard' },
            { moduleName: 'Names', source: NAMES_A, type: 'standard' },
        ],
    });

    const fromCall = await call('textDocument/rename', {
        projectId: 'Shared',
        moduleName: 'Names',
        source: NAMES_A,
        moduleType: 'standard',
        offset: NAMES_A.indexOf('SharedA.RunTotal') + 'SharedA.Run'.length,
        newName: 'RunTotalTest',
    });

    const fromDeclaration = await call('textDocument/rename', {
        projectId: 'Shared',
        moduleName: 'SharedA',
        source: SHARED_A,
        moduleType: 'standard',
        offset: SHARED_A.indexOf('Sub RunTotal') + 6,
        newName: 'RunTotalTest',
    });

    const touched = (answer) =>
        answer.modules
            .map((entry) => entry.module)
            .sort()
            .join(', ');
    console.log(`  -> from the call site: ${touched(fromCall)}`);
    console.log(`  -> from the declaration: ${touched(fromDeclaration)}`);

    check('a rename from a call site reaches the same modules as one from the declaration', () =>
        assert.equal(touched(fromCall), touched(fromDeclaration)),
    );

    check('a module that merely shares the name is not renamed', () => {
        assert.ok(
            !fromCall.modules.some((entry) => entry.module === 'SharedB'),
            'SharedB declares its own RunTotal and must be left alone',
        );
        assert.equal(touched(fromCall), 'Names, SharedA');
    });

    // Renaming a MODULE. Its name is not in its own text, so this is about what every other
    // module says: a qualifier reaching into it, and — for a class — a type naming it.
    const MOD_TARGET = ['Option Explicit', '', 'Public Sub Recalc()', 'End Sub', ''].join('\r\n');
    const MOD_CALLER = [
        'Option Explicit',
        '',
        'Sub Drive()',
        '    Target.Recalc',
        '    Dim k As Kind',
        '    Set k = New Kind',
        '    Debug.Print "Target is data"',
        '    TargetExtra.Thing',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Modules',
        generation: 1,
        modules: [
            { moduleName: 'Target', source: MOD_TARGET, type: 'standard' },
            { moduleName: 'Kind', source: 'Option Explicit\r\n', type: 'class' },
            { moduleName: 'TargetExtra', source: 'Option Explicit\r\n', type: 'standard' },
            { moduleName: 'Caller', source: MOD_CALLER, type: 'standard' },
        ],
    });

    const renamedModule = await call('workspace/renameModule', {
        projectId: 'Modules',
        moduleName: 'Target',
        newName: 'Utils',
    });

    const callerAfter =
        renamedModule.modules.find((entry) => entry.module === 'Caller')?.source ?? '';
    console.log(`  -> renaming a module rewrote ${renamedModule.modules.length} other module(s)`);

    check('a qualified call into the module follows it', () =>
        assert.ok(callerAfter.includes('Utils.Recalc'), callerAfter),
    );

    check('the name inside a string literal is left alone', () =>
        assert.ok(
            callerAfter.includes('"Target is data"'),
            'a module name in a string is data, not a reference',
        ),
    );

    check('another module that merely starts with the name is left alone', () =>
        assert.ok(callerAfter.includes('TargetExtra.Thing'), callerAfter),
    );

    const renamedClass = await call('workspace/renameModule', {
        projectId: 'Modules',
        moduleName: 'Kind',
        newName: 'Sort',
    });

    check('a class module is followed by As and New as well', () => {
        const after = renamedClass.modules.find((entry) => entry.module === 'Caller')?.source ?? '';
        assert.ok(after.includes('As Sort'), after);
        assert.ok(after.includes('New Sort'), after);
    });

    for (const [what, name, expected] of [
        ['a name already taken', 'Kind', 'already has a module'],
        ['a name that is not an identifier', '9Bad', 'is not a VBA name'],
        ['a keyword', 'Next', 'is a VBA keyword'],
        ['the name it already has', 'Target', 'already its name'],
    ]) {
        const refused = await call('workspace/renameModule', {
            projectId: 'Modules',
            moduleName: 'Target',
            newName: name,
        });

        check(`renaming to ${what} is refused`, () => {
            assert.equal(refused.modules.length, 0);
            assert.ok(refused.refused?.includes(expected), refused.refused);
        });
    }

    const noSuchModule = await call('workspace/renameModule', {
        projectId: 'Modules',
        moduleName: 'NeverSeeded',
        newName: 'Fine',
    });

    // The symbol assembly invents a module it has not been seeded with, so that one opened before
    // the first seed still answers. A rename must not ride that and quietly rename nothing.
    check('renaming a module the workbook does not have is refused', () =>
        assert.ok(noSuchModule.refused?.includes('not a module'), noSuchModule.refused),
    );

    // Both entry points reach the same operation. The explorer asks by name; renaming the
    // qualifier in code asks by offset, and a module's name is not a symbol, so that path used to
    // refuse. Pinned as a property because the equivalent gap in symbol rename was only found
    // once a developer used the entry point no probe had tried (2026-08-06).
    const fromCode = await call('textDocument/rename', {
        projectId: 'Modules',
        moduleName: 'Caller',
        source: MOD_CALLER,
        moduleType: 'standard',
        offset: MOD_CALLER.indexOf('Target.Recalc') + 3,
        newName: 'Utils',
    });

    check('renaming a module from a qualifier in code is a module rename', () => {
        assert.equal(fromCode.module, 'Target', 'the engine must say which component to rename');
        assert.equal(fromCode.modules.length, renamedModule.modules.length);
        assert.deepEqual(
            fromCode.modules.map((entry) => entry.module).sort(),
            renamedModule.modules.map((entry) => entry.module).sort(),
            'the explorer and the code entry must reach the same modules',
        );
    });

    // Six ways a rename was wrong, each found by asking it something it had not been asked before
    // (2026-08-07). Pinned as properties rather than as the examples they were found with.
    const LOG_MODULE = [
        'Option Explicit',
        '',
        'Public Sub Write(ByVal text As String)',
        'End Sub',
        '',
    ].join('\r\n');
    const HAS_LOCAL_LOG = [
        'Option Explicit',
        '',
        'Public Sub Work()',
        '    Dim Log As String',
        '    Log = "started"',
        'End Sub',
        '',
    ].join('\r\n');
    const CALLS_LOG = [
        'Option Explicit',
        '',
        'Public Sub Other()',
        '    Log.Write "hello"',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Shadowed',
        generation: 1,
        modules: [
            { moduleName: 'Log', source: LOG_MODULE, type: 'standard' },
            { moduleName: 'Worker', source: HAS_LOCAL_LOG, type: 'standard' },
            { moduleName: 'Caller', source: CALLS_LOG, type: 'standard' },
        ],
    });

    // A workbook with modules called Log, Config or Data has LOCALS called Log, Config and Data.
    // Asking whether the word names a module, and asking it first, renamed the module and left
    // the variable the developer had selected untouched.
    const localNamedLikeModule = await call('textDocument/rename', {
        projectId: 'Shadowed',
        moduleName: 'Worker',
        source: HAS_LOCAL_LOG,
        moduleType: 'standard',
        offset: HAS_LOCAL_LOG.indexOf('    Log = "started"') + 4,
        newName: 'Journal',
    });

    check('a local that shares a module name is renamed as a variable, not as the module', () => {
        assert.equal(localNamedLikeModule.module, undefined, 'no component should be renamed');
        assert.deepEqual(
            localNamedLikeModule.modules.map((entry) => entry.module),
            ['Worker'],
            'only the module holding the local should change',
        );
    });

    // And the qualifier still is a module rename, so the fix did not cost the feature.
    const qualifierIsStillTheModule = await call('textDocument/rename', {
        projectId: 'Shadowed',
        moduleName: 'Caller',
        source: CALLS_LOG,
        moduleType: 'standard',
        offset: CALLS_LOG.indexOf('    Log.Write') + 5,
        newName: 'Journal',
    });

    check('a module named as a qualifier is still renamed as the module', () =>
        assert.equal(qualifierIsStillTheModule.module, 'Log'),
    );

    // A name the scope already holds. Nothing checked, and renaming Alpha to Beta beside an
    // existing Beta produced two of them in one module: a project that no longer compiles,
    // reported as a rename that worked.
    const TWO_PROCEDURES = [
        'Option Explicit',
        '',
        'Public Sub Alpha()',
        'End Sub',
        '',
        'Public Sub Beta()',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Taken',
        generation: 1,
        modules: [{ moduleName: 'Both', source: TWO_PROCEDURES, type: 'standard' }],
    });

    const ontoTakenName = await call('textDocument/rename', {
        projectId: 'Taken',
        moduleName: 'Both',
        source: TWO_PROCEDURES,
        moduleType: 'standard',
        offset: TWO_PROCEDURES.indexOf('Public Sub Alpha') + 'Public Sub Al'.length,
        newName: 'Beta',
    });

    check('renaming onto a name the scope already holds is refused', () => {
        assert.ok(ontoTakenName.refused, 'expected a refusal');
        assert.equal(ontoTakenName.modules.length, 0, 'nothing should be rewritten');
    });

    // REM is a comment too. Only the apostrophe was known, so a module's name inside a REM line
    // was rewritten as though it were a reference — the same mistake as the full stop below.
    const HELPERS = ['Option Explicit', '', 'Public Sub Recalculate()', 'End Sub', ''].join('\r\n');
    const REM_AND_CONTINUATION = [
        'Option Explicit',
        '',
        'Public Sub Uses()',
        '    Helpers _',
        '        .Recalculate',
        'End Sub',
        '',
        'REM Helpers.Recalculate is described here',
        'Dim REMainder As Long',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Prose',
        generation: 1,
        modules: [
            { moduleName: 'Helpers', source: HELPERS, type: 'standard' },
            { moduleName: 'Prose', source: REM_AND_CONTINUATION, type: 'standard' },
        ],
    });

    const remRename = await call('workspace/renameModule', {
        projectId: 'Prose',
        moduleName: 'Helpers',
        newName: 'Aides',
    });

    const proseAfter = remRename.modules.find((entry) => entry.module === 'Prose')?.source ?? '';

    check('a module name in a REM comment is prose', () =>
        assert.ok(proseAfter.includes('REM Helpers.Recalculate'), 'the REM line must not change'),
    );

    check('REMainder is a name, not a comment', () =>
        assert.ok(
            proseAfter.includes('Dim REMainder As Long'),
            'the declaration after it must survive',
        ),
    );

    // A line continuation is whitespace to VBA, so `Helpers _` and `.Recalculate` on the next line
    // are one qualified call. Skipping it left a caller pointing at a module that no longer exists.
    check('a qualified call split over a line continuation is renamed', () =>
        assert.ok(
            proseAfter.includes('Aides _'),
            `expected the continuation call to follow: ${proseAfter}`,
        ),
    );

    // A procedure of the same name SHADOWS a module for a qualified call into it — measured
    // against a live host in a workbook of its own, because the rename fixture deliberately does
    // not compile and every Run against it fails for a reason of its own.
    const SHADOWING_CALLER = [
        'Option Explicit',
        '',
        'Public Sub Aides()',
        'End Sub',
        '',
        'Public Sub CallsIt()',
        '    Helpers.Recalculate',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Shadowing',
        generation: 1,
        modules: [
            { moduleName: 'Helpers', source: HELPERS, type: 'standard' },
            { moduleName: 'Other', source: SHADOWING_CALLER, type: 'standard' },
        ],
    });

    const wouldBeShadowed = await call('workspace/renameModule', {
        projectId: 'Shadowing',
        moduleName: 'Helpers',
        newName: 'Aides',
    });

    check('a module rename that a procedure would shadow is refused', () =>
        assert.ok(wouldBeShadowed.refused, 'expected a refusal'),
    );

    const notShadowed = await call('workspace/renameModule', {
        projectId: 'Shadowing',
        moduleName: 'Helpers',
        newName: 'Assistants',
    });

    check('a module rename nothing shadows still goes through', () => {
        assert.ok(!notShadowed.refused, `unexpected refusal: ${notShadowed.refused}`);
        assert.deepEqual(
            notShadowed.modules.map((entry) => entry.module),
            ['Other'],
        );
    });

    // What a rename LEFT ALONE is meant to be the calls nobody can decide between. It was every
    // occurrence of the word, including inside strings and comments — a list of nothing to decide.
    const PROSE_AND_STRINGS = [
        'Option Explicit',
        '',
        'Public Sub Ping()',
        '    Debug.Print "the word Ping in a string"',
        'End Sub',
        '',
        "' Ping in a comment",
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Ambiguity',
        generation: 1,
        modules: [{ moduleName: 'Solo', source: PROSE_AND_STRINGS, type: 'standard' }],
    });

    const soleDefinition = await call('textDocument/rename', {
        projectId: 'Ambiguity',
        moduleName: 'Solo',
        source: PROSE_AND_STRINGS,
        moduleType: 'standard',
        offset: PROSE_AND_STRINGS.indexOf('Public Sub Ping') + 'Public Sub Pi'.length,
        newName: 'Pong',
    });

    check('nothing is reported as ambiguous when nothing is', () =>
        assert.deepEqual(
            soleDefinition.ambiguous ?? [],
            [],
            'a name in a string or a comment is not a call to decide about',
        ),
    );

    // Renaming an INTERFACE, and the classes that implement it. VBA names an implemented member
    // `Interface_Member`, so that prefix is part of the contract: rename the interface and leave
    // the prefix and the class stops implementing anything, which the compiler notices.
    const SHAPE = ['Option Explicit', '', 'Public Sub Draw()', 'End Sub', ''].join('\r\n');
    const CIRCLE = [
        'Option Explicit',
        '',
        'Implements IShape',
        '',
        'Private Sub IShape_Draw()',
        'End Sub',
        '',
    ].join('\r\n');
    const SHAPE_USER = [
        'Option Explicit',
        '',
        'Sub Go()',
        '    Dim s As IShape',
        '    Set s = New Circle',
        '    IShapeCounter = 1',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Shapes',
        generation: 1,
        modules: [
            { moduleName: 'IShape', source: SHAPE, type: 'class' },
            { moduleName: 'Circle', source: CIRCLE, type: 'class' },
            { moduleName: 'ShapeUser', source: SHAPE_USER, type: 'standard' },
        ],
    });

    const renamedInterface = await call('workspace/renameModule', {
        projectId: 'Shapes',
        moduleName: 'IShape',
        newName: 'IDrawable',
    });

    const circleAfter =
        renamedInterface.modules.find((entry) => entry.module === 'Circle')?.source ?? '';
    const userAfter =
        renamedInterface.modules.find((entry) => entry.module === 'ShapeUser')?.source ?? '';

    check('the Implements statement follows the interface', () =>
        assert.ok(circleAfter.includes('Implements IDrawable'), circleAfter),
    );

    check('an implemented member keeps its interface prefix', () =>
        assert.ok(
            circleAfter.includes('Private Sub IDrawable_Draw()'),
            'the Interface_Member prefix is the contract, not a coincidence',
        ),
    );

    check('a declared variable of the interface type follows it', () =>
        assert.ok(userAfter.includes('As IDrawable'), userAfter),
    );

    check('an unrelated name that merely starts with the interface is left alone', () =>
        assert.ok(
            userAfter.includes('IShapeCounter = 1'),
            'IShapeCounter is its own name in a module that implements nothing',
        ),
    );

    // A comment ending in a full stop looked like a qualified reference, so one word of a
    // sentence was rewritten and the two beside it were not (found by the fixture, 2026-08-06).
    const PROSE = [
        'Option Explicit',
        '',
        'Sub Note()',
        "    ' A comment about Widget, IShape, and Helpers.",
        '    Debug.Print "Widget. IShape. Helpers."',
        '    Dim w As Widget',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Prose',
        generation: 1,
        modules: [
            { moduleName: 'Widget', source: 'Option Explicit\r\n', type: 'class' },
            { moduleName: 'Notes', source: PROSE, type: 'standard' },
        ],
    });

    const proseRename = await call('workspace/renameModule', {
        projectId: 'Prose',
        moduleName: 'Widget',
        newName: 'Gadget',
    });

    const notesAfter = proseRename.modules.find((entry) => entry.module === 'Notes')?.source ?? '';

    check('a name in a comment is prose, even ending in a full stop', () =>
        assert.ok(notesAfter.includes('about Widget, IShape, and Helpers.'), notesAfter),
    );

    check('a name in a string is data, even ending in a full stop', () =>
        assert.ok(notesAfter.includes('"Widget. IShape. Helpers."'), notesAfter),
    );

    check('the declaration beside them still follows', () =>
        assert.ok(notesAfter.includes('Dim w As Gadget'), notesAfter),
    );

    // Recasing a procedure, renaming a class from As Widget, renaming a UDT/Enum, type references
    // ignoring prose/locals, and local rename producing zero false ambiguous entries.
    const NAV_REG_A = [
        'Option Explicit',
        'Public Type Status',
        '    Code As Long',
        'End Type',
        'Public Sub doWork()',
        '    Dim i As Long',
        '    Dim s As Status',
        '    Dim w As Widget',
        '    i = 1',
        '    Debug.Print s.Code, i',
        'End Sub',
        'Public Sub Other()',
        '    Dim i As Long',
        '    Dim Status As Long',
        "    ' Status in a comment",
        '    Debug.Print "Status in a string", Status, i',
        'End Sub',
    ].join('\r\n');
    const NAV_REG_WIDGET = ['Option Explicit', 'Public Sub Ping()', 'End Sub'].join('\r\n');

    await call('project/open', {
        projectId: 'NavReg',
        generation: 1,
        modules: [
            { moduleName: 'Main', source: NAV_REG_A, type: 'standard' },
            { moduleName: 'Widget', source: NAV_REG_WIDGET, type: 'class' },
        ],
    });

    const recased = await call('textDocument/rename', {
        projectId: 'NavReg',
        moduleName: 'Main',
        source: NAV_REG_A,
        moduleType: 'standard',
        offset: NAV_REG_A.indexOf('doWork') + 2,
        newName: 'DoWork',
    });
    check('recasing an identifier succeeds instead of colliding with itself', () =>
        assert.ok(
            !recased.refused && recased.modules[0]?.source.includes('Public Sub DoWork()'),
            JSON.stringify(recased),
        ),
    );

    const classFromAs = await call('textDocument/rename', {
        projectId: 'NavReg',
        moduleName: 'Main',
        source: NAV_REG_A,
        moduleType: 'standard',
        offset: NAV_REG_A.indexOf('As Widget') + 4,
        newName: 'Gadget',
    });
    check('renaming a class module from As Widget delegates to module rename', () =>
        assert.ok(
            !classFromAs.refused &&
                classFromAs.module === 'Widget' &&
                classFromAs.modules[0]?.source.includes('Dim w As Gadget'),
            JSON.stringify(classFromAs),
        ),
    );

    const typeRefs = await call('textDocument/references', {
        projectId: 'NavReg',
        moduleName: 'Main',
        source: NAV_REG_A,
        moduleType: 'standard',
        offset: NAV_REG_A.indexOf('As Status') + 4,
        includeDeclaration: true,
    });
    check(
        'type references find declaration and As Status without matching comments, strings, or locals',
        () =>
            assert.equal((typeRefs.locations ?? []).length, 2, JSON.stringify(typeRefs.locations)),
    );

    const typeRenamed = await call('textDocument/rename', {
        projectId: 'NavReg',
        moduleName: 'Main',
        source: NAV_REG_A,
        moduleType: 'standard',
        offset: NAV_REG_A.indexOf('Public Type Status') + 'Public Type St'.length,
        newName: 'RowStatus',
    });
    const mainAfterType = typeRenamed.modules?.find((m) => m.module === 'Main')?.source ?? '';
    check(
        'renaming a UDT updates both Public Type and As usages without touching unrelated locals',
        () =>
            assert.ok(
                !typeRenamed.refused &&
                    mainAfterType.includes('Public Type RowStatus') &&
                    mainAfterType.includes('Dim s As RowStatus') &&
                    mainAfterType.includes('Dim Status As Long'),
                mainAfterType,
            ),
    );

    const localRenamed = await call('textDocument/rename', {
        projectId: 'NavReg',
        moduleName: 'Main',
        source: NAV_REG_A,
        moduleType: 'standard',
        offset: NAV_REG_A.indexOf('Dim i As Long') + 4,
        newName: 'idx',
    });
    check(
        'renaming a local variable reports no false ambiguous sites for unrelated same-named locals',
        () =>
            assert.deepEqual(
                localRenamed.ambiguous ?? [],
                [],
                JSON.stringify(localRenamed.ambiguous),
            ),
    );

    // Cross-module Public variable resolves via projectSymbols for completion, hover, signature help, and canonical casing.
    const EXPORTED_WIDGET_CLASS = [
        'Option Explicit',
        '',
        'Public Sub LaunchRocket(ByVal thrust As Long)',
        'End Sub',
        '',
    ].join('\r\n');
    const EXPORTED_GLOBALS = ['Option Explicit', 'Public gWidget As RocketClass', ''].join('\r\n');
    const EXPORTED_CALLER = [
        'Option Explicit',
        'Public Sub Run()',
        '    gWidget.LaunchRocket 5',
        'End Sub',
        '',
    ].join('\r\n');
    const OPENED_WITH_FORM = await call('project/open', {
        projectId: 'CrossSymbols',
        generation: 1,
        modules: [
            { moduleName: 'RocketClass', source: EXPORTED_WIDGET_CLASS, type: 'class' },
            { moduleName: 'GlobalsMod', source: EXPORTED_GLOBALS, type: 'standard' },
            { moduleName: 'CallerMod', source: EXPORTED_CALLER, type: 'standard' },
            { moduleName: 'EntryDialog', source: 'Option Explicit\r\nSub \r\n', type: 'userform' },
        ],
    });
    check(
        'project words include UserForm modules in types and omit unnamed partial procedures',
        () => {
            assert.ok(
                OPENED_WITH_FORM.types.includes('EntryDialog'),
                JSON.stringify(OPENED_WITH_FORM),
            );
            assert.ok(!OPENED_WITH_FORM.procedures.includes(''), JSON.stringify(OPENED_WITH_FORM));
        },
    );
    const partialOutline = await call('textDocument/outline', {
        projectId: 'CrossSymbols',
        moduleName: 'EntryDialog',
        source: 'Option Explicit\r\nSub \r\n',
    });
    check('outline omits unnamed partial procedures', () =>
        assert.deepEqual(partialOutline.procedures ?? [], [], JSON.stringify(partialOutline)),
    );

    const crossCompleteSrc = EXPORTED_CALLER.replace('gWidget.LaunchRocket 5', 'gWidget.');
    const crossMembers = await call('textDocument/completion', {
        projectId: 'CrossSymbols',
        moduleName: 'CallerMod',
        source: crossCompleteSrc,
        offset: crossCompleteSrc.indexOf('gWidget.') + 'gWidget.'.length,
        moduleType: 'standard',
    });
    check('member completion resolves cross-module Public variable via projectSymbols', () =>
        assert.ok(
            crossMembers.items.some((item) => item.label === 'LaunchRocket'),
            JSON.stringify(crossMembers.items.slice(0, 10)),
        ),
    );

    const crossHover = await call('textDocument/hover', {
        projectId: 'CrossSymbols',
        moduleName: 'CallerMod',
        source: EXPORTED_CALLER,
        offset: EXPORTED_CALLER.indexOf('LaunchRocket') + 4,
        moduleType: 'standard',
    });
    check('hover resolves member on cross-module Public variable via projectSymbols', () =>
        assert.ok(
            crossHover.hover?.signature?.includes('LaunchRocket'),
            JSON.stringify(crossHover),
        ),
    );

    const crossSig = await call('textDocument/signatureHelp', {
        projectId: 'CrossSymbols',
        moduleName: 'CallerMod',
        source: EXPORTED_CALLER,
        offset: EXPORTED_CALLER.indexOf('LaunchRocket ') + 'LaunchRocket '.length,
        moduleType: 'standard',
    });
    check('signature help resolves member on cross-module Public variable via projectSymbols', () =>
        assert.ok(crossSig.signature?.label?.includes('LaunchRocket'), JSON.stringify(crossSig)),
    );

    const lowerCaseCross = EXPORTED_CALLER.replace(
        'gWidget.LaunchRocket 5',
        'gWidget.launchrocket 5',
    );
    const crossCaseStart = lowerCaseCross.indexOf('    gWidget.launchrocket');
    const crossCaseEnd = lowerCaseCross.indexOf('\r\n', crossCaseStart);
    const crossCase = await call('textDocument/canonicalCase', {
        projectId: 'CrossSymbols',
        moduleName: 'CallerMod',
        source: lowerCaseCross,
        start: crossCaseStart,
        end: crossCaseEnd,
        moduleType: 'standard',
    });
    check(
        'canonical casing resolves member on cross-module Public variable via projectSymbols',
        () =>
            assert.ok(
                (crossCase.edits ?? []).some((e) => e.text === 'LaunchRocket'),
                JSON.stringify(crossCase),
            ),
    );

    // Read-write Property Get/Let rename must anchor cleanly instead of refusing as ambiguous.
    const PROP_CLASS = [
        'Option Explicit',
        'Private mValue As Long',
        'Public Property Get Amount() As Long',
        '    Amount = mValue',
        'End Property',
        'Public Property Let Amount(ByVal v As Long)',
        '    mValue = v',
        'End Property',
        '',
    ].join('\r\n');
    const PROP_CALLER = [
        'Option Explicit',
        'Public Sub UseProp()',
        '    Dim c As New PropBag',
        '    c.Amount = 42',
        '    Debug.Print c.Amount',
        'End Sub',
        '',
    ].join('\r\n');
    await call('project/open', {
        projectId: 'PropRename',
        generation: 1,
        modules: [
            { moduleName: 'PropBag', source: PROP_CLASS, type: 'class' },
            { moduleName: 'PropCaller', source: PROP_CALLER, type: 'standard' },
        ],
    });
    const renamedProp = await call('textDocument/rename', {
        projectId: 'PropRename',
        moduleName: 'PropBag',
        source: PROP_CLASS,
        offset: PROP_CLASS.indexOf('Property Get Amount') + 'Property Get '.length + 2,
        newName: 'Total',
    });
    check('renaming a read-write Property Get/Let succeeds across accessors and callers', () => {
        assert.equal(renamedProp.refused, undefined, JSON.stringify(renamedProp));
        const bagAfter = renamedProp.modules.find((m) => m.module === 'PropBag')?.source ?? '';
        const callerAfter =
            renamedProp.modules.find((m) => m.module === 'PropCaller')?.source ?? '';
        assert.ok(bagAfter.includes('Property Get Total()'), bagAfter);
        assert.ok(bagAfter.includes('Property Let Total('), bagAfter);
        assert.ok(callerAfter.includes('c.Total = 42'), callerAfter);
        assert.ok(callerAfter.includes('Debug.Print c.Total'), callerAfter);
    });

    // Renaming a GoTo line label must be refused and never rename an unrelated Public Sub.
    const LABEL_MOD = [
        'Option Explicit',
        'Public Sub Work()',
        '    GoTo Done',
        'Done:',
        '    Exit Sub',
        'End Sub',
        '',
    ].join('\r\n');
    const OTHER_DONE = ['Option Explicit', 'Public Sub Done()', 'End Sub', ''].join('\r\n');
    await call('project/open', {
        projectId: 'LabelRename',
        generation: 1,
        modules: [
            { moduleName: 'LabelMod', source: LABEL_MOD, type: 'standard' },
            { moduleName: 'OtherDone', source: OTHER_DONE, type: 'standard' },
        ],
    });
    const labelRefRename = await call('textDocument/rename', {
        projectId: 'LabelRename',
        moduleName: 'LabelMod',
        source: LABEL_MOD,
        offset: LABEL_MOD.indexOf('GoTo Done') + 'GoTo '.length + 1,
        newName: 'Finished',
    });
    const labelDeclRename = await call('textDocument/rename', {
        projectId: 'LabelRename',
        moduleName: 'LabelMod',
        source: LABEL_MOD,
        offset: LABEL_MOD.indexOf('Done:') + 1,
        newName: 'Finished',
    });
    check('renaming a GoTo line label refuses instead of renaming an unrelated Public Sub', () => {
        assert.ok(labelRefRename.refused?.includes('label'), JSON.stringify(labelRefRename));
        assert.equal(labelRefRename.modules.length, 0);
        assert.ok(labelDeclRename.refused?.includes('label'), JSON.stringify(labelDeclRename));
        assert.equal(labelDeclRename.modules.length, 0);
    });

    // Module rename edge cases: dotted member access, shadowed locals, TypeOf Is, and interface members.
    const DATA_CLASS = ['Option Explicit', 'Public Sub Ping()', 'End Sub', ''].join('\r\n');
    const DATA_IMPL = [
        'Option Explicit',
        "Implements Data ' comment on implements line",
        'Private Data_cache As Long',
        'Private Sub Data_Ping()',
        '    Data_cache = 1',
        'End Sub',
        'Public Sub Check(ByVal order As Object)',
        '    Dim x As Long',
        '    x = order.Data.Value',
        '    If TypeOf order Is Data Then',
        '        Data.Ping',
        '    End If',
        'End Sub',
        'Public Sub Shadowed()',
        '    Dim Data As Object',
        '    Data.Ping',
        'End Sub',
        '',
    ].join('\r\n');
    await call('project/open', {
        projectId: 'ModuleRenamePrecision',
        generation: 1,
        modules: [
            { moduleName: 'Data', source: DATA_CLASS, type: 'class' },
            { moduleName: 'DataImpl', source: DATA_IMPL, type: 'class' },
        ],
    });
    const renamedData = await call('workspace/renameModule', {
        projectId: 'ModuleRenamePrecision',
        moduleName: 'Data',
        newName: 'Record',
    });
    const implAfter = renamedData.modules.find((m) => m.module === 'DataImpl')?.source ?? '';
    check(
        'module rename handles Implements comments, TypeOf Is, dotted members, shadowed locals, and non-proc prefixes',
        () => {
            assert.equal(renamedData.refused, undefined, JSON.stringify(renamedData));
            assert.ok(implAfter.includes('Implements Record'), implAfter);
            assert.ok(implAfter.includes('Private Sub Record_Ping()'), implAfter);
            assert.ok(implAfter.includes('Private Data_cache As Long'), implAfter);
            assert.ok(implAfter.includes('Data_cache = 1'), implAfter);
            assert.ok(implAfter.includes('x = order.Data.Value'), implAfter);
            assert.ok(implAfter.includes('If TypeOf order Is Record Then'), implAfter);
            assert.ok(implAfter.includes('Record.Ping'), implAfter);
            assert.ok(implAfter.includes('Dim Data As Object\r\n    Data.Ping'), implAfter);
        },
    );

    // Qualified type definition (`As TypesMod.MyPoint`) resolves and type references include preview text.
    const TYPES_MOD = [
        'Option Explicit',
        'Public Type MyPoint',
        '    X As Long',
        'End Type',
        '',
    ].join('\r\n');
    const TYPES_USER = [
        'Option Explicit',
        'Public Sub Plot()',
        '    Dim p As TypesMod.MyPoint',
        'End Sub',
        '',
    ].join('\r\n');
    await call('project/open', {
        projectId: 'QualTypeDef',
        generation: 1,
        modules: [
            { moduleName: 'TypesMod', source: TYPES_MOD, type: 'standard' },
            { moduleName: 'TypesUser', source: TYPES_USER, type: 'standard' },
        ],
    });
    const qualTypeDef = await call('textDocument/definition', {
        projectId: 'QualTypeDef',
        moduleName: 'TypesUser',
        source: TYPES_USER,
        offset: TYPES_USER.indexOf('MyPoint') + 2,
    });
    const qualTypeRefs = await call('textDocument/references', {
        projectId: 'QualTypeDef',
        moduleName: 'TypesUser',
        source: TYPES_USER,
        offset: TYPES_USER.indexOf('MyPoint') + 2,
        includeDeclaration: true,
    });
    check(
        'qualified type reference resolves to its Type declaration and references include previews',
        () => {
            assert.equal(qualTypeDef.locations.length, 1, JSON.stringify(qualTypeDef));
            assert.equal(qualTypeDef.locations[0].module, 'TypesMod');
            assert.equal(qualTypeDef.locations[0].line, 2);
            assert.ok(qualTypeRefs.locations.length >= 2, JSON.stringify(qualTypeRefs));
            assert.ok(
                qualTypeRefs.locations.every(
                    (loc) => typeof loc.preview === 'string' && loc.preview.length > 0,
                ),
                JSON.stringify(qualTypeRefs),
            );
        },
    );

    // Wave 4 rename regressions: project-qualified Implements/As, bare default-instance module
    // references (`Load EntryForm`), and UDT field / Type collision guards.
    const W4_IFACE = ['Option Explicit', 'Public Sub Save()', 'End Sub', ''].join('\r\n');
    const W4_IMPL = [
        'Option Explicit',
        'Implements VBAProject.IStore',
        'Private Sub IStore_Save()',
        'End Sub',
        'Public Sub UseIt()',
        '    Dim s As VBAProject.IStore',
        '    Dim s2 As _',
        '        IStore',
        '    Load EntryForm',
        '    Unload EntryForm',
        'End Sub',
        '',
    ].join('\r\n');
    const W4_FORM = ['Option Explicit', ''].join('\r\n');
    const W4_UDT = [
        'Option Explicit',
        'Public Type Coord',
        '    X As Long',
        '    Y As Long',
        'End Type',
        'Public Type OtherType',
        '    Z As Long',
        'End Type',
        '',
    ].join('\r\n');
    await call('project/open', {
        projectId: 'Wave4Rename',
        generation: 1,
        modules: [
            { moduleName: 'IStore', source: W4_IFACE, type: 'class' },
            { moduleName: 'StoreImpl', source: W4_IMPL, type: 'class' },
            { moduleName: 'EntryForm', source: W4_FORM, type: 'userform', predeclaredId: true },
            { moduleName: 'Geo', source: W4_UDT, type: 'standard' },
        ],
    });

    const renamedQualIface = await call('workspace/renameModule', {
        projectId: 'Wave4Rename',
        moduleName: 'IStore',
        newName: 'IRepo',
    });
    const implQualAfter =
        renamedQualIface.modules.find((m) => m.module === 'StoreImpl')?.source ?? '';
    check('module rename rewrites project-qualified Implements/As and continued As', () => {
        assert.equal(renamedQualIface.refused, undefined, JSON.stringify(renamedQualIface));
        assert.ok(implQualAfter.includes('Implements VBAProject.IRepo'), implQualAfter);
        assert.ok(implQualAfter.includes('Dim s As VBAProject.IRepo'), implQualAfter);
        assert.ok(implQualAfter.includes('Dim s2 As _\r\n        IRepo'), implQualAfter);
        assert.ok(implQualAfter.includes('Private Sub IRepo_Save()'), implQualAfter);
    });

    const renamedBareForm = await call('textDocument/rename', {
        projectId: 'Wave4Rename',
        moduleName: 'StoreImpl',
        source: W4_IMPL,
        moduleType: 'class',
        offset: W4_IMPL.indexOf('Load EntryForm') + 'Load Entry'.length,
        newName: 'MainForm',
    });
    const implFormAfter =
        renamedBareForm.modules.find((m) => m.module === 'StoreImpl')?.source ?? '';
    check(
        'renaming bare default-instance UserForm reference rewrites Load/Unload and returns module',
        () => {
            assert.equal(renamedBareForm.refused, undefined, JSON.stringify(renamedBareForm));
            assert.equal(renamedBareForm.module, 'EntryForm');
            assert.ok(implFormAfter.includes('Load MainForm'), implFormAfter);
            assert.ok(implFormAfter.includes('Unload MainForm'), implFormAfter);
        },
    );

    const udtFieldCollision = await call('textDocument/rename', {
        projectId: 'Wave4Rename',
        moduleName: 'Geo',
        source: W4_UDT,
        moduleType: 'standard',
        offset: W4_UDT.indexOf('    X As Long') + 4,
        newName: 'Y',
    });
    check('renaming a UDT field onto a sibling field name is refused', () => {
        assert.ok(
            udtFieldCollision.refused && /field/i.test(udtFieldCollision.refused),
            JSON.stringify(udtFieldCollision),
        );
    });

    const typeCollision = await call('textDocument/rename', {
        projectId: 'Wave4Rename',
        moduleName: 'Geo',
        source: W4_UDT,
        moduleType: 'standard',
        offset: W4_UDT.indexOf('Type Coord') + 6,
        newName: 'OtherType',
    });
    check('renaming a Type onto an existing Type name is refused', () => {
        assert.ok(
            typeCollision.refused && /type/i.test(typeCollision.refused),
            JSON.stringify(typeCollision),
        );
    });

    // Wave 5 rename regressions: predeclared class bare references, Access forms, external/module
    // qualified types (`Excel.Range`, `Types.Range`), `Name ... As`, `Private Type` shadow, and
    // line-continued member access (`obj. _\r\n Data.Value`).
    const W5_SINGLETON = ['Option Explicit', 'Public Sub Ping()', 'End Sub', ''].join('\r\n');
    const W5_RANGE = ['Option Explicit', 'Public Sub Touch()', 'End Sub', ''].join('\r\n');
    const W5_TYPES = [
        'Option Explicit',
        'Public Type Range',
        '    Lo As Long',
        'End Type',
        '',
    ].join('\r\n');
    const W5_DATA = ['Option Explicit', 'Public Value As Long', ''].join('\r\n');
    const W5_ACCESS_FORM = ['Option Explicit', ''].join('\r\n');
    const W5_MAIN = [
        'Option Explicit',
        'Private Type Data',
        '    Id As Long',
        'End Type',
        'Public Type Box',
        '    Singleton As Long',
        'End Type',
        'Public Sub UseAll(ByVal obj As Object, ByVal oldPath As String)',
        '    Dim s As Object',
        '    Dim r1 As Excel.Range',
        '    Dim r2 As Types.Range',
        '    Dim r3 As MyProj.Range',
        '    Dim r4 As Range',
        '    Dim d As Data',
        '    Dim f As Object',
        '    Set s = Singleton',
        '    Set f = Form_Orders',
        '    Name oldPath As Data',
        '    Debug.Print obj. _',
        '        Data.Value, r1.Address, r2.Lo, r3, r4, d.Id, s, f',
        'End Sub',
        '',
    ].join('\r\n');

    await call('project/open', {
        projectId: 'Wave5Rename',
        generation: 1,
        projectName: 'MyProj',
        modules: [
            { moduleName: 'Singleton', source: W5_SINGLETON, type: 'class', predeclaredId: true },
            { moduleName: 'Range', source: W5_RANGE, type: 'class' },
            { moduleName: 'Types', source: W5_TYPES, type: 'standard' },
            { moduleName: 'Data', source: W5_DATA, type: 'class' },
            { moduleName: 'Form_Orders', source: W5_ACCESS_FORM, type: 'accessform' },
            { moduleName: 'Main', source: W5_MAIN, type: 'standard' },
        ],
    });

    const renamedPredeclared = await call('textDocument/rename', {
        projectId: 'Wave5Rename',
        moduleName: 'Main',
        source: W5_MAIN,
        moduleType: 'standard',
        offset: W5_MAIN.indexOf('Set s = Singleton') + 'Set s = Sing'.length,
        newName: 'Registry',
    });
    const mainAfterPredeclared =
        renamedPredeclared.modules.find((m) => m.module === 'Main')?.source ?? '';
    check(
        'renaming bare predeclared class rewrites Set s = Singleton while leaving UDT field alone',
        () => {
            assert.equal(renamedPredeclared.refused, undefined, JSON.stringify(renamedPredeclared));
            assert.equal(renamedPredeclared.module, 'Singleton');
            assert.ok(mainAfterPredeclared.includes('Set s = Registry'), mainAfterPredeclared);
            assert.ok(mainAfterPredeclared.includes('Singleton As Long'), mainAfterPredeclared);
        },
    );

    const renamedAccessForm = await call('workspace/renameModule', {
        projectId: 'Wave5Rename',
        moduleName: 'Form_Orders',
        newName: 'Form_Invoices',
    });
    const mainAfterAccessForm =
        renamedAccessForm.modules.find((m) => m.module === 'Main')?.source ?? '';
    check('renaming an Access form module rewrites bare default-instance references', () => {
        assert.equal(renamedAccessForm.refused, undefined, JSON.stringify(renamedAccessForm));
        assert.ok(mainAfterAccessForm.includes('Set f = Form_Invoices'), mainAfterAccessForm);
    });

    const renamedRange = await call('workspace/renameModule', {
        projectId: 'Wave5Rename',
        moduleName: 'Range',
        newName: 'MyRange',
    });
    const mainAfterRange = renamedRange.modules.find((m) => m.module === 'Main')?.source ?? '';
    check(
        'module rename leaves Excel.Range and Types.Range untouched while updating MyProj.Range and bare Range',
        () => {
            assert.equal(renamedRange.refused, undefined, JSON.stringify(renamedRange));
            assert.ok(mainAfterRange.includes('Dim r1 As Excel.Range'), mainAfterRange);
            assert.ok(mainAfterRange.includes('Dim r2 As Types.Range'), mainAfterRange);
            assert.ok(mainAfterRange.includes('Dim r3 As MyProj.MyRange'), mainAfterRange);
            assert.ok(mainAfterRange.includes('Dim r4 As MyRange'), mainAfterRange);
        },
    );

    const renamedDataW5 = await call('workspace/renameModule', {
        projectId: 'Wave5Rename',
        moduleName: 'Data',
        newName: 'Record',
    });
    const mainAfterDataW5 =
        renamedDataW5.modules.find((m) => m.module === 'Main')?.source ?? W5_MAIN;
    check(
        'module rename skips Name...As, local Private Type shadows, and line-continued member access',
        () => {
            assert.equal(renamedDataW5.refused, undefined, JSON.stringify(renamedDataW5));
            assert.ok(mainAfterDataW5.includes('Dim d As Data'), mainAfterDataW5);
            assert.ok(mainAfterDataW5.includes('Name oldPath As Data'), mainAfterDataW5);
            assert.ok(mainAfterDataW5.includes('obj. _\r\n        Data.Value'), mainAfterDataW5);
        },
    );

    // Analysis against sources the engine was never given must be refused, not answered from
    // whatever it happens to hold.
    let refused = false;
    try {
        await call('textDocument/diagnostics', {
            documentKey: 'Other/Module1',
            projectId: 'NeverOpened',
            generation: 9,
            source: GOOD_MODULE,
            moduleName: 'Module1',
        });
    } catch (error) {
        refused = String(error.message).includes('-32000');
    }
    check('analysis of an unseeded project is refused', () => assert.ok(refused));

    await call('shutdown', {});
} finally {
    stop();
}

process.exit(done());
