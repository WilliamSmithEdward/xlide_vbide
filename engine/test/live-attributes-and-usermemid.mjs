// Regression tests for:
//   #497: Class member VB_UserMemId (0 = default member, -4 = For Each enumerator) forwarded via userMemIds
//   #489: Pasted exported `Attribute VB_* = ...` lines in live module text flagged as error + quick fixes

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('live-attributes-and-usermemid');
const { check, done } = reporter();
const CRLF = '\r\n';

const DICT_CLASS = [
    'Option Explicit',
    '',
    'Public Sub Add(ByVal Key As Variant, ByVal Value As Variant)',
    'End Sub',
    '',
    'Public Property Get Item(ByRef Key As Variant) As Variant',
    '    Item = Key',
    'End Property',
    '',
    'Public Function NewEnum() As IUnknown',
    '    Set NewEnum = Nothing',
    'End Function',
].join(CRLF);

const CALLER = [
    'Option Explicit',
    '',
    'Public Sub Test()',
    '    Dim dic As FastDict',
    '    Dim k As Variant',
    '    Set dic = New FastDict',
    '    dic.Add "abc", 123',
    '    Debug.Print dic("abc")',
    '    For Each k In dic',
    '        Debug.Print k',
    '    Next k',
    'End Sub',
].join(CRLF);

const PASTED_ATTR_MODULE = [
    'Attribute VB_Name = "Module1"',
    'Option Explicit',
    '',
    'Public Sub Demo()',
    '    Dim s As String',
    '    \' Attribute VB_Name = "InComment"',
    '    s = "Attribute VB_Name = ""InString"""',
    '    Debug.Print s',
    'End Sub',
].join(CRLF);

try {
    await call('initialize', {});

    // 1. Without userMemIds, indexing and For Each on FastDict produce object-default-value errors.
    await call('project/open', {
        projectId: 'p1',
        generation: 1,
        modules: [
            { moduleName: 'FastDict', source: DICT_CLASS, type: 'class' },
            { moduleName: 'Module1', source: CALLER, type: 'standard' },
        ],
    });
    const withoutAttrs = await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 1,
        source: CALLER,
    });
    check('without userMemIds, indexing FastDict raises object-default-value', () => {
        const codes = withoutAttrs.diagnostics.map((d) => d.code);
        assert.ok(codes.includes('object-default-value'), `got: ${codes.join(', ')}`);
    });

    // 2. With userMemIds (Item=0, NewEnum=-4), both indexing and For Each are clean (#497).
    await call('project/open', {
        projectId: 'p1',
        generation: 2,
        modules: [
            {
                moduleName: 'FastDict',
                source: DICT_CLASS,
                type: 'class',
                userMemIds: [
                    { member: 'Item', id: 0 },
                    { member: 'NewEnum', id: -4 },
                ],
            },
            { moduleName: 'Module1', source: CALLER, type: 'standard' },
        ],
    });
    const withAttrs = await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 2,
        source: CALLER,
    });
    check(
        'with userMemIds (0 and -4), indexing and For Each have zero object-default-value errors (#497)',
        () => {
            const defaultErrs = withAttrs.diagnostics.filter(
                (d) => d.code === 'object-default-value',
            );
            assert.equal(defaultErrs.length, 0, JSON.stringify(defaultErrs));
        },
    );

    // 3. Synthetic trailing attributes do NOT trigger live vbe-attribute-line error on FastDict itself.
    const dictDiags = await call('textDocument/diagnostics', {
        projectId: 'p1',
        documentKey: 'p1:FastDict',
        moduleName: 'FastDict',
        moduleType: 'class',
        generation: 2,
        source: DICT_CLASS,
    });
    check('FastDict itself gets no vbe-attribute-line error from synthetic userMemIds', () => {
        const attrErrs = dictDiags.diagnostics.filter((d) => d.code === 'vbe-attribute-line');
        assert.equal(attrErrs.length, 0);
    });

    // 4. Pasting Attribute VB_Name into live code produces a vbe-attribute-line error and preferred quick fix (#489).
    await call('project/open', {
        projectId: 'p2',
        generation: 1,
        modules: [{ moduleName: 'Module1', source: PASTED_ATTR_MODULE, type: 'standard' }],
    });
    const attrDiags = await call('textDocument/diagnostics', {
        projectId: 'p2',
        documentKey: 'p2:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 1,
        source: PASTED_ATTR_MODULE,
    });
    check(
        'pasted Attribute VB_Name line reports vbe-attribute-line error only on line 1 (ignoring comment/string)',
        () => {
            const hits = attrDiags.diagnostics.filter((d) => d.code === 'vbe-attribute-line');
            assert.equal(hits.length, 1, JSON.stringify(hits));
            assert.equal(hits[0].severity, 'error');
            assert.equal(hits[0].at.startLine, 1);
        },
    );

    const actions = await call('textDocument/codeAction', {
        projectId: 'p2',
        documentKey: 'p2:Module1',
        moduleName: 'Module1',
        moduleType: 'standard',
        generation: 1,
        source: PASTED_ATTR_MODULE,
        start: 0,
        end: 10,
    });
    check(
        'codeAction offers preferred Remove Attribute line fix that cleanly deletes line 1',
        () => {
            const fix = actions.actions.find(
                (a) => a.code === 'vbe-attribute-line' && a.isPreferred,
            );
            assert.ok(fix, JSON.stringify(actions.actions));
            assert.equal(fix.edits.length, 1);
            const edit = fix.edits[0];
            const result =
                PASTED_ATTR_MODULE.slice(0, edit.start) +
                edit.text +
                PASTED_ATTR_MODULE.slice(edit.end);
            assert.ok(
                result.startsWith('Option Explicit'),
                `unexpected result: ${JSON.stringify(result.slice(0, 30))}`,
            );
        },
    );
} finally {
    await stop();
}

done();
