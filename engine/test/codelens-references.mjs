// Regression tests for #614: CodeLens reference counts and click lists must exclude
// VBA self return-value slot writes (`FuncName = ...`, `Set FuncName = ...`) inside the
// declaring Function or Property Get's own body, while preserving recursive reads,
// explicit Find All References (Shift+F12), and Rename.

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('codelens-references');
const { check, done } = reporter();
const CRLF = '\r\n';

const MODULE_MAIN = [
    'Option Explicit', // 1
    '', // 2
    'Public Function GiveMeTwo() As Long', // 3
    '    GiveMeTwo = 2', // 4
    'End Function', // 5
    '', // 6
    'Public Function Calculate() As Long', // 7
    '    Calculate = GiveMeTwo()', // 8
    'End Function', // 9
    '', // 10
    'Public Function UnusedFn() As Long', // 11
    '    Let UnusedFn = 9', // 12
    'End Function', // 13
    '', // 14
    'Public Function Fact(ByVal n As Long) As Long', // 15
    '    If n <= 1 Then', // 16
    '        Fact = 1', // 17
    '    Else', // 18
    '        Fact = n * Fact(n - 1)', // 19
    '    End If', // 20
    'End Function', // 21
    '', // 22
    'Public Function GetObj() As Object', // 23
    '    Dim d As Object', // 24
    '    Set GetObj = d', // 25
    'End Function', // 26
    '', // 27
    'Public Function OneLiner() As Long: OneLiner = 1: End Function', // 28
    '', // 29
    'Public Sub UnusedSub()', // 30
    'End Sub', // 31
].join(CRLF);

const CLASS_LABEL = [
    'Option Explicit', // 1
    'Private m_label As String', // 2
    'Private m_item As Object', // 3
    '', // 4
    'Public Property Get Label() As String', // 5
    '    Label = m_label', // 6
    'End Property', // 7
    '', // 8
    'Public Property Let Label(ByVal value As String)', // 9
    '    m_label = value', // 10
    'End Property', // 11
    '', // 12
    'Public Property Get Item() As Object', // 13
    '    Set Item = m_item', // 14
    'End Property', // 15
].join(CRLF);

const MODULE_CALLER = [
    'Option Explicit', // 1
    '', // 2
    'Public Sub UseLabel()', // 3
    '    Dim c As New ClassLabel', // 4
    '    c.Label = "hi"', // 5
    '    Debug.Print c.Label', // 6
    'End Sub', // 7
].join(CRLF);

function offsetOf(source, needle, occurrence = 0) {
    let at = -1;
    for (let i = 0; i <= occurrence; i++) {
        at = source.indexOf(needle, at + 1);
        assert.ok(at >= 0, `needle not found: ${needle} (#${i})`);
    }
    return at;
}

async function refs(moduleName, source, needle, options = {}) {
    const offset = offsetOf(source, needle, options.occurrence ?? 0);
    const result = await call('textDocument/references', {
        projectId: 'p614',
        moduleName,
        moduleType: options.moduleType ?? 'standard',
        offset,
        includeDeclaration: options.includeDeclaration ?? true,
        ...(options.excludeReturnAssignments !== undefined
            ? { excludeReturnAssignments: options.excludeReturnAssignments }
            : {}),
    });
    return result.locations ?? [];
}

try {
    await call('initialize', {});
    await call('project/open', {
        projectId: 'p614',
        generation: 1,
        modules: [
            { moduleName: 'ModuleMain', source: MODULE_MAIN, type: 'standard' },
            { moduleName: 'ClassLabel', source: CLASS_LABEL, type: 'class' },
            { moduleName: 'ModuleCaller', source: MODULE_CALLER, type: 'standard' },
        ],
    });

    // 1. Unused Function with return-slot assignment: 0 CodeLens refs, 2 Shift+F12 refs.
    const unusedCodeLens = await refs('ModuleMain', MODULE_MAIN, 'UnusedFn', {
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check('UnusedFn with Let return-slot write has 0 CodeLens references', () => {
        assert.deepEqual(unusedCodeLens, []);
    });

    const unusedShiftF12 = await refs('ModuleMain', MODULE_MAIN, 'UnusedFn', {
        includeDeclaration: true,
    });
    check('UnusedFn Shift+F12 keeps declaration and return-slot write', () => {
        assert.deepEqual(
            unusedShiftF12.map((l) => l.line),
            [11, 12],
        );
    });

    // 2. Contributor repro: GiveMeTwo called once by Calculate; Calculate called by nobody.
    const giveMeTwoCodeLens = await refs('ModuleMain', MODULE_MAIN, 'GiveMeTwo', {
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check('GiveMeTwo has 1 CodeLens reference (Calculate call only, not GiveMeTwo = 2)', () => {
        assert.deepEqual(
            giveMeTwoCodeLens.map((l) => ({ module: l.module, line: l.line, kind: l.kind })),
            [{ module: 'ModuleMain', line: 8, kind: 'read' }],
        );
    });

    const calculateCodeLens = await refs('ModuleMain', MODULE_MAIN, 'Calculate', {
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check('Calculate has 0 CodeLens references (Calculate = GiveMeTwo() excluded)', () => {
        assert.deepEqual(calculateCodeLens, []);
    });

    // Cache isolation check: asking with excludeReturnAssignments: true first must not strip
    // return writes from a subsequent Shift+F12 request on the same offset.
    const giveMeTwoShiftF12 = await refs('ModuleMain', MODULE_MAIN, 'GiveMeTwo', {
        includeDeclaration: true,
    });
    check('GiveMeTwo Shift+F12 still includes declaration, return write, and call site', () => {
        assert.deepEqual(
            giveMeTwoShiftF12.map((l) => l.line),
            [3, 4, 8],
        );
    });

    const giveMeTwoRawNoDecl = await refs('ModuleMain', MODULE_MAIN, 'GiveMeTwo', {
        includeDeclaration: false,
        excludeReturnAssignments: false,
    });
    check(
        'GiveMeTwo includeDeclaration:false without excludeReturnAssignments keeps return write',
        () => {
            assert.deepEqual(
                giveMeTwoRawNoDecl.map((l) => l.line),
                [4, 8],
            );
        },
    );

    // 3. Recursive Function: LHS return-slot writes excluded, RHS recursive call read kept.
    const factCodeLens = await refs('ModuleMain', MODULE_MAIN, 'Fact', {
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check('Recursive Fact counts only the RHS recursive call read on line 19', () => {
        assert.equal(factCodeLens.length, 1);
        assert.equal(factCodeLens[0].line, 19);
        assert.equal(factCodeLens[0].kind, 'read');
        assert.ok(
            factCodeLens[0].column > 15,
            `expected RHS column > 15, got ${factCodeLens[0].column}`,
        );
    });

    // 4. Object-returning Function with Set GetObj = d: excluded.
    const getObjCodeLens = await refs('ModuleMain', MODULE_MAIN, 'GetObj', {
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check('Set GetObj = d return-slot write is excluded from CodeLens', () => {
        assert.deepEqual(getObjCodeLens, []);
    });

    // 5. Single-line Function: return write excluded, declaration kept if includeDeclaration:true.
    const oneLinerCodeLens = await refs('ModuleMain', MODULE_MAIN, 'OneLiner', {
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check('Single-line Function return write is excluded from CodeLens', () => {
        assert.deepEqual(oneLinerCodeLens, []);
    });

    const oneLinerWithDecl = await refs('ModuleMain', MODULE_MAIN, 'OneLiner', {
        includeDeclaration: true,
        excludeReturnAssignments: true,
    });
    check(
        'Single-line Function preserves header declaration when includeDeclaration is true',
        () => {
            assert.equal(oneLinerWithDecl.length, 1);
            assert.equal(oneLinerWithDecl[0].line, 28);
            assert.equal(oneLinerWithDecl[0].column, 17);
        },
    );

    // 6. Property Get return-slot writes excluded, external caller uses kept.
    const itemGetCodeLens = await refs('ClassLabel', CLASS_LABEL, 'Item', {
        moduleType: 'class',
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check('Unused Property Get Item with Set Item = m_item has 0 CodeLens references', () => {
        assert.deepEqual(itemGetCodeLens, []);
    });

    const labelGetCodeLens = await refs('ClassLabel', CLASS_LABEL, 'Label', {
        moduleType: 'class',
        includeDeclaration: false,
        excludeReturnAssignments: true,
    });
    check(
        'Property Get Label excludes internal Label = m_label write and keeps external uses',
        () => {
            const internalWrites = labelGetCodeLens.filter(
                (l) => l.module === 'ClassLabel' && l.line === 6,
            );
            assert.deepEqual(internalWrites, []);
            const externalUses = labelGetCodeLens.filter((l) => l.module === 'ModuleCaller');
            assert.ok(
                externalUses.length >= 1,
                `expected external caller uses, got ${JSON.stringify(labelGetCodeLens)}`,
            );
        },
    );

    // 7. Rename still renames declaration, return-slot write, and caller.
    const renamed = await call('textDocument/rename', {
        projectId: 'p614',
        moduleName: 'ModuleMain',
        moduleType: 'standard',
        offset: offsetOf(MODULE_MAIN, 'GiveMeTwo'),
        newName: 'GiveMeThree',
    });
    check('Rename still updates declaration, return-slot assignment, and caller', () => {
        assert.equal(renamed.refused, undefined);
        const updated = renamed.modules?.find((m) => m.module === 'ModuleMain')?.source ?? '';
        assert.ok(updated.includes('Public Function GiveMeThree() As Long'));
        assert.ok(updated.includes('    GiveMeThree = 2'));
        assert.ok(updated.includes('    Calculate = GiveMeThree()'));
        assert.ok(!updated.includes('GiveMeTwo'));
    });
} finally {
    await stop();
}

process.exit(done());
