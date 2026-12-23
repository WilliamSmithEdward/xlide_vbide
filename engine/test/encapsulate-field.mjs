/*
 * Encapsulate Field through the real engine: a public variable behind a property pair.
 *
 * Read as TEXT, because the whole value of this refactoring is that nothing which used the field
 * has to change - the property keeps its name. A rewrite that renamed the field, or emitted a Let
 * where VBA wants a Set, would answer `did: true` and leave a class that does not compile.
 *
 *   node test/encapsulate-field.mjs
 *   node test/encapsulate-field.mjs --exe
 */

import { startEngine } from './harness.mjs';

const { call, stop } = await startEngine('encapsulate-field');
const CRLF = '\r\n';

let passed = 0;
const failures = [];
const check = (what, ok, detail) => {
    console.log(
        `  ${ok ? 'ok  ' : 'FAIL'} ${what}${detail !== undefined ? `  -- ${String(detail).slice(0, 170)}` : ''}`,
    );
    if (ok) {
        passed += 1;
    } else {
        failures.push(what);
    }
};
const done = () => {
    console.log(`\n${passed} passed, ${failures.length} failed`);
    for (const one of failures) {
        console.log(`  ${one}`);
    }
    process.exit(failures.length === 0 ? 0 : 1);
};

await call('initialize', {});

let opened = 0;

async function encapsulate(lines, fieldName, { type = 'class' } = {}) {
    const source = lines.join(CRLF);
    opened += 1;
    const projectId = `p${opened}`;

    await call('project/open', {
        projectId,
        generation: 1,
        modules: [{ moduleName: 'Store', source, type }],
    });

    const answer = await call('textDocument/encapsulateField', {
        projectId,
        moduleName: 'Store',
        source,
        moduleType: type,
        fieldName,
    });

    return { ...answer, lines: (answer.source ?? '').split(CRLF) };
}

const has = (answer, text) => answer.lines.some((one) => one.trim() === text);

/* ---- a value field ---------------------------------------------------------------------------- */

// m_Count is here to give the declaration-ordering check below a second declaration to be
// ordered among, and it is READ so that the module is clean code in its own right. The last
// check in this file asserts the encapsulated class reports nothing at all, and the analyzer
// began reporting dead code in 8.3.0: left unread, this field made that check fail on a true
// finding about the fixture rather than anything the refactoring wrote (2026-09-17).
const value = await encapsulate(
    [
        'Option Explicit',
        '',
        'Public Name As String',
        'Private m_Count As Long',
        '',
        'Public Sub Announce()',
        '    Debug.Print Name',
        '    Debug.Print m_Count',
        'End Sub',
    ],
    'Name',
);

check(
    'a public field is encapsulated',
    !value.refused,
    value.refused ?? value.accessors?.join(' / '),
);
check(
    'the variable becomes private, under a new name',
    has(value, 'Private m_Name As String') && !has(value, 'Public Name As String'),
    value.lines.find((one) => one.includes('m_Name')),
);
check(
    'the declaration stays where it was, above the procedures',
    value.lines.indexOf('Private m_Name As String') <
        value.lines.findIndex((one) => one.startsWith('Public Sub')),
    `${value.lines.indexOf('Private m_Name As String')} against ${value.lines.findIndex((one) => one.startsWith('Public Sub'))}`,
);
check(
    'a Property Get returns it',
    has(value, 'Public Property Get Name() As String') && has(value, 'Name = m_Name'),
);
check(
    'a Property Let writes it, because a String is a value',
    has(value, 'Public Property Let Name(ByVal RHS As String)') && has(value, 'm_Name = RHS'),
);
check(
    'nothing that used the field had to change',
    has(value, 'Debug.Print Name'),
    value.lines.find((one) => one.includes('Debug.Print')),
);
check(
    'the answer names both accessors',
    (value.accessors ?? []).join(' / ') === 'Property Get Name / Property Let Name',
    (value.accessors ?? []).join(' / '),
);
check(
    'and the backing variable it made',
    value.backingField === 'm_Name' && value.field === 'Name',
    `${value.field} -> ${value.backingField}`,
);

/* ---- an object field, where VBA wants Set ------------------------------------------------------ */

const object = await encapsulate(['Option Explicit', '', 'Public Log As Object'], 'Log');

check(
    'an Object field gets a Property Set, not a Let',
    has(object, 'Public Property Set Log(ByVal RHS As Object)') &&
        !has(object, 'Public Property Let Log(ByVal RHS As Object)'),
    (object.accessors ?? []).join(' / ') || object.refused,
);
check(
    'and both sides of it assign with Set',
    has(object, 'Set Log = m_Log') && has(object, 'Set m_Log = RHS'),
    object.lines
        .filter((one) => one.trim().startsWith('Set '))
        .map((one) => one.trim())
        .join(' | '),
);

/* ---- a type suffix and a bare declaration ------------------------------------------------------ */

const suffix = await encapsulate(['Option Explicit', '', 'Public Total&'], 'Total');
check(
    'a type suffix is read as its type',
    has(suffix, 'Private m_Total As Long') && has(suffix, 'Public Property Get Total() As Long'),
    suffix.refused ?? suffix.lines.find((one) => one.includes('m_Total')),
);

const bare = await encapsulate(['Option Explicit', '', 'Public Anything'], 'Anything');
check(
    'a declaration with no type at all is a Variant',
    has(bare, 'Private m_Anything As Variant') &&
        has(bare, 'Public Property Let Anything(ByVal RHS As Variant)'),
    bare.refused ?? bare.lines.find((one) => one.includes('m_Anything')),
);

const friend = await encapsulate(['Option Explicit', '', 'Friend Shared As Long'], 'Shared');
check(
    'a Friend field keeps its visibility',
    has(friend, 'Friend Property Get Shared() As Long') &&
        has(friend, 'Friend Property Let Shared(ByVal RHS As Long)'),
    friend.refused ?? (friend.accessors ?? []).join(' / '),
);

const autoNew = await encapsulate(
    ['Option Explicit', '', 'Public Items As New Collection'],
    'Items',
);
check(
    'an As New field preserves New on the private backing field',
    !autoNew.refused && has(autoNew, 'Private m_Items As New Collection'),
    autoNew.refused ?? autoNew.lines.find((one) => one.includes('m_Items')),
);

/* ---- the refusals ------------------------------------------------------------------------------ */

console.log('\nrefusals:\n');

const refusals = [
    [
        'a name the module does not declare',
        ['Option Explicit', '', 'Public Name As String'],
        'Nothing',
        /declares no module-level variable/i,
    ],
    [
        'a field that is already Private',
        ['Option Explicit', '', 'Private Name As String'],
        'Name',
        /already Private/i,
    ],
    [
        'a module-level Dim field (private in VBA)',
        ['Option Explicit', '', 'Dim Secret As Long'],
        'Secret',
        /already Private/i,
    ],
    [
        'a fixed-length String field',
        ['Option Explicit', '', 'Public Code As String * 10'],
        'Code',
        /fixed-length/i,
    ],
    ['a Const', ['Option Explicit', '', 'Public Const Limit As Long = 3'], 'Limit', /is a Const/i],
    [
        'a WithEvents field',
        ['Option Explicit', '', 'Public WithEvents Book As Workbook'],
        'Book',
        /WithEvents/i,
    ],
    ['an array', ['Option Explicit', '', 'Public Values() As String'], 'Values', /is an array/i],
    [
        'a declaration shared with another name',
        ['Option Explicit', '', 'Public First As Long, Second As Long'],
        'First',
        /shares its declaration with 'Second'/i,
    ],
    [
        'a name a procedure already has',
        ['Option Explicit', '', 'Public Name As String', '', 'Public Sub Name()', 'End Sub'],
        'Name',
        /already declares/i,
    ],
    [
        'a backing name that is taken',
        ['Option Explicit', '', 'Public Name As String', 'Private m_Name As Long'],
        'Name',
        /already declares 'm_Name'/i,
    ],
    [
        'a colon-joined field declaration',
        ['Option Explicit', '', 'Public First As Long: Public Second As Long'],
        'First',
        /shares its line/i,
    ],
];

for (const [what, lines, field, expected] of refusals) {
    const answer = await encapsulate(lines, field);
    check(
        `refused: ${what}`,
        typeof answer.refused === 'string' && expected.test(answer.refused) && !answer.source,
        answer.refused ?? `NOT REFUSED (${(answer.accessors ?? []).join(' / ')})`,
    );
}

const hostEnum = await encapsulate(['Option Explicit', '', 'Public Mode As XlCalculation'], 'Mode');
check(
    'host Enum field emits Property Let instead of Property Set',
    !hostEnum.refused &&
        hostEnum.source.includes('Public Property Let Mode(ByVal RHS As XlCalculation)') &&
        !hostEnum.source.includes('Set m_Mode'),
    hostEnum.refused ?? hostEnum.source,
);

const localEnum = await encapsulate(
    [
        'Option Explicit',
        '',
        'Public Enum Status',
        '    StatusOk = 1',
        'End Enum',
        'Public State As Status',
    ],
    'State',
);
check(
    'project Enum field emits Property Let instead of Property Set',
    !localEnum.refused &&
        localEnum.source.includes('Public Property Let State(ByVal RHS As Status)') &&
        !localEnum.source.includes('Set m_State'),
    localEnum.refused ?? localEnum.source,
);

const udtField = await encapsulate(
    [
        'Option Explicit',
        '',
        'Public Type Point',
        '    X As Long',
        'End Type',
        'Public Origin As Point',
    ],
    'Origin',
);
check(
    'UDT field emits Property Let with ByRef RHS',
    !udtField.refused && udtField.source.includes('Public Property Let Origin(ByRef RHS As Point)'),
    udtField.refused ?? udtField.source,
);

// Wave 5 regressions: qualified external types must not be misclassified as local UDTs/enums.
const qualifiedHostObj = await encapsulate(
    [
        'Option Explicit',
        '',
        'Public Type Range',
        '    Low As Long',
        'End Type',
        'Public Cell As Excel.Range',
    ],
    'Cell',
);
check(
    'Excel.Range is not misclassified as project UDT Range (emits Property Set with ByVal)',
    !qualifiedHostObj.refused &&
        qualifiedHostObj.source.includes('Public Property Set Cell(ByVal RHS As Excel.Range)') &&
        qualifiedHostObj.source.includes('Set m_Cell = RHS'),
    qualifiedHostObj.refused ?? qualifiedHostObj.source,
);

const qualifiedLocalUdt = await encapsulate(
    [
        'Option Explicit',
        '',
        'Public Type Range',
        '    Low As Long',
        'End Type',
        'Public Span As Store.Range',
    ],
    'Span',
);
check(
    'module-qualified Store.Range still emits Property Let with ByRef RHS',
    !qualifiedLocalUdt.refused &&
        qualifiedLocalUdt.source.includes('Public Property Let Span(ByRef RHS As Store.Range)'),
    qualifiedLocalUdt.refused ?? qualifiedLocalUdt.source,
);

const qualifiedHostEnum = await encapsulate(
    ['Option Explicit', '', 'Public Mode As Excel.XlCalculation'],
    'Mode',
);
check(
    'Excel.XlCalculation emits Property Let',
    !qualifiedHostEnum.refused &&
        qualifiedHostEnum.source.includes(
            'Public Property Let Mode(ByVal RHS As Excel.XlCalculation)',
        ),
    qualifiedHostEnum.refused ?? qualifiedHostEnum.source,
);

const wrongLibEnum = await encapsulate(
    ['Option Explicit', '', 'Public Mode As OtherLib.XlCalculation'],
    'Mode',
);
check(
    'OtherLib.XlCalculation is not misclassified as Excel host enum',
    !wrongLibEnum.refused &&
        wrongLibEnum.source.includes(
            'Public Property Set Mode(ByVal RHS As OtherLib.XlCalculation)',
        ),
    wrongLibEnum.refused ?? wrongLibEnum.source,
);

/* ---- and the result analyses ------------------------------------------------------------------- */

console.log('\nthe result is code the analyzer accepts:\n');

await call('project/open', {
    projectId: 'clean',
    generation: 1,
    modules: [{ moduleName: 'Store', source: value.source, type: 'class' }],
});
const findings = await call('textDocument/diagnostics', {
    documentKey: 'clean/Store',
    projectId: 'clean',
    generation: 1,
    source: value.source,
    moduleName: 'Store',
    moduleType: 'class',
});
check(
    'the encapsulated class reports nothing',
    (findings.diagnostics ?? []).length === 0,
    (findings.diagnostics ?? []).map((one) => `${one.code}@${one.at.startLine}`).join(', ') ||
        '(none)',
);

stop();
done();
