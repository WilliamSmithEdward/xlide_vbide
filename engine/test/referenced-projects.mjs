/*
 * What a project is told about the OTHER VBA projects it references (#207).
 *
 * A workbook that references an .xlam, or a Word document and its template: the Public names
 * of the referenced project's standard modules are usable in the referencing one, and the VBE
 * compiles them. They are in no type library, so until the host said which references are
 * projects every one of them was `Variable not defined`.
 *
 * The first case was compiled by the VBE (Excel 365 64-bit, 2026-12-03): a project named
 * LibProject with `Public CURRENT_BOOK_ID As Long` and `Public Function LibTwice`, and a
 * second project referencing it that assigns the one and calls the other.
 *
 *   node test/referenced-projects.mjs
 */

import { startEngine } from './harness.mjs';

const { call, stop } = await startEngine('referenced-projects');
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

await call('initialize', {});

const LIBRARY = [
    {
        moduleName: 'LibGlobals',
        type: 'standard',
        source: [
            'Option Explicit',
            'Public CURRENT_BOOK_ID As Long',
            'Public Const LIB_LIMIT As Long = 10',
            '',
            'Public Function LibTwice(ByVal n As Long) As Long',
            '    LibTwice = n * 2',
            'End Function',
            '',
            'Private Function LibHidden() As Long',
            '    LibHidden = 1',
            'End Function',
        ].join(CRLF),
    },
    {
        moduleName: 'LibPrivate',
        type: 'standard',
        source: [
            'Option Explicit',
            'Option Private Module',
            '',
            'Public Function LibInside() As Long',
            '    LibInside = 1',
            'End Function',
        ].join(CRLF),
    },
];

const user = (...body) =>
    [
        'Option Explicit',
        '',
        'Public Sub SetBook()',
        ...body.map((one) => `    ${one}`),
        'End Sub',
    ].join(CRLF);
const USES = user('CURRENT_BOOK_ID = 1', 'Debug.Print LibTwice(CURRENT_BOOK_ID) + LIB_LIMIT');

// The references a workbook carries, with the library after them, as the VBE lists them.
const NAMES = ['VBA', 'Excel', 'stdole', 'Office', 'LibProject'];

let next = 0;

/** Seeds the library and a project that uses it, and answers the user module's findings. */
async function findingsFor(
    source,
    { references = 'project', libraryModules = LIBRARY, libraryOpen = true } = {},
) {
    const run = next++;
    const libraryId = `c:\\books\\lib${run}.xlam`;
    const userId = `c:\\books\\user${run}.xlsm`;
    if (libraryOpen) {
        await call('project/open', {
            projectId: libraryId,
            generation: 1,
            modules: libraryModules,
            referenceNames: ['VBA', 'Excel', 'stdole', 'Office'],
            projectName: 'LibProject',
        });
    }

    await call('project/open', {
        projectId: userId,
        generation: 1,
        modules: [{ moduleName: 'Uses', type: 'standard', source }],
        referenceNames: NAMES,
        projectName: 'VBAProject',
        ...(references === 'project'
            ? { referenceProjects: [{ name: 'LibProject', projectId: libraryId }] }
            : {}),
        ...(references === 'unresolved' ? { referenceProjects: [{ name: 'LibProject' }] } : {}),
    });
    const common = {
        documentKey: `${userId}/Uses`,
        projectId: userId,
        generation: 1,
        source,
        moduleName: 'Uses',
        moduleType: 'standard',
    };
    const { diagnostics } = await call('textDocument/diagnostics', common);
    return {
        errors: (diagnostics ?? []).filter((one) => one.severity === 'error'),
        libraryId,
        userId,
        common,
    };
}

const said = (errors) =>
    errors.map((one) => `${one.code}: ${one.message}`).join(' | ') || '(no errors)';

console.log("\na referenced project's Public names:\n");

{
    const { errors } = await findingsFor(USES);
    check(
        'a Public variable, constant and function of a referenced project are defined',
        errors.length === 0,
        said(errors),
    );
}

{
    // The state before #207, kept as the proof that the case above is the reference's doing:
    // the same code and the same library, and nothing saying the reference is a project.
    const { errors } = await findingsFor(USES, { references: 'none' });
    check(
        'and without being told the reference is a project, they are not',
        errors.some(
            (one) => one.code === 'undeclared-variable' && /CURRENT_BOOK_ID/.test(one.message),
        ) && errors.some((one) => /LibTwice/.test(one.message)),
        said(errors),
    );
}

{
    const { errors } = await findingsFor(
        user(
            'Debug.Print LibProject.LibTwice(2)',
            'Debug.Print LibGlobals.LibTwice(2)',
            'Debug.Print LibProject.LibGlobals.LibTwice(2)',
        ),
    );
    check(
        'qualified by the project, by the module, and by both, the function is found',
        errors.length === 0,
        said(errors),
    );
}

console.log('\nwhat a referenced project keeps to itself:\n');

{
    const { errors } = await findingsFor(user('Debug.Print LibHidden()'));
    check(
        'a Private function of the referenced project is still not defined',
        errors.some((one) => /LibHidden/.test(one.message)),
        said(errors),
    );
}

{
    const { errors } = await findingsFor(user('Debug.Print LibInside()'));
    check(
        'nor is a Public one in an Option Private Module',
        errors.some((one) => /LibInside/.test(one.message)),
        said(errors),
    );
}

{
    const { errors } = await findingsFor(user('Debug.Print NotAnywhere'));
    check(
        'a name the referenced project does not have is still not defined',
        errors.some((one) => /NotAnywhere/.test(one.message)),
        said(errors),
    );
}

console.log('\nclasses of the referenced project:\n');

const widget = (extra) => [
    ...LIBRARY,
    {
        moduleName: 'Widget',
        type: 'class',
        source: ['Option Explicit', 'Public Size As Long'].join(CRLF),
        ...extra,
    },
];
const NAMES_WIDGET = user('Dim w As LibProject.Widget', 'Debug.Print w Is Nothing');

{
    const { errors } = await findingsFor(NAMES_WIDGET, {
        libraryModules: widget({ exposed: true }),
    });
    check(
        'an exposed class is a type the referencing project can name',
        errors.length === 0,
        said(errors),
    );
}

{
    const { errors } = await findingsFor(NAMES_WIDGET, {
        libraryModules: widget({ exposed: false }),
    });
    check('a class vouched for as not exposed is not', errors.length > 0, said(errors));
}

{
    // Three states: the saved file could not answer, so the host sent nothing. Unknown must not
    // be read as hidden, or code that compiles is reported.
    const { errors } = await findingsFor(NAMES_WIDGET, { libraryModules: widget({}) });
    check(
        'a class whose exposure nobody could vouch for is not reported',
        errors.length === 0,
        said(errors),
    );
}

console.log('\na referenced project that is not open here:\n');

{
    // Named, and no project to read: what it offers is unknown, and unknown is not "nothing".
    // The analyzer keeps quiet about a name such a project might have, which the VBE may well
    // compile, rather than reporting it as undefined.
    const { errors } = await findingsFor(USES, { references: 'unresolved', libraryOpen: false });
    check(
        'has its names left alone: what it offers is unknown, not empty',
        errors.length === 0,
        said(errors),
    );
}

console.log('\nthe referenced project changes:\n');

{
    const source = user('Debug.Print LibNew()');
    const { errors, libraryId, common } = await findingsFor(source);
    check(
        'a function the library does not have yet is not defined',
        errors.some((one) => /LibNew/.test(one.message)),
        said(errors),
    );

    // The library gains it. The using module's text, facts and project are all unchanged, so
    // only the referenced project's own generation can say the answer is stale.
    await call('project/open', {
        projectId: libraryId,
        generation: 2,
        modules: [
            ...LIBRARY,
            {
                moduleName: 'LibMore',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Function LibNew() As Long',
                    '    LibNew = 3',
                    'End Function',
                ].join(CRLF),
            },
        ],
        referenceNames: ['VBA', 'Excel', 'stdole', 'Office'],
        projectName: 'LibProject',
    });
    const { diagnostics } = await call('textDocument/diagnostics', common);
    const now = (diagnostics ?? []).filter((one) => one.severity === 'error');
    check(
        'and is once the library is seeded again with it, the using module untouched',
        now.length === 0,
        said(now),
    );

    // Seeded a third time without it: the answer has to follow the library back as well.
    await call('project/open', {
        projectId: libraryId,
        generation: 3,
        modules: LIBRARY,
        referenceNames: ['VBA', 'Excel', 'stdole', 'Office'],
        projectName: 'LibProject',
    });
    const gone = (await call('textDocument/diagnostics', common)).diagnostics.filter(
        (one) => one.severity === 'error',
    );
    check(
        'and is not again once the library loses it',
        gone.some((one) => /LibNew/.test(one.message)),
        said(gone),
    );

    // Closed and reopened at generation 1 with LibNew present: cache token must not collide with
    // the earlier generation 1 snapshot.
    await call('project/close', { projectId: libraryId });
    await call('project/open', {
        projectId: libraryId,
        generation: 1,
        modules: [
            ...LIBRARY,
            {
                moduleName: 'LibMore',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Function LibNew() As Long',
                    '    LibNew = 7',
                    'End Function',
                ].join(CRLF),
            },
        ],
        referenceNames: ['VBA', 'Excel', 'stdole', 'Office'],
        projectName: 'LibProject',
    });
    const reopened = (await call('textDocument/diagnostics', common)).diagnostics.filter(
        (one) => one.severity === 'error',
    );
    check(
        'and invalidates cached findings when reopened at generation 1 with different modules',
        reopened.length === 0,
        said(reopened),
    );
}

console.log('\ncompletion and hover against a referenced project:\n');

{
    const memberSource = [
        'Option Explicit',
        'Public Sub CheckCompletion()',
        '    Dim w As LibProject.Widget',
        '    w.',
        'End Sub',
    ].join(CRLF);
    const { common } = await findingsFor(memberSource, {
        libraryModules: [
            ...LIBRARY,
            {
                moduleName: 'Widget',
                type: 'class',
                exposed: true,
                source: [
                    'Option Explicit',
                    'Public Size As Long',
                    'Public Function Describe(ByVal prefix As String) As String',
                    '    Describe = prefix',
                    'End Function',
                ].join(CRLF),
            },
        ],
    });
    const dotOffset = memberSource.indexOf('w.') + 2;
    const comp = await call('textDocument/completion', {
        projectId: common.projectId,
        moduleName: 'Uses',
        moduleType: 'standard',
        source: memberSource,
        offset: dotOffset,
    });
    const labels = (comp.items ?? []).map((item) => item.label);
    check(
        'completion offers exposed class members from referenced VBA projects',
        labels.includes('Describe') && labels.includes('Size'),
        labels.join(', '),
    );

    const hoverSource = [
        'Option Explicit',
        'Public Sub CheckHover()',
        '    Dim w As LibProject.Widget',
        '    Debug.Print w.Describe("x")',
        'End Sub',
    ].join(CRLF);
    const hoverOffset = hoverSource.indexOf('Describe') + 2;
    const hov = await call('textDocument/hover', {
        projectId: common.projectId,
        moduleName: 'Uses',
        moduleType: 'standard',
        source: hoverSource,
        offset: hoverOffset,
    });
    check(
        'hover describes exposed class members from referenced VBA projects',
        Boolean(hov && hov.hover && /Describe/.test(hov.hover.signature ?? '')),
        hov?.hover?.signature ?? '(none)',
    );

    const projCompSource = [
        'Option Explicit',
        'Public Sub CheckProjectComp()',
        '    LibProject.',
        'End Sub',
    ].join(CRLF);
    const projDot = projCompSource.indexOf('LibProject.') + 'LibProject.'.length;
    const projComp = await call('textDocument/completion', {
        projectId: common.projectId,
        moduleName: 'Uses',
        moduleType: 'standard',
        source: projCompSource,
        offset: projDot,
    });
    const projLabels = (projComp.items ?? []).map((item) => item.label);
    check(
        'completion offers exposed members when qualified by referenced project name',
        projLabels.includes('LibTwice') && projLabels.includes('LibGlobals'),
        projLabels.join(', '),
    );
}

stop();

console.log(`\n${passed} passed, ${failures.length} failed`);
for (const failure of failures) {
    console.log(`  ${failure}`);
}
process.exit(failures.length === 0 ? 0 : 1);
