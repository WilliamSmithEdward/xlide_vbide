// The code behind an Access form, told it is one (#240).
//
// An Access form is an object in the database, not a component of the VBA project. The VBE
// lists `Form_Calculator` as a document module and says nothing else, so the host can send only
// that: a document, no class, no controls. The engine reads the rest from the database the
// project was opened from, with the reader the editor extension uses, and this holds the whole
// chain headlessly: `Me.` offers the form's members and its controls, `Me.Qty.` the text box's,
// a bare control name binds, and the code bar lists the form's objects.
//
// The databases are the analyzer's own fixtures, read from wherever this build reads the
// analyzer: the pin when one is set, the checkout next door otherwise.
//
//   node test/access-forms.mjs
//   node test/access-forms.mjs --exe

import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { analyzerPin } from '../pinned-analyzer.mjs';
import { reporter, startEngine } from './harness.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const analyzerSource = analyzerPin() ?? resolve(here, '..', '..', '..', 'xlide_vscode', 'src');
const binaries = join(analyzerSource, '..', 'tests', 'fixtures', 'binaries');
const DATABASE = join(binaries, 'AccessFormFixture.accdb');
const BOUND_DATABASE = join(binaries, 'AccessBoundFormFixture.accdb');

const { call, stop } = await startEngine('access-forms');
const { check, done } = reporter();

check('the analyzer fixtures are where this build reads the analyzer', () => {
    assert.ok(existsSync(DATABASE), DATABASE);
    assert.ok(existsSync(BOUND_DATABASE), BOUND_DATABASE);
});

const FORM = 'Form_Calculator';
const FORM_CODE = [
    'Option Compare Database',
    'Option Explicit',
    '',
    'Private Sub Form_Load()',
    '    Me.Caption = "Orders"',
    '    Me.Qty = 5',
    '    Qty = 6',
    '    Me.Lines.RowSource = ""',
    '    Me.Requery',
    '    Debug.Print Me.Qty.Width',
    'End Sub',
    '',
].join('\r\n');

const hello = await call('initialize', {});
check('the engine answers the handshake', () => assert.equal(hello.engine, 'xlide'));

/** What completion offers at the end of `typed`, put on a line of its own inside the handler. */
async function offered(projectId, moduleName, typed) {
    const source = FORM_CODE.replace('End Sub', `    ${typed}\r\nEnd Sub`);
    const answer = await call('textDocument/completion', {
        projectId,
        moduleName,
        source,
        offset: source.indexOf(typed) + typed.length,
        // What the host says on every request: the VBE knows the module only as a document.
        moduleType: 'document',
    });
    return answer.items.map((item) => item.label ?? item.name);
}

const findings = async (projectId) =>
    (
        await call('textDocument/diagnostics', {
            documentKey: `${projectId}/${FORM}`,
            projectId,
            generation: 1,
            source: FORM_CODE,
            moduleName: FORM,
            moduleType: 'document',
        })
    ).diagnostics;

// ---- a database that cannot be read: the name still says it is a form -------------------------
// Held exclusively, never saved, or a design added since the last save. Until this, the module
// was a plain document: Me. offered nothing and a bare control name was "Variable not defined".
await call('project/open', {
    projectId: 'Unread',
    generation: 1,
    host: 'access',
    filePath: join(binaries, 'NoSuchDatabase.accdb'),
    modules: [{ moduleName: FORM, source: FORM_CODE, type: 'document' }],
});

const unread = await offered('Unread', FORM, 'Me.');
check('with no database to read, Me. is still an Access form', () =>
    assert.ok(
        unread.includes('RecordSource') && unread.includes('Requery'),
        `offered ${unread.slice(0, 12).join(', ')}`,
    ),
);
check('and its controls are unknown, not invented', () =>
    assert.ok(!unread.includes('Qty'), `offered ${unread.slice(0, 12).join(', ')}`),
);

const unreadFindings = await findings('Unread');
check('a control the engine could not read is not called an undeclared variable', () =>
    assert.deepEqual(
        unreadFindings.filter((one) => /Qty|Lines|Requery|Caption/.test(one.message)),
        [],
        JSON.stringify(unreadFindings),
    ),
);

await call('project/open', {
    projectId: 'Plain',
    generation: 1,
    host: 'access',
    modules: [{ moduleName: 'Orders', source: FORM_CODE, type: 'standard' }],
});
const plain = await call('textDocument/completion', {
    projectId: 'Plain',
    moduleName: 'Orders',
    source: FORM_CODE,
    offset: FORM_CODE.indexOf('Me.Caption') + 3,
    moduleType: 'standard',
});
check('a standard module is not mistaken for a form: Me. offers no form member there', () =>
    assert.ok(!plain.items.some((item) => (item.label ?? item.name) === 'RecordSource')),
);

// ---- the same module, with the database it came from ------------------------------------------
await call('project/open', {
    projectId: 'Read',
    generation: 1,
    host: 'access',
    filePath: DATABASE,
    modules: [
        { moduleName: FORM, source: FORM_CODE, type: 'document' },
        { moduleName: 'Module1', source: 'Option Explicit\r\n', type: 'standard' },
    ],
});

const me = await offered('Read', FORM, 'Me.');
console.log(`  -> Me. offers ${me.length} member(s)`);
check("Me. offers the form's controls", () => {
    for (const control of ['Qty', 'Lines']) {
        assert.ok(me.includes(control), `no ${control} in ${me.slice(0, 20).join(', ')}`);
    }
});
check("and Access.Form's own members beside them", () => {
    for (const member of ['Requery', 'RecordSource', 'Caption']) {
        assert.ok(me.includes(member), `no ${member}`);
    }
});

const control = await offered('Read', FORM, 'Debug.Print Me.Qty.');
check("Me.Qty. offers the text box's members, Width among them", () =>
    assert.ok(
        control.includes('Width') && control.includes('SetFocus'),
        control.slice(0, 20).join(', '),
    ),
);

const bare = await offered('Read', FORM, 'Debug.Print Qty.');
check('a bare control name binds too: Qty. offers the same', () =>
    assert.ok(bare.includes('Width'), bare.slice(0, 20).join(', ')),
);

const barePrefix = await offered('Read', FORM, 'Qt');
check('typing a bare Access control prefix offers the control (#578)', () =>
    assert.ok(barePrefix.includes('Qty'), barePrefix.slice(0, 20).join(', ')),
);

const hover = await call('textDocument/hover', {
    projectId: 'Read',
    moduleName: FORM,
    source: FORM_CODE,
    offset: FORM_CODE.indexOf('Me.Qty = 5') + 4,
    moduleType: 'document',
});
check("hover reads Me.Qty as the form's text box", () => {
    const said = JSON.stringify(hover.hover ?? null);
    assert.ok(/Textbox/i.test(said), said);
});

const readFindings = await findings('Read');
check("the form's own members and controls are not findings", () =>
    assert.deepEqual(
        readFindings.filter((one) => /Qty|Lines|Requery|Caption|Width/.test(one.message)),
        [],
        JSON.stringify(readFindings),
    ),
);

const objects = (
    await call('textDocument/codeObjects', {
        projectId: 'Read',
        moduleName: FORM,
        moduleType: 'document',
    })
).objects;
const eventsOf = (name) =>
    objects.find((one) => one.name === name)?.events.map((one) => one.name) ?? [];
console.log(`  -> the code bar lists ${objects.map((one) => one.name).join(', ')}`);
check('the code bar lists the form and its controls as objects', () => {
    assert.ok(
        eventsOf('Form').includes('Load'),
        `Form: ${eventsOf('Form').slice(0, 8).join(', ')}`,
    );
    assert.ok(
        eventsOf('Qty').includes('AfterUpdate'),
        `Qty: ${eventsOf('Qty').slice(0, 8).join(', ')}`,
    );
});
const defaultOf = (name) => objects.find((one) => one.name === name)?.defaultEvent;
console.log(
    `  -> picked, each writes ${objects.map((one) => `${one.name}_${one.defaultEvent ?? '?'}`).join(', ')}`,
);
check('picking an object writes the first event of its interface, as the native list does', () => {
    // The Access type library flags no default; these are the first function of each event
    // interface in MSACC.OLB: _FormEvents2, DispTextBoxEvents, DispCommandButtonEvents,
    // DispListBoxEvents and DispSectionEvents.
    assert.deepEqual(['Form', 'Qty', 'AddLine', 'Lines', 'Detail'].map(defaultOf), [
        'Load',
        'BeforeUpdate',
        'Click',
        'BeforeUpdate',
        'Click',
    ]);
});
check('and not a UserForm, which an Access form is not', () =>
    assert.ok(!objects.some((one) => one.name === 'UserForm')),
);

// Semantic tokens on Me.<Control>.<Method> inside an Access form resolve through meProjectType.
const accessMethodSrc = FORM_CODE.replace('Me.Requery', 'Me.Requery\r\n    Me.Lines.AddItem "x"');
const accessTokens = (
    await call('textDocument/semanticTokens', {
        projectId: 'Read',
        moduleName: FORM,
        source: accessMethodSrc,
        moduleType: 'document',
    })
).tokens;
const addItemTokens = accessTokens.filter(
    (token) => accessMethodSrc.slice(token.start, token.end) === 'AddItem',
);
check('Access form semantic tokens paint Me.Lines.AddItem as a function via meProjectType', () =>
    assert.ok(
        addItemTokens.some((token) => token.type === 'function'),
        JSON.stringify(addItemTokens),
    ),
);

// WithEvents against an Access host class uses the host model when the sweep has no Access table.
const ACCESS_WATCHER = 'Option Explicit\r\nPrivate WithEvents frm As Access.Form\r\n';
await call('project/open', {
    projectId: 'AccessWithEvents',
    generation: 1,
    host: 'access',
    modules: [{ moduleName: 'FormWatcher', source: ACCESS_WATCHER, type: 'class' }],
});
const accessWatcherObjects = (
    await call('textDocument/codeObjects', {
        projectId: 'AccessWithEvents',
        moduleName: 'FormWatcher',
        moduleType: 'class',
    })
).objects;
check('Access class WithEvents Access.Form lists Access form events', () => {
    const frmEvents =
        accessWatcherObjects.find((one) => one.name === 'frm')?.events.map((e) => e.name) ?? [];
    assert.ok(frmEvents.includes('Load'), JSON.stringify(frmEvents));
});

// Controls with spaces in their names carry bracketed insertText for member completion.
const SPACED_CODE = 'Option Explicit\r\nPublic Sub Probe()\r\n    Me.\r\nEnd Sub\r\n';
await call('project/open', {
    projectId: 'AccessSpaced',
    generation: 1,
    host: 'access',
    modules: [
        {
            moduleName: 'Form_Spaced',
            source: SPACED_CODE,
            type: 'document',
            designerClass: 'Access.Form',
            implicitMembers: [{ name: 'First Name', type: 'Access.TextBox' }],
        },
    ],
});
const spacedItems = (
    await call('textDocument/completion', {
        projectId: 'AccessSpaced',
        moduleName: 'Form_Spaced',
        source: SPACED_CODE,
        offset: SPACED_CODE.indexOf('Me.') + 3,
        moduleType: 'document',
    })
).items;
const firstNameItem = spacedItems.find((item) => item.label === 'First Name');
check('member completion wraps non-identifier control names in brackets for insertText', () =>
    assert.equal(firstNameItem?.insertText, '[First Name]', JSON.stringify(firstNameItem)),
);

const bareSpacedCode = 'Option Explicit\r\nPublic Sub Probe()\r\n    Fir\r\nEnd Sub\r\n';
const bareSpacedItems = (
    await call('textDocument/completion', {
        projectId: 'AccessSpaced',
        moduleName: 'Form_Spaced',
        source: bareSpacedCode,
        offset: bareSpacedCode.indexOf('Fir') + 3,
        moduleType: 'document',
    })
).items;
const bareFirstNameItem = bareSpacedItems.find((item) => item.label === 'First Name');
check('bare control completion wraps non-identifier control names in brackets for insertText', () =>
    assert.equal(bareFirstNameItem?.insertText, '[First Name]', JSON.stringify(bareFirstNameItem)),
);

// ---- a bound form: the record source's fields are members too ---------------------------------
await call('project/open', {
    projectId: 'Bound',
    generation: 1,
    host: 'access',
    filePath: BOUND_DATABASE,
    modules: [{ moduleName: 'Form_Orders', source: FORM_CODE, type: 'document' }],
});
const bound = await offered('Bound', 'Form_Orders', 'Me.');
check("a bound form offers its record source's fields beside its controls", () => {
    for (const member of ['Amount', 'Qty', 'Order_Date']) {
        assert.ok(bound.includes(member), `no ${member} in ${bound.slice(0, 30).join(', ')}`);
    }
});

// ---- only Access has designs outside the project ----------------------------------------------
await call('project/open', {
    projectId: 'Elsewhere',
    generation: 1,
    host: 'excel',
    filePath: DATABASE,
    modules: [{ moduleName: FORM, source: FORM_CODE, type: 'document' }],
});
const elsewhere = await offered('Elsewhere', FORM, 'Me.');
check('in another host a file path changes nothing', () =>
    assert.ok(
        !elsewhere.includes('Qty') && !elsewhere.includes('RecordSource'),
        elsewhere.slice(0, 12).join(', '),
    ),
);

// Back to the host every other test file assumes, for an engine shared by a later run.
await call('project/open', { projectId: 'Reset', generation: 1, host: 'excel', modules: [] });

await stop();
process.exit(done());
