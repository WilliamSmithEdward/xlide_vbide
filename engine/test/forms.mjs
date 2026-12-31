// The form language over the pipe: controls the DESIGNER declares, not the text.
//
// Every other module kind declares its names in its own source. A form does not: the host reads
// the designer and seeds each control as an implicit member (xlide_vscode#17), and the analyzer
// is supposed to treat them as declared everywhere - completion, hover, diagnostics, and now
// semantic colouring (#20), whose acceptance table is exact enough to pin verbatim: a RESOLVED
// METHOD call on a control paints `function`, and everything else - a property read, an
// unresolved member, the same text in a module with no controls - paints nothing.
//
// This file exists because the seeding is a chain with three links (host seed, engine
// pass-through, analyzer resolution) and the middle link is this repo's. The analyzer's own
// tests hold the third link still; the live designer suite holds the first against a real
// workbook; this holds the middle one headlessly, so a break in it fails a commit rather than
// a live run.
//
//   node test/forms.mjs
//   node test/forms.mjs --exe

import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('forms');
const { check, done } = reporter();

/*
 * The acceptance table's expressions, one per line, in a form whose controls are seeded below.
 * `Me.Hide` engages through meType rather than through a control, so it exercises the OTHER
 * field of the pass-through; `Me.RegionPick.AddItem` is the same resolved call reached through
 * the form, which upstream pins as painting identically.
 */
const FORM_CODE = [
    'Option Explicit',
    '',
    'Private Sub Describe()',
    '    RegionPick.AddItem "North"',
    '    NameBox.SetFocus',
    '    Me.Hide',
    '    Taxable.Value = True',
    '    RegionPick.NotAMember',
    '    Me.RegionPick.AddItem "South"',
    'End Sub',
    '',
].join('\r\n');

const CONTROLS = [
    { name: 'RegionPick', type: 'MSForms.ComboBox' },
    { name: 'NameBox', type: 'MSForms.TextBox' },
    { name: 'Taxable', type: 'MSForms.CheckBox' },
];

const hello = await call('initialize', {});
check('the engine answers the handshake', () => assert.equal(hello.engine, 'xlide'));

const opened = await call('project/open', {
    projectId: 'Forms',
    generation: 1,
    modules: [
        { moduleName: 'EntryForm', source: FORM_CODE, type: 'userform', implicitMembers: CONTROLS },
    ],
});
check('a form module opens with its designer seed', () => assert.equal(opened.modules, 1));

const coloured = await call('textDocument/semanticTokens', {
    projectId: 'Forms',
    moduleName: 'EntryForm',
    source: FORM_CODE,
    moduleType: 'userform',
});

console.log(`  -> ${coloured.tokens.length} semantic token(s):`);
for (const token of coloured.tokens) {
    console.log(`     ${token.type} ${JSON.stringify(FORM_CODE.slice(token.start, token.end))}`);
}

/** Every token whose span is exactly the given word. */
const over = (word) =>
    coloured.tokens.filter((token) => FORM_CODE.slice(token.start, token.end) === word);

check('a resolved method call paints as a function: RegionPick.AddItem, both mentions', () => {
    const hits = over('AddItem');
    assert.equal(hits.length, 2, 'the plain call and the Me.-qualified one');
    assert.ok(
        hits.every((token) => token.type === 'function'),
        `types were ${hits.map((token) => token.type).join(', ')}`,
    );
});

check('a method from the Control BASE class resolves too: NameBox.SetFocus', () => {
    // SetFocus is not in TextBox's own dump - it lives on MSForms.Control, which the library
    // declares once and the surface lookup merges into every placed control (#20's side find).
    const hits = over('SetFocus');
    assert.equal(hits.length, 1);
    assert.equal(hits[0].type, 'function');
});

check('Me engages as the form itself: Me.Hide paints', () => {
    const hits = over('Hide');
    assert.equal(hits.length, 1);
    assert.equal(hits[0].type, 'function');
});

check('a property stays as it is: Taxable.Value takes no token', () =>
    assert.deepEqual(over('Value'), []),
);

check('an unresolved member is never painted: RegionPick.NotAMember takes no token', () =>
    assert.deepEqual(over('NotAMember'), []),
);

check('tokens arrive in position order, which the surface encodes as deltas', () => {
    for (let i = 1; i < coloured.tokens.length; i++) {
        assert.ok(
            coloured.tokens[i].start >= coloured.tokens[i - 1].start,
            `token ${i} starts before token ${i - 1}`,
        );
    }
});

/*
 * The same text in a STANDARD module: no controls seeded, no MSForms Me. Nothing may paint -
 * this is the table's last row generalised, and it is also the meType gate: a module whose Me
 * is not MSForms must not engage the collector.
 */
await call('project/open', {
    projectId: 'FormsPlain',
    generation: 1,
    modules: [{ moduleName: 'Plain', source: FORM_CODE, type: 'standard' }],
});

const plain = await call('textDocument/semanticTokens', {
    projectId: 'FormsPlain',
    moduleName: 'Plain',
    source: FORM_CODE,
    moduleType: 'standard',
});

check('the same text in a module with no controls paints no calls', () => {
    const painted = plain.tokens
        .filter((token) => token.type === 'function')
        .map((token) => FORM_CODE.slice(token.start, token.end));
    assert.deepEqual(painted, []);
});

/*
 * The base-class merge reaches completion through the same seed: NameBox. offers what
 * MSForms.Control declares alongside what TextBox does, and none of the `_`-prefixed dispatch
 * internals the VBE's own list hides.
 */
const caret = FORM_CODE.indexOf('NameBox.') + 'NameBox.'.length;
const completions = await call('textDocument/completion', {
    projectId: 'Forms',
    moduleName: 'EntryForm',
    source: FORM_CODE,
    offset: caret,
    moduleType: 'userform',
});

check('NameBox. offers the base class alongside its own members', () => {
    const labels = (completions.items ?? []).map((item) => item.label);
    for (const wanted of ['SetFocus', 'Move', 'Visible', 'Text']) {
        assert.ok(labels.includes(wanted), `expected ${wanted} among ${labels.length} items`);
    }
    assert.ok(!labels.includes('AddItem'), 'a TextBox must not offer a ComboBox member');
});

check('the dispatch internals stay hidden, the way the VBE hides them', () => {
    const underscored = (completions.items ?? [])
        .map((item) => item.label)
        .filter((label) => label.startsWith('_'));
    assert.deepEqual(underscored, []);
});

/*
 * BARE CONTROL COMPLETIONS AND CANONICAL CASING (#578): typing a control's name directly in a
 * form's code-behind (without `Me.`) must offer the control alongside any matching event handler
 * procedures, respect VBA shadowing (locals/params > controls > host globals), honor grammar
 * boundaries (never after `.`, `!`, `As`, `New`, declaration introducers, labels, or in strings
 * and comments), and canonically case bare control references on typing.
 */
const BARE_FORM_CODE = [
    'Option Explicit',
    '',
    'Private Sub spProductNumber_Change()',
    '    Dim NameBox As String',
    '    NameBox = "local"',
    'End Sub',
    '',
    'Private Sub Helper(ByVal Taxable As Boolean)',
    '    Debug.Print Taxable',
    'End Sub',
    '',
].join('\r\n');

const BARE_CONTROLS = [
    { name: 'spProductNumber', type: 'MSForms.SpinButton' },
    { name: 'RegionPick', type: 'MSForms.ComboBox' },
    { name: 'NameBox', type: 'MSForms.TextBox' },
    { name: 'Taxable', type: 'MSForms.CheckBox' },
    { name: 'ボタン1', type: 'MSForms.CommandButton' },
];

await call('project/open', {
    projectId: 'BareControls',
    generation: 1,
    modules: [
        {
            moduleName: 'ProductForm',
            source: BARE_FORM_CODE,
            type: 'userform',
            implicitMembers: BARE_CONTROLS,
        },
        {
            moduleName: 'PlainMod',
            source: BARE_FORM_CODE,
            type: 'standard',
        },
    ],
});

const bareCompleteInSub = async (line, triggerCharacter) => {
    const marker = '    NameBox = "local"';
    const source = BARE_FORM_CODE.replace(marker, `${marker}\r\n    ${line}`);
    const offset = source.indexOf(`\r\n    ${line}`) + `\r\n    ${line}`.length;
    return (
        await call('textDocument/completion', {
            projectId: 'BareControls',
            moduleName: 'ProductForm',
            source,
            offset,
            moduleType: 'userform',
            ...(triggerCharacter ? { triggerCharacter } : {}),
        })
    ).items;
};

const sppItems = await bareCompleteInSub('spp');
check('typing a bare control prefix offers the control beside its event handler (#578)', () => {
    const ctrl = sppItems.find((item) => item.label === 'spProductNumber');
    const handler = sppItems.find((item) => item.label === 'spProductNumber_Change');
    assert.ok(ctrl, `expected spProductNumber in ${JSON.stringify(sppItems.map((i) => i.label))}`);
    assert.ok(handler, 'expected spProductNumber_Change alongside the control');
    assert.equal(ctrl.kind, 'property');
    assert.equal(ctrl.detail, 'Control on the form As SpinButton');
    assert.ok(
        ctrl.documentation?.includes('spProductNumber As MSForms.SpinButton'),
        ctrl.documentation,
    );
    assert.ok(ctrl.documentation?.includes('Control on the ProductForm form'), ctrl.documentation);
});

const moduleLevelSrc = `Option Explicit\r\nspp\r\n${BARE_FORM_CODE.slice('Option Explicit\r\n'.length)}`;
const moduleLevelItems = (
    await call('textDocument/completion', {
        projectId: 'BareControls',
        moduleName: 'ProductForm',
        source: moduleLevelSrc,
        offset: 'Option Explicit\r\nspp'.length,
        moduleType: 'userform',
    })
).items;
check('module-level bare prefix also offers the control beside its event handler (#578)', () => {
    const labels = moduleLevelItems.map((item) => item.label);
    assert.ok(labels.includes('spProductNumber'), JSON.stringify(labels));
    assert.ok(labels.includes('spProductNumber_Change'), JSON.stringify(labels));
});

const regItems = await bareCompleteInSub('Reg');
check('a control with no event handler still appears in bare completions', () => {
    const ctrl = regItems.find((item) => item.label === 'RegionPick');
    assert.ok(ctrl, JSON.stringify(regItems.map((i) => i.label)));
    assert.equal(ctrl.detail, 'Control on the form As ComboBox');
});

const bracketedBareItems = await bareCompleteInSub('[spP');
check('bracketed bare control prefix `[spP` matches implicit form controls (#578)', () => {
    const ctrl = bracketedBareItems.find((item) => item.label === 'spProductNumber');
    assert.ok(ctrl, JSON.stringify(bracketedBareItems.map((i) => i.label)));
});

const emptyPrefixItems = await bareCompleteInSub('');
check('Ctrl+Space with an empty prefix lists all unshadowed controls', () => {
    const labels = emptyPrefixItems.map((item) => item.label);
    for (const wanted of ['spProductNumber', 'RegionPick', 'Taxable', 'ボタン1']) {
        assert.ok(labels.includes(wanted), `expected ${wanted} in empty-prefix completions`);
    }
});

const unicodeItems = await bareCompleteInSub('ボタ');
check('non-ASCII control names match bare identifier prefixes', () => {
    assert.ok(
        unicodeItems.some((item) => item.label === 'ボタン1'),
        JSON.stringify(unicodeItems.map((i) => i.label)),
    );
});

const shadowedLocalItems = await bareCompleteInSub('Name');
check('a local variable shadows a control of the same name without duplicating it', () => {
    const matches = shadowedLocalItems.filter((item) => item.label === 'NameBox');
    assert.equal(matches.length, 1, JSON.stringify(matches));
    assert.equal(matches[0].kind, 'variable');
    assert.equal(matches[0].detail, 'local variable As String');
});

const paramShadowSource = BARE_FORM_CODE.replace(
    '    Debug.Print Taxable',
    '    Debug.Print Taxable\r\n    Tax',
);
const shadowedParamItems = (
    await call('textDocument/completion', {
        projectId: 'BareControls',
        moduleName: 'ProductForm',
        source: paramShadowSource,
        offset: paramShadowSource.indexOf('\r\n    Tax') + '\r\n    Tax'.length,
        moduleType: 'userform',
    })
).items;
check('a parameter shadows a control of the same name without duplicating it', () => {
    const matches = shadowedParamItems.filter((item) => item.label === 'Taxable');
    assert.equal(matches.length, 1, JSON.stringify(matches));
    assert.equal(matches[0].kind, 'parameter');
});

for (const [label, snippet] of [
    ['after dot on unknown receiver', 'UnknownObj.Reg'],
    ['after bang dictionary operator', 'rs!Reg'],
    ['after As in type clause', 'Dim x As Reg'],
    ['after New in object creation', 'Dim x As New Reg'],
    ['after Dim declaration introducer', 'Dim Reg'],
    ['after second declarator comma', 'Dim a As Long, Reg'],
    ['after Const declaration introducer', 'Const Reg'],
    ['after GoTo label keyword', 'GoTo Reg'],
    ['after On Error GoTo label keyword', 'On Error GoTo Reg'],
    ['after Resume label keyword', 'Resume Reg'],
    ['after Implements keyword', 'Implements Reg'],
    ['after TypeOf ... Is operand', 'If TypeOf x Is Reg'],
    ['inside a string literal', 'Dim s As String: s = "Reg'],
    ['inside a comment', "' Reg"],
]) {
    const blocked = await bareCompleteInSub(snippet);
    check(`bare controls stay out of non-expression slots: ${label}`, () => {
        assert.ok(
            !blocked.some((item) => item.label === 'RegionPick'),
            `RegionPick should not appear for ${JSON.stringify(snippet)}`,
        );
    });
}

const paramDeclSrc = BARE_FORM_CODE.replace(
    'Private Sub Helper(ByVal Taxable As Boolean)',
    'Private Sub Helper(ByVal Reg',
);
const paramDeclItems = (
    await call('textDocument/completion', {
        projectId: 'BareControls',
        moduleName: 'ProductForm',
        source: paramDeclSrc,
        offset: paramDeclSrc.indexOf('ByVal Reg') + 'ByVal Reg'.length,
        moduleType: 'userform',
    })
).items;
check('bare controls stay out of procedure parameter declarations', () => {
    assert.ok(!paramDeclItems.some((item) => item.label === 'RegionPick'));
});

for (const [label, snippet] of [
    ['after Call', 'Call Reg'],
    ['after With', 'With Reg'],
    ['after Set assignment =', 'Set x = Reg'],
    ['inside array bound expression', 'Dim arr(Reg'],
    ['inside Boolean assignment prefix', 'Taxable.Value = Tax'],
]) {
    const allowed = await bareCompleteInSub(snippet);
    check(`bare controls appear in expression slots: ${label}`, () => {
        const expected = snippet.endsWith('Tax') ? 'Taxable' : 'RegionPick';
        assert.ok(
            allowed.some((item) => item.label === expected),
            `expected ${expected} for ${JSON.stringify(snippet)}`,
        );
    });
}

const plainBareSrc = BARE_FORM_CODE.replace(
    '    NameBox = "local"',
    '    NameBox = "local"\r\n    Reg',
);
const plainBareItems = (
    await call('textDocument/completion', {
        projectId: 'BareControls',
        moduleName: 'PlainMod',
        source: plainBareSrc,
        offset: plainBareSrc.indexOf('\r\n    Reg') + '\r\n    Reg'.length,
        moduleType: 'standard',
    })
).items;
check('a standard module without implicitMembers offers no form controls', () => {
    assert.ok(!plainBareItems.some((item) => item.label === 'RegionPick'));
});

const autoEqualNonEnum = await bareCompleteInSub('x =', '=');
check('auto-trigger = in a non-enum slot stays quiet even when controls exist', () => {
    assert.deepEqual(autoEqualNonEnum, []);
});

// Bare control canonical casing (single token and full line), honoring local shadowing.
const CASE_LINE = '    spproductnumber.BackColor = 0';
const caseSrc = BARE_FORM_CODE.replace(
    '    NameBox = "local"',
    `    NameBox = "local"\r\n${CASE_LINE}`,
);
const caseLineStart = caseSrc.indexOf(CASE_LINE);
const caseWordStart = caseSrc.indexOf('spproductnumber');
const caseWordEnd = caseWordStart + 'spproductnumber'.length;

const singleCase = await call('textDocument/canonicalCase', {
    projectId: 'BareControls',
    moduleName: 'ProductForm',
    source: caseSrc,
    start: caseWordStart,
    end: caseWordEnd,
    single: true,
    moduleType: 'userform',
});
check('canonicalCase (single) recases a bare control name to its designer spelling', () => {
    assert.deepEqual(singleCase.edits, [
        { start: caseWordStart, end: caseWordEnd, text: 'spProductNumber' },
    ]);
});

const lineCase = await call('textDocument/canonicalCase', {
    projectId: 'BareControls',
    moduleName: 'ProductForm',
    source: caseSrc,
    start: caseLineStart,
    end: caseLineStart + CASE_LINE.length,
    single: false,
    moduleType: 'userform',
});
check('canonicalCase (line) recases a bare control name to its designer spelling', () => {
    assert.ok(
        lineCase.edits.some(
            (edit) =>
                edit.start === caseWordStart &&
                edit.end === caseWordEnd &&
                edit.text === 'spProductNumber',
        ),
        JSON.stringify(lineCase.edits),
    );
});

const SHADOW_CASE_SRC = [
    'Option Explicit',
    'Private Sub Probe()',
    '    Dim regionpick As String',
    '    regionpick = "local"',
    'End Sub',
    '',
].join('\r\n');
const shadowUseStart = SHADOW_CASE_SRC.lastIndexOf('regionpick');
const shadowCase = await call('textDocument/canonicalCase', {
    projectId: 'BareControls',
    moduleName: 'ProductForm',
    source: SHADOW_CASE_SRC,
    start: shadowUseStart,
    end: shadowUseStart + 'regionpick'.length,
    single: true,
    moduleType: 'userform',
});
check('canonicalCase lets a local variable keep its own casing over a shadowed control', () => {
    assert.deepEqual(shadowCase.edits, []);
});

/*
 * AN EMPTY CONTROL LIST IS AN ANSWER. Upstream proves a member ABSENT on a form only when the
 * host vouched for the control list - an EMPTY array included (xlide_vscode#26) - and the shim
 * folded "walked the designer, found nothing" into null until 2026-08-19, which silenced every
 * unknown-member finding on a control-less form. Both sides of the contract are pinned: a
 * supplied empty list proves absence; an absent list proves nothing.
 */
const POKE = 'Public Sub Poke()\r\n    Bare.Nope\r\nEnd Sub\r\n';
await call('project/open', {
    projectId: 'EmptyKnown',
    generation: 1,
    modules: [
        {
            moduleName: 'Bare',
            source: 'Option Explicit\r\n',
            type: 'userform',
            implicitMembers: [],
        },
        { moduleName: 'Uses', source: POKE, type: 'standard' },
    ],
});

const emptyKnown = await call('textDocument/diagnostics', {
    documentKey: 'EmptyKnown/Uses',
    projectId: 'EmptyKnown',
    generation: 1,
    source: POKE,
    moduleName: 'Uses',
    moduleType: 'standard',
});

check('a vouched-for EMPTY form proves absence: Bare.Nope is a finding', () => {
    assert.ok(
        emptyKnown.diagnostics.some((one) => one.message.includes('Nope')),
        `expected an unknown-member finding; got ${JSON.stringify(emptyKnown.diagnostics)}`,
    );
});

await call('project/open', {
    projectId: 'EmptyUnknown',
    generation: 1,
    modules: [
        { moduleName: 'Bare', source: 'Option Explicit\r\n', type: 'userform' },
        { moduleName: 'Uses', source: POKE, type: 'standard' },
    ],
});

const emptyUnknown = await call('textDocument/diagnostics', {
    documentKey: 'EmptyUnknown/Uses',
    projectId: 'EmptyUnknown',
    generation: 1,
    source: POKE,
    moduleName: 'Uses',
    moduleType: 'standard',
});

check('an unvouched form proves nothing: no control list, no absence claim', () => {
    assert.ok(
        !emptyUnknown.diagnostics.some((one) => one.message.includes('Nope')),
        `an absent list must stay silent; got ${JSON.stringify(emptyUnknown.diagnostics)}`,
    );
});

/*
 * AND THE FINGERPRINT SEES A DESIGNER CHANGE. The diagnostics memo replays an answer while
 * the cross-module facts hold still, and a control list can change without a single source
 * changing - a designer apply is exactly that. The fingerprint's index ignored implicit
 * members until 2026-08-19, so a removed control kept resolving as a ghost across a reseed:
 * same sources, same fingerprint, replayed findings. This is that regression, as a sequence.
 */
const GHOST = 'Public Sub Poke()\r\n    Wardrobe.Zed.Visible = True\r\nEnd Sub\r\n';
const wardrobe = (members) => [
    {
        moduleName: 'Wardrobe',
        source: 'Option Explicit\r\n',
        type: 'userform',
        implicitMembers: members,
    },
    { moduleName: 'Pokes', source: GHOST, type: 'standard' },
];
const ghostDiag = (generation) =>
    call('textDocument/diagnostics', {
        documentKey: 'Ghost/Pokes',
        projectId: 'Ghost',
        generation,
        source: GHOST,
        moduleName: 'Pokes',
        moduleType: 'standard',
    });

await call('project/open', {
    projectId: 'Ghost',
    generation: 1,
    modules: wardrobe([{ name: 'Zed', type: 'MSForms.TextBox' }]),
});
const withControl = await ghostDiag(1);
await call('project/open', { projectId: 'Ghost', generation: 2, modules: wardrobe([]) });
const withoutControl = await ghostDiag(2);

check(
    'a control that exists resolves; removed across a reseed, it is a finding, not a ghost',
    () => {
        assert.ok(
            !withControl.diagnostics.some((one) => one.message.includes('Zed')),
            `Zed exists at generation 1; got ${JSON.stringify(withControl.diagnostics)}`,
        );
        assert.ok(
            withoutControl.diagnostics.some((one) => one.message.includes('Zed')),
            `the same text after the removal must flag; got ${JSON.stringify(withoutControl.diagnostics)}`,
        );
    },
);

/*
 * THE COLLECTORS' LAST TWO BLIND SPOTS, filed 2026-08-19 and fixed the same day (xlide_vscode
 * #30 and #31, landed with 4.0.2 and consumed in engine/src/semantic.ts - the global collector
 * takes the controls as shadows, the method collector takes meType). These were watcher rows
 * that announced the fixes' arrival; they pin the fixed behaviour now.
 */
const SHADOWED = 'Public Sub T()\r\n    ActiveSheet.Clear\r\nEnd Sub\r\n';
await call('project/open', {
    projectId: 'ShadowTint',
    generation: 1,
    modules: [
        {
            moduleName: 'F',
            source: SHADOWED,
            type: 'userform',
            implicitMembers: [{ name: 'ActiveSheet', type: 'MSForms.ListBox' }],
        },
    ],
});
const shadowTint = await call('textDocument/semanticTokens', {
    projectId: 'ShadowTint',
    moduleName: 'F',
    source: SHADOWED,
    moduleType: 'userform',
});

check(
    "a control named like a host global wins the binding: no tint, and Clear is the ListBox's",
    () => {
        const receiver = shadowTint.tokens.filter(
            (token) => SHADOWED.slice(token.start, token.end) === 'ActiveSheet',
        );
        assert.deepEqual(
            receiver,
            [],
            `the control must not wear the host global's tint; it wore ${JSON.stringify(receiver)}`,
        );
        const clear = shadowTint.tokens.filter(
            (token) => SHADOWED.slice(token.start, token.end) === 'Clear',
        );
        assert.equal(clear.length, 1, `Clear took ${clear.length} token(s)`);
        assert.equal(clear[0].type, 'function');
    },
);

const shadowBareSrc = 'Public Sub T()\r\n    ActiveS\r\nEnd Sub\r\n';
const shadowBareItems = (
    await call('textDocument/completion', {
        projectId: 'ShadowTint',
        moduleName: 'F',
        source: shadowBareSrc,
        offset: shadowBareSrc.indexOf('ActiveS') + 'ActiveS'.length,
        moduleType: 'userform',
    })
).items;
check(
    'a control named like a host global wins bare completion without duplicating the global',
    () => {
        const matches = shadowBareItems.filter((item) => item.label === 'ActiveSheet');
        assert.equal(matches.length, 1, JSON.stringify(matches));
        assert.equal(matches[0].kind, 'property');
        assert.equal(matches[0].detail, 'Control on the form As ListBox');
    },
);

await call('project/open', {
    projectId: 'ShadowCase',
    generation: 1,
    modules: [
        {
            moduleName: 'F',
            source: 'Option Explicit\r\nPublic Sub T()\r\n    activesheet.Clear\r\nEnd Sub\r\n',
            type: 'userform',
            implicitMembers: [{ name: 'activeSheet', type: 'MSForms.ListBox' }],
        },
    ],
});
const shadowGlobalCaseSrc =
    'Option Explicit\r\nPublic Sub T()\r\n    activesheet.Clear\r\nEnd Sub\r\n';
const shadowGlobalStart = shadowGlobalCaseSrc.indexOf('activesheet');
const shadowGlobalCase = await call('textDocument/canonicalCase', {
    projectId: 'ShadowCase',
    moduleName: 'F',
    source: shadowGlobalCaseSrc,
    start: shadowGlobalStart,
    end: shadowGlobalStart + 'activesheet'.length,
    single: true,
    moduleType: 'userform',
});
check('canonicalCase uses a shadowing control casing instead of the host global spelling', () => {
    assert.deepEqual(shadowGlobalCase.edits, [
        {
            start: shadowGlobalStart,
            end: shadowGlobalStart + 'activesheet'.length,
            text: 'activeSheet',
        },
    ]);
});

const ME_DOC = 'Public Sub T()\r\n    Me.Calculate\r\n    Sheet1.Calculate\r\nEnd Sub\r\n';
await call('project/open', {
    projectId: 'MeDoc',
    generation: 1,
    modules: [
        { moduleName: 'Sheet1', source: ME_DOC, type: 'document', documentType: 'worksheet' },
    ],
});
const meDoc = await call('textDocument/semanticTokens', {
    projectId: 'MeDoc',
    moduleName: 'Sheet1',
    source: ME_DOC,
    moduleType: 'document',
});

check('Me.Calculate and Sheet1.Calculate paint as one thing: both mentions, both calls', () => {
    const calculates = meDoc.tokens.filter(
        (token) => ME_DOC.slice(token.start, token.end) === 'Calculate',
    );
    assert.equal(
        calculates.length,
        2,
        `both the Me-qualified and the code-name mention paint; got ${JSON.stringify(calculates)}`,
    );
    assert.ok(
        calculates.every((token) => token.type === 'function'),
        `types were ${calculates.map((token) => token.type).join(', ')}`,
    );
});

/*
 * MEMBER ACCESS FOLLOWS A CONTROL MEMBER INTO WHAT IT RETURNS (xlide_vscode#32, filed on the
 * owner's screenshot - "caption doesn't have a rollover" - and fixed the same day): TabStrip's
 * SelectedItem hovers `As Tab`, and the surface INSIDE the returned Tab now answers too, the
 * way a host chain always did. Upstream's own boundary stands: a primitive or Object-typed
 * return still ends the chain, the way the VBE's own list does.
 */
const CHAIN_DOT = 'Private Sub T()\r\n    Views.SelectedItem.\r\nEnd Sub\r\n';
await call('project/open', {
    projectId: 'Chain',
    generation: 1,
    modules: [
        {
            moduleName: 'TabForm',
            source: CHAIN_DOT,
            type: 'userform',
            implicitMembers: [{ name: 'Views', type: 'MSForms.TabStrip' }],
        },
    ],
});
const chainItems = await call('textDocument/completion', {
    projectId: 'Chain',
    moduleName: 'TabForm',
    source: CHAIN_DOT,
    offset: CHAIN_DOT.indexOf('SelectedItem.') + 'SelectedItem.'.length,
    moduleType: 'userform',
});
const DIRECT_DOT = 'Private Sub T()\r\n    Views.\r\nEnd Sub\r\n';
const directItems = await call('textDocument/completion', {
    projectId: 'Chain',
    moduleName: 'TabForm',
    source: DIRECT_DOT,
    offset: DIRECT_DOT.indexOf('Views.') + 'Views.'.length,
    moduleType: 'userform',
});

check('a control member resolves directly, and the object it returns resolves too', () => {
    assert.ok(
        (directItems.items ?? []).some((item) => item.label === 'SelectedItem'),
        `Views. must offer SelectedItem; got ${directItems.items?.length ?? 0} item(s)`,
    );
    assert.ok(
        (chainItems.items ?? []).some((item) => item.label === 'Caption'),
        `Views.SelectedItem. must offer the Tab's Caption; got ${chainItems.items?.length ?? 0} item(s)`,
    );
});

const CHAIN_HOVER =
    'Private Sub T()\r\n    Dim t As String\r\n    t = Views.SelectedItem.Caption\r\nEnd Sub\r\n';
const chainHover = await call('textDocument/hover', {
    projectId: 'Chain',
    moduleName: 'TabForm',
    source: CHAIN_HOVER,
    offset: CHAIN_HOVER.lastIndexOf('Caption') + 3,
    moduleType: 'userform',
});

check("and the rollover that started it answers: SelectedItem.Caption hovers as the Tab's", () => {
    assert.ok(chainHover.hover, 'expected a hover');
    assert.ok(
        /Caption/.test(chainHover.hover.signature),
        `signature was '${chainHover.hover.signature}'`,
    );
});

/*
 * HOST CONSTANTS PAINT AS ONE FAMILY (xlide_vscode#35, filed and fixed 2026-08-19): every
 * resolved host constant emits `enumMember` from the globals collector's own walk - the
 * curated nineteen and the thousands beside them in one tier - and the page's legend and
 * theme carry the type (main.ts, theme.ts). Runs under EXCEL: before the word block.
 */
const CONST_SRC = 'Public Sub T()\r\n    Dim a As Long\r\n    a = xlLandscape\r\nEnd Sub\r\n';
await call('project/open', {
    projectId: 'Consts',
    generation: 1,
    modules: [{ moduleName: 'M', source: CONST_SRC, type: 'standard' }],
});
const constPaint = await call('textDocument/semanticTokens', {
    projectId: 'Consts',
    moduleName: 'M',
    source: CONST_SRC,
    moduleType: 'standard',
});

check('a resolved host constant paints as an enum member', () => {
    const over = constPaint.tokens.filter(
        (token) => CONST_SRC.slice(token.start, token.end) === 'xlLandscape',
    );
    assert.equal(over.length, 1, `xlLandscape took ${over.length} token(s)`);
    assert.equal(over[0].type, 'enumMember', `it painted as ${over[0].type}`);
});

/*
 * THE LAST TWO RECEIVER GAPS, filed and fixed the same day (xlide_vscode#33 and #34,
 * consumed 2026-08-19 with `projectTypes` threaded into the collector's context so a
 * project class named Range wins over the host's): a DECLARED LOCAL paints its host
 * members, and the host GLOBAL interface's own methods resolve everywhere - Word's
 * InchesToPoints hovers with its full signature and paints as the call it is.
 */
const LOCAL_RECV =
    'Public Sub T()\r\n    Dim rng As Range\r\n    Set rng = ActiveDocument.Range(0, 0)\r\n    rng.InsertParagraphAfter\r\n    TopM = InchesToPoints(1)\r\nEnd Sub\r\n';
await call('project/open', {
    projectId: 'WordRecv',
    generation: 1,
    host: 'word',
    modules: [{ moduleName: 'M', source: LOCAL_RECV, type: 'standard' }],
});
const localPaint = await call('textDocument/semanticTokens', {
    projectId: 'WordRecv',
    moduleName: 'M',
    source: LOCAL_RECV,
    moduleType: 'standard',
});
const localHover = await call('textDocument/hover', {
    projectId: 'WordRecv',
    moduleName: 'M',
    source: LOCAL_RECV,
    offset: LOCAL_RECV.indexOf('InsertParagraphAfter') + 4,
    moduleType: 'standard',
});

check('a declared local resolves its host member to hover AND to the paint', () => {
    assert.equal(
        localHover.hover?.details?.[0],
        'Word host method',
        `the hover read '${localHover.hover?.details?.[0] ?? '(none)'}'`,
    );
    const painted = localPaint.tokens.filter(
        (token) => LOCAL_RECV.slice(token.start, token.end) === 'InsertParagraphAfter',
    );
    assert.equal(painted.length, 1, `InsertParagraphAfter took ${painted.length} token(s)`);
    assert.equal(painted[0].type, 'function', `it painted as ${painted[0].type}`);
});

const globalFnHover = await call('textDocument/hover', {
    projectId: 'WordRecv',
    moduleName: 'M',
    source: LOCAL_RECV,
    offset: LOCAL_RECV.indexOf('InchesToPoints') + 4,
    moduleType: 'standard',
});

check(
    'the host Global interface answers: InchesToPoints hovers as a method and paints as a call',
    () => {
        assert.ok(globalFnHover.hover, 'expected a hover');
        assert.ok(
            /InchesToPoints\(Inches As Single\) As Single/.test(globalFnHover.hover.signature),
            `signature was '${globalFnHover.hover.signature}'`,
        );
        assert.equal(globalFnHover.hover.details?.[0], 'Word host method');
        const painted = localPaint.tokens.filter(
            (token) => LOCAL_RECV.slice(token.start, token.end) === 'InchesToPoints',
        );
        assert.equal(painted.length, 1, `InchesToPoints took ${painted.length} token(s)`);
        assert.equal(painted[0].type, 'function', `it painted as ${painted[0].type}`);
    },
);

// NOTE: the word open above re-hosts the engine; the sync fork block below opens access and
// expects to be LAST. Anything excel-hosted goes before the WordRecv open.

/*
 * THE SYNC FORK FOLLOWS THE HOST (decision 15's narrowing, 2026-08-19): a .frm/.frx pair is a
 * CREATE where the applier's VBComponents.Import can land it, and Access's VBE carries no
 * MSForms at all - no UserForms exist there, so the planner's refusal is the truth and the
 * promotion must stand down. The host is the process's identity, set by project/open, so the
 * access half runs LAST in this file: everything above assumes Excel, and the first version
 * of this block sat before the watchers above and quietly re-hosted them (caught the same
 * hour it was written: the #30 row announced a fix that had not happened).
 */
const syncFolder = mkdtempSync(join(tmpdir(), 'xlide-forms-sync-'));
writeFileSync(
    join(syncFolder, 'GhostForm.frm'),
    [
        'VERSION 5.00',
        'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} GhostForm ',
        '   Caption         =   "Ghost"',
        'End',
        'Attribute VB_Name = "GhostForm"',
        'Option Explicit',
        '',
    ].join('\r\n'),
);
writeFileSync(join(syncFolder, 'GhostForm.frx'), Buffer.from([0, 1, 2, 3]));

const planFor = () =>
    call('sync/plan', {
        direction: 'import',
        workbookPath: 'X:\\nowhere\\Probe.xlsm',
        folder: syncFolder,
        mode: 'updateOnly',
        modules: [{ name: 'Module1', type: 'standard', source: 'Option Explicit\r\n' }],
    });

const rowOf = (plan) =>
    (plan.items ?? []).find((item) => /GhostForm\.frm$/i.test(item.relativeName ?? ''));

try {
    const inExcel = await planFor();

    check('in excel, a .frm with its .frx beside it plans as a create', () => {
        const row = rowOf(inExcel);
        assert.ok(
            row,
            `no GhostForm row in ${JSON.stringify(inExcel.items?.map((i) => i.relativeName))}`,
        );
        assert.equal(row.status, 'will-create', `the row read ${row.status}`);
    });

    // Now the engine learns it is running in Access, the way project/open tells it.
    await call('project/open', {
        projectId: 'AccessProbe',
        generation: 1,
        host: 'access',
        modules: [{ moduleName: 'M', source: 'Option Explicit\r\n', type: 'standard' }],
    });

    const inAccess = await planFor();

    check('in access, the same pair stays refused: no host without MSForms offers a create', () => {
        const row = rowOf(inAccess);
        assert.ok(
            row,
            `no GhostForm row in ${JSON.stringify(inAccess.items?.map((i) => i.relativeName))}`,
        );
        assert.equal(row.status, 'skipping-import', `the row read ${row.status}`);
    });

    /*
     * A FORM THAT MATCHES ITS FILE READS UNCHANGED (xlide_vscode#36, fixed upstream in
     * 4ae5980, consumed 2026-08-19): the planner used to hold the .frm - designer header and
     * all - against a live module that can never carry one, so every form read will-update
     * forever, a clean round trip included. It compares on the half the text CAN say now: the
     * header strips before the equality, and the two rows here pin both directions - a
     * matching code half is unchanged, a differing one still is not.
     */
    const FORM_CODE_HALF = 'Option Explicit\r\n';
    const DESIGNER_HEADER = [
        'VERSION 5.00',
        'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Matching ',
        '   Caption         =   "Match"',
        'End',
        'Attribute VB_Name = "Matching"',
    ];
    writeFileSync(
        join(syncFolder, 'Matching.frm'),
        [...DESIGNER_HEADER, FORM_CODE_HALF].join('\r\n'),
    );
    writeFileSync(join(syncFolder, 'Matching.frx'), Buffer.from([0, 1, 2, 3]));

    const planMatching = async (liveSource) => {
        const plan = await call('sync/plan', {
            direction: 'import',
            workbookPath: 'X:\\nowhere\\Probe.xlsm',
            folder: syncFolder,
            mode: 'updateOnly',
            modules: [{ name: 'Matching', type: 'userform', source: liveSource }],
        });
        return (plan.items ?? []).find((item) => /Matching\.frm$/i.test(item.relativeName ?? ''));
    };

    const cleanRow = await planMatching(FORM_CODE_HALF);
    check('a form whose code matches its file reads unchanged - the header is not compared', () => {
        assert.ok(cleanRow, 'no Matching row in the plan');
        assert.equal(cleanRow.status, 'unchanged', `the row read ${cleanRow.status}`);
    });

    const editedRow = await planMatching(
        'Option Explicit\r\nPrivate Sub UserForm_Click()\r\nEnd Sub\r\n',
    );
    check(
        'and a form whose code differs still reads will-update - the strip did not over-eat',
        () => {
            assert.ok(editedRow, 'no Matching row in the plan');
            assert.equal(editedRow.status, 'will-update', `the row read ${editedRow.status}`);
        },
    );

    /*
     * THE EXPORTER'S OWN TRAILING CRLF READS EQUAL (xlide_vscode#37, fixed upstream in
     * d4d2920, released 4.0.5, consumed 2026-08-19): the VBE's Export writes the module text
     * plus one extra CRLF at EOF - `End Sub\r\n\r\n` on disk against `End Sub\r\n` live,
     * measured byte-level off a real Excel round trip the day the #36 strip shipped - so a
     * real export read will-update over a blank line nothing wrote on purpose. Trailing
     * blank runs trim before the equality now, and with the differing-code pin above, the
     * pair says the trim is exactly one line wide: a clean export reads clean, an edit
     * still does not.
     */
    writeFileSync(
        join(syncFolder, 'Matching.frm'),
        [...DESIGNER_HEADER, `${FORM_CODE_HALF}\r\n`].join('\r\n'),
    );

    const exporterRow = await planMatching(FORM_CODE_HALF);
    check("a form whose file carries the exporter's trailing CRLF reads unchanged", () => {
        assert.ok(exporterRow, 'no Matching row in the plan');
        assert.equal(exporterRow.status, 'unchanged', `the row read ${exporterRow.status}`);
    });
} finally {
    rmSync(syncFolder, { recursive: true, force: true });
}

stop();
process.exit(done());
