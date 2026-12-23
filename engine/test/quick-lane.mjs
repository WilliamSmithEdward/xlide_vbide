// The second engine process (#219). The host runs two engines and sends hover, completion, the
// call tip and the as-you-type edits to the second, so they do not wait behind a diagnostics
// pass in the first. The second is told `lane: 'quick'` and skips the analysis worker's seed.
//
// What that rests on is that those answers read the seeded modules and the live text and
// nothing the worker holds. This says so: two engines, told the same things, one of them the
// quick lane, give the same answers to every method the host routes there.
//
//   node test/quick-lane.mjs
//   node test/quick-lane.mjs --exe

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const full = await startEngine('lane-full');
const quick = await startEngine('lane-quick');
const { check, done } = reporter();

const LIBRARY = [
    'Option Explicit',
    '',
    'Public Type Reading',
    '    Label As String',
    '    Amount As Double',
    'End Type',
    '',
    "' Doubles what it is given.",
    'Public Function Twice(ByVal amount As Double, Optional ByVal times As Long = 2) As Double',
    '    Twice = amount * times',
    'End Function',
    '',
].join('\r\n');

const CALLER = [
    'Option Explicit',
    '',
    'Public Sub Run()',
    '    Dim one As Reading',
    '    Dim total As Double',
    '    total = Twice(4)',
    '    one.Amount = total',
    '    Debug.Print one.Label',
    'End Sub',
    '',
].join('\r\n');

// What the surface holds once a line has been typed that the workbook does not have yet.
const TYPED = CALLER.replace(
    '    Debug.Print one.Label\r\n',
    '    Debug.Print one.Label\r\n    total = twice(total, \r\n',
);

const both = async (method, params) => [
    await full.call(method, params),
    await quick.call(method, params),
];

await full.call('initialize', {});
await quick.call('initialize', { lane: 'quick' });

const seed = {
    projectId: 'Lanes',
    generation: 1,
    modules: [
        { moduleName: 'Library', source: LIBRARY, type: 'standard' },
        { moduleName: 'Caller', source: CALLER, type: 'standard' },
    ],
};

const [opened, openedQuick] = await both('project/open', seed);
check('the quick lane accepts the seed without recomputing discarded project words', () => {
    assert.equal(openedQuick.modules, opened.modules);
    assert.deepEqual(openedQuick.types, []);
    assert.deepEqual(openedQuick.procedures, []);
});
check("and they are the project's own", () => {
    assert.ok(opened.types.includes('Reading'), JSON.stringify(opened));
    assert.ok(opened.procedures.includes('Twice'), JSON.stringify(opened));
});

await both('textDocument/didChange', { projectId: 'Lanes', moduleName: 'Caller', source: TYPED });

const [held, heldQuick] = await both('debug/liveSource', {
    projectId: 'Lanes',
    moduleName: 'Caller',
    includeText: true,
});
check('both lanes hold the text the surface sent', () => {
    assert.equal(held.source, TYPED);
    assert.equal(heldQuick.source, TYPED);
});

const about = { projectId: 'Lanes', moduleName: 'Caller', moduleType: 'standard' };
const offsetOf = (needle, into = 1) => TYPED.indexOf(needle) + into;

const [hover, hoverQuick] = await both('textDocument/hover', {
    ...about,
    offset: offsetOf('Twice(4)'),
});
check("hover on another module's function is answered", () =>
    assert.ok(hover.hover, JSON.stringify(hover)),
);
check('and the quick lane answers it the same', () => assert.deepEqual(hoverQuick, hover));

const [typeHover, typeHoverQuick] = await both('textDocument/hover', {
    ...about,
    offset: offsetOf('Reading'),
});
check("hover on another module's type is the same on both", () => {
    assert.ok(typeHover.hover, JSON.stringify(typeHover));
    assert.deepEqual(typeHoverQuick, typeHover);
});

const memberAt = offsetOf('one.Label', 'one.'.length);
const [members, membersQuick] = await both('textDocument/completion', {
    ...about,
    offset: memberAt,
});
check("completion after a dot lists the type's members", () =>
    assert.ok(
        members.items.some((item) => item.label === 'Amount'),
        JSON.stringify(members.items.slice(0, 5)),
    ),
);
check('and the quick lane lists the same', () => assert.deepEqual(membersQuick, members));

const bareAt = offsetOf('total = twice(total, ', 'total = tw'.length);
const [bare, bareQuick] = await both('textDocument/completion', { ...about, offset: bareAt });
check("completion on a bare name offers the other module's function", () =>
    assert.ok(
        bare.items.some((item) => item.label === 'Twice'),
        `${bare.items.length} item(s)`,
    ),
);
check('and the quick lane offers the same', () => assert.deepEqual(bareQuick, bare));

const tipAt = offsetOf('twice(total, ', 'twice(total, '.length);
const [tip, tipQuick] = await both('textDocument/signatureHelp', { ...about, offset: tipAt });
check('the call tip is answered for the line being typed', () =>
    assert.ok(tip.signature, JSON.stringify(tip)),
);
check('and the quick lane answers it the same', () => assert.deepEqual(tipQuick, tip));

const lineStart = TYPED.indexOf('    total = twice(total, ');
const lineEnd = lineStart + '    total = twice(total, '.length;
const [cased, casedQuick] = await both('textDocument/canonicalCase', {
    ...about,
    start: lineStart,
    end: lineEnd,
    single: false,
    completeHeader: false,
});
check('the typed name is re-cased to its declaration', () =>
    assert.ok(
        cased.edits.some((edit) => edit.text === 'Twice'),
        JSON.stringify(cased),
    ),
);
check('and the quick lane re-cases it the same', () => assert.deepEqual(casedQuick, cased));

const [entered, enteredQuick] = await both('textDocument/smartEnter', {
    ...about,
    offset: offsetOf('Public Sub Run()', 'Public Sub Run()'.length),
});
check('Enter is answered the same on both', () => assert.deepEqual(enteredQuick, entered));

const [looped, loopedQuick] = await both('textDocument/loopSync', {
    ...about,
    offset: offsetOf('total = Twice(4)'),
});
check('the loop iterator is answered the same on both', () =>
    assert.deepEqual(loopedQuick, looped),
);

// Go to Definition and Find All References, routed to the quick lane since 2026-12-06. The
// definition is in the other module, so the answer reads the seed as well as the live text.
const [defined, definedQuick] = await both('textDocument/definition', {
    ...about,
    offset: offsetOf('Twice(4)'),
    includeDeclaration: true,
});
check('a definition in another module is found', () =>
    assert.ok(
        defined.locations.some((at) => at.module === 'Library'),
        JSON.stringify(defined),
    ),
);
check('and the quick lane finds the same place', () => assert.deepEqual(definedQuick, defined));

const [used, usedQuick] = await both('textDocument/references', {
    ...about,
    offset: offsetOf('Twice(4)'),
    includeDeclaration: true,
});
check('the references include the line being typed', () =>
    assert.ok(used.locations.length >= 3, JSON.stringify(used)),
);
check('and the quick lane lists the same references', () => assert.deepEqual(usedQuick, used));

// A reseed without the function: the quick lane must stop offering it when the first does.
await both('project/open', {
    ...seed,
    generation: 2,
    modules: [
        {
            moduleName: 'Library',
            source: LIBRARY.replace(/' Doubles[\s\S]*End Function\r\n/, ''),
            type: 'standard',
        },
        { moduleName: 'Caller', source: CALLER, type: 'standard' },
    ],
});
const [gone, goneQuick] = await both('textDocument/hover', {
    ...about,
    offset: offsetOf('Twice(4)'),
});
check('after a reseed without the function both lanes agree again', () =>
    assert.deepEqual(goneQuick, gone),
);

await both('project/close', { projectId: 'Lanes' });
const [closed, closedQuick] = await both('textDocument/hover', {
    ...about,
    offset: offsetOf('Twice(4)'),
});
check('a closed project answers nothing on either lane', () => {
    assert.equal(closed.hover, null);
    assert.deepEqual(closedQuick, closed);
});

full.stop();
quick.stop();
process.exit(done());
