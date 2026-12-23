// A project index updated from the last seed answers exactly what a freshly built one does.
//
// THE CHANGE THIS GUARDS. Every seed used to build its project index from nothing, parsing every
// module, before the first module of a pass could be answered: 1.1 s of every pass on a 240-module
// Access database, edit or no edit. The engine now keeps each project's index and hands it only the
// modules whose input moved (projectIndexFor in the dispatcher). That is correct only if the
// analyzer's index really does drop everything a replaced module fed, and if the engine tells it
// every module that moved, with every field.
//
// So this is a differential. One project is reseeded through a run of edits - every kind of fact a
// module lends the others: a signature, a constant, a class member, a default instance, a form's
// controls, a variable written elsewhere, a name mentioned in a string, lines moved - and after each
// one every module's findings are compared with the same project seeded under a NEW id, which builds
// its index from nothing and has no memo. Any difference is a stale fact.
//
// And it is not vacuous: the edits are chosen so the caller's findings change, and a run in which
// they never did would prove nothing, so that is checked too.
//
//   node test/index-reuse.mjs

import assert from 'node:assert/strict';
import { performance } from 'node:perf_hooks';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('index-reuse');
const { check, done } = reporter();

const lines = (...all) => all.join('\r\n');

const base = {
    Lib: {
        type: 'standard',
        source: lines(
            'Option Explicit',
            '',
            'Public Const LIMIT As Long = 10',
            '',
            'Public Function Twice(ByVal n As Long) As Long',
            '    Twice = n * 2',
            'End Function',
            '',
            'Public Sub Touch()',
            '    Debug.Print LIMIT',
            'End Sub',
            '',
        ),
    },
    Counter: {
        type: 'class',
        predeclaredId: true,
        source: lines(
            'Option Explicit',
            '',
            'Private mSize As Long',
            '',
            'Public Property Get Size() As Long',
            '    Size = mSize',
            'End Property',
            '',
            'Public Property Let Size(ByVal value As Long)',
            '    mSize = value',
            'End Property',
            '',
        ),
    },
    Entry: {
        type: 'userform',
        implicitMembers: [{ name: 'txtName', type: 'MSForms.TextBox' }],
        source: lines(
            'Option Explicit',
            '',
            'Public Sub ShowName()',
            '    Debug.Print Me.txtName.Text',
            'End Sub',
            '',
        ),
    },
    Caller: {
        type: 'standard',
        source: lines(
            'Option Explicit',
            '',
            'Public gTotal As Long',
            '',
            'Public Sub Run()',
            '    Dim r As Long',
            '    r = Twice(LIMIT)',
            '    Counter.Size = r',
            '    Debug.Print Entry.txtName.Text, gTotal',
            'End Sub',
            '',
            'Private Sub NotCalled()',
            '    Debug.Print 1',
            'End Sub',
            '',
        ),
    },
};

const edit = (project, name, change) => ({
    ...project,
    [name]: { ...project[name], ...change(project[name]) },
});
const replace = (from, to) => (module) => {
    assert.ok(module.source.includes(from), `the edit did not find ${JSON.stringify(from)}`);
    return { source: module.source.replace(from, to) };
};

// Each step is applied on top of the last, and the last one puts everything back.
const steps = [
    [
        'a parameter added to a function another module calls',
        (p) => edit(p, 'Lib', replace('ByVal n As Long)', 'ByVal n As Long, ByVal extra As Long)')),
    ],
    [
        'the parameter taken away again',
        (p) => edit(p, 'Lib', replace('ByVal n As Long, ByVal extra As Long)', 'ByVal n As Long)')),
    ],
    [
        'a public constant renamed',
        (p) => edit(p, 'Lib', (m) => ({ source: m.source.replaceAll('LIMIT', 'CEILING') })),
    ],
    // A reseed that changes nothing keeps the last seed's fingerprints whole.
    ['a reseed that changes nothing', (p) => p],
    // A line in a body lends the others nothing, so they keep their fingerprints.
    [
        'a line in a procedure body, which lends the others nothing',
        (p) => edit(p, 'Lib', replace('    Debug.Print', '    Debug.Print 2\r\n    Debug.Print')),
    ],
    [
        'lines added above everything in the library',
        (p) => edit(p, 'Lib', replace('Option Explicit', "Option Explicit\r\n' moved\r\n' moved")),
    ],
    [
        'the class losing its default instance',
        (p) => edit(p, 'Counter', () => ({ predeclaredId: false })),
    ],
    // Left out until xlide_vscode#1761: the analyzer's own reuse could not see a setter go.
    [
        'the class losing the property the caller sets',
        (p) =>
            edit(
                p,
                'Counter',
                replace(
                    'Public Property Let Size(ByVal value As Long)\r\n    mSize = value\r\nEnd Property\r\n',
                    '',
                ),
            ),
    ],
    [
        'the form losing the control the caller reads',
        (p) => edit(p, 'Entry', () => ({ implicitMembers: [] })),
    ],
    [
        'a variable of the caller written in the library',
        (p) => edit(p, 'Lib', replace('    Debug.Print', '    gTotal = 1\r\n    Debug.Print')),
    ],
    [
        'a private procedure of the caller named in a string elsewhere',
        (p) =>
            edit(
                p,
                'Lib',
                replace(
                    'Public Sub Touch()',
                    'Public Sub Touch()\r\n    Application.Run "NotCalled"',
                ),
            ),
    ],
    ['the form becoming a class', (p) => edit(p, 'Entry', () => ({ type: 'class' }))],
    ['everything put back', () => base],
];

let generation = 0;
let fresh = 0;

async function findingsOf(projectId, project) {
    generation += 1;
    await call('project/open', {
        projectId,
        generation,
        host: 'excel',
        modules: Object.entries(project).map(([moduleName, m]) => ({ moduleName, ...m })),
    });
    const out = {};
    for (const [moduleName, m] of Object.entries(project)) {
        const answer = await call('textDocument/diagnostics', {
            projectId,
            generation,
            documentKey: `${projectId}\0${moduleName.toLowerCase()}`,
            moduleName,
            moduleType: m.type,
            source: m.source,
        });
        out[moduleName] = JSON.stringify(
            answer.diagnostics.map((d) => [d.code, d.message, d.span]),
        );
    }
    return out;
}

await call('initialize', {});

let project = base;
const first = await findingsOf('kept.xlsm', project);
let callerChanged = 0;
let previousCaller = first.Caller;

for (const [label, step] of steps) {
    project = step(project);
    const kept = await findingsOf('kept.xlsm', project);
    fresh += 1;
    const rebuilt = await findingsOf(`fresh${fresh}.xlsm`, project);
    await call('project/close', { projectId: `fresh${fresh}.xlsm` });

    check(`${label}: the kept index answers what a fresh one does`, () => {
        for (const name of Object.keys(project)) {
            assert.equal(kept[name], rebuilt[name], `${name} differs`);
        }
    });

    if (kept.Caller !== previousCaller) {
        callerChanged += 1;
    }
    previousCaller = kept.Caller;
}

check(
    "and the edits really moved the caller's findings, so the comparison could have failed",
    () => {
        assert.ok(
            callerChanged >= 6,
            `the caller's findings changed after only ${callerChanged} of ${steps.length} edits`,
        );
    },
);

check('and with everything put back, the findings are the first ones again', () => {
    assert.equal(previousCaller, first.Caller);
});

// AND A SEED THAT LENDS NOTHING NEW COSTS NEXT TO NOTHING. A module's fingerprint is made from its
// options, which hold every name the rest of the project lends it, so making one for every module
// costs the square of the project: half a second a pass on a 240-module Access database, paid
// again after every edit and every reseed. A seed whose changes lend the other modules nothing
// new now keeps their fingerprints. Measured as a ratio, like pass-cost, against the first pass,
// which analyses every module: about 70 ms a module here, a fingerprint made again about 2 ms, one
// kept a lookup. Every fingerprint made again is near 3% of the first pass (measured 2026-12-06,
// 240 ms against 8.4 s); kept, under 0.2%. An edit that lends something new is no baseline: it
// changes every other module's options, so they are analysed again, seconds that would hide the
// fingerprints entirely.
const MODULES = 120;
const many = {};
for (let m = 0; m < MODULES; m++) {
    const body = ['Option Explicit', ''];
    for (let p = 0; p < 60; p++) {
        body.push(
            `Public Function M${m}P${p}(ByVal n As Long) As Long`,
            `    M${m}P${p} = n + ${p}`,
            'End Function',
            '',
        );
    }
    many[`Mod${m}`] = { type: 'standard', source: body.join('\r\n') };
}

async function timedPass(projectId, project, skip) {
    generation += 1;
    await call('project/open', {
        projectId,
        generation,
        host: 'excel',
        modules: Object.entries(project).map(([moduleName, m]) => ({ moduleName, ...m })),
    });
    const started = performance.now();
    for (const [moduleName, m] of Object.entries(project)) {
        if (moduleName === skip) {
            continue;
        }
        await call('textDocument/diagnostics', {
            projectId,
            generation,
            documentKey: `${projectId}\0${moduleName.toLowerCase()}`,
            moduleName,
            moduleType: m.type,
            source: m.source,
        });
    }
    return performance.now() - started;
}

const cold = await timedPass('many.xlsm', many);
// Mod0 is left out of the timings after it: each edit re-analyses it, and that is not what is
// measured.
const body = edit(many, 'Mod0', replace('    M0P0 = n + 0', '    M0P0 = n + 7'));
const afterBody = await timedPass('many.xlsm', body, 'Mod0');
const afterNothing = await timedPass('many.xlsm', body, 'Mod0');
// A call to another module's function makes Mod0 mention a name it did not. Until analyzer 11.2.19
// every module was handed how many modules mention each name, so that analysed every module again:
// 7.7 s here, where a body edit cost 11 ms (xlide_vscode#1770). No rule read it.
const withCall = edit(body, 'Mod0', replace('    M0P1 = n + 1', '    M0P1 = n + 1 + M5P5(1)'));
const afterCall = await timedPass('many.xlsm', withCall, 'Mod0');

for (const [label, took] of [
    ['an edit in a procedure body', afterBody],
    ['a reseed that changes nothing', afterNothing],
    ["a call to another module's function added in a body", afterCall],
]) {
    check(`${label} does not make every other module's fingerprint again`, () => {
        const ratio = took / cold;
        assert.ok(
            ratio < 0.01,
            `the pass cost ${(ratio * 100).toFixed(2)}% of the first one (${took.toFixed(0)}ms against ` +
                `${cold.toFixed(0)}ms); every fingerprint made again is near 3%. See projectIndexFor in the dispatcher.`,
        );
    });
}

console.log(
    `\n${MODULES} modules: first pass ${cold.toFixed(0)}ms, ${afterBody.toFixed(0)}ms after an edit in a body, ` +
        `${afterNothing.toFixed(0)}ms after a reseed that changed nothing, ${afterCall.toFixed(0)}ms after a call added`,
);

stop();
done();
