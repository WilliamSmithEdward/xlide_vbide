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
            ''),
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
            ''),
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
            ''),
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
            ''),
    },
};

const edit = (project, name, change) => ({ ...project, [name]: { ...project[name], ...change(project[name]) } });
const replace = (from, to) => (module) => {
    assert.ok(module.source.includes(from), `the edit did not find ${JSON.stringify(from)}`);
    return { source: module.source.replace(from, to) };
};

// Each step is applied on top of the last, and the last one puts everything back.
const steps = [
    ['a parameter added to a function another module calls', (p) => edit(p, 'Lib', replace('ByVal n As Long)', 'ByVal n As Long, ByVal extra As Long)'))],
    ['the parameter taken away again', (p) => edit(p, 'Lib', replace('ByVal n As Long, ByVal extra As Long)', 'ByVal n As Long)'))],
    ['a public constant renamed', (p) => edit(p, 'Lib', (m) => ({ source: m.source.replaceAll('LIMIT', 'CEILING') }))],
    // A reseed that changes nothing keeps the last seed's fingerprints whole.
    ['a reseed that changes nothing', (p) => p],
    ['lines added above everything in the library', (p) => edit(p, 'Lib', replace('Option Explicit', "Option Explicit\r\n' moved\r\n' moved"))],
    ['the class losing its default instance', (p) => edit(p, 'Counter', () => ({ predeclaredId: false }))],
    // Not here: the class losing the Property Let the caller assigns through. The engine's index
    // and fingerprint both see it, but the analyzer worker's own reuse digest folds a member as
    // name, kind and return type only, so the caller keeps its last findings and misses
    // readonly-member-assignment until its own text changes (xlide_vscode#1761). That predates
    // this index and fails the same way without it.
    ['the form losing the control the caller reads', (p) => edit(p, 'Entry', () => ({ implicitMembers: [] }))],
    ['a variable of the caller written in the library', (p) => edit(p, 'Lib', replace('    Debug.Print', '    gTotal = 1\r\n    Debug.Print'))],
    ['a private procedure of the caller named in a string elsewhere', (p) => edit(p, 'Lib', replace('Public Sub Touch()', 'Public Sub Touch()\r\n    Application.Run "NotCalled"'))],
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
        // Sorted: the analyzer worker's own reuse can return the same findings in another order
        // than a fresh analysis does, and order is not what is checked here.
        out[moduleName] = JSON.stringify(answer.diagnostics.map((d) => JSON.stringify([d.code, d.message, d.span])).sort());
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

    if (kept.Caller !== previousCaller) { callerChanged += 1; }
    previousCaller = kept.Caller;
}

check('and the edits really moved the caller\'s findings, so the comparison could have failed', () => {
    assert.ok(callerChanged >= 6, `the caller's findings changed after only ${callerChanged} of ${steps.length} edits`);
});

check('and with everything put back, the findings are the first ones again', () => {
    assert.equal(previousCaller, first.Caller);
});

// AND A SEED THAT CHANGES NOTHING COSTS NEXT TO NOTHING. A module's fingerprint is made from its
// options, which hold every name the rest of the project lends it, so making one for every module
// costs the square of the project: half a second a pass on a 240-module Access database, paid
// again by a reseed that changed nothing at all. Such a seed now keeps the last seed's
// fingerprints. Measured as a ratio, like pass-cost: the pass after an unchanged reseed against
// the same modules' pass after an edit elsewhere, which has to make every fingerprint again.
const MODULES = 120;
const many = {};
for (let m = 0; m < MODULES; m++) {
    const body = ['Option Explicit', ''];
    for (let p = 0; p < 60; p++) {
        body.push(`Public Function M${m}P${p}(ByVal n As Long) As Long`, `    M${m}P${p} = n + ${p}`, 'End Function', '');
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
        if (moduleName === skip) { continue; }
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

await timedPass('many.xlsm', many);
const edited = edit(many, 'Mod0', (m) => ({ source: `${m.source}\r\n' edited` }));
// Mod0 is left out of both: the edit re-analyses it, and that is not what is measured.
const afterEdit = await timedPass('many.xlsm', edited, 'Mod0');
const afterNothing = await timedPass('many.xlsm', edited, 'Mod0');

check('a reseed that changes nothing does not make every module\'s fingerprint again', () => {
    const ratio = afterNothing / afterEdit;
    assert.ok(
        ratio < 0.4,
        `the unchanged pass cost ${ratio.toFixed(2)}x the pass after an edit (${afterNothing.toFixed(0)}ms `
        + `against ${afterEdit.toFixed(0)}ms). See projectIndexFor in the dispatcher.`);
});

console.log(`\n${MODULES} modules: ${afterEdit.toFixed(0)}ms after an edit, ${afterNothing.toFixed(0)}ms after a reseed that changed nothing`);

stop();
done();
