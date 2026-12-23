// An edit that only moves lines in one module does not re-analyse the modules that depend on it.
//
// THE DEFECT THIS EXISTS FOR. A module's last findings are reused while its own text and what the
// rest of the project lends it are unchanged, and "what the rest lends it" was fingerprinted with
// every declaration's offsets in the module that declares it. A line typed near the top of a
// module moves every offset below it, and a class's or form's type spans its whole module, so
// nearly every edit changed every module's fingerprint and the pass re-derived the whole project.
// Measured on a 240-module Access database on 2026-12-06: 10.6 s a pass after one comment line in
// a form module, the same findings at the end of it (see POSITIONS in factsDigest.ts).
//
// So this measures a RATIO, as pass-cost does: what an unchanged module costs after another
// module's lines move, against what analysing it cost the first time. Reused, it is the price of
// a lookup; re-analysed, it is a large part of the first cost. And it checks the other side too: a
// change of SHAPE in the other module, a parameter added, still reaches the findings here.
//
//   node test/edit-reuse.mjs

import assert from 'node:assert/strict';
import { performance } from 'node:perf_hooks';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('edit-reuse');
const { check, done } = reporter();

const PROJECT = 'editreuse.xlsm';

// Large enough that analysing it is unmistakably more than looking it up.
const PROCEDURES = 1500;

function bigText() {
    const lines = ['Option Explicit', ''];
    for (let n = 0; n < PROCEDURES; n++) {
        lines.push(`Public Function Use${n}(ByVal seed As Long) As Long`);
        lines.push('    Dim w As Widget');
        lines.push('    Set w = New Widget');
        lines.push('    w.Size = seed');
        lines.push(`    Use${n} = Twice(w.Size) + ${n}`);
        lines.push('End Function');
        lines.push('');
    }
    return lines.join('\r\n');
}

const lib = (header, parameters) =>
    [
        'Option Explicit',
        ...header,
        '',
        `Public Function Twice(${parameters}) As Long`,
        '    Twice = n * 2',
        'End Function',
        '',
    ].join('\r\n');

const widget = (inside) =>
    [
        'Option Explicit',
        '',
        'Private mSize As Long',
        '',
        ...inside,
        'Public Property Get Size() As Long',
        '    Size = mSize',
        'End Property',
        '',
        'Public Property Let Size(ByVal value As Long)',
        '    mSize = value',
        'End Property',
        '',
    ].join('\r\n');

const BIG = bigText();
const LIB = lib([], 'ByVal n As Long');
const WIDGET = widget([]);

let generation = 0;

async function seed(libText, widgetText) {
    generation += 1;
    await call('project/open', {
        projectId: PROJECT,
        generation,
        host: 'excel',
        modules: [
            { moduleName: 'Big', source: BIG, type: 'standard' },
            { moduleName: 'Lib', source: libText, type: 'standard' },
            { moduleName: 'Widget', source: widgetText, type: 'class' },
        ],
    });
    // The two small modules first, the way a pass reaches them in any order: whichever module is
    // asked first after a seed pays for the project index, and that is not what is measured here.
    for (const [name, source, type] of [
        ['Lib', libText, 'standard'],
        ['Widget', widgetText, 'class'],
    ]) {
        await diagnose(name, source, type);
    }
}

async function diagnose(moduleName, source, moduleType) {
    return call('textDocument/diagnostics', {
        projectId: PROJECT,
        generation,
        documentKey: `${PROJECT}\0${moduleName.toLowerCase()}`,
        moduleName,
        moduleType,
        source,
    });
}

async function big() {
    const started = performance.now();
    const answer = await diagnose('Big', BIG, 'standard');
    return { took: performance.now() - started, findings: JSON.stringify(answer.diagnostics) };
}

await call('initialize', {});

await seed(LIB, WIDGET);
const cold = await big();

check('the module that depends on the others is clean to begin with', () => {
    assert.equal(cold.findings, '[]', `got ${cold.findings.slice(0, 300)}`);
});

await seed(lib(["' a line above the function moves it down"], 'ByVal n As Long'), WIDGET);
const afterLibMoved = await big();

check('a line added above a procedure in another module does not re-analyse this one', () => {
    const ratio = afterLibMoved.took / cold.took;
    assert.ok(
        ratio < 0.25,
        `it cost ${ratio.toFixed(2)}x the first analysis (first ${cold.took.toFixed(0)}ms, ` +
            `now ${afterLibMoved.took.toFixed(0)}ms). The fingerprint is seeing where Lib's ` +
            'declarations sit, not what they are: see POSITIONS in factsDigest.ts.',
    );
    assert.equal(afterLibMoved.findings, cold.findings);
});

await seed(LIB, widget(["' a line inside the class moves its type's span", '']));
const afterWidgetMoved = await big();

check('a line added inside a class does not re-analyse a module that uses the class', () => {
    const ratio = afterWidgetMoved.took / cold.took;
    assert.ok(
        ratio < 0.25,
        `it cost ${ratio.toFixed(2)}x the first analysis (first ${cold.took.toFixed(0)}ms, ` +
            `now ${afterWidgetMoved.took.toFixed(0)}ms). A class's type record spans its whole ` +
            'module, so this is the edit that re-analysed every module of a project.',
    );
    assert.equal(afterWidgetMoved.findings, cold.findings);
});

// Reused for the right reason. A fingerprint that saw nothing would pass both checks above.
await seed(lib([], 'ByVal n As Long, ByVal extra As Long'), WIDGET);
const afterShape = await big();

check('and a parameter added in another module still reaches this one', () => {
    assert.notEqual(
        afterShape.findings,
        '[]',
        'no findings after Twice gained a parameter that every call here leaves out',
    );
});

await seed(LIB, WIDGET);
const healed = await big();

check('and the findings clear when it is put back', () => {
    assert.equal(healed.findings, '[]', `got ${healed.findings.slice(0, 300)}`);
});

console.log(
    `\nfirst ${cold.took.toFixed(0)}ms, after Lib moved ${afterLibMoved.took.toFixed(0)}ms, ` +
        `after Widget moved ${afterWidgetMoved.took.toFixed(0)}ms`,
);

stop();
done();
