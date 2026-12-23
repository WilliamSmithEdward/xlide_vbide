// The first question after a project is seeded must not pay for every module in it.
//
// THE DEFECT THIS EXISTS FOR (#257). To know whether a module's last findings still stand, the
// dispatcher fingerprints the cross-module facts that module was analysed with. It used to make
// that fingerprint for EVERY module of the project on the first request after a seed, and the
// fingerprint was the facts' whole JSON text: each module's text names every procedure in the
// project, so the work and the memory both grew with the square of the module count. Measured
// on a generated Access project: 3 MB a module at 60 modules and 12 MB at 240, ten seconds of
// the engine's one thread, and 3.9 GB before node ran out of heap. A reporter's real database
// reached that limit; the engine died and analysis stopped for the session.
//
// The fingerprint is now a short digest, made for a module when that module is first asked
// about (factsDigest.ts). So this measures the first request after a seed against the first
// request for the modules after it. Each is a cold analysis of a module of the same size, and
// the first also builds the project's index, so it may cost a few times more - but not the
// project's worth more. A RATIO, as pass-cost.mjs measures, so the machine cancels out.
//
// Measured 2026-12-05 at 160 modules: the eager text cost the first request 130x a later one
// (6.7s against 50ms); the lazy digest costs it 10x (0.45s, nearly all of it the index).
//
//   node test/project-size.mjs

import assert from 'node:assert/strict';
import { performance } from 'node:perf_hooks';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('project-size');
const { check, done } = reporter();

const PROJECT = 'projectsize.accdb';
const MODULES = 160;
const PROCEDURES = 30;

function moduleText(n) {
    const lines = [
        'Option Explicit',
        '',
        `Public Type T${n}`,
        '    a As Long',
        'End Type',
        `Public Const C${n} As Long = 1`,
        '',
    ];
    for (let i = 0; i < PROCEDURES; i++) {
        lines.push(`Public Function Helper${n}_F${i}(ByVal x As Long) As String`);
        lines.push(`    Helper${n}_F${i} = "x" & CStr(x)`);
        lines.push('End Function');
        lines.push('');
    }
    return lines.join('\r\n');
}

const modules = Array.from({ length: MODULES }, (_, n) => ({
    moduleName: `Helper${n}`,
    source: moduleText(n),
    type: 'standard',
}));

async function analyse(n) {
    const started = performance.now();
    const answer = await call('textDocument/diagnostics', {
        projectId: PROJECT,
        generation: 1,
        documentKey: `${PROJECT}\0helper${n}`,
        moduleName: `Helper${n}`,
        moduleType: 'standard',
        source: modules[n].source,
    });
    return { took: performance.now() - started, diagnostics: answer.diagnostics };
}

const median = (values) => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];

await call('initialize', {});
await call('project/open', { projectId: PROJECT, generation: 1, host: 'access', modules });

const first = await analyse(0);
const later = [];
for (let n = 1; n <= 7; n++) {
    later.push((await analyse(n)).took);
}

check('the first request after a seed does not pay for every module of the project', () => {
    const ratio = first.took / median(later);
    assert.ok(
        ratio < 40,
        `the first request cost ${ratio.toFixed(1)}x a later module's first ` +
            `(first ${first.took.toFixed(0)}ms, later ${later.map((t) => t.toFixed(0)).join(', ')}ms). ` +
            'Something is being built for the whole project on the first question; see ' +
            'crossModuleFingerprint in the dispatcher.',
    );
});

// Fast for the right reason: the memo the fingerprint guards still answers, and still lets go.
const again = await analyse(0);

check('a module asked about twice is answered from its last findings', () => {
    assert.ok(
        again.took < first.took,
        `the repeat took ${again.took.toFixed(0)}ms against ${first.took.toFixed(0)}ms`,
    );
    assert.deepEqual(again.diagnostics, first.diagnostics);
});

// A signature another module calls changes, and the caller's findings have to follow it.
modules[1] = {
    ...modules[1],
    source: `${modules[1].source}Public Sub Caller()\r\n    Debug.Print Helper0_F0(1)\r\nEnd Sub\r\n`,
};
const calling = (generation) =>
    call('textDocument/diagnostics', {
        projectId: PROJECT,
        generation,
        documentKey: `${PROJECT}\0helper1`,
        moduleName: 'Helper1',
        moduleType: 'standard',
        source: modules[1].source,
    });

await call('project/open', { projectId: PROJECT, generation: 2, host: 'access', modules });
const before = await calling(2);

modules[0] = {
    ...modules[0],
    source: modules[0].source.replace(
        'Public Function Helper0_F0(ByVal x As Long)',
        'Public Function Helper0_F0(ByVal x As Long, ByVal y As Long)',
    ),
};
await call('project/open', { projectId: PROJECT, generation: 3, host: 'access', modules });
const after = await calling(3);

check('and a signature changed in another module still reaches its caller', () => {
    assert.equal(
        before.diagnostics.length,
        0,
        `before: ${JSON.stringify(before.diagnostics.map((d) => d.code))}`,
    );
    assert.ok(
        after.diagnostics.length > 0,
        'a call with too few arguments was not reported after the callee gained a parameter',
    );
});

console.log(
    `\nfirst ${first.took.toFixed(0)}ms, later ${median(later).toFixed(0)}ms (median), repeat ${again.took.toFixed(0)}ms`,
);

stop();
done();
