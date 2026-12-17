// Power Query M static analysis and formatting served directly from the pinned
// xlide_vscode v12+ analyzer.
//
//   node test/powerquery.mjs
//   node test/powerquery.mjs --exe

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('powerquery');
const { check, done } = reporter();

try {
    const clean = await call('powerQuery/analyze', {
        formula: [
            'let',
            '    Source = #table({"Product", "Qty"}, {{"A", 1}, {"B", 2}}),',
            '    Filtered = Table.SelectRows(Source, each [Qty] > 0)',
            'in',
            '    Filtered',
        ].join('\n'),
    });

    check('clean query produces zero diagnostics and upstream source', () => {
        assert.equal(clean.source, 'upstream');
        assert.deepEqual(clean.diagnostics, []);
        assert.deepEqual(clean.cycles, []);
        assert.ok(clean.columns.includes('Product'), `expected Product column, got ${JSON.stringify(clean.columns)}`);
        assert.ok(clean.columns.includes('Qty'), `expected Qty column, got ${JSON.stringify(clean.columns)}`);
    });

    const buggy = await call('powerQuery/analyze', {
        formula: [
            'let',
            '    Source = Excel.Workbook(File.Contents("C:\\Users\\alice\\sales.xlsx")),',
            '    UnusedStep = 10 / 0,',
            '    BadCall = Table.NoSuchHelper(Source),',
            '    Result = Table.SelectRows(Source, each [Amount] > 0)',
            'in',
            '    Result',
        ].join('\n'),
    });

    check('upstream M analyzer flags unused step, division by zero, hardcoded path, and unknown stdlib member', () => {
        const codes = new Set(buggy.diagnostics.map((d) => d.code));
        assert.ok(codes.has('pq-unused-step'), `missing pq-unused-step in ${JSON.stringify([...codes])}`);
        assert.ok(codes.has('pq-division-by-zero'), `missing pq-division-by-zero in ${JSON.stringify([...codes])}`);
        assert.ok(codes.has('pq-hardcoded-local-path'), `missing pq-hardcoded-local-path in ${JSON.stringify([...codes])}`);
        assert.ok(codes.has('pq-unknown-stdlib-member'), `missing pq-unknown-stdlib-member in ${JSON.stringify([...codes])}`);
    });

    const cyclic = await call('powerQuery/analyze', {
        graph: [
            { name: 'QueryA', dependencies: ['QueryB'] },
            { name: 'QueryB', dependencies: ['QueryA'] },
            { name: 'QueryC', dependencies: [] },
        ],
    });

    check('upstream Power Query graph analyzer detects cross-query cycles', () => {
        assert.ok(cyclic.cycles.length >= 1, `expected cycle, got ${JSON.stringify(cyclic.cycles)}`);
        assert.ok(
            cyclic.cycles.some((c) => c.cycle.includes('QueryA') && c.cycle.includes('QueryB')),
            `expected QueryA/QueryB cycle, got ${JSON.stringify(cyclic.cycles)}`,
        );
    });

    const batch = await call('powerQuery/analyze', {
        queries: [
            { name: 'CleanQ', formula: 'let Source = #table({"A"}, {{1}}) in Source' },
            { name: 'DirtyQ', formula: 'let Source = #table({"A"}, {{1}}), Unused = 2 in Source' },
        ],
        graph: [
            { name: 'CleanQ', dependencies: [] },
            { name: 'DirtyQ', dependencies: ['CleanQ'] },
        ],
    });

    check('batch workbook analysis returns per-query diagnostics in one call', () => {
        assert.equal(batch.source, 'upstream');
        assert.deepEqual(batch.byQuery.CleanQ, []);
        assert.ok(
            batch.byQuery.DirtyQ.some((d) => d.code === 'pq-unused-step'),
            `expected pq-unused-step in DirtyQ, got ${JSON.stringify(batch.byQuery.DirtyQ)}`,
        );
        assert.deepEqual(batch.cycles, []);
    });

    const formatted = await call('powerQuery/format', {
        formula: 'let Source = #table({"A"}, {{1}}), Out = Source in Out',
    });

    check('upstream M formatter formats let/in formulas', () => {
        assert.equal(formatted.source, 'upstream');
        assert.match(formatted.formatted, /let\r?\n/, `expected multi-line let, got ${JSON.stringify(formatted.formatted)}`);
        assert.match(formatted.formatted, /\r?\nin\r?\n/, `expected in clause, got ${JSON.stringify(formatted.formatted)}`);
    });

    const stdlibFull = await call('powerQuery/analyze', {
        formula: [
            'let',
            '    NowLocal = DateTime.LocalNow(),',
            '    Zoned = DateTime.AddZone(NowLocal, 0),',
            '    Parsed = DateTimeZone.FromText("2026-01-01T00:00:00Z"),',
            '    Out = {Zoned, Parsed}',
            'in',
            '    Out',
        ].join('\n'),
    });

    check('upstream v12.0.4 stdlib recognizes DateTime.AddZone and DateTimeZone.FromText (#433)', () => {
        assert.equal(stdlibFull.source, 'upstream');
        assert.deepEqual(
            stdlibFull.diagnostics.filter((d) => d.code === 'pq-unknown-stdlib-member'),
            [],
            `unexpected unknown-stdlib warnings: ${JSON.stringify(stdlibFull.diagnostics)}`,
        );
    });
} finally {
    await stop();
}

done();
