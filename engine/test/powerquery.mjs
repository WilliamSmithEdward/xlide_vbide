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
    const cleanFormula = [
        'let',
        '    Source = #table({"Product", "Qty"}, {{"A", 1}, {"B", 2}}),',
        '    Filtered = Table.SelectRows(Source, each [Qty] > 0)',
        'in',
        '    Filtered',
    ].join('\n');

    const cleanLive = await call('powerQuery/analyze', {
        formula: cleanFormula,
    });

    check('default live analyze skips column regex scans and returns zero counts', () => {
        assert.equal(cleanLive.source, 'upstream');
        assert.deepEqual(cleanLive.diagnostics, []);
        assert.equal(cleanLive.errorCount, 0);
        assert.equal(cleanLive.warningCount, 0);
        assert.equal(cleanLive.infoCount, 0);
        assert.deepEqual(cleanLive.cycles, []);
        assert.deepEqual(cleanLive.columns, []);
    });

    const clean = await call('powerQuery/analyze', {
        formula: cleanFormula,
        includeColumns: true,
    });

    check('includeColumns: true infers known columns on clean query', () => {
        assert.equal(clean.source, 'upstream');
        assert.deepEqual(clean.diagnostics, []);
        assert.ok(
            clean.columns.includes('Product'),
            `expected Product column, got ${JSON.stringify(clean.columns)}`,
        );
        assert.ok(
            clean.columns.includes('Qty'),
            `expected Qty column, got ${JSON.stringify(clean.columns)}`,
        );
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

    check(
        'upstream M analyzer flags unused step, division by zero, hardcoded path, and unknown stdlib member with counts and positions',
        () => {
            const codes = new Set(buggy.diagnostics.map((d) => d.code));
            assert.ok(
                codes.has('pq-unused-step'),
                `missing pq-unused-step in ${JSON.stringify([...codes])}`,
            );
            assert.ok(
                codes.has('pq-division-by-zero'),
                `missing pq-division-by-zero in ${JSON.stringify([...codes])}`,
            );
            assert.ok(
                codes.has('pq-hardcoded-local-path'),
                `missing pq-hardcoded-local-path in ${JSON.stringify([...codes])}`,
            );
            assert.ok(
                codes.has('pq-unknown-stdlib-member'),
                `missing pq-unknown-stdlib-member in ${JSON.stringify([...codes])}`,
            );
            assert.equal(
                buggy.errorCount + buggy.warningCount + buggy.infoCount,
                buggy.diagnostics.length,
            );
            assert.equal(buggy.errorCount, 0);
            assert.equal(buggy.warningCount, 2);
            assert.equal(buggy.infoCount, 3);
            for (const d of buggy.diagnostics) {
                assert.ok(
                    d.startLine >= 1 && d.startColumn >= 1,
                    `expected 1-based start position: ${JSON.stringify(d)}`,
                );
                assert.ok(
                    d.endLine >= d.startLine && d.endColumn >= 1,
                    `expected 1-based end position: ${JSON.stringify(d)}`,
                );
            }
            const farUnknown = buggy.diagnostics.find((d) => d.code === 'pq-unknown-stdlib-member');
            assert.equal(farUnknown?.suggestion, undefined);
        },
    );

    const typoFormula = [
        'let',
        '    Source = #table({"A"}, {{1}}),',
        '    Out = Table.SelectRow(Source, each true)',
        'in',
        '    Out',
    ].join('\r\n');

    await call('workspace/setLocale', {
        locale: 'de',
        messages: {
            'pq.diag.unknownStdlibMemberWithSuggestion': 'Unbekanntes Mitglied "{fullName}".',
        },
    });
    const localizedTypo = await call('powerQuery/analyze', {
        formula: typoFormula,
        queries: [{ name: 'TypoQ', formula: typoFormula }],
    });
    await call('workspace/setLocale', { locale: 'en' });

    check(
        'pq-unknown-stdlib-member attaches locale-independent suggestion and 1-based CRLF positions',
        () => {
            assert.equal(localizedTypo.warningCount, 1);
            const top = localizedTypo.diagnostics.find(
                (d) => d.code === 'pq-unknown-stdlib-member',
            );
            assert.ok(
                top,
                `expected pq-unknown-stdlib-member, got ${JSON.stringify(localizedTypo.diagnostics)}`,
            );
            assert.equal(top.suggestion, 'Table.SelectRows');
            assert.ok(
                !top.message.includes('Table.SelectRows'),
                `localized message omitted suggestion prose: ${top.message}`,
            );
            assert.equal(top.startLine, 3);
            assert.equal(top.startColumn, 11);
            assert.equal(top.endLine, 3);
            assert.equal(top.endColumn, 26);

            const batchDiag = localizedTypo.byQuery?.TypoQ?.find(
                (d) => d.code === 'pq-unknown-stdlib-member',
            );
            assert.equal(batchDiag?.suggestion, 'Table.SelectRows');
            assert.equal(batchDiag?.startLine, 3);
            assert.equal(batchDiag?.startColumn, 11);
        },
    );

    const cyclic = await call('powerQuery/analyze', {
        graph: [
            { name: 'QueryA', dependencies: ['QueryB'] },
            { name: 'QueryB', dependencies: ['QueryA'] },
            { name: 'QueryC', dependencies: [] },
        ],
    });

    check('upstream Power Query graph analyzer detects cross-query cycles', () => {
        assert.ok(
            cyclic.cycles.length >= 1,
            `expected cycle, got ${JSON.stringify(cyclic.cycles)}`,
        );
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
        assert.match(
            formatted.formatted,
            /let\r?\n/,
            `expected multi-line let, got ${JSON.stringify(formatted.formatted)}`,
        );
        assert.match(
            formatted.formatted,
            /\r?\nin\r?\n/,
            `expected in clause, got ${JSON.stringify(formatted.formatted)}`,
        );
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

    check(
        'upstream v12.0.4 stdlib recognizes DateTime.AddZone and DateTimeZone.FromText (#433)',
        () => {
            assert.equal(stdlibFull.source, 'upstream');
            assert.deepEqual(
                stdlibFull.diagnostics.filter((d) => d.code === 'pq-unknown-stdlib-member'),
                [],
                `unexpected unknown-stdlib warnings: ${JSON.stringify(stdlibFull.diagnostics)}`,
            );
        },
    );
} finally {
    await stop();
}

done();
