// workspace/search: plain text, whole words, regular expressions and matches that span lines,
// and what each match becomes when a replacement is asked for (#259).
//
// The host applies the ranges this answers and matches nothing itself, so everything a replace
// will do is decided here: where each match starts and ends, the text it matched, and its
// replacement with the pattern's groups already worked out.
//
//   node test/search.mjs

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('search');
const { check, done } = reporter();

const PROJECT = 'search.xlsm';
const SOURCE = [
    'Option Explicit', // 1
    '', // 2
    'Public Sub Total()', // 3
    '    Dim total As Long', // 4
    '    total = Subtotal(1) + Subtotal(22)', // 5
    '    If total > 0 Then', // 6
    '        Debug.Print "Total: " & total', // 7
    '    End If', // 8
    'End Sub', // 9
].join('\r\n');

await call('initialize', {});
await call('project/open', {
    projectId: PROJECT,
    generation: 1,
    host: 'excel',
    modules: [{ moduleName: 'M', source: SOURCE, type: 'standard' }],
});

const search = (params) =>
    call('workspace/search', { scope: 'project', projectId: PROJECT, ...params });
const at = (result) => result.matches.map((m) => `${m.line}:${m.column}`).join(' ');

const plain = await search({ query: 'total' });
check('a plain query finds every occurrence, whatever its case', () => {
    assert.equal(at(plain), '3:12 4:9 5:5 5:16 5:30 6:8 7:22 7:33');
    assert.equal(plain.matches[0].matched, 'Total');
    assert.equal(plain.matches[0].endLine, 3);
    assert.equal(plain.matches[0].endColumn, 17);
    assert.equal(plain.matches[0].preview, 'Public Sub Total()');
});

const cased = await search({ query: 'Total', matchCase: true });
check('match case narrows it', () => assert.equal(at(cased), '3:12 7:22'));

const whole = await search({ query: 'total', wholeWord: true });
check('whole word leaves Subtotal alone', () =>
    assert.equal(at(whole), '3:12 4:9 5:5 6:8 7:22 7:33'),
);

const special = await search({ query: 'Subtotal(1)' });
check('a plain query is not read as a pattern', () => assert.equal(at(special), '5:13'));

const pattern = await search({
    query: 'Subtotal\\((\\d+)\\)',
    regex: true,
    replacement: 'Part($1, "$&", $$)',
});
check('a pattern matches, and its replacement names what was captured', () => {
    assert.equal(at(pattern), '5:13 5:27');
    assert.deepEqual(
        pattern.matches.map((m) => m.replacement),
        ['Part(1, "Subtotal(1)", $)', 'Part(22, "Subtotal(22)", $)'],
    );
});

const namedPattern = await search({
    query: '(?<fn>Subtotal)\\((?<arg>\\d+)\\)',
    regex: true,
    replacement: '$<fn>Item($<arg>, $<missing>)',
});
const unnamedWithNamedRef = await search({
    query: 'Subtotal\\((\\d+)\\)',
    regex: true,
    replacement: '$<fn>($1)',
});
check('named capture groups ($<name>) expand identically to the editor UI matcher', () => {
    assert.deepEqual(
        namedPattern.matches.map((m) => m.replacement),
        ['SubtotalItem(1, )', 'SubtotalItem(22, )'],
    );
    assert.deepEqual(
        unnamedWithNamedRef.matches.map((m) => m.replacement),
        ['$<fn>(1)', '$<fn>(22)'],
    );
});

const literal = await search({ query: 'Subtotal(1)', replacement: 'Part($1)\\n' });
check('a plain replacement is taken as written', () =>
    assert.equal(literal.matches[0].replacement, 'Part($1)\\n'),
);

const anchored = await search({ query: '^    (Dim|If) ', regex: true, matchCase: true });
check('^ is the start of a line, not of the module', () => assert.equal(at(anchored), '4:1 6:1'));

const ends = await search({ query: 'Then$', regex: true });
check('$ is the end of a line, before its line break', () => {
    assert.equal(at(ends), '6:18');
    assert.equal(ends.matches[0].endColumn, 22);
});

const dot = await search({ query: 'Dim.*total =', regex: true });
check('. does not cross a line', () => assert.equal(dot.matches.length, 0));

const across = await search({
    query: 'If total > 0 Then\\n(.*)\\n\\s*End If',
    regex: true,
    replacement: '$1',
});
check('a pattern with \\n matches across lines and says where it ends', () => {
    assert.equal(across.matches.length, 1);
    const [m] = across.matches;
    assert.equal(`${m.line}:${m.column}-${m.endLine}:${m.endColumn}`, '6:5-8:11');
    assert.equal(m.matched, 'If total > 0 Then\n        Debug.Print "Total: " & total\n    End If');
    assert.equal(m.replacement, '        Debug.Print "Total: " & total');
    assert.equal(m.length, 'If total > 0 Then'.length);
});

const typed = await search({ query: 'End If\r\nEnd Sub', replacement: 'End If\r\n\r\nEnd Sub' });
check(
    'a plain query typed over two lines matches them, and its replacement keeps its lines',
    () => {
        assert.equal(at(typed), '8:5');
        assert.equal(typed.matches[0].endLine, 9);
        assert.equal(typed.matches[0].replacement, 'End If\n\nEnd Sub');
    },
);

const empty = await search({ query: '^', regex: true });
check('a pattern that matches nothing at all is found once a line and ends', () =>
    assert.equal(empty.matches.length, 9),
);

const broken = await search({ query: 'Subtotal(', regex: true });
check('a pattern that does not parse is said to be invalid, not empty', () => {
    assert.equal(broken.matches.length, 0);
    assert.equal(broken.invalid, true);
});

const tab = await search({
    query: '(total) =',
    regex: true,
    matchCase: true,
    replacement: '$1\\t=\\n$2$10',
});
check('\\t and \\n are a tab and a line break; a group that does not exist stays as typed', () =>
    assert.equal(tab.matches[0].replacement, 'total\t=\n$2total0'),
);

// A list stops at 500 rows; a replace must reach every match. It stopped at 500 too, and the
// panel then said no matches remained over a project that still held the rest.
const MANY = 'many.xlsm';
await call('project/open', {
    projectId: MANY,
    generation: 1,
    host: 'excel',
    modules: [
        {
            moduleName: 'Rows',
            source: Array.from({ length: 1200 }, (_, row) => `    cell = cell + ${row}`).join(
                '\r\n',
            ),
            type: 'standard',
        },
    ],
});
const listed = await call('workspace/search', {
    scope: 'project',
    projectId: MANY,
    query: 'cell =',
});
const replaced = await call('workspace/search', {
    scope: 'project',
    projectId: MANY,
    query: 'cell =',
    replacement: 'value =',
});
check('a list of matches stops at 500 and says it was cut short', () => {
    assert.equal(listed.matches.length, 500);
    assert.equal(listed.truncated, true);
});
check("a replace is given every match, past the list's 500", () => {
    assert.equal(replaced.matches.length, 1200);
    assert.equal(replaced.truncated, false);
    assert.equal(replaced.matches.at(-1).line, 1200);
});

// A pattern that backtracks without end. Unstopped it never answers, and this thread is the
// one that analyses, so it took analysis with it until the editor was reopened.
const LONG = 'long.xlsm';
await call('project/open', {
    projectId: LONG,
    generation: 1,
    host: 'excel',
    modules: [
        {
            moduleName: 'Wide',
            source: Array.from(
                { length: 400 },
                () =>
                    `    total = total + amount * 3 ' ${'the running value of the ledger '.repeat(4)}`,
            ).join('\r\n'),
            type: 'standard',
        },
    ],
});
const started = Date.now();
const runaway = await call('workspace/search', {
    scope: 'project',
    projectId: LONG,
    query: '(.*)*zebra',
    regex: true,
});
const took = Date.now() - started;
check('a pattern that backtracks without end is stopped and said to be unusable', () => {
    assert.equal(runaway.invalid, true);
    assert.equal(runaway.matches.length, 0);
    assert.ok(took >= 1500 && took < 8000, `it took ${took} ms`);
});
const afterwards = await call('workspace/search', {
    scope: 'project',
    projectId: LONG,
    query: 'ledger\\s+$',
    regex: true,
});
check('and the engine answers the next search', () => assert.equal(afterwards.matches.length, 400));

// Whole-word queries with non-word boundary punctuation, exact 500-match limit, astral zero-length
// regex, and missing scope target must behave accurately.
const EDGE = 'search-edge.xlsm';
await call('project/open', {
    projectId: EDGE,
    generation: 1,
    modules: [
        {
            moduleName: 'Punct',
            source: [
                'Option Explicit',
                'Sub Test()',
                '    x = obj.Value + 1',
                '    y = obj.Values + 1',
                "    ' emoji: 😀",
                'End Sub',
            ].join('\r\n'),
            type: 'standard',
        },
        {
            moduleName: 'Exact500',
            source: Array.from({ length: 500 }, () => 'hit').join('\r\n'),
            type: 'standard',
        },
    ],
});
const punctWhole = await call('workspace/search', {
    scope: 'module',
    projectId: EDGE,
    module: 'Punct',
    query: '.Value',
    wholeWord: true,
});
check(
    'wholeWord allows non-word leading punctuation like .Value while still bounding trailing word chars',
    () => {
        assert.equal(punctWhole.matches.length, 1, JSON.stringify(punctWhole));
        assert.equal(punctWhole.matches[0].line, 3);
    },
);
const exact500 = await call('workspace/search', {
    scope: 'module',
    projectId: EDGE,
    module: 'Exact500',
    query: 'hit',
});
check('exactly 500 matches is not falsely flagged truncated', () => {
    assert.equal(exact500.matches.length, 500);
    assert.equal(exact500.truncated, false);
});
const zeroAstral = await call('workspace/search', {
    scope: 'module',
    projectId: EDGE,
    module: 'Punct',
    query: '(?=😀)',
    regex: true,
});
check('zero-length /u regex advances past surrogate pairs cleanly', () => {
    assert.equal(zeroAstral.invalid, undefined);
    assert.equal(zeroAstral.matches.length, 1);
});
const missingProject = await call('workspace/search', { scope: 'project', query: 'hit' });
const missingModule = await call('workspace/search', {
    scope: 'module',
    projectId: EDGE,
    query: 'hit',
});
check('scoped search with missing projectId or module does not widen to all modules', () => {
    assert.equal(missingProject.matches.length, 0);
    assert.equal(missingModule.matches.length, 0);
});

// codeOnly filtering and preserveCase replacement across workspace/search (#439).
const FILTER_PROJ = 'search-filter.xlsm';
await call('project/open', {
    projectId: FILTER_PROJ,
    generation: 1,
    modules: [
        {
            moduleName: 'Ledger',
            source: [
                'Option Explicit',
                "' invoice header comment _",
                '  continued INVOICE comment',
                'Public Sub ProcessInvoice()',
                '    Dim invoice As Long',
                '    Dim INVOICE_MAX As Long',
                '    Debug.Print "Invoice label" \' trailing invoice',
                '    invoice = INVOICE_MAX : Rem inline invoice',
                'End Sub',
            ].join('\r\n'),
            type: 'standard',
        },
    ],
});
const allInvoices = await call('workspace/search', {
    scope: 'project',
    projectId: FILTER_PROJ,
    query: 'invoice',
});
const codeOnlyInvoices = await call('workspace/search', {
    scope: 'project',
    projectId: FILTER_PROJ,
    query: 'invoice',
    codeOnly: true,
    replacement: 'orderItem',
    preserveCase: true,
});
check('codeOnly skips comments, continued comments, Rem, and string literals', () => {
    assert.equal(allInvoices.matches.length, 10);
    assert.equal(
        codeOnlyInvoices.matches.map((m) => `${m.line}:${m.column}`).join(' '),
        '4:19 5:9 6:9 8:5 8:15',
    );
});
check('preserveCase adapts each match replacement to ALL CAPS, lowercase, and PascalCase', () => {
    assert.deepEqual(
        codeOnlyInvoices.matches.map((m) => [m.matched, m.replacement]),
        [
            ['Invoice', 'OrderItem'],
            ['invoice', 'orderitem'],
            ['INVOICE', 'ORDERITEM'],
            ['invoice', 'orderitem'],
            ['INVOICE', 'ORDERITEM'],
        ],
    );
});

stop();
process.exit(done());
