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
    'Option Explicit',                                  // 1
    '',                                                 // 2
    'Public Sub Total()',                               // 3
    '    Dim total As Long',                            // 4
    '    total = Subtotal(1) + Subtotal(22)',           // 5
    '    If total > 0 Then',                            // 6
    '        Debug.Print "Total: " & total',            // 7
    '    End If',                                       // 8
    'End Sub',                                          // 9
].join('\r\n');

await call('initialize', {});
await call('project/open', {
    projectId: PROJECT,
    generation: 1,
    host: 'excel',
    modules: [{ moduleName: 'M', source: SOURCE, type: 'standard' }],
});

const search = (params) => call('workspace/search', { scope: 'project', projectId: PROJECT, ...params });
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
check('whole word leaves Subtotal alone', () => assert.equal(at(whole), '3:12 4:9 5:5 6:8 7:22 7:33'));

const special = await search({ query: 'Subtotal(1)' });
check('a plain query is not read as a pattern', () => assert.equal(at(special), '5:13'));

const pattern = await search({ query: 'Subtotal\\((\\d+)\\)', regex: true, replacement: 'Part($1, "$&", $$)' });
check('a pattern matches, and its replacement names what was captured', () => {
    assert.equal(at(pattern), '5:13 5:27');
    assert.deepEqual(pattern.matches.map((m) => m.replacement),
        ['Part(1, "Subtotal(1)", $)', 'Part(22, "Subtotal(22)", $)']);
});

const literal = await search({ query: 'Subtotal(1)', replacement: 'Part($1)\\n' });
check('a plain replacement is taken as written', () =>
    assert.equal(literal.matches[0].replacement, 'Part($1)\\n'));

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
check('a plain query typed over two lines matches them, and its replacement keeps its lines', () => {
    assert.equal(at(typed), '8:5');
    assert.equal(typed.matches[0].endLine, 9);
    assert.equal(typed.matches[0].replacement, 'End If\n\nEnd Sub');
});

const empty = await search({ query: '^', regex: true });
check('a pattern that matches nothing at all is found once a line and ends', () =>
    assert.equal(empty.matches.length, 9));

const broken = await search({ query: 'Subtotal(', regex: true });
check('a pattern that does not parse is said to be invalid, not empty', () => {
    assert.equal(broken.matches.length, 0);
    assert.equal(broken.invalid, true);
});

const tab = await search({ query: '(total) =', regex: true, matchCase: true, replacement: '$1\\t=\\n$2$10' });
check('\\t and \\n are a tab and a line break; a group that does not exist stays as typed', () =>
    assert.equal(tab.matches[0].replacement, 'total\t=\n$2total0'));

stop();
process.exit(done());
