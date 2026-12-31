// Regression tests for #649 (upstream xlide_vscode v14.1.8 / #1949):
// Broken string continuations (missing `& _`), bare literal and operator statement starts
// (both at module level and inside procedures), juxtaposed literals in typed Const / Optional
// defaults, localized diagnostic output, and zero false positives on valid VBA continuations,
// line numbers, With-block leaders, and conditional compilation directives.

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('broken-continuation-649');
const { check, done } = reporter();
const CRLF = '\r\n';

async function analyze(projectId, generation, moduleName, source) {
    await call('project/open', {
        projectId,
        generation,
        references: [],
        modules: [{ moduleName, source, type: 'standard' }],
    });
    const res = await call('textDocument/diagnostics', {
        documentKey: `${projectId}/${moduleName}`,
        projectId,
        generation,
        source,
        moduleName,
        moduleType: 'standard',
    });
    return res.diagnostics ?? [];
}

try {
    await call('initialize', {});
    let gen = 1;

    // 1. Exact reporter repro at module level (#649): missing `& _` between strings.
    {
        const src = [
            'Option Explicit', // 1
            'Const str As String = "text 1 "', // 2
            '    "text 2 "', // 3
            '',
        ].join(CRLF);
        const diags = await analyze('P649', gen++, 'ModDecl', src);
        const err = diags.find((d) => d.severity === 'error' && d.at?.startLine === 3);
        check(
            'module-level Const followed by bare string literal reports compile error on line 3',
            () => {
                assert.ok(err, `expected error on line 3, got ${JSON.stringify(diags)}`);
                assert.equal(err.code, 'malformed-statement');
                assert.match(err.message, /"text 2 "/);
                assert.match(
                    err.message,
                    /Expected: line number or label or statement or end of statement/,
                );
            },
        );
    }

    // 2. Exact reporter repro inside a procedure.
    {
        const src = [
            'Option Explicit', // 1
            'Public Sub Demo()', // 2
            '    Const str As String = "text 1 "', // 3
            '        "text 2 "', // 4
            '    Debug.Print str', // 5
            'End Sub', // 6
            '',
        ].join(CRLF);
        const diags = await analyze('P649', gen++, 'ModProc', src);
        const err = diags.find((d) => d.severity === 'error' && d.at?.startLine === 4);
        check(
            'in-procedure Const followed by bare string literal reports compile error on line 4',
            () => {
                assert.ok(err, `expected error on line 4, got ${JSON.stringify(diags)}`);
                assert.equal(err.code, 'malformed-statement');
                assert.match(err.message, /"text 2 "/);
            },
        );
    }

    // 3. Line continuation missing `&` (`Const str As String = "text 1 " _` / `"text 2 "`).
    {
        const modSrc = [
            'Option Explicit', // 1
            'Const str As String = "text 1 " _', // 2
            '    "text 2 "', // 3
            '',
        ].join(CRLF);
        const procSrc = [
            'Option Explicit', // 1
            'Public Sub Demo()', // 2
            '    Const str As String = "text 1 " _', // 3
            '        "text 2 "', // 4
            '    Debug.Print str', // 5
            'End Sub', // 6
            '',
        ].join(CRLF);
        const modDiags = await analyze('P649', gen++, 'ModMissingAmp', modSrc);
        const procDiags = await analyze('P649', gen++, 'ProcMissingAmp', procSrc);
        check(
            'line continuation missing & in typed Const reports error at module level and inside Sub',
            () => {
                const mErr = modDiags.find((d) => d.severity === 'error');
                const pErr = procDiags.find((d) => d.severity === 'error');
                assert.ok(mErr, `expected module-level error, got ${JSON.stringify(modDiags)}`);
                assert.match(mErr.message, /Expected: end of statement/);
                assert.ok(pErr, `expected procedure-level error, got ${JSON.stringify(procDiags)}`);
                assert.match(pErr.message, /Syntax error/);
            },
        );
    }

    // 4. Bare operators, word operators, value-only keywords, juxtaposed Optional defaults, and If..Then "orphan".
    {
        const src = [
            'Option Explicit', // 1
            'Public Sub InvalidStarts(Optional ByVal s As String = "a" "b")', // 2
            '    & "dangling"', // 3
            '    True', // 4
            '    And s', // 5
            '    If True Then "orphan"', // 6
            '    Debug.Print s', // 7
            'End Sub', // 8
            '',
        ].join(CRLF);
        const diags = await analyze('P649', gen++, 'ModEdges', src);
        const errorsByLine = new Map();
        for (const d of diags.filter((x) => x.severity === 'error')) {
            const line = d.at?.startLine ?? -1;
            const list = errorsByLine.get(line) ?? [];
            list.push(d);
            errorsByLine.set(line, list);
        }
        check(
            'bare operators, value-only keywords, juxtaposed Optional default, and single-line If literal all report errors without phantom missing-block-closer',
            () => {
                for (const line of [2, 3, 4, 5, 6]) {
                    assert.ok(
                        errorsByLine.has(line),
                        `expected compile error on line ${line}, got ${JSON.stringify(diags)}`,
                    );
                }
                assert.equal(
                    diags.some((d) => d.code === 'missing-block-closer'),
                    false,
                    `unexpected phantom missing-block-closer: ${JSON.stringify(diags)}`,
                );
            },
        );
    }

    // 5. Valid positive controls: proper `& _` continuation, line numbers, With leaders, and `#If` directives.
    {
        const src = [
            'Option Explicit', // 1
            'Private Const ModJoined As String = "text 1 " & _', // 2
            '    "text 2 "', // 3
            '', // 4
            'Public Function ValidControls() As String', // 5
            '    Const localJoined As String = "part 1 " & _', // 6
            '        "part 2 "', // 7
            '    Dim s As String', // 8
            '    If True Then 10', // 9
            '10  s = ModJoined & localJoined', // 10
            '&HFF s = s & "!"', // 11
            '#If VBA7 Then', // 12
            '    ValidControls = s', // 13
            '#Else', // 14
            '    ValidControls = s', // 15
            '#End If', // 16
            'End Function', // 17
            '',
        ].join(CRLF);
        const diags = await analyze('P649', gen++, 'ModValid', src);
        const errors = diags.filter((d) => d.severity === 'error');
        check(
            'valid & _ continuations, line numbers (decimal/hex), If..Then lineNumber, and #If directives produce zero errors',
            () => {
                assert.deepEqual(errors, []);
            },
        );
    }

    // 6. Localization: synced ja.json translates the new v14.1.8 statementCannotStartWith phrase.
    {
        await call('workspace/setLocale', { locale: 'ja' });
        const src = [
            'Option Explicit', // 1
            'Const str As String = "text 1 "', // 2
            '    "text 2 "', // 3
            '',
        ].join(CRLF);
        const diags = await analyze('P649', gen++, 'ModJa', src);
        const err = diags.find((d) => d.severity === 'error' && d.at?.startLine === 3);
        check(
            'synced Japanese analyzer locale translates malformed-statement phrase from v14.1.8',
            () => {
                assert.ok(err, `expected Japanese error on line 3, got ${JSON.stringify(diags)}`);
                assert.equal(err.code, 'malformed-statement');
                assert.match(err.message, /ステートメントを '"text 2 "' で始めることはできません/);
            },
        );
        await call('workspace/setLocale', { locale: 'en' });
    }
} finally {
    await stop();
}

process.exit(done());
