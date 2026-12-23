/*
 * Inline Variable through the real engine, and the two VBA traps it declines rather than springs.
 *
 * BRACKETS. `Foo x` passes by reference and `Foo (x)` passes by value, so an inliner that
 * parenthesises for precedence changes how a call binds. EVALUATION COUNT. A variable read three
 * times becomes three evaluations of its initialiser. Both are settled by inlining only an ATOMIC
 * initialiser - a literal, or a name with its member chain - and the refusals below are where that
 * rule is visible.
 *
 *   node test/inline-variable.mjs
 *   node test/inline-variable.mjs --exe
 */

import { startEngine } from './harness.mjs';

const { call, stop } = await startEngine('inline-variable');
const CRLF = '\r\n';

let passed = 0;
const failures = [];
const check = (what, ok, detail) => {
    console.log(
        `  ${ok ? 'ok  ' : 'FAIL'} ${what}${detail !== undefined ? `  -- ${String(detail).slice(0, 170)}` : ''}`,
    );
    if (ok) {
        passed += 1;
    } else {
        failures.push(what);
    }
};
const done = () => {
    console.log(`\n${passed} passed, ${failures.length} failed`);
    for (const one of failures) {
        console.log(`  ${one}`);
    }
    process.exit(failures.length === 0 ? 0 : 1);
};

await call('initialize', {});

let opened = 0;

/** Inlines the name at its declaration and hands the module back whole. */
async function inline(lines, name) {
    const source = lines.join(CRLF);
    opened += 1;
    const projectId = `p${opened}`;

    await call('project/open', {
        projectId,
        generation: 1,
        host: 'excel',
        modules: [{ moduleName: 'Probe', source, type: 'standard' }],
    });

    // The caret on the declaration, which is where a developer puts it.
    const at = source.indexOf(` ${name} `, source.indexOf('Dim') >= 0 ? source.indexOf('Dim') : 0);
    const answer = await call('textDocument/inlineVariable', {
        projectId,
        moduleName: 'Probe',
        source,
        moduleType: 'standard',
        offset: at + 1,
    });

    return { ...answer, lines: (answer.source ?? '').split(CRLF) };
}

const has = (answer, text) => answer.lines.some((one) => one.trim() === text);

/* ---- a literal, read more than once ------------------------------------------------------------ */

const literal = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim limit As Long',
        '    limit = 10',
        '    Debug.Print limit',
        '    Debug.Print limit * 2',
        'End Sub',
    ],
    'limit',
);

check(
    'a literal is inlined',
    !literal.refused,
    literal.refused ?? `${literal.variable} -> ${literal.value}`,
);
check(
    'every use is replaced',
    has(literal, 'Debug.Print 10') && has(literal, 'Debug.Print 10 * 2') && literal.replaced === 2,
    `${literal.replaced} use(s)`,
);
check(
    'the declaration is gone',
    !literal.lines.some((one) => one.includes('Dim limit')),
    literal.lines.map((one) => one.trim()).join(' | '),
);
check(
    'and so is the assignment',
    !literal.lines.some((one) => one.includes('limit =')),
    literal.lines.map((one) => one.trim()).join(' | '),
);

/* ---- an object, which is the case people actually reach for ------------------------------------- */

const object = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim ws As Object',
        '    Set ws = Sheet1',
        '    Debug.Print ws.Name',
        '    Debug.Print ws.Index',
        'End Sub',
    ],
    'ws',
);

check(
    'a Set assignment of a plain name is inlined',
    !object.refused && object.value === 'Sheet1',
    object.refused ?? object.value,
);
check(
    'and its member chains come out qualified by the name',
    has(object, 'Debug.Print Sheet1.Name') && has(object, 'Debug.Print Sheet1.Index'),
    object.lines
        .filter((one) => one.includes('Debug.Print'))
        .map((one) => one.trim())
        .join(' | '),
);

/* ---- a member chain is atomic too --------------------------------------------------------------- */

const chain = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim who As String',
        '    who = Application.UserName',
        '    Debug.Print who',
        'End Sub',
    ],
    'who',
);

check(
    'a member chain with no call is atomic',
    !chain.refused && has(chain, 'Debug.Print Application.UserName'),
    chain.refused ?? chain.value,
);

/* ---- the refusals -------------------------------------------------------------------------------- */

console.log('\nrefusals:\n');

const arithmetic = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim total As Long',
        '    total = 2 + 3',
        '    Debug.Print total',
        'End Sub',
    ],
    'total',
);
check(
    'refused: an expression that would need brackets',
    /brackets/i.test(String(arithmetic.refused)) && !arithmetic.source,
    arithmetic.refused,
);

const called = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim cell As Object',
        '    Set cell = Sheet1.Cells(1, 1)',
        '    Debug.Print cell.Value',
        '    Debug.Print cell.Row',
        'End Sub',
    ],
    'cell',
);
check(
    'refused: a call, which would be made once per use',
    /not a literal or a plain name/i.test(String(called.refused)) && !called.source,
    called.refused,
);

const twice = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim n As Long',
        '    n = 1',
        '    n = 2',
        '    Debug.Print n',
        'End Sub',
    ],
    'n',
);
check(
    'refused: assigned more than once',
    /assigned 2 times/i.test(String(twice.refused)) && !twice.source,
    twice.refused,
);

const readFirst = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim n As Long',
        '    Debug.Print n',
        '    n = 1',
        '    Debug.Print n',
        'End Sub',
    ],
    'n',
);
check(
    'refused: read before it is assigned',
    /read before it is assigned/i.test(String(readFirst.refused)) && !readFirst.source,
    readFirst.refused,
);

const unread = await inline(
    ['Option Explicit', '', 'Public Sub Post()', '    Dim n As Long', '    n = 1', 'End Sub'],
    'n',
);
check(
    'refused: assigned and never read',
    /never read/i.test(String(unread.refused)) && !unread.source,
    unread.refused,
);

const parameter = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post(ByVal seed As Long)',
        '    Debug.Print seed',
        'End Sub',
    ],
    'seed',
);
check(
    "refused: a parameter, whose value is the caller's",
    /is a parameter/i.test(String(parameter.refused)) && !parameter.source,
    parameter.refused,
);

const constant = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Const limit As Long = 10',
        '    Debug.Print limit',
        'End Sub',
    ],
    'limit',
);
check(
    'refused: a Const, which is already a name for a value',
    /is a Const/i.test(String(constant.refused)) && !constant.source,
    constant.refused,
);

const shared = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim a As Long, b As Long',
        '    a = 1',
        '    Debug.Print a + b',
        'End Sub',
    ],
    'a',
);
check(
    'refused: a declaration shared with another name',
    /shares its declaration/i.test(String(shared.refused)) && !shared.source,
    shared.refused,
);

const selfAssign = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Object',
        '    Set x = x.Parent',
        '    Debug.Print x.Name',
        'End Sub',
    ],
    'x',
);
check(
    'refused: self-referencing assignment',
    /references itself/i.test(String(selfAssign.refused)) && !selfAssign.source,
    selfAssign.refused,
);

const staticLocal = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Static n As Long',
        '    n = 1',
        '    Debug.Print n',
        'End Sub',
    ],
    'n',
);
check(
    'refused: Static local variable',
    /Static/i.test(String(staticLocal.refused)) && !staticLocal.source,
    staticLocal.refused,
);

const colonDim = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim n As Long: Debug.Print "keep"',
        '    n = 1',
        '    Debug.Print n',
        'End Sub',
    ],
    'n',
);
check(
    'refused: colon-joined Dim declaration line',
    /shares its declaration line/i.test(String(colonDim.refused)) && !colonDim.source,
    colonDim.refused,
);

const branchAssign = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post(ByVal flag As Boolean)',
        '    Dim n As Long',
        '    If flag Then',
        '        n = 1',
        '    End If',
        '    Debug.Print n',
        'End Sub',
    ],
    'n',
);
check(
    'refused: assignment inside conditional block read outside it',
    /conditional or loop/i.test(String(branchAssign.refused)) && !branchAssign.source,
    branchAssign.refused,
);

const mutatedRhs = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim y As Long',
        '    Dim x As Long',
        '    y = 1',
        '    x = y',
        '    y = 99',
        '    Debug.Print x',
        'End Sub',
    ],
    'x',
);
check(
    'refused: RHS variable mutated before read',
    /modified before/i.test(String(mutatedRhs.refused)) && !mutatedRhs.source,
    mutatedRhs.refused,
);

const negPow = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Long',
        '    x = -2',
        '    Debug.Print x ^ 2',
        'End Sub',
    ],
    'x',
);
check(
    'refused: negative literal before exponentiation operator',
    /precedence/i.test(String(negPow.refused)) && !negPow.source,
    negPow.refused,
);

const elseArmRead = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post(ByVal flag As Boolean)',
        '    Dim n As Long',
        '    If flag Then',
        '        n = 1',
        '    Else',
        '        Debug.Print n',
        '    End If',
        'End Sub',
    ],
    'n',
);
check(
    'refused: assigned in If arm and read in Else arm',
    /conditional or loop/i.test(String(elseArmRead.refused)) && !elseArmRead.source,
    elseArmRead.refused,
);

const selectArmRead = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post(ByVal k As Long)',
        '    Dim n As Long',
        '    Select Case k',
        '        Case 1',
        '            n = 1',
        '        Case 2',
        '            Debug.Print n',
        '    End Select',
        'End Sub',
    ],
    'n',
);
check(
    'refused: assigned in one Select Case arm and read in another',
    /conditional or loop/i.test(String(selectArmRead.refused)) && !selectArmRead.source,
    selectArmRead.refused,
);

const loopMutated = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim i As Long',
        '    Dim y As Long',
        '    Dim x As Long',
        '    y = 1',
        '    x = y',
        '    For i = 1 To 3',
        '        Debug.Print x',
        '        y = y + 1',
        '    Next i',
        'End Sub',
    ],
    'x',
);
check(
    'refused: RHS variable mutated after read inside a loop',
    /modified before/i.test(String(loopMutated.refused)) && !loopMutated.source,
    loopMutated.refused,
);

const memberMutated = await inline(
    [
        'Option Explicit',
        'Private Type Box',
        '    Val As Long',
        'End Type',
        '',
        'Public Sub Post()',
        '    Dim b As Box',
        '    Dim x As Long',
        '    b.Val = 1',
        '    x = b.Val',
        '    b.Val = 2',
        '    Debug.Print x',
        'End Sub',
    ],
    'x',
);
check(
    'refused: dotted member chain mutated before read',
    /modified before/i.test(String(memberMutated.refused)) && !memberMutated.source,
    memberMutated.refused,
);

// Wave 5 regressions
{
    const mod1 = [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Long',
        '    x = 99',
        '    Debug.Print Module2.x',
        '    Debug.Print x',
        'End Sub',
    ].join(CRLF);
    const mod2 = ['Option Explicit', 'Public x As Long'].join(CRLF);
    opened += 1;
    const pid = `p${opened}`;
    await call('project/open', {
        projectId: pid,
        generation: 1,
        host: 'excel',
        modules: [
            { moduleName: 'Probe', source: mod1, type: 'standard' },
            { moduleName: 'Module2', source: mod2, type: 'standard' },
        ],
    });
    const qualCaret = await call('textDocument/inlineVariable', {
        projectId: pid,
        moduleName: 'Probe',
        source: mod1,
        moduleType: 'standard',
        offset: mod1.indexOf('Module2.x') + 'Module2.'.length,
    });
    check(
        'refused: caret on qualified member Module2.x when local x exists',
        typeof qualCaret.refused === 'string' && !qualCaret.source,
        qualCaret.refused,
    );
}

const impureFn = await inline(
    [
        'Option Explicit',
        '',
        'Private Function NextId() As Long',
        '    NextId = 1',
        'End Function',
        '',
        'Public Sub Post()',
        '    Dim id As Long',
        '    id = NextId',
        '    Debug.Print id, id',
        'End Sub',
    ],
    'id',
);
check(
    'refused: zero-arg Function RHS cannot be inlined',
    /Function or Property Get/i.test(String(impureFn.refused)) && !impureFn.source,
    impureFn.refused,
);

const impureRnd = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim r As Double',
        '    r = Rnd',
        '    Debug.Print r, r',
        'End Sub',
    ],
    'r',
);
check(
    'refused: impure VBA runtime function Rnd cannot be inlined',
    /side effects|change/i.test(String(impureRnd.refused)) && !impureRnd.source,
    impureRnd.refused,
);

const suffixedRead = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim s As String',
        '    s = "hi"',
        '    Debug.Print s$',
        'End Sub',
    ],
    's',
);
check(
    'refused: type-suffixed read s$ cannot be inlined with a literal',
    /type suffix/i.test(String(suffixedRead.refused)) && !suffixedRead.source,
    suffixedRead.refused,
);

const staticProcInline = await inline(
    [
        'Option Explicit',
        '',
        'Public Static Sub Post()',
        '    Dim n As Long',
        '    n = 1',
        '    Debug.Print n',
        'End Sub',
    ],
    'n',
);
check(
    'refused: local inside a Static Sub cannot be inlined',
    /Static/i.test(String(staticProcInline.refused)) && !staticProcInline.source,
    staticProcInline.refused,
);

const gotoBypass = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post(ByVal skip As Boolean)',
        '    Dim n As Long',
        '    If skip Then GoTo AfterAssign',
        '    n = 42',
        'AfterAssign:',
        '    Debug.Print n',
        'End Sub',
    ],
    'n',
);
check(
    'refused: GoTo jumping past assignment blocks inlining',
    /bypassed by GoTo/i.test(String(gotoBypass.refused)) && !gotoBypass.source,
    gotoBypass.refused,
);

const singleLineIfMut = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post(ByVal obj As Object, ByVal flag As Boolean)',
        '    Dim c As Variant',
        '    c = obj.Count',
        '    If flag Then obj.Count = 99',
        '    Debug.Print c',
        'End Sub',
    ],
    'c',
);
check(
    'refused: late-bound mutation inside single-line If Then branch',
    /modified before/i.test(String(singleLineIfMut.refused)) && !singleLineIfMut.source,
    singleLineIfMut.refused,
);

const trailingApostropheComment = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Long',
        "    x = 42 ' trailing explanation",
        '    Debug.Print x',
        'End Sub',
    ],
    'x',
);
check(
    'assignment with trailing apostrophe comment is cleanly inlined',
    !trailingApostropheComment.refused &&
        trailingApostropheComment.value === '42' &&
        has(trailingApostropheComment, 'Debug.Print 42'),
    trailingApostropheComment.refused ?? trailingApostropheComment.value,
);

const trailingRemComment = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Long',
        '    x = 42 : Rem trailing rem explanation',
        '    Debug.Print x',
        'End Sub',
    ],
    'x',
);
check(
    'assignment with trailing : Rem comment is cleanly inlined',
    !trailingRemComment.refused &&
        trailingRemComment.value === '42' &&
        has(trailingRemComment, 'Debug.Print 42'),
    trailingRemComment.refused ?? trailingRemComment.value,
);

const explicitLetAssign = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Long',
        '    Let x = 42',
        '    Debug.Print x + 1',
        'End Sub',
    ],
    'x',
);
check(
    'explicit Let x = 42 assignment is cleanly inlined',
    !explicitLetAssign.refused &&
        explicitLetAssign.value === '42' &&
        has(explicitLetAssign, 'Debug.Print 42 + 1'),
    explicitLetAssign.refused ?? explicitLetAssign.value,
);

const quotedApostropheWithComment = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim msg As String',
        '    msg = "it\'s fine" \' outer comment',
        '    Debug.Print msg',
        'End Sub',
    ],
    'msg',
);
check(
    'apostrophe inside string literal is preserved while outer comment is stripped',
    !quotedApostropheWithComment.refused &&
        quotedApostropheWithComment.value === '"it\'s fine"' &&
        has(quotedApostropheWithComment, 'Debug.Print "it\'s fine"'),
    quotedApostropheWithComment.refused ?? quotedApostropheWithComment.value,
);

const colonMultiStmtAssign = await inline(
    [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Long',
        '    x = 42 : Debug.Print "keep"',
        '    Debug.Print x',
        'End Sub',
    ],
    'x',
);
check(
    'refused: colon-joined statement on assignment line',
    /another statement/i.test(String(colonMultiStmtAssign.refused)) && !colonMultiStmtAssign.source,
    colonMultiStmtAssign.refused,
);

/* ---- and the result analyses ---------------------------------------------------------------------- */

console.log('\nthe result is code the analyzer accepts:\n');

await call('project/open', {
    projectId: 'clean',
    generation: 1,
    host: 'excel',
    modules: [{ moduleName: 'Probe', source: literal.source, type: 'standard' }],
});
const findings = await call('textDocument/diagnostics', {
    documentKey: 'clean/Probe',
    projectId: 'clean',
    generation: 1,
    source: literal.source,
    moduleName: 'Probe',
    moduleType: 'standard',
});
check(
    'the module the variable left reports nothing',
    (findings.diagnostics ?? []).length === 0,
    (findings.diagnostics ?? []).map((one) => `${one.code}@${one.at.startLine}`).join(', ') ||
        '(none)',
);

stop();
done();
