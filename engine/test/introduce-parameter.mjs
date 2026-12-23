/*
 * Introduce Parameter through the real engine: the signature grows, and every caller is given the
 * value the local used to be assigned.
 *
 * THE VALUE HAS TO TRAVEL. A local's initialiser is written in the procedure's own scope, so an
 * expression naming another local means nothing at a call site in another module. That check is
 * what most of the refusals below are about, and it is the difference between a refactoring and a
 * project that stops compiling somewhere the developer was not looking.
 *
 *   node test/introduce-parameter.mjs
 *   node test/introduce-parameter.mjs --exe
 */

import { startEngine } from './harness.mjs';

const { call, stop } = await startEngine('introduce-parameter');
const CRLF = '\r\n';

let passed = 0;
const failures = [];
const check = (what, ok, detail) => {
    console.log(
        `  ${ok ? 'ok  ' : 'FAIL'} ${what}${detail !== undefined ? `  -- ${String(detail).slice(0, 190)}` : ''}`,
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

/** A project of named modules, with one local of the first turned into a parameter. */
async function introduce(modules, localName, { from = 'Source' } = {}) {
    opened += 1;
    const projectId = `p${opened}`;
    const seeded = Object.entries(modules).map(([moduleName, lines]) => ({
        moduleName,
        source: lines.join(CRLF),
        type: moduleName === 'Book' ? 'document' : 'standard',
    }));

    await call('project/open', { projectId, generation: 1, host: 'excel', modules: seeded });

    const source = seeded.find((one) => one.moduleName === from).source;
    const at = source.indexOf(` ${localName} `);
    const answer = await call('workspace/introduceParameter', {
        projectId,
        moduleName: from,
        source,
        moduleType: 'standard',
        offset: at + 1,
    });

    const byModule = new Map(
        (answer.modules ?? []).map((one) => [one.module, one.source.split(CRLF)]),
    );
    return { ...answer, byModule };
}

const has = (lines, text) => (lines ?? []).some((one) => one.trim() === text);

/* ---- a literal, with callers in two modules ----------------------------------------------------- */

const made = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post(ByVal label As String)',
            '    Dim rate As Double',
            '    rate = 1.2',
            '    Debug.Print label, rate',
            'End Sub',
            '',
            'Public Sub Nearby()',
            '    Post "here"',
            'End Sub',
        ],
        Caller: ['Option Explicit', '', 'Public Sub Far()', '    Post "there"', 'End Sub'],
    },
    'rate',
);

check(
    'the local becomes a parameter',
    !made.refused,
    made.refused ?? `${made.parameter} As ${made.type} = ${made.value}`,
);
check(
    'the signature grew, at the end where the argument goes',
    has(
        made.byModule.get('Source'),
        'Public Sub Post(ByVal label As String, ByVal rate As Double)',
    ),
    (made.byModule.get('Source') ?? []).find((one) => one.includes('Sub Post')),
);
check(
    'the declaration and the assignment are gone',
    !(made.byModule.get('Source') ?? []).some((one) => one.includes('Dim rate')) &&
        !(made.byModule.get('Source') ?? []).some((one) => one.trim().startsWith('rate =')),
    (made.byModule.get('Source') ?? [])
        .map((one) => one.trim())
        .filter(Boolean)
        .join(' | '),
);
check(
    'the body still reads it, now as the parameter',
    has(made.byModule.get('Source'), 'Debug.Print label, rate'),
);
check(
    'a caller in the same module passes the value',
    has(made.byModule.get('Source'), 'Post "here", 1.2'),
    (made.byModule.get('Source') ?? []).find((one) => one.includes('"here"')),
);
check(
    'and so does one in another module',
    has(made.byModule.get('Caller'), 'Post "there", 1.2'),
    (made.byModule.get('Caller') ?? []).find((one) => one.includes('"there"')),
);
check('both call sites are counted', made.callSites === 2, String(made.callSites));

/* ---- a parenthesised call, and one with no arguments at all ------------------------------------- */

const shapes = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Function Total() As Long',
            '    Dim seed As Long',
            '    seed = 3',
            '    Total = seed',
            'End Function',
            '',
            'Public Sub Use()',
            '    Debug.Print Total()',
            'End Sub',
        ],
    },
    'seed',
);

check(
    'a call with parentheses takes the argument inside them',
    has(shapes.byModule.get('Source'), 'Debug.Print Total(3)'),
    (shapes.byModule.get('Source') ?? []).find((one) => one.includes('Debug.Print')),
);
check(
    'and the empty parameter list becomes one parameter',
    has(shapes.byModule.get('Source'), 'Public Function Total(ByVal seed As Long) As Long'),
    (shapes.byModule.get('Source') ?? []).find((one) => one.includes('Function Total')),
);
check(
    'the Function return assignment is not rewritten as a call site',
    has(shapes.byModule.get('Source'), 'Total = seed') && shapes.callSites === 1,
    (shapes.byModule.get('Source') ?? []).find((one) => one.includes('Total =')),
);

const nested = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Function Calc(ByVal n As Long) As Long',
            '    Dim factor As Long',
            '    factor = 2',
            '    Calc = n * factor',
            'End Function',
            '',
            'Public Sub Callers()',
            '    Dim a As Long',
            '    a = Abs(Calc(10))',
            "    a = Calc(1) + Calc(2) ' comment",
            'End Sub',
        ],
    },
    'factor',
);

check(
    'nested and multiple calls on one line are spliced without corrupting outer calls or comments',
    !nested.refused &&
        has(nested.byModule.get('Source'), 'Calc = n * factor') &&
        has(nested.byModule.get('Source'), 'a = Abs(Calc(10, 2))') &&
        has(nested.byModule.get('Source'), "a = Calc(1, 2) + Calc(2, 2) ' comment") &&
        nested.callSites === 3,
    (nested.byModule.get('Source') ?? [])
        .filter((one) => one.includes('Calc'))
        .map((one) => one.trim())
        .join(' | '),
);

const arrayParam = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Fill(ByRef items() As Long)',
            '    Dim seed As Long',
            '    seed = 5',
            '    items(0) = seed',
            'End Sub',
        ],
    },
    'seed',
);

check(
    'an array parameter in the header keeps its parens balanced',
    !arrayParam.refused &&
        has(
            arrayParam.byModule.get('Source'),
            'Public Sub Fill(ByRef items() As Long, ByVal seed As Long)',
        ),
    (arrayParam.byModule.get('Source') ?? []).find((one) => one.includes('Sub Fill')) ??
        arrayParam.refused,
);

/* ---- the refusals --------------------------------------------------------------------------------- */

console.log('\nrefusals:\n');

const stranded = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post()',
            '    Dim basePrice As Double',
            '    basePrice = 10',
            '    Dim rate As Double',
            '    rate = basePrice * 1.2',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: the value names a local, which no caller can see',
    /'baseprice'/i.test(String(stranded.refused)) && stranded.modules.length === 0,
    stranded.refused,
);

const privateState = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Private held As Double',
            '',
            'Public Sub Post()',
            '    Dim rate As Double',
            '    rate = held',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: the value names something Private to the module',
    /'held'/i.test(String(privateState.refused)) && privateState.modules.length === 0,
    privateState.refused,
);

const twice = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post()',
            '    Dim rate As Double',
            '    rate = 1',
            '    rate = 2',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: assigned more than once',
    /assigned 2 times/i.test(String(twice.refused)),
    twice.refused,
);

const never = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post()',
            '    Dim rate As Double',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: never assigned, so there is no value to pass',
    /never assigned/i.test(String(never.refused)),
    never.refused,
);

const handler = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Book_Open()',
            '    Dim rate As Double',
            '    rate = 1',
            '    Debug.Print rate',
            'End Sub',
        ],
        Book: ['Option Explicit'],
    },
    'rate',
);
check(
    "refused: an event handler, whose signature is not this project's to change",
    /bound by its name/i.test(String(handler.refused)),
    handler.refused,
);

const already = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post(ByVal rate As Double)',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: already a parameter',
    /already a parameter/i.test(String(already.refused)),
    already.refused,
);

const constant = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post()',
            '    Const rate As Double = 1.2',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: a Const, whose value is fixed at compile time',
    /is a Const/i.test(String(constant.refused)),
    constant.refused,
);

const selfRef = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post()',
            '    Dim rate As Long',
            '    rate = rate + 1',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: a self-referencing initialiser',
    /'rate'/i.test(String(selfRef.refused)) && selfRef.modules.length === 0,
    selfRef.refused,
);

const optionalParam = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post(Optional ByVal label As String = "")',
            '    Dim rate As Long',
            '    rate = 1',
            '    Debug.Print label, rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: procedure already has Optional parameter',
    /Optional/i.test(String(optionalParam.refused)) && optionalParam.modules.length === 0,
    optionalParam.refused,
);

const trailingComment = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Function Compute(ByVal amount As Double) As Double',
            '    Dim rate As Double',
            "    rate = 1.2 ' tax rate",
            '    Compute = amount * rate',
            'End Function',
            '',
            'Public Sub Driver()',
            '    Debug.Print Compute(10)',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'trailing comment on assignment is stripped before splicing into parenthesised calls',
    !trailingComment.refused &&
        trailingComment.modules[0].source.includes('Debug.Print Compute(10, 1.2)'),
    trailingComment.refused ?? trailingComment.modules[0]?.source,
);

const colonAssign = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post()',
            '    Dim rate As Long',
            '    rate = 1: Debug.Print 9',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: colon-joined statement on assignment line',
    /another statement/i.test(String(colonAssign.refused)) && colonAssign.modules.length === 0,
    colonAssign.refused,
);

const subCalls = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Echo(ByVal n As Long)',
            '    Dim tag As Long',
            '    tag = 2',
            '    Debug.Print n, tag',
            'End Sub',
            '',
            'Public Sub Driver()',
            '    Echo (10)',
            'End Sub',
        ],
    },
    'tag',
);
check(
    'parenless Sub call with parenthesised first expression appends outside parens',
    !subCalls.refused && subCalls.modules[0].source.includes('    Echo (10), 2'),
    subCalls.refused ?? subCalls.modules[0]?.source,
);

const zeroArgCall = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Ping()',
            '    Dim n As Long',
            '    n = 7',
            '    Debug.Print n',
            'End Sub',
            '',
            'Public Sub Driver()',
            '    Call Ping',
            'End Sub',
        ],
    },
    'n',
);
check(
    'zero-arg Call statement gains parentheses when introducing first parameter',
    !zeroArgCall.refused && zeroArgCall.modules[0].source.includes('    Call Ping(7)'),
    zeroArgCall.refused ?? zeroArgCall.modules[0]?.source,
);

const wsEvent = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Private Sub Worksheet_Change(ByVal Target As Range)',
            '    Dim rate As Long',
            '    rate = 1',
            '    Debug.Print Target.Address, rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: host event handler Worksheet_Change',
    /bound by its name/i.test(String(wsEvent.refused)),
    wsEvent.refused,
);

const stringWord = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Say()',
            '    Dim hello As Long',
            '    Dim msg As String',
            '    msg = "hello"',
            '    hello = 1',
            '    Debug.Print msg, hello',
            'End Sub',
        ],
    },
    'msg',
);
check(
    'string literal containing a local name is not falsely rejected as stranded',
    !stringWord.refused && stringWord.value === '"hello"',
    stringWord.refused ?? stringWord.value,
);

// Wave 4 regressions
const formSrc = [
    'Option Explicit',
    '',
    'Private Sub OkButton_Click()',
    '    Dim rate As Long',
    '    rate = 1',
    '    Debug.Print rate',
    'End Sub',
].join(CRLF);
await call('project/open', {
    projectId: 'FormEvt',
    generation: 1,
    host: 'excel',
    modules: [
        {
            moduleName: 'EntryForm',
            source: formSrc,
            type: 'userform',
            implicitMembers: [{ name: 'OkButton', type: 'MSForms.CommandButton' }],
        },
    ],
});
const controlEvent = await call('workspace/introduceParameter', {
    projectId: 'FormEvt',
    moduleName: 'EntryForm',
    moduleType: 'userform',
    source: formSrc,
    offset: formSrc.indexOf('Dim rate') + 4,
});
check(
    'refused: UserForm control event handler OkButton_Click via implicitMembers',
    /bound by its name/i.test(String(controlEvent.refused)) && controlEvent.modules.length === 0,
    controlEvent.refused,
);

const namedArgCaller = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Echo(ByVal n As Long)',
            '    Dim tag As Long',
            '    tag = 2',
            '    Debug.Print n, tag',
            'End Sub',
            '',
            'Public Sub Driver()',
            '    Echo n:=10',
            'End Sub',
        ],
    },
    'tag',
);
check(
    'refused: named-argument call site refuses refactoring instead of leaving broken caller',
    typeof namedArgCaller.refused === 'string' && namedArgCaller.modules.length === 0,
    namedArgCaller.refused,
);

const stmtFuncParenExpr = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Function Calc(ByVal n As Long) As Long',
            '    Dim mult As Long',
            '    mult = 5',
            '    Calc = n * mult',
            'End Function',
            '',
            'Public Sub Driver()',
            '    Calc (1 + 2) * 3',
            'End Sub',
        ],
    },
    'mult',
);
check(
    'statement-position Function call with parenthesised leading expr appends outside parens',
    !stmtFuncParenExpr.refused &&
        stmtFuncParenExpr.modules[0].source.includes('    Calc (1 + 2) * 3, 5'),
    stmtFuncParenExpr.refused ?? stmtFuncParenExpr.modules[0]?.source,
);

const singleLineIfElseCall = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Ping(ByVal n As Long)',
            '    Dim tag As Long',
            '    tag = 7',
            '    Debug.Print n, tag',
            'End Sub',
            '',
            'Public Sub Driver(ByVal ok As Boolean)',
            '    If ok Then Ping 1 Else Debug.Print 0',
            'End Sub',
        ],
    },
    'tag',
);
check(
    'parenless call before Else in single-line If inserts argument before Else',
    !singleLineIfElseCall.refused &&
        singleLineIfElseCall.modules[0].source.includes('If ok Then Ping 1, 7 Else Debug.Print 0'),
    singleLineIfElseCall.refused ?? singleLineIfElseCall.modules[0]?.source,
);

const staticProc = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Static Sub Keep()',
            '    Dim n As Long',
            '    n = 1',
            '    Debug.Print n',
            'End Sub',
        ],
    },
    'n',
);
check(
    'refused: Static procedure local',
    /Static/i.test(String(staticProc.refused)) && staticProc.modules.length === 0,
    staticProc.refused,
);

const fixedStr = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Keep()',
            '    Dim code As String * 4',
            '    code = "ABCD"',
            '    Debug.Print code',
            'End Sub',
        ],
    },
    'code',
);
check(
    'refused: fixed-length String local',
    /fixed-length/i.test(String(fixedStr.refused)) && fixedStr.modules.length === 0,
    fixedStr.refused,
);

const condAssign = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Keep(ByVal flag As Boolean)',
            '    Dim n As Long',
            '    If flag Then',
            '        n = 1',
            '    End If',
            '    Debug.Print n',
            'End Sub',
        ],
    },
    'n',
);
check(
    'refused: assignment inside conditional block',
    /conditional or loop/i.test(String(condAssign.refused)) && condAssign.modules.length === 0,
    condAssign.refused,
);

const udtParam = await introduce(
    {
        Source: [
            'Option Explicit',
            'Public Type Point',
            '    X As Long',
            'End Type',
            'Public Origin As Point',
            '',
            'Public Sub Draw()',
            '    Dim pt As Point',
            '    pt = Origin',
            '    Debug.Print pt.X',
            'End Sub',
        ],
    },
    'pt',
);
check(
    'UDT local becomes a ByRef parameter',
    !udtParam.refused && udtParam.modules[0].source.includes('Public Sub Draw(ByRef pt As Point)'),
    udtParam.refused ?? udtParam.modules[0]?.source,
);

// Wave 5 regressions
{
    const mod1 = [
        'Option Explicit',
        '',
        'Public Sub Post()',
        '    Dim x As Long',
        '    x = 99',
        '    Debug.Print Module2.x, x',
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
            { moduleName: 'Source', source: mod1, type: 'standard' },
            { moduleName: 'Module2', source: mod2, type: 'standard' },
        ],
    });
    const qualCaret = await call('workspace/introduceParameter', {
        projectId: pid,
        moduleName: 'Source',
        source: mod1,
        moduleType: 'standard',
        offset: mod1.indexOf('Module2.x') + 'Module2.'.length,
    });
    check(
        'refused: caret on qualified member Module2.x when local x exists',
        typeof qualCaret.refused === 'string' && qualCaret.modules.length === 0,
        qualCaret.refused,
    );
}

const continuedCommentCall = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Function Calc(ByVal n As Long) As Long',
            '    Dim factor As Long',
            '    factor = 10',
            '    Calc = n * factor',
            'End Function',
            '',
            'Public Sub Driver()',
            "    Debug.Print Calc(1 _ ' note )",
            '    )',
            'End Sub',
        ],
    },
    'factor',
);
check(
    'refused: parenthesised continued call with comment containing paren is not corrupted',
    typeof continuedCommentCall.refused === 'string' && continuedCommentCall.modules.length === 0,
    continuedCommentCall.refused ?? continuedCommentCall.modules[0]?.source,
);

const zeroArgIndexed = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Function GetItems() As Variant',
            '    Dim cap As Long',
            '    cap = 10',
            '    GetItems = Array(cap, 20)',
            'End Function',
            '',
            'Public Sub Driver()',
            '    Debug.Print GetItems(1)',
            'End Sub',
        ],
    },
    'cap',
);
check(
    'zero-arg Function indexed call GetItems(1) becomes GetItems(10)(1)',
    !zeroArgIndexed.refused &&
        has(zeroArgIndexed.byModule.get('Source'), 'Debug.Print GetItems(10)(1)'),
    zeroArgIndexed.refused ?? zeroArgIndexed.modules[0]?.source,
);

const complexCallAndLineNum = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Foo(ByVal a As Long)',
            '    Dim bonus As Long',
            '    bonus = 10',
            '    Debug.Print a + bonus',
            'End Sub',
            '',
            'Public Sub Driver()',
            '100 Foo 1',
            'End Sub',
        ],
    },
    'bonus',
);
check(
    'line-numbered statement call 100 Foo 1 appends argument without parens',
    !complexCallAndLineNum.refused &&
        has(complexCallAndLineNum.byModule.get('Source'), '100 Foo 1, 10'),
    complexCallAndLineNum.refused ?? complexCallAndLineNum.modules[0]?.source,
);

{
    const clsSrc = [
        'Option Explicit',
        'Public Rate As Double',
        '',
        'Public Sub Ping()',
        '    Dim n As Long',
        '    n = 10',
        '    Debug.Print n, Rate',
        'End Sub',
    ].join(CRLF);
    const callerSrc = [
        'Option Explicit',
        '',
        'Public Sub Driver()',
        '    Dim arr(1 To 1) As Pricing',
        '    Set arr(1) = New Pricing',
        '    Call arr(1).Ping',
        'End Sub',
    ].join(CRLF);
    opened += 1;
    const pid = `p${opened}`;
    await call('project/open', {
        projectId: pid,
        generation: 1,
        host: 'excel',
        modules: [
            { moduleName: 'Pricing', source: clsSrc, type: 'class' },
            { moduleName: 'Main', source: callerSrc, type: 'standard' },
        ],
    });
    const complexCall = await call('workspace/introduceParameter', {
        projectId: pid,
        moduleName: 'Pricing',
        source: clsSrc,
        moduleType: 'class',
        offset: clsSrc.indexOf('Dim n') + 4,
    });
    const mainAfter = (complexCall.modules ?? []).find((m) => m.module === 'Main')?.source ?? '';
    check(
        'explicit Call with indexed receiver Call arr(1).Ping becomes Call arr(1).Ping(10)',
        !complexCall.refused && mainAfter.includes('Call arr(1).Ping(10)'),
        complexCall.refused ?? mainAfter,
    );
}

{
    const clsMeSrc = [
        'Option Explicit',
        'Public Rate As Double',
        '',
        'Public Sub Calc(ByVal amount As Double)',
        '    Dim factor As Double',
        '    factor = Me.Rate',
        '    Debug.Print amount * factor',
        'End Sub',
    ].join(CRLF);
    const clsBareSrc = [
        'Option Explicit',
        'Public Rate As Double',
        '',
        'Public Sub Calc(ByVal amount As Double)',
        '    Dim factor As Double',
        '    factor = Rate',
        '    Debug.Print amount * factor',
        'End Sub',
    ].join(CRLF);
    const mainSrc = [
        'Option Explicit',
        '',
        'Public Sub Driver()',
        '    Dim p As Pricing',
        '    Set p = New Pricing',
        '    p.Calc 100',
        'End Sub',
    ].join(CRLF);
    opened += 1;
    const pidMe = `p${opened}`;
    await call('project/open', {
        projectId: pidMe,
        generation: 1,
        host: 'excel',
        modules: [
            { moduleName: 'Pricing', source: clsMeSrc, type: 'class' },
            { moduleName: 'Main', source: mainSrc, type: 'standard' },
        ],
    });
    const usesMe = await call('workspace/introduceParameter', {
        projectId: pidMe,
        moduleName: 'Pricing',
        source: clsMeSrc,
        moduleType: 'class',
        offset: clsMeSrc.indexOf('Dim factor') + 4,
    });
    check(
        'refused: hoisting Me.Rate to callers',
        /Me/i.test(String(usesMe.refused)) && usesMe.modules.length === 0,
        usesMe.refused,
    );

    opened += 1;
    const pidBare = `p${opened}`;
    await call('project/open', {
        projectId: pidBare,
        generation: 1,
        host: 'excel',
        modules: [
            { moduleName: 'Pricing', source: clsBareSrc, type: 'class' },
            { moduleName: 'Main', source: mainSrc, type: 'standard' },
        ],
    });
    const usesInstanceMember = await call('workspace/introduceParameter', {
        projectId: pidBare,
        moduleName: 'Pricing',
        source: clsBareSrc,
        moduleType: 'class',
        offset: clsBareSrc.indexOf('Dim factor') + 4,
    });
    check(
        'refused: hoisting unqualified class member Rate when external callers exist',
        /'rate'/i.test(String(usesInstanceMember.refused)) &&
            usesInstanceMember.modules.length === 0,
        usesInstanceMember.refused,
    );
}

const withDotAssign = await introduce(
    {
        Source: [
            'Option Explicit',
            '',
            'Public Sub Post(ByVal obj As Object)',
            '    Dim rate As Double',
            '    With obj',
            '        rate = .Rate',
            '    End With',
            '    Debug.Print rate',
            'End Sub',
        ],
    },
    'rate',
);
check(
    'refused: assignment inside With block using leading dot',
    typeof withDotAssign.refused === 'string' && withDotAssign.modules.length === 0,
    withDotAssign.refused,
);

const privateEnumInit = await introduce(
    {
        Source: [
            'Option Explicit',
            'Private Enum Tone',
            '    ToneLow = 1',
            'End Enum',
            '',
            'Public Sub Post()',
            '    Dim t As Long',
            '    t = ToneLow',
            '    Debug.Print t',
            'End Sub',
        ],
    },
    't',
);
check(
    'refused: initialiser referencing Private Enum member',
    /'tonelow'/i.test(String(privateEnumInit.refused)) && privateEnumInit.modules.length === 0,
    privateEnumInit.refused,
);

/* ---- and what it produced analyses ------------------------------------------------------------------ */

console.log('\nthe result is code the analyzer accepts:\n');

await call('project/open', {
    projectId: 'clean',
    generation: 1,
    host: 'excel',
    modules: made.modules.map((one) => ({
        moduleName: one.module,
        source: one.source,
        type: 'standard',
    })),
});

let findings = [];
for (const one of made.modules) {
    const answer = await call('textDocument/diagnostics', {
        documentKey: `clean/${one.module}`,
        projectId: 'clean',
        generation: 1,
        source: one.source,
        moduleName: one.module,
        moduleType: 'standard',
    });
    findings = findings.concat((answer.diagnostics ?? []).map((d) => `${one.module}:${d.code}`));
}

check(
    'every module it touched reports nothing',
    findings.length === 0,
    findings.join(', ') || '(none)',
);

stop();
done();
