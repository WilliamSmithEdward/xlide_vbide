/*
 * The two inline comment features the shared analyzer ships, held through THIS engine:
 *
 *   suppression directives   ' @xlide-analysis-disable-<scope> [codes] [-- reason]
 *   XML doc comments         ''' <summary>...</summary>, C#'s tag vocabulary
 *
 * Both are upstream's (docs/xlide_vba_analysis_suppression_comments.md and the docs/ model in
 * xlide_vscode), and both ride paths this engine could drop: the worker's suppression filter, the
 * `documentation` field on hover/completion/signature, and the suppression quick fix. The owner's
 * ground rule is that everything stays INLINE - no sidecar metadata files - and this engine ships
 * no sidecar loader, so the inline route is the whole feature here.
 *
 * Every check compares a pair, because a filter that never fires and one that always fires read
 * identically from one side.
 *
 *   node test/inline-comments.mjs
 */

import { startEngine } from './harness.mjs';

const { call, stop } = await startEngine('inline-comments');
const CRLF = '\r\n';

let passed = 0;
const failures = [];
const check = (what, ok, detail) => {
    console.log(
        `  ${ok ? 'ok  ' : 'FAIL'} ${what}${detail !== undefined ? `  -- ${String(detail).slice(0, 140)}` : ''}`,
    );
    if (ok) {
        passed += 1;
    } else {
        failures.push(what);
    }
};

await call('initialize', {});

/** Diagnostics for one standard module standing alone in a fresh project. */
let opened = 0;
async function findingsIn(lines) {
    const source = lines.join(CRLF);
    opened += 1;
    const id = `p${opened}`;
    await call('project/open', {
        projectId: id,
        generation: 1,
        modules: [{ moduleName: 'Probe', source, type: 'standard' }],
    });
    const answer = await call('textDocument/diagnostics', {
        documentKey: `${id}/Probe`,
        projectId: id,
        generation: 1,
        source,
        moduleName: 'Probe',
        moduleType: 'standard',
    });
    return { source, id, diagnostics: answer.diagnostics ?? [] };
}

const codesOf = (d) =>
    d.diagnostics
        .map((one) => one.code)
        .sort()
        .join(',') || '(none)';

/* ---- every suppression scope, against the same finding ---------------------------------------- */

console.log('suppression directives:\n');

const bare = await findingsIn([
    'Option Explicit',
    '',
    'Public Sub Go()',
    '    missing1 = 1',
    'End Sub',
]);
check(
    'the bare finding is there to suppress',
    bare.diagnostics.some((d) => d.code === 'undeclared-variable'),
    codesOf(bare),
);

const nextLine = await findingsIn([
    'Option Explicit',
    '',
    'Public Sub Go()',
    "    ' @xlide-analysis-disable-next-line undeclared-variable -- probe",
    '    missing1 = 1',
    'End Sub',
]);
check('disable-next-line suppresses it', nextLine.diagnostics.length === 0, codesOf(nextLine));

const sameLine = await findingsIn([
    'Option Explicit',
    '',
    'Public Sub Go()',
    "    missing1 = 1 ' @xlide-analysis-disable-line undeclared-variable",
    'End Sub',
]);
check(
    'a trailing disable-line suppresses it',
    sameLine.diagnostics.length === 0,
    codesOf(sameLine),
);

const member = await findingsIn([
    'Option Explicit',
    '',
    "' @xlide-analysis-disable-next-member undeclared-variable",
    'Public Sub Go()',
    '    missing1 = 1',
    'End Sub',
    '',
    'Public Sub Other()',
    '    missing2 = 2',
    'End Sub',
]);
check(
    'disable-next-member covers that member and not the next',
    !member.diagnostics.some((d) => d.span.start < member.source.indexOf('Other')) &&
        member.diagnostics.some((d) => d.code === 'undeclared-variable'),
    codesOf(member),
);

const file = await findingsIn([
    "' @xlide-analysis-disable-file all -- generated",
    'Option Explicit',
    '',
    'Public Sub Go()',
    '    missing1 = 1',
    'End Sub',
]);
check('disable-file all silences the module', file.diagnostics.length === 0, codesOf(file));

const block = await findingsIn([
    'Option Explicit',
    '',
    'Public Sub Go()',
    "    ' @xlide-analysis-disable-block undeclared-variable",
    '    missing1 = 1',
    "    ' @xlide-analysis-enable-block undeclared-variable",
    '    missing2 = 2',
    'End Sub',
]);
check(
    'a block suppresses inside and not after',
    block.diagnostics.length === 1 &&
        block.source.slice(block.diagnostics[0]?.span.start).startsWith('missing2'),
    codesOf(block),
);

const unknown = await findingsIn([
    'Option Explicit',
    '',
    'Public Sub Go()',
    "    ' @xlide-analysis-disable-next-line bogus-code",
    '    missing1 = 1',
    'End Sub',
]);
check(
    'an unknown code suppresses nothing and is itself a finding',
    unknown.diagnostics.some((d) => d.code === 'undeclared-variable') &&
        unknown.diagnostics.some((d) => d.code === 'analysis-suppression-directive'),
    codesOf(unknown),
);

const late = await findingsIn([
    'Option Explicit',
    '',
    'Public Sub Go()',
    'End Sub',
    '',
    "' @xlide-analysis-disable-file all",
]);
check(
    'a late disable-file is a directive finding, not a guess',
    late.diagnostics.some((d) => d.code === 'analysis-suppression-directive'),
    codesOf(late),
);

/* ---- ''' docs through hover, signature help, and completion ----------------------------------- */

console.log('\nXML doc comments:\n');

const docSource = [
    'Option Explicit',
    '',
    "''' <summary>Doubles a count for the probe.</summary>",
    "''' <param name=\"n\">how many to start from</param>",
    "''' <returns>twice n</returns>",
    'Public Function Twice(ByVal n As Long) As Long',
    '    Twice = n * 2',
    'End Function',
    '',
    'Public Sub Caller()',
    '    Dim answer As Long',
    '    answer = Twice(21)',
    'End Sub',
].join(CRLF);

await call('project/open', {
    projectId: 'docs',
    generation: 1,
    modules: [{ moduleName: 'Documented', source: docSource, type: 'standard' }],
});

const hover = await call('textDocument/hover', {
    projectId: 'docs',
    moduleName: 'Documented',
    source: docSource,
    offset: docSource.indexOf('Twice(21)') + 2,
    moduleType: 'standard',
});
check(
    "hover on a call carries the ''' summary",
    String(hover.hover?.documentation ?? '').includes('Doubles a count'),
    JSON.stringify(hover.hover?.documentation ?? null)?.slice(0, 90),
);

const signature = await call('textDocument/signatureHelp', {
    projectId: 'docs',
    moduleName: 'Documented',
    source: docSource,
    offset: docSource.indexOf('Twice(21)') + 'Twice('.length,
    moduleType: 'standard',
});
check(
    'signature help carries the <param> doc',
    JSON.stringify(signature.signature ?? {}).includes('how many to start from'),
    JSON.stringify(signature.signature ?? null)?.slice(0, 120),
);

const completionSource = docSource.replace('answer = Twice(21)', 'answer = Twic');
const completion = await call('textDocument/completion', {
    projectId: 'docs',
    moduleName: 'Documented',
    source: completionSource,
    offset: completionSource.indexOf('answer = Twic') + 'answer = Twic'.length,
    moduleType: 'standard',
});
const twice = (completion.items ?? []).find((one) => one.label === 'Twice');
check(
    "completion's item carries the doc",
    String(twice?.documentation ?? '').includes('Doubles a count'),
    JSON.stringify(twice?.documentation ?? null)?.slice(0, 90),
);

/* ---- all three grammars on one member, in any order --------------------------------------------- */

console.log('\nstacking:\n');

// Suppression, then the test directive, then the doc block DIRECTLY above the member: the order
// that worked even before the doc scan learned tolerance (measured as a five-order matrix,
// 2026-08-27, when it was the ONLY order all three survived). These two checks were the
// tripwire for xlide_vscode#53 landing; it landed as c67487a, and the checks after them now
// pin the tolerance itself.
const stackedSource = [
    'Option Explicit',
    '',
    "' @xlide-analysis-disable-next-member event-handler-module-scope -- stacked",
    '\' @xlide-test tags="stack"',
    "''' <summary>Documented, suppressed, and a test.</summary>",
    'Public Sub Workbook_Open()',
    '    Debug.Print 1',
    'End Sub',
].join(CRLF);

await call('project/open', {
    projectId: 'stack',
    generation: 1,
    host: 'excel',
    modules: [{ moduleName: 'Stacked', source: stackedSource, type: 'standard' }],
});

const stackedFindings = await call('textDocument/diagnostics', {
    documentKey: 'stack/Stacked',
    projectId: 'stack',
    generation: 1,
    source: stackedSource,
    moduleName: 'Stacked',
    moduleType: 'standard',
    host: 'excel',
});
check(
    'the member suppression pierces the test directive and the doc block',
    (stackedFindings.diagnostics ?? []).length === 0,
    (stackedFindings.diagnostics ?? []).map((d) => d.code).join(',') || '(none)',
);

const stackedHover = await call('textDocument/hover', {
    projectId: 'stack',
    moduleName: 'Stacked',
    source: stackedSource,
    offset: stackedSource.indexOf('Workbook_Open()') + 2,
    moduleType: 'standard',
});
check(
    "and the ''' block directly above the member still reaches hover",
    String(stackedHover.hover?.documentation ?? '').includes('Documented, suppressed'),
    JSON.stringify(stackedHover.hover?.documentation ?? null)?.slice(0, 80),
);

// THE ORDERS THAT USED TO LOSE THE DOCS. Before c67487a the doc scan took only a contiguous
// ''' block immediately above the member, so xlide's own directives between the block and the
// Sub silently detached it - hover just went quiet, with nothing anywhere saying why
// (xlide_vscode#53, filed off the 2026-08-27 matrix). The scan reads through xlide's grammar
// now: doc FIRST with both directives under it, and doc BETWEEN the directives, both keep all
// three features alive. A red here means the tolerance regressed upstream.
const docFirstSource = [
    'Option Explicit',
    '',
    "''' <summary>Doc first, directives after.</summary>",
    "' @xlide-analysis-disable-next-member event-handler-module-scope -- doc first",
    '\' @xlide-test tags="docfirst"',
    'Public Sub Workbook_Activate()',
    '    Debug.Print 1',
    'End Sub',
    '',
    "''' <summary>Doc between the directives.</summary>",
    "' @xlide-analysis-disable-next-member event-handler-module-scope -- doc between",
    "''' <remarks>A second block, nearer the member, still one voice.</remarks>",
    '\' @xlide-test tags="between"',
    'Public Sub Workbook_Deactivate()',
    '    Debug.Print 1',
    'End Sub',
].join(CRLF);

await call('project/open', {
    projectId: 'stack2',
    generation: 1,
    host: 'excel',
    modules: [{ moduleName: 'Tolerant', source: docFirstSource, type: 'standard' }],
});

const tolerantFindings = await call('textDocument/diagnostics', {
    documentKey: 'stack2/Tolerant',
    projectId: 'stack2',
    generation: 1,
    source: docFirstSource,
    moduleName: 'Tolerant',
    moduleType: 'standard',
    host: 'excel',
});
check(
    'suppression still lands in both re-ordered stacks',
    (tolerantFindings.diagnostics ?? []).length === 0,
    (tolerantFindings.diagnostics ?? []).map((d) => d.code).join(',') || '(none)',
);

const docFirstHover = await call('textDocument/hover', {
    projectId: 'stack2',
    moduleName: 'Tolerant',
    source: docFirstSource,
    offset: docFirstSource.indexOf('Workbook_Activate()') + 2,
    moduleType: 'standard',
});
check(
    'a doc block above the directives reaches hover through them',
    String(docFirstHover.hover?.documentation ?? '').includes('Doc first'),
    JSON.stringify(docFirstHover.hover?.documentation ?? null)?.slice(0, 80),
);

const docBetweenHover = await call('textDocument/hover', {
    projectId: 'stack2',
    moduleName: 'Tolerant',
    source: docFirstSource,
    offset: docFirstSource.indexOf('Workbook_Deactivate()') + 2,
    moduleType: 'standard',
});
check(
    'and a doc block threaded between the directives reaches hover too',
    String(docBetweenHover.hover?.documentation ?? '').includes('Doc between'),
    JSON.stringify(docBetweenHover.hover?.documentation ?? null)?.slice(0, 80),
);

/* ---- the suppression quick fix, applied and re-measured --------------------------------------- */

console.log('\nthe suppression quick fix:\n');

const fixable = await findingsIn([
    'Option Explicit',
    '',
    'Public Sub Go()',
    '    missing1 = 1',
    'End Sub',
]);
const finding = fixable.diagnostics.find((d) => d.code === 'undeclared-variable');
const actions =
    finding === undefined
        ? { actions: [] }
        : await call('textDocument/codeAction', {
              projectId: fixable.id,
              moduleName: 'Probe',
              source: fixable.source,
              start: finding.span.start,
              end: finding.span.end,
              moduleType: 'standard',
          });
const suppress = (actions.actions ?? []).filter((a) => /suppress/i.test(a.title));
check(
    'a suppression action is offered at the finding',
    suppress.length > 0,
    (actions.actions ?? [])
        .map((a) => a.title)
        .join(' | ')
        .slice(0, 140),
);

if (suppress[0]) {
    // Applied the way the page applies it - the edits, nothing else - then asked again.
    let text = fixable.source;
    for (const edit of [...suppress[0].edits].sort((a, b) => b.start - a.start)) {
        text = text.slice(0, edit.start) + edit.text + text.slice(edit.end);
    }

    await call('project/open', {
        projectId: fixable.id,
        generation: 2,
        modules: [{ moduleName: 'Probe', source: text, type: 'standard' }],
    });
    const again = await call('textDocument/diagnostics', {
        documentKey: `${fixable.id}/Probe`,
        projectId: fixable.id,
        generation: 2,
        source: text,
        moduleName: 'Probe',
        moduleType: 'standard',
    });
    check(
        'applying it suppresses the finding and adds no directive finding',
        (again.diagnostics ?? []).length === 0,
        (again.diagnostics ?? []).map((d) => d.code).join(',') || '(none)',
    );
}

await stop();
console.log(`\n${passed} passed, ${failures.length} failed`);
if (failures.length > 0) {
    failures.forEach((one) => console.log(`  ${one}`));
}
process.exit(failures.length > 0 ? 1 : 0);
