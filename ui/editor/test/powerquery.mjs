import assert from 'node:assert/strict';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

async function loadModule(relPath) {
  const built = await esbuild.build({
    entryPoints: [path.join(root, relPath)],
    bundle: true,
    write: false,
    format: 'esm',
    platform: 'node',
    target: 'node22',
  });
  const code = built.outputFiles[0].text;
  return import(`data:text/javascript;base64,${Buffer.from(code, 'utf8').toString('base64')}`);
}

const catalogMod = await loadModule('src/powerquery/mCatalog.ts');
const lexerMod = await loadModule('src/powerquery/mLexer.ts');
const parserMod = await loadModule('src/powerquery/mParser.ts');
const diagMod = await loadModule('src/powerquery/mDiagnostics.ts');
const formatMod = await loadModule('src/powerquery/mFormat.ts');
const lineageMod = await loadModule('src/powerquery/mLineage.ts');
const pqApiMod = await loadModule('src/powerquery/pqApi.ts');
const providerMod = await loadModule('src/powerquery/pqDiagnosticsProvider.ts');
const previewMod = await loadModule('src/powerquery/pqpreview.ts');
const storeMod = await loadModule('src/powerquery/pqStore.ts');
const agentDialogMod = await loadModule('src/agentdialog.ts');

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log(`ok   ${name}`);
}

test('Excel Power Query catalog covers full stdlib, Excel connectors, and enum parameter links', () => {
  const catalog = catalogMod.getMLibraryCatalog();
  assert.ok(catalog.functions.length >= 650, `expected >= 650 functions, got ${catalog.functions.length}`);
  assert.ok(catalog.constants.length >= 180, `expected >= 180 constants, got ${catalog.constants.length}`);
  assert.ok(catalog.byName.has('Excel.CurrentWorkbook'));
  assert.ok(catalog.byName.has('Excel.Workbook'));
  assert.ok(catalog.byName.has('Table.AddColumn'));

  const join = catalog.byName.get('Table.Join');
  assert.equal(join.kind, 'function');
  assert.equal(join.minArgs, 4);
  assert.equal(join.params[4].name, 'joinKind');
  assert.equal(join.params[4].enumNamespace, 'JoinKind');
  assert.equal(join.params[5].enumNamespace, 'JoinAlgorithm');

  const joinKinds = catalog.enumsByNamespace.get('JoinKind');
  assert.ok(joinKinds && joinKinds.some((e) => e.name === 'JoinKind.LeftOuter' && e.value === '1'));
});

test('formatMIdentifier and unquoteMIdentifier round-trip spaces and quotes', () => {
  assert.equal(catalogMod.formatMIdentifier('Source'), 'Source');
  assert.equal(catalogMod.formatMIdentifier('Filtered Rows'), '#"Filtered Rows"');
  assert.equal(catalogMod.formatMIdentifier('A "B" C'), '#"A ""B"" C"');
  assert.equal(catalogMod.unquoteMIdentifier('#"A ""B"" C"'), 'A "B" C');
  assert.equal(catalogMod.formatMIdentifier('let'), '#"let"');
});

test('lexM tokenizes comments, multiline strings, quoted identifiers, intrinsics, and numbers', () => {
  const src = [
    '// line comment',
    'let',
    '    #"Step (1) ""Raw""" = Excel.CurrentWorkbook(){[Name="Table1"]}[Content],',
    '    /* block',
    '       comment */',
    '    DateVal = #date(2026, 12, 12),',
    '    HexVal = 0xFF + 1.5e2',
    'in',
    '    DateVal',
  ].join('\n');
  const res = lexerMod.lexM(src);
  assert.equal(res.errors.length, 0);
  const quoted = res.tokens.find((t) => t.kind === 'quotedIdentifier');
  assert.equal(quoted.value, 'Step (1) "Raw"');
  assert.ok(res.tokens.some((t) => t.kind === 'intrinsic' && t.value === '#date'));
  assert.ok(res.tokens.some((t) => t.kind === 'number' && t.text === '0xFF'));
  assert.ok(res.tokens.some((t) => t.kind === 'number' && t.text === '1.5e2'));
});

test('parseMDocument extracts let/in applied steps, function params, active call, and external refs', () => {
  const src = [
    'let',
    '    Source = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],',
    '    #"Merged Queries" = Table.Join(Source, "Id", Customers, "Id", JoinKind.LeftOuter),',
    '    Helper = (x as number, optional factor as nullable number) as number => x * (factor ?? 1)',
    'in',
    '    #"Merged Queries"',
  ].join('\n');

  const analysis = parserMod.parseMDocument(src);
  assert.equal(analysis.lexErrors.length, 0);
  assert.equal(analysis.parseErrors.length, 0);
  assert.equal(analysis.queryKind, 'query');
  assert.equal(analysis.outline.length, 3);
  assert.equal(analysis.outline[0].name, 'Source');
  assert.equal(analysis.outline[1].name, 'Merged Queries');
  assert.equal(analysis.outline[1].isResultStep, true);
  assert.equal(analysis.outline[1].operation, 'Table.Join');
  assert.equal(analysis.outline[2].kind, 'Function');
  assert.equal(analysis.outline[2].children.length, 2);
  assert.ok(analysis.externalRefs.has('Customers'));

  const joinIdx = src.indexOf('JoinKind.LeftOuter');
  const active = parserMod.findActiveCallAtOffset(analysis, joinIdx + 2);
  assert.ok(active);
  assert.equal(active.call.callee, 'Table.Join');
  assert.equal(active.activeParam, 4);
});

test('diagnoseMDocument catches case mismatches, typos, arg counts, enum mismatches, trailing comma, and unused steps', () => {
  const bad = [
    'let',
    '    Source = table.fromrows({{1}}),',
    '    BadMember = Table.SelectRow(Source, each true),',
    '    BadArgs = Table.Join(Source, "Id"),',
    '    BadEnum = Table.Join(Source, "Id", Source, "Id", Order.Ascending),',
    '    UnusedStep = 42,',
    'in',
    '    BadEnum',
  ].join('\n');

  const analysis = parserMod.parseMDocument(bad);
  const diags = diagMod.diagnoseMDocument(analysis, { workbookQueries: ['Customers'] });
  const codes = new Set(diags.map((d) => d.code));

  assert.ok(codes.has('PQ104'), 'trailing comma before in');
  assert.ok(codes.has('PQ201'), 'case mismatch on table.fromrows');
  assert.ok(codes.has('PQ204'), 'unknown member Table.SelectRow');
  assert.ok(codes.has('PQ301'), 'too few args on Table.Join');
  assert.ok(codes.has('PQ303'), 'enum mismatch Order.Ascending in JoinKind slot');

  const caseDiag = diags.find((d) => d.code === 'PQ201');
  assert.equal(caseDiag.fixReplacement, 'Table.FromRows');
  const typoDiag = diags.find((d) => d.code === 'PQ204');
  assert.equal(typoDiag.fixReplacement, 'Table.SelectRows');

  // Unused step warning fires on clean-syntax query
  const unusedSrc = 'let\n    A = 1,\n    Dead = 2\nin\n    A';
  const unusedDiags = diagMod.diagnoseMDocument(parserMod.parseMDocument(unusedSrc));
  assert.ok(unusedDiags.some((d) => d.code === 'PQ401' && d.severity === 'info' && d.unnecessary === true));
});

test('formatMDocument formats let/in cleanly and is idempotent', () => {
  const messy = 'let Source=Excel.CurrentWorkbook(), #"Next Step"=Table.FirstN(Source,10) in #"Next Step"';
  const formatted = formatMod.formatMDocument(messy);
  assert.equal(
    formatted,
    'let\r\n    Source = Excel.CurrentWorkbook(),\r\n    #"Next Step" = Table.FirstN(Source, 10)\r\nin\r\n    #"Next Step"',
  );
  assert.equal(formatMod.formatMDocument(formatted), formatted);
});

test('computeWorkbookLineage, findQueryReferences, and rewriteQueryReferences handle dependencies and quoting', () => {
  const queries = [
    { name: 'Raw Sales', formula: 'let Source = Excel.CurrentWorkbook() in Source' },
    { name: 'Clean Sales', formula: 'let Source = #"Raw Sales", Out = Table.FirstN(Source, 5) in Out' },
    { name: 'Shadowed', formula: 'let #"Raw Sales" = 1, Out = #"Raw Sales" + 2 in Out' },
  ];

  const lineage = lineageMod.computeWorkbookLineage(queries);
  assert.deepEqual(lineage.get('Clean Sales').upstream, ['Raw Sales']);
  assert.deepEqual(lineage.get('Raw Sales').downstream, ['Clean Sales']);
  assert.deepEqual(lineage.get('Shadowed').upstream, []);

  const refs = lineageMod.findQueryReferences(queries, 'Raw Sales');
  assert.equal(refs.length, 1);
  assert.equal(refs[0].queryName, 'Clean Sales');

  const rewritten = lineageMod.rewriteQueryReferences(queries[1].formula, 'Raw Sales', 'Staging Sales (2026)');
  assert.equal(rewritten.count, 1);
  assert.ok(rewritten.formula.includes('#"Staging Sales (2026)"'));

  // Shadowed local step must NOT be rewritten
  const untouched = lineageMod.rewriteQueryReferences(queries[2].formula, 'Raw Sales', 'Other');
  assert.equal(untouched.count, 0);
});

test('pqApi analyze, outline, lineage, references, rewriteReferences, format, and catalog work cleanly', () => {
  const queries = [
    { name: 'BaseData', formula: 'let Source = Excel.CurrentWorkbook() in Source' },
    { name: 'Summary', formula: 'let Source = BaseData, Filtered = Table.SelectRow(Source, each true) in Filtered' },
  ];

  const analyzed = pqApiMod.pqAnalyze(queries[1].formula, ['BaseData', 'Summary'], 'Summary');
  assert.equal(analyzed.ok, true);
  assert.equal(analyzed.queryKind, 'query');
  assert.equal(analyzed.errorCount, 1);
  assert.ok(Array.isArray(analyzed.externalRefs) && analyzed.externalRefs.includes('BaseData'));
  assert.equal(analyzed.diagnostics[0].code, 'PQ204');

  const outlined = pqApiMod.pqOutline(queries[1].formula);
  assert.equal(outlined.outline.length, 2);

  const lin = pqApiMod.pqLineage(queries, 'Summary');
  assert.equal(lin.focus, 'Summary');
  assert.equal(lin.edges.length, 1);
  assert.deepEqual(lin.edges[0], { from: 'BaseData', to: 'Summary' });

  const refs = pqApiMod.pqReferences(queries, 'basedata');
  assert.equal(refs.name, 'BaseData');
  assert.equal(refs.count, 1);

  const rewrites = pqApiMod.pqRewriteReferences(queries, 'BaseData', 'Base Data 2026');
  assert.equal(rewrites.totalReplacements, 1);
  assert.equal(rewrites.relatedUpdates.length, 1);
  assert.ok(rewrites.relatedUpdates[0].formula.includes('#"Base Data 2026"'));

  const fmt = pqApiMod.pqFormat('let A=1 in A');
  assert.equal(fmt.changed, true);
  assert.equal(fmt.formatted, 'let\r\n    A = 1\r\nin\r\n    A');

  const catSummary = pqApiMod.pqCatalog();
  assert.ok(catSummary.total >= 850);
  assert.ok(catSummary.namespaces.some((n) => n.name === 'Excel'));

  const joinInfo = pqApiMod.pqCatalog({ name: 'Table.Join' });
  assert.equal(joinInfo.found, true);
  assert.equal(joinInfo.symbol.name, 'Table.Join');
  assert.ok(joinInfo.symbol.parameters[4].enumValues.includes('JoinKind.LeftOuter'));

  const joinKindNs = pqApiMod.pqCatalog({ name: 'JoinKind' });
  assert.equal(joinKindNs.found, true);
  assert.equal(joinKindNs.isNamespace, true);
  assert.ok(joinKindNs.members.some((m) => m.name === 'JoinKind.Inner'));

  const searchRes = pqApiMod.pqCatalog({ namespace: 'Excel', search: 'workbook' });
  assert.ok(searchRes.items.some((i) => i.name === 'Excel.CurrentWorkbook'));
});

test('agentdialog instructionsFor includes Power Query API guidance for Excel and scopes it off non-Excel hosts', () => {
  const baseState = {
    on: true,
    leansOpen: false,
    remembered: true,
    host: 'excel',
    pid: 1234,
    port: 55555,
    token: 'abcdef0123456789',
    baseUrl: 'http://127.0.0.1:55555/abcdef0123456789',
    agentUrl: 'http://127.0.0.1:55555/abcdef0123456789/agent',
    progId: 'Xlide.Api',
    discovery: 'xlide-api-1234.json',
    project: 'Budget.xlsm',
  };

  const excelText = agentDialogMod.instructionsFor(baseState);
  assert.ok(excelText.includes('Power Query'));
  assert.ok(excelText.includes('powerquery?action=catalog'));
  assert.ok(excelText.includes('powerquery?action=preview'));
  assert.ok(excelText.includes('powerquery?action=analyze'));
  assert.ok(excelText.includes('rewriteReferences=1'));
  assert.ok(excelText.includes('action=load'));
  assert.ok(excelText.includes('dataModel'));

  const wordText = agentDialogMod.instructionsFor({ ...baseState, host: 'word' });
  assert.ok(!wordText.includes('powerquery?action=catalog'));
  assert.ok(!wordText.includes('powerquery?action=preview'));
});

test('catalog removes Arrow placeholders, classifies Number constants as const, and formats dotted keywords safely', () => {
  const catalog = catalogMod.getMLibraryCatalog();
  assert.ok(!catalog.byName.has('Arrow.From'), 'Arrow.From placeholder removed');
  assert.equal(catalog.byName.get('Number.NaN').kind, 'const');
  assert.equal(catalog.byName.get('Number.PositiveInfinity').kind, 'const');
  assert.equal(catalogMod.formatMIdentifier('A.in'), '#"A.in"');
  assert.equal(catalogMod.formatMIdentifier('A.B'), 'A.B');
});

test('lexer treats NBSP and VT as whitespace instead of identifiers', () => {
  const res = lexerMod.lexM('let\u00A0A\u000B=\u00A01\u00A0in\u00A0A');
  assert.equal(res.errors.length, 0);
  const idents = res.tokens.filter((t) => t.kind === 'identifier').map((t) => t.value);
  assert.deepEqual(idents, ['A', 'A']);
});

test('parser handles multiline equality, nested let call args, non-recursive self-shadowing, scopes, types, and sections', () => {
  // Multiline equality must not raise PQ108
  const eqAnalysis = parserMod.parseMDocument('let\n    A = 1\n        = 1\nin\n    A');
  assert.equal(eqAnalysis.parseErrors.length, 0);

  // Nested let inside Table.AddColumn callback must count as 3 args (not >3)
  const nestedCall = [
    'let',
    '    Source = #table({"X"}, {{1}}),',
    '    Added = Table.AddColumn(Source, "Y", each let a = [X], b = a + 1 in b)',
    'in',
    '    Added',
  ].join('\n');
  const nestedAnalysis = parserMod.parseMDocument(nestedCall);
  const nestedDiags = diagMod.diagnoseMDocument(nestedAnalysis);
  assert.equal(nestedDiags.filter((d) => d.severity === 'error').length, 0);

  // Non-recursive self-shadowing: RHS Sales refers to external workbook query Sales
  const selfShadow = 'let\n    Sales = Table.SelectRows(Sales, each [Amt] > 0)\nin\n    Sales';
  const selfAnalysis = parserMod.parseMDocument(selfShadow);
  assert.ok(selfAnalysis.externalRefs.has('Sales'));
  const selfDiags = diagMod.diagnoseMDocument(selfAnalysis, { workbookQueries: ['Sales'] });
  assert.equal(selfDiags.filter((d) => d.severity === 'error').length, 0);

  // Complex type expressions + record sibling fields + section attributes must not raise PQ202
  const complexSrc = [
    '[Version = "1.0"]',
    'section Demo;',
    'shared Out = let',
    '    Rec = [A = 1, B = A + 2],',
    '    T = type table [Id = Int64.Type, Tags = {text}],',
    '    Fn = (x as number) as text => Number.ToText(x)',
    'in',
    '    [Rec = Rec, T = T, Fn = Fn]',
  ].join('\n');
  const complexDiags = diagMod.diagnoseMDocument(parserMod.parseMDocument(complexSrc));
  assert.equal(complexDiags.filter((d) => d.severity === 'error').length, 0);

  // IsParameterQuery inside a comment must NOT classify query as parameter
  const commentedParam = '// IsParameterQuery = true\nlet A = 1 in A';
  assert.equal(parserMod.parseMDocument(commentedParam).queryKind, 'query');
});

test('formatter preserves field selectors, nested let indent, trailing comments, @Self, postfix ?, and unary minus', () => {
  const cases = [
    'let\r\n    Source = r[2026Q1] + r[Q1.2026] + r[let],\r\n    Next = r[X]? - -(1 + 2),\r\n    Self = each @F(x),\r\n    T = type [X = number, Y = text]\r\nin\r\n    Source',
    'let\r\n    Source = #table({"A"}, {{1}}), // keep trailing comment\r\n    Added = Table.AddColumn(Source, "B", each\r\n        let\r\n            x = [A],\r\n            y = x + 1\r\n        in\r\n            y\r\n    )\r\nin\r\n    Added',
  ];
  for (const src of cases) {
    const first = formatMod.formatMDocument(src);
    assert.equal(formatMod.formatMDocument(first), first, 'formatter must be idempotent');
  }
  const tight = formatMod.formatMDocument('r[2026Q1] + r[Q1.2026] + r[let]');
  assert.equal(tight, 'r[2026Q1] + r[Q1.2026] + r[let]');
  const commentKept = formatMod.formatMDocument('let\n    A = 1, // note\n    B = 2\nin\n    B');
  assert.ok(commentKept.includes('A = 1, // note'), `expected trailing comment preserved, got:\n${commentKept}`);
});

test('pluggable PQ diagnostics provider seam supports external analyzers and clean reset', () => {
  const analysis = parserMod.parseMDocument('let A = 1 in A');
  const v0 = providerMod.getPqDiagnosticsProviderVersion();
  const custom = {
    id: 'upstream-mock',
    source: 'upstream',
    diagnose: () => [{
      code: 'UP001',
      severity: 'warning',
      message: 'Synthetic upstream finding',
      startLine: 1,
      startColumn: 1,
      endLine: 1,
      endColumn: 4,
    }],
  };
  providerMod.registerPqDiagnosticsProvider(custom);
  try {
    assert.equal(providerMod.getPqDiagnosticsProvider().id, 'upstream-mock');
    assert.equal(providerMod.getPqDiagnosticsProviderVersion(), v0 + 1);
    const out = providerMod.runPqDiagnostics(analysis);
    assert.equal(out.source, 'upstream');
    assert.equal(out.diagnostics.length, 1);
    assert.equal(out.diagnostics[0].code, 'UP001');
  } finally {
    providerMod.registerPqDiagnosticsProvider(null);
  }
  assert.equal(providerMod.getPqDiagnosticsProvider().id, 'xlide-builtin-pq');
  assert.equal(providerMod.getPqDiagnosticsProviderVersion(), v0 + 2);
});

test('pqLineage preserves downstream on cyclic upstream and rewriteQueryReferences rewrites @Self', () => {
  const cyclic = [
    { name: 'A', formula: 'let x = B in x' },
    { name: 'B', formula: 'let x = A in x' },
    { name: 'C', formula: 'let x = A in x' },
  ];
  const lin = pqApiMod.pqLineage(cyclic, 'A');
  assert.ok(lin.nodes.some((n) => n.name === 'C'), 'downstream C must remain visible even when A<->B cycles');

  const recursive = 'let\n    fn = (n as number) => if n <= 0 then 0 else @fn(n - 1)\nin\n    fn';
  const rw = lineageMod.rewriteQueryReferences('(n as number) => if n <= 0 then 0 else @Fact(n - 1)', 'Fact', 'My Fact');
  assert.equal(rw.count, 1);
  assert.ok(rw.formula.includes('@#"My Fact"'), `expected @#"My Fact", got ${rw.formula}`);
  assert.equal(parserMod.parseMDocument(recursive).parseErrors.length, 0);
});

test('pqpreview helpers compute column profiles, step deltas, CSV, M literals, and insert steps cleanly', () => {
  const cols = [
    { name: 'Id', typeName: 'Int64.Type', kind: 'number', nullable: false },
    { name: 'Note', typeName: 'Text.Type', kind: 'text', nullable: true },
  ];
  const rows = [
    [1, 'alpha'],
    [2, null],
    [2, { __xlide: 'error', reason: 'Expression.Error', message: 'Boom' }],
    [3, ''],
  ];

  const idProf = previewMod.computeColumnProfile(cols[0], rows, 0);
  assert.equal(idProf.valid, 4);
  assert.equal(idProf.distinct, 3);
  assert.equal(idProf.unique, 2);
  assert.equal(idProf.min, '1');
  assert.equal(idProf.max, '3');

  const noteProf = previewMod.computeColumnProfile(cols[1], rows, 1);
  assert.equal(noteProf.valid, 1);
  assert.equal(noteProf.empty, 2);
  assert.equal(noteProf.errors, 1);

  const prevReply = {
    ok: true, source: 'live', kind: 'table', elapsedMs: 10, draft: false, truncated: false,
    columns: [{ name: 'Id', typeName: 'Text.Type', kind: 'text', nullable: true }],
    rows: [['1'], ['2'], ['3'], ['4'], ['5']],
    totalColumns: 1, totalRows: 5,
  };
  const curReply = {
    ok: true, source: 'live', kind: 'table', elapsedMs: 12, draft: false, truncated: false,
    columns: cols,
    rows,
    totalColumns: 2, totalRows: 4,
  };
  const delta = previewMod.computePreviewDelta(prevReply, curReply);
  assert.equal(delta.colDiff, 1);
  assert.equal(delta.rowDiff, -1);
  assert.equal(delta.typeChanges, 1);
  assert.equal(delta.errorDiff, 1);
  assert.ok(delta.badges.includes('+1 col'));
  assert.ok(delta.badges.includes('-1 row'));

  const csv = previewMod.formatPreviewAsCsv(cols, [[1, 'a, "b"'], [2, null]]);
  assert.equal(csv, 'Id,Note\r\n1,"a, ""b"""\r\n2,');
  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'date', text: '2026-12-12' }), '#date(2026, 12, 12)');

  const snip = previewMod.buildInsertedStepSnippet('filterNotNull', '__PREV__', 'Amount');
  const updated = previewMod.insertStepIntoMFormula('let\r\n    Source = #table({"Amount"}, {{1}})\r\nin\r\n    Source', snip.stepName, snip.expression);
  assert.ok(updated.includes('#"Filtered Rows" = Table.SelectRows(Source, each [Amount] <> null and [Amount] <> "")'));
  assert.ok(updated.endsWith('in\r\n    #"Filtered Rows"'));
});

test('lexer rejects smart quotes/punctuation as ident, handles LS/PS whitespace without Monaco line desync, and flags lone # / 0x', () => {
  const smart = lexerMod.lexM('“hello”');
  assert.ok(!smart.tokens.some((t) => t.kind === 'ident'), 'smart quotes must not lex as identifier');

  const ls = lexerMod.lexM('let\u2028x = 1\u2029in x');
  assert.equal(ls.errors.length, 0);
  const xTok = ls.tokens.find((t) => t.value === 'x');
  assert.equal(xTok.startLine, 1);

  const loneHash = lexerMod.lexM('let x = # in x');
  assert.ok(loneHash.errors.some((e) => e.code === 'PQ005'));

  const bareHex = lexerMod.lexM('let x = 0x in x');
  assert.ok(bareHex.errors.some((e) => e.code === 'PQ005'));
});

test('parser handles try/otherwise/catch, bare try, typed function headers, custom type refs, nested let, and syntax checks', () => {
  const withTry = `let
    A = try 1 / 0 otherwise 0,
    B = try 1 / 0 catch (e) => e[Message],
    C = try 1 / 0,
    D = [if = 1, Order Date = #date(2026, 1, 1)],
    E = D[if]
in
    E`;
  const p1 = parserMod.parseMDocument(withTry);
  assert.equal(p1.parseErrors.length, 0, JSON.stringify(p1.parseErrors));
  assert.deepEqual(p1.outline.map((o) => o.name), ['A', 'B', 'C', 'D', 'E']);

  const fnExpr = `let
    MyType = type number,
    Fn = (x as MyType) as nullable logical => x > 0
in
    Fn(1)`;
  const p2 = parserMod.parseMDocument(fnExpr);
  assert.equal(p2.parseErrors.length, 0, JSON.stringify(p2.parseErrors));
  const d2 = diagMod.diagnoseMDocument(p2);
  assert.equal(d2.length, 0, `expected zero diagnostics for custom type ref & nullable return, got ${JSON.stringify(d2)}`);

  const nestedSelf = `let
    X = 1,
    Y = let X = X + 1 in X
in
    Y`;
  const d3 = diagMod.diagnoseMDocument(parserMod.parseMDocument(nestedSelf));
  assert.equal(d3.length, 0, `expected zero diagnostics for nested let self-shadowing, got ${JSON.stringify(d3)}`);

  const badIf = parserMod.parseMDocument('if true 1 else 2');
  assert.ok(badIf.parseErrors.some((e) => e.code === 'PQ110'), JSON.stringify(badIf.parseErrors));
  const missingElse = parserMod.parseMDocument('if true then 1');
  assert.ok(missingElse.parseErrors.some((e) => e.code === 'PQ111' && e.insertLine === 1), JSON.stringify(missingElse.parseErrors));
  const missingComma = parserMod.parseMDocument('let\n    A = 1\n    B = 2\nin\n    B');
  assert.ok(missingComma.parseErrors.some((e) => e.code === 'PQ108' && e.insertLine === 2), JSON.stringify(missingComma.parseErrors));
  const emptyLet = parserMod.parseMDocument('let in 1');
  assert.ok(emptyLet.parseErrors.some((e) => e.code === 'PQ112'));
  const missingRhs = parserMod.parseMDocument('let A = in A');
  assert.ok(missingRhs.parseErrors.some((e) => e.code === 'PQ113'));
  const trailingCommaIn = parserMod.parseMDocument('let A = 1, in A');
  assert.ok(trailingCommaIn.parseErrors.some((e) => e.code === 'PQ104'));
  const trailingCommaList = parserMod.parseMDocument('{1, 2,}');
  assert.ok(trailingCommaList.parseErrors.some((e) => e.code === 'PQ114'));
});

test('diagnostics prioritize local scope, validate intrinsic calls, and provide range-accurate quick fixes', () => {
  // Exact-case workbook query resolves cleanly even when a different-case local exists
  const exactWb = parserMod.parseMDocument('let\n    sales = 1,\n    Out = Sales\nin\n    Out');
  const dExactWb = diagMod.diagnoseMDocument(exactWb, { workbookQueries: ['Sales'] });
  assert.ok(!dExactWb.some((d) => d.code === 'PQ203'), JSON.stringify(dExactWb));

  // Unresolved identifier matching both local and workbook query case-insensitively prefers local scope (PQ203 over PQ202)
  const shadow = parserMod.parseMDocument('let\n    sales = 1,\n    Out = SaLeS\nin\n    Out');
  const dShadow = diagMod.diagnoseMDocument(shadow, { workbookQueries: ['SALES'] });
  assert.ok(dShadow.some((d) => d.code === 'PQ203' && d.fixReplacement === 'sales'), JSON.stringify(dShadow));

  // Non-callable #sections() -> PQ304 and wrong-arity #date(2026) -> PQ301
  const badIntr = parserMod.parseMDocument('let a = #sections(), b = #date(2026) in a');
  const dIntr = diagMod.diagnoseMDocument(badIntr);
  assert.ok(dIntr.some((d) => d.code === 'PQ304'), JSON.stringify(dIntr));
  assert.ok(dIntr.some((d) => d.code === 'PQ301'), JSON.stringify(dIntr));

  // PQ108, PQ111, PQ114, and safe PQ401 quick fixes carry fixTitle, fixReplacement, and fixRange
  const d108 = diagMod.diagnoseMDocument(parserMod.parseMDocument('let\n    A = 1\n    B = A\nin\n    B'));
  assert.ok(d108.some((d) => d.code === 'PQ108' && d.fixTitle && d.fixReplacement === ',' && d.fixRange), JSON.stringify(d108));

  const d111 = diagMod.diagnoseMDocument(parserMod.parseMDocument('if true then 1'));
  assert.ok(d111.some((d) => d.code === 'PQ111' && d.fixTitle && d.fixRange), JSON.stringify(d111));

  const d114 = diagMod.diagnoseMDocument(parserMod.parseMDocument('{1, 2,}'));
  assert.ok(d114.some((d) => d.code === 'PQ114' && d.fixTitle && d.fixReplacement === ''), JSON.stringify(d114));

  const d401 = diagMod.diagnoseMDocument(parserMod.parseMDocument('let\n    Unused = 1,\n    Used = 2\nin\n    Used'));
  const unusedFix = d401.find((d) => d.code === 'PQ401');
  assert.ok(unusedFix && unusedFix.fixTitle && unusedFix.fixRange && unusedFix.fixReplacement === '', JSON.stringify(d401));

  // Intrinsic caseMismatch in pqCatalog API
  const catDate = pqApiMod.pqCatalog({ name: '#Date' });
  assert.equal(catDate.caseMismatch, true);
  assert.equal(catDate.symbol.name, '#date');
});

test('formatter handles EOL, spread ..., non-unary null/true/false, postfix ?, else let, /* */, and contextual keywords', () => {
  assert.equal(formatMod.formatMDocument('let a = 1 in a', '  ', '\n'), 'let\n  a = 1\nin\n  a');

  const src = `let
    A = null - 1,
    B = {1..10},
    C = r[X]?[Y],
    D = if true then let x = 1 in x else let y = 2 in y,
    E = try 1 / 0 catch (e) => e,
    F = type table [Col = number],
    G = /* inline */ 42
in
    G`;
  const formatted = formatMod.formatMDocument(src, '    ', '\n');
  assert.ok(formatted.includes('A = null - 1,'), formatted);
  assert.ok(formatted.includes('B = {1..10},'), formatted);
  assert.ok(formatted.includes('C = r[X]?[Y],'), formatted);
  assert.ok(formatted.includes('catch (e) => e,'), formatted);
  assert.ok(formatted.includes('type table [Col = number],'), formatted);
  assert.ok(formatted.includes('/* inline */ 42'), formatted);
  assert.equal(formatMod.formatMDocument(formatted, '    ', '\n'), formatted, 'formatter must remain idempotent');
});

test('formatMFieldSelector, formatMLiteralValue, insertStepIntoMFormulaDetailed, and PowerQueryStore cache invariants', () => {
  assert.equal(catalogMod.formatMFieldSelector('Total Sales'), 'Total Sales');
  assert.equal(catalogMod.formatMFieldSelector('Total (USD)'), '#"Total (USD)"');
  assert.equal(catalogMod.formatMFieldSelector('if'), '#"if"');
  assert.equal(catalogMod.formatMIdentifier('A#(lf)B'), '#"A#(#)(lf)B"');

  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'time', text: '14:30:05' }), '#time(14, 30, 5)');
  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'datetime', text: '2026-12-12T08:15:30' }), '#datetime(2026, 12, 12, 8, 15, 30)');
  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'datetimezone', text: '2026-12-12T08:15:30-08:00' }), '#datetimezone(2026, 12, 12, 8, 15, 30, -8, 0)');
  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'duration', text: '2.03:04:05' }), '#duration(2, 3, 4, 5)');
  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'specialNumber', text: 'NaN' }), '#nan');
  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'specialNumber', text: 'Infinity' }), '#infinity');
  assert.equal(previewMod.formatMLiteralValue({ __xlide: 'specialNumber', text: '-Infinity' }), '-#infinity');

  // Trailing comment before `in` + special replacement token `$&` in step name
  const withComment = 'let\r\n    Source = #table({"Total (USD)"}, {{1}}) // keep comment\r\nin\r\n    Source';
  const snip = previewMod.buildInsertedStepSnippet('sortAsc', '__PREV__', 'Total (USD)');
  assert.ok(snip.expression.includes('{"Total (USD)", Order.Ascending}'), snip.expression);
  const res = previewMod.insertStepIntoMFormulaDetailed(withComment, 'Step $& 1', 'Table.Buffer(__PREV__)');
  assert.ok(res && res.formula.includes('Source = #table({"Total (USD)"}, {{1}}), // keep comment'), res?.formula);
  assert.ok(res && res.formula.includes('#"Step $& 1" = Table.Buffer(Source)'), res?.formula);
  assert.equal(res?.stepName, 'Step $& 1');

  // Non-let root and complex `in` expressions return null cleanly rather than corrupting M code
  assert.equal(previewMod.insertStepIntoMFormulaDetailed('#table({"A"}, {{1}})', 'Filtered', 'Table.FirstN(__PREV__, 5)'), null);
  assert.equal(previewMod.insertStepIntoMFormulaDetailed('let\r\n    Source = #table({"A"}, {{1}})\r\nin\r\n    Table.RowCount(Source)', 'Filtered', 'Table.FirstN(__PREV__, 5)'), null);

  // PowerQueryStore emits change reasons, bounds preview LRU cache, and prefers final schema over step schema
  const store = new storeMod.PowerQueryStore();
  const reasons = [];
  let previewEvents = 0;
  store.onChanged((reason) => reasons.push(reason));
  store.onPreviewChanged(() => previewEvents++);
  store.setSnapshot({
    ok: true,
    supported: true,
    stamp: 1,
    workbooks: [{
      display: 'Book1.xlsx',
      projectId: 'p1',
      supported: true,
      fastCombine: false,
      groups: [],
      queries: [{
        name: 'Sales',
        formula: 'let Source = 1 in Source',
        description: '',
        order: 0,
        isParameterQuery: false,
        connection: { loadTarget: 'connectionOnly', ranges: [], inModel: false, refreshWithRefreshAll: true, backgroundQuery: false },
      }],
    }],
  });
  store.setDraft('Book1.xlsx', 'Sales', 'let Source = 2 in Source');
  store.diagnoseQuery('Book1.xlsx', 'Sales', 'let Source = 2 in Source');
  store.setPreview('Book1.xlsx', 'Sales', 'Source', 'let Source = 2 in Source', {
    ok: true, source: 'live', kind: 'table', elapsedMs: 5, draft: true, truncated: false,
    columns: [{ name: 'StepCol', typeName: 'Int64.Type', kind: 'number', nullable: false }],
    rows: [[1]],
  });
  assert.equal(store.getSchemaColumns('Book1.xlsx', 'Sales')[0].name, 'StepCol');
  assert.equal(store.isPreviewStale('Book1.xlsx', 'Sales', 'Source'), false);
  store.setPreview('Book1.xlsx', 'Sales', null, 'let Source = 2 in Source', {
    ok: true, source: 'live', kind: 'table', elapsedMs: 5, draft: true, truncated: false,
    columns: [{ name: 'FinalCol', typeName: 'Int64.Type', kind: 'number', nullable: false }],
    rows: [[1]],
  });
  assert.equal(store.getSchemaColumns('Book1.xlsx', 'Sales')[0].name, 'FinalCol');
  // Subsequent step preview must NOT clobber final schema
  store.setPreview('Book1.xlsx', 'Sales', 'Source', 'let Source = 2 in Source', {
    ok: true, source: 'live', kind: 'table', elapsedMs: 5, draft: true, truncated: false,
    columns: [{ name: 'OtherStepCol', typeName: 'Int64.Type', kind: 'number', nullable: false }],
    rows: [[1]],
  });
  assert.equal(store.getSchemaColumns('Book1.xlsx', 'Sales')[0].name, 'FinalCol');
  store.setDraft('Book1.xlsx', 'Sales', 'let Source = 3 in Source');
  assert.equal(store.isPreviewStale('Book1.xlsx', 'Sales', null), true);
  assert.ok(reasons.includes('snapshot') && reasons.includes('draft'));
  assert.equal(previewEvents, 3);
});

test('deep hardening: Markdown backslash escaping, unused-step block comment comma, #(...) round-trip, catch variable, nested let/if/try, and trailing comments', () => {
  // CodeQL js/incomplete-sanitization: Markdown table escapes backslashes BEFORE pipes
  const md = previewMod.formatPreviewAsMarkdown(
    [{ name: 'Path\\|Pipe', typeName: 'text', kind: 'text', nullable: true }],
    [['C:\\dir\\|val']],
  );
  assert.ok(md.includes('Path\\\\\\|Pipe'), md);
  assert.ok(md.includes('C:\\\\dir\\\\\\|val'), md);

  // formatMIdentifier / unquoteMIdentifier round-trip on #(...) escapes
  assert.equal(catalogMod.unquoteMIdentifier(catalogMod.formatMIdentifier('Price #(USD)')), 'Price #(USD)');
  assert.equal(catalogMod.unquoteMIdentifier(catalogMod.formatMIdentifier('Line1\nLine2\tEnd')), 'Line1\nLine2\tEnd');

  // Unused-step quick fix must not slice inside block comments containing commas
  const withCommentComma = 'let\n    Source = 1 /* note, here */ ,\n    Unused = 2\nin\n    Source';
  const ccAnalysis = parserMod.parseMDocument(withCommentComma);
  const ccDiags = diagMod.diagnoseMDocument(ccAnalysis);
  const pq401 = ccDiags.find((d) => d.code === 'PQ401');
  assert.ok(pq401 && pq401.fixRange, 'should offer PQ401 quick fix');
  const lines = withCommentComma.split('\n');
  const off = (ln, col) => lines.slice(0, ln - 1).reduce((a, l) => a + l.length + 1, 0) + (col - 1);
  const afterFix =
    withCommentComma.slice(0, off(pq401.fixRange.startLine, pq401.fixRange.startColumn)) +
    withCommentComma.slice(off(pq401.fixRange.endLine, pq401.fixRange.endColumn));
  assert.ok(afterFix.includes('/* note, here */'), afterFix);
  assert.equal(parserMod.parseMDocument(afterFix).lexErrors.length, 0);

  // `catch` as a variable name must not terminate `each` or lambda scopes
  const catchVar = 'let\n    catch = 10,\n    f = each _ + catch + _,\n    res = List.Transform({1, 2}, (x) => x + catch + x)\nin\n    res';
  const catchAnalysis = parserMod.parseMDocument(catchVar);
  assert.equal(catchAnalysis.externalRefs.has('_'), false);
  assert.equal(catchAnalysis.externalRefs.has('x'), false);

  // Custom type in `catch (e as MyErr) =>` must not trigger PQ401
  const catchType = 'let\n    MyErr = type record,\n    x = try 1 / 0 catch (e as MyErr) => e[Message]\nin\n    x';
  const catchTypeDiags = diagMod.diagnoseMDocument(parserMod.parseMDocument(catchType));
  assert.equal(catchTypeDiags.some((d) => d.code === 'PQ401'), false);

  // Compound enum expression `Order.Ascending + 1` must not trigger PQ303
  const compoundEnum = 'let\n    A = Table.Join(t1, "a", t2, "a", Order.Ascending + 1)\nin\n    A';
  const compoundDiags = diagMod.diagnoseMDocument(parserMod.parseMDocument(compoundEnum));
  assert.equal(compoundDiags.some((d) => d.code === 'PQ303'), false);

  // Self-shadowed stdlib call on RHS (without @) still runs PQ302
  const selfShadow = 'let\n    Text.Trim = (x) => Text.Trim(x, " ", "extra")\nin\n    Text.Trim("a")';
  const selfShadowDiags = diagMod.diagnoseMDocument(parserMod.parseMDocument(selfShadow));
  assert.equal(selfShadowDiags.some((d) => d.code === 'PQ302'), true);

  // Formatter: `!` before keyword, `table []`, `nullable [...]`, `{-5..-1}`, nested `let` with inner `if`/`try`
  assert.ok(formatMod.formatMDocument('let x = if List{0}! then 1 else 2 in x', '    ', '\n').includes('List{0}! then'));
  assert.ok(formatMod.formatMDocument('let x = type table [] in x', '    ', '\n').includes('type table []'));
  assert.ok(formatMod.formatMDocument('let x = type nullable [A = number] in x', '    ', '\n').includes('type nullable [A = number]'));
  assert.ok(formatMod.formatMDocument('let x = {-5..-1} in x', '    ', '\n').includes('{-5..-1}'));
  const nestedIf = formatMod.formatMDocument('let x = if a then let b = 1 in if b = 1 then 2 else 3 else 4 in x', '    ', '\n');
  assert.ok(nestedIf.includes('if b = 1 then 2 else 3'), nestedIf);

  // insertStepIntoMFormulaDetailed preserves trailing comment after `in <Step>`
  const withTrailing = 'let\n    Source = 1\nin\n    Source // final note\n';
  const ins = previewMod.insertStepIntoMFormulaDetailed(withTrailing, 'Next', '__PREV__ + 1');
  assert.ok(ins && ins.formula.endsWith('Next // final note\n'), ins?.formula);
  // setSnapshot eagerly diagnoses unopened queries so Explorer and Problems show PQ401 immediately
  const eagerStore = new storeMod.PowerQueryStore();
  eagerStore.setSnapshot({
    ok: true,
    supported: true,
    host: 'excel',
    stamp: 1,
    workbooks: [{
      display: 'Demo.xlsm',
      projectId: 'p1',
      supported: true,
      fastCombine: false,
      groups: [],
      queries: [{
        name: 'StaticCatalog',
        formula: 'let Source = 1, UnusedNote = "hi" in Source',
        description: '',
        order: 0,
        isParameterQuery: false,
        connection: { loadTarget: 'connectionOnly', ranges: [], inModel: false, refreshWithRefreshAll: false, backgroundQuery: true },
      }],
    }],
  });
  // PowerQueryStore holds upstream engine diagnostics via setDiagnostics (no local fallback analyzer in setSnapshot)
  assert.deepEqual(eagerStore.allDiagnostics(), []);
  const multiLineFormula = 'let\r\n    Source = 1,\r\n    UnusedNote = "hi",\r\n    Bad = Table.SelectRow(Source, each true),\r\nin\r\n    Source';
  const unusedStart = multiLineFormula.indexOf('UnusedNote');
  const badStart = multiLineFormula.indexOf('Table.SelectRow');
  const trailingCommaStart = multiLineFormula.indexOf(',\r\nin');
  const adapted = providerMod.adaptUpstreamPqDiagnostics(
    multiLineFormula,
    [
      { code: 'pq-unused-step', severity: 'warning', message: 'Unused step UnusedNote', start: unusedStart, end: unusedStart + 'UnusedNote'.length },
      { code: 'pq-unknown-stdlib-member', severity: 'warning', message: "Unknown member 'Table.SelectRow'. Did you mean 'Table.SelectRows'?", start: badStart, end: badStart + 'Table.SelectRow'.length },
      { code: 'pq-trailing-comma', severity: 'error', message: "Trailing comma before 'in'", start: trailingCommaStart, end: trailingCommaStart + 1 },
    ],
    [{ queryName: 'StaticCatalog', cycle: ['StaticCatalog', 'Other', 'StaticCatalog'], message: 'Cycle detected' }],
    'StaticCatalog',
  );
  assert.equal(adapted.length, 4);
  assert.equal(adapted[0].code, 'pq-unused-step');
  assert.equal(adapted[0].severity, 'info');
  assert.equal(adapted[0].unnecessary, true);
  assert.ok(adapted[0].fixTitle?.includes('UnusedNote') && adapted[0].fixReplacement === '' && adapted[0].fixRange);
  assert.equal(adapted[1].code, 'pq-unknown-stdlib-member');
  assert.equal(adapted[1].fixReplacement, 'Table.SelectRows');
  assert.equal(adapted[2].code, 'pq-trailing-comma');
  assert.equal(adapted[2].fixReplacement, '');
  assert.equal(adapted[3].code, 'pq-cyclic-query');
  assert.equal(adapted[3].severity, 'error');
  assert.equal(adapted[3].endLine, 1);
  assert.equal(adapted[3].end, 3); // Clamped to line 1 ("let")
  assert.equal(adapted[3].endColumn, 4);
  eagerStore.setDiagnostics('Demo.xlsm', 'StaticCatalog', adapted);
  assert.equal(eagerStore.allDiagnostics().length, 4);

  // invalidatePreview evicts cached rows; clearDraft clears draft and stale draft diagnostics
  eagerStore.setDraft('Demo.xlsm', 'StaticCatalog', 'let Source = 1 in Source');
  eagerStore.setPreview('Demo.xlsm', 'StaticCatalog', null, 'let Source = 1 in Source', {
    ok: true, source: 'live', kind: 'table', elapsedMs: 1, draft: true, truncated: false,
    columns: [{ name: 'A', typeName: 'Int64.Type', kind: 'number', nullable: false }],
    rows: [[1]],
  });
  assert.ok(eagerStore.getPreview('Demo.xlsm', 'StaticCatalog', null));
  eagerStore.invalidatePreview('Demo.xlsm', 'StaticCatalog');
  assert.equal(eagerStore.getPreview('Demo.xlsm', 'StaticCatalog', null), undefined);
  eagerStore.clearDraft('Demo.xlsm', 'StaticCatalog');
  assert.equal(eagerStore.isDirty('Demo.xlsm', 'StaticCatalog'), false);
  assert.deepEqual(eagerStore.getDiagnostics('Demo.xlsm', 'StaticCatalog'), []);
});

test('VS Code PQ parity: 18 database connectors and PQ501-PQ509 semantic/perf diagnostics', () => {
  const cat = catalogMod.getMLibraryCatalog();
  for (const fn of [
    'Odbc.DataSource', 'Odbc.Query', 'OleDb.DataSource', 'OleDb.Query',
    'PostgreSQL.Database', 'MySQL.Database', 'Oracle.Database', 'Snowflake.Databases',
    'AnalysisServices.Database', 'AnalysisServices.Databases', 'GoogleBigQuery.Database',
    'AmazonRedshift.Database', 'Databricks.Catalogs', 'SapHana.Database',
    'DB2.Database', 'Teradata.Database', 'Sybase.Database', 'Informix.Database',
  ]) {
    assert.ok(cat.byName.has(fn), `Expected database connector '${fn}' in M catalog`);
  }

  const diag = (src) => diagMod.diagnoseMDocument(parserMod.parseMDocument(src));

  // PQ501: Empty let ... in (no duplicate alongside PQ112, and no false positive on `[let in = 1]`)
  const dEmptyLet = diag('let in 1');
  assert.ok(dEmptyLet.some((d) => (d.code === 'PQ501' || d.code === 'PQ112') && d.severity === 'error'));
  assert.equal(dEmptyLet.filter((d) => d.code === 'PQ501' || d.code === 'PQ112').length, 1);
  assert.ok(!diag('let R = [let in = 1] in R[let in]').some((d) => d.code === 'PQ501'));

  // PQ502: Cyclic let step + @ quick fix (no false positive when inner lambda/record shadows step name)
  const dSelf = diag('let Fact = (n) => if n <= 1 then 1 else n * Fact(n - 1) in Fact(5)');
  const selfDiag = dSelf.find((d) => d.code === 'PQ502' && d.severity === 'error');
  assert.ok(selfDiag, 'Expected PQ502 for unprefixed self-recursion');
  assert.equal(selfDiag.fixReplacement, '@Fact');
  const dSelfOk = diag('let Fact = (n) => if n <= 1 then 1 else n * @Fact(n - 1) in Fact(5)');
  assert.ok(!dSelfOk.some((d) => d.code === 'PQ502'), 'Explicit @Fact recursion must not flag PQ502');
  assert.ok(!diag('let x = (x) => x + 1 in x(5)').some((d) => d.code === 'PQ502'), 'Shadowed lambda param must not flag PQ502');
  assert.ok(!diag('let A = (B) => B + 1, B = A(5) in B').some((d) => d.code === 'PQ502'), 'Shadowed param B must not create cycle');
  assert.ok(!diag('let A = [A = 1, B = A + 1] in A').some((d) => d.code === 'PQ502'), 'Record field shadowing must not flag PQ502');
  const dMutual = diag('let A = B + 1, B = A + 1 in A');
  assert.ok(dMutual.some((d) => d.code === 'PQ502' && d.severity === 'error'));

  // PQ503: Duplicate record key
  const dDupRec = diag('[a = 1, b = 2, a = 3]');
  assert.ok(dDupRec.some((d) => d.code === 'PQ503' && d.severity === 'error'));

  // PQ504: Duplicate table column in #table and Table.RenameColumns (no false positive on compound exprs)
  const dDupTbl = diag('#table({"A", "B", "A"}, {{1, 2, 3}})');
  assert.ok(dDupTbl.some((d) => d.code === 'PQ504' && d.severity === 'error'));
  assert.ok(!diag('#table({"A" & "1", "A" & "2"}, {{1, 2}})').some((d) => d.code === 'PQ504'));
  const dDupRen = diag('let S = #table({"A", "B"}, {{1, 2}}), R = Table.RenameColumns(S, {{"A", "X"}, {"B", "X"}}) in R');
  assert.ok(dDupRen.some((d) => d.code === 'PQ504' && d.severity === 'error'));
  assert.ok(!diag('let S = #table({"A", "B"}, {{1, 2}}), R = Table.RenameColumns(S, {{"A", "X" & "1"}, {"B", "X" & "2"}}) in R').some((d) => d.code === 'PQ504'));

  // PQ505: Literal division by zero (including .0 / 0x0, skipping field selectors like [A/0])
  assert.ok(diag('let X = 10 / 0 in X').some((d) => d.code === 'PQ505' && d.severity === 'warning'));
  assert.ok(diag('let X = 10 / .0 in X').some((d) => d.code === 'PQ505' && d.severity === 'warning'));
  assert.ok(diag('let X = 10 / 0x0 in X').some((d) => d.code === 'PQ505' && d.severity === 'warning'));
  assert.ok(!diag('each [A/0] > 0').some((d) => d.code === 'PQ505'));

  // PQ506: Table.Buffer before folding op (allowing Table.Buffer(Table.Sort(...)) + Table.Distinct, no duplicates on nested let)
  const dBufEarly = diag('let S = Excel.CurrentWorkbook(), B = Table.Buffer(S), F = Table.SelectRows(B, each [Name] <> null) in F');
  assert.ok(dBufEarly.some((d) => d.code === 'PQ506' && d.severity === 'warning'));
  const dBufSortDistinct = diag('let S = Excel.CurrentWorkbook(), B = Table.Buffer(Table.Sort(S, {"Name"})), D = Table.Distinct(B) in D');
  assert.ok(!dBufSortDistinct.some((d) => d.code === 'PQ506'), 'Table.Buffer(Table.Sort(...)) + Table.Distinct idiom must not flag PQ506');
  const dBufNested = diag('let S = Excel.CurrentWorkbook(), Outer = let B = Table.Buffer(S), F = Table.SelectRows(B, each [Name] <> null) in F, Final = Table.Sort(Outer, {"Name"}) in Final');
  assert.equal(dBufNested.filter((d) => d.code === 'PQ506').length, 1);

  // PQ507: Table.RowCount / List.Count inside each (skipping idiomatic _, [Col], _[Items], Text.Split([Name], ","))
  const dCountEach = diag('let S = Excel.CurrentWorkbook(), A = Table.AddColumn(S, "N", each Table.RowCount(S)) in A');
  assert.ok(dCountEach.some((d) => d.code === 'PQ507' && d.severity === 'warning'));
  assert.ok(!diag('let S = Excel.CurrentWorkbook(), A = Table.AddColumn(S, "N", each List.Count([Items])) in A').some((d) => d.code === 'PQ507'));
  assert.ok(!diag('let S = Excel.CurrentWorkbook(), A = Table.AddColumn(S, "N", each List.Count(_[Items])) in A').some((d) => d.code === 'PQ507'));
  assert.ok(!diag('let S = Excel.CurrentWorkbook(), A = Table.AddColumn(S, "N", each List.Count(Text.Split([Name], ","))) in A').some((d) => d.code === 'PQ507'));

  // PQ508: Dynamic URL concatenation in Web.Contents
  const dWebDyn = diag('let id = "42", R = Web.Contents("https://api.example.com/items/" & id) in R');
  assert.ok(dWebDyn.some((d) => d.code === 'PQ508' && d.severity === 'warning'));

  // PQ509: Hardcoded local user path (both backslash and forward slash)
  assert.ok(diag('File.Contents("C:\\Users\\Alice\\Desktop\\data.csv")').some((d) => d.code === 'PQ509' && d.severity === 'info'));
  assert.ok(diag('File.Contents("C:/Users/Alice/Desktop/data.csv")').some((d) => d.code === 'PQ509' && d.severity === 'info'));
});

test('adaptUpstreamPqDiagnostics filters false-positive pq-unknown-stdlib-member against full catalog (#433)', () => {
  const { adaptUpstreamPqDiagnostics } = providerMod;
  const formula = 'let A = DateTime.AddZone(DateTime.LocalNow(), 0), B = DateTimeZone.FromText("2026-01-01T00:00:00Z"), C = DateTime.NotARealFunc(A), D = DateTime.addzone(A, 1) in D';
  const idxAddZone = formula.indexOf('DateTime.AddZone');
  const idxFromText = formula.indexOf('DateTimeZone.FromText');
  const idxUnknown = formula.indexOf('DateTime.NotARealFunc');
  const idxWrongCase = formula.indexOf('DateTime.addzone');

  const adapted = adaptUpstreamPqDiagnostics(formula, [
    {
      code: 'pq-unknown-stdlib-member',
      severity: 'warning',
      message: "'DateTime.AddZone' is not a known Excel Power Query member.",
      start: idxAddZone,
      end: idxAddZone + 'DateTime.AddZone'.length,
    },
    {
      code: 'pq-unknown-stdlib-member',
      severity: 'warning',
      message: "'DateTimeZone.FromText' is not a known Excel Power Query member.",
      start: idxFromText,
      end: idxFromText + 'DateTimeZone.FromText'.length,
    },
    {
      code: 'pq-unknown-stdlib-member',
      severity: 'warning',
      message: "'DateTime.NotARealFunc' is not a known Excel Power Query member.",
      start: idxUnknown,
      end: idxUnknown + 'DateTime.NotARealFunc'.length,
    },
    {
      code: 'pq-unknown-stdlib-member',
      severity: 'warning',
      message: "'DateTime.addzone' is not a known Excel Power Query member.",
      start: idxWrongCase,
      end: idxWrongCase + 'DateTime.addzone'.length,
    },
  ]);

  assert.equal(adapted.length, 2, 'Valid catalog members DateTime.AddZone and DateTimeZone.FromText must be filtered out');
  assert.ok(adapted.some((d) => d.message.includes('DateTime.NotARealFunc')), 'Unknown member must still be reported');
  const caseDiag = adapted.find((d) => d.message.includes('DateTime.addzone'));
  assert.ok(caseDiag, 'Case-mismatched member must still be reported');
  assert.equal(caseDiag.fixReplacement, 'DateTime.AddZone');
  assert.equal(caseDiag.fixTitle, "Replace with 'DateTime.AddZone'");
});

console.log(`powerquery: ${passed}/${passed} passed`);
