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
  assert.ok(unusedDiags.some((d) => d.code === 'PQ401' && d.unnecessary === true));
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
  assert.ok(excelText.includes('powerquery?action=analyze'));
  assert.ok(excelText.includes('rewriteReferences=1'));
  assert.ok(excelText.includes('action=load'));

  const wordText = agentDialogMod.instructionsFor({ ...baseState, host: 'word' });
  assert.ok(!wordText.includes('powerquery?action=catalog'));
});

console.log(`powerquery: ${passed}/${passed} passed`);
