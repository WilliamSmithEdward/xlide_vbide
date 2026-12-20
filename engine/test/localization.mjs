// Multi-language localization over the engine pipe (#438).
//
// Proves `workspace/setLocale` hot-reloads bundled `locales/<lang>.json` and `locales/ui.<lang>.json`
// catalogs across VBA diagnostics, rule listings, hover details, Power Query M diagnostics, and
// dry-run quick-fix refusals without spoiling translated inline suppression edits.
//
//   node test/localization.mjs
//   node test/localization.mjs --exe

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('localization');
const { check, done } = reporter();

const SAMPLE_MODULE = [
    'Public Sub Demo()',
    '    Dim unusedCount As Long',
    '    unusedCount = 42',
    '    MsgBox "hello"',
    'End Sub',
    '',
].join('\r\n');

const SPOILED_MODULE = [
    'Option Explicit',
    '',
    'Private Sub Helper(ByVal a As Long, ByVal b As Long)',
    '    Debug.Print a + b',
    'End Sub',
    '',
    'Public Sub Main()',
    "    ' xlide-test: spoil the dry run",
    '    Call Helper 1, 2',
    'End Sub',
    '',
].join('\r\n');

const PQ_FORMULA = [
    'let',
    '    Source = #table({"Qty"}, {{1}}),',
    '    UnusedStep = 10 / 0',
    'in',
    '    Source',
].join('\n');

try {
    await call('initialize', {});

    await call('project/open', {
        projectId: 'L10n',
        generation: 1,
        modules: [
            { moduleName: 'Sample', source: SAMPLE_MODULE, type: 'standard' },
            { moduleName: 'Spoiled', source: SPOILED_MODULE, type: 'standard' },
        ],
    });

    const sampleParams = {
        documentKey: 'L10n/Sample',
        projectId: 'L10n',
        generation: 1,
        source: SAMPLE_MODULE,
        moduleName: 'Sample',
        moduleType: 'standard',
    };

    const spoiledParams = {
        documentKey: 'L10n/Spoiled',
        projectId: 'L10n',
        generation: 1,
        source: SPOILED_MODULE,
        moduleName: 'Spoiled',
        moduleType: 'standard',
    };

    const enDiag = await call('textDocument/diagnostics', sampleParams);
    const enRules = await call('analysis/rules', {});
    const enPq = await call('powerQuery/analyze', { formula: PQ_FORMULA });
    const enSpoiledActions = await call('textDocument/codeAction', {
        ...spoiledParams,
        start: 0,
        end: SPOILED_MODULE.length,
    });

    const enOptExplicit = enDiag.diagnostics.find((d) => d.code === 'option-explicit-missing');
    const enRuleOptExplicit = enRules.rules.find((r) => r.code === 'option-explicit-missing');
    const enPqDivZero = enPq.diagnostics.find((d) => d.code === 'pq-division-by-zero');
    const enWithheld = enSpoiledActions.actions.find((a) => typeof a.refused === 'string');

    check('baseline English diagnostics, rules, PQ findings, and dry-run refusal are present', () => {
        assert.ok(enOptExplicit, `expected option-explicit-missing in ${JSON.stringify(enDiag.diagnostics)}`);
        assert.ok(enRuleOptExplicit, 'expected option-explicit-missing in analysis/rules');
        assert.ok(enPqDivZero, 'expected pq-division-by-zero in Power Query');
        assert.ok(enWithheld, 'expected withheld action on spoiled module in English');
        assert.match(enWithheld.refused, /^Not offered:/);
    });

    for (const [locale, scriptPattern] of [
        ['ja', /[\u3040-\u30FF\u4E00-\u9FFF]/],
        ['de', /[A-Za-z\u00C0-\u017F]/],
        ['ar', /[\u0600-\u06FF]/],
        ['hi', /[\u0900-\u097F]/],
    ]) {
        const switched = await call('workspace/setLocale', { locale });
        check(`workspace/setLocale applies ${locale}`, () => {
            assert.equal(switched.locale, locale);
            assert.ok(switched.loadedKeys > 500, `expected >500 loadedKeys, got ${switched.loadedKeys}`);
        });

        // Calling diagnostics on the exact same documentKey and generation without editing must not
        // return the stale memo from the previous locale.
        const locDiag = await call('textDocument/diagnostics', sampleParams);
        const locOptExplicit = locDiag.diagnostics.find((d) => d.code === 'option-explicit-missing');
        check(`VBA diagnostic message is localized in ${locale}`, () => {
            assert.ok(locOptExplicit, `option-explicit-missing missing in ${locale}`);
            assert.notEqual(locOptExplicit.message, enOptExplicit.message);
            assert.match(locOptExplicit.message, scriptPattern);
        });

        const locRules = await call('analysis/rules', {});
        const locRuleOptExplicit = locRules.rules.find((r) => r.code === 'option-explicit-missing');
        check(`analysis/rules title getter is localized in ${locale}`, () => {
            assert.ok(locRuleOptExplicit, `option-explicit-missing rule missing in ${locale}`);
            assert.notEqual(locRuleOptExplicit.title, enRuleOptExplicit.title);
            assert.match(locRuleOptExplicit.title, scriptPattern);
        });

        const hoverOffset = SAMPLE_MODULE.indexOf('MsgBox');
        const hover = await call('textDocument/hover', {
            ...sampleParams,
            offset: hoverOffset + 2,
        });
        check(`hover output succeeds under ${locale}`, () => {
            assert.ok(hover && hover.hover && typeof hover.hover.signature === 'string' && hover.hover.signature.length > 0);
        });

        const locPq = await call('powerQuery/analyze', { formula: PQ_FORMULA });
        const locPqDivZero = locPq.diagnostics.find((d) => d.code === 'pq-division-by-zero');
        check(`Power Query M diagnostic message is localized in ${locale}`, () => {
            assert.ok(locPqDivZero, `pq-division-by-zero missing in ${locale}`);
            assert.notEqual(locPqDivZero.message, enPqDivZero.message);
            assert.match(locPqDivZero.message, scriptPattern);
        });
    }

    // Switch to Japanese and verify code actions on the dry-run spoiled module:
    // 1. The real fix is withheld with a localized Japanese `refused` reason (not English "Not offered:").
    // 2. Translated inline suppression quick fixes (@xlide-analysis-disable-*) are never dry-run spoiled.
    await call('workspace/setLocale', { locale: 'ja' });
    const jaSpoiledActions = await call('textDocument/codeAction', {
        ...spoiledParams,
        start: 0,
        end: SPOILED_MODULE.length,
    });

    check('dry-run refusal reason is localized and inline suppressions are never spoiled under Japanese', () => {
        const actions = jaSpoiledActions.actions ?? [];
        const withheld = actions.filter((a) => typeof a.refused === 'string');
        assert.ok(withheld.length >= 1, `expected withheld fix under ja, got ${JSON.stringify(actions)}`);
        for (const action of withheld) {
            assert.equal(action.isPreferred, false);
            assert.doesNotMatch(action.refused, /^Not offered:/);
            assert.match(action.refused, /[\u3040-\u30FF\u4E00-\u9FFF]/);
        }

        const suppressions = actions.filter((a) =>
            Array.isArray(a.edits)
            && a.edits.some((e) => /@xlide-analysis-disable-(?:next-line|file)\b/.test(e.text)),
        );
        assert.ok(
            suppressions.length >= 1,
            `expected unspoiled inline suppression under ja, got ${JSON.stringify(actions)}`,
        );
        for (const sup of suppressions) {
            assert.equal(sup.refused, undefined);
            assert.match(sup.title, /[\u3040-\u30FF\u4E00-\u9FFF]/);
        }
    });

    // Regional alias and unknown locale normalization.
    const aliasZh = await call('workspace/setLocale', { locale: 'zh-Hans-CN' });
    check('regional alias zh-Hans-CN normalizes to zh-cn', () => {
        assert.equal(aliasZh.locale, 'zh-cn');
        assert.ok(aliasZh.loadedKeys > 500);
    });

    const fallbackEn = await call('workspace/setLocale', { locale: 'tlh-KL' });
    const restoredDiag = await call('textDocument/diagnostics', sampleParams);
    const restoredOptExplicit = restoredDiag.diagnostics.find((d) => d.code === 'option-explicit-missing');
    check('unsupported locale falls back cleanly to English and restores canonical messages', () => {
        assert.equal(fallbackEn.locale, 'en');
        assert.equal(fallbackEn.loadedKeys, 0);
        assert.equal(restoredOptExplicit?.message, enOptExplicit.message);
    });
} finally {
    await stop();
}

done();
