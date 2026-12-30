// Multi-language localization over the engine pipe (#438).
//
// Proves `workspace/setLocale` hot-reloads bundled `locales/<lang>.json` and `locales/ui.<lang>.json`
// catalogs across VBA diagnostics, rule listings, hover details (both full and quick lanes),
// Power Query M diagnostics, library-reference code actions, and dry-run quick-fix refusals
// without spoiling translated inline suppression edits.
//
//   node test/localization.mjs
//   node test/localization.mjs --exe

import assert from 'node:assert/strict';
import { reporter, startEngine } from './harness.mjs';

const { call, stop } = await startEngine('localization');
const quick = await startEngine('localization-quick');
const { check, done } = reporter();

const NON_ENGLISH_LOCALES = [
    'bn',
    'arz',
    'fr',
    'de',
    'ha',
    'he',
    'hi',
    'id',
    'it',
    'ja',
    'ko',
    'zh-cn',
    'zh-tw',
    'mr',
    'pcm',
    'pt-br',
    'ru',
    'es',
    'ar',
    'sw',
    'te',
    'ur',
    'vi',
];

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

const MISSING_LIB_MODULE = [
    'Option Explicit',
    '',
    'Public Sub AutomateWord()',
    '    Dim wd As Word.Application',
    '    Set wd = New Word.Application',
    '    wd.Visible = True',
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
    await quick.call('initialize', { lane: 'quick' });

    const seed = {
        projectId: 'L10n',
        generation: 1,
        references: [],
        modules: [
            { moduleName: 'Sample', source: SAMPLE_MODULE, type: 'standard' },
            { moduleName: 'Spoiled', source: SPOILED_MODULE, type: 'standard' },
            { moduleName: 'MissingLib', source: MISSING_LIB_MODULE, type: 'standard' },
        ],
    };

    await call('project/open', seed);
    await quick.call('project/open', seed);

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

    const missingLibParams = {
        documentKey: 'L10n/MissingLib',
        projectId: 'L10n',
        generation: 1,
        source: MISSING_LIB_MODULE,
        moduleName: 'MissingLib',
        moduleType: 'standard',
    };

    const localVarHoverOffset = SAMPLE_MODULE.indexOf('unusedCount = 42') + 2;

    const enDiag = await call('textDocument/diagnostics', sampleParams);
    const enRules = await call('analysis/rules', {});
    const enPq = await call('powerQuery/analyze', { formula: PQ_FORMULA });
    const enHover = await call('textDocument/hover', {
        ...sampleParams,
        offset: localVarHoverOffset,
    });
    const enQuickHover = await quick.call('textDocument/hover', {
        ...sampleParams,
        offset: localVarHoverOffset,
    });
    const enSpoiledActions = await call('textDocument/codeAction', {
        ...spoiledParams,
        start: 0,
        end: SPOILED_MODULE.length,
    });
    await call('textDocument/diagnostics', missingLibParams);
    const enMissingLibActions = await call('textDocument/codeAction', {
        ...missingLibParams,
        start: 0,
        end: MISSING_LIB_MODULE.length,
    });

    const enOptExplicit = enDiag.diagnostics.find((d) => d.code === 'option-explicit-missing');
    const enRuleOptExplicit = enRules.rules.find((r) => r.code === 'option-explicit-missing');
    const enPqDivZero = enPq.diagnostics.find((d) => d.code === 'pq-division-by-zero');
    const enWithheld = enSpoiledActions.actions.find((a) => typeof a.refused === 'string');
    const enAddRef = enMissingLibActions.actions.find((a) => a.command === 'addLibraryReference');
    const enExtractRefusal = await call('textDocument/extractMethod', {
        ...sampleParams,
        startLine: 2,
        endLine: 3,
        newName: 'Extracted',
    });
    const enRenameKeywordRefusal = await call('textDocument/rename', {
        ...sampleParams,
        offset: localVarHoverOffset,
        newName: 'Sub',
    });

    check(
        'baseline English diagnostics, rules, hover details, PQ findings, addReference, dry-run refusal, and refactoring refusals are present',
        () => {
            assert.ok(
                enOptExplicit,
                `expected option-explicit-missing in ${JSON.stringify(enDiag.diagnostics)}`,
            );
            assert.ok(enRuleOptExplicit, 'expected option-explicit-missing in analysis/rules');
            assert.ok(
                enHover?.hover?.details?.length > 0,
                `expected hover details on local variable, got ${JSON.stringify(enHover)}`,
            );
            assert.deepEqual(enQuickHover?.hover?.details, enHover.hover.details);
            assert.ok(enPqDivZero, 'expected pq-division-by-zero in Power Query');
            assert.ok(enWithheld, 'expected withheld action on spoiled module in English');
            assert.match(enWithheld.refused, /^Not offered:/);
            assert.ok(
                enAddRef,
                `expected addLibraryReference action in ${JSON.stringify(enMissingLibActions.actions)}`,
            );
            assert.match(enAddRef.title, /^Add a reference to the /);
            assert.match(
                enExtractRefusal.refused ?? '',
                /^This module does not declare Option Explicit/,
            );
            assert.equal(enRenameKeywordRefusal.refused, "'Sub' is a VBA keyword.");
        },
    );

    for (const code of NON_ENGLISH_LOCALES) {
        const switched = await call('workspace/setLocale', { locale: code });
        check(`bundled analyzer catalog loads all 2404 keys for ${code}`, () => {
            assert.equal(switched.locale, code);
            assert.equal(switched.loadedKeys, 2404);
        });
    }

    for (const [locale, scriptPattern] of [
        ['ja', /[\u3040-\u30FF\u4E00-\u9FFF]/],
        [
            'de',
            /\b(?:Modul|Fehl|Option|Variabl|Ausdruck|Nicht|Division|Durch|Lokal|Verweis|Bibliothek)\w*|[\u00C4\u00D6\u00DC\u00E4\u00F6\u00FC\u00DF]/i,
        ],
        ['ar', /[\u0600-\u06FF]/],
        ['hi', /[\u0900-\u097F]/],
    ]) {
        const switched = await call('workspace/setLocale', { locale });
        const quickSwitched = await quick.call('workspace/setLocale', { locale });
        check(`workspace/setLocale applies ${locale} on both full and quick lanes`, () => {
            assert.equal(switched.locale, locale);
            assert.equal(quickSwitched.locale, locale);
            assert.equal(switched.loadedKeys, 2404);
            assert.equal(quickSwitched.loadedKeys, 2404);
        });

        // Calling diagnostics on the exact same documentKey and generation without editing must not
        // return the stale memo from the previous locale.
        const locDiag = await call('textDocument/diagnostics', sampleParams);
        const locOptExplicit = locDiag.diagnostics.find(
            (d) => d.code === 'option-explicit-missing',
        );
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

        const hover = await call('textDocument/hover', {
            ...sampleParams,
            offset: localVarHoverOffset,
        });
        const quickHover = await quick.call('textDocument/hover', {
            ...sampleParams,
            offset: localVarHoverOffset,
        });
        check(
            `hover details are localized identically on full and quick lanes under ${locale}`,
            () => {
                assert.ok(hover?.hover?.details?.length > 0);
                assert.deepEqual(quickHover?.hover?.details, hover.hover.details);
                assert.notDeepEqual(hover.hover.details, enHover.hover.details);
                assert.match(hover.hover.details.join(' '), scriptPattern);
            },
        );

        const locPq = await call('powerQuery/analyze', { formula: PQ_FORMULA });
        const locPqDivZero = locPq.diagnostics.find((d) => d.code === 'pq-division-by-zero');
        check(`Power Query M diagnostic message is localized in ${locale}`, () => {
            assert.ok(locPqDivZero, `pq-division-by-zero missing in ${locale}`);
            assert.notEqual(locPqDivZero.message, enPqDivZero.message);
            assert.match(locPqDivZero.message, scriptPattern);
        });

        await call('textDocument/diagnostics', missingLibParams);
        const locMissingLibActions = await call('textDocument/codeAction', {
            ...missingLibParams,
            start: 0,
            end: MISSING_LIB_MODULE.length,
        });
        const locAddRef = locMissingLibActions.actions.find(
            (a) => a.command === 'addLibraryReference',
        );
        check(`addLibraryReference code action title is localized in ${locale}`, () => {
            assert.ok(locAddRef, `addLibraryReference missing in ${locale}`);
            assert.notEqual(locAddRef.title, enAddRef.title);
            assert.match(locAddRef.title, scriptPattern);
        });

        const locExtractRefusal = await call('textDocument/extractMethod', {
            ...sampleParams,
            startLine: 2,
            endLine: 3,
            newName: 'Extracted',
        });
        const locRenameKeywordRefusal = await call('textDocument/rename', {
            ...sampleParams,
            offset: localVarHoverOffset,
            newName: 'Sub',
        });
        check(`refactoring refusals (extractMethod & rename) are localized in ${locale}`, () => {
            assert.ok(locExtractRefusal.refused, `extractMethod refusal missing in ${locale}`);
            assert.notEqual(locExtractRefusal.refused, enExtractRefusal.refused);
            assert.match(locExtractRefusal.refused, scriptPattern);
            assert.ok(
                locExtractRefusal.refused.includes('Option Explicit'),
                `Option Explicit token dropped in ${locale}: ${locExtractRefusal.refused}`,
            );
            assert.ok(locRenameKeywordRefusal.refused, `rename refusal missing in ${locale}`);
            assert.notEqual(locRenameKeywordRefusal.refused, enRenameKeywordRefusal.refused);
            assert.match(locRenameKeywordRefusal.refused, scriptPattern);
            assert.ok(
                locRenameKeywordRefusal.refused.includes('VBA'),
                `VBA token dropped in ${locale}: ${locRenameKeywordRefusal.refused}`,
            );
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

    check(
        'dry-run refusal reason is localized and inline suppressions are never spoiled under Japanese',
        () => {
            const actions = jaSpoiledActions.actions ?? [];
            const withheld = actions.filter((a) => typeof a.refused === 'string');
            assert.ok(
                withheld.length >= 1,
                `expected withheld fix under ja, got ${JSON.stringify(actions)}`,
            );
            for (const action of withheld) {
                assert.equal(action.isPreferred, false);
                assert.doesNotMatch(action.refused, /^Not offered:/);
                assert.match(action.refused, /[\u3040-\u30FF\u4E00-\u9FFF]/);
            }

            const suppressions = actions.filter(
                (a) =>
                    Array.isArray(a.edits) &&
                    a.edits.some((e) =>
                        /@xlide-analysis-disable-(?:next-line|file)\b/.test(e.text),
                    ),
            );
            assert.ok(
                suppressions.length >= 1,
                `expected unspoiled inline suppression under ja, got ${JSON.stringify(actions)}`,
            );
            for (const sup of suppressions) {
                assert.equal(sup.refused, undefined);
                assert.match(sup.title, /[\u3040-\u30FF\u4E00-\u9FFF]/);
            }
        },
    );

    // Verify Japanese suppression quick fix includes the localized rule title alongside the rule code (#606).
    const unusedOffset = SAMPLE_MODULE.indexOf('unusedCount');
    const jaUnusedActions = await call('textDocument/codeAction', {
        ...sampleParams,
        start: unusedOffset,
        end: unusedOffset + 'unusedCount'.length,
    });
    check(
        'Japanese suppression quick fix includes localized rule title alongside variable-never-read (#606)',
        () => {
            const titles = (jaUnusedActions.actions ?? []).map((a) => a.title);
            assert.ok(
                titles.some((t) =>
                    t.includes('代入されたが一度も読み取られない変数 (variable-never-read)'),
                ),
                `expected localized rule title in ${JSON.stringify(titles)}`,
            );
        },
    );

    // Regional alias, Object.prototype keys, and unknown locale normalization.
    const aliasZh = await call('workspace/setLocale', { locale: 'zh-Hans-CN' });
    check('regional alias zh-Hans-CN normalizes to zh-cn', () => {
        assert.equal(aliasZh.locale, 'zh-cn');
        assert.equal(aliasZh.loadedKeys, 2404);
    });

    for (const protoKey of ['constructor', '__proto__', 'toString', 'tlh-KL']) {
        const fallback = await call('workspace/setLocale', { locale: protoKey });
        check(`unsupported or prototype locale '${protoKey}' falls back cleanly to English`, () => {
            assert.equal(fallback.locale, 'en');
            assert.equal(fallback.loadedKeys, 0);
        });
    }

    const restoredDiag = await call('textDocument/diagnostics', sampleParams);
    const restoredOptExplicit = restoredDiag.diagnostics.find(
        (d) => d.code === 'option-explicit-missing',
    );
    const restoredExtractRefusal = await call('textDocument/extractMethod', {
        ...sampleParams,
        startLine: 2,
        endLine: 3,
        newName: 'Extracted',
    });
    check('English fallback restores canonical diagnostic and refactoring messages', () => {
        assert.equal(restoredOptExplicit?.message, enOptExplicit.message);
        assert.equal(restoredExtractRefusal.refused, enExtractRefusal.refused);
    });
} finally {
    await stop();
    await quick.stop();
}

process.exit(done());
