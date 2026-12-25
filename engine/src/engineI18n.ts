// Engine-side locale catalog loading and message formatting for `workspace/setLocale`.
//
// Shared VBA and Power Query analyzer messages live in `locales/<lang>.json` and are
// injected via `AnalysisWorkerState` (`setMessages` -> `setAnalyzerMessages`). The small
// handful of user-facing quick-fix and refusal strings synthesized directly by this
// engine sidecar resolve from `locales/ui.<lang>.json` with canonical English fallbacks.

import { existsSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';

/**
 * Supported XLIDE language codes sorted A to Z by English language name:
 * Bengali, Egyptian Arabic, English, French, German, Hausa, Hebrew, Hindi,
 * Indonesian, Italian, Japanese, Korean, Mandarin Chinese (Simplified),
 * Mandarin Chinese (Traditional), Marathi, Nigerian Pidgin, Portuguese,
 * Russian, Spanish, Standard Arabic, Swahili, Telugu, Urdu, Vietnamese.
 */
export const ENGINE_LANGUAGE_CODES = [
    'bn',
    'arz',
    'en',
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
] as const;

export type EngineLanguageCode = (typeof ENGINE_LANGUAGE_CODES)[number];

/** Constant null-prototype lookup map so file stems used on disk are untainted literal constants. */
const SAFE_LOCALE_STEMS: Readonly<Record<string, EngineLanguageCode>> = (() => {
    const map = Object.create(null) as Record<string, EngineLanguageCode>;
    for (const code of ENGINE_LANGUAGE_CODES) {
        map[code] = code;
    }
    return Object.freeze(map);
})();

const PLACEHOLDER_RE = /\{([A-Za-z_][A-Za-z0-9_]*)\}/g;

const CANONICAL_ENGINE_UI_MESSAGES: Readonly<Record<string, string>> = Object.freeze(
    Object.assign(Object.create(null) as Record<string, string>, {
        'ui.commands.codeAction.addLibraryReference':
            'Add a reference to the {library} object library',
        'ui.engine.fixDryRun.refused':
            'Not offered: applying it would leave an error that is not there now ({code}: {detail})',
        'ui.engine.moduleNotHeld': 'This module is not one the engine holds.',
        'ui.engine.notWorkbookModule':
            "'{moduleName}' is not a module of this workbook. The engine was seeded with: {known}.",
        'ui.engine.nothingSeeded': '(nothing)',
        'ui.engine.liveAttribute.title': 'Exported Attribute line in live code pane',
        'ui.engine.liveAttribute.message':
            "VBE code panes cannot compile exported 'Attribute' lines. Remove this line (for supported class or member attributes, use '@PredeclaredId, '@DefaultMember, or '@Enumerator comments instead).",
        'ui.engine.liveAttribute.removeOne': 'Remove Attribute line',
        'ui.engine.liveAttribute.removeAll': 'Remove all {count} Attribute lines in module',
        'ui.engine.completion.lineLabel': 'Line label',
    }),
);

let activeEngineUiOverrides: Map<string, string> | null = null;
const diskCatalogCache = new Map<string, Readonly<Record<string, string>> | null>();

/** Normalizes any raw locale tag to one of the 24 supported XLIDE language codes, falling back to `en`. */
export function normalizeEngineLocale(raw: unknown): EngineLanguageCode {
    if (typeof raw !== 'string') {
        return 'en';
    }
    const cleaned = raw.trim().toLowerCase().replace(/_/g, '-');
    if (!cleaned) {
        return 'en';
    }
    if (Object.hasOwn(SAFE_LOCALE_STEMS, cleaned)) {
        return SAFE_LOCALE_STEMS[cleaned]!;
    }
    if (
        cleaned === 'zh-hans' ||
        cleaned.startsWith('zh-hans-') ||
        cleaned.startsWith('zh-cn') ||
        cleaned.startsWith('zh-sg')
    ) {
        return 'zh-cn';
    }
    if (
        cleaned === 'zh-hant' ||
        cleaned.startsWith('zh-hant-') ||
        cleaned.startsWith('zh-tw') ||
        cleaned.startsWith('zh-hk') ||
        cleaned.startsWith('zh-mo')
    ) {
        return 'zh-tw';
    }
    if (cleaned === 'ar-eg' || cleaned.startsWith('ar-eg-') || cleaned.startsWith('arz-')) {
        return 'arz';
    }
    if (cleaned === 'pt' || cleaned.startsWith('pt-')) {
        return 'pt-br';
    }
    if (cleaned === 'iw' || cleaned.startsWith('iw-')) {
        return 'he';
    }
    if (cleaned === 'in' || cleaned.startsWith('in-')) {
        return 'id';
    }
    const primary = cleaned.split('-')[0] ?? '';
    if (primary === 'zh') {
        return 'zh-cn';
    }
    if (Object.hasOwn(SAFE_LOCALE_STEMS, primary)) {
        return SAFE_LOCALE_STEMS[primary]!;
    }
    return 'en';
}

/** Sets or clears localized overrides for engine-synthesized quick-fix and refusal messages. */
export function setEngineUiMessages(catalog: Readonly<Record<string, string>> | null): void {
    if (!catalog) {
        activeEngineUiOverrides = null;
        return;
    }
    const map = new Map<string, string>();
    for (const [key, value] of Object.entries(catalog)) {
        if (typeof value === 'string' && value.length > 0) {
            map.set(key, value);
        }
    }
    activeEngineUiOverrides = map.size > 0 ? map : null;
}

/** Formats an engine-synthesized UI message with named `{placeholder}` interpolation and `en` fallback. */
export function engineUiT(
    key: string,
    params?: Readonly<Record<string, string | number | boolean | null | undefined>>,
): string {
    const template =
        activeEngineUiOverrides?.get(key) ??
        (Object.hasOwn(CANONICAL_ENGINE_UI_MESSAGES, key)
            ? CANONICAL_ENGINE_UI_MESSAGES[key]
            : undefined) ??
        key;
    if (!params) {
        return template;
    }
    return template.replace(PLACEHOLDER_RE, (whole, name: string) =>
        Object.hasOwn(params, name) && params[name] !== undefined && params[name] !== null
            ? String(params[name])
            : whole,
    );
}

function candidateLocaleDirectories(): string[] {
    const roots = new Set<string>();
    const seeds: string[] = [];
    if (typeof __dirname === 'string' && __dirname.length > 0) {
        seeds.push(__dirname);
    }
    if (typeof process.execPath === 'string' && process.execPath.length > 0) {
        seeds.push(dirname(process.execPath));
    }

    for (const seed of seeds) {
        let current = resolve(seed);
        for (let depth = 0; depth < 4; depth++) {
            roots.add(join(current, 'locales'));
            roots.add(join(current, 'ui', 'editor', 'dist', 'locales'));
            const parent = dirname(current);
            if (parent === current) {
                break;
            }
            current = parent;
        }
    }
    return [...roots];
}

/**
 * Loads `locales/<locale>.json` (`kind = 'analyzer'`) or `locales/ui.<locale>.json` (`kind = 'ui'`)
 * from the bundled installation or repository root, returning `null` for `en` or if absent.
 */
export function loadBundledLocaleCatalog(
    locale: EngineLanguageCode,
    kind: 'analyzer' | 'ui',
): Readonly<Record<string, string>> | null {
    if (locale === 'en' || !Object.hasOwn(SAFE_LOCALE_STEMS, locale)) {
        return null;
    }
    const safeStem = SAFE_LOCALE_STEMS[locale];
    if (!safeStem || safeStem === 'en') {
        return null;
    }
    const cacheKey = `${kind}:${safeStem}`;
    if (diskCatalogCache.has(cacheKey)) {
        return diskCatalogCache.get(cacheKey) ?? null;
    }

    const fileName = kind === 'ui' ? `ui.${safeStem}.json` : `${safeStem}.json`;
    for (const dir of candidateLocaleDirectories()) {
        const candidate = join(dir, fileName);
        if (!existsSync(candidate)) {
            continue;
        }
        try {
            const parsed = JSON.parse(readFileSync(candidate, 'utf8')) as unknown;
            if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
                const clean = Object.create(null) as Record<string, string>;
                for (const [key, value] of Object.entries(parsed as Record<string, unknown>)) {
                    if (typeof value === 'string' && value.length > 0) {
                        clean[key] = value;
                    }
                }
                diskCatalogCache.set(cacheKey, clean);
                return clean;
            }
        } catch {
            // Try next candidate directory if unreadable or malformed.
        }
    }

    diskCatalogCache.set(cacheKey, null);
    return null;
}
