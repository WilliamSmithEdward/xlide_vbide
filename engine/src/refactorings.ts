/*
 * The lightbulb's question, asked of the planners themselves: would this refactoring go through
 * here, as its entry would ask for it?
 *
 * Nothing is kept. Each planner runs exactly as choosing its entry would run it, and only the
 * refusal comes back - so the lightbulb and the refactoring cannot disagree about what applies,
 * because there is one implementation of "applies" and it is the refactoring's own. A lighter
 * check written for the bulb would drift from its planner the first time a refusal was added to
 * one and not the other.
 *
 * Cheap enough for every caret move. The analyzer memoises its parse on the text itself, and the
 * workbook's symbols are built only when a planner reaches for them: every edit invalidates them,
 * and building them for a 63,000-line module cost 170ms, which the first caret settle after each
 * keystroke paid even on a keyword (measured 2026-09-10). Inline and Make-a-parameter refuse a
 * keyword or any other non-local before they need symbols, so they are handed a way to build
 * them rather than the symbols themselves.
 */

import type { ProjectSymbols } from './navigation';
import type { ModulePayload, RefactoringVerdict } from './protocol';
import type {
    ReferencedLookupOrder,
    ReferencedProjectSurface,
} from '../../../xlide_vscode/src/analyzer/symbols/referencedProjects';
import { engineUiT } from './engineI18n';
import { hostModelOverrideWith } from './hostApp.js';
import { seededDesignOf } from './moduleContext';
import { encapsulateFieldFor } from './encapsulateField';
import { extractMethodFor } from './extractMethod';
import { extractVariableFor } from './extractVariable';
import { implementInterfaceFor } from './implementInterface';
import { inlineVariableFor } from './inlineVariable';
import { introduceParameterFor } from './introduceParameter';
import { moveToModuleOffered } from './moveToModule';

/** The workbook's symbols, or the way to build them when a planner first needs them. */
export type SymbolsWhenNeeded = ProjectSymbols | (() => ProjectSymbols);

/** The most one caret raises; more is a malformed request rather than a busy line. */
const MOST_CANDIDATES = 16;

/** Extra request context forwarded to planners that assemble a module context. */
export interface RefactoringContext {
    referencedHosts?: readonly string[];
    conditionalConstants?: string;
    referencedProjectSurfaces?: readonly ReferencedProjectSurface[];
    referencedLookupOrder?: ReferencedLookupOrder;
    referencedProjectsToken?: string;
    projectName?: string;
    moduleType?: string;
    documentType?: string;
}

/** Each candidate's verdict, at the candidate's own position in the request. */
export function refactoringVerdicts(
    symbols: SymbolsWhenNeeded,
    seeded: readonly ModulePayload[],
    projectId: string,
    moduleName: string,
    source: string,
    candidates: readonly unknown[],
    context?: RefactoringContext,
): RefactoringVerdict[] {
    // Built at most once for the whole request, however many planners reach for them.
    let built: ProjectSymbols | null = typeof symbols === 'function' ? null : symbols;
    const symbolsNow = (): ProjectSymbols => {
        built ??= (symbols as () => ProjectSymbols)();
        return built;
    };

    return candidates.slice(0, MOST_CANDIDATES).map((candidate) => {
        const kind = kindOf(candidate);
        try {
            return {
                kind,
                refused: refusalOf(
                    symbolsNow,
                    seeded,
                    projectId,
                    moduleName,
                    source,
                    candidate,
                    context,
                ),
            };
        } catch (error) {
            // A planner that throws here would throw when its entry was chosen, too, and an entry
            // that fails on arrival is exactly what this exists to withhold.
            const why = error instanceof Error ? error.message : String(error);
            return {
                kind,
                refused: engineUiT('ui.engine.refactor.checkFailed', {
                    kind: kind || 'refactoring',
                    why,
                }),
            };
        }
    });
}

/** Every candidate refused for one reason: a module the engine does not hold, for one. */
export function refusingEvery(candidates: readonly unknown[], why: string): RefactoringVerdict[] {
    return candidates
        .slice(0, MOST_CANDIDATES)
        .map((candidate) => ({ kind: kindOf(candidate), refused: why }));
}

function refusalOf(
    symbolsNow: () => ProjectSymbols,
    seeded: readonly ModulePayload[],
    projectId: string,
    moduleName: string,
    source: string,
    candidate: unknown,
    context?: RefactoringContext,
): string | null {
    const asked = (candidate ?? {}) as Record<string, unknown>;
    const kind = kindOf(candidate);
    const missing = engineUiT('ui.engine.refactor.candidateMissing', { kind });

    switch (kind) {
        case 'inlineVariable': {
            const offset = whole(asked.offset);
            return offset === null
                ? missing
                : (inlineVariableFor(symbolsNow, moduleName, source, offset).refused ?? null);
        }

        case 'introduceParameter': {
            const offset = whole(asked.offset);
            return offset === null
                ? missing
                : (introduceParameterFor(symbolsNow, moduleName, source, offset).refused ?? null);
        }

        case 'moveToModule': {
            const offset = whole(asked.offset);
            const effectiveModuleType =
                context?.moduleType ?? seededDesignOf(seeded, moduleName).type;
            return offset === null
                ? missing
                : moveToModuleOffered(symbolsNow, moduleName, source, offset, effectiveModuleType);
        }

        case 'extractVariable': {
            const startOffset = whole(asked.startOffset);
            const endOffset = whole(asked.endOffset);
            if (startOffset === null || endOffset === null) {
                return missing;
            }

            return (
                extractVariableFor(seeded, {
                    projectId,
                    moduleName,
                    source,
                    startOffset,
                    endOffset,
                    newName: unusedName(source, 'value'),
                    moduleType: context?.moduleType,
                    documentType: context?.documentType,
                    referencedHosts: context?.referencedHosts,
                    conditionalConstants: context?.conditionalConstants,
                    referencedProjectSurfaces: context?.referencedProjectSurfaces,
                    referencedLookupOrder: context?.referencedLookupOrder,
                    referencedProjectsToken: context?.referencedProjectsToken,
                } as Parameters<typeof extractVariableFor>[1]).refused ?? null
            );
        }

        case 'extractMethod': {
            const startLine = whole(asked.startLine);
            const endLine = whole(asked.endLine);
            if (startLine === null || endLine === null) {
                return missing;
            }

            return (
                extractMethodFor(
                    symbolsNow(),
                    moduleName,
                    source,
                    startLine,
                    endLine,
                    unusedName(source, 'Extracted'),
                ).refused ?? null
            );
        }

        case 'encapsulateField': {
            const fieldName = named(asked.fieldName);
            return fieldName === null
                ? missing
                : (encapsulateFieldFor(moduleName, source, fieldName, {
                      hostModel: hostModelOverrideWith(context?.referencedHosts),
                      projectName: context?.projectName,
                  }).refused ?? null);
        }

        case 'implementInterface': {
            const interfaceName = named(asked.interfaceName);
            return interfaceName === null
                ? missing
                : (implementInterfaceFor(
                      symbolsNow(),
                      moduleName,
                      source,
                      interfaceName,
                      hostModelOverrideWith(context?.referencedHosts),
                  ).refused ?? null);
        }

        default:
            return engineUiT('ui.engine.refactor.unknownKind', { kind });
    }
}

function kindOf(candidate: unknown): string {
    const kind = (candidate as { kind?: unknown } | null | undefined)?.kind;
    return typeof kind === 'string' ? kind : '';
}

function whole(value: unknown): number | null {
    return typeof value === 'number' && Number.isInteger(value) && value >= 0 ? value : null;
}

function named(value: unknown): string | null {
    return typeof value === 'string' && value.trim().length > 0 && value.length <= 255
        ? value.trim()
        : null;
}

/**
 * `stemN`, counting up past every one the module already says - the way the page's own dialogs
 * suggest a name - so a planner asked about a selection is never answering about a name.
 */
function unusedName(source: string, stem: string): string {
    const escapedStem = stem.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const taken = new Set<number>();
    const pattern = new RegExp(
        `(?<![\\p{L}\\p{M}\\p{N}_])${escapedStem}(\\d+)(?![\\p{L}\\p{M}\\p{N}_])`,
        'giu',
    );
    for (const match of source.matchAll(pattern)) {
        const number = Number(match[1]);
        if (Number.isSafeInteger(number) && number >= 1) {
            taken.add(number);
        }
    }

    for (let number = 1; number < 100_000; number += 1) {
        if (!taken.has(number)) {
            return `${stem}${number}`;
        }
    }

    return `${stem}${Date.now()}`;
}
