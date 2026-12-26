// A quick fix is tried before it is offered (#187).
//
// The lightbulb already works this way for refactorings: each one's planner is run and thrown
// away, and what it would refuse is withheld with its reason. Quick fixes were offered on the
// analyzer's word alone, and an audit that compiled every fix in the VBE found four kinds that
// produced code the VBE refuses: a closing parenthesis after a line continuation, `End Sub`
// at the end of the module instead of the end of the procedure, an object assignment left
// without `Set`. So each fix with edits is applied to a copy of the text, the copy is analysed
// under the same rules that drew the squiggle, and a fix that would leave an error the module
// does not have now is not offered.
//
// WHAT THIS IS NOT. It is not a patch to the analyzer: the fixes and the findings are its own,
// and the defects are filed there. It is this product's rule that the bulb offers only what
// would go through, applied to the one kind of entry it did not yet cover. And it sees only
// what the analyzer sees: `Set If True Then c = New Collection` is a fix the VBE refuses and
// the analyzer accepts, so that one is still offered until the analyzer learns it.

import { normalizeDiagnosticCode } from '../../../xlide_vscode/src/analyzer';
import type { VbaModuleAnalysisDiagnostic } from '../../../xlide_vscode/src/vbaModuleAnalysis';
import { engineUiT } from './engineI18n';
import { applyOffsetEdits } from './refactorUtils';
import type { CodeActionPayload, TextEditPayload } from './protocol';

/** The fixes whose whole point is to surface errors that were there all along. */
const SURFACES_ERRORS = new Set(['option-explicit-missing', 'vbe-attribute-line']);

/**
 * New errors a fix is allowed to leave, by the finding it answers. The placeholder for a
 * missing argument is a name the developer is meant to replace, and under Option Explicit an
 * unreplaced name is undeclared; that is the fix working, said in the VBE's words.
 */
const EXPECTED_AFTER: Readonly<Record<string, readonly string[]>> = {
    'argument-count': ['undeclared-variable'],
    // Declaring a previously undeclared variable enables flow-sensitive unassigned-value checks
    // on that variable (such as `With x`, `x.Value = 1`, or `Cells(x, 1)` before assigning `x`).
    // Those diagnostics guide the next step rather than indicating a broken `Dim` insertion;
    // genuine syntax or type-mismatch errors still fail the dry run (#539).
    'undeclared-variable': [
        'object-variable-not-set',
        'variant-value-misuse',
        'host-argument-out-of-range',
    ],
};

/** The text a fix would leave. Edits are spans into `source`, applied in a single linear pass. */
export function applyFixEdits(source: string, edits: readonly TextEditPayload[]): string {
    return applyOffsetEdits(source, edits);
}

function isSuppressionAction(action: CodeActionPayload): boolean {
    if (action.title.startsWith('Suppress ')) {
        return true;
    }
    return (
        action.edits.length === 1 &&
        action.edits[0]!.start === action.edits[0]!.end &&
        /^[ \t]*'[ \t]*@xlide-analysis-disable-(?:next-line|file)\b/.test(action.edits[0]!.text)
    );
}

/** Whether a fix is one a dry run can say anything about: it edits text, is not a comment, and is not meant to surface errors. */
export function isDryRunnable(action: CodeActionPayload): boolean {
    // A suppression writes a comment, which cannot fail to compile, and there is one beside
    // every finding: trying each would double the work of every lightbulb for no answer. Fixes
    // that intentionally surface existing errors (like Option Explicit) also never fail a dry run.
    return (
        action.edits.length > 0 &&
        !isSuppressionAction(action) &&
        !(action.code !== undefined && SURFACES_ERRORS.has(action.code))
    );
}

/** How many error-level findings there are of each code. */
export function errorCounts(
    diagnostics: readonly VbaModuleAnalysisDiagnostic[],
): Map<string, number> {
    const counts = new Map<string, number>();
    for (const one of diagnostics) {
        const code = one.severity === 'error' ? normalizeDiagnosticCode(one.code) : undefined;
        if (code) {
            counts.set(code, (counts.get(code) ?? 0) + 1);
        }
    }

    return counts;
}

/**
 * Why a fix is withheld, or null when it may be offered: the first error the fixed text has
 * more of than the text it was offered on.
 *
 * Counted by code rather than matched by position, because a fix moves every line below it.
 * A fix may leave errors that were already there - the second of two mistakes is the next
 * finding's to fix - but it may not add one.
 */
export function refusalFor(
    action: CodeActionPayload,
    before: ReadonlyMap<string, number>,
    after: readonly VbaModuleAnalysisDiagnostic[],
): string | null {
    if (action.code !== undefined && SURFACES_ERRORS.has(action.code)) {
        return null;
    }

    const expected = action.code === undefined ? [] : (EXPECTED_AFTER[action.code] ?? []);
    const seen = new Map<string, number>();

    for (const one of after) {
        const code = one.severity === 'error' ? normalizeDiagnosticCode(one.code) : undefined;
        if (!code || expected.includes(code)) {
            continue;
        }

        const count = (seen.get(code) ?? 0) + 1;
        seen.set(code, count);

        if (count > (before.get(code) ?? 0)) {
            return engineUiT('ui.engine.fixDryRun.refused', {
                code,
                detail: firstSentence(one.message),
            });
        }
    }

    return null;
}

function firstSentence(message: string): string {
    const end = message.search(/[.:](\s|$)|[\u3002\uFF01\uFF1F\u0964\u06D4]/u);
    const sentence = end > 0 ? message.slice(0, end) : message;
    const codePoints = Array.from(sentence);
    return codePoints.length <= 140 ? sentence : `${codePoints.slice(0, 137).join('')}...`;
}
