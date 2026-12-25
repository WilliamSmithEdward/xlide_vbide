import type { VbaModuleAnalysisDiagnostic } from '../../../../xlide_vscode/src/vbaModuleAnalysis';
import { codeActionsFor } from '../codeActions';
import { liveKey } from '../dispatcherHelpers.js';
import { applyFixEdits, errorCounts, isDryRunnable, refusalFor } from '../fixDryRun';
import type { CodeActionParams, CodeActionPayload, CodeActionResult } from '../protocol';
import { analysisFor } from './diagnostics.js';
import { dropDryRuns, requireInitialized, sourceFor, type DispatcherState } from './state.js';

/**
 * The longest module a fix is tried in, in characters: about five thousand lines.
 *
 * This process answers one request at a time, so a dry run is time completion and hover
 * wait. Measured on generated modules with the bundle (2026-12-03), first lightbulb on a
 * module and then the one after an edit elsewhere in it: 54 and 16 ms at 460 lines, 91 and
 * 39 ms at 1,800, 180 and 94 ms at 4,500. The same question asked again of unchanged text
 * is under a millisecond. Before the dry-run document was kept, 18,000 lines cost 1.5
 * seconds and 72,000 cost 21. Past this limit a fix is offered untried, as every fix was
 * before there was a dry run.
 */
export const DRY_RUN_LIMIT = 120_000;

/**
 * THE TESTS' WAY TO MAKE A FIX FAIL ITS DRY RUN. A module carrying this comment has it
 * replaced, in every copy a fix is tried on, by a statement with an unclosed parenthesis, so
 * every fix in it leaves an error the module does not have, and is withheld. The statement
 * is as long as the comment, so an offset after it means the same place in both texts, and
 * a test can stand the caret on the broken expression.
 *
 * The tests used the analyzer's own broken fixes for this until the analyzer stopped
 * writing them (v11.2.13, 2026-12-04), which is the outcome the dry run exists to wait for
 * and left nothing to try it against. What the tests hold is this engine's half - the
 * comparison, the memo, the caret, the generation, the trip to the lightbulb - and that
 * should not depend on a defect being available upstream. Only the tried copy is touched:
 * the fix that is offered, or withheld, is the analyzer's own.
 */
export const SPOIL_MARKER = "' xlide-test: spoil the dry run";
export const SPOIL = 'Debug.Print (1'.padEnd(SPOIL_MARKER.length);

export function codeAction(state: DispatcherState, params: CodeActionParams): CodeActionResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { actions: [] };
    }

    const analysed = analysisFor(state, params, source);
    if (!analysed) {
        return { actions: [] };
    }

    const declarePosition = params.declareVariablePosition === 'aboveUsage' ? 'aboveUsage' : 'top';
    const actions = codeActionsFor(
        source,
        analysed,
        { start: params.start, end: params.end },
        declarePosition,
    );
    return { actions: withDryRuns(state, params, source, actions) };
}

/**
 * Tries each fix on a copy of the text and marks the ones that would leave a new error
 * (fixDryRun.ts has the rule and the reason).
 *
 * UNDER ITS OWN DOCUMENT KEY. The analyzer keeps its incremental state and its last answer
 * per document, and a dry run through the module's own key would leave both describing
 * text nobody has: the next keystroke's analysis would start from the fixed copy. Errors
 * only, on both sides of the comparison, so the two are counted by the same pass.
 *
 * AND THAT DOCUMENT IS KEPT between requests, which is what makes this affordable. The
 * text as it stands is analysed first and each fixed copy after it, so the copy differs
 * from what the analyzer last saw by one fix, and the next request's text by a keystroke
 * or two: the analyzer re-derives the procedures that changed and reuses the rest. Thrown
 * away each time, every lightbulb on a line with a squiggle cost two whole passes.
 *
 * A dry run that cannot be made - no request to model it on, the analyzer threw - says
 * nothing, and the fix is offered as it always was. Withholding is for a fix seen to break
 * something, never for one that could not be checked.
 */
function withDryRuns(
    state: DispatcherState,
    params: CodeActionParams,
    source: string,
    actions: CodeActionPayload[],
): CodeActionPayload[] {
    if (!actions.some(isDryRunnable)) {
        return actions;
    }

    const key = liveKey(params.projectId, params.moduleName);
    const template = state.lastAnalysis.get(key)?.request;
    if (!template || source.length > DRY_RUN_LIMIT) {
        return actions;
    }

    const dryKey = `${template.docKey}\0dry-run`;
    const generation = state.projects.get(params.projectId)?.generation;
    let memo = state.dryRuns.get(key);
    if (
        !memo ||
        memo.source !== source ||
        memo.generation !== generation ||
        memo.dryKey !== dryKey ||
        memo.template !== template
    ) {
        if (memo && memo.dryKey !== dryKey) {
            dropDryRuns(state, key);
        }
        memo = { source, generation, template, before: null, verdicts: new Map(), dryKey };
        state.dryRuns.set(key, memo);
    }

    const errorsOf = (text: string): readonly VbaModuleAnalysisDiagnostic[] | null => {
        const response = state.analysis.handle({
            ...template,
            requestId: state.nextRequestId++,
            docKey: dryKey,
            source: text,
            errorsOnly: true,
            // NO CARET. The request this is modelled on is the live one, which names the
            // caret so a half-typed expression's complaints are held back while it is
            // typed. A fix is asked for with the caret on the very line it edits, so the
            // error the fix would leave was being held back too, and every dry run in the
            // live product passed (found by the live suite, never by the engine's).
            activeIncompleteExpressionOffset: undefined,
            // The project as it stands NOW. The request copied from was made when the
            // squiggle was drawn, and a generation the analyzer has moved past is answered
            // with a request for a seed rather than with findings.
            generation: state.projects.get(params.projectId)?.generation,
        });

        if (response?.kind !== 'result') {
            // Said once per text, where the host's log will carry it: a dry run that could
            // not be made offers the fix as before, and that must not be a silent state.
            process.stderr.write(
                `fix dry run: ${params.moduleName} could not be analysed ` +
                    `(${response?.kind ?? 'no answer'}${response?.kind === 'error' ? `: ${response.message}` : ''}); ` +
                    'its fixes are offered untried\n',
            );
            return null;
        }

        return response.diagnostics;
    };

    const spoiled = source.includes(SPOIL_MARKER);

    return actions.map((action) => {
        if (!isDryRunnable(action)) {
            return action;
        }

        const identity = JSON.stringify([action.title, action.edits]);
        let refused = memo.verdicts.get(identity);

        if (refused === undefined) {
            if (memo.before === null) {
                const standing = errorsOf(source);
                if (standing === null) {
                    return action;
                }

                memo.before = errorCounts(standing);
            }

            const fixed = applyFixEdits(source, action.edits);
            const after = errorsOf(spoiled ? fixed.replace(SPOIL_MARKER, SPOIL) : fixed);
            if (after === null) {
                // Transient analysis failure: offer the fix untried this turn, but do not
                // cache a permanent pass verdict for this source version.
                return action;
            }
            refused = refusalFor(action, memo.before, after);
            memo.verdicts.set(identity, refused);
        }

        return refused === null ? action : { ...action, isPreferred: false, refused };
    });
}
