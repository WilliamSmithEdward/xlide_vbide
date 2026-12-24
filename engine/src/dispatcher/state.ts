import { AnalysisWorkerState } from '../../../../xlide_vscode/src/analysisWorkerLogic';
import type { VbaModuleAnalysisDiagnostic } from '../../../../xlide_vscode/src/vbaModuleAnalysis';
import type {
    ReferencedLookupOrder,
    ReferencedProjectSurface,
} from '../../../../xlide_vscode/src/analyzer/symbols/referencedProjects';
import {
    RpcError,
    STABLE_SOURCES_HELD,
    liveKey,
    type AnalyzeRequest,
    type HeldProject,
    type KeptIndex,
    type SeedFacts,
} from '../dispatcherHelpers.js';
import { hostModelOverrideWith } from '../hostApp.js';
import { seededSourceOf } from '../moduleContext';
import type { ProjectSymbols } from '../navigation';
import {
    ErrorCode,
    type DiagnosticsResult,
    type ModulePayload,
    type OutlineResult,
    type SemanticTokensResult,
} from '../protocol';
import { referencedProjectFacts, type ReferencedProjectFacts } from '../referencedProjects.js';

export interface SemanticMemoEntry {
    source: string;
    generation: number | undefined;
    referencedHosts: readonly string[] | undefined;
    conditionalConstants: string | undefined;
    refProjectsToken: string | undefined;
    moduleType: string | undefined;
    documentType: string | undefined;
    result: SemanticTokensResult;
}

export interface SymbolsMemoEntry {
    modules: readonly ModulePayload[];
    conditionalConstants: string | undefined;
    projectName: string | undefined;
    symbols: ProjectSymbols;
}

/**
 * The last analysis of each module, kept whole: the findings as the analyzer made them, and
 * the text they describe. Quick fixes are resolved from these rather than from anything the
 * surface sends back, because a finding carries fix data - the missing argument's name, the
 * unclosed block's expected closer - that never crosses to the surface at all.
 *
 * The request is kept too, so a fix asked for against text the diagnostics have not caught up
 * with can be answered by analysing that text under the same options the squiggles used.
 */
export interface LastAnalysisEntry {
    source: string;
    diagnostics: readonly VbaModuleAnalysisDiagnostic[];
    request: AnalyzeRequest;
    /**
     * What the last DIAGNOSTICS or quick-fix analysis was answered under: the cross-module
     * facts, referenced-project generation token, conditional constants, and request shape.
     */
    facts?: string;
    shape?: string;
    refProjectsToken?: string | null;
    conditionalConstants?: string | null;
    /**
     * The caret this answer was computed with, or null for none. Held apart from `shape`
     * because a request with no caret may reuse an answer computed with one, and not the
     * other way round. See the comparison in `diagnostics`.
     */
    caret?: number | null;
    mode?: DiagnosticsResult['mode'];
    /** The positioned reply, so a hit costs nothing rather than a walk of the module. */
    answer?: DiagnosticsResult;
}

/**
 * What each fix's dry run said, per module, for the text it was run on. A lightbulb asks
 * again on every caret move, and the answer for a fix cannot change while the text has not.
 */
export interface DryRunMemoEntry {
    source: string;
    generation: number | undefined;
    template: AnalyzeRequest;
    before: ReadonlyMap<string, number> | null;
    verdicts: Map<string, string | null>;
    /** The analyzer document the copies are analysed under, kept so it can be forgotten. */
    dryKey: string;
}

export interface DispatcherState {
    readonly analysis: AnalysisWorkerState;

    /** Per-project seeded state, including an O(1) lowercased-name lookup map for modules. */
    readonly projects: Map<string, HeldProject>;

    /** Per-instance project index and cross-module fingerprint caches so dispatchers stay isolated. */
    readonly crossModuleFacts: WeakMap<readonly ModulePayload[], SeedFacts | null>;
    readonly projectIndexes: Map<string, KeptIndex>;

    /**
     * The live text of modules being edited, by project and module, fed by didChange. One
     * string instance per keystroke, shared by every feature that asks about the module - which
     * is what lets the analyzer's identity-keyed token cache actually hit.
     */
    readonly liveSources: Map<string, string>;

    /**
     * ONE STRING INSTANCE PER MODULE, WHICH IS WORTH THIRTY TIMES THE SPEED OF A PASS.
     *
     * The analyzer memoises per source string and finds its entries with `===`. Inside a single
     * analysis that is free, because the caller keeps handing back the very string the entry was
     * stored under and V8 settles `===` on the pointer. Across two analyses it is not: a request
     * arrives over a pipe, `JSON.parse` builds a NEW string of the same 1.5 MB, and every lookup
     * has to compare the two character by character. `statementTokensCached` is asked "hundreds
     * of thousands of times" per pass by its own account, so the pass turns quadratic in module
     * size - measured on the 64,802-line fixture at 15.8 SECONDS against 0.9s for the very first
     * analysis, which is fast only because the cache was empty and stored the caller's own
     * instance (2026-08-21).
     *
     * That is what the owner has been feeling as the editor freezing for ten to fifteen seconds
     * after a keystroke in a large module, and as passes that give up before they publish.
     *
     * So text that arrives equal to text already held is answered with the instance already
     * held. One comparison of the whole module per request, in place of hundreds of thousands.
     * Strings are immutable, so the two are interchangeable in every way except the one that
     * matters here.
     *
     * WHAT THIS IS NOW WORTH, honestly: nothing measurable. It was the whole of the fix for a
     * day. Upstream took xlide_vscode#45 and released it in 4.1.3, and with those memos adopting
     * the caller's instance themselves, removing this changes the same measurements by 13ms in
     * 450 - noise (measured both ways, 2026-08-21). It stays because it is the caller's half of
     * that bargain and it costs the same nothing: the analyzer beside this one is UNPINNED and
     * can move back under us, the memos in this file compare source strings the same way, and
     * the next memo anyone adds on either side is covered without being thought about.
     *
     * What it holds is instances, not copies: a module nobody has edited is the same string the
     * seed already holds, so it costs a map entry. Only a module being edited accumulates
     * distinct versions, and only up to STABLE_SOURCES_HELD of them.
     */
    readonly stableSources: Map<string, string[]>;
    readonly closedProjects: Set<string>;
    readonly standaloneDocs: Set<string>;

    /**
     * The last outline answered per module, keyed by the exact text it described. The tree
     * re-asks after every push it notices, and between edits a module's source is the same
     * string, so parsing 26,000 lines again to repeat the same procedures is pure waste.
     */
    readonly outlineMemo: Map<string, { source: string; result: OutlineResult }>;

    /**
     * The last colouring answered per module, keyed by the exact text it described - the same
     * bargain the outline strikes, and for a stronger reason: the surface re-asks for the whole
     * module's tokens after every edit, and two passes over 26,000 lines per keystroke is the
     * kind of cost that shows up as the editor feeling slow rather than as anything visible.
     */
    readonly semanticMemo: Map<string, SemanticMemoEntry>;

    /**
     * The assembled symbols per project, and what they were assembled FROM.
     *
     * Retains the module descriptors directly so repeated hits compare `module.source` by pointer
     * identity instead of allocating concatenated strings for every module on every lookup.
     */
    readonly symbolsMemo: Map<string, SymbolsMemoEntry>;

    readonly lastAnalysis: Map<string, LastAnalysisEntry>;
    readonly dryRuns: Map<string, DryRunMemoEntry>;

    nextRequestId: number;
    initialized: boolean;
    locale: string;

    /**
     * True in the SECOND engine process the host runs (#219), which answers only the questions
     * a person is waiting on: completion, hover, the call tip, and the edits made as they type.
     *
     * Those read the seeded modules, the live text and the project's references, and nothing
     * the analysis worker holds. So this process is told every seed, close and edit the first
     * one is, and skips the one expensive part of a seed that none of its answers read: the
     * worker's own index of the project. On a project with a module at VBA's ceiling that is
     * 300 ms of every seed and hundreds of megabytes held for nothing.
     *
     * The host says so in `initialize` ({ lane: 'quick' }). Nothing else changes: a method this
     * process is never asked still answers, from an index that is empty.
     */
    quickLane: boolean;
}

export function createDispatcherState(): DispatcherState {
    return {
        analysis: new AnalysisWorkerState(),
        projects: new Map<string, HeldProject>(),
        crossModuleFacts: new WeakMap<readonly ModulePayload[], SeedFacts | null>(),
        projectIndexes: new Map<string, KeptIndex>(),
        liveSources: new Map<string, string>(),
        stableSources: new Map<string, string[]>(),
        closedProjects: new Set<string>(),
        standaloneDocs: new Set<string>(),
        outlineMemo: new Map<string, { source: string; result: OutlineResult }>(),
        semanticMemo: new Map<string, SemanticMemoEntry>(),
        symbolsMemo: new Map<string, SymbolsMemoEntry>(),
        lastAnalysis: new Map<string, LastAnalysisEntry>(),
        dryRuns: new Map<string, DryRunMemoEntry>(),
        nextRequestId: 1,
        initialized: false,
        locale: 'en',
        quickLane: false,
    };
}

export function requireInitialized(state: DispatcherState): void {
    if (!state.initialized) {
        throw new RpcError(ErrorCode.InvalidRequest, 'initialize has not been called.');
    }
}

export function requireParams<T>(params: unknown): T {
    if (params === null || typeof params !== 'object') {
        throw new RpcError(ErrorCode.InvalidParams, 'This method requires parameters.');
    }

    return params as T;
}

/** What an analysis of this project is told about the projects it references. */
export function referencedProjectsOf(
    state: DispatcherState,
    projectId: string | undefined,
): ReferencedProjectFacts | undefined {
    return projectId === undefined
        ? undefined
        : referencedProjectFacts(state.projects.get(projectId)?.referenceProjects, state.projects);
}

/**
 * The instance to hand the analyzer for this module: the one already held, when it matches.
 *
 * A FEW OF THEM, NOT ONE, because a developer alternates. Type a break, look at it, undo it,
 * break it again - the module's text swaps between two versions, and holding only the latest
 * meant the version coming BACK was always a fresh instance while the analyzer's memo still
 * held the older equal one. That is the same quadratic lookup, reached the other way round,
 * and it is exactly the sequence the owner reported ("setting function a, and then reverting
 * several times"): 3.2 SECONDS per analysis where a repeat of one text costs 0.4s.
 *
 * Three, matching the smallest of the analyzer's own memos plus room to spare. An entry
 * older than that has been evicted there anyway, so keeping it would buy the comparison
 * without the hit it is for. The whole-module comparison this costs stops at the first
 * differing character for texts that are actually different, which is what makes a ring
 * affordable at all: one real comparison per request rather than one per lookup.
 */
export function stableSource(state: DispatcherState, key: string, text: string): string {
    const held = state.stableSources.get(key) ?? [];

    for (let i = 0; i < held.length; i += 1) {
        if (held[i] === text) {
            // To the front: the next request is far likelier to be this text than the ones
            // behind it, and the front is where a comparison costs nothing to reach.
            const found = held[i];
            if (i > 0) {
                held.splice(i, 1);
                held.unshift(found);
            }
            return found;
        }
    }

    held.unshift(text);
    if (held.length > STABLE_SOURCES_HELD) {
        held.pop();
    }

    state.stableSources.set(key, held);
    return text;
}

/** The text a request is about: sent with it, held live from didChange, or the seeded copy. */
export function sourceFor(
    state: DispatcherState,
    params: {
        projectId: string;
        moduleName: string;
        source?: string;
    },
): string | undefined {
    const project = state.projects.get(params.projectId);
    const text =
        params.source ??
        state.liveSources.get(liveKey(params.projectId, params.moduleName)) ??
        seededSourceOf(project?.modulesByLowerName, params.moduleName);

    return text === undefined
        ? undefined
        : project !== undefined
          ? stableSource(state, liveKey(params.projectId, params.moduleName), text)
          : text;
}

/**
 * One live request, with the project's own facts attached.
 *
 * Every feature that assembles a module context - completion, hover, signature help,
 * canonical casing, extract variable, semantic tokens - needs the applications this project
 * references, because a workbook that references Word can name Word's types and a resolver
 * given Excel's model alone answers nothing for `wd.`. Built in ONE place so the next
 * project-wide fact is attached once rather than six times, which is exactly how diagnostics
 * came to know about the host while completion did not (the 2026-08-19 hunt).
 */
export function liveRequest<T extends { projectId: string }>(
    state: DispatcherState,
    params: T,
    source: string,
): T & {
    source: string;
    referencedHosts: readonly string[] | undefined;
    conditionalConstants: string | undefined;
    referencedProjectSurfaces: readonly ReferencedProjectSurface[] | undefined;
    referencedLookupOrder: ReferencedLookupOrder | undefined;
    referencedProjectsToken: string | undefined;
} {
    const project = state.projects.get(params.projectId);
    const referencedHosts = project?.referencedHosts;
    const refProjects = referencedProjectsOf(state, params.projectId);
    const refLibs = project?.referencedLibraries;
    const referencedProjectSurfaces = refProjects?.surfaces.length
        ? refProjects.surfaces
        : undefined;
    const referencedLookupOrder: ReferencedLookupOrder | undefined = referencedProjectSurfaces
        ? {
              libraries: refLibs?.names,
              hostName: hostModelOverrideWith(referencedHosts)?.hostName ?? 'Excel',
          }
        : undefined;
    return {
        ...params,
        source,
        referencedHosts,
        conditionalConstants: project?.conditionalConstants,
        referencedProjectSurfaces,
        referencedLookupOrder,
        referencedProjectsToken: refProjects?.token,
    };
}

/** Forgets a module's dry runs, and the analyzer document they were made under. */
export function dropDryRuns(state: DispatcherState, key: string): void {
    const memo = state.dryRuns.get(key);
    if (memo) {
        state.analysis.handle({ kind: 'forget', docKey: memo.dryKey });
        state.dryRuns.delete(key);
    }
}
