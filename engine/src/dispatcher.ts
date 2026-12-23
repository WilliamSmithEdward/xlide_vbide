// Maps the wire protocol onto the analyzer.
//
// The analyzer already has a request handler built for exactly this shape: a pure, synchronous
// object that owns project state and answers analysis requests, written so everything crossing its
// boundary is plain data. It was built to sit behind a worker thread's message port. A pipe is the
// same contract with a different transport, so it is reused rather than reimplemented, which keeps
// one analysis path shared with the editor extension instead of two that can disagree.

import { hostApp, hostModelOverrideWith, setHostApp } from './hostApp.js';
import { analyzerKnowledge, objectModelKnowledge } from './knowledge.js';
import { analyzePowerQuery, formatPowerQuery } from './powerQuery.js';
import { syncPlan, type SyncPlanParams } from './sync.js';
import { AnalysisWorkerState } from '../../../xlide_vscode/src/analysisWorkerLogic';
import { hostTokenForLibid } from '../../../xlide_vscode/src/analyzer/host/hostLibraries';
import {
    DIAGNOSTIC_RULES,
    STRUCTURAL_DIAGNOSTIC_RULES,
    allowedDiagnosticSeverityOverridesForCode,
    parseProjectConditionalConstants,
} from '../../../xlide_vscode/src/analyzer';
import type { AnalysisWorkerRequest } from '../../../xlide_vscode/src/analysisWorkerProtocol';
import type { VbaModuleAnalysisDiagnostic } from '../../../xlide_vscode/src/vbaModuleAnalysis';
import {
    buildVbaProjectIndex,
    moduleKindFromType,
    projectAnalysisOptionsForModule,
    projectAnalysisOptionsLentBy,
    projectProcedureSignatures,
    setVbaProjectModule,
} from '../../../xlide_vscode/src/vbaProjectAnalysis';
import { analyzerInputFor, type AnalyzerModuleInput } from './analyzerInput.js';
import { LIVE_ATTRIBUTE_RULE, liveAttributeDiagnostics } from './liveAttributes.js';
import { factsDigest } from './factsDigest.js';
import { forgetAccessDesigns, moduleTypeWithDesign, withAccessDesigns } from './accessDesigns.js';
import { registerReferenceLibraries } from './referenceLibraries.js';
import { referencedProjectFacts, type ReferencedProjectFacts } from './referencedProjects.js';
import { codeActionsFor } from './codeActions';
import {
    engineUiT,
    loadBundledLocaleCatalog,
    normalizeEngineLocale,
    setEngineUiMessages,
} from './engineI18n';
import { applyFixEdits, errorCounts, isDryRunnable, refusalFor } from './fixDryRun';
import { completionsFor } from './completion';
import { codeObjectsFor } from './codeObjects';
import { forgetProjectWords, outlineResultFor, projectWordsFor } from './outline';
import { encapsulateFieldFor } from './encapsulateField';
import { extractVariableFor } from './extractVariable';
import { inlineVariableFor } from './inlineVariable';
import { introduceParameterFor } from './introduceParameter';
import { moveToModuleFor } from './moveToModule';
import { extractMethodFor } from './extractMethod';
import { implementInterfaceFor } from './implementInterface';
import { refactoringVerdicts, refusingEvery } from './refactorings';
import { searchModules } from './search';
import { hoverFor } from './hover';
import { canonicalCaseFor, loopSyncFor, smartEnterFor } from './onType';
import {
    assembleSymbols,
    definitionsFor,
    forgetReferencesFor,
    lineStarts,
    referencesFor,
    renameFor,
    renameModuleFor,
    toLineColumn,
    updateSymbols,
    type ProjectSymbols,
} from './navigation';
import {
    assembleContext,
    canonicalModuleName,
    forgetModuleContextProject,
    indexModulesByLowerName,
    sameImplicitMembers,
    seededDesignOf,
    seededDocumentTypeOf,
    seededMembersOf,
    seededSourceOf,
    type ImplicitMemberItem,
} from './moduleContext';
import type {
    ReferencedLookupOrder,
    ReferencedProjectSurface,
} from '../../../xlide_vscode/src/analyzer/symbols/referencedProjects';
import { semanticTokensFor } from './semantic';
import { signatureHelpFor } from './signature';
import {
    ErrorCode,
    type CanonicalCaseParams,
    type CanonicalCaseResult,
    type AnalysisRulePayload,
    type AnalysisRulesResult,
    type CodeActionParams,
    type CodeActionPayload,
    type CodeActionResult,
    type RefactoringsParams,
    type RefactoringsResult,
    type CompletionParams,
    type CompletionResult,
    type DiagnosticsParams,
    type DidChangeParams,
    type DiagnosticsResult,
    type HoverParams,
    type HoverResult,
    type JsonRpcError,
    type KnowledgeModelParams,
    type PowerQueryAnalyzeParams,
    type PowerQueryFormatParams,
    type LoopSyncParams,
    type LoopSyncResult,
    type ModulePayload,
    type ReferenceProjectPayload,
    type NavigationParams,
    type NavigationResult,
    type CodeObjectsParams,
    type CodeObjectsResult,
    type OutlineParams,
    type OutlineResult,
    type ProjectOpenParams,
    type RenameModuleParams,
    type EncapsulateFieldParams,
    type EncapsulateFieldResult,
    type ExtractVariableParams,
    type ExtractVariableResult,
    type InlineVariableParams,
    type InlineVariableResult,
    type IntroduceParameterParams,
    type IntroduceParameterResult,
    type MoveToModuleParams,
    type MoveToModuleResult,
    type ExtractMethodParams,
    type ExtractMethodResult,
    type ImplementInterfaceParams,
    type ImplementInterfaceResult,
    type RenameParams,
    type RenameResult,
    type SearchParams,
    type SearchResult,
    type SemanticTokensParams,
    type SemanticTokensResult,
    type SetLocaleParams,
    type SetLocaleResult,
    type SignatureHelpParams,
    type SignatureHelpResult,
    type LiveSourceParams,
    type LiveSourceResult,
    type SmartEnterParams,
    type SmartEnterResult,
} from './protocol';

/** How many recent versions of one module's text are held by instance. See stableSource. */
const STABLE_SOURCES_HELD = 3;

/**
 * Rule code to the presentation tag its metadata carries, built once.
 *
 * The analyzer marks its dead-code rules `unnecessary` so an editor can fade the range instead
 * of underlining it. Only the analyzer knows which rules those are, and it says so per rule; a
 * finding says only its code. Answering the question here, where both are in hand, keeps every
 * caller from having to fetch the catalog and join the two - and from getting it wrong quietly,
 * which is what a hardcoded list of four rule names in a UI would eventually do.
 */
const PRESENTATION_TAGS: ReadonlyMap<string, 'unnecessary'> = new Map(
    [...Object.values(DIAGNOSTIC_RULES), ...Object.values(STRUCTURAL_DIAGNOSTIC_RULES)].flatMap(
        (rule) => {
            const tag = (rule as { tag?: string }).tag;
            return tag === 'unnecessary' ? [[rule.code, tag] as const] : [];
        },
    ),
);

function presentationTagFor(code: string | undefined): 'unnecessary' | undefined {
    return code === undefined ? undefined : PRESENTATION_TAGS.get(code);
}

/**
 * The applications a project's references bring in, as host tokens, minus its own host.
 *
 * The add-in sends the GUIDs its references declare, because a GUID is a library's identity and
 * its name is only what it calls itself. The analyzer maps known Office GUIDs; for other
 * referenced libraries, the host sends a snapshot of the actual type library it loaded.
 */
function referencedHostsFor(
    host: string | undefined,
    guids: readonly string[] | undefined,
    custom: ReadonlyMap<string, string>,
): readonly string[] {
    if (guids === undefined || guids.length === 0) {
        return [];
    }

    // Keep the reference list's order. A custom typelib and a modelled Office library can share
    // a bare type name, and the earlier reference is the one VBA resolves.
    const seen = new Set([host]);
    const out: string[] = [];
    for (const guid of guids) {
        const token = hostTokenForLibid(guid) ?? custom.get(guid.toUpperCase());
        if (token && !seen.has(token)) {
            out.push(token);
            seen.add(token);
        }
    }
    return out;
}

function liveKey(projectId: string, moduleName: string): string {
    return `${projectId}\0${moduleName.toLowerCase()}`;
}

/**
 * Per seeded module array: what each module's analysis depends on from the REST of the project,
 * as a string that can be compared.
 *
 * This is the exact thing, not an approximation of it. Analysing a module takes the module's own
 * text plus `projectAnalysisOptionsForModule` for it - the project's types, its class members and
 * its procedure signatures as that module sees them. Those two inputs decide the findings, so two
 * requests that agree on both have the same answer and the second need not be computed.
 *
 * Keyed on the seeded array's identity, which is replaced whole on every reseed, so a project
 * that reseeds gets a fresh set and one that does not keeps its own. The index is built once a
 * seed, on the first request, because it is a project-wide build; each module's fingerprint is
 * made from it when that module is first asked about.
 */
/** What one seed's fingerprints are made from, and those made so far. */
interface SeedFacts {
    index: ReturnType<typeof buildVbaProjectIndex>;
    procedures: ReturnType<typeof projectProcedureSignatures>;
    byModule: Map<string, string>;
}

interface KeptIndex {
    inputs: readonly AnalyzerModuleInput[];
    constantsKey: string | undefined;
    index: ReturnType<typeof buildVbaProjectIndex>;
    /** The fingerprints made from this index as it stands, once a seed has asked for any. */
    facts?: SeedFacts;
    /** What each module lends the others, as `lendingDigest` gave it, by lowercased name. */
    lending: Map<string, string>;
}

/** Whether a module is told to the index exactly as it was: every field, the text included. */
function sameModuleInput(before: AnalyzerModuleInput, after: AnalyzerModuleInput): boolean {
    return (
        before.moduleName === after.moduleName &&
        before.source === after.source &&
        before.type === after.type &&
        before.moduleKind === after.moduleKind &&
        before.documentType === after.documentType &&
        before.designerClass === after.designerClass &&
        before.predeclaredId === after.predeclaredId &&
        sameImplicitMembers(
            before.implicitMembers as readonly ImplicitMemberItem[] | undefined,
            after.implicitMembers as readonly ImplicitMemberItem[] | undefined,
        )
    );
}

function sameUserMemIds(
    before: readonly { member: string; id: number }[] | undefined,
    after: readonly { member: string; id: number }[] | undefined,
): boolean {
    const a = before ?? [];
    const b = after ?? [];
    if (a.length !== b.length) {
        return false;
    }
    for (let i = 0; i < a.length; i++) {
        if (a[i]!.member !== b[i]!.member || a[i]!.id !== b[i]!.id) {
            return false;
        }
    }
    return true;
}

function sameModulePayload(before: ModulePayload, after: ModulePayload): boolean {
    return (
        before.moduleName === after.moduleName &&
        before.source === after.source &&
        before.type === after.type &&
        before.documentType === after.documentType &&
        before.designerClass === after.designerClass &&
        before.predeclaredId === after.predeclaredId &&
        sameImplicitMembers(before.implicitMembers, after.implicitMembers) &&
        sameUserMemIds(before.userMemIds, after.userMemIds)
    );
}

/**
 * What one module lends every other module's options, as a digest of the same kind the
 * fingerprints are; undefined where the analyzer cannot answer for it, which is never taken as
 * unchanged.
 */
function lendingDigest(
    input: AnalyzerModuleInput,
    conditionalCompilation:
        { projectConstants: ReturnType<typeof parseProjectConditionalConstants> } | undefined,
): string | undefined {
    try {
        const lent = projectAnalysisOptionsLentBy(
            input,
            conditionalCompilation ? { conditionalCompilation } : undefined,
        );
        return lent.projectContextFailure === undefined ? factsDigest(lent) : undefined;
    } catch {
        return undefined;
    }
}

/** The analyse request, narrowed: the only worker request this engine keeps hold of. */
type AnalyzeRequest = Extract<AnalysisWorkerRequest, { kind: 'analyze' }>;

interface HeldProject {
    readonly generation: number;
    readonly modules: readonly ModulePayload[];
    readonly modulesByLowerName: ReadonlyMap<string, ModulePayload>;
    readonly filePath?: string;
    readonly conditionalConstants?: string;
    readonly projectName?: string;
    readonly referencedHosts: readonly string[];
    readonly referencedLibraries?: {
        readonly names: readonly string[];
        readonly projectName: string | undefined;
    };
    readonly referenceProjects?: readonly ReferenceProjectPayload[];
}

function canonicalSeverityOverrides(
    overrides: Record<string, string> | undefined,
): [string, string][] | null {
    if (!overrides) {
        return null;
    }
    return Object.keys(overrides)
        .sort()
        .map((key) => [key, overrides[key]!]);
}

/** Thrown to answer a request with a JSON-RPC error rather than a result. */
export class RpcError extends Error {
    constructor(
        readonly code: number,
        message: string,
        readonly data?: unknown,
    ) {
        super(message);
        this.name = 'RpcError';
    }

    toJson(): JsonRpcError {
        return { code: this.code, message: this.message, data: this.data };
    }
}

export class Dispatcher {
    private readonly analysis = new AnalysisWorkerState();

    /** Per-project seeded state, including an O(1) lowercased-name lookup map for modules. */
    private readonly projects = new Map<string, HeldProject>();

    /** Per-instance project index and cross-module fingerprint caches so dispatchers stay isolated. */
    private readonly crossModuleFacts = new WeakMap<readonly ModulePayload[], SeedFacts | null>();
    private readonly projectIndexes = new Map<string, KeptIndex>();

    /** What an analysis of this project is told about the projects it references. */
    private referencedProjectsOf(
        projectId: string | undefined,
    ): ReferencedProjectFacts | undefined {
        return projectId === undefined
            ? undefined
            : referencedProjectFacts(
                  this.projects.get(projectId)?.referenceProjects,
                  this.projects,
              );
    }

    /**
     * The live text of modules being edited, by project and module, fed by didChange. One
     * string instance per keystroke, shared by every feature that asks about the module - which
     * is what lets the analyzer's identity-keyed token cache actually hit.
     */
    private readonly liveSources = new Map<string, string>();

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
    private readonly stableSources = new Map<string, string[]>();
    private readonly closedProjects = new Set<string>();
    private readonly standaloneDocs = new Set<string>();

    /**
     * The last outline answered per module, keyed by the exact text it described. The tree
     * re-asks after every push it notices, and between edits a module's source is the same
     * string, so parsing 26,000 lines again to repeat the same procedures is pure waste.
     */
    private readonly outlineMemo = new Map<string, { source: string; result: OutlineResult }>();

    /**
     * The last colouring answered per module, keyed by the exact text it described - the same
     * bargain the outline strikes, and for a stronger reason: the surface re-asks for the whole
     * module's tokens after every edit, and two passes over 26,000 lines per keystroke is the
     * kind of cost that shows up as the editor feeling slow rather than as anything visible.
     */
    private readonly semanticMemo = new Map<
        string,
        {
            source: string;
            generation: number | undefined;
            referencedHosts: readonly string[] | undefined;
            conditionalConstants: string | undefined;
            refProjectsToken: string | undefined;
            moduleType: string | undefined;
            documentType: string | undefined;
            result: SemanticTokensResult;
        }
    >();

    /**
     * The assembled symbols per project, and what they were assembled FROM.
     *
     * Retains the module descriptors directly so repeated hits compare `module.source` by pointer
     * identity instead of allocating concatenated strings for every module on every lookup.
     */
    private readonly symbolsMemo = new Map<
        string,
        {
            modules: readonly ModulePayload[];
            conditionalConstants: string | undefined;
            projectName: string | undefined;
            symbols: ProjectSymbols;
        }
    >();

    /**
     * The last analysis of each module, kept whole: the findings as the analyzer made them, and
     * the text they describe. Quick fixes are resolved from these rather than from anything the
     * surface sends back, because a finding carries fix data - the missing argument's name, the
     * unclosed block's expected closer - that never crosses to the surface at all.
     *
     * The request is kept too, so a fix asked for against text the diagnostics have not caught up
     * with can be answered by analysing that text under the same options the squiggles used.
     */
    private readonly lastAnalysis = new Map<
        string,
        {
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
    >();

    private nextRequestId = 1;
    private initialized = false;
    private locale = 'en';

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
    private quickLane = false;

    /** True once the add-in has asked to shut down, so the transport can close. */
    shuttingDown = false;

    handle(method: string, params: unknown): unknown {
        switch (method) {
            case 'initialize':
                this.initialized = true;
                this.quickLane =
                    (params as { lane?: unknown } | null | undefined)?.lane === 'quick';
                // `built` is stamped by the build (see engine/build.mjs): the engine names its
                // own build the way the shim and the page name theirs, so "is the running
                // engine the one just built" stops resting on file times alone - and every
                // packaged executable differs by at least these bytes, which matters on a
                // machine whose application-control policy caches its verdict per file hash.
                return { engine: 'xlide', protocol: 1, built: __ENGINE_BUILT__ };

            case 'shutdown':
                this.shuttingDown = true;
                return null;

            case 'project/open':
                return this.openProject(this.require<ProjectOpenParams>(params));

            case 'project/close':
                return this.closeProject(this.require<{ projectId: string }>(params));

            case 'textDocument/diagnostics': {
                const asked = this.require<DiagnosticsParams>(params);
                const answer = this.diagnostics(asked);
                // Whether a live copy stands behind the answer, for a request that named none:
                // the host resends the module's text when it does not (#105), because edits
                // only ever apply to a live copy and a module without one answers from its seed.
                return asked.projectId !== undefined && asked.source === undefined
                    ? {
                          ...answer,
                          liveHeld: this.liveSources.has(
                              liveKey(asked.projectId, asked.moduleName),
                          ),
                      }
                    : answer;
            }

            case 'textDocument/completion':
                return this.completion(this.require<CompletionParams>(params));

            case 'textDocument/hover':
                return this.hover(this.require<HoverParams>(params));

            case 'textDocument/signatureHelp':
                return this.signatureHelp(this.require<SignatureHelpParams>(params));

            case 'textDocument/smartEnter':
                return this.smartEnter(this.require<SmartEnterParams>(params));

            case 'textDocument/canonicalCase':
                return this.canonicalCase(this.require<CanonicalCaseParams>(params));

            case 'textDocument/loopSync':
                return this.loopSync(this.require<LoopSyncParams>(params));

            case 'analysis/rules':
                return this.analysisRules();

            case 'textDocument/codeAction':
                return this.codeAction(this.require<CodeActionParams>(params));

            case 'textDocument/semanticTokens':
                return this.semanticTokens(this.require<SemanticTokensParams>(params));

            case 'textDocument/definition':
                return this.definition(this.require<NavigationParams>(params));

            case 'textDocument/references':
                return this.references(this.require<NavigationParams>(params));

            case 'textDocument/rename':
                return this.rename(this.require<RenameParams>(params));

            case 'textDocument/extractMethod':
                return this.extractMethod(this.require<ExtractMethodParams>(params));

            case 'workspace/introduceParameter':
                return this.introduceParameter(this.require<IntroduceParameterParams>(params));

            case 'workspace/moveToModule':
                return this.moveToModule(this.require<MoveToModuleParams>(params));

            case 'textDocument/inlineVariable':
                return this.inlineVariable(this.require<InlineVariableParams>(params));

            case 'textDocument/extractVariable':
                return this.extractVariable(this.require<ExtractVariableParams>(params));

            case 'textDocument/encapsulateField':
                return this.encapsulateField(this.require<EncapsulateFieldParams>(params));

            case 'textDocument/implementInterface':
                return this.implementInterface(this.require<ImplementInterfaceParams>(params));

            case 'textDocument/refactorings':
                return this.refactorings(this.require<RefactoringsParams>(params));

            case 'workspace/renameModule':
                return this.renameModule(this.require<RenameModuleParams>(params));

            case 'textDocument/outline':
                return this.outline(this.require<OutlineParams>(params));

            case 'textDocument/codeObjects':
                return this.codeObjects(this.require<CodeObjectsParams>(params));

            case 'sync/plan':
                return this.syncPlan(this.require<SyncPlanParams>(params));

            case 'workspace/search':
                return this.search(this.require<SearchParams>(params));

            case 'textDocument/didChange':
                return this.didChange(this.require<DidChangeParams>(params));

            /*
             * WHAT THE ENGINE IS HOLDING for a module, which nothing could see until now.
             *
             * Every finding is computed against this copy, and it is maintained incrementally by
             * didChange rather than re-sent whole. So when a squiggle lands on the wrong line,
             * the question is always whether this copy matches the surface - and there was no
             * way to ask. A finding was seen one line out after a format on 2026-08-08, healed
             * before it could be diagnosed, and the one thing that would have settled it in a
             * single call did not exist.
             *
             * Answers the text and a line count; the caller compares against the surface's.
             */
            case 'debug/liveSource':
                return this.liveSource(this.require<LiveSourceParams>(params));

            // Product knowledge, not project state: both answer before initialize and before any
            // project opens, so a caller can learn the terrain without touching anything.
            case 'knowledge/objectModel':
                return objectModelKnowledge((params ?? {}) as KnowledgeModelParams);

            case 'knowledge/analyzer':
                return analyzerKnowledge();

            // Power Query M static analysis and formatting, served directly from upstream xlide_vscode.
            case 'powerQuery/analyze':
                return analyzePowerQuery((params ?? {}) as PowerQueryAnalyzeParams);

            case 'powerQuery/format':
                return formatPowerQuery(this.require<PowerQueryFormatParams>(params));

            case 'workspace/setLocale':
                return this.setLocale(this.require<SetLocaleParams>(params));

            default:
                throw new RpcError(ErrorCode.MethodNotFound, `Unknown method: ${method}`);
        }
    }

    private setLocale(params: SetLocaleParams): SetLocaleResult {
        const locale = normalizeEngineLocale(params.locale);
        const sanitizeCatalog = (
            raw: unknown,
            fieldName: string,
        ): Readonly<Record<string, string>> | null => {
            if (raw === null) {
                return null;
            }
            if (typeof raw !== 'object' || Array.isArray(raw)) {
                throw new RpcError(
                    ErrorCode.InvalidParams,
                    `${fieldName} must be an object or null`,
                );
            }
            const clean = Object.create(null) as Record<string, string>;
            for (const [key, value] of Object.entries(raw as Record<string, unknown>)) {
                if (typeof value === 'string' && value.length > 0) {
                    clean[key] = value;
                }
            }
            return clean;
        };

        const analyzerMessages =
            params.messages !== undefined
                ? sanitizeCatalog(params.messages, 'messages')
                : loadBundledLocaleCatalog(locale, 'analyzer');
        const uiMessages =
            params.uiMessages !== undefined
                ? sanitizeCatalog(params.uiMessages, 'uiMessages')
                : loadBundledLocaleCatalog(locale, 'ui');

        this.analysis.handle({ kind: 'setMessages', messages: analyzerMessages });
        setEngineUiMessages(uiMessages);
        this.locale = locale;
        this.lastAnalysis.clear();
        for (const key of [...this.dryRuns.keys()]) {
            this.dropDryRuns(key);
        }

        return {
            locale,
            loadedKeys: analyzerMessages ? Object.keys(analyzerMessages).length : 0,
        };
    }

    /** Every module in scope, live text over seeded, streamed to the matcher. */
    private search(params: SearchParams): SearchResult {
        this.requireInitialized();

        if (params.scope === 'project' && !params.projectId) {
            return { matches: [], truncated: false };
        }
        if (params.scope === 'module' && (!params.projectId || !params.module)) {
            return { matches: [], truncated: false };
        }

        const { projects, liveSources } = this;
        function* inScope(): Generator<{ projectId: string; module: string; source: string }> {
            for (const [projectId, project] of projects) {
                if (
                    params.scope !== 'all' &&
                    params.projectId &&
                    projectId.toLowerCase() !== params.projectId.toLowerCase()
                ) {
                    continue;
                }

                if (params.scope === 'module' && params.module) {
                    const matched = project.modulesByLowerName.get(params.module.toLowerCase());
                    if (matched) {
                        yield {
                            projectId,
                            module: matched.moduleName,
                            source:
                                liveSources.get(liveKey(projectId, matched.moduleName)) ??
                                matched.source,
                        };
                    }
                    continue;
                }

                for (const module of project.modules) {
                    yield {
                        projectId,
                        module: module.moduleName,
                        source:
                            liveSources.get(liveKey(projectId, module.moduleName)) ?? module.source,
                    };
                }
            }
        }

        return searchModules(inScope(), params);
    }
    private openProject(params: ProjectOpenParams): {
        modules: number;
        types: string[];
        procedures: string[];
    } {
        this.requireInitialized();

        // Which Office application the add-in is loaded into, before anything is asked about a
        // module: it decides whether a document module gets a host type at all.
        setHostApp(params.host);

        // Every module's text, settled onto the instance already held before anything downstream
        // sees it. A seed re-parses each module to rebuild the project index, and the parser's
        // memo is found the same way the token memo is - so a project whose text has not changed
        // was re-parsed in full on every pass. See stableSources.
        const settled = params.modules.map((module) => ({
            ...module,
            source: this.stableSource(liveKey(params.projectId, module.moduleName), module.source),
        }));

        // An Access form's module, told it is one. The VBE lists it as a document module and
        // says no more, so the design's class and members come from the database (#240).
        const modules =
            hostApp() === 'access' ? withAccessDesigns(settled, params.filePath) : settled;

        // Not on the quick lane, whose answers read none of it. See quickLane.
        if (!this.quickLane)
            this.analysis.handle({
                kind: 'seed',
                projectKey: params.projectId,
                generation: params.generation,
                // The worker resolves each host-supplied fact request -> seed -> parse the module's
                // own text, and that last fallback is DEAD for anything the VBE hands us: the text
                // is a code pane's, with no .frm designer and no Attribute lines. So the seed is
                // the only rung that ever answers, and it has to carry all of them.
                modules: modules.map(analyzerInputFor),
                // The project's own `#If` constants, so the arms it does not compile are dropped
                // from the symbols AND from the rules together (xlide_vscode#63). A project that
                // declares none sends nothing, which is what the worker's own default already is.
                ...(params.conditionalConstants
                    ? { conditionalConstants: params.conditionalConstants }
                    : {}),
            });

        // THE REFERENCED APPLICATIONS ARE KEPT, NOT SEEDED: the worker takes them per analysis,
        // not per project, so they are held here and attached to every request for this project
        // below. Mapped through the analyzer's own table - the GUIDs this repository sends are
        // identities, and which one is Word is upstream's fact to know.
        const customLibraries = registerReferenceLibraries(
            params.referenceLibraries,
            params.referenceGuids,
        );
        const previousProject = this.projects.get(params.projectId);
        const previousSeeded = previousProject?.modules ?? [];
        const previousConstants = previousProject?.conditionalConstants;
        const sameModuleShape =
            previousSeeded.length === modules.length &&
            previousSeeded.every((m, i) => m.moduleName === modules[i]!.moduleName) &&
            previousConstants === (params.conditionalConstants || undefined);

        const copiedModules = modules.map((module) => ({ ...module }));
        const modulesByLowerName = indexModulesByLowerName(copiedModules);
        this.projects.set(params.projectId, {
            generation: params.generation,
            modules: copiedModules,
            modulesByLowerName,
            ...(params.filePath ? { filePath: params.filePath } : {}),
            ...(params.conditionalConstants
                ? { conditionalConstants: params.conditionalConstants }
                : {}),
            ...(params.projectName ? { projectName: params.projectName } : {}),
            referencedHosts: referencedHostsFor(hostApp(), params.referenceGuids, customLibraries),
            ...(params.referenceNames
                ? {
                      referencedLibraries: {
                          names: params.referenceNames,
                          projectName: params.projectName,
                      },
                  }
                : {}),
            ...(params.referenceNames &&
            params.referenceProjects &&
            params.referenceProjects.length > 0
                ? {
                      referenceProjects: params.referenceProjects.map((one) => ({ ...one })),
                  }
                : {}),
        });

        // Drop whole-project caches when module shape or constants change (incremental updates
        // cannot reuse them anyway); keep them on same-shape reseeds so incremental index updates
        // and symbol updates stay hot.
        if (!sameModuleShape) {
            forgetReferencesFor(this.symbolsMemo.get(params.projectId)?.symbols);
            this.symbolsMemo.delete(params.projectId);
            this.projectIndexes.delete(params.projectId);
        }
        const projectPrefix = `${params.projectId}\0`;
        for (const key of this.semanticMemo.keys()) {
            if (key.startsWith(projectPrefix)) {
                this.semanticMemo.delete(key);
            }
        }

        /*
         * A MODULE THAT IS GONE TAKES ITS ANALYSIS WITH IT.
         *
         * Prune removed/renamed modules across every per-module cache (not just `lastAnalysis`,
         * which is always empty on the quick lane) and forget their incremental analyzer state.
         */
        this.closedProjects.delete(params.projectId);
        const prefix = `${params.projectId}\0`;
        const removedKeys = new Set<string>();
        const collectRemoved = (keys: Iterable<string>): void => {
            for (const key of keys) {
                if (key.startsWith(prefix) && !modulesByLowerName.has(key.slice(prefix.length))) {
                    removedKeys.add(key);
                }
            }
        };
        collectRemoved(this.lastAnalysis.keys());
        collectRemoved(this.dryRuns.keys());
        collectRemoved(this.semanticMemo.keys());
        collectRemoved(this.outlineMemo.keys());
        collectRemoved(this.liveSources.keys());
        collectRemoved(this.stableSources.keys());

        const forgottenDocs = new Set<string>();
        for (const prev of previousSeeded) {
            if (!modulesByLowerName.has(prev.moduleName.toLowerCase())) {
                removedKeys.add(liveKey(params.projectId, prev.moduleName));
                const docKey = `${params.projectId}/${prev.moduleName}`;
                if (!forgottenDocs.has(docKey)) {
                    forgottenDocs.add(docKey);
                    this.analysis.handle({ kind: 'forget', docKey });
                }
            }
        }

        for (const key of removedKeys) {
            const held = this.lastAnalysis.get(key);
            if (held && !forgottenDocs.has(held.request.docKey)) {
                forgottenDocs.add(held.request.docKey);
                this.analysis.handle({ kind: 'forget', docKey: held.request.docKey });
            }
            this.lastAnalysis.delete(key);
            this.dropDryRuns(key);
            this.semanticMemo.delete(key);
            this.outlineMemo.delete(key);
            this.liveSources.delete(key);
            this.stableSources.delete(key);
        }

        // The quick lane never returns project words to the host (EngineClient discards its reply
        // after confirming both lanes stayed in sync), so skip parsing every module for words here.
        if (this.quickLane) {
            return { modules: modules.length, types: [], procedures: [] };
        }

        // The project's own words, for the surface's tokenizer: names that are types and names
        // that are procedures. This is what lets `ROneCOne.Create(...)` read as a type and a
        // call while `values(index, 1)` stays a variable - the distinction the extension makes
        // with its semantic tokens.
        const facts = projectWordsFor(params.projectId, modules);
        return { modules: modules.length, types: facts.types, procedures: facts.procedures };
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
    private liveRequest<T extends { projectId: string }>(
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
        const project = this.projects.get(params.projectId);
        const referencedHosts = project?.referencedHosts;
        const refProjects = this.referencedProjectsOf(params.projectId);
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

    private closeProject(params: { projectId: string }): null {
        const closed = this.projects.get(params.projectId);
        this.projects.delete(params.projectId);

        const closedFilePath = closed?.filePath;
        if (closedFilePath) {
            const lowerClosed = closedFilePath.toLowerCase();
            let stillOpen = false;
            for (const other of this.projects.values()) {
                if (other.filePath?.toLowerCase() === lowerClosed) {
                    stillOpen = true;
                    break;
                }
            }
            if (!stillOpen) {
                forgetAccessDesigns(closedFilePath);
            }
        }

        // THE ANALYZER'S OWN PER-DOCUMENT STATE, which nothing else here releases.
        const forgottenDocs = new Set<string>();
        for (const module of closed?.modules ?? []) {
            const docKey = `${params.projectId}/${module.moduleName}`;
            if (!forgottenDocs.has(docKey)) {
                forgottenDocs.add(docKey);
                this.analysis.handle({ kind: 'forget', docKey });
            }
        }

        this.projectIndexes.delete(params.projectId);
        forgetModuleContextProject(params.projectId);
        forgetProjectInWorker(this.analysis, params.projectId);

        const prefix = `${params.projectId}\0`;
        for (const key of [...this.lastAnalysis.keys()]) {
            if (key.startsWith(prefix)) {
                const held = this.lastAnalysis.get(key);
                if (held && !forgottenDocs.has(held.request.docKey)) {
                    forgottenDocs.add(held.request.docKey);
                    this.analysis.handle({ kind: 'forget', docKey: held.request.docKey });
                }
                this.lastAnalysis.delete(key);
                this.dropDryRuns(key);
            }
        }

        for (const key of [...this.dryRuns.keys()]) {
            if (key.startsWith(prefix)) {
                this.dropDryRuns(key);
            }
        }

        for (const key of [...this.semanticMemo.keys()]) {
            if (key.startsWith(prefix)) {
                this.semanticMemo.delete(key);
            }
        }

        for (const key of [...this.outlineMemo.keys()]) {
            if (key.startsWith(prefix)) {
                this.outlineMemo.delete(key);
            }
        }

        for (const key of [...this.liveSources.keys()]) {
            if (key.startsWith(prefix)) {
                this.liveSources.delete(key);
            }
        }

        for (const key of [...this.stableSources.keys()]) {
            if (key.startsWith(prefix)) {
                this.stableSources.delete(key);
            }
        }

        forgetReferencesFor(this.symbolsMemo.get(params.projectId)?.symbols);
        this.symbolsMemo.delete(params.projectId);
        forgetProjectWords(params.projectId);
        this.closedProjects.delete(params.projectId);
        this.closedProjects.add(params.projectId);
        if (this.closedProjects.size > 64) {
            const oldest = this.closedProjects.values().next().value;
            if (oldest !== undefined) {
                this.closedProjects.delete(oldest);
            }
        }
        return null;
    }

    private completion(params: CompletionParams): CompletionResult {
        this.requireInitialized();

        // Not gated on generation: the live text of the module being typed in is what is asked
        // about, and the seeded copies of the others are current enough for the facts they lend.
        const source = this.sourceFor(params);
        if (source === undefined) {
            return { items: [] };
        }

        return {
            items: completionsFor(
                this.projects.get(params.projectId)?.modules ?? [],
                this.liveRequest(params, source),
            ),
        };
    }

    private hover(params: HoverParams): HoverResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { hover: null };
        }

        return {
            hover: hoverFor(
                this.projects.get(params.projectId)?.modules ?? [],
                this.liveRequest(params, source),
            ),
        };
    }

    private signatureHelp(params: SignatureHelpParams): SignatureHelpResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { signature: null };
        }

        return {
            signature: signatureHelpFor(
                this.projects.get(params.projectId)?.modules ?? [],
                this.liveRequest(params, source),
            ),
        };
    }

    private smartEnter(params: SmartEnterParams): SmartEnterResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { edits: [], caret: null };
        }

        return smartEnterFor({ ...params, source });
    }

    private canonicalCase(params: CanonicalCaseParams): CanonicalCaseResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { edits: [] };
        }

        return {
            edits: canonicalCaseFor(
                this.projects.get(params.projectId)?.modules ?? [],
                this.liveRequest(params, source),
            ),
        };
    }

    private loopSync(params: LoopSyncParams): LoopSyncResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { edits: [] };
        }

        return { edits: loopSyncFor({ ...params, source }) };
    }

    private rename(params: RenameParams): RenameResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { modules: [], refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const moduleName = canonicalModuleName(
            this.projects.get(params.projectId)?.modulesByLowerName,
            params.moduleName,
        );
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        return renameFor(symbols, moduleName, source, params.offset, params.newName);
    }

    private extractMethod(params: ExtractMethodParams): ExtractMethodResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const moduleName = canonicalModuleName(
            this.projects.get(params.projectId)?.modulesByLowerName,
            params.moduleName,
        );
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        return extractMethodFor(
            symbols,
            moduleName,
            source,
            params.startLine,
            params.endLine,
            params.newName,
        );
    }

    private introduceParameter(params: IntroduceParameterParams): IntroduceParameterResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { modules: [], refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const moduleName = canonicalModuleName(
            this.projects.get(params.projectId)?.modulesByLowerName,
            params.moduleName,
        );
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        return introduceParameterFor(symbols, moduleName, source, params.offset);
    }

    private moveToModule(params: MoveToModuleParams): MoveToModuleResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { modules: [], refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const byLower = this.projects.get(params.projectId)?.modulesByLowerName;
        const moduleName = canonicalModuleName(byLower, params.moduleName);
        const targetModule = canonicalModuleName(byLower, params.targetModule);
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        return moveToModuleFor(symbols, moduleName, source, params.offset, targetModule);
    }

    private inlineVariable(params: InlineVariableParams): InlineVariableResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const moduleName = canonicalModuleName(
            this.projects.get(params.projectId)?.modulesByLowerName,
            params.moduleName,
        );
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        return inlineVariableFor(symbols, moduleName, source, params.offset);
    }

    private extractVariable(params: ExtractVariableParams): ExtractVariableResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const project = this.projects.get(params.projectId);
        const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
        return extractVariableFor(
            project?.modules ?? [],
            this.liveRequest({ ...params, moduleName }, source),
        );
    }

    private encapsulateField(params: EncapsulateFieldParams): EncapsulateFieldResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const project = this.projects.get(params.projectId);
        const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
        const context = assembleContext(
            project?.modules ?? [],
            this.liveRequest({ ...params, moduleName }, source),
        );
        return encapsulateFieldFor(moduleName, source, params.fieldName, {
            projectClassMembers: context.projectClassMembers,
            hostModel: context.hostModel,
            projectName: project?.projectName,
        });
    }

    private implementInterface(params: ImplementInterfaceParams): ImplementInterfaceResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { refused: engineUiT('ui.engine.moduleNotHeld') };
        }

        const project = this.projects.get(params.projectId);
        const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        const hostModel = hostModelOverrideWith(project?.referencedHosts);
        return implementInterfaceFor(symbols, moduleName, source, params.interfaceName, hostModel);
    }

    /**
     * The lightbulb's question, answered by the planners themselves: which of the refactorings a
     * caret or a selection could mean would go through here. A module the engine does not hold
     * refuses every candidate in the words each refactoring uses alone.
     */
    private refactorings(params: RefactoringsParams): RefactoringsResult {
        this.requireInitialized();

        const candidates: readonly unknown[] = Array.isArray(params.candidates)
            ? params.candidates
            : [];
        const source = this.sourceFor(params);
        if (source === undefined) {
            return { verdicts: refusingEvery(candidates, engineUiT('ui.engine.moduleNotHeld')) };
        }

        const project = this.projects.get(params.projectId);
        const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
        const live = this.liveRequest(params, source);

        // A way to build the symbols, not the symbols: most carets are answered before a planner
        // needs them, and an edit makes building them the dearest part of the question.
        return {
            verdicts: refactoringVerdicts(
                () => this.symbolsFor(params.projectId, moduleName, source),
                project?.modules ?? [],
                params.projectId,
                moduleName,
                source,
                candidates,
                {
                    referencedHosts: live.referencedHosts,
                    conditionalConstants: live.conditionalConstants,
                    referencedProjectSurfaces: live.referencedProjectSurfaces,
                    referencedLookupOrder: live.referencedLookupOrder,
                    referencedProjectsToken: live.referencedProjectsToken,
                    projectName: project?.projectName,
                    moduleType: params.moduleType,
                    documentType: params.documentType,
                },
            ),
        };
    }

    private renameModule(params: RenameModuleParams): RenameResult {
        this.requireInitialized();

        // Anchored on the module's own current text, which is what symbolsFor wants; the answer
        // is about every OTHER module, so which one is passed here only decides whose live text
        // wins over its seeded copy.
        // Checked against what the project was SEEDED with, not against the assembly: the
        // assembly synthesises a module it has never heard of so that a module opened before the
        // first seed still answers, and that would let a rename of a module nobody has silently
        // succeed at renaming nothing.
        const project = this.projects.get(params.projectId);
        if (!project?.modulesByLowerName.has(params.moduleName.toLowerCase())) {
            // NAMES WHAT IT DOES HAVE. A refusal that only says "not a module of this workbook"
            // about a module the developer can see in the tree sends the reader to the object
            // model, which agrees with them, and the disagreement is here. Whether the seed is
            // stale or the project is the wrong one is the whole question, and both answers are
            // in this list.
            const known = (project?.modules ?? []).map((module) => module.moduleName).sort();
            return {
                modules: [],
                oldName: params.moduleName,
                refused: engineUiT('ui.engine.notWorkbookModule', {
                    moduleName: params.moduleName,
                    known: known.join(', ') || engineUiT('ui.engine.nothingSeeded'),
                }),
            };
        }

        const moduleName = canonicalModuleName(project.modulesByLowerName, params.moduleName);
        const source = this.sourceFor({ projectId: params.projectId, moduleName }) ?? '';
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        const answer = renameModuleFor(symbols, moduleName, params.newName);
        return {
            modules: answer.modules,
            oldName: moduleName,
            refused: answer.refused,
            module: answer.refused ? undefined : moduleName,
        };
    }

    private definition(params: NavigationParams): NavigationResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { locations: [] };
        }

        const moduleName = canonicalModuleName(
            this.projects.get(params.projectId)?.modulesByLowerName,
            params.moduleName,
        );
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        return { locations: definitionsFor(symbols, moduleName, source, params.offset) };
    }

    private references(params: NavigationParams): NavigationResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { locations: [] };
        }

        const moduleName = canonicalModuleName(
            this.projects.get(params.projectId)?.modulesByLowerName,
            params.moduleName,
        );
        const symbols = this.symbolsFor(params.projectId, moduleName, source);
        return {
            locations: referencesFor(
                symbols,
                moduleName,
                source,
                params.offset,
                params.includeDeclaration ?? true,
            ),
        };
    }

    /**
     * A workbook's symbols over its current text: live where the surface is typing, seeded
     * elsewhere, with the request's own module text winning over both.
     *
     * Cached on the exact strings it was built from, compared by identity. Indexing a whole
     * workbook is far too expensive to repeat per navigation, and the surface asks on every
     * Ctrl+click and every open of the references list; between edits the strings are the same
     * instances, so the comparison is a walk over a handful of pointers.
     */
    private symbolsFor(projectId: string, moduleName: string, source: string): ProjectSymbols {
        const project = this.projects.get(projectId);
        const seeded = project?.modules ?? [];
        const conditionalConstants = project?.conditionalConstants;
        const projectName = project?.projectName;
        const wanted = moduleName.toLowerCase();

        const modules: ModulePayload[] = seeded.map((module) => ({
            ...module,
            source:
                module.moduleName.toLowerCase() === wanted
                    ? source
                    : (this.liveSources.get(liveKey(projectId, module.moduleName)) ??
                      module.source),
        }));

        // A module the surface is asking about that the project was never seeded with: analysed
        // alone rather than not at all, which is what a module opened before the first seed is.
        if (!project?.modulesByLowerName.has(wanted)) {
            modules.push({ moduleName, type: 'standard', documentType: undefined, source });
        }

        const memo = this.symbolsMemo.get(projectId);
        if (
            memo &&
            memo.conditionalConstants === conditionalConstants &&
            memo.projectName === projectName &&
            memo.modules.length === modules.length &&
            memo.modules.every((held, index) => held.moduleName === modules[index]!.moduleName)
        ) {
            const changedIndices: number[] = [];
            for (let index = 0; index < modules.length; index++) {
                if (!sameModulePayload(memo.modules[index]!, modules[index]!)) {
                    changedIndices.push(index);
                }
            }
            if (changedIndices.length === 0) {
                return memo.symbols;
            }
            const updated = updateSymbols(memo.symbols, modules, changedIndices, projectName);
            if (updated !== null) {
                if (project !== undefined) {
                    this.symbolsMemo.set(projectId, {
                        modules,
                        conditionalConstants,
                        projectName,
                        symbols: updated,
                    });
                }
                return updated;
            }
        }

        const symbols = assembleSymbols(modules, conditionalConstants, projectName);
        if (project !== undefined) {
            this.symbolsMemo.set(projectId, {
                modules,
                conditionalConstants,
                projectName,
                symbols,
            });
        }
        return symbols;
    }

    private semanticTokens(params: SemanticTokensParams): SemanticTokensResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { tokens: [] };
        }

        const key = liveKey(params.projectId, params.moduleName);
        const project = this.projects.get(params.projectId);
        const seeded = project?.modules;
        const generation = project?.generation;
        const referencedHosts = project?.referencedHosts;
        const conditionalConstants = project?.conditionalConstants;
        const refProjectsToken = this.referencedProjectsOf(params.projectId)?.token;
        const memo = this.semanticMemo.get(key);
        if (
            memo &&
            memo.source === source &&
            memo.generation === generation &&
            memo.referencedHosts === referencedHosts &&
            memo.conditionalConstants === conditionalConstants &&
            memo.refProjectsToken === refProjectsToken &&
            memo.moduleType === params.moduleType &&
            memo.documentType === params.documentType
        ) {
            return memo.result;
        }

        const result: SemanticTokensResult = {
            tokens: semanticTokensFor(seeded ?? [], this.liveRequest(params, source)),
        };

        if (seeded !== undefined) {
            this.semanticMemo.set(key, {
                source,
                generation,
                referencedHosts,
                conditionalConstants,
                refProjectsToken,
                moduleType: params.moduleType,
                documentType: params.documentType,
                result,
            });
        }
        return result;
    }

    /**
     * The analyzer's rule catalog, with each rule's legal severity moves.
     *
     * Enumerated from the analyzer that is actually BUNDLED, not from a list written down here:
     * the modal and the api render exactly what this build can enforce, and a rule added
     * upstream appears the day the engine is rebuilt. The allowed list is upstream's own guard -
     * warning and information rules take 'off'; error rules take at most 'warning', and only
     * where the analyzer marks the downgrade safe.
     */
    private analysisRules(): AnalysisRulesResult {
        const catalog = [
            ...Object.values(DIAGNOSTIC_RULES),
            ...Object.values(STRUCTURAL_DIAGNOSTIC_RULES),
        ];

        const rules: AnalysisRulePayload[] = [
            ...catalog.map((rule) => ({
                code: rule.code,
                title: rule.title,
                category: rule.category,
                defaultSeverity: rule.defaultSeverity,
                allowed: [...allowedDiagnosticSeverityOverridesForCode(rule.code)],
                suppressionScopes: [
                    ...((rule as { suppressionScopes?: readonly string[] }).suppressionScopes ?? [
                        'line',
                    ]),
                ],
            })),
            LIVE_ATTRIBUTE_RULE,
        ].sort((a, b) => a.category.localeCompare(b.category) || a.code.localeCompare(b.code));

        return { rules };
    }

    private codeAction(params: CodeActionParams): CodeActionResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { actions: [] };
        }

        const analysed = this.analysisFor(params, source);
        if (!analysed) {
            return { actions: [] };
        }

        const actions = codeActionsFor(source, analysed, { start: params.start, end: params.end });
        return { actions: this.withDryRuns(params, source, actions) };
    }

    /**
     * What each fix's dry run said, per module, for the text it was run on. A lightbulb asks
     * again on every caret move, and the answer for a fix cannot change while the text has not.
     */
    private readonly dryRuns = new Map<
        string,
        {
            source: string;
            generation: number | undefined;
            template: AnalyzeRequest;
            before: ReadonlyMap<string, number> | null;
            verdicts: Map<string, string | null>;
            /** The analyzer document the copies are analysed under, kept so it can be forgotten. */
            dryKey: string;
        }
    >();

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
    private static readonly DryRunLimit = 120_000;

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
    static readonly SpoilMarker = "' xlide-test: spoil the dry run";
    static readonly Spoil = 'Debug.Print (1'.padEnd(Dispatcher.SpoilMarker.length);

    /** Forgets a module's dry runs, and the analyzer document they were made under. */
    private dropDryRuns(key: string): void {
        const memo = this.dryRuns.get(key);
        if (memo) {
            this.analysis.handle({ kind: 'forget', docKey: memo.dryKey });
            this.dryRuns.delete(key);
        }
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
    private withDryRuns(
        params: CodeActionParams,
        source: string,
        actions: CodeActionPayload[],
    ): CodeActionPayload[] {
        if (!actions.some(isDryRunnable)) {
            return actions;
        }

        const key = liveKey(params.projectId, params.moduleName);
        const template = this.lastAnalysis.get(key)?.request;
        if (!template || source.length > Dispatcher.DryRunLimit) {
            return actions;
        }

        const dryKey = `${template.docKey}\0dry-run`;
        const generation = this.projects.get(params.projectId)?.generation;
        let memo = this.dryRuns.get(key);
        if (
            !memo ||
            memo.source !== source ||
            memo.generation !== generation ||
            memo.dryKey !== dryKey ||
            memo.template !== template
        ) {
            if (memo && memo.dryKey !== dryKey) {
                this.dropDryRuns(key);
            }
            memo = { source, generation, template, before: null, verdicts: new Map(), dryKey };
            this.dryRuns.set(key, memo);
        }

        const errorsOf = (text: string): readonly VbaModuleAnalysisDiagnostic[] | null => {
            const response = this.analysis.handle({
                ...template,
                requestId: this.nextRequestId++,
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
                generation: this.projects.get(params.projectId)?.generation,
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

        const spoiled = source.includes(Dispatcher.SpoilMarker);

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
                const after = errorsOf(
                    spoiled ? fixed.replace(Dispatcher.SpoilMarker, Dispatcher.Spoil) : fixed,
                );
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

    private projectIndexFor(
        projectId: string,
        seeded: readonly ModulePayload[],
        conditionalConstants: string | undefined,
    ): {
        index: ReturnType<typeof buildVbaProjectIndex>;
        facts: SeedFacts | undefined;
        kept: KeptIndex;
    } {
        const inputs = seeded.map(analyzerInputFor);
        const conditionalCompilation = conditionalConstants
            ? { projectConstants: parseProjectConditionalConstants(conditionalConstants) }
            : undefined;
        const held = this.projectIndexes.get(projectId);
        if (
            held !== undefined &&
            held.constantsKey === conditionalConstants &&
            held.inputs.length === inputs.length &&
            held.inputs.every((input, at) => input.moduleName === inputs[at]!.moduleName)
        ) {
            this.projectIndexes.delete(projectId);
            const lending = new Map(held.lending);
            const changed = new Set<string>();
            let lendsAsBefore = true;
            inputs.forEach((input, at) => {
                if (sameModuleInput(held.inputs[at]!, input)) {
                    return;
                }
                const key = input.moduleName.toLowerCase();
                changed.add(key);
                const before =
                    lending.get(key) ?? lendingDigest(held.inputs[at]!, conditionalCompilation);
                setVbaProjectModule(held.index, input);
                const after = lendingDigest(input, conditionalCompilation);
                lendsAsBefore &&= before !== undefined && before === after;
                if (after === undefined) {
                    lending.delete(key);
                } else {
                    lending.set(key, after);
                }
            });
            const kept: KeptIndex = {
                inputs,
                constantsKey: conditionalConstants,
                index: held.index,
                lending,
            };
            this.projectIndexes.set(projectId, kept);
            let facts: SeedFacts | undefined;
            if (lendsAsBefore && held.facts !== undefined) {
                facts =
                    changed.size === 0
                        ? held.facts
                        : {
                              index: held.index,
                              procedures: projectProcedureSignatures(held.index),
                              byModule: new Map(
                                  [...held.facts.byModule].filter(([key]) => !changed.has(key)),
                              ),
                          };
            }
            return { index: held.index, facts, kept };
        }

        this.projectIndexes.delete(projectId);
        const kept: KeptIndex = {
            inputs,
            constantsKey: conditionalConstants,
            index: buildVbaProjectIndex(
                inputs,
                undefined,
                conditionalCompilation ? { conditionalCompilation } : undefined,
            ),
            lending: new Map(),
        };
        this.projectIndexes.set(projectId, kept);
        return { index: kept.index, facts: undefined, kept };
    }

    private crossModuleFingerprint(
        projectId: string,
        seeded: readonly ModulePayload[],
        moduleName: string,
    ): string | undefined {
        let held = this.crossModuleFacts.get(seeded);
        if (held === undefined) {
            try {
                const { index, facts, kept } = this.projectIndexFor(
                    projectId,
                    seeded,
                    this.projects.get(projectId)?.conditionalConstants,
                );
                held = facts ?? {
                    index,
                    procedures: projectProcedureSignatures(index),
                    byModule: new Map(),
                };
                kept.facts = held;
            } catch {
                held = null;
            }

            this.crossModuleFacts.set(seeded, held);
        }
        if (held === null) {
            return undefined;
        }

        const key = moduleName.toLowerCase();
        let digest = held.byModule.get(key);
        if (digest === undefined) {
            try {
                const options = projectAnalysisOptionsForModule(
                    held.index,
                    moduleName,
                    held.procedures,
                );
                if (options.projectContextFailure !== undefined) {
                    return undefined;
                }
                digest = factsDigest(options);
            } catch {
                return undefined;
            }
            held.byModule.set(key, digest);
        }
        return digest;
    }

    /**
     * The findings for a module's current text: the ones diagnostics last reported when they
     * describe this exact text and project state, a fresh pass when they do not.
     */
    private analysisFor(
        params: CodeActionParams,
        source: string,
    ): readonly VbaModuleAnalysisDiagnostic[] | null {
        const key = liveKey(params.projectId, params.moduleName);
        const memo = this.lastAnalysis.get(key);
        const project = this.projects.get(params.projectId);
        const seeded = project?.modules;
        const byLower = project?.modulesByLowerName;
        const generation = project?.generation;
        const moduleName = canonicalModuleName(byLower, params.moduleName);
        const design = seededDesignOf(byLower, params.moduleName);
        const moduleType = moduleTypeWithDesign(
            params.moduleType ?? memo?.request.moduleType,
            design.type,
        );
        const documentType =
            params.documentType ??
            memo?.request.documentType ??
            seededDocumentTypeOf(byLower, params.moduleName);
        const referencedHosts = project?.referencedHosts;
        const refLibs = project?.referencedLibraries;
        const refProjects = this.referencedProjectsOf(params.projectId);
        const refProjectsToken = refProjects?.token ?? null;
        const conditionalConstants = project?.conditionalConstants ?? null;
        const implicitMembers = seededMembersOf(byLower, params.moduleName);
        const effectiveProjectName = project?.projectName ?? refLibs?.projectName;
        const facts =
            seeded !== undefined
                ? this.crossModuleFingerprint(params.projectId, seeded, moduleName)
                : undefined;

        if (
            memo &&
            memo.source === source &&
            facts !== undefined &&
            memo.facts === facts &&
            memo.request.moduleType === moduleType &&
            memo.request.designerClass === design.designerClass &&
            memo.request.documentType === documentType &&
            sameStringList(memo.request.referencedHosts, referencedHosts) &&
            sameStringList(memo.request.referencedLibraries, refLibs?.names) &&
            memo.request.projectName === effectiveProjectName &&
            memo.refProjectsToken === refProjectsToken &&
            memo.conditionalConstants === conditionalConstants &&
            sameImplicitMembers(
                memo.request.implicitMembers as readonly ImplicitMemberItem[] | undefined,
                implicitMembers,
            )
        ) {
            return memo.diagnostics;
        }

        const request: AnalyzeRequest = {
            kind: 'analyze',
            requestId: this.nextRequestId++,
            docKey: memo?.request.docKey ?? `${params.projectId}/${moduleName}`,
            projectKey: params.projectId,
            generation,
            source,
            moduleName,
            moduleType,
            moduleKind: moduleKindFromType(moduleType),
            designerClass: design.designerClass,
            documentType,
            host: hostApp(),
            referencedHosts,
            referencedLibraries: refLibs?.names,
            projectName: effectiveProjectName,
            referencedProjects: refProjects?.names,
            referencedProjectSurfaces: refProjects?.surfaces,
            implicitMembers,
            severityOverrides: memo?.request.severityOverrides,
        };

        const response = this.analysis.handle(request);
        if (response?.kind !== 'result') {
            return null;
        }

        const prev = this.lastAnalysis.get(key);
        if (prev && prev.request.docKey !== request.docKey) {
            this.analysis.handle({ kind: 'forget', docKey: prev.request.docKey });
        }
        const mergedDiagnostics = [...liveAttributeDiagnostics(source), ...response.diagnostics];
        this.lastAnalysis.set(key, {
            source,
            diagnostics: mergedDiagnostics,
            request,
            facts,
            refProjectsToken,
            conditionalConstants,
        });
        return mergedDiagnostics;
    }

    /**
     * What an import or export would do, decided by the companion editor's own planner.
     *
     * Async, unlike everything else here, because the plan reads the FOLDER: their code compares
     * each module against the file beside it and works out which files are stale. The modules
     * arrive with the request rather than being read from a workbook, because this project is open
     * in Excel and the file on disk is stale by definition.
     */
    private syncPlan(params: SyncPlanParams): Promise<unknown> {
        return syncPlan(params);
    }

    /** The objects a module can handle events of, for the code window's lists (#101). */
    private codeObjects(params: CodeObjectsParams): CodeObjectsResult {
        this.requireInitialized();

        const source = this.sourceFor(params);
        if (source === undefined) {
            return { objects: [] };
        }

        return {
            objects: codeObjectsFor(
                this.projects.get(params.projectId)?.modules ?? [],
                this.liveRequest(params, source),
            ),
        };
    }

    private outline(params: OutlineParams): OutlineResult {
        this.requireInitialized();

        // Live source when there is one, the seeded copy otherwise.
        const source = this.sourceFor(params);
        const key = liveKey(params.projectId, params.moduleName);
        if (source !== undefined) {
            const memo = this.outlineMemo.get(key);
            if (memo && memo.source === source) {
                return memo.result;
            }
        }

        const project = this.projects.get(params.projectId);
        const result: OutlineResult = outlineResultFor(project?.modules ?? [], {
            ...params,
            source,
        });

        if (source !== undefined && project !== undefined) {
            this.outlineMemo.set(key, { source, result });
        }

        return result;
    }

    private liveSource(params: LiveSourceParams): LiveSourceResult {
        this.requireInitialized();

        // Through liveKey, not a hand-rolled join: the live map is keyed on a NUL and a lowercased
        // module name, and asking it with a slash and the caller's casing answered "the engine is
        // holding nothing" about a module it was holding.
        const held = this.liveSources.get(liveKey(params.projectId, params.moduleName));
        return {
            held: held !== undefined,
            lines: held === undefined ? 0 : held.split(/\r?\n/).length,
            source: params.includeText === true ? (held ?? null) : null,
        };
    }

    private didChange(params: DidChangeParams): null {
        if (this.closedProjects.has(params.projectId)) {
            return null;
        }
        const key = liveKey(params.projectId, params.moduleName);

        if (params.source !== undefined) {
            this.liveSources.set(key, this.stableSource(key, params.source));
            return null;
        }

        // ONLY ONTO A LIVE COPY. Edits are offsets into the text the surface holds, and the seeded
        // copy is the workbook as the last pass read it: behind the surface by every edit not yet
        // written, and by whatever the VBE respaced. Applying them there produced text neither
        // side ever held - characters dropped, others shifted - which every answer then described
        // and a rename wrote back into the module (#105). With no live copy the edits are dropped
        // and the module answers from its seed, stale but true, until the host sends the text;
        // the diagnostics answer says so (liveHeld), and the host does.
        const current = this.liveSources.get(key);
        if (current === undefined || !params.edits) {
            return null;
        }

        // ONE PASS, ONE JOIN, for the reason the shim's own splice was rewritten (Core's
        // TextEdits.Apply): a keystroke carries one edit and a module-scope Replace All carries
        // every match in a SINGLE change, up to the page's cap of ten thousand. Rebuilding the
        // whole string per edit made that quadratic on the one thread this process has, so a
        // replace across a large module stalled diagnostics, completions and hover for as long as
        // it took - and the page only stops sending full text, and therefore only relies on this
        // path at all, once a module is over 64,000 characters.
        //
        // The edits are strictly descending and non-overlapping, which the per-edit loop already
        // depended on to be correct. Walked in that order, collecting the pieces back to front.
        const pieces: string[] = [];
        let read = current.length;

        for (const edit of params.edits) {
            if (
                edit.start < 0 ||
                edit.end < edit.start ||
                edit.end > current.length ||
                edit.end > read
            ) {
                // A range that does not fit the text held here means the stream desynchronised;
                // holding a mangled copy would answer wrongly forever. Falling back to the
                // seeded copy answers staler but true, until the next full push.
                //
                // Out of ORDER counts as desynchronised too, and did before: the old loop applied
                // such a set against text that had already shifted underneath it, so what it
                // stored was neither the old text nor the new one. Dropping the live copy is what
                // it did for every other malformed set and is the honest answer for this one.
                this.liveSources.delete(key);
                return null;
            }

            pieces.push(current.slice(edit.end, read));
            pieces.push(edit.text);
            read = edit.start;
        }

        pieces.push(current.slice(0, read));
        pieces.reverse();

        // The length the surface holds after these edits, when the host sends it. Edits that
        // fit the ranges can still have been computed against another text; a length that
        // disagrees is the cheap proof, and a copy that cannot be trusted is not kept.
        const updated = pieces.join('');
        if (params.length !== undefined && updated.length !== params.length) {
            process.stderr.write(
                `didChange: ${params.moduleName} would hold ${updated.length} character(s) where the surface holds ${params.length}; dropping the live copy\n`,
            );
            this.liveSources.delete(key);
            return null;
        }

        this.liveSources.set(key, this.stableSource(key, updated));
        return null;
    }

    /** The text a request is about: sent with it, held live from didChange, or the seeded copy. */
    private sourceFor(params: {
        projectId: string;
        moduleName: string;
        source?: string;
    }): string | undefined {
        const project = this.projects.get(params.projectId);
        const text =
            params.source ??
            this.liveSources.get(liveKey(params.projectId, params.moduleName)) ??
            seededSourceOf(project?.modulesByLowerName, params.moduleName);

        return text === undefined
            ? undefined
            : project !== undefined
              ? this.stableSource(liveKey(params.projectId, params.moduleName), text)
              : text;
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
    private stableSource(key: string, text: string): string {
        const held = this.stableSources.get(key) ?? [];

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

        this.stableSources.set(key, held);
        return text;
    }

    private diagnostics(params: DiagnosticsParams): DiagnosticsResult {
        this.requireInitialized();

        const source =
            params.projectId !== undefined
                ? this.sourceFor({
                      projectId: params.projectId,
                      moduleName: params.moduleName,
                      source: params.source,
                  })
                : params.source;
        if (source === undefined) {
            return { diagnostics: [] };
        }

        /*
         * THE SAME TEXT UNDER THE SAME PROJECT HAS THE SAME FINDINGS.
         *
         * A full pass asks about every module of a project, and a pass is provoked by a write-back
         * to one of them. The other modules are byte-identical to the last pass and, unless the
         * written module changed a DECLARATION, so is everything they depend on. Re-deriving their
         * findings produces the list already on screen, at full price: on the perf fixture that was
         * 446ms of an 476ms pass, and the pipe is serialised, so it was also 446ms that every
         * completion and hover queued behind (2026-08-08).
         *
         * The comparison is exact rather than a heuristic about what "looks like" a declaration
         * change. `facts` IS the analyzer's cross-module input, and `shape` is every other thing
         * about the request that can move an answer - the caret offset among them, because it
         * suppresses the transient complaints of a half-typed expression and a cached answer from
         * a different caret would put them back.
         */
        const key =
            params.projectId !== undefined
                ? liveKey(params.projectId, params.moduleName)
                : undefined;

        // No seed, no reuse. Not `?? []`: an empty array is a fresh object every call, so it
        // would key a fresh WeakMap entry and build an empty index per request, to answer
        // "unknown" every time anyway.
        const project =
            params.projectId !== undefined ? this.projects.get(params.projectId) : undefined;
        const seeded = project?.modules;
        const byLower = project?.modulesByLowerName;
        const effectiveModuleName =
            params.projectId === undefined
                ? params.moduleName
                : canonicalModuleName(byLower, params.moduleName);

        const facts =
            seeded !== undefined
                ? this.crossModuleFingerprint(params.projectId!, seeded, effectiveModuleName)
                : undefined;
        const refProjects = this.referencedProjectsOf(params.projectId);
        const refProjectsToken = refProjects?.token ?? null;
        const conditionalConstants = project?.conditionalConstants ?? null;

        // The caret is NOT part of the shape. It gets its own comparison below, because the two
        // callers use it differently and one of them can accept the other's answer.
        // What the seed made of the module where the request cannot say: the code behind an
        // Access design, which the host calls a document on every request (#240).
        const design: { type?: string; designerClass?: string } =
            params.projectId === undefined ? {} : seededDesignOf(byLower, params.moduleName);

        const effectiveImplicitMembers =
            params.implicitMembers ??
            (params.projectId === undefined
                ? undefined
                : seededMembersOf(byLower, params.moduleName));
        const effectiveDocumentType =
            params.documentType ??
            (params.projectId === undefined
                ? undefined
                : seededDocumentTypeOf(byLower, params.moduleName));

        const shape = JSON.stringify([
            moduleTypeWithDesign(params.moduleType, design.type) ?? null,
            design.designerClass ?? null,
            effectiveDocumentType ?? null,
            canonicalSeverityOverrides(params.severityOverrides),
            // THE PROJECT'S REFERENCED APPLICATIONS, for the same reason the overrides are here:
            // they decide findings and they are not in the text. Tick Word in the References
            // dialog and `Dim wd As Word.Application` stops being an error - but the module is
            // byte-identical, its cross-module facts are identical, and without this the answer
            // served is the one computed before the reference existed. Measured against a live
            // Excel session on 2026-09-21: the project re-seeded with the new library and the
            // error stayed on screen, because nothing past the seed had noticed.
            project?.referencedHosts ?? null,
            // And the libraries' names, for the same reason: adding ADO to the references clears
            // `Dim c As ADODB.Connection` without one byte of the module changing.
            project?.referencedLibraries ?? null,
            project?.projectName ?? null,
            // And the projects it references, by each one's generation: a Public procedure added
            // to the library clears `Variable not defined` here without this module changing.
            refProjectsToken,
            // Project conditional compilation constants (`#If` flags), effective implicit
            // members, and active locale also decide diagnostics without moving module text.
            conditionalConstants,
            effectiveImplicitMembers ?? null,
            this.locale,
        ]);

        const caret = params.activeIncompleteExpressionOffset ?? null;

        if (
            key !== undefined &&
            facts !== undefined &&
            (params.generation === undefined || params.generation === project?.generation)
        ) {
            const memo = this.lastAnalysis.get(key);

            /*
             * ONE ANALYSIS PER DOCUMENT VERSION, WHICH IS THE WHOLE POINT.
             *
             * Two callers ask about the same module. The LIVE path asks on a pause in typing and
             * sends the caret, which holds back the transient complaints of a half-typed
             * expression; those findings become the squiggles. The PASS asks afterwards with no
             * caret, and those findings become the Problems list.
             *
             * Same module, same text, seconds apart, analysed twice. On the 64,802-line fixture
             * that was 3,868ms of a 5,252ms edit spent re-deriving what had just been derived
             * (2026-08-08).
             *
             * Every mature language server treats the problems view as a VIEW OVER THE PUBLISHED
             * DIAGNOSTICS rather than as a second computation, which is also why theirs cannot
             * disagree with the underlines. So:
             *
             *   a request WITHOUT a caret accepts an answer computed WITH one, for the same text.
             *   a request WITH a caret needs the same caret.
             *
             * The asymmetry is the correctness of it. A caret-suppressed answer holds back a
             * transient at a known offset, and that is exactly what the developer is looking at,
             * so the list may show it. The reverse would be wrong: serving an UNsuppressed answer
             * to a live request puts the error back under the cursor mid-expression, which is the
             * thing the suppression exists to prevent.
             *
             * The designated consequence, recorded because it is a real change: the Problems list
             * for the module being edited now suppresses the same transient the squiggle does.
             * The list and the underline agree by construction, which they did not before.
             *
             * `answer` present is part of the test, not an assumption: entries written by a quick
             * fix carry findings and no reply, and one of those must not be served as one.
             */
            const usable =
                memo?.answer &&
                memo.source === source &&
                memo.facts === facts &&
                memo.shape === shape &&
                (caret === null || caret === memo.caret);

            if (usable && memo?.answer) {
                // The ANSWER, not the findings to be positioned again. Positioning walks the whole
                // module to build its line-start table, so re-deriving it for a reply that cannot
                // have changed was a scan of 1.5 MB per memo hit on the largest module.
                return memo.answer;
            }
        }

        const request: AnalyzeRequest = {
            kind: 'analyze',
            requestId: this.nextRequestId++,
            docKey: params.documentKey,
            projectKey: params.projectId,
            generation: params.generation,
            source,
            moduleName: effectiveModuleName,
            moduleType: moduleTypeWithDesign(params.moduleType, design.type),
            // The semantic rules read the kind, not the type: without this, a class module is
            // analysed as a standard one and every Me, Friend, and event declaration in it is
            // reported as an error. The extension's own client always sends both.
            moduleKind: moduleKindFromType(moduleTypeWithDesign(params.moduleType, design.type)),
            designerClass: design.designerClass,
            documentType: effectiveDocumentType,
            // The analyzer resolves the token to a host model itself (issue #24). This is the
            // DIAGNOSTICS request; the fix path below builds its own, and setting the host on
            // only one of the two was the 2026-08-19 hunt's find - in Word, completion knew
            // ActiveSheet was nobody while diagnostics stayed silent about it.
            host: hostApp(),
            // And the libraries the project references, without which every early-bound name
            // from another application reads as a missing reference (see the code-action path).
            referencedHosts: project?.referencedHosts,
            referencedLibraries: project?.referencedLibraries?.names,
            projectName: project?.projectName ?? project?.referencedLibraries?.projectName,
            // The other VBA projects it references, and what each offers (#207).
            referencedProjects: refProjects?.names,
            referencedProjectSurfaces: refProjects?.surfaces,
            // The request's own members win at the worker (live designer truth when the host
            // sends them); the seeded copy answers otherwise, so a form is analysable without
            // a per-request supply. The .frm header fallback below both is dead for Excel
            // forms, which is why one of these two must carry it.
            // A standalone analysis names no project, and standalone modules have no designer.
            implicitMembers: effectiveImplicitMembers,
            severityOverrides: params.severityOverrides,
            activeIncompleteExpressionOffset: params.activeIncompleteExpressionOffset,
        };

        const response = this.analysis.handle(request);
        if (!response) {
            throw new RpcError(ErrorCode.InternalError, 'The analyzer returned nothing.');
        }

        if (response.kind === 'needSeed') {
            // The engine is not holding the sources this analysis was asked about. Answering from
            // what it does hold would report findings against text the user is not looking at.
            throw new RpcError(
                ErrorCode.ProjectNotSeeded,
                `No current sources for project '${response.projectKey}'. Send project/open first.`,
                { projectId: response.projectKey },
            );
        }

        if (response.kind === 'error') {
            throw new RpcError(ErrorCode.InternalError, response.message);
        }

        if (response.kind === 'cancelled') {
            // This synchronous engine request supplies no cancellation signal. If the shared
            // analyzer cancels anyway, returning an empty Problems list would hide findings.
            throw new RpcError(
                ErrorCode.InternalError,
                'The analyzer cancelled an active diagnostics request.',
            );
        }

        const mergedDiagnostics = [...liveAttributeDiagnostics(source), ...response.diagnostics];
        const answer = this.positioned(mergedDiagnostics, source, response.incrementalMode);

        // Kept whole for quick fixes, which need the parts of a finding that do not travel below,
        // and now for the comparison above as well.
        if (key !== undefined) {
            const prev = this.lastAnalysis.get(key);
            if (prev && prev.request.docKey !== request.docKey) {
                this.analysis.handle({ kind: 'forget', docKey: prev.request.docKey });
            }
            this.lastAnalysis.set(key, {
                source,
                diagnostics: mergedDiagnostics,
                request,
                facts,
                shape,
                refProjectsToken,
                conditionalConstants,
                caret,
                mode: response.incrementalMode,
                answer,
            });
        } else {
            this.standaloneDocs.delete(request.docKey);
            this.standaloneDocs.add(request.docKey);
            while (this.standaloneDocs.size > 16) {
                const oldest = this.standaloneDocs.values().next().value;
                if (oldest === undefined) {
                    break;
                }
                this.standaloneDocs.delete(oldest);
                this.analysis.handle({ kind: 'forget', docKey: oldest });
            }
        }

        return answer;
    }

    /**
     * Findings with line and column added, counted in `source`.
     *
     * Here rather than inline because this is the only place that knows which text the offsets
     * were counted in - the caller may not have sent one, in which case the choice between the
     * live copy and the seeded one was made inside and the caller cannot see it. A finding
     * measured in one text and drawn in another is how a squiggle lands on the wrong line.
     */
    private positioned(
        diagnostics: readonly VbaModuleAnalysisDiagnostic[],
        source: string,
        mode: DiagnosticsResult['mode'],
    ): DiagnosticsResult {
        // NOTHING TO POSITION, NOTHING TO BUILD. Most modules are clean most of the time, and the
        // table is a walk of the whole module: on the 64,802-line one that was a 1.5 MB scan per
        // pass, per clean module, to place no findings at all.
        if (diagnostics.length === 0) {
            return { diagnostics: [], mode };
        }

        // Built once for the module: per finding it would be a scan of the whole text each time.
        const starts = lineStarts(source);

        return {
            diagnostics: diagnostics.map((diagnostic) => {
                const start = toLineColumn(starts, diagnostic.span.start);
                const end = toLineColumn(starts, diagnostic.span.end);

                const tag = presentationTagFor(diagnostic.code);

                return {
                    code: diagnostic.code,
                    message: diagnostic.message,
                    severity: diagnostic.severity,
                    span: { start: diagnostic.span.start, end: diagnostic.span.end },
                    at: {
                        startLine: start.line,
                        startColumn: start.column,
                        endLine: end.line,
                        endColumn: end.column,
                    },
                    ...(tag === undefined ? {} : { tag }),
                };
            }),
            mode,
        };
    }

    private requireInitialized(): void {
        if (!this.initialized) {
            throw new RpcError(ErrorCode.InvalidRequest, 'initialize has not been called.');
        }
    }

    private require<T>(params: unknown): T {
        if (params === null || typeof params !== 'object') {
            throw new RpcError(ErrorCode.InvalidParams, 'This method requires parameters.');
        }

        return params as T;
    }
}

function sameStringList(
    left: readonly string[] | undefined,
    right: readonly string[] | undefined,
): boolean {
    if (left === right) {
        return true;
    }
    if (!left || !right || left.length !== right.length) {
        return false;
    }
    for (let i = 0; i < left.length; i += 1) {
        if (left[i] !== right[i]) {
            return false;
        }
    }
    return true;
}

/**
 * Releases the closed workbook's ProjectState and cached completed results held inside
 * AnalysisWorkerState so closed projects do not accumulate in memory across a session.
 */
function forgetProjectInWorker(analysis: AnalysisWorkerState, projectKey: string): void {
    const internal = analysis as unknown as {
        _workbooks?: Map<string, unknown>;
        _completedByDoc?: Map<string, { projectKey?: string }>;
        _incrementalByDoc?: Map<string, unknown>;
    };
    internal._workbooks?.delete(projectKey);
    const docPrefix = `${projectKey}/`;
    if (internal._completedByDoc) {
        for (const [docKey, entry] of internal._completedByDoc) {
            if (entry.projectKey === projectKey || docKey.startsWith(docPrefix)) {
                internal._completedByDoc.delete(docKey);
                internal._incrementalByDoc?.delete(docKey);
            }
        }
    }
    if (internal._incrementalByDoc) {
        for (const docKey of internal._incrementalByDoc.keys()) {
            if (docKey.startsWith(docPrefix)) {
                internal._incrementalByDoc.delete(docKey);
            }
        }
    }
}
