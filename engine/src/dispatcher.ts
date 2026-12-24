// Maps the wire protocol onto the analyzer.
//
// The analyzer already has a request handler built for exactly this shape: a pure, synchronous
// object that owns project state and answers analysis requests, written so everything crossing its
// boundary is plain data. It was built to sit behind a worker thread's message port. A pipe is the
// same contract with a different transport, so it is reused rather than reimplemented, which keeps
// one analysis path shared with the editor extension instead of two that can disagree.

import { SPOIL, SPOIL_MARKER, codeAction } from './dispatcher/codeActions.js';
import { diagnostics } from './dispatcher/diagnostics.js';
import {
    canonicalCase,
    codeObjects,
    completion,
    definition,
    encapsulateField,
    extractMethod,
    extractVariable,
    hover,
    implementInterface,
    inlineVariable,
    introduceParameter,
    loopSync,
    moveToModule,
    outline,
    refactorings,
    references,
    rename,
    renameModule,
    semanticTokens,
    signatureHelp,
    smartEnter,
} from './dispatcher/languageFeatures.js';
import {
    analysisRules,
    closeProject,
    didChange,
    liveSource,
    openProject,
    search,
    setLocale,
} from './dispatcher/projectLifecycle.js';
import { createDispatcherState, requireParams } from './dispatcher/state.js';
import { RpcError, liveKey } from './dispatcherHelpers.js';
import { analyzerKnowledge, objectModelKnowledge } from './knowledge.js';
import { analyzePowerQuery, formatPowerQuery } from './powerQuery.js';
import {
    ErrorCode,
    type CanonicalCaseParams,
    type CodeActionParams,
    type CodeObjectsParams,
    type CompletionParams,
    type DiagnosticsParams,
    type DidChangeParams,
    type EncapsulateFieldParams,
    type ExtractMethodParams,
    type ExtractVariableParams,
    type HoverParams,
    type ImplementInterfaceParams,
    type InlineVariableParams,
    type IntroduceParameterParams,
    type KnowledgeModelParams,
    type LiveSourceParams,
    type LoopSyncParams,
    type MoveToModuleParams,
    type NavigationParams,
    type OutlineParams,
    type PowerQueryAnalyzeParams,
    type PowerQueryFormatParams,
    type ProjectOpenParams,
    type RefactoringsParams,
    type RenameModuleParams,
    type RenameParams,
    type SearchParams,
    type SemanticTokensParams,
    type SetLocaleParams,
    type SignatureHelpParams,
    type SmartEnterParams,
} from './protocol';
import { syncPlan, type SyncPlanParams } from './sync.js';

export { RpcError } from './dispatcherHelpers.js';

export class Dispatcher {
    static readonly SpoilMarker = SPOIL_MARKER;
    static readonly Spoil = SPOIL;

    private readonly state = createDispatcherState();

    /** True once the add-in has asked to shut down, so the transport can close. */
    shuttingDown = false;

    handle(method: string, params: unknown): unknown {
        switch (method) {
            case 'initialize':
                this.state.initialized = true;
                this.state.quickLane =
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
                return openProject(this.state, requireParams<ProjectOpenParams>(params));

            case 'project/close':
                return closeProject(this.state, requireParams<{ projectId: string }>(params));

            case 'textDocument/diagnostics': {
                const asked = requireParams<DiagnosticsParams>(params);
                const answer = diagnostics(this.state, asked);
                // Whether a live copy stands behind the answer, for a request that named none:
                // the host resends the module's text when it does not (#105), because edits
                // only ever apply to a live copy and a module without one answers from its seed.
                return asked.projectId !== undefined && asked.source === undefined
                    ? {
                          ...answer,
                          liveHeld: this.state.liveSources.has(
                              liveKey(asked.projectId, asked.moduleName),
                          ),
                      }
                    : answer;
            }

            case 'textDocument/completion':
                return completion(this.state, requireParams<CompletionParams>(params));

            case 'textDocument/hover':
                return hover(this.state, requireParams<HoverParams>(params));

            case 'textDocument/signatureHelp':
                return signatureHelp(this.state, requireParams<SignatureHelpParams>(params));

            case 'textDocument/smartEnter':
                return smartEnter(this.state, requireParams<SmartEnterParams>(params));

            case 'textDocument/canonicalCase':
                return canonicalCase(this.state, requireParams<CanonicalCaseParams>(params));

            case 'textDocument/loopSync':
                return loopSync(this.state, requireParams<LoopSyncParams>(params));

            case 'analysis/rules':
                return analysisRules();

            case 'textDocument/codeAction':
                return codeAction(this.state, requireParams<CodeActionParams>(params));

            case 'textDocument/semanticTokens':
                return semanticTokens(this.state, requireParams<SemanticTokensParams>(params));

            case 'textDocument/definition':
                return definition(this.state, requireParams<NavigationParams>(params));

            case 'textDocument/references':
                return references(this.state, requireParams<NavigationParams>(params));

            case 'textDocument/rename':
                return rename(this.state, requireParams<RenameParams>(params));

            case 'textDocument/extractMethod':
                return extractMethod(this.state, requireParams<ExtractMethodParams>(params));

            case 'workspace/introduceParameter':
                return introduceParameter(
                    this.state,
                    requireParams<IntroduceParameterParams>(params),
                );

            case 'workspace/moveToModule':
                return moveToModule(this.state, requireParams<MoveToModuleParams>(params));

            case 'textDocument/inlineVariable':
                return inlineVariable(this.state, requireParams<InlineVariableParams>(params));

            case 'textDocument/extractVariable':
                return extractVariable(this.state, requireParams<ExtractVariableParams>(params));

            case 'textDocument/encapsulateField':
                return encapsulateField(this.state, requireParams<EncapsulateFieldParams>(params));

            case 'textDocument/implementInterface':
                return implementInterface(
                    this.state,
                    requireParams<ImplementInterfaceParams>(params),
                );

            case 'textDocument/refactorings':
                return refactorings(this.state, requireParams<RefactoringsParams>(params));

            case 'workspace/renameModule':
                return renameModule(this.state, requireParams<RenameModuleParams>(params));

            case 'textDocument/outline':
                return outline(this.state, requireParams<OutlineParams>(params));

            case 'textDocument/codeObjects':
                return codeObjects(this.state, requireParams<CodeObjectsParams>(params));

            case 'sync/plan':
                // Async, unlike everything else here, because the plan reads the folder on disk.
                return syncPlan(requireParams<SyncPlanParams>(params));

            case 'workspace/search':
                return search(this.state, requireParams<SearchParams>(params));

            case 'textDocument/didChange':
                return didChange(this.state, requireParams<DidChangeParams>(params));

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
                return liveSource(this.state, requireParams<LiveSourceParams>(params));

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
                return formatPowerQuery(requireParams<PowerQueryFormatParams>(params));

            case 'workspace/setLocale':
                return setLocale(this.state, requireParams<SetLocaleParams>(params));

            default:
                throw new RpcError(ErrorCode.MethodNotFound, `Unknown method: ${method}`);
        }
    }
}
