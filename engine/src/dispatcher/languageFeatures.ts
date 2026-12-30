import { codeObjectsFor } from '../codeObjects';
import { completionsFor } from '../completion';
import { liveKey, sameModulePayload } from '../dispatcherHelpers.js';
import { encapsulateFieldFor } from '../encapsulateField';
import { engineUiT } from '../engineI18n';
import { extractMethodFor } from '../extractMethod';
import { extractVariableFor } from '../extractVariable';
import { hostModelOverrideWith } from '../hostApp.js';
import { hoverFor } from '../hover';
import { implementInterfaceFor } from '../implementInterface';
import { inlineVariableFor } from '../inlineVariable';
import { introduceParameterFor } from '../introduceParameter';
import { assembleContext, canonicalModuleName } from '../moduleContext';
import { moveToModuleFor } from '../moveToModule';
import {
    assembleSymbols,
    definitionsFor,
    referencesFor,
    renameFor,
    renameModuleFor,
    updateSymbols,
    type ProjectSymbols,
} from '../navigation';
import { canonicalCaseFor, loopSyncFor, smartEnterFor } from '../onType';
import { outlineResultFor } from '../outline';
import type {
    CanonicalCaseParams,
    CanonicalCaseResult,
    CodeObjectsParams,
    CodeObjectsResult,
    CompletionParams,
    CompletionResult,
    EncapsulateFieldParams,
    EncapsulateFieldResult,
    ExtractMethodParams,
    ExtractMethodResult,
    ExtractVariableParams,
    ExtractVariableResult,
    HoverParams,
    HoverResult,
    ImplementInterfaceParams,
    ImplementInterfaceResult,
    InlineVariableParams,
    InlineVariableResult,
    IntroduceParameterParams,
    IntroduceParameterResult,
    LoopSyncParams,
    LoopSyncResult,
    ModulePayload,
    MoveToModuleParams,
    MoveToModuleResult,
    NavigationParams,
    NavigationResult,
    OutlineParams,
    OutlineResult,
    RefactoringsParams,
    RefactoringsResult,
    RenameModuleParams,
    RenameParams,
    RenameResult,
    SemanticTokensParams,
    SemanticTokensResult,
    SignatureHelpParams,
    SignatureHelpResult,
    SmartEnterParams,
    SmartEnterResult,
} from '../protocol';
import { refactoringVerdicts, refusingEvery } from '../refactorings';
import { semanticTokensFor } from '../semantic';
import { signatureHelpFor } from '../signature';
import {
    liveRequest,
    referencedProjectsOf,
    requireInitialized,
    sourceFor,
    type DispatcherState,
} from './state.js';

export function completion(state: DispatcherState, params: CompletionParams): CompletionResult {
    requireInitialized(state);

    // Not gated on generation: the live text of the module being typed in is what is asked
    // about, and the seeded copies of the others are current enough for the facts they lend.
    const source = sourceFor(state, params);
    if (source === undefined) {
        return { items: [] };
    }

    return {
        items: completionsFor(
            state.projects.get(params.projectId)?.modules ?? [],
            liveRequest(state, params, source),
        ),
    };
}

export function hover(state: DispatcherState, params: HoverParams): HoverResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { hover: null };
    }

    return {
        hover: hoverFor(
            state.projects.get(params.projectId)?.modules ?? [],
            liveRequest(state, params, source),
        ),
    };
}

export function signatureHelp(
    state: DispatcherState,
    params: SignatureHelpParams,
): SignatureHelpResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { signature: null };
    }

    return {
        signature: signatureHelpFor(
            state.projects.get(params.projectId)?.modules ?? [],
            liveRequest(state, params, source),
        ),
    };
}

export function smartEnter(state: DispatcherState, params: SmartEnterParams): SmartEnterResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { edits: [], caret: null };
    }

    return smartEnterFor({ ...params, source });
}

export function canonicalCase(
    state: DispatcherState,
    params: CanonicalCaseParams,
): CanonicalCaseResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { edits: [] };
    }

    return {
        edits: canonicalCaseFor(
            state.projects.get(params.projectId)?.modules ?? [],
            liveRequest(state, params, source),
        ),
    };
}

export function loopSync(state: DispatcherState, params: LoopSyncParams): LoopSyncResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { edits: [] };
    }

    return { edits: loopSyncFor({ ...params, source }) };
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
function symbolsFor(
    state: DispatcherState,
    projectId: string,
    moduleName: string,
    source: string,
): ProjectSymbols {
    const project = state.projects.get(projectId);
    const seeded = project?.modules ?? [];
    const conditionalConstants = project?.conditionalConstants;
    const projectName = project?.projectName;
    const wanted = moduleName.toLowerCase();

    const modules: ModulePayload[] = seeded.map((module) => ({
        ...module,
        source:
            module.moduleName.toLowerCase() === wanted
                ? source
                : (state.liveSources.get(liveKey(projectId, module.moduleName)) ?? module.source),
    }));

    // A module the surface is asking about that the project was never seeded with: analysed
    // alone rather than not at all, which is what a module opened before the first seed is.
    if (!project?.modulesByLowerName.has(wanted)) {
        modules.push({ moduleName, type: 'standard', documentType: undefined, source });
    }

    const memo = state.symbolsMemo.get(projectId);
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
                state.symbolsMemo.set(projectId, {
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
        state.symbolsMemo.set(projectId, {
            modules,
            conditionalConstants,
            projectName,
            symbols,
        });
    }
    return symbols;
}

export function rename(state: DispatcherState, params: RenameParams): RenameResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { modules: [], refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const moduleName = canonicalModuleName(
        state.projects.get(params.projectId)?.modulesByLowerName,
        params.moduleName,
    );
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    return renameFor(symbols, moduleName, source, params.offset, params.newName);
}

export function extractMethod(
    state: DispatcherState,
    params: ExtractMethodParams,
): ExtractMethodResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const moduleName = canonicalModuleName(
        state.projects.get(params.projectId)?.modulesByLowerName,
        params.moduleName,
    );
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    return extractMethodFor(
        symbols,
        moduleName,
        source,
        params.startLine,
        params.endLine,
        params.newName,
    );
}

export function introduceParameter(
    state: DispatcherState,
    params: IntroduceParameterParams,
): IntroduceParameterResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { modules: [], refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const moduleName = canonicalModuleName(
        state.projects.get(params.projectId)?.modulesByLowerName,
        params.moduleName,
    );
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    return introduceParameterFor(symbols, moduleName, source, params.offset);
}

export function moveToModule(
    state: DispatcherState,
    params: MoveToModuleParams,
): MoveToModuleResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { modules: [], refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const byLower = state.projects.get(params.projectId)?.modulesByLowerName;
    const moduleName = canonicalModuleName(byLower, params.moduleName);
    const targetModule = canonicalModuleName(byLower, params.targetModule);
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    return moveToModuleFor(symbols, moduleName, source, params.offset, targetModule);
}

export function inlineVariable(
    state: DispatcherState,
    params: InlineVariableParams,
): InlineVariableResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const moduleName = canonicalModuleName(
        state.projects.get(params.projectId)?.modulesByLowerName,
        params.moduleName,
    );
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    return inlineVariableFor(symbols, moduleName, source, params.offset);
}

export function extractVariable(
    state: DispatcherState,
    params: ExtractVariableParams,
): ExtractVariableResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const project = state.projects.get(params.projectId);
    const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
    return extractVariableFor(
        project?.modules ?? [],
        liveRequest(state, { ...params, moduleName }, source),
    );
}

export function encapsulateField(
    state: DispatcherState,
    params: EncapsulateFieldParams,
): EncapsulateFieldResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const project = state.projects.get(params.projectId);
    const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
    const context = assembleContext(
        project?.modules ?? [],
        liveRequest(state, { ...params, moduleName }, source),
    );
    return encapsulateFieldFor(moduleName, source, params.fieldName, {
        projectClassMembers: context.projectClassMembers,
        hostModel: context.hostModel,
        projectName: project?.projectName,
    });
}

export function implementInterface(
    state: DispatcherState,
    params: ImplementInterfaceParams,
): ImplementInterfaceResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { refused: engineUiT('ui.engine.moduleNotHeld') };
    }

    const project = state.projects.get(params.projectId);
    const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    const hostModel = hostModelOverrideWith(project?.referencedHosts);
    return implementInterfaceFor(symbols, moduleName, source, params.interfaceName, hostModel);
}

/**
 * The lightbulb's question, answered by the planners themselves: which of the refactorings a
 * caret or a selection could mean would go through here. A module the engine does not hold
 * refuses every candidate in the words each refactoring uses alone.
 */
export function refactorings(
    state: DispatcherState,
    params: RefactoringsParams,
): RefactoringsResult {
    requireInitialized(state);

    const candidates: readonly unknown[] = Array.isArray(params.candidates)
        ? params.candidates
        : [];
    const source = sourceFor(state, params);
    if (source === undefined) {
        return { verdicts: refusingEvery(candidates, engineUiT('ui.engine.moduleNotHeld')) };
    }

    const project = state.projects.get(params.projectId);
    const moduleName = canonicalModuleName(project?.modulesByLowerName, params.moduleName);
    const live = liveRequest(state, params, source);

    // A way to build the symbols, not the symbols: most carets are answered before a planner
    // needs them, and an edit makes building them the dearest part of the question.
    return {
        verdicts: refactoringVerdicts(
            () => symbolsFor(state, params.projectId, moduleName, source),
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

export function renameModule(state: DispatcherState, params: RenameModuleParams): RenameResult {
    requireInitialized(state);

    // Anchored on the module's own current text, which is what symbolsFor wants; the answer
    // is about every OTHER module, so which one is passed here only decides whose live text
    // wins over its seeded copy.
    // Checked against what the project was SEEDED with, not against the assembly: the
    // assembly synthesises a module it has never heard of so that a module opened before the
    // first seed still answers, and that would let a rename of a module nobody has silently
    // succeed at renaming nothing.
    const project = state.projects.get(params.projectId);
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
    const source = sourceFor(state, { projectId: params.projectId, moduleName }) ?? '';
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    const answer = renameModuleFor(symbols, moduleName, params.newName);
    return {
        modules: answer.modules,
        oldName: moduleName,
        refused: answer.refused,
        module: answer.refused ? undefined : moduleName,
    };
}

export function definition(state: DispatcherState, params: NavigationParams): NavigationResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { locations: [] };
    }

    const moduleName = canonicalModuleName(
        state.projects.get(params.projectId)?.modulesByLowerName,
        params.moduleName,
    );
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    return { locations: definitionsFor(symbols, moduleName, source, params.offset) };
}

export function references(state: DispatcherState, params: NavigationParams): NavigationResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { locations: [] };
    }

    const moduleName = canonicalModuleName(
        state.projects.get(params.projectId)?.modulesByLowerName,
        params.moduleName,
    );
    const symbols = symbolsFor(state, params.projectId, moduleName, source);
    return {
        locations: referencesFor(
            symbols,
            moduleName,
            source,
            params.offset,
            params.includeDeclaration ?? true,
            params.excludeReturnAssignments === true,
        ),
    };
}

export function semanticTokens(
    state: DispatcherState,
    params: SemanticTokensParams,
): SemanticTokensResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { tokens: [] };
    }

    const key = liveKey(params.projectId, params.moduleName);
    const project = state.projects.get(params.projectId);
    const seeded = project?.modules;
    const generation = project?.generation;
    const referencedHosts = project?.referencedHosts;
    const conditionalConstants = project?.conditionalConstants;
    const refProjectsToken = referencedProjectsOf(state, params.projectId)?.token;
    const memo = state.semanticMemo.get(key);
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
        tokens: semanticTokensFor(seeded ?? [], liveRequest(state, params, source)),
    };

    if (seeded !== undefined) {
        state.semanticMemo.set(key, {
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

/** The objects a module can handle events of, for the code window's lists (#101). */
export function codeObjects(state: DispatcherState, params: CodeObjectsParams): CodeObjectsResult {
    requireInitialized(state);

    const source = sourceFor(state, params);
    if (source === undefined) {
        return { objects: [] };
    }

    return {
        objects: codeObjectsFor(
            state.projects.get(params.projectId)?.modules ?? [],
            liveRequest(state, params, source),
        ),
    };
}

export function outline(state: DispatcherState, params: OutlineParams): OutlineResult {
    requireInitialized(state);

    // Live source when there is one, the seeded copy otherwise.
    const source = sourceFor(state, params);
    const key = liveKey(params.projectId, params.moduleName);
    if (source !== undefined) {
        const memo = state.outlineMemo.get(key);
        if (memo && memo.source === source) {
            return memo.result;
        }
    }

    const project = state.projects.get(params.projectId);
    const result: OutlineResult = outlineResultFor(project?.modules ?? [], {
        ...params,
        source,
    });

    if (source !== undefined && project !== undefined) {
        state.outlineMemo.set(key, { source, result });
    }

    return result;
}
