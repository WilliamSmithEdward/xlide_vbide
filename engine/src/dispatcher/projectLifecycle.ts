import {
    DIAGNOSTIC_RULES,
    STRUCTURAL_DIAGNOSTIC_RULES,
    allowedDiagnosticSeverityOverridesForCode,
} from '../../../../xlide_vscode/src/analyzer';
import { forgetAccessDesigns, withAccessDesigns } from '../accessDesigns.js';
import { analyzerInputFor } from '../analyzerInput.js';
import {
    RpcError,
    forgetProjectInWorker,
    liveKey,
    referencedHostsFor,
} from '../dispatcherHelpers.js';
import {
    loadBundledLocaleCatalog,
    normalizeEngineLocale,
    setEngineUiMessages,
} from '../engineI18n';
import { hostApp, setHostApp } from '../hostApp.js';
import { LIVE_ATTRIBUTE_RULE } from '../liveAttributes.js';
import { forgetModuleContextProject, indexModulesByLowerName } from '../moduleContext';
import { forgetReferencesFor } from '../navigation';
import { forgetProjectWords, projectWordsFor } from '../outline';
import {
    ErrorCode,
    type AnalysisRulePayload,
    type AnalysisRulesResult,
    type DidChangeParams,
    type LiveSourceParams,
    type LiveSourceResult,
    type ProjectOpenParams,
    type SearchParams,
    type SearchResult,
    type SetLocaleParams,
    type SetLocaleResult,
} from '../protocol';
import { registerReferenceLibraries } from '../referenceLibraries.js';
import { searchModules } from '../search';
import { dropDryRuns, requireInitialized, stableSource, type DispatcherState } from './state.js';

export function setLocale(state: DispatcherState, params: SetLocaleParams): SetLocaleResult {
    const locale = normalizeEngineLocale(params.locale);
    const sanitizeCatalog = (
        raw: unknown,
        fieldName: string,
    ): Readonly<Record<string, string>> | null => {
        if (raw === null) {
            return null;
        }
        if (typeof raw !== 'object' || Array.isArray(raw)) {
            throw new RpcError(ErrorCode.InvalidParams, `${fieldName} must be an object or null`);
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

    state.analysis.handle({ kind: 'setMessages', messages: analyzerMessages });
    setEngineUiMessages(uiMessages);
    state.locale = locale;
    state.lastAnalysis.clear();
    for (const key of [...state.dryRuns.keys()]) {
        dropDryRuns(state, key);
    }

    return {
        locale,
        loadedKeys: analyzerMessages ? Object.keys(analyzerMessages).length : 0,
    };
}

/** Every module in scope, live text over seeded, streamed to the matcher. */
export function search(state: DispatcherState, params: SearchParams): SearchResult {
    requireInitialized(state);

    if (params.scope === 'project' && !params.projectId) {
        return { matches: [], truncated: false };
    }
    if (params.scope === 'module' && (!params.projectId || !params.module)) {
        return { matches: [], truncated: false };
    }

    const { projects, liveSources } = state;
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
                    source: liveSources.get(liveKey(projectId, module.moduleName)) ?? module.source,
                };
            }
        }
    }

    return searchModules(inScope(), params);
}

export function openProject(
    state: DispatcherState,
    params: ProjectOpenParams,
): {
    modules: number;
    types: string[];
    procedures: string[];
} {
    requireInitialized(state);

    // Which Office application the add-in is loaded into, before anything is asked about a
    // module: it decides whether a document module gets a host type at all.
    setHostApp(params.host);

    // Every module's text, settled onto the instance already held before anything downstream
    // sees it. A seed re-parses each module to rebuild the project index, and the parser's
    // memo is found the same way the token memo is - so a project whose text has not changed
    // was re-parsed in full on every pass. See stableSources.
    const settled = params.modules.map((module) => ({
        ...module,
        source: stableSource(state, liveKey(params.projectId, module.moduleName), module.source),
    }));

    // An Access form's module, told it is one. The VBE lists it as a document module and
    // says no more, so the design's class and members come from the database (#240).
    const modules = hostApp() === 'access' ? withAccessDesigns(settled, params.filePath) : settled;

    // Not on the quick lane, whose answers read none of it. See quickLane.
    if (!state.quickLane)
        state.analysis.handle({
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
    const previousProject = state.projects.get(params.projectId);
    const previousSeeded = previousProject?.modules ?? [];
    const previousConstants = previousProject?.conditionalConstants;
    const sameModuleShape =
        previousSeeded.length === modules.length &&
        previousSeeded.every((m, i) => m.moduleName === modules[i]!.moduleName) &&
        previousConstants === (params.conditionalConstants || undefined);

    const copiedModules = modules.map((module) => ({ ...module }));
    const modulesByLowerName = indexModulesByLowerName(copiedModules);
    state.projects.set(params.projectId, {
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
        ...(params.referenceNames && params.referenceProjects && params.referenceProjects.length > 0
            ? {
                  referenceProjects: params.referenceProjects.map((one) => ({ ...one })),
              }
            : {}),
    });

    // Drop whole-project caches when module shape or constants change (incremental updates
    // cannot reuse them anyway); keep them on same-shape reseeds so incremental index updates
    // and symbol updates stay hot.
    if (!sameModuleShape) {
        forgetReferencesFor(state.symbolsMemo.get(params.projectId)?.symbols);
        state.symbolsMemo.delete(params.projectId);
        state.projectIndexes.delete(params.projectId);
    }
    const projectPrefix = `${params.projectId}\0`;
    for (const key of state.semanticMemo.keys()) {
        if (key.startsWith(projectPrefix)) {
            state.semanticMemo.delete(key);
        }
    }

    /*
     * A MODULE THAT IS GONE TAKES ITS ANALYSIS WITH IT.
     *
     * Prune removed/renamed modules across every per-module cache (not just `lastAnalysis`,
     * which is always empty on the quick lane) and forget their incremental analyzer state.
     */
    state.closedProjects.delete(params.projectId);
    const prefix = `${params.projectId}\0`;
    const removedKeys = new Set<string>();
    const collectRemoved = (keys: Iterable<string>): void => {
        for (const key of keys) {
            if (key.startsWith(prefix) && !modulesByLowerName.has(key.slice(prefix.length))) {
                removedKeys.add(key);
            }
        }
    };
    collectRemoved(state.lastAnalysis.keys());
    collectRemoved(state.dryRuns.keys());
    collectRemoved(state.semanticMemo.keys());
    collectRemoved(state.outlineMemo.keys());
    collectRemoved(state.liveSources.keys());
    collectRemoved(state.stableSources.keys());

    const forgottenDocs = new Set<string>();
    for (const prev of previousSeeded) {
        if (!modulesByLowerName.has(prev.moduleName.toLowerCase())) {
            removedKeys.add(liveKey(params.projectId, prev.moduleName));
            const docKey = `${params.projectId}/${prev.moduleName}`;
            if (!forgottenDocs.has(docKey)) {
                forgottenDocs.add(docKey);
                state.analysis.handle({ kind: 'forget', docKey });
            }
        }
    }

    for (const key of removedKeys) {
        const held = state.lastAnalysis.get(key);
        if (held && !forgottenDocs.has(held.request.docKey)) {
            forgottenDocs.add(held.request.docKey);
            state.analysis.handle({ kind: 'forget', docKey: held.request.docKey });
        }
        state.lastAnalysis.delete(key);
        dropDryRuns(state, key);
        state.semanticMemo.delete(key);
        state.outlineMemo.delete(key);
        state.liveSources.delete(key);
        state.stableSources.delete(key);
    }

    // The quick lane never returns project words to the host (EngineClient discards its reply
    // after confirming both lanes stayed in sync), so skip parsing every module for words here.
    if (state.quickLane) {
        return { modules: modules.length, types: [], procedures: [] };
    }

    // The project's own words, for the surface's tokenizer: names that are types and names
    // that are procedures. This is what lets `ROneCOne.Create(...)` read as a type and a
    // call while `values(index, 1)` stays a variable - the distinction the extension makes
    // with its semantic tokens.
    const facts = projectWordsFor(params.projectId, modules);
    return { modules: modules.length, types: facts.types, procedures: facts.procedures };
}

export function closeProject(state: DispatcherState, params: { projectId: string }): null {
    const closed = state.projects.get(params.projectId);
    state.projects.delete(params.projectId);
    const closedFilePath = closed?.filePath;
    if (closedFilePath) {
        const lowerClosed = closedFilePath.toLowerCase();
        let stillOpen = false;
        for (const other of state.projects.values()) {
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
            state.analysis.handle({ kind: 'forget', docKey });
        }
    }

    state.projectIndexes.delete(params.projectId);
    forgetModuleContextProject(params.projectId);
    forgetProjectInWorker(state.analysis, params.projectId);

    const prefix = `${params.projectId}\0`;
    for (const key of [...state.lastAnalysis.keys()]) {
        if (key.startsWith(prefix)) {
            const held = state.lastAnalysis.get(key);
            if (held && !forgottenDocs.has(held.request.docKey)) {
                forgottenDocs.add(held.request.docKey);
                state.analysis.handle({ kind: 'forget', docKey: held.request.docKey });
            }
            state.lastAnalysis.delete(key);
            dropDryRuns(state, key);
        }
    }

    for (const key of [...state.dryRuns.keys()]) {
        if (key.startsWith(prefix)) {
            dropDryRuns(state, key);
        }
    }

    for (const key of [...state.semanticMemo.keys()]) {
        if (key.startsWith(prefix)) {
            state.semanticMemo.delete(key);
        }
    }

    for (const key of [...state.outlineMemo.keys()]) {
        if (key.startsWith(prefix)) {
            state.outlineMemo.delete(key);
        }
    }

    for (const key of [...state.liveSources.keys()]) {
        if (key.startsWith(prefix)) {
            state.liveSources.delete(key);
        }
    }

    for (const key of [...state.stableSources.keys()]) {
        if (key.startsWith(prefix)) {
            state.stableSources.delete(key);
        }
    }

    forgetReferencesFor(state.symbolsMemo.get(params.projectId)?.symbols);
    state.symbolsMemo.delete(params.projectId);
    forgetProjectWords(params.projectId);
    state.closedProjects.delete(params.projectId);
    state.closedProjects.add(params.projectId);
    if (state.closedProjects.size > 64) {
        const oldest = state.closedProjects.values().next().value;
        if (oldest !== undefined) {
            state.closedProjects.delete(oldest);
        }
    }
    return null;
}

export function liveSource(state: DispatcherState, params: LiveSourceParams): LiveSourceResult {
    requireInitialized(state);

    // Through liveKey, not a hand-rolled join: the live map is keyed on a NUL and a lowercased
    // module name, and asking it with a slash and the caller's casing answered "the engine is
    // holding nothing" about a module it was holding.
    const held = state.liveSources.get(liveKey(params.projectId, params.moduleName));
    return {
        held: held !== undefined,
        lines: held === undefined ? 0 : held.split(/\r?\n/).length,
        source: params.includeText === true ? (held ?? null) : null,
    };
}

export function didChange(state: DispatcherState, params: DidChangeParams): null {
    if (state.closedProjects.has(params.projectId)) {
        return null;
    }
    const key = liveKey(params.projectId, params.moduleName);

    if (params.source !== undefined) {
        state.liveSources.set(key, stableSource(state, key, params.source));
        return null;
    }

    // ONLY ONTO A LIVE COPY. Edits are offsets into the text the surface holds, and the seeded
    // copy is the workbook as the last pass read it: behind the surface by every edit not yet
    // written, and by whatever the VBE respaced. Applying them there produced text neither
    // side ever held - characters dropped, others shifted - which every answer then described
    // and a rename wrote back into the module (#105). With no live copy the edits are dropped
    // and the module answers from its seed, stale but true, until the host sends the text;
    // the diagnostics answer says so (liveHeld), and the host does.
    const current = state.liveSources.get(key);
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
            state.liveSources.delete(key);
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
        state.liveSources.delete(key);
        return null;
    }

    state.liveSources.set(key, stableSource(state, key, updated));
    return null;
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
export function analysisRules(): AnalysisRulesResult {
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
