import { parseProjectConditionalConstants } from '../../../../xlide_vscode/src/analyzer';
import type { VbaModuleAnalysisDiagnostic } from '../../../../xlide_vscode/src/vbaModuleAnalysis';
import {
    buildVbaProjectIndex,
    moduleKindFromType,
    projectAnalysisOptionsForModule,
    projectProcedureSignatures,
    setVbaProjectModule,
} from '../../../../xlide_vscode/src/vbaProjectAnalysis';
import { moduleTypeWithDesign } from '../accessDesigns.js';
import { analyzerInputFor } from '../analyzerInput.js';
import {
    RpcError,
    canonicalSeverityOverrides,
    lendingDigest,
    liveKey,
    presentationTagFor,
    sameModuleInput,
    sameStringList,
    type AnalyzeRequest,
    type KeptIndex,
    type SeedFacts,
} from '../dispatcherHelpers.js';
import { factsDigest } from '../factsDigest.js';
import { hostApp } from '../hostApp.js';
import { liveAttributeDiagnostics } from '../liveAttributes.js';
import {
    canonicalModuleName,
    sameImplicitMembers,
    seededDesignOf,
    seededDocumentTypeOf,
    seededMembersOf,
    type ImplicitMemberItem,
} from '../moduleContext';
import { lineStarts, toLineColumn } from '../navigation';
import {
    ErrorCode,
    type CodeActionParams,
    type DiagnosticsParams,
    type DiagnosticsResult,
    type ModulePayload,
} from '../protocol';
import {
    referencedProjectsOf,
    requireInitialized,
    sourceFor,
    type DispatcherState,
} from './state.js';

function projectIndexFor(
    state: DispatcherState,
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
    const held = state.projectIndexes.get(projectId);
    if (
        held !== undefined &&
        held.constantsKey === conditionalConstants &&
        held.inputs.length === inputs.length &&
        held.inputs.every((input, at) => input.moduleName === inputs[at]!.moduleName)
    ) {
        state.projectIndexes.delete(projectId);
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
        state.projectIndexes.set(projectId, kept);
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

    state.projectIndexes.delete(projectId);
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
    state.projectIndexes.set(projectId, kept);
    return { index: kept.index, facts: undefined, kept };
}

export function crossModuleFingerprint(
    state: DispatcherState,
    projectId: string,
    seeded: readonly ModulePayload[],
    moduleName: string,
): string | undefined {
    let held = state.crossModuleFacts.get(seeded);
    if (held === undefined) {
        try {
            const { index, facts, kept } = projectIndexFor(
                state,
                projectId,
                seeded,
                state.projects.get(projectId)?.conditionalConstants,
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

        state.crossModuleFacts.set(seeded, held);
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
export function analysisFor(
    state: DispatcherState,
    params: CodeActionParams,
    source: string,
): readonly VbaModuleAnalysisDiagnostic[] | null {
    const key = liveKey(params.projectId, params.moduleName);
    const memo = state.lastAnalysis.get(key);
    const project = state.projects.get(params.projectId);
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
    const refProjects = referencedProjectsOf(state, params.projectId);
    const refProjectsToken = refProjects?.token ?? null;
    const conditionalConstants = project?.conditionalConstants ?? null;
    const implicitMembers = seededMembersOf(byLower, params.moduleName);
    const effectiveProjectName = project?.projectName ?? refLibs?.projectName;
    const facts =
        seeded !== undefined
            ? crossModuleFingerprint(state, params.projectId, seeded, moduleName)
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
        requestId: state.nextRequestId++,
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

    const response = state.analysis.handle(request);
    if (response?.kind !== 'result') {
        return null;
    }

    const prev = state.lastAnalysis.get(key);
    if (prev && prev.request.docKey !== request.docKey) {
        state.analysis.handle({ kind: 'forget', docKey: prev.request.docKey });
    }
    const mergedDiagnostics = [...liveAttributeDiagnostics(source), ...response.diagnostics];
    state.lastAnalysis.set(key, {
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
 * Findings with line and column added, counted in `source`.
 *
 * Here rather than inline because this is the only place that knows which text the offsets
 * were counted in - the caller may not have sent one, in which case the choice between the
 * live copy and the seeded one was made inside and the caller cannot see it. A finding
 * measured in one text and drawn in another is how a squiggle lands on the wrong line.
 */
function positioned(
    diagnosticsList: readonly VbaModuleAnalysisDiagnostic[],
    source: string,
    mode: DiagnosticsResult['mode'],
): DiagnosticsResult {
    // NOTHING TO POSITION, NOTHING TO BUILD. Most modules are clean most of the time, and the
    // table is a walk of the whole module: on the 64,802-line one that was a 1.5 MB scan per
    // pass, per clean module, to place no findings at all.
    if (diagnosticsList.length === 0) {
        return { diagnostics: [], mode };
    }

    // Built once for the module: per finding it would be a scan of the whole text each time.
    const starts = lineStarts(source);

    return {
        diagnostics: diagnosticsList.map((diagnostic) => {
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

export function diagnostics(state: DispatcherState, params: DiagnosticsParams): DiagnosticsResult {
    requireInitialized(state);

    const source =
        params.projectId !== undefined
            ? sourceFor(state, {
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
        params.projectId !== undefined ? liveKey(params.projectId, params.moduleName) : undefined;

    // No seed, no reuse. Not `?? []`: an empty array is a fresh object every call, so it
    // would key a fresh WeakMap entry and build an empty index per request, to answer
    // "unknown" every time anyway.
    const project =
        params.projectId !== undefined ? state.projects.get(params.projectId) : undefined;
    const seeded = project?.modules;
    const byLower = project?.modulesByLowerName;
    const effectiveModuleName =
        params.projectId === undefined
            ? params.moduleName
            : canonicalModuleName(byLower, params.moduleName);

    const facts =
        seeded !== undefined
            ? crossModuleFingerprint(state, params.projectId!, seeded, effectiveModuleName)
            : undefined;
    const refProjects = referencedProjectsOf(state, params.projectId);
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
        (params.projectId === undefined ? undefined : seededMembersOf(byLower, params.moduleName));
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
        state.locale,
    ]);

    const caret = params.activeIncompleteExpressionOffset ?? null;

    if (
        key !== undefined &&
        facts !== undefined &&
        (params.generation === undefined || params.generation === project?.generation)
    ) {
        const memo = state.lastAnalysis.get(key);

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
        requestId: state.nextRequestId++,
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

    const response = state.analysis.handle(request);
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
    const answer = positioned(mergedDiagnostics, source, response.incrementalMode);

    // Kept whole for quick fixes, which need the parts of a finding that do not travel below,
    // and now for the comparison above as well.
    if (key !== undefined) {
        const prev = state.lastAnalysis.get(key);
        if (prev && prev.request.docKey !== request.docKey) {
            state.analysis.handle({ kind: 'forget', docKey: prev.request.docKey });
        }
        state.lastAnalysis.set(key, {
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
        state.standaloneDocs.delete(request.docKey);
        state.standaloneDocs.add(request.docKey);
        while (state.standaloneDocs.size > 16) {
            const oldest = state.standaloneDocs.values().next().value;
            if (oldest === undefined) {
                break;
            }
            state.standaloneDocs.delete(oldest);
            state.analysis.handle({ kind: 'forget', docKey: oldest });
        }
    }

    return answer;
}
