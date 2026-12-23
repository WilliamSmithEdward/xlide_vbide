import { AnalysisWorkerState } from '../../../xlide_vscode/src/analysisWorkerLogic';
import {
    DIAGNOSTIC_RULES,
    STRUCTURAL_DIAGNOSTIC_RULES,
    parseProjectConditionalConstants,
} from '../../../xlide_vscode/src/analyzer';
import { hostTokenForLibid } from '../../../xlide_vscode/src/analyzer/host/hostLibraries';
import type { AnalysisWorkerRequest } from '../../../xlide_vscode/src/analysisWorkerProtocol';
import {
    buildVbaProjectIndex,
    projectAnalysisOptionsLentBy,
    projectProcedureSignatures,
} from '../../../xlide_vscode/src/vbaProjectAnalysis';
import type { AnalyzerModuleInput } from './analyzerInput.js';
import { factsDigest } from './factsDigest.js';
import { sameImplicitMembers, type ImplicitMemberItem } from './moduleContext';
import type { JsonRpcError, ModulePayload, ReferenceProjectPayload } from './protocol.js';

export const STABLE_SOURCES_HELD = 3;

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

export function presentationTagFor(code: string | undefined): 'unnecessary' | undefined {
    return code === undefined ? undefined : PRESENTATION_TAGS.get(code);
}

/**
 * The applications a project's references bring in, as host tokens, minus its own host.
 *
 * The add-in sends the GUIDs its references declare, because a GUID is a library's identity and
 * its name is only what it calls itself. The analyzer maps known Office GUIDs; for other
 * referenced libraries, the host sends a snapshot of the actual type library it loaded.
 */
export function referencedHostsFor(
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

export function liveKey(projectId: string, moduleName: string): string {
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
export interface SeedFacts {
    index: ReturnType<typeof buildVbaProjectIndex>;
    procedures: ReturnType<typeof projectProcedureSignatures>;
    byModule: Map<string, string>;
}

export interface KeptIndex {
    inputs: readonly AnalyzerModuleInput[];
    constantsKey: string | undefined;
    index: ReturnType<typeof buildVbaProjectIndex>;
    /** The fingerprints made from this index as it stands, once a seed has asked for any. */
    facts?: SeedFacts;
    /** What each module lends the others, as `lendingDigest` gave it, by lowercased name. */
    lending: Map<string, string>;
}

/** Whether a module is told to the index exactly as it was: every field, the text included. */
export function sameModuleInput(before: AnalyzerModuleInput, after: AnalyzerModuleInput): boolean {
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

export function sameUserMemIds(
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

export function sameModulePayload(before: ModulePayload, after: ModulePayload): boolean {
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
export function lendingDigest(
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
export type AnalyzeRequest = Extract<AnalysisWorkerRequest, { kind: 'analyze' }>;

export interface HeldProject {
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

export function canonicalSeverityOverrides(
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

export function sameStringList(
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
export function forgetProjectInWorker(analysis: AnalysisWorkerState, projectKey: string): void {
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
