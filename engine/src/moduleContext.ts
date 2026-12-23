// Assembles the project facts the language features share.
//
// Completion asks "what can be typed here" and hover asks "what is this under the cursor", and
// both answers come from the same assembly: the module entries with the live source swapped in,
// the receiver code names, what `Me` denotes, and the indexed project surfaces. One assembly, so
// the two features describe one project rather than two that drift.

import {
    eventHandlerDocumentTypeForContext,
    parseProjectConditionalConstants,
    type EventHandlerDocumentType,
    type IdentifierCompletionContext,
    type MemberCompletionContext,
} from '../../../xlide_vscode/src/analyzer';
import {
    buildVbaProjectIndex,
    moduleKindFromType,
    projectEditorSymbolContextForModule,
    setVbaProjectModule,
    type VbaProjectAnalysisOptions,
    type VbaProjectModuleInput,
} from '../../../xlide_vscode/src/vbaProjectAnalysis';
import type {
    ReferencedLookupOrder,
    ReferencedProjectSurface,
} from '../../../xlide_vscode/src/analyzer/symbols/referencedProjects';
import { analyzerInputFor } from './analyzerInput.js';
import { moduleTypeWithDesign } from './accessDesigns.js';
import { hostApp, hostModelOverrideWith } from './hostApp.js';
import type { HostObjectModel } from '../../../xlide_vscode/src/analyzer';
import type { ModulePayload } from './protocol';

type SharedProjectIndex = ReturnType<typeof buildVbaProjectIndex>;

const WORKBOOK = 'Excel.Workbook';
const WORKSHEET = 'Excel.Worksheet';
const CHART = 'Excel.Chart';
const WORD_DOCUMENT = 'Word.Document';

export interface ModuleEntry {
    name: string;
    type: string;
    documentType?: EventHandlerDocumentType;
    /** The class a design makes the module: `Access.Form` behind an Access form (#240). */
    designerClass?: string;
    source: string;
}

/** The live module a request is about: its text as the editor shows it right now. */
export interface LiveModuleRequest {
    projectId?: string;
    moduleName: string;
    source: string;
    moduleType?: string;
    documentType?: string;
    /**
     * The applications this project's type library references bring in, as host tokens.
     *
     * Per request rather than process state, unlike the host itself: the engine serves several
     * projects and each one references what it references. It rides the seed, so it can only
     * change when the seeded module array is replaced, which is what the context cache below
     * is keyed on, so a cached context can never be a stale answer about these.
     */
    referencedHosts?: readonly string[];
    /** Project conditional compilation arguments (`#If` flags), mirrored from the seed. */
    conditionalConstants?: string;
    /** Surfaces of other VBA projects referenced by this project (#207). */
    referencedProjectSurfaces?: readonly ReferencedProjectSurface[];
    /** Resolution order for referenced libraries and host models. */
    referencedLookupOrder?: ReferencedLookupOrder;
    /** Cache token that changes whenever any referenced project surface changes. */
    referencedProjectsToken?: string;
}

export interface AssembledContext {
    entries: ModuleEntry[];
    current: ModuleEntry;
    moduleKind: ReturnType<typeof moduleKindFromType>;
    /** Lowercased document code name -> qualified host type, for receiver resolution. */
    codeNames: Record<string, string>;
    /** Document module names, for identifier lists. */
    codeNameList: string[];
    meType?: string;
    meProjectType?: string;
    /** The class an Access design makes the module (#240); absent everywhere else. */
    designerClass?: string;
    /**
     * The host's own object model, when the host is not Excel: Word's in Word, the empty model
     * in a host the registry does not know, and undefined in Excel so every resolver's
     * `?? getExcelObjectModel()` default keeps the behavior Excel always had.
     */
    hostModel?: HostObjectModel;
    /** A form's controls, host-supplied: the analyzer's implicit members (xlide_vscode#17). */
    implicitMembers?: readonly { name: string; type: string; eventClass?: string }[];
    projectClassMembers?: MemberCompletionContext['projectClassMembers'];
    projectProcedures?: IdentifierCompletionContext['projectProcedures'];
    projectSymbols?: IdentifierCompletionContext['projectSymbols'];
    projectTypes?: VbaProjectAnalysisOptions['projectTypes'];
    referencedProjectSurfaces?: readonly ReferencedProjectSurface[];
    referencedLookupOrder?: ReferencedLookupOrder;
}

/**
 * Assembled contexts by seeded-module set and module. The seeded array is replaced whole when a
 * project reseeds, so its identity is the cache key: a hit means the project facts describe the
 * sources the engine holds, and a reseed invalidates everything at once by changing the key.
 *
 * What is cached is built from the seeded copy of the requested module, not its live text. The
 * live text still drives every resolver directly; only the cross-module facts lag until the
 * next write-back, which is the same bargain the editor extension strikes - and what turns the
 * per-keystroke cost of a completion from indexing the whole project into scanning one module.
 */
const contextCache = new WeakMap<readonly ModulePayload[], Map<string, AssembledContext>>();

/*
 * ONE PROJECT INDEX PER SEED, shared by every module's context build.
 *
 * The index used to be rebuilt inside buildContext, once per MODULE per seed, and the analyzer's
 * parse cache holds eight entries - so past eight modules each rebuild evicted every entry as it
 * walked and the NEXT module's build re-parsed the project from scratch. Measured on a twelve
 * 500-line-module project: the first completion in each module cost a median 11ms against 2.6ms
 * warm, 161ms for the first walk across the modules, and every reseed - every write-back that
 * changed text - made all of it cold again (2026-08-12, the audit's C13).
 *
 * Sharing is sound because the per-module builds were near-identical by construction: the
 * override buildContext passed carried the SEEDED source on purpose ("a cache must not embalm
 * whichever keystroke happened to build it"), so the only per-module difference was the current
 * module's own kind spelling - and a module's own contribution is excluded from its own external
 * context anyway (externalProjectProcedures is the point). The per-module HALF of the work,
 * projectEditorSymbolContextForModule, still runs per module below.
 *
 * `null` is remembered too: an index that will not build should not be re-attempted per module,
 * and the conservative empty surfaces are the same answer the old catch produced.
 *
 * The dispatcher's fingerprint index is deliberately NOT taken from here: it builds with
 * ignoreInvalidModules OFF so a project holding one unparseable module reads as "unknown, never
 * reused" rather than as a fingerprint over the valid remainder, and that difference is
 * load-bearing for freshness.
 */
const projectIndexCache = new WeakMap<
    readonly ModulePayload[],
    Map<string, SharedProjectIndex | null>
>();

interface IncrementalProjectIndex {
    inputs: VbaProjectModuleInput[];
    constantsKey: string;
    index: SharedProjectIndex;
}

const incrementalIndexByProject = new Map<string, IncrementalProjectIndex>();

/** Releases the retained incremental context index when a project closes. */
export function forgetModuleContextProject(projectId: string): void {
    incrementalIndexByProject.delete(projectId);
}

export interface ImplicitMemberItem {
    name: string;
    type: string;
    eventClass?: string;
    array?: boolean;
    listStartsEmpty?: boolean;
    pages?: readonly string[];
}

export function sameImplicitMembers(
    before: readonly ImplicitMemberItem[] | undefined,
    after: readonly ImplicitMemberItem[] | undefined,
): boolean {
    if (before === after) {
        return true;
    }
    if (!before || !after || before.length !== after.length) {
        return false;
    }
    for (let i = 0; i < before.length; i += 1) {
        const a = before[i]!;
        const b = after[i]!;
        if (
            a.name !== b.name ||
            a.type !== b.type ||
            a.eventClass !== b.eventClass ||
            a.array !== b.array ||
            a.listStartsEmpty !== b.listStartsEmpty
        ) {
            return false;
        }
        if (a.pages !== b.pages) {
            if (!a.pages || !b.pages || a.pages.length !== b.pages.length) {
                return false;
            }
            for (let j = 0; j < a.pages.length; j += 1) {
                if (a.pages[j] !== b.pages[j]) {
                    return false;
                }
            }
        }
    }
    return true;
}

function sameContextInput(a: VbaProjectModuleInput, b: VbaProjectModuleInput): boolean {
    if (
        a.source !== b.source ||
        a.moduleName !== b.moduleName ||
        a.type !== b.type ||
        a.moduleKind !== b.moduleKind ||
        a.documentType !== b.documentType ||
        a.predeclaredId !== b.predeclaredId ||
        a.designerClass !== b.designerClass
    ) {
        return false;
    }

    return sameImplicitMembers(
        a.implicitMembers as readonly ImplicitMemberItem[] | undefined,
        b.implicitMembers as readonly ImplicitMemberItem[] | undefined,
    );
}

const modulesByLowerNameCache = new WeakMap<
    readonly ModulePayload[],
    ReadonlyMap<string, ModulePayload>
>();

/** Builds (or returns the cached) O(1) lowercased-name lookup map for a seeded module list. */
export function indexModulesByLowerName(
    seeded: readonly ModulePayload[],
): ReadonlyMap<string, ModulePayload> {
    let byName = modulesByLowerNameCache.get(seeded);
    if (!byName) {
        const built = new Map<string, ModulePayload>();
        for (const module of seeded) {
            built.set(module.moduleName.toLowerCase(), module);
        }
        modulesByLowerNameCache.set(seeded, built);
        byName = built;
    }
    return byName;
}

export type SeededModuleLookup =
    ReadonlyMap<string, ModulePayload> | readonly ModulePayload[] | undefined;

export function seededModuleOf(
    source: SeededModuleLookup,
    moduleName: string,
): ModulePayload | undefined {
    if (source === undefined) {
        return undefined;
    }
    const map = Array.isArray(source)
        ? indexModulesByLowerName(source)
        : (source as ReadonlyMap<string, ModulePayload>);
    return map.get(moduleName.toLowerCase());
}

/** The seeded module's designer members (`[]` when vouched-for empty, `undefined` when unvouched). */
export function seededMembersOf(
    source: SeededModuleLookup,
    moduleName: string,
): ModulePayload['implicitMembers'] {
    return seededModuleOf(source, moduleName)?.implicitMembers;
}

/** What a module was seeded as: its resolved type and optional Access `designerClass` (#240). */
export function seededDesignOf(
    source: SeededModuleLookup,
    moduleName: string,
): { type?: string; designerClass?: string } {
    const module = seededModuleOf(source, moduleName);
    return { type: module?.type, designerClass: module?.designerClass ?? undefined };
}

/** The document type a module was seeded with (`worksheet`, `chart`, or `workbook`). */
export function seededDocumentTypeOf(
    source: SeededModuleLookup,
    moduleName: string,
): string | undefined {
    return seededModuleOf(source, moduleName)?.documentType;
}

/** The seeded module's source text, when held. */
export function seededSourceOf(source: SeededModuleLookup, moduleName: string): string | undefined {
    return seededModuleOf(source, moduleName)?.source;
}

/** The seeded module's canonical casing, falling back to `moduleName` when unseeded. */
export function canonicalModuleName(source: SeededModuleLookup, moduleName: string): string {
    return seededModuleOf(source, moduleName)?.moduleName ?? moduleName;
}

function sharedProjectIndex(
    seeded: readonly ModulePayload[],
    conditionalConstants?: string,
    projectId?: string,
): SharedProjectIndex | null {
    const constantsKey = conditionalConstants ?? '';
    let byConstants = projectIndexCache.get(seeded);
    if (byConstants?.has(constantsKey)) {
        return byConstants.get(constantsKey) ?? null;
    }

    let built: SharedProjectIndex | null = null;
    try {
        // The host's facts about each module, translated once (see analyzerInput.ts). What rides
        // along matters here as much as the source: a form's designer-declared controls, so that
        // ANOTHER module's `EntryForm.NameBox` resolves off the form's member surface, and a
        // class's default-instance bit, so that `Ticket.ChangeTest` is offered against a
        // predeclared class and not against a plain one.
        const inputs: VbaProjectModuleInput[] = seeded.map(analyzerInputFor);
        const held = projectId ? incrementalIndexByProject.get(projectId) : undefined;
        if (
            held &&
            held.constantsKey === constantsKey &&
            held.inputs.length === inputs.length &&
            held.inputs.every((prev, at) => prev.moduleName === inputs[at]!.moduleName)
        ) {
            try {
                for (let at = 0; at < inputs.length; at += 1) {
                    if (!sameContextInput(held.inputs[at]!, inputs[at]!)) {
                        setVbaProjectModule(held.index, inputs[at]!);
                    }
                }
                held.inputs = inputs;
                built = held.index;
            } catch {
                incrementalIndexByProject.delete(projectId!);
                built = null;
            }
        }

        if (built === null) {
            const conditionalCompilation = conditionalConstants
                ? { projectConstants: parseProjectConditionalConstants(conditionalConstants) }
                : undefined;
            built = buildVbaProjectIndex(inputs, undefined, {
                ignoreInvalidModules: true,
                ...(conditionalCompilation ? { conditionalCompilation } : {}),
            });
            if (projectId && seeded.length > 0) {
                incrementalIndexByProject.set(projectId, { inputs, constantsKey, index: built });
            }
        }
    } catch {
        if (projectId) {
            incrementalIndexByProject.delete(projectId);
        }
        built = null;
    }

    if (!byConstants) {
        byConstants = new Map();
        projectIndexCache.set(seeded, byConstants);
    }
    byConstants.set(constantsKey, built);
    return built;
}

export function assembleContext(
    seeded: readonly ModulePayload[],
    request: LiveModuleRequest,
): AssembledContext {
    let byModule = contextCache.get(seeded);
    if (!byModule) {
        byModule = new Map();
        contextCache.set(seeded, byModule);
    }

    const hosts = request.referencedHosts ? request.referencedHosts.join(',') : '';
    const constants = request.conditionalConstants ?? '';
    const refToken = request.referencedProjectsToken ?? '';
    const refLibs = request.referencedLookupOrder?.libraries?.join(',') ?? '';
    const modulePrefix = `${request.moduleName.toLowerCase()}\0`;
    const key = `${modulePrefix}${request.moduleType ?? ''}\0${request.documentType ?? ''}\0${hosts}\0${constants}\0${refToken}\0${refLibs}`;
    const cached = byModule.get(key);
    if (cached) {
        return cached;
    }

    // Evict superseded refToken/option entries for this module so referenced-project reseeds do not grow byModule unboundedly.
    for (const existingKey of byModule.keys()) {
        if (existingKey.startsWith(modulePrefix)) {
            byModule.delete(existingKey);
        }
    }

    const assembled = buildContext(seeded, request);
    byModule.set(key, assembled);
    return assembled;
}

function buildContext(
    seeded: readonly ModulePayload[],
    request: LiveModuleRequest,
): AssembledContext {
    const byLowerName = indexModulesByLowerName(seeded);
    const wantedLower = request.moduleName.toLowerCase();
    const design = seededDesignOf(byLowerName, request.moduleName);
    const members = seededMembersOf(byLowerName, request.moduleName);

    // The live source replaces the seeded copy of the module being worked in; every other module
    // keeps its seeded text, which carries the project facts.
    const entries: ModuleEntry[] = [];
    for (const module of seeded) {
        if (module.moduleName.toLowerCase() === wantedLower) {
            continue;
        }
        entries.push({
            name: module.moduleName,
            type: module.type ?? 'standard',
            documentType: module.documentType as EventHandlerDocumentType | undefined,
            designerClass: module.designerClass ?? undefined,
            source: module.source,
        });
    }

    const current: ModuleEntry = {
        name: canonicalModuleName(byLowerName, request.moduleName),
        // The seed outranks the request for the code behind an Access design, which the host
        // can only call a document (accessDesigns.ts).
        type: moduleTypeWithDesign(request.moduleType, design.type) ?? 'standard',
        designerClass: design.designerClass,
        documentType: (request.documentType ??
            seededDocumentTypeOf(byLowerName, request.moduleName)) as
            EventHandlerDocumentType | undefined,
        // The seeded copy, deliberately: this entry only feeds the cached project facts, and a
        // cache must not embalm whichever keystroke happened to build it. Every resolver gets
        // the live text through its own parameters.
        source: seededSourceOf(byLowerName, request.moduleName) ?? request.source,
    };
    entries.push(current);

    const context: AssembledContext = {
        entries,
        current,
        moduleKind: moduleKindFromType(current.type),
        codeNames: codeNamesFor(entries),
        codeNameList: entries
            .filter((entry) => entry.type === 'document')
            .map((entry) => entry.name),
        meType: meTypeFor(current),
        meProjectType: meProjectTypeFor(current),
        designerClass: current.designerClass,
        hostModel: hostModelOverrideWith(request.referencedHosts),
        // From the SEEDED module, like every cross-module fact here: the designer facts ride
        // the seed, and a control set that changes without a reseed lags the same way the rest
        // of the project's facts do.
        implicitMembers: members && members.length > 0 ? members : undefined,
        ...(request.referencedProjectSurfaces?.length
            ? {
                  referencedProjectSurfaces: request.referencedProjectSurfaces,
                  referencedLookupOrder: request.referencedLookupOrder,
              }
            : {}),
    };

    // Project facts, from the ONE index this seed carries (see sharedProjectIndex above); only
    // the per-module symbol view is derived here. A project that will not index still answers:
    // members of host receivers and keywords need no index at all.
    try {
        const project = sharedProjectIndex(seeded, request.conditionalConstants, request.projectId);
        if (project) {
            const symbols = projectEditorSymbolContextForModule(project, current.name);
            context.projectClassMembers = symbols.analysisOptions.projectClassMembers;
            context.projectTypes = symbols.analysisOptions.projectTypes;
            context.projectProcedures = symbols.externalProjectProcedures;
            context.projectSymbols = symbols.externalProjectSymbols;
        }
    } catch {
        // Conservative surfaces beat none.
    }

    return context;
}

/** Maps a document module to the host type that `Me` denotes inside it. */
function meTypeFor(entry: ModuleEntry | undefined): string | undefined {
    if (!entry) {
        return undefined;
    }

    // An Access form or report is its own library's class, so `Me.` reaches RecordSource and
    // Requery as well as the design's controls. The extension's meTypeFor trusts the class the
    // design names in the same way, and before every other rule.
    if (entry.designerClass) {
        return entry.designerClass;
    }

    // A form's Me is the form: MSForms.UserForm plus the controls and the module's own code,
    // which the analyzer composes once BOTH me fields are set (the vbide issue #2 wiring
    // note). The controls alone are not enough.
    if (entry.type === 'userform') {
        return 'MSForms.UserForm';
    }

    if (entry.type !== 'document') {
        return undefined;
    }

    /*
     * THE HOST DECIDES WHAT A DOCUMENT MODULE IS, and only two hosts have an answer.
     *
     * The Excel types below ran in every Office application until 2026-08-18: the VBE is shared,
     * so in Word `ThisDocument` was told it was an Excel.Worksheet and offered a worksheet's
     * members (the owner, having run it there). First fix: silence outside Excel. Now, with the
     * analyzer's host models (xlide_vscode 4.0.0), Word's ThisDocument IS a Word.Document -
     * mirroring the extension's own meTypeFor, which is the authority on these rules:
     * PowerPoint has no document modules at all, Access's document surfaces are unmodelled, and
     * an unknown host still asserts nothing, because being confidently wrong is worse than
     * being silent.
     */
    const host = hostApp();

    if (host === 'word') {
        return WORD_DOCUMENT;
    }

    if (host !== 'excel') {
        return undefined;
    }

    switch (documentTypeFor(entry)) {
        case 'workbook':
            return WORKBOOK;
        case 'chart':
            return CHART;
        default:
            return WORKSHEET;
    }
}

function meProjectTypeFor(entry: ModuleEntry | undefined): string | undefined {
    if (
        !entry ||
        !['class', 'document', 'userform', 'accessform', 'accessreport'].includes(entry.type)
    ) {
        return undefined;
    }
    return entry.name;
}

function documentTypeFor(entry: ModuleEntry | undefined): EventHandlerDocumentType | undefined {
    if (!entry || entry.type !== 'document') {
        return undefined;
    }
    return eventHandlerDocumentTypeForContext({
        moduleName: entry.name,
        moduleKind: 'document',
        documentType: entry.documentType,
    });
}

function codeNamesFor(entries: ModuleEntry[]): Record<string, string> {
    const out: Record<string, string> = {};
    for (const entry of entries) {
        if (entry.type === 'document') {
            // The `?? WORKSHEET` this used to carry is what typed Word's ThisDocument as an Excel
            // worksheet: it applied to EVERY document module in every host. A code name with no
            // type is left out entirely now, so a receiver that cannot be typed resolves to
            // nothing rather than to the wrong application's members.
            const type = meTypeFor(entry);
            if (type !== undefined) {
                out[entry.name.toLowerCase()] = type;
            }
        }
    }
    return out;
}
