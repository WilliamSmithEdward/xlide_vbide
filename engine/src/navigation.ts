// Answers "where is this declared" and "where else is this used", across the modules of one
// workbook.
//
// The workbook is the boundary, not a setting. Two open workbooks can each hold a Module1 and a
// Recalculate, and they are unrelated: an answer that crossed from one to the other would send a
// developer to code that has nothing to do with what they clicked, and - once rename is built on
// these same spans - would edit it. Everything here is addressed by (project, module) already, so
// the boundary is the address rather than a rule applied on top of one.
//
// The resolution itself is the extension's, unchanged: a shared, vscode-free resolver that is
// scope- and shadow-aware, understands member access through a receiver, and knows that a bare
// call to an object module's member only binds inside that module.

import {
    ProjectIndex,
    collectProcedureLabels,
    collectTypeNameReferences,
    parseModule,
    parseProjectConditionalConstants,
    resolveProcedureLabelDefinitionAt,
    resolveTypeReferenceAt,
    type ProcedureNode,
} from '../../../xlide_vscode/src/analyzer';
import {
    collectSymbolReferences,
    projectClassMemberAtDefinition,
    sourceMemberDefinitionsAt,
} from '../../../xlide_vscode/src/vbaReferenceResolution';
import type { VbaModuleSymbols } from '../../../xlide_vscode/src/vbaSymbolIndex';
import {
    buildVbaProjectIndex,
    setVbaProjectModule,
} from '../../../xlide_vscode/src/vbaProjectAnalysis';
import { analyzerInputFor } from './analyzerInput.js';
import { engineUiT } from './engineI18n';
import {
    IDENTIFIER,
    RESERVED,
    applyOffsetEditsStrict,
    blankStringsAndComments,
    identifierAt,
    matchesProjectQualifier,
    precededByMemberOp,
    skipSpaceAndContinuationBackward,
    type OffsetEdit,
} from './refactorUtils';
import type { LocationPayload, ModulePayload } from './protocol';

/** One workbook as the resolvers want it: the index, the module list, and the map into it. */
export interface ProjectSymbols {
    project: ProjectIndex;
    modules: VbaModuleSymbols[];
    byModule: Map<string, VbaModuleSymbols>;
    projectName?: string;
}

/**
 * Assembles a workbook's symbols from the text the engine holds - live where a module is being
 * typed in, seeded elsewhere.
 *
 * Live rather than seeded, deliberately and unlike the completion context: an answer here is a
 * line number the surface will scroll to, and the surface shows the live text. Answering from the
 * text as of the last write-back would land the cursor a few lines out in any module with unsaved
 * edits, which is worse than not answering.
 */
function moduleSymbolOf(module: ModulePayload): VbaModuleSymbols {
    return {
        moduleName: module.moduleName,
        source: module.source,
        type: module.type,
        documentType: module.documentType as VbaModuleSymbols['documentType'],
        ...(module.implicitMembers !== undefined
            ? { implicitMembers: module.implicitMembers }
            : {}),
        ...(module.designerClass !== undefined ? { designerClass: module.designerClass } : {}),
        ...(module.predeclaredId !== undefined ? { predeclaredId: module.predeclaredId } : {}),
    };
}

export function assembleSymbols(
    modules: readonly ModulePayload[],
    conditionalConstants?: string,
    projectName?: string,
): ProjectSymbols {
    const entries: VbaModuleSymbols[] = modules.map(moduleSymbolOf);

    const conditionalCompilation = conditionalConstants
        ? { projectConstants: parseProjectConditionalConstants(conditionalConstants) }
        : undefined;
    const project = buildVbaProjectIndex(modules.map(analyzerInputFor), undefined, {
        ignoreInvalidModules: true,
        ...(conditionalCompilation ? { conditionalCompilation } : {}),
    });

    const byModule = new Map<string, VbaModuleSymbols>();
    for (const entry of entries) {
        byModule.set(entry.moduleName.toLowerCase(), entry);
    }

    return { project, modules: entries, byModule, ...(projectName ? { projectName } : {}) };
}

/**
 * Incrementally updates an existing workbook symbol index when only module contents changed and
 * the module list, order, and conditional compilation constants are unchanged. Returns a fresh
 * ProjectSymbols wrapper so reference caches keyed by wrapper identity invalidate automatically,
 * or null if an updated module could not be parsed cleanly and a full rebuild is needed.
 */
export function updateSymbols(
    previous: ProjectSymbols,
    modules: readonly ModulePayload[],
    changedIndices: readonly number[],
    projectName?: string,
): ProjectSymbols | null {
    try {
        for (const index of changedIndices) {
            const mod = modules[index];
            if (mod) {
                setVbaProjectModule(previous.project, analyzerInputFor(mod));
            }
        }
    } catch {
        return null;
    }

    const entries: VbaModuleSymbols[] = modules.map(moduleSymbolOf);
    const byModule = new Map<string, VbaModuleSymbols>();
    for (const entry of entries) {
        byModule.set(entry.moduleName.toLowerCase(), entry);
    }

    const resolvedProjectName = projectName ?? previous.projectName;
    return {
        project: previous.project,
        modules: entries,
        byModule,
        ...(resolvedProjectName ? { projectName: resolvedProjectName } : {}),
    };
}

/** Where the identifier at an offset is declared. Empty when nothing there resolves. */
export function definitionsFor(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
): LocationPayload[] {
    const { project, modules, byModule } = symbols;
    const current = byModule.get(moduleName.toLowerCase());

    // A GoTo label is resolved inside its own procedure and goes no further.
    const label = resolveProcedureLabelDefinitionAt(source, offset);
    if (label) {
        return [locationOf(byModule, moduleName, label.label.span)].filter(isLocation);
    }

    const word = identifierAt(source, offset);
    if (!word) {
        return [];
    }

    // A member reached through a receiver - Sheet1.Refresh, Me.Total, obj.Item - resolves to the
    // member's own declaration wherever it lives, which is what makes this cross-module at all.
    const members = sourceMemberDefinitionsAt(
        source,
        word.name,
        word.end,
        project,
        modules,
        moduleName,
        current?.type,
        current?.documentType,
    );

    if (members.length > 0) {
        return members
            .map((definition) => locationOf(byModule, definition.moduleName, definition.nameSpan))
            .filter(isLocation);
    }

    // `As Widget`, `New Widget`, and qualified `As Mod1.MyType` name a type rather than a value,
    // and the type's declaration is where the developer means to go. Member references already
    // returned above when they resolved.
    const qualifier = qualifierBefore(source, word.start);
    const reference = resolveTypeReferenceAt(source, offset, {
        projectTypes: project.visibleTypeNames(moduleName),
    });

    if (reference) {
        const found = project
            .resolveTypeDefinitions(moduleName, reference.name)
            .filter((definition) =>
                matchesProjectQualifier(
                    reference.qualifier,
                    definition.moduleName,
                    symbols.projectName,
                ),
            )
            .map((definition) =>
                definition.nameSpan
                    ? locationOf(byModule, definition.moduleName, definition.nameSpan)
                    : null,
            )
            .filter(isLocation);

        if (found.length > 0) {
            return found;
        }
    }

    const resolved = qualifier
        ? project.resolveQualifiedDefinition(qualifier, word.name)
        : project.resolveDefinition(moduleName, word.name, offset);

    return resolved
        .map((symbol) => locationOf(byModule, symbol.moduleName, symbol.nameSpan))
        .filter(isLocation);
}

type ReferenceCacheEntry = {
    moduleName: string;
    source: string;
    offset: number;
    includeDeclaration: boolean;
    found: LocationPayload[];
    ambiguous: LocationPayload[];
};

/** The reference lookups asked most recently, keyed per workbook's symbols: see referencesFor. */
const referencesHeldByProject = new WeakMap<ProjectSymbols, ReferenceCacheEntry[]>();

/** Releases cached reference results for a closed project so its ProjectSymbols can be GC'd. */
export function forgetReferencesFor(symbols: ProjectSymbols | undefined): void {
    if (symbols !== undefined) {
        referencesHeldByProject.delete(symbols);
    }
}

/** Enough for the questions one caret raises and a few carets back. */
const REFERENCES_HELD = 8;

/**
 * Every use of the identifier at an offset, across the workbook's modules.
 *
 * REMEMBERED by exactly what was asked. The lightbulb asks the same question twice for one caret
 * - Inline and Make-a-parameter both count a local's uses - and again each time the caret settles
 * there, and on a 63,000-line module one asking cost 80ms (profiled 2026-09-10). The dispatcher
 * hands out the same symbols object until some module's text moves, so keying a WeakMap by
 * ProjectSymbols keeps multiple open workbooks warm in split view without holding old workbooks
 * alive. Each caller gets its own copy of the rows.
 */
export function referencesFor(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
    includeDeclaration: boolean,
    excludeReturnAssignments = false,
): LocationPayload[] {
    const locations = referencesWithAmbiguous(
        symbols,
        moduleName,
        source,
        offset,
        includeDeclaration,
    ).references;
    return excludeReturnAssignments
        ? excludeSelfReturnSlotWrites(source, moduleName, offset, locations)
        : locations;
}

/**
 * Excludes VBA return-value slot assignments (`FuncName = ...`, `Set FuncName = ...`) inside the
 * declaring Function or Property Get's own body so CodeLens counts real callers (including
 * recursive reads) rather than counting every function as self-referenced (#614).
 */
function excludeSelfReturnSlotWrites(
    source: string,
    moduleName: string,
    offset: number,
    locations: LocationPayload[],
): LocationPayload[] {
    if (locations.length === 0) {
        return locations;
    }

    const parsed = parseModule(source);
    let declaring: ProcedureNode | undefined;
    let matchedNameSpan: { start: number; end: number } | undefined;

    for (const member of parsed.members) {
        if (
            member.kind !== 'Procedure' ||
            (member.procKind !== 'Function' && member.procKind !== 'PropertyGet')
        ) {
            continue;
        }
        if (
            member.nameSpan !== undefined &&
            offset >= member.nameSpan.start &&
            offset <= member.nameSpan.end
        ) {
            declaring = member;
            matchedNameSpan = member.nameSpan;
            break;
        }
        const alt = member.alternativeHeaders?.find(
            (header) =>
                header.nameSpan !== undefined &&
                offset >= header.nameSpan.start &&
                offset <= header.nameSpan.end,
        );
        if (alt?.nameSpan !== undefined) {
            declaring = member;
            matchedNameSpan = alt.nameSpan;
            break;
        }
    }

    if (!declaring || !matchedNameSpan) {
        return locations;
    }

    const starts = lineStarts(source);
    const declPos = toLineColumn(starts, matchedNameSpan.start);
    const startLine = toLineColumn(starts, declaring.span.start).line;
    const endLine = toLineColumn(starts, declaring.span.end).line;
    const modLower = moduleName.toLowerCase();

    return locations.filter(
        (loc) =>
            !(
                loc.kind === 'write' &&
                loc.module.toLowerCase() === modLower &&
                loc.line >= startLine &&
                loc.line <= endLine &&
                !(loc.line === declPos.line && loc.column === declPos.column)
            ),
    );
}

function referencesWithAmbiguous(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
    includeDeclaration: boolean,
): { references: LocationPayload[]; ambiguous: LocationPayload[] } {
    let referencesHeld = referencesHeldByProject.get(symbols);
    if (!referencesHeld) {
        referencesHeld = [];
        referencesHeldByProject.set(symbols, referencesHeld);
    }

    const held = referencesHeld.find(
        (one) =>
            one.offset === offset &&
            one.includeDeclaration === includeDeclaration &&
            one.moduleName === moduleName &&
            one.source === source,
    );

    const computed = held
        ? { references: held.found, ambiguous: held.ambiguous }
        : referencesForUncached(symbols, moduleName, source, offset, includeDeclaration);
    if (!held) {
        referencesHeld.unshift({
            moduleName,
            source,
            offset,
            includeDeclaration,
            found: computed.references,
            ambiguous: computed.ambiguous,
        });
        if (referencesHeld.length > REFERENCES_HELD) {
            referencesHeld.pop();
        }
    }

    return {
        references: computed.references.map((row) => ({ ...row })),
        ambiguous: computed.ambiguous.map((row) => ({ ...row })),
    };
}

function referencesForUncached(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
    includeDeclaration: boolean,
): { references: LocationPayload[]; ambiguous: LocationPayload[] } {
    const { project, modules, byModule } = symbols;
    const current = byModule.get(moduleName.toLowerCase());

    const word = identifierAt(source, offset);
    if (!word) {
        return { references: [], ambiguous: [] };
    }

    // A type reference takes precedence over bare value resolution, but only when the cursor is
    // not on a member - the unified resolver owns those, and it knows more than this does.
    const onMember =
        sourceMemberDefinitionsAt(
            source,
            word.name,
            word.end,
            project,
            modules,
            moduleName,
            current?.type,
            current?.documentType,
        ).length > 0 ||
        (projectClassMemberAtDefinition(project, moduleName, word.name, offset)?.definitions
            ?.length ?? 0) > 0;

    if (!onMember) {
        const reference = resolveTypeReferenceAt(source, offset, {
            projectTypes: project.visibleTypeNames(moduleName),
        });

        if (reference) {
            const defs = project
                .resolveTypeDefinitions(moduleName, reference.name)
                .filter((definition) =>
                    matchesProjectQualifier(
                        reference.qualifier,
                        definition.moduleName,
                        symbols.projectName,
                    ),
                );
            if (defs.length > 0) {
                return typeReferencesFor(symbols, reference.name, defs, includeDeclaration);
            }
        }

        // Cursor directly on a Type or Enum declaration's nameSpan: resolve both type-position
        // uses (`As Status`) and any value-position enum references (`Status.Active`).
        const declaredTypes = project
            .resolveTypeDefinitions(moduleName, word.name)
            .filter(
                (definition) =>
                    definition.kind !== 'class' &&
                    definition.moduleName.toLowerCase() === moduleName.toLowerCase() &&
                    definition.nameSpan !== undefined &&
                    offset >= definition.nameSpan.start &&
                    offset <= definition.nameSpan.end,
            );
        if (declaredTypes.length > 0) {
            return typeReferencesFor(symbols, word.name, declaredTypes, includeDeclaration);
        }
    }

    const found = collectSymbolReferences(
        byModule,
        project,
        modules,
        source,
        moduleName,
        current,
        word.name,
        word.end,
        offset,
        includeDeclaration,
    );

    if (!found.hasSymbol) {
        return { references: [], ambiguous: [] };
    }

    const toPayload = (span: {
        moduleName: string;
        line: number;
        column: number;
        length: number;
        kind?: LocationPayload['kind'];
    }): LocationPayload => ({
        module: canonicalName(byModule, span.moduleName),
        line: span.line + 1,
        column: span.column + 1,
        length: span.length,
        preview: lineAt(byModule.get(span.moduleName.toLowerCase())?.source, span.line),
        ...(span.kind !== undefined ? { kind: span.kind } : {}),
    });

    return {
        references: found.references.map(toPayload),
        ambiguous: found.ambiguous.map(toPayload),
    };
}

/**
 * Every module a rename rewrites, with its new text.
 *
 * Whole texts rather than edit lists: the add-in writes modules, and a module with no tab open
 * has no editor to apply edits to. The engine already holds every module's current text, so
 * producing the result costs nothing and leaves no arithmetic for two sides to get differently.
 */
export function renameFor(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
    newName: string,
): {
    modules: { module: string; source: string; replaced: number }[];
    oldName?: string;
    refused?: string;
    ambiguous?: LocationPayload[];
    module?: string;
} {
    const word = identifierAt(source, offset);
    if (!word) {
        return { modules: [], refused: engineUiT('ui.engine.rename.noSymbol') };
    }

    if (!IDENTIFIER.test(newName)) {
        return {
            modules: [],
            oldName: word.name,
            refused: engineUiT('ui.engine.refactor.invalidVbaName', { newName }),
        };
    }

    if (RESERVED.has(newName.toLowerCase())) {
        return {
            modules: [],
            oldName: word.name,
            refused: engineUiT('ui.engine.refactor.isVbaKeyword', { newName }),
        };
    }

    if (newName.toLowerCase() === word.name.toLowerCase()) {
        // Same name in different case is a recasing, which is a real edit and is allowed. The
        // same name in the same case is not.
        if (newName === word.name) {
            return {
                modules: [],
                oldName: word.name,
                refused: engineUiT('ui.engine.rename.alreadyNamed'),
            };
        }
    }

    if (isProcedureLabelAt(source, offset)) {
        return {
            modules: [],
            oldName: word.name,
            refused: engineUiT('ui.engine.rename.lineLabelsUnsupported'),
        };
    }

    // Anchored at the DECLARATION, wherever the developer started from.
    //
    // Starting from a call site and starting from the declaration must rename the same set, and
    // they did not: asked at `CleanModule.RunTotal`, the member resolver answered with every
    // module declaring a RunTotal, and the rename went through all of them - including a
    // BrokenModule.RunTotal that has nothing to do with it (the developer, 2026-08-06). Resolving
    // to the one declaration first and collecting from there makes every entry point agree, and
    // makes the entry point that was already correct the only one there is.
    const anchor = anchorFor(symbols, moduleName, source, offset);

    // A module's name is not a symbol. No declaration in any module's text holds it - it belongs
    // to the component - so the resolver finds nothing for `Helpers` in `Helpers.Recalc`, and
    // refusing there is exactly why renaming a module from code did nothing. If the word names a
    // module of this workbook, this IS a module rename, and it is the same operation the
    // explorer asks for; the add-in does the component half either way.
    //
    // BOTH halves are required, and asking the name alone was a bug: nothing there resolved, AND
    // the word stands where only a module can - before a dot, or after As, New or Implements.
    // A workbook with modules called Log, Config or Data has locals called Log, Config and Data,
    // and renaming one of those renamed the MODULE and left the local untouched (2026-08-07).
    const targetMod = symbols.byModule.get(word.name.toLowerCase());
    if ((!anchor.at || anchor.isModuleRoot) && !anchor.ambiguous && targetMod) {
        const typePos = namesAType(source, word.start, symbols);
        const isQualifiedModule =
            !precededByMemberOp(source, word.start) && qualifies(source, word.end);
        const isTypeModule =
            typePos !== null &&
            isModuleTypeReference(symbols, moduleName, word.name, targetMod, typePos);
        const isBarePredeclared =
            targetMod.predeclaredId === true &&
            !precededByMemberOp(source, word.start) &&
            !followedByNamedArgAssign(source, word.end) &&
            !isNonValueDeclarationAt(source, word.start) &&
            symbols.project.resolveDefinition(moduleName, word.name, word.start).length === 0;
        if (anchor.isModuleRoot || isQualifiedModule || isTypeModule || isBarePredeclared) {
            const renamed = renameModuleFor(symbols, word.name, newName);
            return {
                ...renamed,
                oldName: word.name,
                module: renamed.refused ? undefined : word.name,
            };
        }
    }

    if (anchor.ambiguous) {
        return { modules: [], oldName: word.name, refused: anchor.ambiguous };
    }

    // The new name must not already mean something where the old one does. Skip this check for a
    // recasing (same letters, different case), because case-insensitive resolution finds the
    // symbol being renamed itself.
    if (newName.toLowerCase() !== word.name.toLowerCase()) {
        const checkModule = anchor.at?.module ?? moduleName;
        const checkSource = anchor.at?.source ?? source;
        const checkOffset = anchor.at?.offset ?? offset;
        const collision = renameCollisionAt(
            symbols,
            checkModule,
            checkSource,
            checkOffset,
            newName,
        );
        if (collision) {
            return { modules: [], oldName: word.name, refused: collision };
        }
    }

    const { references: sites, ambiguous } = anchor.at
        ? referencesWithAmbiguous(
              symbols,
              anchor.at.module,
              anchor.at.source,
              anchor.at.offset,
              true,
          )
        : referencesWithAmbiguous(symbols, moduleName, source, offset, true);

    if (sites.length === 0) {
        return {
            modules: [],
            oldName: word.name,
            refused: engineUiT('ui.engine.rename.couldNotResolve', { name: word.name }),
        };
    }

    const byModule = new Map<string, LocationPayload[]>();
    for (const site of sites) {
        const key = site.module.toLowerCase();
        const held = byModule.get(key);
        if (held) {
            held.push(site);
        } else {
            byModule.set(key, [site]);
        }
    }

    const out: { module: string; source: string; replaced: number }[] = [];

    for (const [key, locations] of byModule) {
        const module = symbols.byModule.get(key);
        if (!module) {
            // A site in a module the assembly does not hold cannot be rewritten, and a rename
            // that silently skips a module is the failure this whole feature exists to avoid.
            return {
                modules: [],
                oldName: word.name,
                refused: engineUiT('ui.engine.rename.couldNotReadModule', {
                    module: locations[0].module,
                }),
            };
        }

        const rewritten = replaceAll(module.source, locations, newName, word.name);
        if (rewritten === null) {
            return {
                modules: [],
                oldName: word.name,
                refused: engineUiT('ui.engine.rename.moduleChanged', {
                    module: module.moduleName,
                }),
            };
        }

        out.push({ module: module.moduleName, source: rewritten, replaced: locations.length });
    }

    return { modules: out, oldName: word.name, ambiguous };
}

/**
 * Every module a MODULE rename rewrites, with its new text.
 *
 * A module's name is not in its own text - it belongs to the component - so this rewrites what
 * OTHER modules say about it. The component itself is renamed by the add-in, which owns the
 * object model; this only works out what the code has to say afterwards.
 *
 * What counts as a mention is deliberately narrow. Matching the bare word everywhere would
 * rewrite it inside string literals, where "CleanModule" may be data rather than a reference.
 * Only two forms are references:
 *
 *   - a qualifier, `OldName.Something`, which is how any module's members are reached
 *   - a type, `As OldName` or `New OldName`, which only a class or a document can be
 *
 * Both are checked against the characters either side rather than parsed, because the whole
 * project has to be scanned and the two shapes are unambiguous.
 */
export function renameModuleFor(
    symbols: ProjectSymbols,
    oldName: string,
    newName: string,
): { modules: { module: string; source: string; replaced: number }[]; refused?: string } {
    if (!IDENTIFIER.test(newName)) {
        return {
            modules: [],
            refused: engineUiT('ui.engine.refactor.invalidVbaName', { newName }),
        };
    }

    if (RESERVED.has(newName.toLowerCase())) {
        return { modules: [], refused: engineUiT('ui.engine.refactor.isVbaKeyword', { newName }) };
    }

    if (newName === oldName) {
        return { modules: [], refused: engineUiT('ui.engine.rename.alreadyNamed') };
    }

    if (!symbols.byModule.has(oldName.toLowerCase())) {
        return {
            modules: [],
            refused: engineUiT('ui.engine.rename.notWorkbookModule', { oldName }),
        };
    }

    // A workbook cannot hold two components of one name, and the host would refuse the rename
    // halfway through - after the code had been rewritten to call something that cannot exist.
    if (
        newName.toLowerCase() !== oldName.toLowerCase() &&
        symbols.byModule.has(newName.toLowerCase())
    ) {
        return {
            modules: [],
            refused: engineUiT('ui.engine.refactor.workbookHasModule', { newName }),
        };
    }

    const out: { module: string; source: string; replaced: number }[] = [];

    for (const module of symbols.modules) {
        const sites = mentionsOfModule(symbols, module.moduleName, module.source, oldName);
        if (sites.length === 0) {
            continue;
        }

        // A procedure of that name SHADOWS the module for a qualified call into it. Measured
        // against a live host (2026-08-07): with a module `Aides` and a caller saying
        // `Aides.Ping`, adding a `Public Sub Aides()` to the caller turns the call into a runtime
        // failure, and removing it again fixes it. A bare `Aides` is unaffected - VBA takes the
        // procedure - which is why this refuses only where a QUALIFIED mention would land.
        if (
            sites.some((site) => site.qualified) &&
            symbols.project.visibleProcedureNames(module.moduleName).has(newName.toLowerCase())
        ) {
            return {
                modules: [],
                refused: engineUiT('ui.engine.rename.shadowsModuleCalls', {
                    module: module.moduleName,
                    newName,
                }),
            };
        }

        const rewritten = replaceSpans(module.source, sites, newName);
        if (rewritten === null) {
            return {
                modules: [],
                refused: engineUiT('ui.engine.rename.moduleChanged', {
                    module: module.moduleName,
                }),
            };
        }

        out.push({ module: module.moduleName, source: rewritten, replaced: sites.length });
    }

    return { modules: out };
}

/**
 * Where a module's name is used as a qualifier, as a type, or as an implemented interface.
 *
 * Each site says which it is, because only a QUALIFIER can be shadowed by a procedure of the same
 * name - a type position cannot, and the difference decides whether a rename is safe.
 */
function mentionsOfModule(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    name: string,
): { start: number; length: number; qualified: boolean }[] {
    const wanted = name.toLowerCase();
    const out: { start: number; length: number; qualified: boolean }[] = [];

    // Match directly against `source` with a case-insensitive regex rather than indexing
    // `source.toLowerCase()` so UTF-16 code-unit offsets never drift on characters whose
    // lowercasing changes length (e.g. U+0130), and skip allocating `codePositions(source)`
    // completely for modules that never mention `name`.
    const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const matcher = new RegExp(escaped, 'gi');
    const hits: number[] = [];
    for (let m = matcher.exec(source); m !== null; m = matcher.exec(source)) {
        hits.push(m.index);
        if (m[0].length === 0) {
            matcher.lastIndex += 1;
        }
    }
    if (hits.length === 0) {
        return out;
    }

    // A class that implements an interface names each implemented member `Interface_Member`.
    // That prefix is part of the contract, not a coincidence: rename the interface and leave the
    // prefix behind and the class no longer implements anything, which the compiler notices and
    // the developer did not ask for. Query the parsed index (respecting comments and #If arms)
    // and collect the exact implemented procedure names so unrelated variables starting with
    // `Interface_` are left alone.
    const implementsIt = symbols.project.moduleImplementsList(moduleName).some((iface) => {
        const lower = iface.toLowerCase();
        return lower === wanted || lower.endsWith(`.${wanted}`);
    });
    const implementedProcedures = implementsIt
        ? implementedProcedureNames(source, wanted)
        : undefined;

    // Only code counts. A module's name in a string is data, and in a comment it is prose, and
    // prose ends in a full stop, which made `IShape.` read as a qualified reference and rewrote
    // one word of a sentence while leaving the two beside it (found by the fixture, 2026-08-06).
    const inCode = codePositions(source);
    const targetModule = symbols.byModule.get(wanted);
    const hasDefaultInstance = hasDefaultInstanceModule(targetModule);

    for (const at of hits) {
        if (!inCode[at] || isIdentifierChar(source[at - 1])) {
            continue;
        }

        const after = source[at + name.length];

        if (after === '_') {
            if (implementedProcedures && implementedProcedures.size > 0) {
                let end = at + name.length + 1;
                while (end < source.length && isIdentifierChar(source[end])) {
                    end++;
                }
                const fullName = source.slice(at, end).toLowerCase();
                if (implementedProcedures.has(fullName)) {
                    const qual = qualifierBefore(source, at);
                    if (!precededByMemberOp(source, at) || qual?.toLowerCase() === 'me') {
                        out.push({ start: at, length: name.length, qualified: false });
                    }
                }
            }
            continue;
        }

        if (isIdentifierChar(after)) {
            continue;
        }

        if (qualifies(source, at + name.length)) {
            // A member access (`order.Data.Value` or `.Data.Value` inside `With`) or a local/module
            // symbol shadowing the module name (`Dim Data As Record`) is not a module qualifier.
            if (precededByMemberOp(source, at)) {
                continue;
            }
            const bound = symbols.project.resolveDefinition(moduleName, name, at);
            if (bound.some((symbol) => symbol.kind !== 'module')) {
                continue;
            }
            out.push({ start: at, length: name.length, qualified: true });
        } else {
            const typePos = namesAType(source, at, symbols);
            if (
                typePos !== null &&
                isModuleTypeReference(symbols, moduleName, name, targetModule, typePos)
            ) {
                out.push({ start: at, length: name.length, qualified: false });
            } else if (
                hasDefaultInstance &&
                !precededByMemberOp(source, at) &&
                !followedByNamedArgAssign(source, at + name.length)
            ) {
                // Bare default-instance references (`Load UserForm1`, `Unload UserForm1`,
                // `Set ws = Sheet1`, `Set s = SingletonClass`). ProjectIndex.resolveDefinition
                // resolves document/userform modules to a `module` symbol, whereas unshadowed
                // references to `predeclaredId === true` classes return an empty binding list.
                const bound = symbols.project.resolveDefinition(moduleName, name, at);
                if (bound.length > 0) {
                    if (
                        bound.every(
                            (symbol) =>
                                symbol.kind === 'module' &&
                                symbol.moduleName.toLowerCase() === wanted,
                        )
                    ) {
                        out.push({ start: at, length: name.length, qualified: false });
                    }
                } else if (
                    targetModule?.predeclaredId === true &&
                    !isNonValueDeclarationAt(source, at)
                ) {
                    out.push({ start: at, length: name.length, qualified: false });
                }
            }
        }
    }

    return out;
}

/**
 * Checks whether renaming the symbol anchored at `(moduleName, source, offset)` to `newName`
 * collides with an existing declaration in the relevant scope (sibling UDT fields for a TypeField,
 * visible definitions plus type/module names for Type/Enum and module-level declarations).
 */
function renameCollisionAt(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
    newName: string,
): string | undefined {
    const newLower = newName.toLowerCase();
    const parsed = parseModule(source);
    let isModuleOrTypeDecl = false;

    for (const member of parsed.members) {
        if (member.kind === 'Type') {
            if (
                member.nameSpan &&
                offset >= member.nameSpan.start &&
                offset <= member.nameSpan.end
            ) {
                isModuleOrTypeDecl = true;
                break;
            }
            for (const field of member.fields) {
                if (
                    field.nameSpan &&
                    offset >= field.nameSpan.start &&
                    offset <= field.nameSpan.end
                ) {
                    if (
                        member.fields.some(
                            (other) => other !== field && other.name.toLowerCase() === newLower,
                        )
                    ) {
                        return engineUiT('ui.engine.rename.alreadyFieldOf', {
                            newName,
                            typeName: member.name,
                        });
                    }
                    return undefined;
                }
            }
        } else if (member.kind === 'Enum') {
            if (
                member.nameSpan &&
                offset >= member.nameSpan.start &&
                offset <= member.nameSpan.end
            ) {
                isModuleOrTypeDecl = true;
                break;
            }
            for (const item of member.members) {
                if (item.nameSpan && offset >= item.nameSpan.start && offset <= item.nameSpan.end) {
                    isModuleOrTypeDecl = true;
                    break;
                }
            }
            if (isModuleOrTypeDecl) {
                break;
            }
        } else if (
            member.kind === 'Procedure' ||
            member.kind === 'Declare' ||
            member.kind === 'Event'
        ) {
            if (
                member.nameSpan &&
                offset >= member.nameSpan.start &&
                offset <= member.nameSpan.end
            ) {
                isModuleOrTypeDecl = true;
                break;
            }
        } else if (member.kind === 'VariableGroup') {
            if (
                member.declarations.some(
                    (decl) =>
                        decl.nameSpan &&
                        offset >= decl.nameSpan.start &&
                        offset <= decl.nameSpan.end,
                )
            ) {
                isModuleOrTypeDecl = true;
                break;
            }
        }
    }

    const taken = symbols.project.resolveDefinition(moduleName, newName, offset);
    if (taken.length > 0) {
        const where = taken[0].moduleName;
        return where && where.toLowerCase() !== moduleName.toLowerCase()
            ? engineUiT('ui.engine.rename.alreadyDeclaredInOther', { newName, where })
            : engineUiT('ui.engine.refactor.alreadyDeclaredHere', { newName });
    }

    if (isModuleOrTypeDecl) {
        const typeTaken = symbols.project.resolveTypeDefinitions(moduleName, newName);
        if (typeTaken.length > 0) {
            const where = typeTaken[0].moduleName;
            return where && where.toLowerCase() !== moduleName.toLowerCase()
                ? engineUiT('ui.engine.rename.alreadyTypeInOther', { newName, where })
                : engineUiT('ui.engine.rename.alreadyTypeHere', { newName });
        }
        if (symbols.byModule.has(newLower)) {
            return engineUiT('ui.engine.refactor.workbookHasModule', { newName });
        }
    }

    return undefined;
}

function implementedProcedureNames(source: string, interfaceLower: string): Set<string> {
    const names = new Set<string>();
    const prefix = `${interfaceLower}_`;
    const parsed = parseModule(source);
    for (const member of parsed.members) {
        if (member.kind !== 'Procedure') {
            continue;
        }
        const lower = member.name.toLowerCase();
        if (lower.startsWith(prefix)) {
            names.add(lower);
        }
    }
    return names;
}

function hasDefaultInstanceModule(module: VbaModuleSymbols | undefined): boolean {
    const type = (module?.type ?? '').toLowerCase();
    return (
        type === 'document' ||
        type === 'userform' ||
        type === 'accessform' ||
        type === 'accessreport' ||
        module?.predeclaredId === true
    );
}

function isObjectModule(module: VbaModuleSymbols | undefined): boolean {
    const type = (module?.type ?? '').toLowerCase();
    return (
        type === 'class' ||
        type === 'document' ||
        type === 'userform' ||
        type === 'accessform' ||
        type === 'accessreport'
    );
}

function followedByNamedArgAssign(source: string, end: number): boolean {
    let at = end;
    while (at < source.length && (source[at] === ' ' || source[at] === '\t')) {
        at += 1;
    }
    return source[at] === ':' && source[at + 1] === '=';
}

function isNonValueDeclarationAt(source: string, offset: number): boolean {
    if (isProcedureLabelAt(source, offset)) {
        return true;
    }
    const parsed = parseModule(source);
    for (const member of parsed.members) {
        if (offset < member.span.start || offset > member.span.end) {
            continue;
        }
        return (
            member.kind === 'Type' ||
            member.kind === 'Enum' ||
            member.kind === 'Attribute' ||
            member.kind === 'Option' ||
            member.kind === 'Declare' ||
            member.kind === 'Event'
        );
    }
    return false;
}

function isModuleTypeReference(
    symbols: ProjectSymbols,
    moduleName: string,
    targetName: string,
    targetModule: VbaModuleSymbols | undefined,
    typePos: { projectQualified: boolean; isImplements: boolean },
): boolean {
    if (!isObjectModule(targetModule)) {
        return false;
    }
    if (typePos.projectQualified || typePos.isImplements) {
        return true;
    }
    const wanted = targetName.toLowerCase();
    return symbols.project
        .resolveTypeDefinitions(moduleName, targetName)
        .some(
            (def) =>
                (def.kind === 'class' || def.kind === 'document' || def.kind === 'userform') &&
                def.moduleName.toLowerCase() === wanted,
        );
}

function logicalStatementStart(source: string, pos: number): number {
    let at = pos;
    while (at > 0) {
        const ch = source[at - 1];
        if (ch === ':') {
            if (source[at] === '=') {
                at -= 1;
                continue;
            }
            break;
        }
        if (ch === LINE_FEED || ch === CARRIAGE_RETURN) {
            const resumed = skipSpaceAndContinuationBackward(source, at);
            if (resumed < at) {
                at = resumed;
                continue;
            }
            break;
        }
        at -= 1;
    }
    return at;
}

const LINE_FEED = '\n';
const CARRIAGE_RETURN = '\r';

/**
 * Which offsets of a module are code, rather than inside a string or a comment.
 *
 * A line's comment starts at the first apostrophe that is not inside a string, or at a `REM` that
 * begins a statement; a string ends at its closing quote, doubled quotes being an escaped one
 * rather than the end. That is the whole of what has to be known here: enough to tell a reference
 * from a mention.
 */
function codePositions(source: string): boolean[] {
    const code = new Array<boolean>(source.length).fill(true);
    let inString = false;
    let inComment = false;

    // Where a statement begins: the start of the source, a new line, or a colon. REM is a comment
    // only there - `Dim REMainder` is a name, and treating it as one is the difference between
    // reading a module and mangling it.
    let statementStart = true;

    for (let at = 0; at < source.length; at++) {
        const character = source[at];

        if (character === LINE_FEED || character === CARRIAGE_RETURN) {
            inString = false;
            inComment = false;
            statementStart = true;
            continue;
        }

        if (inComment) {
            code[at] = false;
            continue;
        }

        if (!inString && statementStart && startsRem(source, at)) {
            inComment = true;
            code[at] = false;
            continue;
        }

        if (character !== ' ' && character !== '\t') {
            statementStart = character === ':';
        }

        if (inString) {
            code[at] = false;
            if (character === '"') {
                // A doubled quote is an escaped one and the string continues.
                if (source[at + 1] === '"') {
                    code[at + 1] = false;
                    at++;
                } else {
                    inString = false;
                }
            }
            continue;
        }

        if (character === '"') {
            inString = true;
            code[at] = false;
            continue;
        }

        if (character === "'") {
            inComment = true;
            code[at] = false;
        }
    }

    return code;
}

/**
 * Whether a `REM` comment starts here: the three letters, in any case, followed by something that
 * is not part of a name. `REM` alone on a line is an empty comment and counts; `REMark` is a name
 * and does not.
 */
function startsRem(source: string, at: number): boolean {
    if (source.slice(at, at + 3).toLowerCase() !== 'rem') {
        return false;
    }

    const after = source[at + 3];
    return after === undefined || !isIdentifierChar(after);
}

/**
 * Whether what follows is a dot, so the name was reaching for something inside the module.
 *
 * A line continuation counts as whitespace, because to VBA it is: `Helpers _` on one line and
 * `.Recalculate` on the next is one qualified call, and a rename that skipped over it left a
 * caller pointing at a module that no longer exists (2026-08-07).
 */
function qualifies(source: string, after: number): boolean {
    let at = after;

    for (;;) {
        while (source[at] === ' ' || source[at] === '\t') {
            at++;
        }

        if (source[at] !== '_') {
            break;
        }

        // An underscore is a continuation only at the end of its line; anywhere else it is part
        // of a name, and a name is not whitespace.
        let ahead = at + 1;
        while (source[ahead] === ' ' || source[ahead] === '\t') {
            ahead++;
        }

        if (source[ahead] === CARRIAGE_RETURN) {
            at = source[ahead + 1] === LINE_FEED ? ahead + 2 : ahead + 1;
        } else if (source[ahead] === LINE_FEED) {
            at = ahead + 1;
        } else {
            break;
        }
    }

    return source[at] === '.';
}

/**
 * Whether the name sits in a type position: after `As`, `New`, `Implements`, or `TypeOf <expr> Is`
 * (with optional current-project qualifier and line continuations). External library qualifiers
 * (`Excel.Range`), module qualifiers (`Types.Range`), and `Name`/`Open ... As` statements are excluded.
 */
function namesAType(
    source: string,
    start: number,
    symbols: ProjectSymbols,
): { projectQualified: boolean; isImplements: boolean } | null {
    let at = skipSpaceAndContinuationBackward(source, start);
    let projectQualified = false;

    // Allow an optional `ProjectName.` qualifier only when it names the current project and not a
    // module of the project or an external library (`Excel.Range`, `Types.Range`).
    if (at > 0 && source[at - 1] === '.') {
        const beforeDot = skipSpaceAndContinuationBackward(source, at - 1);
        let qualFrom = beforeDot;
        while (qualFrom > 0 && isIdentifierChar(source[qualFrom - 1])) {
            qualFrom--;
        }
        if (qualFrom === beforeDot) {
            return null;
        }
        const qualLower = source.slice(qualFrom, beforeDot).toLowerCase();
        const allowedProject = (symbols.projectName ?? 'VBAProject').toLowerCase();
        if (qualLower !== allowedProject || symbols.byModule.has(qualLower)) {
            return null;
        }
        projectQualified = true;
        at = skipSpaceAndContinuationBackward(source, qualFrom);
    }

    let from = at;
    while (from > 0 && isIdentifierChar(source[from - 1])) {
        from--;
    }

    const word = source.slice(from, at).toLowerCase();
    if (from >= at) {
        return null;
    }
    if (word === 'implements') {
        return { projectQualified, isImplements: true };
    }
    if (word === 'new') {
        return { projectQualified, isImplements: false };
    }
    if (word === 'as') {
        const stmtStart = logicalStatementStart(source, from);
        const prefix = blankStringsAndComments(source.slice(stmtStart, from));
        if (
            /^\s*(?:\d+[ \t]+)?(?:(?:If\b[\s\S]*?\bThen|Else)[ \t]+)?(?:Name|Open)\b/i.test(prefix)
        ) {
            return null;
        }
        return { projectQualified, isImplements: false };
    }
    if (word === 'is') {
        const stmtStart = logicalStatementStart(source, from);
        const prefix = blankStringsAndComments(source.slice(stmtStart, from));
        return /(?:^|[^\p{L}\p{M}\p{N}_])typeof(?=[^\p{L}\p{M}\p{N}_])/iu.test(prefix)
            ? { projectQualified, isImplements: false }
            : null;
    }
    return null;
}

/** One module's text with the named spans replaced in a single linear pass. */
function replaceSpans(
    source: string,
    spans: readonly { start: number; length: number }[],
    text: string,
): string | null {
    return applyOffsetEditsStrict(
        source,
        spans.map((span) => ({ start: span.start, end: span.start + span.length, text })),
    );
}

function isProcedureLabelAt(source: string, offset: number): boolean {
    if (resolveProcedureLabelDefinitionAt(source, offset)) {
        return true;
    }
    const parsed = parseModule(source);
    for (const member of parsed.members) {
        if (member.kind !== 'Procedure') {
            continue;
        }
        if (offset < member.span.start || offset > member.span.end) {
            continue;
        }
        for (const label of collectProcedureLabels(source, member).values()) {
            if (offset >= label.span.start && offset <= label.span.end) {
                return true;
            }
        }
        break;
    }
    return false;
}

function areSamePropertyAccessors(
    symbols: ProjectSymbols,
    declarations: readonly LocationPayload[],
): boolean {
    if (declarations.length < 2) {
        return false;
    }
    const modKey = declarations[0]!.module.toLowerCase();
    if (!declarations.every((one) => one.module.toLowerCase() === modKey)) {
        return false;
    }
    const home = symbols.byModule.get(modKey);
    const doc = symbols.project.documentSymbols(declarations[0]!.module);
    if (!home || !doc?.children) {
        return false;
    }

    const starts = lineStarts(home.source);
    const byStart = new Map<number, { kind: string; name: string }>();
    for (const child of doc.children) {
        if (
            child.kind === 'propertyGet' ||
            child.kind === 'propertyLet' ||
            child.kind === 'propertySet'
        ) {
            byStart.set(child.nameSpan.start, { kind: child.kind, name: child.name.toLowerCase() });
        }
    }

    let propertyName: string | undefined;
    for (const decl of declarations) {
        const lineOffset = starts[decl.line - 1];
        if (lineOffset === undefined) {
            return false;
        }
        const matched = byStart.get(lineOffset + decl.column - 1);
        if (!matched) {
            return false;
        }
        if (propertyName === undefined) {
            propertyName = matched.name;
        } else if (propertyName !== matched.name) {
            return false;
        }
    }

    return propertyName !== undefined;
}

/**
 * The declaration a rename should be anchored at, whichever site the developer asked from.
 *
 * One declaration is the answer. None means the symbol is a local, a parameter or something else
 * with no project-level declaration, and the caret's own position is the right anchor. More than
 * one means the name genuinely resolves to several procedures and nothing can prove which was
 * meant - except a property's Get/Let/Set accessors in one module, which are legs of one symbol.
 */
function anchorFor(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
): {
    at?: { module: string; source: string; offset: number };
    isModuleRoot?: boolean;
    ambiguous?: string;
} {
    const declarations = definitionsFor(symbols, moduleName, source, offset);

    if (declarations.length > 1 && !areSamePropertyAccessors(symbols, declarations)) {
        const where = [...new Set(declarations.map((one) => one.module))].sort();
        return {
            ambiguous:
                where.length > 1
                    ? engineUiT('ui.engine.rename.ambiguousMultipleModules', {
                          modules: where.join(', '),
                      })
                    : engineUiT('ui.engine.rename.ambiguousSingleModule'),
        };
    }

    const only = declarations[0];
    if (!only) {
        return {};
    }

    const home = symbols.byModule.get(only.module.toLowerCase());
    if (!home) {
        return {};
    }

    const starts = lineStarts(home.source);
    const line = starts[only.line - 1];
    if (line === undefined) {
        return {};
    }

    return {
        at: { module: home.moduleName, source: home.source, offset: line + only.column - 1 },
        isModuleRoot: only.length === 0 && only.line === 1 && only.column === 1,
    };
}

/**
 * One module's text with every named span replaced in a single linear pass. Refused outright if
 * any span is out of bounds, overlaps another span, or no longer holds the expected symbol name.
 */
function replaceAll(
    source: string,
    locations: readonly LocationPayload[],
    newName: string,
    expectedName?: string,
): string | null {
    const starts = lineStarts(source);
    const expectedLower = expectedName?.toLowerCase();
    const edits: OffsetEdit[] = [];

    for (const where of locations) {
        const line = starts[where.line - 1];
        if (line === undefined || where.length < 0) {
            return null;
        }
        const start = line + where.column - 1;
        const end = start + where.length;
        if (start < 0 || end > source.length) {
            return null;
        }
        if (
            expectedLower !== undefined &&
            source.slice(start, end).toLowerCase() !== expectedLower
        ) {
            return null;
        }
        edits.push({ start, end, text: newName });
    }

    return applyOffsetEditsStrict(source, edits);
}

/**
 * One line of a module, trimmed, for a results list. Empty when the module is not held.
 *
 * Sliced out between two line starts rather than by splitting the module: this runs once for
 * every reference a lookup finds, and splitting a 63,000-line module into an array for each of
 * them was a large share of what a lookup there cost (profiled 2026-09-10).
 */
function lineAt(source: string | undefined, line: number): string {
    if (source === undefined) {
        return '';
    }

    const starts = lineStarts(source);
    const from = starts[line];
    if (from === undefined) {
        return '';
    }

    const next = starts[line + 1];
    return source.slice(from, next === undefined ? source.length : next).trim();
}

/** Line starts for the texts asked about most recently: see lineStarts. */
const lineStartsHeld: { source: string; starts: number[] }[] = [];

/** Enough for the modules one request touches, and few enough that nothing old stays alive. */
const LINE_STARTS_HELD = 8;

/**
 * Where each line begins, counting the three line endings VBA modules turn up with.
 *
 * REMEMBERED for the few texts asked about most recently. The engine hands every request the
 * same string for an unchanged module, so the comparison is usually a pointer, and a lookup in a
 * large module asked for the starts once for every reference it found. The array is shared:
 * callers read it and never change it.
 */
export function lineStarts(source: string): number[] {
    for (let at = 0; at < lineStartsHeld.length; at += 1) {
        const held = lineStartsHeld[at] as { source: string; starts: number[] };
        if (held.source === source) {
            if (at > 0) {
                lineStartsHeld.splice(at, 1);
                lineStartsHeld.unshift(held);
            }

            return held.starts;
        }
    }

    const starts = countedLineStarts(source);
    lineStartsHeld.unshift({ source, starts });
    if (lineStartsHeld.length > LINE_STARTS_HELD) {
        lineStartsHeld.pop();
    }

    return starts;
}

function countedLineStarts(source: string): number[] {
    const starts = [0];
    for (let at = 0; at < source.length; at++) {
        const character = source[at];
        if (character === '\n') {
            starts.push(at + 1);
        } else if (character === '\r') {
            starts.push(source[at + 1] === '\n' ? at + 2 : at + 1);
            if (source[at + 1] === '\n') {
                at++;
            }
        }
    }
    return starts;
}

/**
 * A character offset as a one-based line and column, which is what an editor draws with.
 *
 * Binary search rather than a scan: a module with several hundred findings converts each of them
 * against the same index, and scanning from the top for each turns a linear pass into a quadratic
 * one.
 */
export function toLineColumn(
    starts: readonly number[],
    offset: number,
): { line: number; column: number } {
    if (starts.length === 0) {
        return { line: 1, column: 1 };
    }

    let low = 0;
    let high = starts.length - 1;

    while (low < high) {
        const middle = Math.ceil((low + high) / 2);
        if ((starts[middle] as number) <= offset) {
            low = middle;
        } else {
            high = middle - 1;
        }
    }

    return { line: low + 1, column: offset - (starts[low] as number) + 1 };
}

/**
 * Scope-aware type references across the workbook using the analyzer's own type-position scanner,
 * plus any value-position references (such as `EnumName.Member`) for non-class types.
 */
function typeReferencesFor(
    symbols: ProjectSymbols,
    typeName: string,
    definitions: readonly {
        kind: string;
        moduleName: string;
        name: string;
        nameSpan?: { start: number; end: number };
    }[],
    includeDeclaration: boolean,
): { references: LocationPayload[]; ambiguous: LocationPayload[] } {
    const { project, modules, byModule } = symbols;
    const lower = typeName.toLowerCase();
    const keyOfDef = (def: {
        kind: string;
        moduleName: string;
        name: string;
        nameSpan?: { start: number; end: number };
    }): string =>
        `${def.kind}:${def.moduleName.toLowerCase()}:${def.name.toLowerCase()}:${def.nameSpan?.start ?? -1}`;
    const targetKeys = new Set(definitions.map(keyOfDef));

    const seen = new Set<string>();
    const out: LocationPayload[] = [];
    const push = (loc: LocationPayload | null): void => {
        if (!loc) {
            return;
        }
        const key = `${loc.module.toLowerCase()}:${loc.line}:${loc.column}`;
        if (!seen.has(key)) {
            seen.add(key);
            out.push(loc);
        }
    };

    if (includeDeclaration) {
        for (const def of definitions) {
            if (def.nameSpan && def.nameSpan.end > def.nameSpan.start) {
                push(locationOf(byModule, def.moduleName, def.nameSpan, true));
            }
        }
    }

    const nameFilter = new RegExp(lower.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i');
    for (const module of modules) {
        if (!nameFilter.test(module.source)) {
            continue;
        }

        for (const ref of collectTypeNameReferences(module.source)) {
            if (ref.name.toLowerCase() !== lower) {
                continue;
            }

            const visible = project
                .resolveTypeDefinitions(module.moduleName, ref.name)
                .filter((def) =>
                    matchesProjectQualifier(ref.qualifier, def.moduleName, symbols.projectName),
                );
            if (!visible.some((def) => targetKeys.has(keyOfDef(def)))) {
                continue;
            }

            push(locationOf(byModule, module.moduleName, ref.span, true));
        }
    }

    const ambiguous: LocationPayload[] = [];
    const seenAmbiguous = new Set<string>();
    for (const def of definitions) {
        if (def.kind === 'class' || !def.nameSpan || def.nameSpan.end <= def.nameSpan.start) {
            continue;
        }
        const home = byModule.get(def.moduleName.toLowerCase());
        if (!home) {
            continue;
        }
        const sym = collectSymbolReferences(
            byModule,
            project,
            modules,
            home.source,
            home.moduleName,
            home,
            def.name,
            def.nameSpan.end,
            def.nameSpan.start,
            includeDeclaration,
        );
        if (!sym.hasSymbol) {
            continue;
        }
        for (const span of sym.references) {
            push({
                module: canonicalName(byModule, span.moduleName),
                line: span.line + 1,
                column: span.column + 1,
                length: span.length,
                preview: lineAt(byModule.get(span.moduleName.toLowerCase())?.source, span.line),
                ...(span.kind !== undefined ? { kind: span.kind } : {}),
            });
        }
        for (const span of sym.ambiguous) {
            const loc: LocationPayload = {
                module: canonicalName(byModule, span.moduleName),
                line: span.line + 1,
                column: span.column + 1,
                length: span.length,
                preview: lineAt(byModule.get(span.moduleName.toLowerCase())?.source, span.line),
            };
            const key = `${loc.module.toLowerCase()}:${loc.line}:${loc.column}`;
            if (!seenAmbiguous.has(key)) {
                seenAmbiguous.add(key);
                ambiguous.push(loc);
            }
        }
    }

    return { references: out, ambiguous };
}

/**
 * The receiver an identifier is reached through, when it is written as one word and a dot. A
 * quoted module name - `'Sheet One'.Refresh` - is a name with spaces in it, which is why the
 * quotes are stripped rather than treated as the start of a string.
 */
function qualifierBefore(source: string, start: number): string | undefined {
    let at = start;
    while (at > 0 && (source[at - 1] === ' ' || source[at - 1] === '\t')) {
        at--;
    }

    if (at === 0 || source[at - 1] !== '.') {
        return undefined;
    }

    at--;
    while (at > 0 && (source[at - 1] === ' ' || source[at - 1] === '\t')) {
        at--;
    }

    if (source[at - 1] === "'") {
        const close = at - 1;
        const open = source.lastIndexOf("'", close - 1);
        return open >= 0 ? source.slice(open + 1, close) : undefined;
    }

    let from = at;
    while (from > 0 && isIdentifierChar(source[from - 1])) {
        from--;
    }

    return from < at ? source.slice(from, at) : undefined;
}

/*
 * The continuation half of VBA_IDENTIFIER_PATTERN: a letter, a combining mark, a digit or an
 * underscore. Thai and Devanagari build one letter from a base plus a mark, which is why marks
 * continue a name. The `u` flag is required, or \p{L} is read as a literal 'p{L}' and matches
 * nothing at all - silently, which is the way this kind of mistake usually arrives.
 *
 * Used by six boundary checks besides identifierAt: whether a match is a whole word, whether a
 * qualifier precedes a name, and so on. Fixing only the one that reads the name would have left a
 * non-ASCII name resolving and then failing its own word-boundary test, which is a worse state
 * than not resolving.
 *
 * Tests ONE UTF-16 code unit, because that is what its callers hand it while walking a string. An
 * astral letter is two, and each half tests false; identifierAt does not have that limit because
 * it matches over the line. No VBA project can hold an astral identifier on any Windows code page,
 * so this is a boundary worth naming rather than one worth engineering around.
 */
const IDENTIFIER_CHARACTER = /[\p{L}\p{M}\p{N}_]/u;

function isIdentifierChar(character: string | undefined): boolean {
    return character !== undefined && IDENTIFIER_CHARACTER.test(character);
}

function locationOf(
    byModule: Map<string, VbaModuleSymbols>,
    moduleName: string,
    span: { start: number; end: number },
    includePreview = false,
): LocationPayload | null {
    const module = byModule.get(moduleName.toLowerCase());
    if (!module) {
        return null;
    }

    const pos = toLineColumn(lineStarts(module.source), span.start);
    return {
        module: module.moduleName,
        line: pos.line,
        column: pos.column,
        length: span.end - span.start,
        ...(includePreview ? { preview: lineAt(module.source, pos.line - 1) } : {}),
    };
}

function canonicalName(byModule: Map<string, VbaModuleSymbols>, moduleName: string): string {
    return byModule.get(moduleName.toLowerCase())?.moduleName ?? moduleName;
}

function isLocation(value: LocationPayload | null): value is LocationPayload {
    return value !== null;
}
