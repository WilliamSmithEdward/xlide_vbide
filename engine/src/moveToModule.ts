/*
 * Move to Module: a procedure taken out of one standard module and put into another.
 *
 * THE MOVE IS THE EASY HALF. What decides whether it can happen at all is what the procedure
 * reaches for: a Private variable, Const, Type, Enum, Declare or procedure of the module it is
 * leaving is not reachable from anywhere else, so a procedure that touches one cannot go without
 * taking that with it - and deciding what else to drag along is a judgement, not a rewrite.
 *
 * A PUBLIC member of the old module is a different matter: VBA resolves an unqualified name across
 * the project, so a call to it keeps working from the new home. That is also why most call sites
 * need no editing at all. The ones that DO are the qualified ones - `Helpers.Recalc` names the
 * module, and the module is what changed - and those are rewritten wherever they are.
 *
 * `Option Private Module` turns every Public member of a module into a project-private one, so a
 * module carrying it makes the reasoning above false and the move is refused rather than reasoned
 * about differently.
 */

import { parseModule, type BodyNode, type ModuleNode, type ProcedureNode } from '../../../xlide_vscode/src/analyzer';
import { lineStarts, referencesFor, toLineColumn, type ProjectSymbols } from './navigation';
import { applyOffsetEdits, blankStringsAndComments, precededByMemberOp } from './refactorUtils';
import type { MoveToModuleResult } from './protocol';

export function moveToModuleOffered(
    symbolsWhenNeeded: ProjectSymbols | (() => ProjectSymbols),
    moduleName: string,
    source: string,
    offset: number,
    moduleType?: string,
): string | null {
    const leaving = leavingFrom(symbolsWhenNeeded, moduleName, source, offset, undefined, moduleType);
    if ('refused' in leaving) {
        return leaving.refused;
    }

    const { symbols, module, procedure } = leaving;
    let first: string | null = null;
    for (const held of symbols.modules) {
        if (held.moduleName.toLowerCase() === moduleName.toLowerCase()
            || !isStandard(symbols, held.moduleName)) {
            continue;
        }

        const arriving = arrivingAt(symbols, moduleName, source, module, procedure, held.moduleName);
        if (!('refused' in arriving)) {
            return null;
        }

        if (first === null) {
            first = arriving.refused;
        }
    }

    return first
        ?? `There is no other standard module in this project for '${procedure.name}' to move into.`;
}

export function moveToModuleFor(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
    targetName: string,
): MoveToModuleResult {
    const refuse = (why: string): MoveToModuleResult => ({ modules: [], refused: why });

    // WHAT THE PROCEDURE ITSELF DECIDES, then what the destination does. The first half needs no
    // destination at all, which is what lets the lightbulb ask it before one has been typed.
    const leaving = leavingFrom(symbols, moduleName, source, offset, targetName);
    if ('refused' in leaving) {
        return refuse(leaving.refused);
    }

    const { module, procedure } = leaving;
    const arriving = arrivingAt(symbols, moduleName, source, module, procedure, targetName);
    if ('refused' in arriving) {
        return refuse(arriving.refused);
    }

    const { targetSource } = arriving;

    /* ---- the three edits: out, in, and the qualified call sites ---------------------------------- */

    const eol = source.includes('\r\n') ? '\r\n' : '\n';
    const starts = lineStarts(source);
    const first = toLineColumn(starts, procedure.span.start).line;
    const last = toLineColumn(starts, Math.max(procedure.span.start, procedure.span.end - 1)).line;

    const from = starts[first - 1] as number;
    const to = last < starts.length ? (starts[last] as number) : source.length;

    // Any blank line the procedure was separated by goes with it, so the module it leaves does not
    // collect a gap for every move. Check up to 4 chars so CRLF blank lines (\r\n\r\n) match.
    let cutFrom = from;
    while (cutFrom >= 2) {
        const before = source.slice(Math.max(0, cutFrom - 4), cutFrom);
        if (before.endsWith('\r\n\r\n') || before.endsWith('\n\r\n')) {
            cutFrom -= 2;
        } else if (before.endsWith('\n\n') || before.endsWith('\r\n\n')) {
            cutFrom -= 1;
        } else {
            break;
        }
    }

    const qualified = requalifiedHits(symbols, moduleName, source, procedure, targetName, targetSource);
    const sourceKey = moduleName.toLowerCase();
    const targetKey = targetName.toLowerCase();
    const sourceOffsets = qualified.offsetsByModule.get(sourceKey) ?? [];
    const targetOffsets = qualified.offsetsByModule.get(targetKey) ?? [];

    let requalifiedCount = 0;

    // Rewrite qualified calls to the moved procedure inside the remaining parts of the source
    // module and inside the moved procedure itself, keeping offsets exact before slicing/joining.
    const beforeCut = applyQualifierEdits(
        source.slice(0, cutFrom),
        sourceOffsets.filter((at) => at < cutFrom),
        qualified.qualifierRe,
        targetName,
    );
    const afterCut = applyQualifierEdits(
        source.slice(to),
        sourceOffsets.filter((at) => at >= to).map((at) => at - to),
        qualified.qualifierRe,
        targetName,
    );
    const movedSlice = applyQualifierEdits(
        source.slice(from, to),
        sourceOffsets.filter((at) => at >= from && at < to).map((at) => at - from),
        qualified.qualifierRe,
        targetName,
    );
    const editedTarget = applyQualifierEdits(
        targetSource,
        targetOffsets,
        qualified.qualifierRe,
        targetName,
    );
    requalifiedCount += beforeCut.count + afterCut.count + movedSlice.count + editedTarget.count;

    const text = movedSlice.source.replace(/\s+$/, '');
    const without = beforeCut.source + afterCut.source;
    const targetEol = editedTarget.source.includes('\r\n') ? '\r\n' : eol;
    const tail = editedTarget.source.length === 0 || editedTarget.source.endsWith(targetEol) ? '' : targetEol;
    const withIt = `${editedTarget.source}${tail}${targetEol}${text.split(/\r\n|\r|\n/).join(targetEol)}${targetEol}`;

    const modules = [
        { module: moduleName, source: without },
        { module: targetName, source: withIt },
    ];

    for (const [key, offsets] of qualified.offsetsByModule) {
        if (key === sourceKey || key === targetKey) {
            continue;
        }

        const named = qualified.namesByKey.get(key) ?? key;
        const heldText = symbols.byModule.get(key)?.source;
        if (heldText === undefined) {
            continue;
        }

        const edited = applyQualifierEdits(heldText, offsets, qualified.qualifierRe, targetName);
        if (edited.count > 0) {
            requalifiedCount += edited.count;
            modules.push({ module: named, source: edited.source });
        }
    }

    return {
        modules,
        moved: procedure.name,
        from: moduleName,
        to: targetName,
        requalified: requalifiedCount,
    };
}

/** Said the same way whichever of the two modules carries it. */
const PRIVATE_MODULE = 'One of these modules declares Option Private Module, which changes what its Public members can reach from outside. This one has to be done by hand.';

/**
 * The half of a move the procedure decides on its own: a whole procedure at the caret, in a
 * standard module without Option Private Module, that is not an event handler and reaches for
 * nothing Private to the module it would leave. No destination changes any of it, so it is asked
 * first, and it is all the lightbulb has to ask about the procedure. `targetName`, when there is
 * one, only words the refusal.
 */
function leavingFrom(
    symbolsWhenNeeded: ProjectSymbols | (() => ProjectSymbols),
    moduleName: string,
    source: string,
    offset: number,
    targetName?: string,
    moduleType?: string,
): { symbols: ProjectSymbols; module: ModuleNode; procedure: ProcedureNode } | { refused: string } {
    // Reject non-standard modules before parsing or building project symbols when the caller knows
    // the module type, and reject out-of-procedure carets before building project symbols.
    if (moduleType !== undefined && !isStandardType(moduleType)) {
        return { refused: `'${moduleName}' is not a standard module, and a procedure in a class, form or document belongs to it. Only a standard module's procedures can move.` };
    }

    const module = parseModule(source);
    const procedure = module.members.find(
        (member): member is ProcedureNode => member.kind === 'Procedure'
            && member.span.start <= offset && member.span.end >= offset);

    if (!procedure) {
        return { refused: 'Put the caret inside the procedure to move.' };
    }

    if (!procedure.closed) {
        return { refused: `'${procedure.name}' has no closing End, so there is nothing whole to move.` };
    }

    if (hasPrivateModuleOption(module)) {
        return { refused: PRIVATE_MODULE };
    }

    // A Property Get/Let/Set pair shares one symbol name; moving only one accessor would split the
    // property across two modules.
    if (procedure.procKind === 'PropertyGet'
        || procedure.procKind === 'PropertyLet'
        || procedure.procKind === 'PropertySet') {
        const hasSiblingAccessor = module.members.some((member) => member !== procedure
            && member.kind === 'Procedure'
            && member.name.toLowerCase() === procedure.name.toLowerCase());
        if (hasSiblingAccessor) {
            return {
                refused: `'${procedure.name}' has sibling Property accessors in '${moduleName}'. Move all accessors together by hand so the property is not split across modules.`,
            };
        }
    }

    // What it reaches for that would not come with it.
    const kept = privateNamesOf(module, procedure);
    const mentioned = namesIn(source.slice(procedure.span.start, procedure.span.end));
    const stranded = [...kept.keys()].filter((one) => mentioned.has(one));

    if (stranded.length > 0) {
        const names = stranded.slice(0, 4).map((one) => `'${kept.get(one)}'`).join(', ');
        const more = stranded.length > 4 ? `, and ${stranded.length - 4} more` : '';
        const elsewhere = targetName ? `'${targetName}'` : 'any other module';
        return { refused: `'${procedure.name}' uses ${names}${more}, which ${stranded.length === 1 ? 'is' : 'are'} Private to '${moduleName}' and would not be reachable from ${elsewhere}.` };
    }

    // Build project symbols only after every local guard has passed.
    const symbols = typeof symbolsWhenNeeded === 'function' ? symbolsWhenNeeded() : symbolsWhenNeeded;

    // Standard modules both ways. A procedure in a class or a form is a MEMBER of that type -
    // moving it changes what the type can do, which is a design change rather than a relocation -
    // and a document module's procedures are the document's.
    if (!isStandard(symbols, moduleName)) {
        return { refused: `'${moduleName}' is not a standard module, and a procedure in a class, form or document belongs to it. Only a standard module's procedures can move.` };
    }

    // An event handler belongs to whatever raises the event, and its name is the binding.
    if (/^[\p{L}_][\p{L}\p{M}\p{N}_]*_[\p{L}_][\p{L}\p{M}\p{N}_]*$/u.test(procedure.name)
        && symbols.byModule.has(procedure.name.slice(0, procedure.name.indexOf('_')).toLowerCase())) {
        return { refused: `'${procedure.name}' reads as an event handler for '${procedure.name.slice(0, procedure.name.indexOf('_'))}', and a handler is bound to the thing that raises it.` };
    }

    // A Private procedure that still has callers in this module cannot leave without breaking them.
    if (procedure.modifiers.some((one) => /^private$/i.test(one ?? '')) && procedure.nameSpan) {
        const starts = lineStarts(source);
        const uses = referencesFor(symbols, moduleName, source, procedure.nameSpan.start, false);
        const hasExternalCallerInModule = uses.some((use) => {
            if (use.module.toLowerCase() !== moduleName.toLowerCase()) {
                return false;
            }
            const at = (starts[use.line - 1] ?? 0) + use.column - 1;
            return at < procedure.span.start || at >= procedure.span.end;
        });
        if (hasExternalCallerInModule) {
            const elsewhere = targetName ? `'${targetName}'` : 'another module';
            return {
                refused: `'${procedure.name}' is Private to '${moduleName}' and is called elsewhere in '${moduleName}', so moving it to ${elsewhere} would break those callers.`,
            };
        }
    }

    return { symbols, module, procedure };
}

/**
 * The half of a move the destination decides: that it is another module the project has, a
 * standard one without Option Private Module, with compatible Option/DefType directives, no name
 * collision, and no Private declaration that would shadow an identifier the procedure uses.
 */
function arrivingAt(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    sourceModule: ModuleNode,
    procedure: ProcedureNode,
    targetName: string,
): { targetSource: string } | { refused: string } {
    if (targetName.toLowerCase() === moduleName.toLowerCase()) {
        return { refused: `'${procedure.name}' is already in '${moduleName}'.` };
    }

    const target = symbols.byModule.get(targetName.toLowerCase());
    if (!target) {
        return { refused: `This project has no module called '${targetName}'.` };
    }

    if (!isStandard(symbols, targetName)) {
        return { refused: `'${targetName}' is not a standard module, so a procedure moved into it would become one of its members.` };
    }

    const targetSource = target.source ?? '';
    const targetModule = parseModule(targetSource);

    if (hasPrivateModuleOption(targetModule)) {
        return { refused: PRIVATE_MODULE };
    }

    const optionConflict = moduleOptionConflict(sourceModule, targetModule, moduleName, targetName);
    if (optionConflict) {
        return { refused: optionConflict };
    }

    const collision = targetDeclarationCollision(targetModule, procedure.name.toLowerCase());
    if (collision === 'procedure') {
        return { refused: `'${targetName}' already declares a procedure called '${procedure.name}'.` };
    }
    if (collision === 'declaration') {
        return { refused: `'${targetName}' already declares '${procedure.name}'.` };
    }

    // Refuse if any Private declaration in the target module would shadow a non-local identifier
    // referenced by the moved procedure, or if a Public declaration in the target module shares a
    // name with a Public declaration in the source module that the procedure references bare.
    const targetPrivates = privateNamesOf(targetModule);
    const targetPublics = publicNamesOf(targetModule);
    const sourcePublics = publicNamesOf(sourceModule, procedure);
    if (targetPrivates.size > 0 || (targetPublics.size > 0 && sourcePublics.size > 0)) {
        const localNames = localAndParamNamesOf(procedure);
        const usedBare = bareNamesIn(source.slice(procedure.span.start, procedure.span.end));
        const shadowedPrivate = [...targetPrivates.keys()]
            .filter((one) => !localNames.has(one) && usedBare.has(one));
        if (shadowedPrivate.length > 0) {
            const names = shadowedPrivate.slice(0, 4).map((one) => `'${targetPrivates.get(one)}'`).join(', ');
            const more = shadowedPrivate.length > 4 ? `, and ${shadowedPrivate.length - 4} more` : '';
            return {
                refused: `'${targetName}' declares Private ${names}${more}, which would shadow what '${procedure.name}' references.`,
            };
        }

        const shadowedPublic = [...targetPublics.keys()]
            .filter((one) => sourcePublics.has(one) && !localNames.has(one) && usedBare.has(one));
        if (shadowedPublic.length > 0) {
            const names = shadowedPublic.slice(0, 4).map((one) => `'${targetPublics.get(one)}'`).join(', ');
            const more = shadowedPublic.length > 4 ? `, and ${shadowedPublic.length - 4} more` : '';
            return {
                refused: `'${targetName}' declares Public ${names}${more}, which would shadow what '${procedure.name}' references.`,
            };
        }
    }

    return { targetSource };
}

function targetDeclarationCollision(module: ModuleNode, lower: string): 'procedure' | 'declaration' | null {
    for (const member of module.members) {
        switch (member.kind) {
            case 'Procedure':
                if (member.name.toLowerCase() === lower) {
                    return 'procedure';
                }
                break;
            case 'Type':
            case 'Declare':
            case 'Event':
                if (member.name.toLowerCase() === lower) {
                    return 'declaration';
                }
                break;
            case 'VariableGroup':
                if (member.declarations.some((one) => one.name.toLowerCase() === lower)) {
                    return 'declaration';
                }
                break;
            case 'Enum':
                if (member.name.toLowerCase() === lower
                    || member.members.some((item) => item.name.toLowerCase() === lower)) {
                    return 'declaration';
                }
                break;
            default:
                break;
        }
    }
    return null;
}

function isStandardType(type: string | undefined): boolean {
    const lower = (type ?? '').toLowerCase();
    return lower === '' || lower === 'standard' || lower === 'module';
}

/** Whether a module is a standard one, which is the only kind whose procedures can move. */
function isStandard(symbols: ProjectSymbols, moduleName: string): boolean {
    const held = symbols.byModule.get(moduleName.toLowerCase());
    return isStandardType(held?.type);
}

function hasPrivateModuleOption(module: ModuleNode): boolean {
    return module.members.some((member) => member.kind === 'Option'
        && /^private\s+module\b/i.test(member.optionText.trim()));
}

function moduleOptionsOf(module: ModuleNode): {
    explicit: boolean;
    base: 0 | 1;
    compare: 'binary' | 'text' | 'database';
    defTypes: Map<string, string>;
} {
    let explicit = false;
    let base: 0 | 1 = 0;
    let compare: 'binary' | 'text' | 'database' = 'binary';
    const defTypes = new Map<string, string>();

    for (const member of module.members) {
        if (member.kind === 'Option') {
            const text = member.optionText.trim().replace(/\s+/g, ' ').toLowerCase();
            if (text === 'explicit') {
                explicit = true;
            } else if (text === 'base 1') {
                base = 1;
            } else if (text === 'base 0') {
                base = 0;
            } else if (text === 'compare text') {
                compare = 'text';
            } else if (text === 'compare database') {
                compare = 'database';
            } else if (text === 'compare binary') {
                compare = 'binary';
            }
            continue;
        }

        if (member.kind === 'Statement') {
            const defMatch = /^\s*(Def(?:Bool|Byte|Int|LngLng|LngPtr|Lng|Cur|Sng|Dbl|Dec|Date|Str|Obj|Var))\s+(.+)$/i.exec(member.raw.trim());
            if (!defMatch) {
                continue;
            }
            const defKind = (defMatch[1] as string).toLowerCase();
            const spec = defMatch[2] as string;
            for (const part of spec.split(',')) {
                const rangeMatch = /^\s*([A-Za-z])(?:\s*-\s*([A-Za-z]))?\s*$/.exec(part);
                if (!rangeMatch) {
                    continue;
                }
                const from = (rangeMatch[1] as string).toLowerCase().charCodeAt(0);
                const to = (rangeMatch[2] ?? rangeMatch[1] as string).toLowerCase().charCodeAt(0);
                for (let ch = Math.min(from, to); ch <= Math.max(from, to); ch += 1) {
                    defTypes.set(String.fromCharCode(ch), defKind);
                }
            }
        }
    }

    return { explicit, base, compare, defTypes };
}

function sameDefTypes(a: ReadonlyMap<string, string>, b: ReadonlyMap<string, string>): boolean {
    if (a.size !== b.size) {
        return false;
    }
    for (const [letter, kind] of a) {
        if (b.get(letter) !== kind) {
            return false;
        }
    }
    return true;
}

function moduleOptionConflict(
    sourceModule: ModuleNode,
    targetModule: ModuleNode,
    sourceName: string,
    targetName: string,
): string | null {
    const src = moduleOptionsOf(sourceModule);
    const dst = moduleOptionsOf(targetModule);

    if (src.base !== dst.base) {
        return `'${sourceName}' uses Option Base ${src.base} while '${targetName}' uses Option Base ${dst.base}, which changes array bounds.`;
    }
    if (src.compare !== dst.compare) {
        return `'${sourceName}' uses Option Compare ${src.compare} while '${targetName}' uses Option Compare ${dst.compare}, which changes string comparisons.`;
    }
    if (!sameDefTypes(src.defTypes, dst.defTypes)) {
        return `'${sourceName}' and '${targetName}' declare different DefType rules, which changes implicit variable and parameter types.`;
    }
    if (!src.explicit && dst.explicit) {
        return `'${sourceName}' does not declare Option Explicit while '${targetName}' does, so moving a procedure there may introduce undeclared variable errors.`;
    }
    return null;
}

function localAndParamNamesOf(procedure: ProcedureNode): Set<string> {
    const names = new Set<string>([procedure.name.toLowerCase()]);
    for (const param of procedure.params) {
        names.add(param.name.toLowerCase());
    }
    const visit = (nodes: readonly BodyNode[]): void => {
        for (const node of nodes) {
            if (node.kind === 'VariableGroup') {
                for (const decl of node.declarations) {
                    names.add(decl.name.toLowerCase());
                }
            }
            const nested = (node as { body?: readonly BodyNode[] }).body;
            if (nested) {
                visit(nested);
            }
        }
    };
    visit(procedure.body);
    return names;
}

function bareNamesIn(text: string): Set<string> {
    const found = new Set<string>();
    const code = blanked(text);
    for (const match of code.matchAll(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu)) {
        const at = match.index ?? 0;
        if (!precededByMemberOp(code, at)) {
            found.add(match[0].toLowerCase());
        }
    }
    return found;
}

/**
 * Everything Private to this module that a moved procedure would leave behind (or that a target
 * module would shadow), by lowercase name.
 *
 * A Public member is not here, deliberately: VBA resolves an unqualified name across the project,
 * so the moved procedure goes on reaching it. What cannot survive the move is what nothing outside
 * this module can see.
 */
function privateNamesOf(module: ModuleNode, moving?: ProcedureNode): Map<string, string> {
    const names = new Map<string, string>();
    const isPrivate = (modifiers: readonly (string | undefined)[]): boolean =>
        modifiers.some((one) => /^private$/i.test(one ?? ''));

    for (const member of module.members) {
        switch (member.kind) {
            case 'Procedure':
                if (member !== moving && isPrivate(member.modifiers)) {
                    names.set(member.name.toLowerCase(), member.name);
                }
                break;

            case 'VariableGroup':
                // A module-level `Dim` is Private, and so is an unmarked one.
                if (!/^(public|global)$/i.test(member.modifier ?? '')) {
                    for (const one of member.declarations) {
                        names.set(one.name.toLowerCase(), one.name);
                    }
                }
                break;

            case 'Type':
                if (/^private$/i.test((member as { visibility?: string }).visibility ?? '')) {
                    names.set(member.name.toLowerCase(), member.name);
                }
                break;

            case 'Enum':
                if (/^private$/i.test((member as { visibility?: string }).visibility ?? '')) {
                    names.set(member.name.toLowerCase(), member.name);
                    for (const item of (member as { members?: readonly { name?: string }[] }).members ?? []) {
                        if (item.name) {
                            names.set(item.name.toLowerCase(), item.name);
                        }
                    }
                }
                break;

            case 'Declare':
                if (/^private$/i.test((member as { visibility?: string }).visibility ?? '')) {
                    names.set(member.name.toLowerCase(), member.name);
                }
                break;

            default:
                break;
        }
    }

    return names;
}

/** Public (non-Private) module-level declarations in a standard module, by lowercase name. */
function publicNamesOf(module: ModuleNode, moving?: ProcedureNode): Map<string, string> {
    const names = new Map<string, string>();
    const isPrivate = (modifiers: readonly (string | undefined)[]): boolean =>
        modifiers.some((one) => /^private$/i.test(one ?? ''));

    for (const member of module.members) {
        switch (member.kind) {
            case 'Procedure':
                if (member !== moving && !isPrivate(member.modifiers)) {
                    names.set(member.name.toLowerCase(), member.name);
                }
                break;

            case 'VariableGroup':
                if (/^(public|global)$/i.test(member.modifier ?? '')) {
                    for (const one of member.declarations) {
                        names.set(one.name.toLowerCase(), one.name);
                    }
                }
                break;

            case 'Type':
                if (!/^private$/i.test((member as { visibility?: string }).visibility ?? '')) {
                    names.set(member.name.toLowerCase(), member.name);
                }
                break;

            case 'Enum':
                if (!/^private$/i.test((member as { visibility?: string }).visibility ?? '')) {
                    names.set(member.name.toLowerCase(), member.name);
                    for (const item of (member as { members?: readonly { name?: string }[] }).members ?? []) {
                        if (item.name) {
                            names.set(item.name.toLowerCase(), item.name);
                        }
                    }
                }
                break;

            case 'Declare':
                if (!/^private$/i.test((member as { visibility?: string }).visibility ?? '')) {
                    names.set(member.name.toLowerCase(), member.name);
                }
                break;

            default:
                break;
        }
    }

    return names;
}

/** Every identifier a stretch of source mentions, lowercased, comments and strings left out. */
function namesIn(text: string): Set<string> {
    const found = new Set<string>();
    for (const match of blanked(text).matchAll(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu)) {
        found.add(match[0].toLowerCase());
    }

    return found;
}

/** The text with comments (apostrophe and Rem) and string literals blanked, so neither looks like a name. */
function blanked(text: string): string {
    return blankStringsAndComments(text);
}

/**
 * Call sites that name the OLD module, returned as UTF-16 offsets per lowercased module key so
 * the caller can rewrite the source module, moved slice, target module and external callers
 * without offset drift.
 */
function requalifiedHits(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    procedure: ProcedureNode,
    targetName: string,
    targetSource: string,
): {
    offsetsByModule: Map<string, number[]>;
    namesByKey: Map<string, string>;
    qualifierRe: RegExp;
} {
    const escapedModule = moduleName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const wsOrCont = '(?:[ \\t]+_[ \\t]*(?:\\r\\n|\\r|\\n)|[ \\t])*';
    // Unicode-aware identifier boundary (matching VBA identifiers) with optional line continuations
    // between module qualifier, dot, and member name.
    const qualifierRe = new RegExp(`(?<![\\p{L}\\p{M}\\p{N}_])${escapedModule}(${wsOrCont}\\.${wsOrCont})$`, 'iu');
    const offsetsByModule = new Map<string, number[]>();
    const namesByKey = new Map<string, string>();

    if (!procedure.nameSpan) {
        return { offsetsByModule, namesByKey, qualifierRe };
    }

    const uses = referencesFor(symbols, moduleName, source, procedure.nameSpan.start, false);
    const startsByModule = new Map<string, number[]>();

    const textFor = (named: string): string | undefined => {
        const lower = named.toLowerCase();
        if (lower === moduleName.toLowerCase()) { return source; }
        if (lower === targetName.toLowerCase()) { return targetSource; }
        return symbols.byModule.get(lower)?.source;
    };

    const startsFor = (key: string, text: string): number[] => {
        let starts = startsByModule.get(key);
        if (starts === undefined) {
            starts = lineStarts(text);
            startsByModule.set(key, starts);
        }
        return starts;
    };

    for (const use of uses) {
        const text = textFor(use.module);
        if (text === undefined) {
            continue;
        }

        const key = use.module.toLowerCase();
        const starts = startsFor(key, text);
        const at = (starts[use.line - 1] as number) + use.column - 1;
        const before = text.slice(Math.max(0, at - Math.max(256, moduleName.length + 64)), at);
        if (!qualifierRe.test(before)) {
            continue;
        }

        const offsets = offsetsByModule.get(key) ?? [];
        offsets.push(at);
        offsetsByModule.set(key, offsets);
        if (!namesByKey.has(key)) {
            namesByKey.set(key, use.module);
        }
    }

    return { offsetsByModule, namesByKey, qualifierRe };
}

function applyQualifierEdits(
    text: string,
    offsets: readonly number[],
    qualifierRe: RegExp,
    targetName: string,
): { source: string; count: number } {
    if (offsets.length === 0) {
        return { source: text, count: 0 };
    }

    const unique = [...new Set(offsets)];
    const edits: { start: number; end: number; text: string }[] = [];

    for (const at of unique) {
        // Slice only a bounded lookbehind window before `at` instead of slicing from 0 on each hit.
        const windowStart = Math.max(0, at - 256);
        const before = text.slice(windowStart, at);
        const qualifier = qualifierRe.exec(before);
        if (!qualifier) {
            continue;
        }

        const from = at - qualifier[0].length;
        edits.push({ start: from, end: at, text: targetName + (qualifier[1] ?? '.') });
    }

    return { source: applyOffsetEdits(text, edits), count: edits.length };
}
