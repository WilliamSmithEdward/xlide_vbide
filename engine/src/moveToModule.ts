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

import { parseModule, type ModuleNode, type ProcedureNode } from '../../../xlide_vscode/src/analyzer';
import { lineStarts, referencesFor, toLineColumn, type ProjectSymbols } from './navigation';
import { applyOffsetEdits, blankStringsAndComments } from './refactorUtils';
import type { MoveToModuleResult } from './protocol';

/**
 * Whether the procedure at the caret could move ANYWHERE, which is what the lightbulb asks before
 * it offers the move.
 *
 * The entry opens a dialog for the destination, so the question it owes an answer to is whether
 * some destination would take the procedure - never whether one the developer has not typed yet
 * would. Every other standard module is tried with the whole planner, the qualified call sites
 * included, and the first that would take it settles it. Null when one would; otherwise the
 * procedure's own refusal when no destination could help, or the first destination's when every
 * one of them refuses.
 */
export function moveToModuleOffered(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
): string | null {
    const leaving = leavingFrom(symbols, moduleName, source, offset);
    if ('refused' in leaving) {
        return leaving.refused;
    }

    let first: string | null = null;
    for (const held of symbols.modules) {
        if (held.moduleName.toLowerCase() === moduleName.toLowerCase()
            || !isStandard(symbols, held.moduleName)) {
            continue;
        }

        const arriving = arrivingAt(symbols, moduleName, leaving.procedure, held.moduleName);
        if (!('refused' in arriving)) {
            return null;
        }

        if (first === null) {
            first = arriving.refused;
        }
    }

    return first
        ?? `There is no other standard module in this project for '${leaving.procedure.name}' to move into.`;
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

    const { procedure } = leaving;
    const arriving = arrivingAt(symbols, moduleName, procedure, targetName);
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
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    offset: number,
    targetName?: string,
): { module: ModuleNode; procedure: ProcedureNode } | { refused: string } {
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

    // Standard modules both ways. A procedure in a class or a form is a MEMBER of that type -
    // moving it changes what the type can do, which is a design change rather than a relocation -
    // and a document module's procedures are the document's.
    if (!isStandard(symbols, moduleName)) {
        return { refused: `'${moduleName}' is not a standard module, and a procedure in a class, form or document belongs to it. Only a standard module's procedures can move.` };
    }

    if (hasPrivateModuleOption(module)) {
        return { refused: PRIVATE_MODULE };
    }

    // An event handler belongs to whatever raises the event, and its name is the binding.
    if (/^[\p{L}_][\p{L}\p{M}\p{N}_]*_[\p{L}_][\p{L}\p{M}\p{N}_]*$/u.test(procedure.name)
        && symbols.byModule.has(procedure.name.slice(0, procedure.name.indexOf('_')).toLowerCase())) {
        return { refused: `'${procedure.name}' reads as an event handler for '${procedure.name.slice(0, procedure.name.indexOf('_'))}', and a handler is bound to the thing that raises it.` };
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

    return { module, procedure };
}

/**
 * The half of a move the destination decides: that it is another module the project has, a
 * standard one without Option Private Module, that does not already declare a procedure of the
 * same name.
 */
function arrivingAt(
    symbols: ProjectSymbols,
    moduleName: string,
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

    const collision = targetDeclarationCollision(targetModule, procedure.name.toLowerCase());
    if (collision === 'procedure') {
        return { refused: `'${targetName}' already declares a procedure called '${procedure.name}'.` };
    }
    if (collision === 'declaration') {
        return { refused: `'${targetName}' already declares '${procedure.name}'.` };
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

/** Whether a module is a standard one, which is the only kind whose procedures can move. */
function isStandard(symbols: ProjectSymbols, moduleName: string): boolean {
    const held = symbols.byModule.get(moduleName.toLowerCase());
    const type = (held?.type ?? '').toLowerCase();
    return type === '' || type === 'standard' || type === 'module';
}

function hasPrivateModuleOption(module: ModuleNode): boolean {
    return module.members.some((member) => member.kind === 'Option'
        && /^private\s+module\b/i.test(member.optionText.trim()));
}

/**
 * Everything Private to this module that a moved procedure would leave behind, by lowercase name.
 *
 * A Public member is not here, deliberately: VBA resolves an unqualified name across the project,
 * so the moved procedure goes on reaching it. What cannot survive the move is what nothing outside
 * this module can see.
 */
function privateNamesOf(module: ModuleNode, moving: ProcedureNode): Map<string, string> {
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
    // Unicode-aware identifier boundary (matching VBA identifiers) compiled once outside the loops.
    const qualifierRe = new RegExp(`(?<![\\p{L}\\p{M}\\p{N}_])${escapedModule}(\\s*\\.\\s*)$`, 'iu');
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
        const before = text.slice(Math.max(0, at - moduleName.length - 16), at);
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
