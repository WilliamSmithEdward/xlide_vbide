/*
 * Introduce Parameter: a local becomes a parameter, and every caller passes what it was assigned.
 *
 * THE VALUE HAS TO TRAVEL, and where it travels to is the whole difficulty. A local's initialiser
 * is written in the procedure's own scope, so `rate = basePrice * 1.2` means nothing at a call site
 * in another module: `basePrice` is not there. Moving the expression out only works when everything
 * it names is visible from every caller, and that is a check rather than a hope.
 *
 * So the initialiser must be made of things every caller can see: literals, and names that resolve
 * to something the whole project can reach. A local, a parameter or anything Private to this
 * module fails it, and the refusal names what would not travel.
 *
 * THE SIGNATURE IS NOT ALWAYS OURS TO CHANGE. An event handler's shape is fixed by whatever raises
 * it, and a member implementing an interface is fixed by the interface. Adding a parameter to
 * either produces a procedure that no longer binds to the thing it was written for, which VBA
 * reports somewhere else entirely - so both are refused.
 */

import {
    parseModule,
    type BodyNode,
    type ModuleNode,
    type ProcedureNode,
    type VariableGroupNode,
} from '../../../xlide_vscode/src/analyzer';
import { engineUiT } from './engineI18n';
import { lineStarts, referencesFor, toLineColumn, type ProjectSymbols } from './navigation';
import {
    applyOffsetEdits,
    bareNamesInExpression,
    blankStringsAndComments,
    extractAssignedRhs,
    flattenBody,
    hasSiblingStatementOnLine,
    identifierAt,
    isUserDefinedTypeName,
    precededByMemberOp,
    typeOfSuffix,
} from './refactorUtils';
import type { IntroduceParameterResult, LocationPayload } from './protocol';

const HOST_EVENT_PREFIXES = new Set([
    'application',
    'chart',
    'class',
    'detail',
    'document',
    'form',
    'formfooter',
    'formheader',
    'pagefootersection',
    'pageheadersection',
    'report',
    'userform',
    'workbook',
    'worksheet',
]);

export function introduceParameterFor(
    symbolsWhenNeeded: ProjectSymbols | (() => ProjectSymbols),
    moduleName: string,
    source: string,
    offset: number,
): IntroduceParameterResult {
    const refuse = (why: string): IntroduceParameterResult => ({ modules: [], refused: why });

    const module = parseModule(source);
    const procedure = module.members.find(
        (member): member is ProcedureNode =>
            member.kind === 'Procedure' && member.span.start <= offset && member.span.end >= offset,
    );

    if (!procedure) {
        return refuse(engineUiT('ui.engine.introduceParameter.notInProcedure'));
    }

    const named = identifierAt(source, offset);
    if (!named) {
        return refuse(engineUiT('ui.engine.introduceParameter.noName'));
    }

    if (precededByMemberOp(source, named.start)) {
        return refuse(engineUiT('ui.engine.introduceParameter.memberAccess', { name: named.name }));
    }

    if (procedure.params.some((one) => one.name.toLowerCase() === named.name.toLowerCase())) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.alreadyParameter', {
                name: named.name,
                procedure: procedure.name,
            }),
        );
    }

    /* ---- whose signature is this to change ------------------------------------------------------ */

    // WHETHER IT IS A LOCAL AT ALL comes before whose signature this is. A keyword under the
    // caret inside `Worksheet_Change` is not a local, which is the useful answer; asking about the
    // binding first also needed the workbook's symbols, which the lightbulb asks without - and
    // building them after every edit was the dearest part of its question (2026-09-10).
    const starts = lineStarts(source);
    const group = declarationOf(procedure, named.name, starts);
    if (!group) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.notDeclaredLocal', {
                name: named.name,
                procedure: procedure.name,
            }),
        );
    }

    if (group.group.isConst) {
        return refuse(engineUiT('ui.engine.introduceParameter.isConst', { name: group.declared }));
    }

    if (group.isStatic || procedure.modifiers.some((one) => /^static$/i.test(one ?? ''))) {
        return refuse(engineUiT('ui.engine.introduceParameter.isStatic', { name: group.declared }));
    }

    if (group.fixedLength) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.fixedLengthString', { name: group.declared }),
        );
    }

    if (group.isArray) {
        return refuse(engineUiT('ui.engine.introduceParameter.isArray', { name: group.declared }));
    }

    if (group.group.declarations.length > 1) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.sharedDeclaration', { name: group.declared }),
        );
    }

    const declFirst = toLineColumn(starts, group.group.span.start).line;
    const declLast = toLineColumn(
        starts,
        Math.max(group.group.span.start, group.group.span.end - 1),
    ).line;
    if (
        declFirst !== declLast ||
        hasSiblingStatementOnLine(
            source,
            starts,
            declFirst,
            group.group.span.start,
            group.group.span.end,
        )
    ) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.sharedDeclarationLine', {
                name: group.declared,
            }),
        );
    }

    if (procedure.procKind === 'PropertyLet' || procedure.procKind === 'PropertySet') {
        return refuse(
            engineUiT('ui.engine.introduceParameter.propertyLetOrSet', {
                procedure: procedure.name,
                kind: procedure.procKind === 'PropertyLet' ? 'Property Let' : 'Property Set',
            }),
        );
    }

    const symbols =
        typeof symbolsWhenNeeded === 'function' ? symbolsWhenNeeded() : symbolsWhenNeeded;

    const underscore = procedure.name.indexOf('_');
    if (underscore > 0) {
        const before = procedure.name.slice(0, underscore);
        const beforeLower = before.toLowerCase();
        const withEventsPrefix = module.members.some(
            (member) =>
                member.kind === 'VariableGroup' &&
                member.withEvents &&
                member.declarations.some((one) => one.name.toLowerCase() === beforeLower),
        );
        const controlPrefix = (
            symbols.byModule.get(moduleName.toLowerCase())?.implicitMembers ?? []
        ).some((one) => one.name.toLowerCase() === beforeLower);
        if (
            symbols.byModule.has(beforeLower) ||
            HOST_EVENT_PREFIXES.has(beforeLower) ||
            withEventsPrefix ||
            controlPrefix
        ) {
            return refuse(
                engineUiT('ui.engine.introduceParameter.boundSignature', {
                    procedure: procedure.name,
                    prefix: before,
                }),
            );
        }
    }

    /* ---- what it is assigned, and whether that can travel --------------------------------------- */

    const allRefs = referencesFor(symbols, moduleName, source, group.anchor, true)
        .filter((one) => one.module.toLowerCase() === moduleName.toLowerCase())
        .filter((one) => {
            const refOffset = (starts[one.line - 1] as number) + one.column - 1;
            return (
                refOffset >= procedure.span.start &&
                refOffset < procedure.span.end &&
                !precededByMemberOp(source, refOffset)
            );
        });

    const caretOnLocal =
        (offset >= group.anchor && offset <= group.anchorEnd) ||
        allRefs.some((one) => {
            const refOffset = (starts[one.line - 1] as number) + one.column - 1;
            return offset >= refOffset && offset <= refOffset + one.length;
        });
    if (!caretOnLocal) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.notLocalRef', {
                name: named.name,
                local: group.declared,
            }),
        );
    }

    const uses = allRefs
        .filter((one) => !(one.line === group.line && one.column === group.column))
        .sort((a, b) => a.line - b.line || a.column - b.column);

    const writes = uses.filter((one) => one.kind === 'write' || one.kind === 'readwrite');
    const reads = uses.filter((one) => one.kind === 'read' || one.kind === 'readwrite');
    if (writes.length === 0) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.neverAssigned', { name: group.declared }),
        );
    }

    if (writes.length > 1) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.assignedMultipleTimes', {
                name: group.declared,
                count: writes.length,
            }),
        );
    }

    const assignment = writes[0] as LocationPayload;
    if (
        reads.some(
            (one) =>
                one.line < assignment.line ||
                (one.line === assignment.line && one.column <= assignment.column),
        )
    ) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.readBeforeAssignment', {
                name: group.declared,
            }),
        );
    }

    const assignOffset = (starts[assignment.line - 1] as number) + assignment.column - 1;
    if (isInsideConditionalOrLoop(procedure.body, assignOffset)) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.assignedInControlFlow', {
                name: group.declared,
            }),
        );
    }

    const value = extractAssignedRhs(source, starts, assignment.line, group.declared);
    if (value.refused) {
        return refuse(value.refused);
    }

    const blankedValue = blankStringsAndComments(value.text!);
    if (/(?:^|[\s(,=+\-*/&<>^\\:])[.!][ \t]*[\p{L}_[]/u.test(blankedValue)) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.dependsOnWith', {
                name: group.declared,
                value: value.text!,
            }),
        );
    }

    // Everything the value names has to be visible from a call site. A local of this procedure is
    // the case that bites: the expression reads perfectly here and means nothing there.
    const bareNames = bareNamesInExpression(value.text!);
    if (bareNames.has('me')) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.usesMe', {
                name: group.declared,
                value: value.text!,
            }),
        );
    }

    const local = new Set<string>([
        ...procedure.params.map((one) => one.name.toLowerCase()),
        ...localNamesOf(procedure),
    ]);
    const privateHere = privateNamesOf(module);

    const stranded = [...bareNames].filter((one) => local.has(one) || privateHere.has(one));

    if (stranded.length > 0) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.strandedNames', {
                name: group.declared,
                value: value.text!,
                names: stranded
                    .slice(0, 3)
                    .map((one) => `'${one}'`)
                    .join(', '),
            }),
        );
    }

    /* ---- the signature, and every call site ------------------------------------------------------ */

    if (procedure.params.some((one) => one.optional || one.paramArray)) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.optionalOrParamArray', {
                procedure: procedure.name,
            }),
        );
    }

    const type = group.type;
    const isUdt = isUserDefinedTypeName(
        type,
        module,
        symbols.project.projectMemberSurfaces(moduleName),
        moduleName,
        symbols.projectName,
    );
    const parameter = `${isUdt ? 'ByRef' : 'ByVal'} ${group.declared} As ${type}`;
    const header = headerOf(source, starts, procedure);
    if (header.refused) {
        return refuse(header.refused);
    }

    const withParameter = insertParameterInHeader(header.text!, procedure.name, parameter);
    if (withParameter === null) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.noParameterList', {
                procedure: procedure.name,
            }),
        );
    }

    // EVERY EDIT AGAINST THE ORIGINAL TEXT, including the call sites in this same module. The
    // first cut of this rewrote the module and then hunted for its own call sites in the result,
    // where two lines had moved - which is a coordinate problem invented for no reason, since the
    // engine has the original in hand and can measure everything against it once.
    const callers = passAtCallSites(symbols, moduleName, source, procedure, value.text!);
    if (callers.refused) {
        return refuse(callers.refused);
    }

    // An unqualified instance member of a class, form, or document module cannot be hoisted to
    // external call sites (or qualified non-Me calls) where it would be out of scope.
    const heldMod = symbols.byModule.get(moduleName.toLowerCase());
    const modType = (heldMod?.type ?? '').toLowerCase();
    const isObjectMod =
        modType === 'class' ||
        modType === 'document' ||
        modType === 'userform' ||
        modType === 'accessform' ||
        modType === 'accessreport';
    if (isObjectMod && (callers.modules.length > 0 || callers.hasNonMeQualifiedLocalCall)) {
        const instanceMembers = objectInstanceMembersOf(module, heldMod?.implicitMembers);
        const unreachableMembers = [...bareNames].filter((one) => instanceMembers.has(one));
        if (unreachableMembers.length > 0) {
            return refuse(
                engineUiT('ui.engine.introduceParameter.unreachableMembers', {
                    name: group.declared,
                    value: value.text!,
                    names: unreachableMembers
                        .slice(0, 3)
                        .map((one) => `'${one}'`)
                        .join(', '),
                    module: moduleName,
                }),
            );
        }
    }

    const declCut = cutLine(source, starts, group.line);
    const assignCut = cutLine(source, starts, assignment.line);
    if (
        (callers.here ?? []).some(
            (edit) =>
                (edit.start >= assignCut.start && edit.start < assignCut.end) ||
                (edit.start >= declCut.start && edit.start < declCut.end),
        )
    ) {
        return refuse(
            engineUiT('ui.engine.introduceParameter.recursiveAssignment', {
                name: group.declared,
                procedure: procedure.name,
            }),
        );
    }

    const edits: { start: number; end: number; text: string }[] = [
        { start: header.from!, end: header.to!, text: withParameter },
        // The declaration and its assignment both go: the caller supplies the value now.
        declCut,
        assignCut,
        ...(callers.here ?? []),
    ];

    const rewritten = applyOffsetEdits(source, edits);

    const modules = [{ module: moduleName, source: rewritten }, ...callers.modules];

    return {
        modules,
        parameter: group.declared,
        type,
        value: value.text!,
        procedure: procedure.name,
        callSites: callers.count,
    };
}

/** The declaration of one local, with where its name sits and what type it carries. */
function declarationOf(
    procedure: ProcedureNode,
    named: string,
    starts: readonly number[],
): {
    group: VariableGroupNode;
    declared: string;
    type: string;
    isArray: boolean;
    isStatic: boolean;
    fixedLength?: string;
    line: number;
    column: number;
    anchor: number;
    anchorEnd: number;
} | null {
    for (const node of flattenBody(procedure.body)) {
        if (node.kind !== 'VariableGroup') {
            continue;
        }

        const found = node.declarations.find(
            (one) => one.name.toLowerCase() === named.toLowerCase(),
        );
        if (!found?.nameSpan) {
            continue;
        }

        const at = toLineColumn(starts, found.nameSpan.start);
        return {
            group: node,
            declared: found.name,
            type: found.asType ?? typeOfSuffix(found.typeSuffix),
            isArray: found.isArray,
            isStatic: /^static$/i.test(node.modifier ?? ''),
            fixedLength: found.fixedLength,
            line: at.line,
            column: at.column,
            anchor: found.nameSpan.start,
            anchorEnd: found.nameSpan.end,
        };
    }

    return null;
}

/** True when `offset` sits inside a conditional, loop, or With block (or a single-line If branch). */
function isInsideConditionalOrLoop(body: readonly BodyNode[], offset: number): boolean {
    const visit = (nodes: readonly BodyNode[]): boolean => {
        for (const node of nodes) {
            if (node.span.start > offset || offset > node.span.end) {
                continue;
            }
            if (
                node.kind === 'IfBlock' ||
                node.kind === 'ForBlock' ||
                node.kind === 'DoBlock' ||
                node.kind === 'WhileBlock' ||
                node.kind === 'SelectBlock' ||
                node.kind === 'WithBlock'
            ) {
                return true;
            }
            if (
                (node.kind === 'Assignment' || node.kind === 'Call' || node.kind === 'Statement') &&
                node.singleLineIfTail
            ) {
                return true;
            }
            if (
                node.kind === 'Statement' &&
                node.singleLineIfBranches &&
                node.singleLineIfBranches.some(
                    (branch) => offset >= branch.start && offset <= branch.end,
                )
            ) {
                return true;
            }
            const nested = (node as { body?: readonly BodyNode[] }).body;
            if (nested && visit(nested)) {
                return true;
            }
        }
        return false;
    };
    return visit(body);
}

/** The procedure's header line, which is where the parameter goes. */
function headerOf(
    source: string,
    starts: readonly number[],
    procedure: ProcedureNode,
): { text?: string; from?: number; to?: number; refused?: string } {
    const line = toLineColumn(starts, procedure.span.start).line;
    const from = starts[line - 1] as number;
    const to = line < starts.length ? (starts[line] as number) : source.length;
    const text = source.slice(from, to);

    if (/_\s*$/.test(text.replace(/\r|\n/g, ''))) {
        return {
            refused: engineUiT('ui.engine.introduceParameter.multilineHeader', {
                procedure: procedure.name,
            }),
        };
    }

    return { text, from, to };
}

/** A whole line removed, newline and all. */
function cutLine(
    source: string,
    starts: readonly number[],
    line: number,
): { start: number; end: number; text: string } {
    return {
        start: starts[line - 1] as number,
        end: line < starts.length ? (starts[line] as number) : source.length,
        text: '',
    };
}

/**
 * Every call site given the value the local used to be assigned.
 *
 * A call with no arguments gains one; a call with arguments gains another at the end, which is
 * where the parameter was added. A NAMED-argument call is left alone and counted as refused
 * ground: adding a positional argument to `Foo bar:=1` changes what VBA binds where.
 */
function passAtCallSites(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    procedure: ProcedureNode,
    value: string,
): {
    modules: { module: string; source: string }[];
    here: { start: number; end: number; text: string }[];
    count: number;
    hasNonMeQualifiedLocalCall: boolean;
    refused?: string;
} {
    if (!procedure.nameSpan) {
        return { modules: [], here: [], count: 0, hasNonMeQualifiedLocalCall: false };
    }

    const uses = referencesFor(symbols, moduleName, source, procedure.nameSpan.start, false);
    const byModule = new Map<string, LocationPayload[]>();

    for (const use of uses) {
        const rows = byModule.get(use.module) ?? [];
        rows.push(use);
        byModule.set(use.module, rows);
    }

    const modules: { module: string; source: string }[] = [];
    let here: { start: number; end: number; text: string }[] = [];
    let count = 0;
    let hasNonMeQualifiedLocalCall = false;
    const existingParamCount = procedure.params.length;

    for (const [named, rows] of byModule) {
        const mine = named.toLowerCase() === moduleName.toLowerCase();
        const text = mine ? source : symbols.byModule.get(named.toLowerCase())?.source;
        if (text === undefined) {
            return {
                modules: [],
                here: [],
                count: 0,
                hasNonMeQualifiedLocalCall: false,
                refused: engineUiT('ui.engine.introduceParameter.cannotReadCaller', {
                    module: named,
                }),
            };
        }

        const starts = lineStarts(text);
        const edits: { start: number; end: number; text: string }[] = [];
        const isValueProc =
            procedure.procKind === 'Function' || procedure.procKind === 'PropertyGet';

        for (const row of rows) {
            // Return-value assignments inside a Function or Property Get (`Total = seed`,
            // `Set Total = obj`) share the procedure's symbol and arrive as writes; never rewrite
            // them as calls.
            if (row.kind === 'write' || row.kind === 'readwrite') {
                continue;
            }

            const lineStart = starts[row.line - 1] as number;
            const at = lineStart + row.column - 1;
            const lineEnd = row.line < starts.length ? (starts[row.line] as number) : text.length;
            if (mine && precededByMemberOp(text, at)) {
                const qualBefore = text.slice(lineStart, at).trimEnd();
                if (!/(?:^|[^\p{L}\p{M}\p{N}_])Me\s*\.$/iu.test(qualBefore)) {
                    hasNonMeQualifiedLocalCall = true;
                }
            }
            const edit = callEditFor(
                text,
                at,
                procedure.name.length,
                lineStart,
                lineEnd,
                isValueProc,
                existingParamCount,
                value,
            );
            if (!edit) {
                return {
                    modules: [],
                    here: [],
                    count: 0,
                    hasNonMeQualifiedLocalCall: false,
                    refused: engineUiT('ui.engine.introduceParameter.unsupportedCallSite', {
                        module: named,
                        line: row.line,
                    }),
                };
            }

            edits.push(edit);
            count += 1;
        }

        if (edits.length === 0) {
            continue;
        }

        if (mine) {
            here = edits;
            continue;
        }

        const updated = applyOffsetEdits(text, edits);

        modules.push({ module: named, source: updated });
    }

    return { modules, here, count, hasNonMeQualifiedLocalCall };
}

/** Inserts `parameter` at the end of the procedure header's balanced parameter list. */
function insertParameterInHeader(
    headerText: string,
    procedureName: string,
    parameter: string,
): string | null {
    const escapedName = procedureName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const nameMatch = new RegExp(
        `(?<![\\p{L}\\p{M}\\p{N}_])${escapedName}(?![\\p{L}\\p{M}\\p{N}_])`,
        'iu',
    ).exec(headerText);
    const searchFrom = nameMatch ? nameMatch.index + nameMatch[0].length : 0;
    const open = headerText.indexOf('(', searchFrom);
    if (open < 0) {
        return null;
    }

    let depth = 0;
    let inString = false;
    let close = -1;
    for (let i = open; i < headerText.length; i += 1) {
        const ch = headerText[i] as string;
        if (ch === '"') {
            if (inString && headerText[i + 1] === '"') {
                i += 1;
            } else {
                inString = !inString;
            }
            continue;
        }
        if (inString) {
            continue;
        }
        if (ch === '(') {
            depth += 1;
        } else if (ch === ')') {
            depth -= 1;
            if (depth === 0) {
                close = i;
                break;
            }
        }
    }

    if (close < 0) {
        return null;
    }

    const inside = headerText.slice(open + 1, close);
    const nextInside = inside.trim().length === 0 ? parameter : `${inside}, ${parameter}`;
    return headerText.slice(0, open + 1) + nextInside + headerText.slice(close);
}

/** Computes a non-overlapping splice for one call site, or null when the call cannot be safely rewritten. */
function callEditFor(
    text: string,
    at: number,
    nameLength: number,
    lineStart: number,
    lineEnd: number,
    isValueProc: boolean,
    existingParamCount: number,
    value: string,
): { start: number; end: number; text: string } | null {
    let contentEnd = lineEnd;
    while (
        contentEnd > lineStart &&
        (text[contentEnd - 1] === '\n' || text[contentEnd - 1] === '\r')
    ) {
        contentEnd -= 1;
    }

    const callEnd = at + nameLength;
    let wsEnd = callEnd;
    while (wsEnd < contentEnd && (text[wsEnd] === ' ' || text[wsEnd] === '\t')) {
        wsEnd += 1;
    }

    const before = text.slice(lineStart, at);
    const beforeNoQualifier = stripTrailingReceiverChain(before).replace(/^\s*\d+[ \t]+/, '');
    if (/(?:^|[\s:(,])AddressOf\s+$/i.test(beforeNoQualifier)) {
        return null;
    }
    const isExplicitCall = /(?:^|[\s:])Call\s+$/i.test(beforeNoQualifier);
    const atStatementStart =
        !isExplicitCall &&
        (/^\s*$/.test(beforeNoQualifier) ||
            /(?:^|[\s:])(?:Then|Else)\s*$/i.test(beforeNoQualifier) ||
            /:\s*$/.test(beforeNoQualifier));

    // Parenthesised argument list: valid only for explicit `Call` statements or expression-position
    // calls. At statement start without `Call`, VBA forbids parenthesised multi-arg lists even for
    // Functions: `Calc (1 + 2) * 3` is a parenless call whose first argument begins with `(`.
    const takesParenList = isExplicitCall || !atStatementStart;
    if (takesParenList && wsEnd < contentEnd && text[wsEnd] === '(') {
        let depth = 0;
        let inString = false;
        let closeParen = -1;
        let hasNamedArg = false;

        for (let i = wsEnd; i < contentEnd; i += 1) {
            const ch = text[i] as string;
            if (ch === '"') {
                if (inString && text[i + 1] === '"') {
                    i += 1;
                } else {
                    inString = !inString;
                }
                continue;
            }
            if (inString) {
                continue;
            }
            if (ch === "'") {
                break;
            }
            if (ch === '(') {
                depth += 1;
            } else if (ch === ')') {
                depth -= 1;
                if (depth === 0) {
                    closeParen = i;
                    break;
                }
            } else if (depth === 1 && ch === ':' && text[i + 1] === '=') {
                hasNamedArg = true;
                i += 1;
            }
        }

        if (closeParen < 0 || hasNamedArg) {
            return null;
        }

        const inside = text.slice(wsEnd + 1, closeParen);
        if (inside.trim().length === 0) {
            return { start: wsEnd + 1, end: closeParen, text: value };
        }
        // When a 0-parameter Function/PropertyGet is followed by non-empty `(...)` (e.g.
        // `GetItems(1)` indexing the returned array or default member), the new argument belongs
        // before the indexing parens: `GetItems(10)(1)`.
        if (existingParamCount === 0) {
            return isValueProc && !isExplicitCall
                ? { start: callEnd, end: callEnd, text: `(${value})` }
                : null;
        }
        return { start: closeParen, end: closeParen, text: `, ${value}` };
    }

    // `Call Foo` (0 arguments) and 0-arg Function/PropertyGet in an expression both need
    // parentheses once the callee gains a parameter.
    if (isExplicitCall || (isValueProc && !atStatementStart)) {
        return { start: callEnd, end: callEnd, text: `(${value})` };
    }

    // Parenless statement call: stop before any trailing comment or ':' statement separator.
    let depth = 0;
    let inString = false;
    let stmtEnd = contentEnd;
    let hasNamedArg = false;

    for (let i = callEnd; i < contentEnd; i += 1) {
        const ch = text[i] as string;
        if (ch === '"') {
            if (inString && text[i + 1] === '"') {
                i += 1;
            } else {
                inString = !inString;
            }
            continue;
        }
        if (inString) {
            continue;
        }
        if (ch === '(') {
            depth += 1;
        } else if (ch === ')') {
            depth -= 1;
            if (depth < 0) {
                return null;
            }
        } else if (depth === 0 && ch === "'") {
            stmtEnd = i;
            break;
        } else if (depth === 0 && ch === ':') {
            if (text[i + 1] === '=') {
                hasNamedArg = true;
                i += 1;
            } else {
                stmtEnd = i;
                break;
            }
        } else if (
            depth === 0 &&
            (ch === 'E' || ch === 'e') &&
            text.slice(i, i + 4).toLowerCase() === 'else' &&
            (i === callEnd || !/[\p{L}\p{M}\p{N}_]/u.test(text[i - 1] as string)) &&
            (i + 4 >= contentEnd || !/[\p{L}\p{M}\p{N}_]/u.test(text[i + 4] as string))
        ) {
            stmtEnd = i;
            break;
        }
    }

    if (hasNamedArg || depth !== 0) {
        return null;
    }

    let argEnd = stmtEnd;
    while (argEnd > callEnd && (text[argEnd - 1] === ' ' || text[argEnd - 1] === '\t')) {
        argEnd -= 1;
    }

    const argsText = text.slice(callEnd, argEnd);
    if (argsText.endsWith('_')) {
        return null;
    }

    return argsText.trim().length === 0
        ? { start: callEnd, end: callEnd, text: ` ${value}` }
        : { start: argEnd, end: argEnd, text: `, ${value}` };
}

/** Every local a procedure declares, lowercased. */
function localNamesOf(procedure: ProcedureNode): string[] {
    const names: string[] = [];
    for (const node of flattenBody(procedure.body)) {
        if (node.kind === 'VariableGroup') {
            for (const one of node.declarations) {
                names.push(one.name.toLowerCase());
            }
        }
    }

    return names;
}

/**
 * Strips a trailing receiver chain (`obj.`, `arr(1).`, `Sheets("A").Cells(1, 1).`, or leading `.`)
 * from `before` so `Call` and statement-start classification see the keyword preceding the call.
 */
function stripTrailingReceiverChain(before: string): string {
    let end = before.length;
    for (;;) {
        let probe = end;
        while (probe > 0 && (before[probe - 1] === ' ' || before[probe - 1] === '\t')) {
            probe -= 1;
        }
        if (probe === 0 || (before[probe - 1] !== '.' && before[probe - 1] !== '!')) {
            break;
        }
        const opPos = probe - 1;
        probe = opPos;
        while (probe > 0 && (before[probe - 1] === ' ' || before[probe - 1] === '\t')) {
            probe -= 1;
        }

        // Handle balanced parenthesised call/index segment before the dot (`arr(1).`, `GetObj("a").`).
        while (probe > 0 && before[probe - 1] === ')') {
            let depth = 0;
            let inString = false;
            let open = -1;
            for (let i = probe - 1; i >= 0; i -= 1) {
                const ch = before[i] as string;
                if (ch === '"') {
                    if (inString && i > 0 && before[i - 1] === '"') {
                        i -= 1;
                    } else {
                        inString = !inString;
                    }
                    continue;
                }
                if (inString) {
                    continue;
                }
                if (ch === ')') {
                    depth += 1;
                } else if (ch === '(') {
                    depth -= 1;
                    if (depth === 0) {
                        open = i;
                        break;
                    }
                }
            }
            if (open < 0) {
                return before.slice(0, end);
            }
            probe = open;
            while (probe > 0 && (before[probe - 1] === ' ' || before[probe - 1] === '\t')) {
                probe -= 1;
            }
        }

        const segEnd = probe;
        if (probe > 0 && before[probe - 1] === ']') {
            const openBracket = before.lastIndexOf('[', probe - 1);
            if (openBracket >= 0) {
                probe = openBracket;
            }
        } else {
            while (probe > 0 && /[\p{L}\p{M}\p{N}_]/u.test(before[probe - 1] as string)) {
                probe -= 1;
            }
        }

        if (probe === segEnd) {
            // Bare leading dot/bang (inside With): strip only if preceded by start, space, or ':'.
            if (opPos === 0 || /[\s:]/.test(before[opPos - 1] as string)) {
                end = opPos;
            }
            break;
        }

        end = probe;
    }

    return before.slice(0, end);
}

/** Every name Private to this module, which a caller elsewhere cannot see either. */
function privateNamesOf(module: ModuleNode): Set<string> {
    const names = new Set<string>();
    for (const member of module.members) {
        if (member.kind === 'VariableGroup' && !/^(public|global)$/i.test(member.modifier ?? '')) {
            for (const one of member.declarations) {
                names.add(one.name.toLowerCase());
            }
        } else if (
            member.kind === 'Procedure' &&
            member.modifiers.some((one) => /^private$/i.test(one))
        ) {
            names.add(member.name.toLowerCase());
        } else if (member.kind === 'Type' && /^private$/i.test(member.visibility ?? '')) {
            names.add(member.name.toLowerCase());
        } else if (member.kind === 'Enum' && /^private$/i.test(member.visibility ?? '')) {
            names.add(member.name.toLowerCase());
            for (const item of member.members) {
                names.add(item.name.toLowerCase());
            }
        } else if (member.kind === 'Declare' && /^private$/i.test(member.visibility ?? '')) {
            names.add(member.name.toLowerCase());
        }
    }

    return names;
}

/** Instance members of an object module (class/form/document) that cannot be referenced bare outside it. */
function objectInstanceMembersOf(
    module: ModuleNode,
    implicitMembers?: readonly { name: string }[],
): Set<string> {
    const names = new Set<string>();
    for (const member of module.members) {
        if (member.kind === 'VariableGroup') {
            for (const one of member.declarations) {
                names.add(one.name.toLowerCase());
            }
        } else if (member.kind === 'Procedure' || member.kind === 'Event') {
            names.add(member.name.toLowerCase());
        }
    }
    for (const member of implicitMembers ?? []) {
        names.add(member.name.toLowerCase());
    }
    return names;
}
