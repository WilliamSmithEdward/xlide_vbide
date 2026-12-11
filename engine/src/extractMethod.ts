/*
 * Extract Method: the first refactoring beyond rename, and the head of a set.
 *
 * Select whole statements, name them, and they become a Private procedure below the one they came
 * from, with the selection replaced by the call. Four decisions make the signature, and each one
 * is read off the analyzer's reference kinds (xlide_vscode#55) rather than guessed here:
 *
 *   read before it is written inside      a parameter, ByVal when the callee never assigns it
 *   written inside and read afterwards    the result, or a ByRef parameter when it cannot be
 *   written inside and never read after   its Dim moves into the new procedure
 *   not a local of this procedure         left alone, a free reference
 *
 * That last one is the whole difference between a refactoring a developer keeps and a six-argument
 * procedure nobody wants: `Sheet1`, module-level state and other procedures are not locals, so they
 * are never passed.
 *
 * THE REFUSALS MATTER MORE THAN THE TRANSFORMATION. An extraction that quietly changes what the
 * code does is worse than one that declines, so every case where the meaning would move - control
 * flow crossing the boundary, a lifetime that would change, a receiver left behind - is refused in
 * words a developer can act on. See docs/extract-method.md for the design and what a spike found
 * the analyzer already answers.
 */

import { parseModule, type BodyNode, type ProcedureNode, type VariableGroupNode } from '../../../xlide_vscode/src/analyzer';
import { lineStarts, referencesFor, toLineColumn, type ProjectSymbols } from './navigation';
import { applyOffsetEdits, blankStringsAndComments, hasSiblingStatementOnLine, isUserDefinedTypeName } from './refactorUtils';
import type { ExtractMethodResult, LocationPayload } from './protocol';

/**
 * A VBA identifier, and the same rule the rename box applies: a letter, then letters, digits and
 * underscores. Shared wording rather than a shared constant, because rename's list also refuses a
 * leading underscore for a reason that is its own.
 */
const IDENTIFIER = /^\p{L}[\p{L}\p{M}\p{N}_]{0,254}$/u;

const RESERVED = new Set([
    'as', 'byref', 'byval', 'call', 'case', 'const', 'dim', 'do', 'each', 'else', 'elseif', 'end',
    'error', 'exit', 'false', 'for', 'function', 'get', 'goto', 'if', 'in', 'is', 'let', 'loop',
    'me', 'new', 'next', 'nothing', 'null', 'on', 'option', 'private', 'property', 'public',
    'redim', 'resume', 'return', 'select', 'set', 'sub', 'then', 'to', 'true', 'until', 'wend',
    'while', 'with',
]);

/**
 * The types a Function may return here.
 *
 * VBA assigns an object with `Set` and a value without it, and getting that wrong turns a working
 * extraction into a compile error at the call site. The declared type is the only evidence in
 * reach, so a result whose type is not plainly one of these becomes a ByRef parameter instead -
 * always correct, whatever the variable holds. `Variant` is deliberately absent: it can hold an
 * object, so it needs `Set` exactly when nobody can tell in advance.
 */
const VALUE_TYPES = new Set([
    'boolean', 'byte', 'currency', 'date', 'double', 'integer', 'long', 'longlong', 'longptr',
    'single', 'string',
]);

/** A local or parameter of the procedure being extracted from, with everything the signature needs. */
interface Local {
    name: string;
    /** The `As` clause's type, or the suffix's, or Variant when it has neither. */
    type: string;
    isArray: boolean;
    arrayBounds?: string;
    isNew: boolean;
    fixedLength?: string;
    /** A parameter is already in the caller's signature; a Dim can move. */
    isParameter: boolean;
    /** Static locals outlive the call, which is the one thing extraction must not change. */
    isStatic: boolean;
    isConst: boolean;
    /** The declaring group, so a moved Dim can be cut from the caller. */
    group?: VariableGroupNode;
    /** Where the name is declared, excluded from the reference walk so a Dim is not a use. */
    declaredAt?: { line: number; column: number };
    /** The offset the reference lookup is anchored at. */
    anchor: number;
}

/** What the selection does with one local: enough to decide its part in the signature. */
interface Usage {
    readsBeforeWriting: boolean;
    writesInside: boolean;
    readsInside: boolean;
    readsAfter: boolean;
    usedBefore: boolean;
    usedAfter: boolean;
    usedInside: boolean;
}

export function extractMethodFor(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    startLine: number,
    endLine: number,
    newName: string,
): ExtractMethodResult {
    const refuse = (why: string): ExtractMethodResult => ({ refused: why });

    if (!IDENTIFIER.test(newName)) {
        return refuse(`'${newName}' is not a VBA name. A name starts with a letter and holds letters, digits and underscores.`);
    }

    if (RESERVED.has(newName.toLowerCase())) {
        return refuse(`'${newName}' is a VBA keyword.`);
    }

    const starts = lineStarts(source);
    const lineCount = starts.length;
    if (startLine < 1 || endLine < startLine || endLine > lineCount) {
        return refuse('That is not a range of lines in this module.');
    }

    // Option Explicit off makes an undeclared name an implicit Variant at procedure scope, so
    // extraction would move its scope and with it its lifetime. That is a behaviour change hiding
    // inside a refactoring, and the developer would have no way of seeing it.
    if (!/^[ \t]*Option[ \t]+Explicit\b/im.test(source)) {
        return refuse('This module does not declare Option Explicit, so an undeclared name is an implicit variable whose lifetime extraction would change. Add Option Explicit first.');
    }

    const eol = source.includes('\r\n') ? '\r\n' : '\n';
    const selectionStart = starts[startLine - 1] as number;
    const selectionEnd = endLine < lineCount ? (starts[endLine] as number) : source.length;
    const selected = source.slice(selectionStart, selectionEnd);

    const module = parseModule(source);
    const procedure = module.members.find(
        (member): member is ProcedureNode => member.kind === 'Procedure'
            && member.span.start <= selectionStart
            && member.span.end >= selectionEnd,
    );

    if (!procedure) {
        return refuse('Select statements inside one procedure. A selection that reaches outside a procedure, or across two of them, has no single caller to extract from.');
    }

    if (!procedure.closed) {
        return refuse(`'${procedure.name}' has no closing ${closerOf(procedure)}, so there is nothing whole to extract from.`);
    }

    // Inside the BODY: the header (possibly multi-line) declares the signature and the closer ends
    // it, and taking either produces a procedure that cannot be parsed.
    const headerEndLine = procedure.bodySpan
        ? toLineColumn(starts, Math.max(procedure.span.start, procedure.bodySpan.start - 1)).line
        : toLineColumn(starts, procedure.span.start).line;
    const closerStartLine = procedure.bodySpan
        ? toLineColumn(starts, procedure.bodySpan.end).line
        : toLineColumn(starts, Math.max(procedure.span.start, procedure.span.end - 1)).line;
    if (startLine <= headerEndLine || endLine >= closerStartLine) {
        return refuse(`Select statements inside '${procedure.name}', not its ${procedure.procKind === 'Sub' ? 'Sub' : 'header'} line or its ${closerOf(procedure)}.`);
    }

    if ((startLine > 1 && endsWithLineContinuation(lineTextAt(source, starts, startLine - 1)))
        || endsWithLineContinuation(lineTextAt(source, starts, endLine))) {
        return refuse('The selection starts or ends in the middle of a line continuation (\'_\'). Select the entire continued statement.');
    }

    if (!/[^\s]/.test(stripComments(selected))) {
        return refuse('There are no statements in that selection.');
    }

    const nodes = flatten(procedure.body);
    const refusal = crossings(nodes, source, starts, procedure.span.start, procedure.span.end, selected, startLine, endLine);
    if (refusal) {
        return refuse(refusal);
    }

    // Refuse when the selection assigns the enclosing Function or Property Get's return value,
    // because moving that assignment out would leave the caller returning its default zero/Empty.
    if ((procedure.procKind === 'Function' || procedure.procKind === 'PropertyGet') && procedure.nameSpan) {
        const procWrites = referencesFor(symbols, moduleName, source, procedure.nameSpan.start, false)
            .filter((one) => one.module.toLowerCase() === moduleName.toLowerCase())
            .filter((one) => one.line >= startLine && one.line <= endLine)
            .filter((one) => one.kind === 'write' || one.kind === 'readwrite');
        if (procWrites.length > 0) {
            return refuse(`The selection assigns the return value of '${procedure.name}'. Extracting it would drop that return value.`);
        }
    }

    const locals = localsOf(procedure, starts);
    if (locals.some((local) => local.isStatic && usedIn(local, symbols, moduleName, source, startLine, endLine))) {
        return refuse('The selection uses a Static local, whose value outlives the call. Extracting it would change that, so this one has to be done by hand.');
    }

    // A name already used by a module-level declaration, another module, or a local/parameter of
    // this procedure would fail to compile or shadow the extracted call.
    const newLower = newName.toLowerCase();
    const collisionKind = moduleNameCollisionKind(module, newLower);
    if (collisionKind === 'procedure') {
        return refuse(`'${newName}' is already a procedure in this module.`);
    }
    if (collisionKind === 'declaration') {
        return refuse(`'${newName}' is already declared in this module.`);
    }
    if (symbols.byModule.has(newLower)) {
        return refuse(`This workbook already has a module called '${newName}'.`);
    }
    if (locals.some((local) => local.name.toLowerCase() === newLower)) {
        return refuse(`'${newName}' is already a local or parameter of '${procedure.name}', which would shadow the extracted call.`);
    }

    /* ---- the four decisions ---------------------------------------------------------------- */

    const lineOf = (offset: number): number => toLineColumn(starts, offset).line;
    const enclosingLoops = nodes.filter((node) =>
        (node.kind === 'ForBlock' || node.kind === 'DoBlock' || node.kind === 'WhileBlock')
        && lineOf(node.span.start) < startLine
        && lineOf(Math.max(node.span.start, node.span.end - 1)) > endLine);

    const inputs: Local[] = [];
    const byRef: Local[] = [];
    const moved: Local[] = [];
    let result: Local | undefined;

    for (const local of locals) {
        const usage = usageOf(local, symbols, moduleName, source, startLine, endLine);
        const declaredInside = local.declaredAt !== undefined
            && local.declaredAt.line >= startLine
            && local.declaredAt.line <= endLine;

        if (declaredInside && (usage.usedBefore || usage.usedAfter)) {
            return refuse(`'${local.name}' is declared inside the selection and used outside it. Move its declaration above the selection first.`);
        }

        // A local or Const declared inside the selection with no external uses stays private to
        // the extracted body and must never become a parameter or moved declaration.
        if (declaredInside) {
            continue;
        }

        if (!usage.usedInside) {
            continue;
        }

        // A local declared outside an enclosing loop persists across iterations. Promoting it to a
        // Function result or moving its Dim into the extracted procedure would reset or clobber its
        // loop-carried state on subsequent iterations, so pass it ByRef instead.
        const declaredOutsideLoop = enclosingLoops.some((loop) =>
            local.isParameter
            || local.declaredAt === undefined
            || local.declaredAt.line < lineOf(loop.span.start)
            || local.declaredAt.line > lineOf(Math.max(loop.span.start, loop.span.end - 1)));

        const needsIncomingValue = usage.readsBeforeWriting;
        const carriesValueBack = usage.writesInside && usage.readsAfter;

        if (carriesValueBack) {
            // One value comes back as the result; VBA has only the one, so the rest go ByRef.
            // A variable that already holds a value before the selection (used before, or a
            // parameter) or persists across an enclosing loop cannot be promoted to a return
            // value, because a conditional write inside the extracted Function would return a
            // default zero/empty value and clobber the caller.
            if (!result
                && !needsIncomingValue
                && !usage.usedBefore
                && !declaredOutsideLoop
                && !local.isParameter
                && !local.isArray
                && VALUE_TYPES.has(local.type.toLowerCase())) {
                result = local;
            } else {
                byRef.push(local);
            }
            continue;
        }

        if (needsIncomingValue) {
            inputs.push(local);
            continue;
        }

        if (usage.writesInside
            && !usage.usedAfter
            && !usage.usedBefore
            && !declaredOutsideLoop
            && !local.isParameter
            && !local.isConst) {
            // Written here, read nowhere else: the variable belongs to the extracted code. When
            // its declaration is already inside the selection, keep that in-place declaration
            // rather than emitting a duplicate Dim at the top of the new procedure.
            if (!declaredInside) {
                moved.push(local);
            }
            continue;
        }

        // Written inside and used before or after without being read after: still the caller's
        // variable, so the callee needs to write through to it.
        if (usage.writesInside) {
            byRef.push(local);
        }
    }

    /* ---- the new procedure ------------------------------------------------------------------ */

    const fixedParam = [...inputs, ...byRef, ...(result ? [result] : [])].find((local) => Boolean(local.fixedLength));
    if (fixedParam) {
        return refuse(`'${fixedParam.name}' is a fixed-length String, which VBA does not allow as a parameter or Function return type.`);
    }

    const projectClassMembers = symbols.project.projectMemberSurfaces(moduleName);
    const parameters = [
        ...inputs.map((local) => {
            const mustByRef = local.isArray
                || isUserDefinedTypeName(local.type, module, projectClassMembers, moduleName, symbols.projectName);
            return `${mustByRef ? 'ByRef' : 'ByVal'} ${paramDeclarationOf(local)}`;
        }),
        ...byRef.map((local) => `ByRef ${paramDeclarationOf(local)}`),
    ];

    const returns = result ? ` As ${result.type}` : '';
    const keyword = result ? 'Function' : 'Sub';
    const signature = `Private ${keyword} ${newName}(${parameters.join(', ')})${returns}`;

    const indent = /^[ \t]*/.exec(selected)?.[0] ?? '    ';
    const bodyIndent = indent || '    ';
    const declarations = [...moved, ...(result ? [result] : [])]
        .map((local) => `${bodyIndent}Dim ${dimDeclarationOf(local)}`);

    const lines: string[] = [signature];
    if (declarations.length > 0) {
        lines.push(...declarations, '');
    }
    lines.push(...trimTrailingBlanks(splitLines(selected)));
    if (result) {
        lines.push(`${bodyIndent}${newName} = ${result.name}`);
    }
    lines.push(`End ${keyword}`);
    const extracted = lines.join(eol);

    /* ---- the call, and the caller ----------------------------------------------------------- */

    const argumentNames = [...inputs, ...byRef].map((local) => local.isArray ? `${local.name}()` : local.name);
    const call = result
        ? `${indent}${result.name} = ${newName}(${argumentNames.join(', ')})`
        : `${indent}${newName}${argumentNames.length > 0 ? ` ${argumentNames.join(', ')}` : ''}`;

    // Applied back to front so each splice keeps the offsets the next one was measured against.
    const edits: { start: number; end: number; text: string }[] = [
        { start: selectionStart, end: selectionEnd, text: call + eol },
    ];

    for (const local of moved) {
        const cut = cutDeclaration(local, source, starts, startLine, endLine);
        if (cut) {
            edits.push(cut);
        }
    }

    // Below the procedure it came from, where a reader looks for it.
    const after = toLineColumn(starts, Math.max(procedure.span.start, procedure.span.end - 1)).line;
    const insertAt = after < lineCount ? (starts[after] as number) : source.length;
    const leading = insertAt === source.length && !source.endsWith(eol) ? eol : '';
    edits.push({ start: insertAt, end: insertAt, text: `${leading}${eol}${extracted}${eol}` });

    const rewritten = applyOffsetEdits(source, edits);

    return {
        module: moduleName,
        source: rewritten,
        procedure: newName,
        signature,
        from: procedure.name,
    };
}

/** `End Sub`, `End Function`, `End Property`, for a refusal that names what it looked for. */
function closerOf(procedure: ProcedureNode): string {
    return procedure.procKind === 'Sub' ? 'End Sub'
        : procedure.procKind === 'Function' ? 'End Function'
            : 'End Property';
}

/** `name As Long`, `name() As String`, the text a parameter list wants. */
function paramDeclarationOf(local: Local): string {
    return `${local.name}${local.isArray ? '()' : ''} As ${local.type}`;
}

/** `name(1 To 5) As New Foo` / `name As String * 10`, preserving bounds, New, and fixed length on moved Dims. */
function dimDeclarationOf(local: Local): string {
    const arrayPart = local.isArray ? `(${local.arrayBounds ?? ''})` : '';
    const newPart = local.isNew ? 'New ' : '';
    const fixedPart = local.fixedLength ? ` * ${local.fixedLength}` : '';
    return `${local.name}${arrayPart} As ${newPart}${local.type}${fixedPart}`;
}

function lineTextAt(source: string, starts: readonly number[], line: number): string {
    const from = starts[line - 1] as number;
    const to = line < starts.length ? (starts[line] as number) : source.length;
    return source.slice(from, to);
}

function endsWithLineContinuation(lineText: string): boolean {
    const code = blankStringsAndComments(lineText).replace(/\r|\n/g, '').trimEnd();
    return /(?:^|[ \t])_$/.test(code);
}

function moduleNameCollisionKind(module: ReturnType<typeof parseModule>, lower: string): 'procedure' | 'declaration' | null {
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

/** Every node in a procedure body, blocks and their contents alike. */
function flatten(body: readonly BodyNode[]): BodyNode[] {
    const out: BodyNode[] = [];
    const visit = (nodes: readonly BodyNode[]): void => {
        for (const node of nodes) {
            out.push(node);
            const nested = (node as { body?: readonly BodyNode[] }).body;
            if (nested) {
                visit(nested);
            }
        }
    };
    visit(body);
    return out;
}

/**
 * Control flow, blocks and receivers that cross the selection's edge.
 *
 * Each of these would compile into something that does not mean what the original meant, and each
 * one is a check a suite can drive. Answers the refusal, or nothing when the selection is whole.
 */
function crossings(
    nodes: readonly BodyNode[],
    source: string,
    starts: readonly number[],
    procedureStart: number,
    procedureEnd: number,
    selected: string,
    startLine: number,
    endLine: number,
): string | undefined {
    const lineOf = (offset: number): number => toLineColumn(starts, offset).line;
    const body = stripComments(selected);

    for (const node of nodes) {
        const first = lineOf(node.span.start);
        const last = lineOf(Math.max(node.span.start, node.span.end - 1));
        const opens = first >= startLine && first <= endLine;
        const closes = last >= startLine && last <= endLine;
        const encloses = first < startLine && last > endLine;

        // A With the selection does not take whole leaves every leading dot without a receiver -
        // including the ordinary case where the whole selection sits INSIDE the block, which is
        // neither opening nor closing within it and so is invisible to the check below. Statements
        // inside a With that never use a dot move perfectly well, so the dots are what decide.
        if (node.kind === 'WithBlock' && (encloses || opens !== closes)) {
            if (encloses && !hasLeadingDot(body)) {
                continue;
            }

            return 'The selection is inside a With block, so its leading dots would have no receiver once they move. Select the whole With block, or take the statements that do not use it.';
        }

        // A block half in and half out: `If` without its `End If`, a `For` whose `Next` is below
        // the selection. Leaf statements have no inside to be half of.
        if ((node as { body?: readonly BodyNode[] }).body && opens !== closes) {
            return `The selection starts inside ${blockName(node.kind)} and ends outside it. Select whole blocks.`;
        }

        // Selecting across an ElseIf/Else branch boundary inside an enclosing If block extracts
        // uncompilable VBA (`Else without If`).
        if (node.kind === 'IfBlock' && encloses) {
            for (const branch of node.branches) {
                if (branch.branchKind === 'if') {
                    continue;
                }
                const headerFirst = lineOf(branch.headerSpan.start);
                const headerLast = lineOf(Math.max(branch.headerSpan.start, branch.headerSpan.end - 1));
                if (headerFirst <= endLine && headerLast >= startLine) {
                    const arm = branch.branchKind === 'elseif' ? 'ElseIf' : 'Else';
                    return `The selection crosses an ${arm} branch inside an If block. Select statements inside one branch, or select the whole If block.`;
                }
            }
            for (const child of node.body) {
                if (child.kind !== 'Statement' || !/^\s*(?:ElseIf|Else\s+If|Else)\b/i.test(child.raw)) {
                    continue;
                }
                const childFirst = lineOf(child.span.start);
                const childLast = lineOf(Math.max(child.span.start, child.span.end - 1));
                if (childFirst <= endLine && childLast >= startLine) {
                    return 'The selection crosses an Else or ElseIf branch inside an If block. Select statements inside one branch, or select the whole If block.';
                }
            }
        }

        // Selecting across a Case arm boundary inside an enclosing Select Case block extracts
        // uncompilable VBA (`Case without Select Case`).
        if (node.kind === 'SelectBlock' && encloses) {
            for (const child of node.body) {
                if (child.kind !== 'Statement' || !/^\s*Case\b/i.test(child.raw)) {
                    continue;
                }
                const childFirst = lineOf(child.span.start);
                const childLast = lineOf(Math.max(child.span.start, child.span.end - 1));
                if (childFirst <= endLine && childLast >= startLine) {
                    return 'The selection crosses a Case arm inside a Select Case block. Select statements inside one Case arm, or select the whole Select Case block.';
                }
            }
        }
    }

    if (/\bExit\s+(Sub|Function|Property)\b/i.test(body)) {
        return 'The selection leaves the procedure with Exit, which in a new procedure would only leave that one. Select code that runs to its end.';
    }

    // An Exit that leaves a loop is fine only when an enclosing loop of that kind came too.
    const selectionStart = starts[startLine - 1] as number;
    for (const match of body.matchAll(/\bExit\s+(For|Do|While)\b/gi)) {
        const loop = (match[1] as string).toLowerCase();
        const kind = loop === 'for' ? 'ForBlock' : loop === 'do' ? 'DoBlock' : 'WhileBlock';
        const exitOffset = selectionStart + (match.index ?? 0);
        const enclosing = nodes.some((node) => node.kind === kind
            && node.span.start <= exitOffset
            && exitOffset < node.span.end
            && lineOf(node.span.start) >= startLine
            && lineOf(Math.max(node.span.start, node.span.end - 1)) <= endLine);
        if (!enclosing) {
            return `The selection leaves a loop with Exit ${match[1]}, and the loop is outside it. Select the loop too.`;
        }
    }

    if (/\bResume\b/i.test(body)) {
        return 'The selection carries Resume, which resumes the procedure that handled the error. Extracting it would move where it resumes to.';
    }

    if (/(?:^|[\r\n:]|\bThen[ \t]+|\bElse[ \t]+)[ \t]*Return(?![\p{L}\p{M}\p{N}_])/imu.test(body)
        && !/\bGoSub\b/i.test(body)) {
        return 'The selection carries Return without a matching GoSub inside it. Select the GoSub and its subroutine together.';
    }

    const onErrorReset = /\bOn\s+(?:Local\s+)?Error\s+GoTo\s+(?:0|-1)\b/i.exec(body);
    if (onErrorReset && !/\bOn\s+(?:Local\s+)?Error\b/i.test(body.slice(0, onErrorReset.index))) {
        return 'The selection resets error handling with On Error GoTo 0 without its matching On Error handler. Select the whole error-handling block.';
    }

    // A jump whose landing place is not coming with it, and a landing place jumped to from
    // outside: both leave one half of the pair unable to see the other.
    const labelsInside = new Set(labelsOf(body).map((label) => label.toLowerCase()));
    for (const match of body.matchAll(/\b(?:GoTo|GoSub)\s+([\p{L}_][\p{L}\p{M}\p{N}_]*|\d+)/giu)) {
        const target = (match[1] as string).toLowerCase();
        if (target !== '0' && !labelsInside.has(target)) {
            return `The selection jumps to '${match[1]}', which is outside it. Select the label too, or leave the jump behind.`;
        }
    }

    if (labelsInside.size > 0) {
        const selectionFrom = starts[startLine - 1] as number;
        const selectionTo = endLine < starts.length ? (starts[endLine] as number) : source.length;
        const outside = stripComments(source.slice(procedureStart, Math.max(procedureStart, selectionFrom)))
            + stripComments(source.slice(Math.min(procedureEnd, selectionTo), procedureEnd));
        for (const match of outside.matchAll(/\b(?:GoTo|GoSub|Resume)\s+([\p{L}_][\p{L}\p{M}\p{N}_]*|\d+)/giu)) {
            if (labelsInside.has((match[1] as string).toLowerCase())) {
                return `'${match[1]}' is jumped to from outside the selection, so its label has to stay where it is.`;
            }
        }
    }

    return undefined;
}

/** The words a refusal uses for a block, article and all, from the parser's node kind. */
function blockName(kind: string): string {
    switch (kind) {
        case 'IfBlock': return 'an If block';
        case 'ForBlock': return 'a For loop';
        case 'DoBlock': return 'a Do loop';
        case 'WhileBlock': return 'a While loop';
        case 'WithBlock': return 'a With block';
        case 'SelectBlock': return 'a Select Case block';
        default: return 'a block';
    }
}

/**
 * A member access with nothing before the dot or bang, which is what a `With` block's receiver
 * supplies (including `.Prop`, `. Prop`, `.[Order Total]`, `!Field`, and `![Order Total]`).
 */
function hasLeadingDot(text: string): boolean {
    return /(^|[\s(,=+\-*/&<>^\\:])[.!][ \t]*[\p{L}_\[]/mu.test(text);
}

/** Line labels: `Fail:`, `10:`, and colonless numeric line numbers (`100 Debug.Print 2`) at line start. */
function labelsOf(text: string): string[] {
    const found: string[] = [];
    for (const line of splitLines(text)) {
        const named = /^[ \t]*([\p{L}_][\p{L}\p{M}\p{N}_]*):(?!=)/u.exec(line);
        if (named) {
            found.push(named[1] as string);
            continue;
        }
        const numeric = /^[ \t]*(\d+)(?::(?!=)|[ \t]+|$)/u.exec(line);
        if (numeric) {
            found.push(numeric[1] as string);
        }
    }
    return found;
}

/**
 * The text with comments (apostrophe and statement-start Rem) and string literals blanked, so a
 * keyword quoted in a message is not read as the statement it names. Length is preserved.
 */
function stripComments(text: string): string {
    return blankStringsAndComments(text);
}

/** Splits on any line ending without deciding which one the file uses. */
function splitLines(text: string): string[] {
    return text.split(/\r\n|\r|\n/);
}

/** Drops the empty lines a whole-line selection collects at its end. */
function trimTrailingBlanks(lines: string[]): string[] {
    const out = [...lines];
    while (out.length > 0 && !/\S/.test(out[out.length - 1] as string)) {
        out.pop();
    }
    return out;
}

/** Every local and parameter of one procedure, with what its declaration says about it. */
function localsOf(procedure: ProcedureNode, starts: readonly number[]): Local[] {
    const locals: Local[] = [];
    const procedureIsStatic = procedure.modifiers.some((one) => /^static$/i.test(one ?? ''));

    for (const parameter of procedure.params) {
        locals.push({
            name: parameter.name,
            type: parameter.asType ?? typeOfSuffix(parameter.typeSuffix),
            isArray: parameter.isArray,
            isNew: false,
            isParameter: true,
            isStatic: false,
            isConst: false,
            declaredAt: parameter.nameSpan ? toLineColumn(starts, parameter.nameSpan.start) : undefined,
            anchor: parameter.nameSpan?.start ?? parameter.span.start,
        });
    }

    for (const node of flatten(procedure.body)) {
        if (node.kind !== 'VariableGroup') {
            continue;
        }

        const group = node;
        for (const declaration of group.declarations) {
            locals.push({
                name: declaration.name,
                type: declaration.asType ?? typeOfSuffix(declaration.typeSuffix),
                isArray: declaration.isArray,
                arrayBounds: declaration.arrayBounds,
                isNew: declaration.isNew,
                fixedLength: declaration.fixedLength,
                isParameter: false,
                isStatic: !group.isConst && (procedureIsStatic || /^static$/i.test(group.modifier ?? '')),
                isConst: group.isConst,
                group,
                declaredAt: declaration.nameSpan ? toLineColumn(starts, declaration.nameSpan.start) : undefined,
                anchor: declaration.nameSpan?.start ?? declaration.span.start,
            });
        }
    }

    return locals;
}

/** `Long` from `&`, and so on; Variant when a declaration says nothing at all. */
function typeOfSuffix(suffix: string | undefined): string {
    switch (suffix) {
        case '%': return 'Integer';
        case '&': return 'Long';
        case '^': return 'LongLong';
        case '@': return 'Currency';
        case '!': return 'Single';
        case '#': return 'Double';
        case '$': return 'String';
        default: return 'Variant';
    }
}

/** Every use of one local in its own module, the declaration itself left out. */
function usesOf(
    local: Local,
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
): LocationPayload[] {
    const found = referencesFor(symbols, moduleName, source, local.anchor, true);
    return found
        .filter((one) => one.module.toLowerCase() === moduleName.toLowerCase())
        .filter((one) => !(local.declaredAt
            && one.line === local.declaredAt.line
            && one.column === local.declaredAt.column))
        .sort((a, b) => a.line - b.line || a.column - b.column);
}

/** Whether the selection mentions this local at all. */
function usedIn(
    local: Local,
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    startLine: number,
    endLine: number,
): boolean {
    return usesOf(local, symbols, moduleName, source)
        .some((one) => one.line >= startLine && one.line <= endLine);
}

/**
 * What the selection does with one local, in the terms the signature is decided in.
 *
 * `readsBeforeWriting` is the one that matters most: a local the selection reads before it assigns
 * anything to it needs the caller's value, and one it assigns first does not. That single fact is
 * the difference between a parameter and a local of the new procedure, and it is the analyzer's
 * answer rather than this file's guess.
 */
function usageOf(
    local: Local,
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    startLine: number,
    endLine: number,
): Usage {
    const uses = usesOf(local, symbols, moduleName, source);
    const inside = uses.filter((one) => one.line >= startLine && one.line <= endLine);
    const before = uses.filter((one) => one.line < startLine);
    const after = uses.filter((one) => one.line > endLine);

    const reads = (one: LocationPayload): boolean => one.kind === 'read' || one.kind === 'readwrite';
    const writes = (one: LocationPayload): boolean => one.kind === 'write' || one.kind === 'readwrite';

    // BY LINE, NOT BY COLUMN, because a statement evaluates its right-hand side before it assigns.
    // `total = total + step` reports the write at column 5 and the read at column 13, so reading
    // them in column order says the callee writes total before it reads it - and the extraction
    // then makes it the return value instead of a ByRef parameter, silently dropping the caller's
    // running total. A read anywhere on the first line that writes counts as reading first, which
    // also errs the safe way: passing a value the callee did not need costs an argument, and not
    // passing one it did costs the developer their data.
    const firstWriteLine = Math.min(...inside.filter(writes).map((one) => one.line), Number.POSITIVE_INFINITY);

    return {
        readsBeforeWriting: inside.some((one) => reads(one) && one.line <= firstWriteLine),
        writesInside: inside.some(writes),
        readsInside: inside.some(reads),
        readsAfter: after.some(reads),
        usedBefore: before.length > 0,
        usedAfter: after.length > 0,
        usedInside: inside.length > 0,
    };
}

/**
 * The span to cut when a Dim moves into the new procedure.
 *
 * A group declaring one name goes whole, line and all. A group declaring several - `Dim i As Long,
 * j As Long` - is left alone: cutting one name out of it is a text edit on a line the developer
 * wrote deliberately, and the cost of leaving it is an unused local, which the analyzer already
 * reports.
 */
function cutDeclaration(
    local: Local,
    source: string,
    starts: readonly number[],
    startLine: number,
    endLine: number,
): { start: number; end: number; text: string } | undefined {
    const group = local.group;
    if (!group || group.declarations.length !== 1) {
        return undefined;
    }

    const first = toLineColumn(starts, group.span.start).line;
    const last = toLineColumn(starts, Math.max(group.span.start, group.span.end - 1)).line;
    if (first !== last) {
        return undefined;
    }

    // Inside the selection already: it moves with the text, and cutting it as well would take the
    // line out of the new procedure too.
    if (first >= startLine && first <= endLine) {
        return undefined;
    }

    if (hasSiblingStatementOnLine(source, starts, first, group.span.start, group.span.end)) {
        return undefined;
    }

    const from = starts[first - 1] as number;
    const to = first < starts.length ? (starts[first] as number) : source.length;
    return { start: from, end: to, text: '' };
}
