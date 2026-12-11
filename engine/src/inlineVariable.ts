/*
 * Inline Variable: a local replaced by what it was assigned, and its declaration taken away.
 *
 * The inverse of Extract Variable, and the one of these with a trap VBA sets that no other
 * language does.
 *
 * PARENTHESES ARE NOT FREE HERE. Everywhere else, wrapping an inlined expression in brackets keeps
 * precedence and costs nothing. In VBA, `Foo x` passes `x` by reference and `Foo (x)` passes it by
 * value - the brackets are not grouping, they are an evaluation - so an inliner that parenthesises
 * to be safe about precedence silently changes how every call site binds. There is no way to have
 * both without deciding, per use, whether that use is an argument position, and that is a question
 * about the caller's signature which this cannot always answer.
 *
 * So only an ATOMIC initialiser is inlined: a literal, or one name with its member chain. Those
 * need no brackets at any precedence and mean the same thing in an argument position as out of
 * one. It covers what people actually reach for - `Set ws = Sheet1` used five times, `n = 0` used
 * twice - and everything else is refused in words rather than transformed on a guess.
 *
 * The second trap is evaluation count. Inlining a variable read three times evaluates its
 * initialiser three times, which changes behaviour the moment the expression has a side effect,
 * and VBA says nothing about which expressions are pure. An atomic initialiser is either a literal
 * or a name, and reading either has no side effect - so the atomic rule settles this one too.
 */

import { parseModule, type BodyNode, type ExprNode, type ProcedureNode, type VariableGroupNode } from '../../../xlide_vscode/src/analyzer';
import { definitionsFor, lineStarts, referencesFor, toLineColumn, type ProjectSymbols } from './navigation';
import { applyOffsetEdits, blankStringsAndComments, hasSiblingStatementOnLine, precededByMemberOp } from './refactorUtils';
import type { InlineVariableResult, LocationPayload } from './protocol';

/** Zero-arg VBA runtime functions whose value can change across reads or trigger side effects. */
const IMPURE_RUNTIME_FUNCTIONS = new Set([
    'command', 'curdir', 'date', 'doevents', 'environ', 'error', 'freefile',
    'inputbox', 'msgbox', 'now', 'rnd', 'time', 'timer',
]);

/**
 * An initialiser that can stand anywhere the name stood: a literal, or a single name with an
 * optional member chain and no call.
 *
 * The `(` is what excludes a call and an index alike, deliberately: `Cells(1, 1)` is atomic to a
 * reader and is a call to VBA, so inlining it into three places calls it three times. An operator
 * anywhere is excluded because it would need brackets, which is the trap above.
 */
const ATOMIC = /^(?:"(?:[^"]|"")*"|#[^#]*#|-?\d[\d.]*(?:[eE][+-]?\d+)?[&%@!#]?|(?:True|False|Nothing|Empty|Null)|[\p{L}_][\p{L}\p{M}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{M}\p{N}_]*)*)$/u;

export function inlineVariableFor(
    symbolsWhenNeeded: ProjectSymbols | (() => ProjectSymbols),
    moduleName: string,
    source: string,
    offset: number,
): InlineVariableResult {
    const refuse = (why: string): InlineVariableResult => ({ refused: why });

    const module = parseModule(source);
    const procedure = module.members.find(
        (member): member is ProcedureNode => member.kind === 'Procedure'
            && member.span.start <= offset && member.span.end >= offset);

    if (!procedure) {
        return refuse('Put the caret on a local variable inside a procedure.');
    }

    const named = identifierAt(source, offset);
    if (!named) {
        return refuse('There is no name here to inline.');
    }

    if (precededByMemberOp(source, named.start)) {
        return refuse(`'${named.name}' is a member access, not a local variable.`);
    }

    if (procedure.params.some((one) => one.name.toLowerCase() === named.name.toLowerCase())) {
        return refuse(`'${named.name}' is a parameter, whose value comes from the caller. Inlining it would mean deciding what every caller passes.`);
    }

    const starts = lineStarts(source);
    let group: VariableGroupNode | undefined;
    let declared: { name: string; line: number; column: number; anchor: number; anchorEnd: number } | undefined;

    for (const node of flatten(procedure.body)) {
        if (node.kind !== 'VariableGroup') {
            continue;
        }

        const found = node.declarations.find((one) => one.name.toLowerCase() === named.name.toLowerCase());
        if (found?.nameSpan) {
            group = node;
            const at = toLineColumn(starts, found.nameSpan.start);
            declared = {
                name: found.name,
                line: at.line,
                column: at.column,
                anchor: found.nameSpan.start,
                anchorEnd: found.nameSpan.end,
            };
            break;
        }
    }

    if (!group || !declared) {
        return refuse(`'${named.name}' is not a local declared in '${procedure.name}'. Only a local can be inlined.`);
    }

    if (group.isConst) {
        return refuse(`'${declared.name}' is a Const, which is already a name for a value. Removing it is an edit, not a refactoring.`);
    }

    if (/^static$/i.test(group.modifier ?? '')
        || procedure.modifiers.some((one) => /^static$/i.test(one ?? ''))) {
        return refuse(`'${declared.name}' is Static, so its value persists across calls and cannot be inlined.`);
    }

    if (group.declarations.length > 1) {
        return refuse(`'${declared.name}' shares its declaration with other names. Give it a line of its own first.`);
    }

    // Built only now: every refusal above is answered from the text alone, and the lightbulb asks
    // about any word under the caret before it knows whether the word is a local.
    const symbols = typeof symbolsWhenNeeded === 'function' ? symbolsWhenNeeded() : symbolsWhenNeeded;
    const allRefs = referencesFor(symbols, moduleName, source, declared.anchor, true)
        .filter((one) => one.module.toLowerCase() === moduleName.toLowerCase())
        .filter((one) => {
            const refOffset = (starts[one.line - 1] as number) + one.column - 1;
            return refOffset >= procedure.span.start
                && refOffset < procedure.span.end
                && !precededByMemberOp(source, refOffset);
        });

    const caretOnLocal = (offset >= declared.anchor && offset <= declared.anchorEnd)
        || allRefs.some((one) => {
            const refOffset = (starts[one.line - 1] as number) + one.column - 1;
            return offset >= refOffset && offset <= refOffset + one.length;
        });
    if (!caretOnLocal) {
        return refuse(`'${named.name}' here does not refer to the local variable '${declared.name}'.`);
    }

    const uses = allRefs
        .filter((one) => !(one.line === declared.line && one.column === declared.column))
        .sort((a, b) => a.line - b.line || a.column - b.column);

    const writes = uses.filter((one) => one.kind === 'write' || one.kind === 'readwrite');
    const reads = uses.filter((one) => one.kind === 'read' || one.kind === 'readwrite');

    if (writes.length === 0) {
        return refuse(`'${declared.name}' is never assigned, so there is nothing to inline in its place.`);
    }

    if (writes.length > 1) {
        return refuse(`'${declared.name}' is assigned ${writes.length} times, so it does not stand for one value. Inlining it would have to choose which.`);
    }

    if (reads.length === 0) {
        return refuse(`'${declared.name}' is assigned and never read, so inlining it would leave nothing behind. Remove it instead.`);
    }

    const assignment = writes[0] as LocationPayload;
    if (reads.some((one) => one.line < assignment.line
        || (one.line === assignment.line && one.column < assignment.column))) {
        return refuse(`'${declared.name}' is read before it is assigned, so its value is not the same everywhere it appears.`);
    }

    if (reads.some((one) => one.line === assignment.line)) {
        return refuse(`'${declared.name}' references itself in its own assignment, so it cannot be inlined.`);
    }

    const byRefLocalCallee = findByRefArgumentCallee(
        procedure.body,
        declared.name.toLowerCase(),
        symbols,
        moduleName,
        source,
    );
    if (byRefLocalCallee) {
        return refuse(`'${declared.name}' is passed ByRef to '${byRefLocalCallee}', so inlining it could change what gets modified.`);
    }

    /* ---- the initialiser ---------------------------------------------------------------------- */

    const assignedLine = assignment.line;
    const lineStart = starts[assignedLine - 1] as number;
    const lineEnd = assignedLine < starts.length ? (starts[assignedLine] as number) : source.length;
    const text = source.slice(lineStart, lineEnd);

    const equals = text.indexOf('=');
    if (equals < 0) {
        return refuse(`'${declared.name}' is not assigned with '=' on its own line, which is the only shape this can read.`);
    }

    // `Set x = ...` and `x = ...` both, and nothing else on the line: a colon-joined statement or
    // a continuation would put more than one thing in what is read as the value.
    const before = text.slice(0, equals);
    if (!new RegExp(`^\\s*(?:Set\\s+)?${escaped(declared.name)}\\s*$`, 'iu').test(before)) {
        return refuse(`The line assigning '${declared.name}' does more than assign it, so what it stands for cannot be read from it.`);
    }

    const value = text.slice(equals + 1).replace(/\r|\n/g, '').trim();
    if (value.endsWith('_')) {
        return refuse(`'${declared.name}' is assigned over more than one line. Put the value on one line first.`);
    }

    if (value.length === 0) {
        return refuse(`'${declared.name}' is assigned nothing this can read.`);
    }

    if (!ATOMIC.test(value)) {
        return refuse(`'${declared.name}' stands for '${value}', which is not a literal or a plain name. Inlining it would need brackets, and in VBA brackets around an argument pass it by value instead of by reference - so this one has to be done by hand.`);
    }

    // Refuse when the assignment sits inside a branch or loop (including a specific If/ElseIf/Else
    // arm, Select Case arm, or single-line If) that does not enclose every read.
    const assignOffset = lineStart + assignment.column - 1;
    if (isInsideSingleLineIf(procedure.body, assignOffset)) {
        return refuse(`'${declared.name}' is assigned inside a single-line If branch, so it cannot be inlined safely.`);
    }
    const enclosing = enclosingScopesAt(procedure.body, assignOffset);
    for (const read of reads) {
        const readOffset = (starts[read.line - 1] as number) + read.column - 1;
        if (enclosing.some((scope) => readOffset < scope.start || readOffset > scope.end)) {
            return refuse(`'${declared.name}' is assigned inside a conditional or loop block that does not enclose all of its reads.`);
        }
    }

    // Refuse if any read carries a type-declaration suffix (`s$` -> `"hi"$`).
    for (const read of reads) {
        const readEnd = (starts[read.line - 1] as number) + read.column - 1 + read.length;
        const suffix = source[readEnd];
        if (suffix !== undefined && ('%&@#$'.includes(suffix)
            || (suffix === '!' && !/[\p{L}_\[]/u.test(source[readEnd + 1] ?? '')))) {
            return refuse(`'${declared.name}' is read with a type suffix ('${suffix}'), so inlining '${value}' would produce invalid syntax.`);
        }
    }

    // Refuse when a GoTo before the assignment can jump to a label after the assignment, bypassing it.
    const postLabels = labelsInCode(blankStringsAndComments(source.slice(lineEnd, procedure.span.end)));
    if (postLabels.size > 0) {
        const preCode = blankStringsAndComments(source.slice(procedure.span.start, lineStart));
        for (const match of preCode.matchAll(/\bGoTo\s+([\p{L}_][\p{L}\p{M}\p{N}_]*|\d+)/giu)) {
            const target = (match[1] as string).toLowerCase();
            if (target !== '0' && postLabels.has(target)) {
                return refuse(`'${declared.name}' can be bypassed by GoTo '${match[1]}', so it cannot be inlined safely.`);
            }
        }
    }

    // In VBA `^` binds tighter than unary `-`, so inlining `-2` into `x ^ 2` changes 4 to -4.
    if (value.startsWith('-')) {
        for (const read of reads) {
            const afterRead = (starts[read.line - 1] as number) + read.column - 1 + read.length;
            let probe = afterRead;
            while (probe < source.length && (source[probe] === ' ' || source[probe] === '\t')) {
                probe += 1;
            }
            if (source[probe] === '^') {
                return refuse(`'${declared.name}' is negative and raised to a power ('^'), where inlining '${value}' would change operator precedence.`);
            }
        }
    }

    // When inlining a variable or member chain (`x = y` or `x = obj.Prop`), refuse if any segment
    // is mutated between the assignment and the last read (extended to the end of any enclosing
    // loop that encloses a read without enclosing the assignment, since later loop iterations see
    // mutations after the read).
    const isKeywordLiteral = /^(?:true|false|nothing|empty|null)$/i.test(value);
    if (!isKeywordLiteral && /^[\p{L}_]/u.test(value)) {
        const rhsOffsetInLine = text.indexOf(value, equals + 1);
        if (rhsOffsetInLine >= 0) {
            const segments = value.split('.');
            const lastSeg = (segments[segments.length - 1] as string).toLowerCase();
            const isImpureRuntime = (segments.length === 1 && IMPURE_RUNTIME_FUNCTIONS.has(lastSeg))
                || (segments.length === 2 && segments[0]!.toLowerCase() === 'vba' && IMPURE_RUNTIME_FUNCTIONS.has(lastSeg));
            if (isImpureRuntime) {
                return refuse(`'${value}' is a function call whose value can change or have side effects across reads, so it cannot be inlined.`);
            }

            const rhsAbsStart = lineStart + rhsOffsetInLine;
            const leafAbsStart = rhsAbsStart + value.length - (segments[segments.length - 1] as string).length;
            if (resolvesToCallable(symbols, moduleName, source, segments, rhsAbsStart, leafAbsStart)) {
                return refuse(`'${value}' resolves to a Function or Property Get call, so inlining it could repeat side effects or change evaluation count.`);
            }

            const lastRead = reads[reads.length - 1] as LocationPayload;
            let mutationWindowEnd = (starts[lastRead.line - 1] as number) + lastRead.column - 1;
            for (const read of reads) {
                const readOffset = (starts[read.line - 1] as number) + read.column - 1;
                for (const scope of enclosingScopesAt(procedure.body, readOffset)) {
                    if (scope.isLoop && (assignOffset < scope.start || assignOffset > scope.end)) {
                        mutationWindowEnd = Math.max(mutationWindowEnd, scope.end);
                    }
                }
            }

            let segPos = rhsAbsStart;
            let memberChainUnresolved = false;
            for (let s = 0; s < segments.length; s += 1) {
                const segment = segments[s] as string;
                const segUses = referencesFor(symbols, moduleName, source, segPos, false)
                    .filter((one) => one.module.toLowerCase() === moduleName.toLowerCase());
                if (s > 0 && segUses.length === 0) {
                    memberChainUnresolved = true;
                }
                const mutated = segUses.some((one) => {
                    if (one.kind !== 'write' && one.kind !== 'readwrite') {
                        return false;
                    }
                    const useOffset = (starts[one.line - 1] as number) + one.column - 1;
                    return useOffset > assignOffset && useOffset < mutationWindowEnd;
                });
                if (mutated) {
                    return refuse(`'${value}' is modified before '${declared.name}' finishes being read, so inlining it would change the value.`);
                }
                segPos += segment.length + 1;
            }

            const byRefRhsCallee = findByRefArgumentCallee(
                procedure.body,
                (segments[0] as string).toLowerCase(),
                symbols,
                moduleName,
                source,
                { after: assignOffset, before: mutationWindowEnd },
            );
            if (byRefRhsCallee) {
                return refuse(`'${value}' is passed ByRef to '${byRefRhsCallee}' before '${declared.name}' finishes being read, so inlining it could change the value.`);
            }

            if (memberChainUnresolved && mutationWindowEnd > lineEnd) {
                // Late-bound / Variant member chains may not resolve member writes via referencesFor;
                // conservatively detect direct assignments to the chain or leaf member in the window.
                const windowCode = blankStringsAndComments(source.slice(lineEnd, mutationWindowEnd));
                const leaf = segments[segments.length - 1] as string;
                const writeRe = new RegExp(
                    `(?:^|[\\r\\n:]|\\bThen(?=[ \\t])|\\bElse(?=[ \\t]))[ \\t]*(?:(?:Let|Set)[ \\t]+)?(?:${escaped(value)}|\\.${escaped(leaf)})[ \\t]*=(?!=)`,
                    'iu',
                );
                if (writeRe.test(windowCode)) {
                    return refuse(`'${value}' is modified before '${declared.name}' finishes being read, so inlining it would change the value.`);
                }
            }
        }
    }

    /* ---- the edits ------------------------------------------------------------------------------ */

    const edits: { start: number; end: number; text: string }[] = [];

    for (const read of reads) {
        const at = (starts[read.line - 1] as number) + read.column - 1;
        edits.push({ start: at, end: at + read.length, text: value });
    }

    // The assignment line and the declaration line go whole. Both are statements of their own by
    // the checks above, so nothing else is on them.
    edits.push({ start: lineStart, end: lineEnd, text: '' });

    const declaredFrom = toLineColumn(starts, group.span.start).line;
    const declaredTo = toLineColumn(starts, Math.max(group.span.start, group.span.end - 1)).line;
    if (declaredFrom !== declaredTo) {
        return refuse(`'${declared.name}' is declared over more than one line, which this cannot rewrite safely.`);
    }

    if (hasSiblingStatementOnLine(source, starts, declaredFrom, group.span.start, group.span.end)) {
        return refuse(`'${declared.name}' shares its declaration line with another statement. Put it on its own line first.`);
    }

    edits.push({
        start: starts[declaredFrom - 1] as number,
        end: declaredFrom < starts.length ? (starts[declaredFrom] as number) : source.length,
        text: '',
    });

    const rewritten = applyOffsetEdits(source, edits);

    return {
        module: moduleName,
        source: rewritten,
        variable: declared.name,
        value,
        replaced: reads.length,
    };
}

/** The identifier covering an offset, with its span. */
function identifierAt(source: string, offset: number): { name: string; start: number; end: number } | null {
    const isPart = (at: number): boolean =>
        at >= 0 && at < source.length && /[\p{L}\p{M}\p{N}_]/u.test(source[at] as string);

    if (!isPart(offset) && !isPart(offset - 1)) {
        return null;
    }

    let start = offset;
    while (isPart(start - 1)) {
        start -= 1;
    }

    let end = offset;
    while (isPart(end)) {
        end += 1;
    }

    const word = source.slice(start, end);
    return /^[\p{L}_]/u.test(word) ? { name: word, start, end } : null;
}

function labelsInCode(blankedCode: string): Set<string> {
    const labels = new Set<string>();
    for (const line of blankedCode.split(/\r\n|\r|\n/)) {
        const named = /^[ \t]*([\p{L}_][\p{L}\p{M}\p{N}_]*):(?!=)/u.exec(line);
        if (named) {
            labels.add((named[1] as string).toLowerCase());
            continue;
        }
        const numeric = /^[ \t]*(\d+)(?::(?!=)|[ \t]+|$)/u.exec(line);
        if (numeric) {
            labels.add(numeric[1] as string);
        }
    }
    return labels;
}

function isCallableKind(kind: string): boolean {
    return kind === 'function' || kind === 'propertyGet' || kind === 'declare' || kind === 'sub';
}

function resolvesToCallable(
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    segments: readonly string[],
    rhsAbsStart: number,
    leafAbsStart: number,
): boolean {
    if (segments.length === 1) {
        const direct = symbols.project.resolveDefinition(moduleName, segments[0] as string, rhsAbsStart);
        return direct.some((sym) => isCallableKind(sym.kind));
    }

    if (segments.length === 2 && symbols.byModule.has(segments[0]!.toLowerCase())) {
        const qualified = symbols.project.resolveQualifiedDefinition(segments[0] as string, segments[1] as string);
        if (qualified.some((sym) => isCallableKind(sym.kind))) {
            return true;
        }
    }

    const defs = definitionsFor(symbols, moduleName, source, leafAbsStart);
    for (const def of defs) {
        const home = symbols.byModule.get(def.module.toLowerCase());
        const doc = symbols.project.documentSymbols(def.module);
        if (!home || !doc?.children) {
            continue;
        }
        const homeStarts = lineStarts(home.source);
        const defOffset = (homeStarts[def.line - 1] ?? 0) + def.column - 1;
        if (doc.children.some((child) => isCallableKind(child.kind) && child.nameSpan.start === defOffset)) {
            return true;
        }
    }
    return false;
}

/** A name as a regular expression, so a name with no special characters still matches literally. */
function escaped(name: string): string {
    return name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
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

interface ControlScope {
    start: number;
    end: number;
    isLoop: boolean;
}

function isInsideSingleLineIf(body: readonly BodyNode[], offset: number): boolean {
    for (const node of body) {
        if (node.span.start > offset || offset > node.span.end) {
            continue;
        }
        if ((node.kind === 'Assignment' || node.kind === 'Call' || node.kind === 'Statement')
            && node.singleLineIfTail) {
            return true;
        }
        if (node.kind === 'Statement'
            && node.singleLineIfBranches
            && node.singleLineIfBranches.some((branch) => offset >= branch.start && offset <= branch.end)) {
            return true;
        }
        const nested = (node as { body?: readonly BodyNode[] }).body;
        if (nested && isInsideSingleLineIf(nested, offset)) {
            return true;
        }
    }
    return false;
}

/**
 * Control-flow scopes (exact IfBranch arms, Select Case arms, loops, and With blocks) enclosing
 * `offset`. Using branch/arm spans rather than the outer IfBlock/SelectBlock prevents inlining
 * across mutually exclusive ElseIf/Else or Case arms.
 */
function enclosingScopesAt(body: readonly BodyNode[], offset: number): ControlScope[] {
    const scopes: ControlScope[] = [];
    const visit = (nodes: readonly BodyNode[]): void => {
        for (const node of nodes) {
            if (node.span.start > offset || offset > node.span.end) {
                continue;
            }
            if (node.kind === 'IfBlock') {
                const branch = node.branches.find((arm) => arm.span.start <= offset && offset <= arm.span.end);
                if (branch) {
                    scopes.push({ start: branch.span.start, end: branch.span.end, isLoop: false });
                    visit(branch.body);
                } else {
                    scopes.push({ start: node.span.start, end: node.span.end, isLoop: false });
                    visit(node.body);
                }
                continue;
            }
            if (node.kind === 'SelectBlock') {
                const armIndices: number[] = [];
                for (let i = 0; i < node.body.length; i += 1) {
                    const child = node.body[i] as BodyNode;
                    if (child.kind === 'Statement' && /^\s*Case\b/i.test(child.raw)) {
                        armIndices.push(i);
                    }
                }
                let matchedArm = false;
                for (let k = 0; k < armIndices.length; k += 1) {
                    const idx = armIndices[k] as number;
                    const nextIdx = k + 1 < armIndices.length ? (armIndices[k + 1] as number) : node.body.length;
                    const armStart = (node.body[idx] as BodyNode).span.start;
                    const armEnd = nextIdx < node.body.length
                        ? (node.body[nextIdx] as BodyNode).span.start
                        : node.span.end;
                    if (offset >= armStart && offset <= armEnd) {
                        scopes.push({ start: armStart, end: armEnd, isLoop: false });
                        visit(node.body.slice(idx + 1, nextIdx));
                        matchedArm = true;
                        break;
                    }
                }
                if (!matchedArm) {
                    scopes.push({ start: node.span.start, end: node.span.end, isLoop: false });
                    visit(node.body);
                }
                continue;
            }
            const nested = (node as { body?: readonly BodyNode[] }).body;
            if (!nested) {
                continue;
            }
            const isLoop = node.kind === 'ForBlock' || node.kind === 'DoBlock' || node.kind === 'WhileBlock';
            scopes.push({ start: node.span.start, end: node.span.end, isLoop });
            visit(nested);
        }
    };
    visit(body);
    return scopes;
}

/**
 * Finds a project procedure call where `varLower` is passed as a bare (unparenthesized) argument
 * to a parameter that is not explicitly `ByVal` (VBA defaults to `ByRef`).
 */
function findByRefArgumentCallee(
    body: readonly BodyNode[],
    varLower: string,
    symbols: ProjectSymbols,
    moduleName: string,
    source: string,
    window?: { after: number; before: number },
): string | null {
    const parsedCache = new Map<string, ReturnType<typeof parseModule>>();
    const calleeNameOffset = (callee: ExprNode): number => {
        if (callee.exprKind === 'MemberAccessExpr') {
            return callee.memberSpan?.start ?? callee.span.start;
        }
        return callee.span.start;
    };
    const calleeDisplayName = (callee: ExprNode): string => {
        if (callee.exprKind === 'MemberAccessExpr') {
            return callee.member;
        }
        if (callee.exprKind === 'IdentifierExpr') {
            return callee.name;
        }
        return source.slice(callee.span.start, callee.span.end).trim();
    };

    const isByRefParam = (callee: ExprNode, argIndex: number, argName: string | undefined): boolean => {
        const defs = definitionsFor(symbols, moduleName, source, calleeNameOffset(callee));
        for (const def of defs) {
            const entry = symbols.byModule.get(def.module.toLowerCase());
            if (!entry) {
                continue;
            }
            let parsed = parsedCache.get(entry.moduleName.toLowerCase());
            if (!parsed) {
                parsed = parseModule(entry.source);
                parsedCache.set(entry.moduleName.toLowerCase(), parsed);
            }
            const targetProc = parsed.members.find(
                (m): m is ProcedureNode => m.kind === 'Procedure'
                    && m.name.toLowerCase() === calleeDisplayName(callee).toLowerCase(),
            );
            if (!targetProc) {
                continue;
            }
            const param = argName
                ? targetProc.params.find((p) => p.name.toLowerCase() === argName.toLowerCase())
                : targetProc.params[argIndex];
            if (!param) {
                continue;
            }
            const paramText = entry.source.slice(param.span.start, param.span.end);
            if (!/^\s*(?:optional\s+)?byval\b/i.test(paramText)) {
                return true;
            }
        }
        return false;
    };

    const checkCall = (
        callee: ExprNode,
        args: readonly { name?: string | null; value?: ExprNode | null }[],
        spanStart: number,
    ): string | null => {
        if (window && (spanStart <= window.after || spanStart >= window.before)) {
            return null;
        }
        for (let i = 0; i < args.length; i += 1) {
            const arg = args[i];
            const val = arg?.value;
            if (val?.exprKind === 'IdentifierExpr' && val.name.toLowerCase() === varLower) {
                if (isByRefParam(callee, i, arg?.name ?? undefined)) {
                    return calleeDisplayName(callee);
                }
            }
        }
        return null;
    };

    const visitExpr = (expr: ExprNode | null | undefined): string | null => {
        if (!expr) {
            return null;
        }
        switch (expr.exprKind) {
            case 'IndexExpr': {
                const hit = checkCall(expr.callee, expr.args, expr.span.start);
                if (hit) {
                    return hit;
                }
                const fromCallee = visitExpr(expr.callee);
                if (fromCallee) {
                    return fromCallee;
                }
                for (const arg of expr.args) {
                    const fromArg = visitExpr(arg.value);
                    if (fromArg) {
                        return fromArg;
                    }
                }
                return null;
            }
            case 'MemberAccessExpr':
                return visitExpr(expr.object);
            case 'ParenExpr':
                return visitExpr(expr.inner);
            case 'UnaryExpr':
                return visitExpr(expr.operand);
            case 'BinaryExpr':
                return visitExpr(expr.left) ?? visitExpr(expr.right);
            default:
                return null;
        }
    };

    const visitNodes = (nodes: readonly BodyNode[]): string | null => {
        for (const node of nodes) {
            if (node.kind === 'Call') {
                const hit = checkCall(node.callee, node.args, node.span.start);
                if (hit) {
                    return hit;
                }
                const fromCallee = visitExpr(node.callee);
                if (fromCallee) {
                    return fromCallee;
                }
                for (const arg of node.args) {
                    const fromArg = visitExpr(arg.value);
                    if (fromArg) {
                        return fromArg;
                    }
                }
            } else if (node.kind === 'Assignment') {
                const hit = visitExpr(node.lhs) ?? visitExpr(node.rhs);
                if (hit) {
                    return hit;
                }
            }

            const nested = (node as { body?: readonly BodyNode[] }).body;
            if (nested) {
                const fromNested = visitNodes(nested);
                if (fromNested) {
                    return fromNested;
                }
            }
        }
        return null;
    };

    return visitNodes(body);
}
