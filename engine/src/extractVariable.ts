/*
 * Extract Variable: a selected expression given a name.
 *
 * `Sheets("Data").Range("A1").Value` written twice on one line is the ordinary shape of VBA, and
 * naming it means retyping the whole thing plus a Dim plus a type. That is the refactoring people
 * reach for most after rename, and it needed one fact this product could not derive: what type the
 * selected expression has, and whether assigning it needs `Set`. VBA has no assignment form that
 * works for both an object and a value, so guessing emits a line that does not compile.
 *
 * The analyzer answers it now - `resolveExpressionType` (xlide_vscode#61) - so this is a lookup
 * and two edits: the declaration and its assignment above the statement, and the selection
 * replaced by the name.
 *
 * ONLY THE SELECTION IS REPLACED, not every occurrence of the same text. Extracting an expression
 * that appears three times and evaluating it once is a behaviour change whenever the expression
 * has a side effect - a function call, a Range read that fires a formula - and nothing in VBA
 * says which expressions are pure. A developer who wants the other two replaced can see the name
 * and replace them.
 */

import {
    parseModule,
    resolveExpressionType,
    tokenizeCached,
    type BodyNode,
    type ExprNode,
    type ProcedureNode,
} from '../../../xlide_vscode/src/analyzer';
import { assembleContext } from './moduleContext';
import { lineStarts, toLineColumn } from './navigation';
import { blankStringsAndComments, precededByMemberOp } from './refactorUtils';
import type { ExtractVariableParams, ExtractVariableResult, ModulePayload } from './protocol';

/** The same rule the rename box applies: a letter, then letters, digits and underscores. */
const IDENTIFIER = /^\p{L}[\p{L}\p{M}\p{N}_]{0,254}$/u;

/** Keywords a declaration cannot be named after. The analyzer catches the rest on the next pass. */
const RESERVED = new Set([
    'as', 'byref', 'byval', 'call', 'case', 'const', 'dim', 'do', 'each', 'else', 'elseif', 'end',
    'error', 'exit', 'false', 'for', 'function', 'get', 'goto', 'if', 'in', 'is', 'let', 'loop',
    'me', 'new', 'next', 'nothing', 'null', 'on', 'option', 'private', 'property', 'public',
    'redim', 'resume', 'return', 'select', 'set', 'sub', 'then', 'to', 'true', 'until', 'wend',
    'while', 'with',
]);

export function extractVariableFor(
    seeded: readonly ModulePayload[],
    params: ExtractVariableParams & { source: string },
): ExtractVariableResult {
    const refuse = (why: string): ExtractVariableResult => ({ refused: why });
    const { source, newName } = params;

    if (!IDENTIFIER.test(newName)) {
        return refuse(`'${newName}' is not a VBA name. A name starts with a letter and holds letters, digits and underscores.`);
    }

    if (RESERVED.has(newName.toLowerCase())) {
        return refuse(`'${newName}' is a VBA keyword.`);
    }

    const rawStart = Math.min(params.startOffset, params.endOffset);
    const rawEnd = Math.max(params.startOffset, params.endOffset);
    if (rawStart < 0 || rawEnd > source.length || rawStart === rawEnd) {
        return refuse('Select the expression to give a name to.');
    }

    let start = rawStart;
    let end = rawEnd;
    while (start < end && (source[start] === ' ' || source[start] === '\t')) {
        start += 1;
    }
    while (end > start && (source[end - 1] === ' ' || source[end - 1] === '\t')) {
        end -= 1;
    }
    if (start === end) {
        return refuse('Select the expression to give a name to.');
    }

    const module = parseModule(source);
    const procedure = module.members.find(
        (member): member is ProcedureNode => member.kind === 'Procedure'
            && member.span.start <= start && member.span.end >= end);

    if (!procedure) {
        return refuse('Select an expression inside a procedure. A declaration outside one has nowhere to put the variable.');
    }

    // The statement the selection sits in, which is what the declaration goes above. The INNERMOST
    // one: a block's span contains its body, and inserting above the `If` rather than above the
    // line inside it would move the expression out of the branch that guards it.
    const statement = innermost(procedure.body, start, end);
    if (!statement) {
        return refuse('Select an expression inside a statement.');
    }

    if (statement.kind === 'VariableGroup') {
        return refuse('That is part of a declaration, not an expression that can be given a name.');
    }

    // Inserting a declaration above an ElseIf or Case header places it at the tail of the
    // preceding branch (or before the first Case, which does not compile).
    if (statement.kind === 'Statement' && /^\s*(?:ElseIf|Else\s+If|Case)\b/i.test(statement.raw)) {
        return refuse('Cannot extract a variable from an ElseIf or Case header, because a declaration above it would land in the wrong branch.');
    }

    // Hoisting an expression out of a single-line If branch would evaluate it unconditionally
    // before the condition runs.
    if ((statement.kind === 'Assignment' || statement.kind === 'Call' || statement.kind === 'Statement')
        && statement.singleLineIfTail) {
        return refuse('Cannot extract a variable from a single-line If branch, because a declaration above it would run unconditionally.');
    }

    if (statement.kind === 'Statement'
        && statement.singleLineIfBranches
        && statement.singleLineIfBranches.length > 0
        && start >= (statement.singleLineIfBranches[0] as { start: number }).start) {
        return refuse('Cannot extract a variable from a single-line If branch, because a declaration above it would run unconditionally.');
    }

    // The target of an assignment (including Mid/Mid$, LSet, RSet, Erase, ReDim, Input #,
    // Line Input, Get #) is the storage being written, not a value to be named: extracting it
    // produces a variable holding the old value instead.
    const after = source.slice(end, end + 40);
    const statementText = source.slice(statement.span.start, statement.span.end);
    const isMidAssignmentTarget = /^\s*MidB?\$?\s*\(/i.test(statementText)
        && (() => {
            const eq = statementText.indexOf('=');
            return eq >= 0 && start < statement.span.start + eq;
        })();
    if (isMidAssignmentTarget
        || (statement.kind === 'Assignment' && start >= statement.lhs.span.start && end <= statement.lhs.span.end)
        || (statement.span.start === start && /^\s*=/.test(after))
        || isNonAssignmentWriteTarget(statementText, start - statement.span.start, end - statement.span.start)) {
        return refuse(`'${source.slice(start, end).trim()}' is the name being assigned to, not a value. Select what is on the right of the '='.`);
    }

    // Validate the selection against actual expression structure in context so substrings inside
    // string literals or comments, member names after `.`, callees before `(`, and fragments split
    // across higher-precedence operators are refused before invoking the isolated type resolver.
    if (!matchesExpressionInStatement(statement, statementText, start, end)) {
        return refuse(`'${source.slice(start, end).trim()}' is not a whole expression. Select all of one - a partial expression cannot be given a name.`);
    }

    const eol = source.includes('\r\n') ? '\r\n' : '\n';
    const starts = lineStarts(source);
    const line = toLineColumn(starts, statement.span.start).line;
    const lineStart = starts[line - 1] as number;
    if (source.slice(lineStart, statement.span.start).trim().length > 0) {
        return refuse('Cannot extract a variable from a statement that shares its line with a label, Else, or another statement.');
    }

    const taken = declaredNames(module, procedure);
    if (taken.has(newName.toLowerCase())) {
        return refuse(`'${newName}' is already declared here.`);
    }

    const expression = source.slice(start, end).trim();
    if (bareNamesInExpression(expression).has(newName.toLowerCase())) {
        return refuse(`'${newName}' is used in the extracted expression, so declaring a local with that name would shadow it.`);
    }

    const context = assembleContext(seeded, { ...params, moduleName: params.moduleName });
    const resolved = resolveExpressionType(source, { start, end }, {
        moduleName: context.current.name,
        moduleKind: context.moduleKind,
        model: context.hostModel,
        projectClassMembers: context.projectClassMembers,
        projectVisibleSymbols: context.projectSymbols,
        memberContext: {
            codeNames: context.codeNames,
            meType: context.meType,
            meProjectType: context.meProjectType,
            implicitMembers: context.implicitMembers,
            projectClassMembers: context.projectClassMembers,
            projectSymbols: context.projectSymbols,
            model: context.hostModel,
            ...(context.referencedProjectSurfaces?.length ? {
                referencedProjectSurfaces: context.referencedProjectSurfaces,
                referencedLookupOrder: context.referencedLookupOrder,
            } : {}),
        },
    });

    if (!resolved) {
        return refuse('The analyzer could not read that as an expression.');
    }

    if (!resolved.complete) {
        return refuse(`'${source.slice(start, end).trim()}' is not a whole expression. Select all of one - a partial expression cannot be given a name.`);
    }

    // FROM THE LINE, not from the text before the statement. A statement's span begins at column
    // one - the indent is part of it - so measuring the gap between the line start and the span
    // start is always empty, and every declaration came out hard against the left margin inside a
    // procedure that was indented around it.
    const lineEnd = line < starts.length ? (starts[line] as number) : source.length;
    const indent = /^[ \t]*/.exec(source.slice(lineStart, lineEnd))?.[0] ?? '';

    // `Set` for an object and nothing for a value, which is the fact the analyzer had to supply:
    // VBA has no form that works for both, and the declared type name alone cannot decide it -
    // a project class, a host type and a Variant holding an object all look different. When the
    // selection is the entire RHS of a `Set` assignment, VBA guarantees an object reference even
    // for a late-bound Variant expression.
    const isArray = /\(\)\s*$/.test(resolved.type);
    const rawElementType = isArray ? resolved.type.replace(/\(\)\s*$/, '').trim() : resolved.type;
    const isSetRhs = statement.kind === 'Assignment'
        && statement.isSet
        && statement.rhs.span.start === start
        && statement.rhs.span.end === end;
    const isObject = (resolved.isObject || isSetRhs) && !isArray;
    const rawLower = rawElementType.toLowerCase();
    const elementType = rawLower === 'nothing'
        ? 'Object'
        : rawLower === 'null'
            ? 'Variant'
            : RESERVED.has(rawLower)
                ? (isObject ? 'Object' : 'Variant')
                : rawElementType;
    const normalizedType = isArray ? `${elementType}()` : elementType;
    const assigns = isObject ? 'Set ' : '';
    const declaration = `${indent}Dim ${newName}${isArray ? '()' : ''} As ${elementType}${eol}`
        + `${indent}${assigns}${newName} = ${expression}${eol}`;

    // Back to front, so the first splice keeps the offsets the second was measured against.
    const rewritten = source.slice(0, start) + newName + source.slice(end);
    const withDeclaration = rewritten.slice(0, lineStart) + declaration + rewritten.slice(lineStart);

    return {
        module: params.moduleName,
        source: withDeclaration,
        variable: newName,
        type: normalizedType,
        isObject,
        expression,
    };
}

/** The innermost leaf statement covering the span, or undefined when nothing does. */
function innermost(body: readonly BodyNode[], start: number, end: number): BodyNode | undefined {
    let found: BodyNode | undefined;

    const visit = (nodes: readonly BodyNode[]): void => {
        for (const node of nodes) {
            if (node.span.start > start || node.span.end < end) {
                continue;
            }

            const nested = (node as { body?: readonly BodyNode[] }).body;
            if (nested) {
                // A block CONTAINS the statement; the header line is a statement of its own that
                // the walk below reaches. Only descend, so a block never becomes the answer.
                visit(nested);
                continue;
            }

            if (!found || node.span.start > found.span.start) {
                found = node;
            }
        }
    };

    visit(body);
    return found;
}

/** Every name already meaning something here: the module's members and this procedure's locals. */
function declaredNames(module: ReturnType<typeof parseModule>, procedure: ProcedureNode): Set<string> {
    const names = new Set<string>();

    for (const member of module.members) {
        if (member.kind === 'Procedure'
            || member.kind === 'Type'
            || member.kind === 'Declare'
            || member.kind === 'Event') {
            names.add(member.name.toLowerCase());
        } else if (member.kind === 'Enum') {
            names.add(member.name.toLowerCase());
            for (const item of member.members) {
                names.add(item.name.toLowerCase());
            }
        } else if (member.kind === 'VariableGroup') {
            for (const one of member.declarations) {
                names.add(one.name.toLowerCase());
            }
        }
    }

    for (const parameter of procedure.params) {
        names.add(parameter.name.toLowerCase());
    }

    const locals = (nodes: readonly BodyNode[]): void => {
        for (const node of nodes) {
            if (node.kind === 'VariableGroup') {
                for (const one of node.declarations) {
                    names.add(one.name.toLowerCase());
                }
            }

            const nested = (node as { body?: readonly BodyNode[] }).body;
            if (nested) {
                locals(nested);
            }
        }
    };

    locals(procedure.body);
    return names;
}

function bareNamesInExpression(expression: string): Set<string> {
    const names = new Set<string>();
    const code = blankStringsAndComments(expression);
    for (const match of code.matchAll(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu)) {
        const at = match.index ?? 0;
        if (!precededByMemberOp(code, at)) {
            names.add(match[0].toLowerCase());
        }
    }
    return names;
}

/**
 * True when `[relStart, relEnd)` targets a storage operand written by a non-`Assignment` VBA
 * statement (`LSet`, `RSet`, `Erase`, `ReDim`, `Line Input`, `Input #`, `Get #`).
 */
function isNonAssignmentWriteTarget(statementText: string, relStart: number, relEnd: number): boolean {
    const code = blankStringsAndComments(statementText);

    if (/^\s*(?:LSet|RSet)\b/i.test(code)) {
        const eq = code.indexOf('=');
        return eq >= 0 && relStart < eq;
    }

    if (/^\s*Erase\b/i.test(code)) {
        return true;
    }

    if (/^\s*ReDim\b/i.test(code)) {
        // Inside `ReDim [Preserve] arr(bounds)` only expressions inside top-level parens are
        // value bounds; the array name itself (or a selection spanning outside parens) is a target.
        let depth = 0;
        let insideBounds = true;
        for (let i = 0; i < relEnd; i += 1) {
            const ch = code[i];
            if (ch === '(') {
                depth += 1;
            } else if (ch === ')') {
                depth = Math.max(0, depth - 1);
            }
            if (i >= relStart && depth === 0) {
                insideBounds = false;
                break;
            }
        }
        return !insideBounds;
    }

    if (/^\s*Line\s+Input\b/i.test(code) || /^\s*Input\s*#/i.test(code)) {
        const comma = topLevelCommaIndex(code, 1);
        return comma >= 0 && relEnd > comma;
    }

    if (/^\s*Get\s*#/i.test(code)) {
        const secondComma = topLevelCommaIndex(code, 2);
        return secondComma >= 0 && relEnd > secondComma;
    }

    return false;
}

function topLevelCommaIndex(code: string, nth: number): number {
    let depth = 0;
    let seen = 0;
    for (let i = 0; i < code.length; i += 1) {
        const ch = code[i];
        if (ch === '(') {
            depth += 1;
        } else if (ch === ')') {
            depth = Math.max(0, depth - 1);
        } else if (depth === 0 && ch === ',') {
            seen += 1;
            if (seen === nth) {
                return i;
            }
        }
    }
    return -1;
}

function matchesExpressionInStatement(
    statement: BodyNode,
    statementText: string,
    start: number,
    end: number,
): boolean {
    if (statement.kind === 'Assignment') {
        return exprContainsSpan(statement.rhs, start, end);
    }

    if (statement.kind === 'Call') {
        for (const arg of statement.args) {
            if (arg.value && exprContainsSpan(arg.value, start, end)) {
                return true;
            }
        }
        // The statement callee itself cannot be extracted (`v 1` is invalid), but a receiver object
        // ahead of `.Method` (`Sheet1.Range("A1")` in `Sheet1.Range("A1").Clear`) is extractable.
        if (statement.callee.exprKind === 'MemberAccessExpr' && statement.callee.object !== null) {
            return exprContainsSpan(statement.callee.object, start, end);
        }
        return false;
    }

    if (statement.kind === 'Statement') {
        return isValidRawStatementExpression(
            statementText,
            start - statement.span.start,
            end - statement.span.start,
        );
    }

    return false;
}

function exprContainsSpan(expr: ExprNode, start: number, end: number): boolean {
    if (expr.span.start > start || expr.span.end < end) {
        return false;
    }
    if (expr.exprKind === 'AddressOfExpr') {
        return false;
    }
    if (expr.span.start === start && expr.span.end === end) {
        return true;
    }

    switch (expr.exprKind) {
        case 'MemberAccessExpr':
            return expr.object !== null && exprContainsSpan(expr.object, start, end);
        case 'IndexExpr': {
            for (const arg of expr.args) {
                if (arg.value && exprContainsSpan(arg.value, start, end)) {
                    return true;
                }
            }
            // Do not allow extracting `Foo` from `Foo(1, 2)` or `Sheet1.Range` from
            // `Sheet1.Range("A1")`, while still allowing `Sheet1` from `Sheet1.Range("A1")`.
            if (expr.callee.exprKind === 'MemberAccessExpr' && expr.callee.object !== null) {
                return exprContainsSpan(expr.callee.object, start, end);
            }
            return false;
        }
        case 'ParenExpr':
            return exprContainsSpan(expr.inner, start, end);
        case 'UnaryExpr':
            return exprContainsSpan(expr.operand, start, end);
        case 'BinaryExpr':
            return exprContainsSpan(expr.left, start, end) || exprContainsSpan(expr.right, start, end);
        case 'TypeOfIsExpr':
            return exprContainsSpan(expr.operand, start, end);
        default:
            return false;
    }
}

function binaryOperatorPrecedence(text: string): number | null {
    switch (text.toLowerCase()) {
        case '^': return 9;
        case '*':
        case '/': return 7;
        case '\\': return 6;
        case 'mod': return 5;
        case '+':
        case '-': return 4;
        case '&': return 3;
        case '=':
        case '<>':
        case '<':
        case '>':
        case '<=':
        case '>=':
        case 'like':
        case 'is': return 2;
        case 'and': return 0.5;
        case 'or': return 0.4;
        case 'xor': return 0.3;
        case 'eqv': return 0.2;
        case 'imp': return 0.1;
        default: return null;
    }
}

const NON_ASSOCIATIVE_LEFT_OPS = new Set(['-', '/', '\\', 'mod', '^']);

function isValidRawStatementExpression(statementText: string, relStart: number, relEnd: number): boolean {
    const rawTokens = tokenizeCached(statementText).filter(
        (tok) => tok.kind !== 'newline' && tok.kind !== 'comment',
    );
    if (rawTokens.length === 0) {
        return false;
    }

    let firstIdx = -1;
    let lastIdx = -1;
    for (let i = 0; i < rawTokens.length; i += 1) {
        const tok = rawTokens[i]!;
        if (tok.end <= relStart) {
            continue;
        }
        if (tok.start >= relEnd) {
            break;
        }
        if (firstIdx < 0) {
            firstIdx = i;
        }
        lastIdx = i;
    }

    if (firstIdx < 0 || lastIdx < firstIdx) {
        return false;
    }

    const first = rawTokens[firstIdx]!;
    const last = rawTokens[lastIdx]!;
    if (first.start !== relStart || last.end !== relEnd) {
        return false;
    }

    const prev = firstIdx > 0 ? rawTokens[firstIdx - 1] : undefined;
    const next = lastIdx + 1 < rawTokens.length ? rawTokens[lastIdx + 1] : undefined;

    // Never extract a member name after `.` or `!`, or the type/target after `New`/`AddressOf`/`As`.
    if (prev && (prev.rawText === '.' || prev.rawText === '!'
        || /^(?:new|addressof|as)$/i.test(prev.rawText))) {
        return false;
    }

    // Never extract a callee name before `(` (`Foo` in `Foo(1, 2)` or `Sheet1.Range` in `Sheet1.Range("A1")`).
    if (next && next.rawText === '(' && last.kind !== 'punctuation') {
        return false;
    }

    // Reject extracting `Debug` from `Debug.Print` / `Debug.Assert`.
    if (firstIdx === 0 && lastIdx === 0 && /^debug$/i.test(first.rawText) && next?.rawText === '.') {
        return false;
    }

    // Verify balanced parentheses and compute lowest top-level operator precedence inside the slice.
    let depth = 0;
    let minPrec = Number.POSITIVE_INFINITY;
    for (let i = firstIdx; i <= lastIdx; i += 1) {
        const tok = rawTokens[i]!;
        if (tok.rawText === '(') {
            depth += 1;
            continue;
        }
        if (tok.rawText === ')') {
            depth -= 1;
            if (depth < 0) {
                return false;
            }
            continue;
        }
        if (depth > 0) {
            continue;
        }

        if (tok.rawText === '.' || tok.rawText === '!') {
            minPrec = Math.min(minPrec, 10);
            continue;
        }
        const lower = tok.rawText.toLowerCase();
        if (lower === 'not') {
            minPrec = Math.min(minPrec, 1);
            continue;
        }
        if (i === firstIdx && (tok.rawText === '-' || tok.rawText === '+')) {
            minPrec = Math.min(minPrec, 8);
            continue;
        }
        const prec = binaryOperatorPrecedence(tok.rawText);
        if (prec !== null) {
            if (i === firstIdx || i === lastIdx) {
                return false;
            }
            minPrec = Math.min(minPrec, prec);
        }
    }

    if (depth !== 0) {
        return false;
    }

    // Check right boundary operator precedence (`a + 1` in `a + 1 * 2`, `-2` in `-2 ^ 2`, `a + b` in `a + b.Prop`).
    if (next) {
        const rightPrec = (next.rawText === '.' || next.rawText === '!' || next.rawText === '(')
            ? 10
            : binaryOperatorPrecedence(next.rawText);
        if (rightPrec !== null && minPrec < rightPrec) {
            return false;
        }
    }

    // Check left boundary operator precedence (`1 + 2` in `a * 1 + 2`, `b + c` in `a - b + c`).
    if (prev) {
        const prevLower = prev.rawText.toLowerCase();
        const prevPrev = firstIdx >= 2 ? rawTokens[firstIdx - 2] : undefined;
        const prevIsUnary = (prev.rawText === '-' || prev.rawText === '+')
            && (!prevPrev || prevPrev.rawText === '(' || prevPrev.rawText === ',' || prevPrev.rawText === ';'
                || prevPrev.rawText === ':=' || binaryOperatorPrecedence(prevPrev.rawText) !== null
                || /^(?:not|print|if|elseif|while|until|to|step|case|is|return)$/i.test(prevPrev.rawText));
        const leftPrec = prevLower === 'not'
            ? 1
            : prevIsUnary
                ? 8
                : binaryOperatorPrecedence(prev.rawText);
        if (leftPrec !== null) {
            if (minPrec < leftPrec) {
                return false;
            }
            if (minPrec === leftPrec && NON_ASSOCIATIVE_LEFT_OPS.has(prevLower)) {
                return false;
            }
        }
    }

    return true;
}
