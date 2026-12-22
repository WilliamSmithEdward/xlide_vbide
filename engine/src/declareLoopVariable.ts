import {
    parseModule,
    type BodyNode,
    type ExprNode,
    type ForBlockNode,
    type ModuleNode,
    type ProcedureNode,
    type Span,
} from '../../../xlide_vscode/src/analyzer';

export interface LoopVariableDeclaration {
    variableName: string;
    declaredType: string;
    edit: {
        span: Span;
        newText: string;
    };
}

const PLAIN_IDENTIFIER_RE = /^\p{L}[\p{L}\p{N}_]*$/u;

/**
 * Synthesizes `declareVariable` quick-fix metadata for undeclared `For` and `For Each`
 * loop variables when the upstream analyzer did not attach one (#502).
 *
 * Returning the same `{ variableName, declaredType, edit }` shape that
 * `resolveDiagnosticCodeActions` expects lets the fix reuse the analyzer's localized
 * `"Declare '{variableName}' As {declaredType} in this procedure"` title and preferred
 * ordering without duplicating any strings.
 */
export function declareLoopVariableData(
    source: string,
    diagnosticSpan: Span,
    getParsed: () => ModuleNode,
): LoopVariableDeclaration | undefined {
    const parsed = getParsed();
    const member = findEnclosingProcedure(parsed, diagnosticSpan);
    if (!member) {
        return undefined;
    }

    const forBlock = findMatchingForBlock(member.body, diagnosticSpan);
    if (!forBlock || !forBlock.controlVariable || !PLAIN_IDENTIFIER_RE.test(forBlock.controlVariable)) {
        return undefined;
    }

    const variableName = forBlock.controlVariable;
    const declaredType = forBlock.each
        ? 'Variant'
        : hasFloatingBound(forBlock.boundExpressions)
            ? 'Double'
            : 'Long';

    const site = declarationSiteFor(source, member);
    if (!site) {
        return undefined;
    }

    return {
        variableName,
        declaredType,
        edit: {
            span: { start: site.insertAt, end: site.insertAt },
            newText: site.inline
                ? `Dim ${variableName} As ${declaredType}: `
                : `${site.indent}Dim ${variableName} As ${declaredType}${site.eol}`,
        },
    };
}

/** Lazy module parser shared across diagnostics in a single `codeActionsFor` call. */
export function createLazyModuleParser(source: string): () => ModuleNode {
    let cached: ModuleNode | undefined;
    return () => {
        if (!cached) {
            cached = parseModule(source);
        }
        return cached;
    };
}

function findEnclosingProcedure(parsed: ModuleNode, span: Span): ProcedureNode | undefined {
    for (const member of parsed.members) {
        if (member.kind === 'Procedure' && span.start >= member.span.start && span.end <= member.span.end) {
            return member;
        }
    }
    return undefined;
}

function spansOverlap(a: Span, b: Span): boolean {
    return a.start <= b.end && b.start <= a.end;
}

function findMatchingForBlock(body: readonly BodyNode[], span: Span): ForBlockNode | undefined {
    for (const stmt of body) {
        if (stmt.kind === 'ForBlock') {
            if (stmt.controlVariableSpan && spansOverlap(stmt.controlVariableSpan, span)) {
                return stmt;
            }
            if (
                stmt.nextVariableSpan
                && stmt.controlVariable
                && stmt.nextVariable
                && stmt.nextVariable.toLowerCase() === stmt.controlVariable.toLowerCase()
                && spansOverlap(stmt.nextVariableSpan, span)
            ) {
                return stmt;
            }
            const inner = findMatchingForBlock(stmt.body, span);
            if (inner) {
                return inner;
            }
            continue;
        }
        if ('body' in stmt && Array.isArray(stmt.body)) {
            const nested = findMatchingForBlock(stmt.body, span);
            if (nested) {
                return nested;
            }
        }
    }
    return undefined;
}

function hasFloatingBound(bounds: readonly ExprNode[] | undefined): boolean {
    if (!bounds) {
        return false;
    }
    return bounds.some(isFloatingExpr);
}

function isFloatingExpr(expr: ExprNode): boolean {
    if (expr.exprKind === 'LiteralExpr') {
        return expr.literalKind === 'float' || (expr.literalKind === 'integer' && /[!#]$/.test(expr.raw));
    }
    if (expr.exprKind === 'UnaryExpr') {
        return isFloatingExpr(expr.operand);
    }
    if (expr.exprKind === 'ParenExpr') {
        return isFloatingExpr(expr.inner);
    }
    return false;
}

function declarationSiteFor(
    source: string,
    member: ProcedureNode,
): { insertAt: number; indent: string; eol: string; inline?: boolean } | undefined {
    const first = member.body[0];
    if (first) {
        const firstLineStart = lineStartAtAnyBreak(source, first.span.start);
        if (source.slice(firstLineStart, first.span.start).trim() !== '') {
            return { insertAt: first.span.start, indent: '', eol: '', inline: true };
        }
    }

    let lastDecl: BodyNode | undefined;
    for (const stmt of member.body) {
        if ('body' in stmt) {
            break;
        }
        const text = source.slice(stmt.span.start, stmt.span.end).trim();
        if (text === '' || text.startsWith("'")) {
            continue;
        }
        if (!/^(?:Dim|Static|Const)\b/i.test(text)) {
            break;
        }
        lastDecl = stmt;
    }

    const eol = source.includes('\r\n') ? '\r\n' : '\n';
    if (lastDecl) {
        return {
            insertAt: lineStartAfter(source, lastDecl.span.end),
            indent: leadingWhitespaceOfLineAt(source, lastDecl.span.start),
            eol,
        };
    }

    if (first) {
        return {
            insertAt: lineStartAtAnyBreak(source, first.span.start),
            indent: leadingWhitespaceOfLineAt(source, first.span.start),
            eol,
        };
    }

    const afterHeader = lineStartAfter(source, member.span.start);
    return {
        insertAt: afterHeader,
        indent: '    ',
        eol,
    };
}

function lineStartAtAnyBreak(source: string, offset: number): number {
    let i = Math.min(offset, source.length);
    while (i > 0 && source[i - 1] !== '\n' && source[i - 1] !== '\r') {
        i--;
    }
    return i;
}

function lineEndAtOrAfter(source: string, offset: number): number {
    let i = Math.max(0, offset);
    while (i < source.length && source[i] !== '\n' && source[i] !== '\r') {
        i++;
    }
    return i;
}

function lineStartAfter(source: string, offset: number): number {
    const next = lineEndAtOrAfter(source, offset);
    if (next >= source.length) {
        return next;
    }
    return next + (source[next] === '\r' && source[next + 1] === '\n' ? 2 : 1);
}

function leadingWhitespaceOfLineAt(source: string, offset: number): string {
    const start = lineStartAtAnyBreak(source, offset);
    const end = lineEndAtOrAfter(source, start);
    return /^[ \t]*/.exec(source.slice(start, end))?.[0] ?? '';
}
