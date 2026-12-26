import {
    parseModule,
    tokenize,
    type BodyNode,
    type ExprNode,
    type ForBlockNode,
    type IfBlockNode,
    type ModuleNode,
    type ProcedureNode,
    type SelectBlockNode,
    type Span,
    type VbaToken,
} from '../../../xlide_vscode/src/analyzer';

export type DeclareVariablePosition = 'top' | 'aboveUsage';

export interface LoopVariableDeclaration {
    variableName: string;
    declaredType: string;
    edit: {
        span: Span;
        newText: string;
    };
}

interface DeclarationSite {
    insertAt: number;
    indent: string;
    eol: string;
    inline?: boolean;
}

const PLAIN_IDENTIFIER_RE = /^\p{L}[\p{L}\p{N}_]*$/u;

const SUFFIX_TYPES: Readonly<Record<string, string>> = {
    '%': 'Integer',
    '&': 'Long',
    '!': 'Single',
    '#': 'Double',
    '@': 'Currency',
    $: 'String',
    '^': 'LongLong',
};

const LOOP_SUFFIX_TYPES: Readonly<Record<string, string>> = {
    '%': 'Integer',
    '&': 'Long',
    '!': 'Single',
    '#': 'Double',
    '@': 'Currency',
    '^': 'LongLong',
};

const RESERVED_NON_DECLARABLE = new Set([
    'and',
    'as',
    'byref',
    'byval',
    'call',
    'case',
    'const',
    'dim',
    'do',
    'each',
    'else',
    'elseif',
    'empty',
    'end',
    'enum',
    'eqv',
    'exit',
    'false',
    'for',
    'function',
    'goto',
    'if',
    'imp',
    'in',
    'is',
    'let',
    'like',
    'loop',
    'me',
    'mod',
    'new',
    'next',
    'not',
    'nothing',
    'null',
    'on',
    'option',
    'or',
    'private',
    'property',
    'public',
    'redim',
    'resume',
    'select',
    'set',
    'static',
    'step',
    'sub',
    'then',
    'to',
    'true',
    'type',
    'until',
    'wend',
    'while',
    'with',
    'xor',
    // Host library qualifiers must never be offered as local variables when used bare without `.`.
    'vba',
    'excel',
    'word',
    'office',
    'access',
    'powerpoint',
    'outlook',
    'visio',
    'publisher',
    'msforms',
    'stdole',
    'scripting',
    'adodb',
    'dao',
]);

const ROW_COL_INDEX_CALLS = new Set(['cells', 'rows', 'columns', 'offset', 'resize']);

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
    position: DeclareVariablePosition = 'top',
): LoopVariableDeclaration | undefined {
    const parsed = getParsed();
    const member = findEnclosingProcedure(parsed, diagnosticSpan);
    if (!member) {
        return undefined;
    }

    const forBlock = findMatchingForBlock(member.body, diagnosticSpan);
    if (
        !forBlock ||
        !forBlock.controlVariable ||
        !PLAIN_IDENTIFIER_RE.test(forBlock.controlVariable)
    ) {
        return undefined;
    }

    const variableName = forBlock.controlVariable;
    const suffix = forBlock.controlVariableSpan
        ? source[forBlock.controlVariableSpan.end]
        : undefined;
    const declaredType = inferLoopVariableType(forBlock, suffix);
    if (!declaredType) {
        return undefined;
    }

    const site =
        position === 'aboveUsage'
            ? aboveUsageSiteFor(source, member, variableName, diagnosticSpan)
            : declarationSiteFor(source, member);
    if (!site) {
        return undefined;
    }

    return buildDeclaration(variableName, declaredType, site);
}

/**
 * Synthesizes `declareVariable` quick-fix metadata for undeclared variables in any
 * statement or expression inside a procedure body when upstream did not attach one (#539):
 * comparisons (`If x = 1 Then`, `Do While x < 5`), `Select Case x`, call arguments
 * (`MsgBox x`, `Cells(x, 1).Value = 1`), arithmetic (`a = x + 1`), single-line `If`
 * assignments (`If True Then x = 1`), member receivers (`x.Value = 1`), `With x`,
 * indexed targets (`x(1) = 5`), file I/O (`Line Input #1, x`), and type-declaration
 * suffixes (`x$ = "a"`).
 */
export function declareUndeclaredVariableData(
    source: string,
    diagnosticSpan: Span,
    getParsed: () => ModuleNode,
    position: DeclareVariablePosition = 'top',
): LoopVariableDeclaration | undefined {
    const parsed = getParsed();
    const member = findEnclosingProcedure(parsed, diagnosticSpan);
    if (!member) {
        return undefined;
    }

    // Never synthesize a Dim for an undeclared identifier on the procedure header line
    // (such as an Optional parameter's default value) unless the procedure is single-line
    // and the span sits inside its body.
    const bodyStart = procedureBodyStartOffset(source, member);
    if (bodyStart === undefined || diagnosticSpan.start < bodyStart) {
        return undefined;
    }

    // If this span is a `For` / `For Each` control variable, defer exclusively to the loop
    // rules (so illegal combinations like `For s$ = 1 To 5` or `For Each x% In coll` stay rejected).
    if (findMatchingForBlock(member.body, diagnosticSpan)) {
        return undefined;
    }

    const rawSlice = source.slice(diagnosticSpan.start, diagnosticSpan.end).trim();
    if (!rawSlice) {
        return undefined;
    }

    // Strip a trailing VBA type-declaration character if included in the span, or read it
    // immediately after the span (the lexer emits `$` as a separate token right after the name).
    let variableName = rawSlice;
    let suffix: string | undefined;
    const lastChar = rawSlice[rawSlice.length - 1];
    if (lastChar && Object.hasOwn(SUFFIX_TYPES, lastChar)) {
        variableName = rawSlice.slice(0, -1);
        suffix = lastChar;
    } else {
        const afterChar = source[diagnosticSpan.end];
        if (afterChar && Object.hasOwn(SUFFIX_TYPES, afterChar)) {
            suffix = afterChar;
        }
    }

    if (!PLAIN_IDENTIFIER_RE.test(variableName)) {
        return undefined;
    }
    if (RESERVED_NON_DECLARABLE.has(variableName.toLowerCase())) {
        return undefined;
    }

    const stmtSpan = logicalStatementSpanAt(source, diagnosticSpan.start);
    const stmtText = source.slice(stmtSpan.start, stmtSpan.end);
    const toks = tokenize(stmtText).filter(
        (tok) => tok.kind !== 'newline' && tok.kind !== 'comment',
    );
    const tokIdx = findTokenIndexAt(toks, stmtSpan.start, diagnosticSpan.start);
    if (tokIdx < 0) {
        return undefined;
    }

    // Never offer Dim for a member name after `.` or `!`, or for a local `Const` value
    // (a Const initializer requires a compile-time constant, not a Dim variable).
    const prevTok = toks[tokIdx - 1];
    if (prevTok && (prevTok.rawText === '.' || prevTok.rawText === '!')) {
        return undefined;
    }
    const firstExec = firstStatementTokenIndex(toks);
    if (firstExec >= 0 && toks[firstExec]!.rawText.toLowerCase() === 'const') {
        return undefined;
    }

    const declaredType = inferGeneralVariableType(
        source,
        member,
        toks,
        tokIdx,
        stmtSpan.start,
        suffix,
    );
    const site =
        position === 'aboveUsage'
            ? aboveUsageSiteFor(source, member, variableName, diagnosticSpan)
            : declarationSiteFor(source, member);
    if (!site) {
        return undefined;
    }

    return buildDeclaration(variableName, declaredType, site);
}

/**
 * Recomputes an existing `declareVariable` edit (from either upstream or local synthesis)
 * to place the `Dim` statement directly above the variable's first usage in the procedure (#540).
 */
export function repositionDeclareVariableEdit(
    source: string,
    diagnosticSpan: Span,
    declaration: LoopVariableDeclaration,
    getParsed: () => ModuleNode,
    position: DeclareVariablePosition,
): LoopVariableDeclaration {
    if (position !== 'aboveUsage') {
        return declaration;
    }
    const parsed = getParsed();
    const member = findEnclosingProcedure(parsed, diagnosticSpan);
    if (!member) {
        return declaration;
    }
    const baseName = declaration.variableName.replace(/\(\s*\)$/, '');
    const site = aboveUsageSiteFor(source, member, baseName, diagnosticSpan);
    if (!site) {
        return declaration;
    }
    return buildDeclaration(declaration.variableName, declaration.declaredType, site);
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

function buildDeclaration(
    variableName: string,
    declaredType: string,
    site: DeclarationSite,
): LoopVariableDeclaration {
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

function findEnclosingProcedure(parsed: ModuleNode, span: Span): ProcedureNode | undefined {
    for (const member of parsed.members) {
        if (
            member.kind === 'Procedure' &&
            span.start >= member.span.start &&
            span.end <= member.span.end
        ) {
            return member;
        }
    }
    return undefined;
}

function procedureBodyStartOffset(source: string, member: ProcedureNode): number | undefined {
    const first = member.body[0];
    if (first) {
        return first.span.start;
    }
    const afterHeader = lineStartAfter(source, member.span.start);
    return afterHeader <= member.span.end ? afterHeader : undefined;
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
                stmt.nextVariableSpan &&
                stmt.controlVariable &&
                stmt.nextVariable &&
                stmt.nextVariable.toLowerCase() === stmt.controlVariable.toLowerCase() &&
                spansOverlap(stmt.nextVariableSpan, span)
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

function findInnermostBlockOfKind<T extends BodyNode>(
    body: readonly BodyNode[],
    offset: number,
    kind: T['kind'],
): T | undefined {
    for (const stmt of body) {
        if (offset < stmt.span.start || offset > stmt.span.end) {
            continue;
        }
        let deeper: T | undefined;
        if ('body' in stmt && Array.isArray(stmt.body)) {
            deeper = findInnermostBlockOfKind<T>(stmt.body, offset, kind);
        }
        if (deeper) {
            return deeper;
        }
        if (stmt.kind === kind) {
            return stmt as T;
        }
    }
    return undefined;
}

function inferLoopVariableType(
    forBlock: ForBlockNode,
    suffix: string | undefined,
): string | undefined {
    if (forBlock.each) {
        // For Each variables must be Variant or Object; a type-declaration suffix is invalid.
        if (suffix && (suffix in LOOP_SUFFIX_TYPES || suffix === '$')) {
            return undefined;
        }
        return 'Variant';
    }
    if (suffix === '$') {
        // String is not a legal counted For loop counter.
        return undefined;
    }
    if (suffix && Object.hasOwn(LOOP_SUFFIX_TYPES, suffix)) {
        return LOOP_SUFFIX_TYPES[suffix];
    }
    return hasFloatingBound(forBlock.boundExpressions) ? 'Double' : 'Long';
}

function hasFloatingBound(bounds: readonly ExprNode[] | undefined): boolean {
    if (!bounds) {
        return false;
    }
    return bounds.some(isFloatingExpr);
}

function isFloatingExpr(expr: ExprNode): boolean {
    if (expr.exprKind === 'LiteralExpr') {
        return (
            expr.literalKind === 'float' ||
            (expr.literalKind === 'integer' && /[!#]$/.test(expr.raw))
        );
    }
    if (expr.exprKind === 'UnaryExpr') {
        return isFloatingExpr(expr.operand);
    }
    if (expr.exprKind === 'ParenExpr') {
        return isFloatingExpr(expr.inner);
    }
    if (expr.exprKind === 'BinaryExpr') {
        return expr.operator === '/' || isFloatingExpr(expr.left) || isFloatingExpr(expr.right);
    }
    return false;
}

function inferGeneralVariableType(
    source: string,
    member: ProcedureNode,
    toks: readonly VbaToken[],
    tokIdx: number,
    stmtStartOffset: number,
    suffix: string | undefined,
): string {
    // 1. Explicit VBA type-declaration character (`x$ = "a"`, `x% = 1`, etc.) is unambiguous.
    if (suffix && Object.hasOwn(SUFFIX_TYPES, suffix)) {
        return SUFFIX_TYPES[suffix]!;
    }

    // Locate the sub-statement slice bounded by `:`, `Then`, or `Else` so single-line `If`
    // (`If True Then x = 1`) and colon-chained statements are analysed accurately.
    const subStart = subStatementStartIndex(toks, tokIdx);
    const subEnd = subStatementEndIndex(toks, tokIdx);
    const relIdx = tokIdx - subStart;
    const sub = toks.slice(subStart, subEnd);
    const prev = sub[relIdx - 1];
    const next = sub[relIdx + 1];

    // 2. Member-access receiver (`x.Value = 1`) or `With x` -> Object.
    if (next?.rawText === '.' || next?.rawText === '!') {
        return 'Object';
    }
    if (relIdx === 1 && sub[0]!.rawText.toLowerCase() === 'with') {
        return 'Object';
    }

    // 3. `Line Input #n, x`, `LSet x = ...`, `RSet x = ...`, `Mid(x, ...) = ...` -> String.
    if (
        sub.length >= 4 &&
        sub[0]!.rawText.toLowerCase() === 'line' &&
        sub[1]!.rawText.toLowerCase() === 'input'
    ) {
        return 'String';
    }
    if (
        relIdx === 1 &&
        (sub[0]!.rawText.toLowerCase() === 'lset' || sub[0]!.rawText.toLowerCase() === 'rset')
    ) {
        return 'String';
    }
    if (
        relIdx === 2 &&
        sub[1]!.rawText === '(' &&
        /^midb?\$?$/i.test(sub[0]!.rawText) &&
        sub.some((t) => t.rawText === '=')
    ) {
        return 'String';
    }

    // 4. `Set x = ...` inside a single-line `If` or colon statement -> Object.
    if (relIdx === 1 && sub[0]!.rawText.toLowerCase() === 'set' && next?.rawText === '=') {
        return 'Object';
    }

    // 5. Assignment target (`x = <expr>` or `Let x = <expr>`, including after `Then`/`Else`/`:`).
    const isAssignTarget =
        next?.rawText === '=' &&
        (relIdx === 0 || (relIdx === 1 && sub[0]!.rawText.toLowerCase() === 'let'));
    if (isAssignTarget) {
        const rhs = sub.slice(relIdx + 2);
        return inferTypeFromTokens(rhs) ?? 'Variant';
    }

    // 6. `Select Case x`: infer from uniform literal `Case` clauses if clear, else Variant.
    if (
        relIdx === 2 &&
        sub[0]!.rawText.toLowerCase() === 'select' &&
        sub[1]!.rawText.toLowerCase() === 'case'
    ) {
        const selectOffset = stmtStartOffset + toks[tokIdx]!.start;
        const selectBlock = findInnermostBlockOfKind<SelectBlockNode>(
            member.body,
            selectOffset,
            'SelectBlock',
        );
        if (selectBlock) {
            const caseType = inferSelectCaseType(source, selectBlock);
            if (caseType) {
                return caseType;
            }
        }
        return 'Variant';
    }

    // 7. Indexed assignment target (`x(1) = 5`): Variant works safely for Variant arrays,
    // Collections, Dictionaries, and Range default members.
    if (relIdx === 0 && next?.rawText === '(') {
        return 'Variant';
    }

    // 8. Row/column numeric argument in `Cells(x, 1)`, `Rows(x)`, `Offset(x, ...)`, `Resize(x, ...)`.
    const enclosingCall = enclosingCallNameAndArgIndex(sub, relIdx);
    if (
        enclosingCall &&
        ROW_COL_INDEX_CALLS.has(enclosingCall.callee) &&
        isSoleArgToken(sub, relIdx)
    ) {
        if (enclosingCall.callee === 'cells' && enclosingCall.argIndex === 0) {
            return 'Long';
        }
        if (enclosingCall.callee === 'offset' || enclosingCall.callee === 'resize') {
            return 'Long';
        }
    }

    // 9. Comparison or binary expression peer (`If x = 1 Then`, `Do While x < 5`, `a = x + 1`).
    const peerType = inferTypeFromBinaryNeighbor(sub, relIdx, prev, next);
    if (peerType) {
        return peerType;
    }

    // 10. Counted `For` loop bound/step expression (`For i = start To limit Step inc`) -> Long.
    if (sub[0]?.rawText.toLowerCase() === 'for' && sub[1]?.rawText.toLowerCase() !== 'each') {
        const prevKw = prev?.rawText.toLowerCase();
        const nextKw = next?.rawText.toLowerCase();
        if ((prevKw === 'to' || prevKw === 'step') && (next === undefined || nextKw === 'step')) {
            return 'Long';
        }
        if (prevKw === '=' && nextKw === 'to') {
            return 'Long';
        }
    }

    // 11. Standalone boolean condition (`If flag Then`, `ElseIf flag Then`, `Do While/Until flag`,
    // `Loop While/Until flag`, `While flag`, `Not flag`, `flag And/Or/Xor ...`) -> Boolean.
    const prevLower = prev?.rawText.toLowerCase();
    const nextLower = next?.rawText.toLowerCase();
    const isStandaloneCondition =
        (relIdx === 1 &&
            sub.length === 2 &&
            (prevLower === 'if' || prevLower === 'elseif' || prevLower === 'while')) ||
        (relIdx === 2 &&
            sub.length === 3 &&
            (sub[0]!.rawText.toLowerCase() === 'do' || sub[0]!.rawText.toLowerCase() === 'loop') &&
            (prevLower === 'while' || prevLower === 'until'));
    if (
        isStandaloneCondition ||
        prevLower === 'not' ||
        ((prevLower === 'and' || prevLower === 'or' || prevLower === 'xor') &&
            (next === undefined ||
                nextLower === 'and' ||
                nextLower === 'or' ||
                nextLower === 'xor')) ||
        ((nextLower === 'and' || nextLower === 'or' || nextLower === 'xor') &&
            (prev === undefined ||
                prevLower === 'if' ||
                prevLower === 'elseif' ||
                prevLower === 'while' ||
                prevLower === 'until' ||
                prevLower === 'and' ||
                prevLower === 'or' ||
                prevLower === 'xor' ||
                prevLower === '('))
    ) {
        return 'Boolean';
    }

    return 'Variant';
}

function inferSelectCaseType(source: string, selectBlock: SelectBlockNode): string | undefined {
    const text = source.slice(selectBlock.span.start, selectBlock.span.end);
    const lines = text.split(/\r?\n/);
    let inferred: string | undefined;
    for (let i = 1; i < lines.length; i++) {
        const trimmed = lines[i]!.trim();
        if (!/^Case\b/i.test(trimmed) || /^Case\s+Else\b/i.test(trimmed)) {
            continue;
        }
        const arm = trimmed.replace(/^Case\s+/i, '');
        const armToks = tokenize(arm).filter((t) => t.kind !== 'newline' && t.kind !== 'comment');
        if (armToks.length === 0) {
            continue;
        }
        // Check first literal in `Case 1`, `Case 1 To 5`, `Case Is > 1`, `Case "a", "b"`.
        let idx = 0;
        if (armToks[0]!.rawText.toLowerCase() === 'is' && armToks.length >= 3) {
            idx = 2;
        }
        const sample = inferLiteralTokenType(armToks, idx);
        if (!sample) {
            return undefined;
        }
        if (!inferred) {
            inferred = sample;
        } else if (inferred !== sample) {
            if (
                (inferred === 'Long' && sample === 'Double') ||
                (inferred === 'Double' && sample === 'Long')
            ) {
                inferred = 'Double';
            } else {
                return undefined;
            }
        }
    }
    return inferred;
}

const COMPARISON_OPS = new Set(['=', '<>', '<', '>', '<=', '>=']);
const NUMERIC_INT_OPS = new Set(['+', '-', '*', '\\', 'mod']);
const NUMERIC_FLOAT_OPS = new Set(['/', '^']);

function inferTypeFromBinaryNeighbor(
    sub: readonly VbaToken[],
    relIdx: number,
    prev: VbaToken | undefined,
    next: VbaToken | undefined,
): string | undefined {
    const nextOp = next?.rawText.toLowerCase();
    const prevOp = prev?.rawText.toLowerCase();

    if (nextOp === '&' || prevOp === '&') {
        return 'String';
    }
    if (nextOp && COMPARISON_OPS.has(nextOp)) {
        const peer = inferLiteralTokenType(sub, relIdx + 2);
        if (peer) {
            return peer;
        }
    }
    if (prevOp && COMPARISON_OPS.has(prevOp)) {
        const peer = inferLiteralTokenTypeEndingAt(sub, relIdx - 2);
        if (peer) {
            return peer;
        }
    }
    if (nextOp && NUMERIC_FLOAT_OPS.has(nextOp)) {
        return 'Double';
    }
    if (prevOp && NUMERIC_FLOAT_OPS.has(prevOp)) {
        return 'Double';
    }
    if (nextOp && NUMERIC_INT_OPS.has(nextOp)) {
        const peer = inferLiteralTokenType(sub, relIdx + 2);
        if (peer === 'Double' || peer === 'Single') {
            return 'Double';
        }
        if (peer === 'Long' || peer === 'Integer') {
            return 'Long';
        }
    }
    if (prevOp && NUMERIC_INT_OPS.has(prevOp)) {
        const peer = inferLiteralTokenTypeEndingAt(sub, relIdx - 2);
        if (peer === 'Double' || peer === 'Single') {
            return 'Double';
        }
        if (peer === 'Long' || peer === 'Integer') {
            return 'Long';
        }
    }
    return undefined;
}

function inferTypeFromTokens(rhs: readonly VbaToken[]): string | undefined {
    if (rhs.length === 0) {
        return undefined;
    }
    if (rhs[0]!.rawText.toLowerCase() === 'new') {
        return 'Object';
    }
    // Single literal (with optional unary +/-)
    const direct = inferLiteralTokenType(rhs, 0);
    if (
        direct &&
        (rhs.length === 1 ||
            (rhs.length === 2 && (rhs[0]!.rawText === '-' || rhs[0]!.rawText === '+')))
    ) {
        return direct;
    }
    // Simple string concatenation
    if (rhs.some((t) => t.rawText === '&')) {
        return 'String';
    }
    return undefined;
}

function inferLiteralTokenType(toks: readonly VbaToken[], idx: number): string | undefined {
    let i = idx;
    if (i < toks.length && (toks[i]!.rawText === '-' || toks[i]!.rawText === '+')) {
        i++;
    }
    const tok = toks[i];
    if (!tok) {
        return undefined;
    }
    if (tok.kind === 'integerLiteral') {
        if (/[!#]$/.test(tok.rawText)) {
            return 'Double';
        }
        return 'Long';
    }
    if (tok.kind === 'floatLiteral') {
        return 'Double';
    }
    if (tok.kind === 'stringLiteral') {
        return 'String';
    }
    if (tok.kind === 'dateLiteral') {
        return 'Date';
    }
    const lower = tok.rawText.toLowerCase();
    if (lower === 'true' || lower === 'false') {
        return 'Boolean';
    }
    return undefined;
}

function inferLiteralTokenTypeEndingAt(toks: readonly VbaToken[], idx: number): string | undefined {
    if (idx < 0 || idx >= toks.length) {
        return undefined;
    }
    return inferLiteralTokenType(toks, idx);
}

function enclosingCallNameAndArgIndex(
    sub: readonly VbaToken[],
    relIdx: number,
): { callee: string; argIndex: number } | undefined {
    let depth = 0;
    let commas = 0;
    for (let i = relIdx - 1; i >= 0; i--) {
        const raw = sub[i]!.rawText;
        if (raw === ')') {
            depth++;
        } else if (raw === '(') {
            if (depth === 0) {
                const calleeTok = sub[i - 1];
                if (
                    calleeTok &&
                    (calleeTok.kind === 'identifier' || calleeTok.kind === 'keyword')
                ) {
                    return { callee: calleeTok.rawText.toLowerCase(), argIndex: commas };
                }
                return undefined;
            }
            depth--;
        } else if (raw === ',' && depth === 0) {
            commas++;
        }
    }
    return undefined;
}

function isSoleArgToken(sub: readonly VbaToken[], relIdx: number): boolean {
    const prev = sub[relIdx - 1]?.rawText;
    const next = sub[relIdx + 1]?.rawText;
    return (prev === '(' || prev === ',') && (next === ',' || next === ')');
}

function subStatementStartIndex(toks: readonly VbaToken[], tokIdx: number): number {
    let start = 0;
    let depth = 0;
    for (let i = 0; i < tokIdx; i++) {
        const raw = toks[i]!.rawText;
        if (raw === '(') {
            depth++;
        } else if (raw === ')' && depth > 0) {
            depth--;
        } else if (depth === 0) {
            const lower = raw.toLowerCase();
            if (
                toks[i]!.kind === 'colon' ||
                (toks[i]!.kind === 'keyword' && (lower === 'then' || lower === 'else'))
            ) {
                start = i + 1;
            }
        }
    }
    if (start < tokIdx && toks[start]!.kind === 'integerLiteral') {
        start++;
    }
    return start;
}

function subStatementEndIndex(toks: readonly VbaToken[], tokIdx: number): number {
    let depth = 0;
    for (let i = tokIdx; i < toks.length; i++) {
        const raw = toks[i]!.rawText;
        if (raw === '(') {
            depth++;
        } else if (raw === ')' && depth > 0) {
            depth--;
        } else if (depth === 0) {
            const lower = raw.toLowerCase();
            if (
                toks[i]!.kind === 'colon' ||
                (toks[i]!.kind === 'keyword' && (lower === 'then' || lower === 'else'))
            ) {
                return i;
            }
        }
    }
    return toks.length;
}

function findTokenIndexAt(
    toks: readonly VbaToken[],
    baseOffset: number,
    absoluteStart: number,
): number {
    for (let i = 0; i < toks.length; i++) {
        const absStart = baseOffset + toks[i]!.start;
        const absEnd = baseOffset + toks[i]!.end;
        if (absoluteStart >= absStart && absoluteStart < absEnd) {
            return i;
        }
    }
    return -1;
}

function firstStatementTokenIndex(toks: readonly VbaToken[]): number {
    let idx = 0;
    if (idx < toks.length && toks[idx]!.kind === 'integerLiteral') {
        idx++;
    }
    if (
        idx + 1 < toks.length &&
        toks[idx]!.kind === 'identifier' &&
        toks[idx + 1]!.kind === 'colon'
    ) {
        idx += 2;
    }
    return idx < toks.length ? idx : -1;
}

function declarationSiteFor(source: string, member: ProcedureNode): DeclarationSite | undefined {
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
        const trailingOnLine = source
            .slice(lastDecl.span.end, lineEndAtOrAfter(source, lastDecl.span.end))
            .trimStart();
        if (trailingOnLine.startsWith(':')) {
            // `Dim a As Long: For i = 1 To 5` shares a physical line with executable statements;
            // insert a new Dim line right above it rather than after the whole physical line.
            return {
                insertAt: lineStartAtAnyBreak(source, lastDecl.span.start),
                indent: leadingWhitespaceOfLineAt(source, lastDecl.span.start),
                eol,
            };
        }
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

/**
 * Computes the insertion site directly above the FIRST usage of `variableName` in `member` (#540),
 * matching the indentation of that statement's starting line while guarding against line
 * continuations, `Case` arms, `ElseIf`/`Else` clauses, and single-line procedures.
 */
function aboveUsageSiteFor(
    source: string,
    member: ProcedureNode,
    variableName: string,
    fallbackSpan: Span,
): DeclarationSite | undefined {
    const bodyStart = procedureBodyStartOffset(source, member);
    if (bodyStart === undefined) {
        return declarationSiteFor(source, member);
    }

    const firstUseOffset =
        findFirstUsageOffsetInBody(source, bodyStart, member.span.end, variableName) ??
        fallbackSpan.start;

    const headerLineStart = lineStartAtAnyBreak(source, member.span.start);
    const useLineStart = lineStartAtAnyBreak(source, firstUseOffset);

    // Single-line procedure (e.g. `Sub Foo(): b = 2: End Sub`): insert inline right before
    // the sub-statement using the variable so the declaration remains inside the procedure.
    if (useLineStart === headerLineStart) {
        const lineEnd = lineEndAtOrAfter(source, headerLineStart);
        const lineToks = tokenize(source.slice(headerLineStart, lineEnd)).filter(
            (t) => t.kind !== 'newline' && t.kind !== 'comment',
        );
        const idx = findTokenIndexAt(lineToks, headerLineStart, firstUseOffset);
        if (idx >= 0) {
            const subStartIdx = subStatementStartIndex(lineToks, idx);
            const insertAt = headerLineStart + lineToks[subStartIdx]!.start;
            return { insertAt, indent: '', eol: '', inline: true };
        }
        return declarationSiteFor(source, member);
    }

    const eol = source.includes('\r\n') ? '\r\n' : '\n';
    // Walk up past any VBA line continuations (` _`) so we never split a continued statement.
    let anchorLineStart = logicalStatementLineStart(source, firstUseOffset);

    // A statement cannot legally sit between `Select Case` and its first `Case`, and placing
    // `Dim` above `ElseIf`/`Else` inside the preceding branch reads awkwardly; loop upward
    // until the anchor line is outside any `Case` / `ElseIf` / `Else` clause.
    for (let lift = 0; lift < 16; lift++) {
        const anchorLineText = source
            .slice(anchorLineStart, lineEndAtOrAfter(source, anchorLineStart))
            .trim();
        let liftedStart: number | undefined;
        if (/^Case\b/i.test(anchorLineText)) {
            const selectBlock = findInnermostBlockOfKind<SelectBlockNode>(
                member.body,
                anchorLineStart,
                'SelectBlock',
            );
            if (selectBlock) {
                liftedStart = logicalStatementLineStart(source, selectBlock.span.start);
            }
        } else if (/^(?:ElseIf|Else)\b/i.test(anchorLineText)) {
            const ifBlock = findInnermostBlockOfKind<IfBlockNode>(
                member.body,
                anchorLineStart,
                'IfBlock',
            );
            if (ifBlock) {
                liftedStart = logicalStatementLineStart(source, ifBlock.span.start);
            }
        }
        if (liftedStart === undefined || liftedStart >= anchorLineStart) {
            break;
        }
        anchorLineStart = liftedStart;
    }

    return {
        insertAt: anchorLineStart,
        indent: leadingWhitespaceOfLineAt(source, anchorLineStart),
        eol,
    };
}

function findFirstUsageOffsetInBody(
    source: string,
    bodyStart: number,
    bodyEnd: number,
    variableName: string,
): number | undefined {
    const targetLower = variableName.toLowerCase();
    const toks = tokenize(source.slice(bodyStart, bodyEnd));
    let atLineStart = true;

    for (let i = 0; i < toks.length; i++) {
        const tok = toks[i]!;
        if (tok.kind === 'newline') {
            atLineStart = true;
            continue;
        }
        if (tok.kind === 'comment') {
            continue;
        }

        const prevNonTrivia = previousCodeToken(toks, i);
        const nextNonTrivia = nextCodeToken(toks, i);

        if (tok.kind === 'identifier' && tok.rawText.toLowerCase() === targetLower) {
            // Skip member names (`obj.x`, `rs!x`).
            if (prevNonTrivia && (prevNonTrivia.rawText === '.' || prevNonTrivia.rawText === '!')) {
                atLineStart = false;
                continue;
            }
            // Skip named argument labels (`Foo x:=1`).
            if (
                nextNonTrivia?.rawText === ':=' ||
                (nextNonTrivia?.kind === 'colon' && nextCodeToken(toks, i + 1)?.rawText === '=')
            ) {
                atLineStart = false;
                continue;
            }
            // Skip standalone line labels (`x:` at start of line).
            if (atLineStart && nextNonTrivia?.kind === 'colon') {
                atLineStart = false;
                continue;
            }
            return bodyStart + tok.start;
        }

        atLineStart = false;
    }

    return undefined;
}

function previousCodeToken(toks: readonly VbaToken[], idx: number): VbaToken | undefined {
    for (let i = idx - 1; i >= 0; i--) {
        if (toks[i]!.kind !== 'newline' && toks[i]!.kind !== 'comment') {
            return toks[i];
        }
    }
    return undefined;
}

function nextCodeToken(toks: readonly VbaToken[], idx: number): VbaToken | undefined {
    for (let i = idx + 1; i < toks.length; i++) {
        if (toks[i]!.kind !== 'newline' && toks[i]!.kind !== 'comment') {
            return toks[i];
        }
    }
    return undefined;
}

function logicalStatementLineStart(source: string, offset: number): number {
    let lineStart = lineStartAtAnyBreak(source, offset);
    while (lineStart > 0) {
        const prevEnd =
            lineStart >= 2 && source[lineStart - 2] === '\r' && source[lineStart - 1] === '\n'
                ? lineStart - 2
                : lineStart - 1;
        const prevStart = lineStartAtAnyBreak(source, prevEnd);
        const prevText = stripLineComment(source.slice(prevStart, prevEnd)).trimEnd();
        if (
            prevText.length >= 2 &&
            prevText.endsWith('_') &&
            /[ \t]/.test(prevText[prevText.length - 2]!)
        ) {
            lineStart = prevStart;
            continue;
        }
        break;
    }
    return lineStart;
}

function logicalStatementSpanAt(source: string, offset: number): Span {
    const start = logicalStatementLineStart(source, offset);
    let end = lineEndAtOrAfter(source, offset);
    while (end < source.length) {
        const lineText = stripLineComment(
            source.slice(lineStartAtAnyBreak(source, end), end),
        ).trimEnd();
        if (
            lineText.length >= 2 &&
            lineText.endsWith('_') &&
            /[ \t]/.test(lineText[lineText.length - 2]!)
        ) {
            const nextLineStart = lineStartAfter(source, end);
            if (nextLineStart <= end) {
                break;
            }
            end = lineEndAtOrAfter(source, nextLineStart);
            continue;
        }
        break;
    }
    return { start, end };
}

function stripLineComment(line: string): string {
    let inString = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i]!;
        if (inString) {
            if (ch === '"') {
                if (line[i + 1] === '"') {
                    i++;
                } else {
                    inString = false;
                }
            }
            continue;
        }
        if (ch === '"') {
            inString = true;
        } else if (ch === "'") {
            return line.slice(0, i);
        }
    }
    return line;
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
