// Bare identifier completion and canonical casing for designer-declared form controls (#578).
//
// `resolveIdentifierCompletions` in the shared analyzer does not currently accept
// `implicitMembers`, so inside a UserForm or Access form/report code-behind typing a bare control
// name (without `Me.`) offered only declared procedures like `spProductNumber_Change` while member
// access (`spProductNumber.`) and hover already knew the control. Merging `ctx.implicitMembers`
// here at VBA's true scope precedence (after current-module locals/declarations, before code names,
// other modules, host globals, and runtime symbols) closes both completion and bare auto-casing.

import {
    identifierSpanEndingAt,
    isProcedureKind,
    tokenize,
    type CompletionCursorContext,
    type IdentifierCompletion,
    type VbaToken,
} from '../../../xlide_vscode/src/analyzer';
import { completionLineCursorContext } from '../../../xlide_vscode/src/analyzer/completion/cursorContext';
import { bareTypeName } from '../../../xlide_vscode/src/analyzer/host/hostModel';
import { t } from '../../../xlide_vscode/src/analyzer/i18n';
import {
    isIdentLike,
    isTypeSuffixOf,
    tokensWithoutLeadingLineNumber,
} from '../../../xlide_vscode/src/analyzer/lexer/tokenHelpers';
import { editorModuleSymbols } from '../../../xlide_vscode/src/analyzer/symbols/editorModuleSymbols';
import { lineStartAtAnyBreak } from '../../../xlide_vscode/src/vbaSourceScan';
import type { AssembledContext } from './moduleContext';
import type { TextEditPayload } from './protocol';

export interface ImplicitMemberCompletionItem {
    name: string;
    kind: 'property';
    detail: string;
    documentation: string;
    callable: false;
    insertText?: string;
}

export type CompletionIdentifier = IdentifierCompletion | ImplicitMemberCompletionItem;

const PLAIN_IDENTIFIER_RE = /^[\p{L}_][\p{L}\p{M}\p{N}_]*$/u;

const DECLARATION_INTRODUCERS = new Set([
    'dim',
    'const',
    'redim',
    'static',
    'public',
    'private',
    'friend',
    'global',
    'withevents',
    'sub',
    'function',
    'property',
    'type',
    'enum',
    'declare',
    'event',
]);

const LABEL_KEYWORDS = new Set(['goto', 'gosub', 'resume']);

function isFinishedWord(token: VbaToken): boolean {
    return (
        isIdentLike(token) || (token.kind === 'bracketedIdentifier' && token.rawText.endsWith(']'))
    );
}

function statementTokensUpTo(
    tokens: readonly VbaToken[],
    last: number,
    statementStart: number,
): readonly VbaToken[] {
    if (last < 0) {
        return [];
    }
    let first = last;
    while (
        first > 0 &&
        tokens[first - 1]!.start >= statementStart &&
        !/^(then|else)$/i.test(tokens[first - 1]!.rawText)
    ) {
        first -= 1;
    }
    if (tokens[first]!.start < statementStart) {
        return [];
    }
    return tokensWithoutLeadingLineNumber(tokens.slice(first, last + 1));
}

function isTypeOfOperand(statement: readonly VbaToken[], isIndex: number): boolean {
    let depth = 0;
    for (let i = isIndex - 1; i >= 0; i -= 1) {
        const word = statement[i]!.rawText.toLowerCase();
        if (word === ')') {
            depth += 1;
        } else if (word === '(' && depth > 0) {
            depth -= 1;
        } else if (depth === 0 && word === 'typeof') {
            return true;
        } else if (depth === 0 && /^(and|or|xor|not|eqv|imp|is|then|\(|,|=)$/.test(word)) {
            return false;
        }
    }
    return false;
}

function inDeclaredNames(tokensBeforeTarget: readonly VbaToken[]): boolean {
    const procedure = tokensBeforeTarget.some((token) =>
        /^(sub|function|property|declare|event)$/i.test(token.rawText),
    );
    let depth = 0;
    let parameters = false;
    let value = false;
    for (const token of tokensBeforeTarget) {
        if (token.rawText === '(') {
            depth += 1;
            if (procedure && depth === 1 && !parameters) {
                parameters = true;
                value = false;
            }
        } else if (token.rawText === ')') {
            depth -= 1;
            if (parameters && depth === 0) {
                value = false;
            }
        } else if (depth === 0 || (parameters && depth === 1)) {
            if (token.rawText === ',') {
                value = false;
            } else if (token.rawText === '=') {
                value = true;
            }
        }
    }
    return !value && (depth === 0 || (parameters && depth === 1));
}

function finishedWordEndsList(
    tokens: readonly VbaToken[],
    last: number,
    statementStart: number,
): boolean {
    const statement = statementTokensUpTo(tokens, last, statementStart);
    if (statement.length === 0) {
        return false;
    }
    if (
        DECLARATION_INTRODUCERS.has(statement[0]!.rawText.toLowerCase()) &&
        inDeclaredNames(statement.slice(0, -1))
    ) {
        return true;
    }
    let name = statement.length - 1;
    while (
        name >= 2 &&
        statement[name - 1]!.rawText === '.' &&
        isFinishedWord(statement[name - 2]!)
    ) {
        name -= 2;
    }
    const word = statement[statement.length - 1]!.rawText.toLowerCase();
    const before =
        name > 0 && isIdentLike(statement[name - 1]!)
            ? statement[name - 1]!.rawText.toLowerCase()
            : '';
    const typeOf = before === 'is' && isTypeOfOperand(statement, name - 1);
    return (
        LABEL_KEYWORDS.has(word) ||
        LABEL_KEYWORDS.has(before) ||
        before === 'as' ||
        before === 'new' ||
        word === 'implements' ||
        before === 'implements' ||
        typeOf
    );
}

/**
 * Returns the lowercased bare-identifier prefix when `cursor` sits in a position where a form
 * control identifier can legally appear, or `null` in comments, strings, member/bang access,
 * type clauses, declaration names, or label operands.
 */
export function implicitMemberCompletionPrefix(cursor: CompletionCursorContext): string | null {
    if (cursor.inComment || cursor.inString) {
        return null;
    }

    const tokens = cursor.significantTokens;
    let last = tokens.length - 1;
    let partial = '';
    if (isTypeSuffixOf(tokens[last], tokens[last - 1])) {
        last -= 1;
    }
    if (last >= 0 && tokens[last] === cursor.partialToken) {
        partial = tokens[last]!.rawText;
        last -= 1;
    } else if (last >= 0 && tokens[last]!.kind === 'newline') {
        last -= 1;
    } else if (last >= 0 && isFinishedWord(tokens[last]!)) {
        if (finishedWordEndsList(tokens, last, cursor.statementStart)) {
            return null;
        }
    }

    const before = last >= 0 ? tokens[last] : undefined;
    if (before) {
        if (before.rawText === '.' || before.rawText === '!') {
            return null;
        }
        if (isIdentLike(before)) {
            const lower = before.rawText.toLowerCase();
            if (
                lower === 'as' ||
                lower === 'new' ||
                lower === 'implements' ||
                DECLARATION_INTRODUCERS.has(lower) ||
                LABEL_KEYWORDS.has(lower)
            ) {
                return null;
            }
            if (lower === 'is') {
                const statement = statementTokensUpTo(tokens, last, cursor.statementStart);
                if (statement.length > 0 && isTypeOfOperand(statement, statement.length - 1)) {
                    return null;
                }
            }
        }
    }

    if (last >= 0) {
        const statementBefore = statementTokensUpTo(tokens, last, cursor.statementStart);
        if (statementBefore.length > 0 && statementBefore[0]!.rawText === '#') {
            return null;
        }
        if (
            statementBefore.length > 0 &&
            DECLARATION_INTRODUCERS.has(statementBefore[0]!.rawText.toLowerCase()) &&
            inDeclaredNames(statementBefore)
        ) {
            return null;
        }
    }

    const cleanPartial = partial.startsWith('[') ? partial.slice(1).replace(/\]$/, '') : partial;
    return cleanPartial.toLowerCase();
}

/** Lowercased names of declarations in the current module that shadow a form control at `offset`. */
export function inScopeDeclaredNames(
    source: string,
    offset: number,
    moduleName: string,
    moduleKind: AssembledContext['moduleKind'],
): ReadonlySet<string> {
    let mod;
    try {
        mod = editorModuleSymbols(moduleName, moduleKind, source);
    } catch {
        return new Set();
    }

    const names = new Set<string>();
    const enclosing = mod.all.find(
        (s) => isProcedureKind(s.kind) && offset >= s.fullSpan.start && offset <= s.fullSpan.end,
    );
    if (enclosing) {
        for (const child of enclosing.children ?? []) {
            names.add(child.name.toLowerCase());
        }
        if (enclosing.kind === 'function' || enclosing.kind === 'propertyGet') {
            names.add(enclosing.name.toLowerCase());
        }
    }

    for (const child of mod.root.children ?? []) {
        names.add(child.name.toLowerCase());
        if (child.kind === 'enum') {
            for (const member of child.children ?? []) {
                names.add(member.name.toLowerCase());
            }
        }
    }

    return names;
}

/**
 * Merges bare completions for `ctx.implicitMembers` into `baseIdentifiers` at VBA's scope
 * precedence: local and module declarations shadow controls, and controls shadow code names,
 * other modules, host globals, and VBA runtime names.
 */
export function mergeImplicitMemberCompletions(
    source: string,
    offset: number,
    cursor: CompletionCursorContext,
    ctx: AssembledContext,
    baseIdentifiers: readonly IdentifierCompletion[],
): CompletionIdentifier[] {
    if (!ctx.implicitMembers?.length) {
        return [...baseIdentifiers];
    }

    const lowerPartial = implicitMemberCompletionPrefix(cursor);
    if (lowerPartial === null) {
        return [...baseIdentifiers];
    }

    const shadowed = inScopeDeclaredNames(source, offset, ctx.current.name, ctx.moduleKind);
    const owner = ctx.meProjectType ?? ctx.current.name;
    const controlHeading = owner
        ? t('vba.hover.controlOnNamedForm', { owner })
        : t('vba.hover.controlOnForm');
    const controlLabel = t('vba.hover.controlOnForm');

    const controlItems: ImplicitMemberCompletionItem[] = [];
    const controlNames = new Set<string>();

    for (const member of ctx.implicitMembers) {
        const name = member.name.trim();
        if (!name) {
            continue;
        }
        const key = name.toLowerCase();
        if (controlNames.has(key) || shadowed.has(key) || !key.startsWith(lowerPartial)) {
            continue;
        }
        controlNames.add(key);

        const displayType = member.type ? bareTypeName(member.type) : '';
        const detail = displayType ? `${controlLabel} As ${displayType}` : controlLabel;
        const decl = member.type ? `${name} As ${member.type}` : name;
        const documentation = `**${controlHeading}**\n\n\`\`\`vba\n${decl}\n\`\`\``;
        const needsBrackets =
            !PLAIN_IDENTIFIER_RE.test(name) && !(name.startsWith('[') && name.endsWith(']'));

        controlItems.push({
            name,
            kind: 'property',
            detail,
            documentation,
            callable: false,
            ...(needsBrackets ? { insertText: `[${name}]` } : {}),
        });
    }

    if (controlItems.length === 0) {
        return [...baseIdentifiers];
    }

    const localItems: CompletionIdentifier[] = [];
    const outerItems: CompletionIdentifier[] = [];
    for (const item of baseIdentifiers) {
        const key = item.name.toLowerCase();
        if (controlNames.has(key)) {
            continue;
        }
        if (item.kind === 'value' || shadowed.has(key)) {
            localItems.push(item);
        } else {
            outerItems.push(item);
        }
    }

    return [...localItems, ...controlItems, ...outerItems];
}

function physicalLineWindow(
    source: string,
    start: number,
    end: number,
): { start: number; end: number } {
    let windowEnd = end;
    while (windowEnd < source.length && source[windowEnd] !== '\n' && source[windowEnd] !== '\r') {
        windowEnd += 1;
    }
    let windowStart = lineStartAtAnyBreak(source, start);
    while (windowStart > 0) {
        const lineEnd =
            source[windowStart - 1] === '\n' && source[windowStart - 2] === '\r'
                ? windowStart - 2
                : windowStart - 1;
        const previousStart = lineStartAtAnyBreak(source, lineEnd);
        if (!/\s_[ \t]*$/.test(source.slice(previousStart, lineEnd))) {
            break;
        }
        windowStart = previousStart;
    }
    return { start: windowStart, end: windowEnd };
}

/**
 * Applies canonical casing for bare designer-declared controls in `ctx.implicitMembers`. Local and
 * module declarations take precedence over controls, and controls take precedence over shadowed
 * host globals or runtime names.
 */
export function applyImplicitMemberCanonicalCase(
    source: string,
    span: { start: number; end: number },
    single: boolean,
    ctx: AssembledContext,
    edits: TextEditPayload[],
): TextEditPayload[] {
    if (!ctx.implicitMembers?.length) {
        return edits;
    }

    const controlsByLower = new Map<string, string>();
    for (const member of ctx.implicitMembers) {
        if (!PLAIN_IDENTIFIER_RE.test(member.name)) {
            continue;
        }
        const key = member.name.toLowerCase();
        if (!controlsByLower.has(key)) {
            controlsByLower.set(key, member.name);
        }
    }
    if (controlsByLower.size === 0) {
        return edits;
    }

    const candidates: { start: number; end: number; word: string; canonical: string }[] = [];
    if (single) {
        const wordSpan = identifierSpanEndingAt(source, span.end);
        if (wordSpan) {
            const word = source.slice(wordSpan.start, wordSpan.end);
            const canonical = controlsByLower.get(word.toLowerCase());
            if (canonical) {
                candidates.push({ start: wordSpan.start, end: wordSpan.end, word, canonical });
            }
        }
    } else {
        const safeStart = Math.max(0, Math.min(span.start, source.length));
        const safeEnd = Math.max(safeStart, Math.min(span.end, source.length));
        const window = physicalLineWindow(source, safeStart, safeEnd);
        for (const token of tokenize(source.slice(window.start, window.end))) {
            if (token.kind !== 'identifier') {
                continue;
            }
            const start = window.start + token.start;
            const end = window.start + token.end;
            if (start < safeStart || end > safeEnd) {
                continue;
            }
            const charSpan = identifierSpanEndingAt(source, end);
            if (!charSpan || charSpan.start !== start || charSpan.end !== end) {
                continue;
            }
            const word = source.slice(start, end);
            const canonical = controlsByLower.get(word.toLowerCase());
            if (canonical) {
                candidates.push({ start, end, word, canonical });
            }
        }
    }

    if (candidates.length === 0) {
        return edits;
    }

    let result = edits;
    for (const candidate of candidates) {
        const cursor = completionLineCursorContext(source, candidate.end);
        const partial = cursor.partialToken;
        if (
            !partial ||
            partial.kind !== 'identifier' ||
            partial.start !== candidate.start ||
            partial.end !== candidate.end
        ) {
            continue;
        }
        if (implicitMemberCompletionPrefix(cursor) === null) {
            continue;
        }
        const shadowed = inScopeDeclaredNames(
            source,
            candidate.end,
            ctx.current.name,
            ctx.moduleKind,
        );
        if (shadowed.has(candidate.word.toLowerCase())) {
            continue;
        }

        const filtered = result.filter(
            (edit) => edit.start !== candidate.start || edit.end !== candidate.end,
        );
        if (candidate.canonical !== candidate.word) {
            filtered.push({
                start: candidate.start,
                end: candidate.end,
                text: candidate.canonical,
            });
        }
        result = filtered;
    }

    return result;
}
