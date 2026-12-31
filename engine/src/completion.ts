// Serves completions by reusing the editor extension's analyzer resolvers.
//
// The resolvers are pure: source text in, plain completion data out, with project facts passed as
// data. The facts come from the shared assembly in moduleContext.ts - the same assembly hover
// uses - so every feature describes the same project. Reusing the resolvers keeps one completion
// behaviour shared between the two products instead of two that drift.

import {
    hasDocContent,
    renderDocMarkdown,
    resolveArgumentValueCompletion,
    resolveIdentifierCompletions,
    resolveKeywordCompletions,
    resolveMemberCompletions,
    resolveProcedureLabelCompletions,
    resolveTypeCompletions,
    type ArgumentValueCompletion,
    type CompletionCursorContext,
    type HostConstant,
    type KeywordCompletion,
    type MemberCompletion,
    type TypeCompletion,
    type VbaProcedureLabelCompletion,
} from '../../../xlide_vscode/src/analyzer';
import { engineUiT } from './engineI18n';
import { resolveAssignmentValueCompletion } from '../../../xlide_vscode/src/analyzer/completion/assignmentValueCompletion';
import { completionLineCursorContext } from '../../../xlide_vscode/src/analyzer/completion/cursorContext';
import {
    asNewDeclarationDetail,
    isAsNewDeclarationContext,
    isObjectIsComparisonContext,
    isSetAssignmentValueContext,
    rgbColorDetail,
    statementPrefixBeforeCursor,
} from '../../../xlide_vscode/src/analyzer/completion/specialValues';
import { lexerStrippedLines } from '../../../xlide_vscode/src/analyzer/lexer/strippedLines';
import { tokensWithoutLeadingLineNumber } from '../../../xlide_vscode/src/analyzer/lexer/tokenHelpers';
import { logicalLinesFromStripped } from '../../../xlide_vscode/src/vbaSourceScan';
import { matchCloser, matchOpener } from '../../../xlide_vscode/src/vbaStructuralDiagnostics';
import {
    mergeImplicitMemberCompletions,
    type CompletionIdentifier,
} from './implicitMemberCompletion';
import { assembleContext } from './moduleContext';
import type { CompletionItemPayload, CompletionParams, ModulePayload } from './protocol';

export function completionsFor(
    seeded: readonly ModulePayload[],
    params: CompletionParams & { source: string },
): CompletionItemPayload[] {
    const cursor = completionLineCursorContext(params.source, params.offset);
    if (cursor.inComment || cursor.inString) {
        return [];
    }
    // A standalone unbracketed `_` is VBA's line-continuation token (MS-VBAL 3.2.2), never a
    // valid identifier start. Without this guard the lexer emits an `unknown` token `_` with an
    // empty `partial`, causing type, value, and identifier resolvers to return all in-scope
    // symbols (for example `ThisWorkbook` / `Ten_skoroszyt`) after `& _` (#650).
    if (
        !cursor.partialToken &&
        cursor.before?.kind === 'unknown' &&
        cursor.before.rawText === '_'
    ) {
        return [];
    }

    const trigger = params.triggerCharacter;
    const ctx = assembleContext(seeded, params);

    const memberCtx = {
        codeNames: ctx.codeNames,
        meType: ctx.meType,
        meProjectType: ctx.meProjectType,
        projectClassMembers: ctx.projectClassMembers,
        projectSymbols: ctx.projectSymbols,
        // A form's controls, so `RegionPick.` answers with the ComboBox's members rather than
        // nothing (xlide_vscode#17); the host supplied them with the seed.
        implicitMembers: ctx.implicitMembers,
        // The host this engine runs in, when it is not Excel (the resolvers' default).
        model: ctx.hostModel,
        ...(ctx.referencedProjectSurfaces?.length
            ? {
                  referencedProjectSurfaces: ctx.referencedProjectSurfaces,
                  referencedLookupOrder: ctx.referencedLookupOrder,
              }
            : {}),
    };

    const typeStmtIndex = cursor.partialToken
        ? cursor.significantTokens.length - 2
        : cursor.significantTokens.length - 1;
    const typeStatementPrefix = statementPrefixBeforeCursor(
        cursor.significantTokens,
        typeStmtIndex,
        cursor.statementStart,
    );

    // In a declaration's type position (after As / As New / TypeOf ... Is / Implements), type
    // names are the whole answer: built-ins, the host model's objects, and the project's own
    // classes and types. Run this before the dot-only member short-circuit so qualified type
    // positions (`As Excel.`, `As VBA.`, `As ModTypes.`) return types instead of value members
    // or empty lists.
    const types = resolveTypeCompletions(params.source, params.offset, {
        projectTypes: ctx.projectTypes,
        model: ctx.hostModel,
    });
    const offerAsNew =
        (cursor.partial.length === 0 || 'new'.startsWith(cursor.partial.toLowerCase())) &&
        isAsNewDeclarationContext(typeStatementPrefix);
    if (types.length > 0 || offerAsNew) {
        const typeItems = types.map(typeItem);
        if (offerAsNew) {
            typeItems.unshift({
                label: 'New',
                kind: 'keyword',
                detail: asNewDeclarationDetail(),
                insertText: 'New',
                filterText: 'New',
                sortText: '0:New',
            });
        }
        return typeItems;
    }

    // After a dot in a value position, only members of the receiver are valid; never fall through
    // to global identifiers.
    if (trigger === '.') {
        const members = resolveMemberCompletions(params.source, params.offset, memberCtx);
        return members.map(memberItem);
    }

    // After a dot (for manual Ctrl+Space or typing a member prefix), the receiver's members are
    // the only sensible answer.
    const members = resolveMemberCompletions(params.source, params.offset, memberCtx);
    if (members.length > 0) {
        return members.map(memberItem);
    }

    // After GoTo, GoSub, On Error GoTo, or Resume, offer the enclosing procedure's line labels.
    const labels = resolveProcedureLabelCompletions(params.source, params.offset);
    if (labels.length > 0) {
        return labels.map(labelItem);
    }

    // A grammar position that admits only keywords shows only keywords (for example End, Exit,
    // Option, On Error, or line-start `#` conditional directives).
    const keywordSource = normalizeKeywordSource(params.source, cursor);
    const keywords = filterExitKeywordCompletions(
        resolveKeywordCompletions(keywordSource, params.offset),
        params.source,
        cursor.statementStart,
    );
    if (keywords.exclusive) {
        // When the user types a partial `#`-directive like `#Con` or `#El` and invokes completion,
        // the lexer splits `#` (directive) and `Con` (partialToken) so keyword matching compares
        // `#Const` against bare `Con` and yields empty. Recover by matching the `#` directive list
        // against `#<partial>` so Ctrl+Space on `#Con`, `#El`, `#En`, `#If` completes cleanly.
        if (
            keywords.items.length === 0 &&
            cursor.partialToken &&
            typeStatementPrefix.length === 1 &&
            typeStatementPrefix[0]!.kind === 'directive' &&
            typeStatementPrefix[0]!.rawText === '#'
        ) {
            const allDirectives = resolveKeywordCompletions(
                params.source,
                typeStatementPrefix[0]!.end,
            );
            const partialWithHash = `#${cursor.partial.toLowerCase()}`;
            const partialBare = cursor.partial.toLowerCase();
            return allDirectives.items
                .filter((item) => {
                    const lower = item.label.toLowerCase();
                    const compact = lower.replace(/\s+/g, '');
                    return (
                        lower.startsWith(partialWithHash) ||
                        compact.startsWith(partialWithHash) ||
                        lower.slice(1).startsWith(partialBare)
                    );
                })
                .map(keywordItem);
        }
        return keywords.items.map(keywordItem);
    }

    // `#` only auto-triggers line-start conditional directives (handled above); date literals
    // (`d = #`) and file numbers (`Print #`) stay quiet.
    if (trigger === '#') {
        return [];
    }

    const isSetValuePos = isSetAssignmentValueContext(typeStatementPrefix);
    const isObjIsPos = isObjectIsComparisonContext(typeStatementPrefix);
    const prioritizeNothing = isSetValuePos || isObjIsPos;

    // Spacebar only opens a popup when the cursor sits in an enum/Boolean/color value slot,
    // `Set <target> = `, or `If <obj> Is ` (types, members, labels, and exclusive keywords
    // already returned above). Short-circuit before running the value-completion resolvers
    // on ordinary spaces.
    if (trigger === ' ' && !isSetValuePos && !isObjIsPos && !spaceOpensValueSlot(cursor)) {
        return [];
    }

    // An assignment or call argument whose target declares an enum, Boolean, or color property
    // has a known set of legal values.
    const valueCompletion =
        resolveAssignmentValueCompletion(params.source, params.offset, {
            ...memberCtx,
            moduleName: ctx.current.name,
            moduleKind: ctx.moduleKind,
        }) ??
        resolveArgumentValueCompletion(params.source, params.offset, {
            ...memberCtx,
            moduleName: ctx.current.name,
            moduleSource: params.source,
            projectProcedures: ctx.projectProcedures,
        });

    const resolveIdentifiers = (): CompletionIdentifier[] =>
        mergeImplicitMemberCompletions(
            params.source,
            params.offset,
            cursor,
            ctx,
            resolveIdentifierCompletions(params.source, params.offset, {
                codeNames: ctx.codeNameList,
                codeNameTypes: ctx.codeNames,
                moduleName: ctx.current.name,
                moduleKind: ctx.moduleKind,
                meType: ctx.meType,
                projectMemberSurfaces: ctx.projectClassMembers,
                projectProcedures: ctx.projectProcedures,
                projectSymbols: ctx.projectSymbols,
                model: ctx.hostModel,
            }),
        );

    const buildValueItemsWithShadowing = (
        accepted: ArgumentValueCompletion,
        identifiers: readonly CompletionIdentifier[],
    ): {
        valueItems: CompletionItemPayload[];
        isSameEnumBinding: (id: CompletionIdentifier) => boolean;
    } => {
        const identifiersByName = new Map(identifiers.map((id) => [id.name.toLowerCase(), id]));
        const isSameEnumBinding = (id: CompletionIdentifier): boolean =>
            (accepted.origin === 'source' &&
                id.kind === 'enumMember' &&
                'enumOwner' in id &&
                id.enumOwner?.toLowerCase() === accepted.qualifiedEnumName?.toLowerCase()) ||
            ((accepted.origin === 'runtime' || accepted.origin === 'host') &&
                id.kind === 'constant' &&
                'enumOwner' in id &&
                id.enumOwner?.toLowerCase() === accepted.qualifiedEnumName?.toLowerCase()) ||
            (id.kind === 'value' && accepted.enumName === 'Boolean');
        return {
            valueItems: valueCompletionItems(accepted, identifiersByName, isSameEnumBinding),
            isSameEnumBinding,
        };
    };

    // Auto-trigger characters (",", "(", "=", "+", " ") only open the popup when the slot
    // expects an enum/Boolean/color value, `Set <target> = `, or `If <obj> Is ` (types, members,
    // labels, and exclusive keywords already returned above). Other slots stay quiet.
    if (trigger === ',' || trigger === '(' || trigger === '=' || trigger === '+') {
        if (!valueCompletion) {
            return [];
        }
        return buildValueItemsWithShadowing(valueCompletion, resolveIdentifiers()).valueItems;
    }
    if (trigger === ' ') {
        if (isSetValuePos) {
            const nothingItems = resolveIdentifiers()
                .filter((id) => id.name === 'Nothing' && id.kind === 'value')
                .map((id) => identifierItem(id, true));
            return [...nothingItems, ...keywords.items.map(keywordItem)];
        }
        if (isObjIsPos) {
            return resolveIdentifiers()
                .filter((id) => id.name === 'Nothing' && id.kind === 'value')
                .map((id) => identifierItem(id, true));
        }
        if (!valueCompletion || !spaceOpensValueSlot(cursor)) {
            return [];
        }
        return buildValueItemsWithShadowing(valueCompletion, resolveIdentifiers()).valueItems;
    }

    const identifiers = resolveIdentifiers();

    if (!valueCompletion) {
        return [
            ...identifiers.map((id) => identifierItem(id, prioritizeNothing)),
            ...keywords.items.map(keywordItem),
        ];
    }

    // Prioritize the expected enum/Boolean/color values at the top while keeping local variables
    // and expressions available below them (for example `MsgBox "hi", myButtonsVar`).
    const preferred = new Set(valueCompletion.constants.map((c) => c.name.toLowerCase()));
    const { valueItems, isSameEnumBinding } = buildValueItemsWithShadowing(
        valueCompletion,
        identifiers,
    );
    const remainingIdentifiers = identifiers
        .filter((id) => {
            const lower = id.name.toLowerCase();
            if (valueCompletion.enumName === 'ColorConstants' && lower === 'rgb') {
                return false;
            }
            return !preferred.has(lower) || !isSameEnumBinding(id);
        })
        .map((id) => identifierItem(id, prioritizeNothing));

    return [...valueItems, ...remainingIdentifiers, ...keywords.items.map(keywordItem)];
}

/**
 * Whether a space at `cursor` opens a value position (after `,`, `(`, `=`, `:=`, `+`, bitwise
 * operators `Or`/`And`/`Xor`/`Not`, or right after a bare Sub/method callee with no arguments
 * yet). Returns false after an already-typed value (such as `MsgBox "hi", vbYesNo `) so the
 * enum popup does not re-open between tokens that require an operator.
 */
function spaceOpensValueSlot(cursor: CompletionCursorContext): boolean {
    if (cursor.partialToken) {
        return false;
    }
    const tokens = cursor.significantTokens;
    let stmtStart = tokens.length;
    while (stmtStart > 0 && tokens[stmtStart - 1]!.start >= cursor.statementStart) {
        stmtStart -= 1;
    }
    let stmt = tokens.slice(stmtStart);
    const last = stmt.at(-1);
    if (!last) {
        return false;
    }
    const raw = last.rawText.toLowerCase();
    if (
        raw === ',' ||
        raw === '(' ||
        raw === '=' ||
        raw === ':=' ||
        raw === '+' ||
        raw === 'or' ||
        raw === 'and' ||
        raw === 'xor' ||
        raw === 'not'
    ) {
        return true;
    }

    // Strip optional leading line number (`10 SetStatus `) and single-line `If ... Then` / `Else` prefix.
    if (/^\d+$/.test(stmt[0]!.rawText) && stmt.length > 1) {
        stmt = stmt.slice(1);
    }
    for (let i = stmt.length - 1; i >= 0; i -= 1) {
        const kw = stmt[i]!.rawText.toLowerCase();
        if (kw === 'then' || kw === 'else') {
            stmt = stmt.slice(i + 1);
            break;
        }
    }
    if (stmt.length === 0) {
        return false;
    }

    // Accept a bare Sub/method callee chain (including With-block leading `.` and indexed
    // receivers like `Range("A1").PasteSpecial ` or `Worksheets(1).Protect `) with no
    // top-level `,`, `=`, `:=`, or space-separated argument token yet.
    const isNameToken = (tok: (typeof stmt)[number]): boolean =>
        tok.kind === 'identifier' || tok.kind === 'keyword' || tok.kind === 'bracketedIdentifier';

    if (!isNameToken(stmt[stmt.length - 1]!)) {
        return false;
    }

    let i = 0;
    if (stmt[0]!.rawText === '.') {
        i = 1;
    }
    let expectName = true;
    while (i < stmt.length) {
        const tok = stmt[i]!;
        if (expectName) {
            if (!isNameToken(tok)) {
                return false;
            }
            expectName = false;
            i += 1;
            continue;
        }
        if (tok.rawText === '.') {
            expectName = true;
            i += 1;
            continue;
        }
        if (tok.rawText === '(') {
            let depth = 1;
            i += 1;
            while (i < stmt.length && depth > 0) {
                if (stmt[i]!.rawText === '(') {
                    depth += 1;
                } else if (stmt[i]!.rawText === ')') {
                    depth -= 1;
                }
                i += 1;
            }
            if (depth !== 0) {
                return false;
            }
            continue;
        }
        return false;
    }
    return !expectName;
}

function valueCompletionItems(
    accepted: ArgumentValueCompletion,
    identifiersByName?: ReadonlyMap<string, CompletionIdentifier>,
    isSameEnumBinding?: (id: CompletionIdentifier) => boolean,
): CompletionItemPayload[] {
    const items: CompletionItemPayload[] = [];
    if (accepted.enumName === 'ColorConstants') {
        items.push({
            label: 'RGB',
            kind: 'color',
            detail: rgbColorDetail(),
            insertText: 'RGB(${1:0}, ${2:0}, ${3:0})',
            filterText: 'RGB',
            sortText: '0:RGB',
        });
    }
    for (const constant of accepted.constants) {
        const item = argumentValueItem(constant, accepted);
        if (identifiersByName && isSameEnumBinding) {
            const binding = identifiersByName.get(constant.name.toLowerCase());
            if (binding && binding.kind !== 'library' && !isSameEnumBinding(binding)) {
                const qualifier = accepted.qualifiedEnumName ?? accepted.enumName;
                item.insertText = `${qualifier}.${constant.name}`;
            }
        }
        items.push(item);
    }
    return items;
}

function argumentValueItem(
    constant: HostConstant,
    accepted: ArgumentValueCompletion,
): CompletionItemPayload {
    const documentation = hasDocContent(constant.doc) ? renderDocMarkdown(constant.doc) : undefined;
    return {
        label: constant.name,
        kind: accepted.enumName === 'ColorConstants' ? 'color' : 'enumMember',
        detail:
            constant.value === undefined
                ? accepted.enumName
                : `${accepted.enumName} = ${constant.value}`,
        ...(documentation ? { documentation } : {}),
        sortText: `0:${constant.name}`,
    };
}

function labelItem(label: VbaProcedureLabelCompletion): CompletionItemPayload {
    return {
        label: label.label,
        kind: 'value',
        detail: label.detail || engineUiT('ui.engine.completion.lineLabel'),
        sortText: `0:${label.label}`,
    };
}

function typeItem(type: TypeCompletion): CompletionItemPayload {
    return {
        label: type.name,
        kind: type.kind,
        detail: type.detail,
        documentation: type.documentation,
    };
}

function memberItem(member: MemberCompletion): CompletionItemPayload {
    const needsBrackets =
        !/^[\p{L}_][\p{L}\p{M}\p{N}_]*\$?$/u.test(member.name) &&
        !(member.name.startsWith('[') && member.name.endsWith(']'));
    const kind =
        member.symbolKind === 'constant'
            ? 'constant'
            : member.symbolKind === 'module'
              ? 'module'
              : member.symbolKind === 'enum'
                ? 'enum'
                : member.symbolKind === 'enumMember'
                  ? 'enumMember'
                  : member.kind;
    const detail = member.signature
        ? member.signature
        : member.returns && member.symbolKind !== 'enum' && member.symbolKind !== 'module'
          ? `${member.owner}.${member.name} As ${member.declaredType ?? member.returns}`
          : member.owner;
    return {
        label: member.name,
        kind,
        detail,
        documentation: member.documentation,
        ...(needsBrackets ? { insertText: `[${member.name}]` } : {}),
    };
}

function identifierItem(
    identifier: CompletionIdentifier,
    prioritizeNothing = false,
): CompletionItemPayload {
    return {
        label: identifier.name,
        kind: identifier.kind,
        detail: identifier.detail,
        documentation: identifier.documentation,
        ...('insertText' in identifier && identifier.insertText
            ? { insertText: identifier.insertText }
            : {}),
        ...(prioritizeNothing && identifier.name === 'Nothing' && identifier.kind === 'value'
            ? { sortText: '0:Nothing' }
            : {}),
    };
}

function keywordItem(keyword: KeywordCompletion): CompletionItemPayload {
    return {
        label: keyword.label,
        kind: 'keyword',
        detail: keyword.detail,
        documentation: keyword.documentation,
        insertText: keyword.insertText,
        filterText: keyword.filterText,
        sortText: keyword.sortText,
    };
}

type KeywordCompletionResult = ReturnType<typeof resolveKeywordCompletions>;
type ExitTarget = 'Sub' | 'Function' | 'Property' | 'For' | 'Do';

const EXIT_STATEMENT_RE = /^Exit (Sub|Function|Property|For|Do)$/;
const EXIT_TYPE_FIELD_RE = /^[\p{L}_][\p{L}\p{M}\p{N}_]*\s*(?:\([^)]*\)\s*)?As\b/iu;
const BLOCK_IF_HEADER_END_RE = /(?<![.!])\bThen\s*$/i;

/**
 * Preserves exact UTF-16 offsets while normalizing leading line numbers (`10 Exit `) and
 * single-line `ElseIf <cond> Then <stmt>` branches so `resolveKeywordCompletions` recognizes
 * their statement and follower keywords identically to unnumbered lines and `If ... Then` (#651).
 */
function normalizeKeywordSource(source: string, cursor: CompletionCursorContext): string {
    const stmtTokens = cursor.significantTokens.filter(
        (tok) =>
            tok.start >= cursor.statementStart && tok.kind !== 'newline' && tok.kind !== 'colon',
    );
    const withoutLineNum = tokensWithoutLeadingLineNumber(stmtTokens);
    let normalized = source;

    if (withoutLineNum.length < stmtTokens.length && withoutLineNum.length > 0) {
        const lineNumTok = stmtTokens[0]!;
        normalized =
            normalized.slice(0, lineNumTok.start) +
            ' '.repeat(lineNumTok.end - lineNumTok.start) +
            normalized.slice(lineNumTok.end);
    }

    const head = withoutLineNum[0];
    const nonPartialCount =
        cursor.partialToken && withoutLineNum[withoutLineNum.length - 1] === cursor.partialToken
            ? withoutLineNum.length - 1
            : withoutLineNum.length;
    if (head && head.end - head.start === 6 && head.rawText.toLowerCase() === 'elseif') {
        let hasBranchSeparator = false;
        for (let i = 2; i < nonPartialCount; i += 1) {
            const raw = withoutLineNum[i]!.rawText;
            const prevRaw = withoutLineNum[i - 1]!.rawText;
            if (/^(?:then|else)$/i.test(raw) && prevRaw !== '.' && prevRaw !== '!') {
                hasBranchSeparator = true;
                break;
            }
        }
        if (hasBranchSeparator) {
            normalized = normalized.slice(0, head.start) + '    If' + normalized.slice(head.end);
        }
    } else if (
        head &&
        head.end - head.start === 4 &&
        head.rawText.toLowerCase() === 'else' &&
        nonPartialCount >= 2
    ) {
        normalized = normalized.slice(0, head.start) + '   :' + normalized.slice(head.end);
    }

    return normalized;
}

function isProcedureExitTarget(target: ExitTarget): boolean {
    return target === 'Sub' || target === 'Function' || target === 'Property';
}

function singleLineIfLoopOpener(seg: string): 'For' | 'Do' | undefined {
    if (
        !/^(?:If|ElseIf|Else)(?![\p{L}\p{M}\p{N}_])/iu.test(seg) ||
        BLOCK_IF_HEADER_END_RE.test(seg)
    ) {
        return undefined;
    }
    const parts = seg.split(/(?<![.!])\b(?:Then|Else)\b/i);
    const tail = parts[parts.length - 1]!.trim().replace(/^:+\s*/, '');
    if (!tail || EXIT_TYPE_FIELD_RE.test(tail)) {
        return undefined;
    }
    if (/^For(?![\p{L}\p{M}\p{N}_])/iu.test(tail)) {
        return 'For';
    }
    if (/^Do(?![\p{L}\p{M}\p{N}_])/iu.test(tail)) {
        return 'Do';
    }
    return undefined;
}

interface ConditionalArm {
    readonly chain: number;
    arm: number;
}

interface ExitFrame {
    readonly target: ExitTarget;
    readonly branch: readonly ConditionalArm[];
}

function armsDiverge(a: readonly ConditionalArm[], b: readonly ConditionalArm[]): boolean {
    for (const outer of a) {
        for (const inner of b) {
            if (outer.chain === inner.chain) {
                return outer.arm !== inner.arm;
            }
        }
    }
    return false;
}

function commonBranchPrefix(
    a: readonly ConditionalArm[],
    b: readonly ConditionalArm[],
): ConditionalArm[] {
    const shared: ConditionalArm[] = [];
    const len = Math.min(a.length, b.length);
    for (let i = 0; i < len; i += 1) {
        if (a[i]!.chain !== b[i]!.chain || a[i]!.arm !== b[i]!.arm) {
            break;
        }
        shared.push({ chain: a[i]!.chain, arm: a[i]!.arm });
    }
    return shared;
}

function snapshotArms(arms: readonly ConditionalArm[]): ConditionalArm[] {
    return arms.map((a) => ({ chain: a.chain, arm: a.arm }));
}

const exitTargetsCache: { prefix: string; targets: ExitTarget[] }[] = [];

/**
 * Legal VBA `Exit` targets enclosing `statementStart`, ordered innermost-first
 * (`Do`/`For` loops before the enclosing `Sub`/`Function`/`Property`). Returns `[]`
 * when outside any open procedure or loop so top-level scratch lines keep all 5 forms (#651).
 */
function enclosingExitTargets(source: string, statementStart: number): readonly ExitTarget[] {
    const prefix = source.slice(0, statementStart);
    const cachedIdx = exitTargetsCache.findIndex((entry) => entry.prefix === prefix);
    if (cachedIdx >= 0) {
        const [entry] = exitTargetsCache.splice(cachedIdx, 1);
        entry!.prefix = prefix;
        exitTargetsCache.unshift(entry!);
        return entry!.targets;
    }

    const logical = logicalLinesFromStripped(lexerStrippedLines(prefix));
    const stack: ExitFrame[] = [];
    const closedLoops: {
        target: 'For' | 'Do';
        openerBranch: readonly ConditionalArm[];
        seenArms: ConditionalArm[][];
    }[] = [];
    const activeArms: ConditionalArm[] = [];
    let nextChain = 0;

    const closeLoop = (kind: 'For' | 'Do'): void => {
        const branch = snapshotArms(activeArms);
        if (branch.length > 0) {
            for (let c = 0; c < closedLoops.length; c += 1) {
                const entry = closedLoops[c]!;
                if (
                    entry.target === kind &&
                    !armsDiverge(entry.openerBranch, branch) &&
                    entry.seenArms.every((prev) => armsDiverge(prev, branch))
                ) {
                    entry.seenArms.push(branch);
                    return;
                }
            }
        }

        for (let k = stack.length - 1; k >= 0; k -= 1) {
            const frame = stack[k]!;
            if (frame.target === kind) {
                stack.length = k;
                if (branch.length > 0 && !armsDiverge(frame.branch, branch)) {
                    closedLoops.push({
                        target: kind,
                        openerBranch: frame.branch,
                        seenArms: [branch],
                    });
                }
                return;
            }
            if (isProcedureExitTarget(frame.target)) {
                return;
            }
        }
    };

    const pushLoop = (kind: 'For' | 'Do'): void => {
        const branch = snapshotArms(activeArms);
        const top = stack[stack.length - 1];
        if (top && top.target === kind && armsDiverge(top.branch, branch)) {
            // Alternative `#If` / `#Else` arm opening the same loop: keep one logical loop frame
            // so a single `Next` / `Loop` after `#End If` closes it cleanly.
            stack[stack.length - 1] = {
                target: kind,
                branch: commonBranchPrefix(top.branch, branch),
            };
            return;
        }
        stack.push({ target: kind, branch });
    };

    for (const ll of logical) {
        const seg = ll.text
            .trim()
            .replace(/^\d+\s+/, '')
            .trim();
        if (!seg) {
            continue;
        }
        if (seg.startsWith('#')) {
            if (/^#\s*If(?![\p{L}\p{M}\p{N}_])/iu.test(seg)) {
                activeArms.push({ chain: nextChain++, arm: 0 });
            } else if (/^#\s*(?:ElseIf|Else)(?![\p{L}\p{M}\p{N}_])/iu.test(seg)) {
                const current = activeArms[activeArms.length - 1];
                if (current) {
                    current.arm += 1;
                }
            } else if (/^#\s*End\s*If(?![\p{L}\p{M}\p{N}_])/iu.test(seg)) {
                const popped = activeArms.pop();
                if (popped) {
                    for (let c = closedLoops.length - 1; c >= 0; c -= 1) {
                        const touchesPopped = closedLoops[c]!.seenArms.some((armList) =>
                            armList.some((a) => a.chain === popped.chain),
                        );
                        const stillNested =
                            activeArms.length > 0 &&
                            closedLoops[c]!.seenArms.some((armList) =>
                                armList.some((a) =>
                                    activeArms.some((live) => live.chain === a.chain),
                                ),
                            );
                        if (touchesPopped && !stillNested) {
                            closedLoops.splice(c, 1);
                        }
                    }
                }
            }
            continue;
        }
        if (EXIT_TYPE_FIELD_RE.test(seg)) {
            continue;
        }
        if (/^Next(?![\p{L}\p{M}\p{N}_])/iu.test(seg)) {
            const rest = seg.replace(/^Next(?![\p{L}\p{M}\p{N}_])/iu, '').trim();
            const count = rest === '' ? 1 : rest.split(',').length;
            for (let n = 0; n < count; n += 1) {
                closeLoop('For');
            }
            continue;
        }
        const closer = matchCloser(seg);
        if (closer === 'Sub' || closer === 'Function' || closer === 'Property') {
            closedLoops.length = 0;
            for (let k = stack.length - 1; k >= 0; k -= 1) {
                if (stack[k]!.target === closer) {
                    stack.length = k;
                    break;
                }
            }
            continue;
        }
        if (closer === 'Do' && /^Loop(?![\p{L}\p{M}\p{N}_])/iu.test(seg)) {
            closeLoop('Do');
            continue;
        }
        const opener = matchOpener(seg);
        if (opener) {
            if (opener.kind === 'Sub' || opener.kind === 'Function' || opener.kind === 'Property') {
                stack.length = 0;
                closedLoops.length = 0;
                stack.push({ target: opener.kind, branch: snapshotArms(activeArms) });
            } else if (
                (opener.kind === 'For' && /^For(?![\p{L}\p{M}\p{N}_])/iu.test(seg)) ||
                (opener.kind === 'Do' && /^Do(?![\p{L}\p{M}\p{N}_])/iu.test(seg))
            ) {
                pushLoop(opener.kind);
            }
            continue;
        }
        const tailLoop = singleLineIfLoopOpener(seg);
        if (tailLoop) {
            pushLoop(tailLoop);
        }
    }

    const targets: ExitTarget[] = [];
    for (let i = stack.length - 1; i >= 0; i -= 1) {
        const target = stack[i]!.target;
        if (!targets.includes(target)) {
            targets.push(target);
        }
    }

    exitTargetsCache.unshift({ prefix, targets });
    if (exitTargetsCache.length > 4) {
        exitTargetsCache.pop();
    }
    return targets;
}

function filterExitKeywordCompletions(
    keywords: KeywordCompletionResult,
    source: string,
    statementStart: number,
): KeywordCompletionResult {
    if (keywords.items.length === 0) {
        return keywords;
    }

    const isExclusiveExit =
        keywords.exclusive && keywords.items.every((item) => EXIT_STATEMENT_RE.test(item.detail));
    const hasExitStatement =
        !keywords.exclusive && keywords.items.some((item) => EXIT_STATEMENT_RE.test(item.label));
    if (!isExclusiveExit && !hasExitStatement) {
        return keywords;
    }

    const targets = enclosingExitTargets(source, statementStart);
    if (targets.length === 0) {
        return keywords;
    }

    if (isExclusiveExit) {
        const items = keywords.items
            .filter((item) => targets.includes(item.label as ExitTarget))
            .sort(
                (a, b) =>
                    targets.indexOf(a.label as ExitTarget) - targets.indexOf(b.label as ExitTarget),
            )
            .map((item, idx) => ({
                ...item,
                sortText: `${idx.toString().padStart(3, '0')}:${item.label}`,
            }));
        return { items, exclusive: true };
    }

    const allowedExitStatements = keywords.items
        .filter((item) => {
            const match = EXIT_STATEMENT_RE.exec(item.label);
            return Boolean(match && targets.includes(match[1] as ExitTarget));
        })
        .sort((a, b) => {
            const targetA = EXIT_STATEMENT_RE.exec(a.label)![1] as ExitTarget;
            const targetB = EXIT_STATEMENT_RE.exec(b.label)![1] as ExitTarget;
            return targets.indexOf(targetA) - targets.indexOf(targetB);
        });

    const merged: KeywordCompletion[] = [];
    let splicedExitGroup = false;
    for (const item of keywords.items) {
        if (EXIT_STATEMENT_RE.test(item.label)) {
            if (!splicedExitGroup) {
                merged.push(...allowedExitStatements);
                splicedExitGroup = true;
            }
            continue;
        }
        merged.push(item);
    }

    const items = merged.map((item, idx) =>
        item.sortText === '000:close'
            ? item
            : { ...item, sortText: `${idx.toString().padStart(3, '0')}:${item.label}` },
    );
    return { items, exclusive: false };
}
