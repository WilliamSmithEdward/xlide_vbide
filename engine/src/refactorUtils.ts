import {
    getExcelObjectModel,
    type BodyNode,
    type HostObjectModel,
    type MemberCompletionContext,
    type ModuleNode,
} from '../../../xlide_vscode/src/analyzer';
import { resolveHostEnum } from '../../../xlide_vscode/src/analyzer/host/hostModel';
import { VBA_IDENTIFIER_PATTERN } from '../../../xlide_vscode/src/vbaSourceScan';

export interface OffsetEdit {
    start: number;
    end: number;
    text: string;
}

/**
 * A VBA identifier: a letter, then letters, combining marks, digits, and underscores (up to 255
 * characters). Leading underscores are intentionally excluded because VBA rejects them on bare names.
 */
export const IDENTIFIER = /^\p{L}[\p{L}\p{M}\p{N}_]{0,254}$/u;

/** VBA keywords a declaration or rename target must not take. */
export const RESERVED: ReadonlySet<string> = new Set([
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
    'end',
    'error',
    'exit',
    'false',
    'for',
    'function',
    'get',
    'goto',
    'if',
    'in',
    'is',
    'let',
    'loop',
    'me',
    'new',
    'next',
    'nothing',
    'null',
    'on',
    'option',
    'private',
    'property',
    'public',
    'redim',
    'resume',
    'return',
    'select',
    'set',
    'sub',
    'then',
    'to',
    'true',
    'until',
    'wend',
    'while',
    'with',
]);

/**
 * Applies non-overlapping offset edits in a single O(N + M log M) pass, skipping out-of-bounds or
 * overlapping edits rather than rebuilding the whole module string per edit.
 */
export function applyOffsetEdits(source: string, edits: readonly OffsetEdit[]): string {
    if (edits.length === 0) {
        return source;
    }

    const ordered = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
    const parts: string[] = [];
    let cursor = 0;

    for (const edit of ordered) {
        if (edit.start < cursor || edit.end < edit.start || edit.end > source.length) {
            continue;
        }
        parts.push(source.slice(cursor, edit.start), edit.text);
        cursor = edit.end;
    }

    parts.push(source.slice(cursor));
    return parts.join('');
}

/**
 * Applies non-overlapping offset edits in a single linear pass, returning `null` if any edit is
 * out of bounds or overlaps an earlier edit.
 */
export function applyOffsetEditsStrict(
    source: string,
    edits: readonly OffsetEdit[],
): string | null {
    if (edits.length === 0) {
        return source;
    }

    const ordered = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
    const parts: string[] = [];
    let cursor = 0;

    for (const edit of ordered) {
        if (edit.start < cursor || edit.end < edit.start || edit.end > source.length) {
            return null;
        }
        parts.push(source.slice(cursor, edit.start), edit.text);
        cursor = edit.end;
    }

    parts.push(source.slice(cursor));
    return parts.join('');
}

/**
 * Blanks string literals, apostrophe comments, and statement-start `Rem` comments while
 * preserving exact UTF-16 length and line breaks. Uses slice chunks to stay O(N).
 */
export function blankStringsAndComments(text: string): string {
    const parts: string[] = [];
    let copyFrom = 0;
    let inString = false;
    let inComment = false;
    let atStatementStart = true;

    const flushCopy = (until: number): void => {
        if (until > copyFrom) {
            parts.push(text.slice(copyFrom, until));
        }
    };

    for (let i = 0; i < text.length; i += 1) {
        const ch = text[i] as string;

        if (ch === '\n' || ch === '\r') {
            if (inString || inComment) {
                parts.push(' '.repeat(i - copyFrom));
                copyFrom = i;
            }
            inString = false;
            inComment = false;
            atStatementStart = true;
            continue;
        }

        if (inComment) {
            continue;
        }

        if (inString) {
            if (ch === '"') {
                if (text[i + 1] === '"') {
                    i += 1;
                } else {
                    parts.push(' '.repeat(i + 1 - copyFrom));
                    copyFrom = i + 1;
                    inString = false;
                }
            }
            continue;
        }

        if (ch === '"') {
            flushCopy(i);
            copyFrom = i;
            inString = true;
            atStatementStart = false;
            continue;
        }

        if (ch === "'") {
            flushCopy(i);
            copyFrom = i;
            inComment = true;
            atStatementStart = false;
            continue;
        }

        if (
            atStatementStart &&
            (ch === 'R' || ch === 'r') &&
            (text[i + 1] === 'E' || text[i + 1] === 'e') &&
            (text[i + 2] === 'M' || text[i + 2] === 'm')
        ) {
            const after = text[i + 3];
            if (
                after === undefined ||
                after === ' ' ||
                after === '\t' ||
                after === '\r' ||
                after === '\n'
            ) {
                flushCopy(i);
                copyFrom = i;
                inComment = true;
                atStatementStart = false;
                i += 2;
                continue;
            }
        }

        if (ch === ':') {
            if (text[i + 1] === '=') {
                atStatementStart = false;
                i += 1;
            } else {
                atStatementStart = true;
            }
        } else if (ch !== ' ' && ch !== '\t') {
            atStatementStart = false;
        }
    }

    if (inString || inComment) {
        parts.push(' '.repeat(text.length - copyFrom));
    } else {
        flushCopy(text.length);
    }

    return parts.join('');
}

/**
 * True when the single-line declaration spanning `[spanStart, spanEnd)` on line `line` shares its
 * physical line with another statement (for example `Dim x As Long: MsgBox "hi"`).
 */
export function hasSiblingStatementOnLine(
    source: string,
    starts: readonly number[],
    line: number,
    spanStart: number,
    spanEnd: number,
): boolean {
    const lineStart = starts[line - 1] as number;
    const lineEnd = line < starts.length ? (starts[line] as number) : source.length;
    const before = source.slice(lineStart, spanStart).trim();
    if (before.length > 0) {
        return true;
    }

    const afterRaw = source.slice(spanEnd, lineEnd).replace(/\r|\n/g, '');
    const afterCode = blankStringsAndComments(afterRaw).trim();
    return afterCode.length > 0;
}

const PRIMITIVE_VALUE_TYPES = new Set([
    'boolean',
    'byte',
    'currency',
    'date',
    'double',
    'integer',
    'long',
    'longlong',
    'longptr',
    'single',
    'string',
    'variant',
]);

const VBA_RUNTIME_VALUE_ENUMS = new Set([
    'colorconstants',
    'formshowconstants',
    'keycodeconstants',
    'systemcolorconstants',
    'vbappwinstyle',
    'vbcalendar',
    'vbcalltype',
    'vbcomparemethod',
    'vbdatetimeformat',
    'vbdayofweek',
    'vbfileattribute',
    'vbfirstweekofyear',
    'vbimestatus',
    'vbmsgboxresult',
    'vbmsgboxstyle',
    'vbqueryclose',
    'vbstrconv',
    'vbtristate',
    'vbvartype',
]);

/** Skips horizontal whitespace and VBA line continuations (`_` + newline) backwards. */
export function skipSpaceAndContinuationBackward(source: string, pos: number): number {
    let at = pos;
    for (;;) {
        while (at > 0 && (source[at - 1] === ' ' || source[at - 1] === '\t')) {
            at -= 1;
        }
        let nl = at;
        if (nl > 0 && source[nl - 1] === '\n') {
            nl -= 1;
            if (nl > 0 && source[nl - 1] === '\r') {
                nl -= 1;
            }
        } else if (nl > 0 && source[nl - 1] === '\r') {
            nl -= 1;
        } else {
            break;
        }
        while (nl > 0 && (source[nl - 1] === ' ' || source[nl - 1] === '\t')) {
            nl -= 1;
        }
        if (
            nl > 0 &&
            source[nl - 1] === '_' &&
            (nl === 1 || source[nl - 2] === ' ' || source[nl - 2] === '\t')
        ) {
            at = nl - 1;
            continue;
        }
        break;
    }
    return at;
}

/** True when `start` is immediately preceded by a member-access `.` or `!` (across spaces or line continuations). */
export function precededByMemberOp(source: string, start: number): boolean {
    const at = skipSpaceAndContinuationBackward(source, start);
    if (at <= 0) {
        return false;
    }
    const ch = source[at - 1];
    return ch === '.' || ch === '!';
}

export function matchesProjectQualifier(
    qualifier: string | undefined,
    declaringModuleName: string | undefined,
    projectName: string | undefined,
): boolean {
    if (qualifier === undefined) {
        return true;
    }
    const qualLower = qualifier.toLowerCase();
    const modLower = declaringModuleName?.toLowerCase();
    if (modLower !== undefined && qualLower === modLower) {
        return true;
    }
    const projLower = projectName?.toLowerCase();
    if (projLower !== undefined) {
        if (qualLower === projLower) {
            return true;
        }
        if (modLower !== undefined && qualLower === `${projLower}.${modLower}`) {
            return true;
        }
    }
    return false;
}

/**
 * True when `typeName` names a VBA value type (primitive, Variant, Enum, or user-defined Type)
 * that assigns with `Property Let` rather than `Property Set`.
 */
export function isValueTypeName(
    typeName: string,
    module?: ModuleNode,
    projectClassMembers?: MemberCompletionContext['projectClassMembers'],
    hostModel?: HostObjectModel,
    moduleName?: string,
    projectName?: string,
): boolean {
    const trimmed = typeName.trim();
    const lower = trimmed.toLowerCase();
    const dot = lower.lastIndexOf('.');
    const qualifier = dot >= 0 ? lower.slice(0, dot) : undefined;
    const bare = dot >= 0 ? lower.slice(dot + 1) : lower;

    if (qualifier === undefined && PRIMITIVE_VALUE_TYPES.has(bare)) {
        return true;
    }
    if ((qualifier === undefined || qualifier === 'vba') && VBA_RUNTIME_VALUE_ENUMS.has(bare)) {
        return true;
    }

    if (module && matchesProjectQualifier(qualifier, moduleName, projectName)) {
        for (const member of module.members) {
            if (
                (member.kind === 'Enum' || member.kind === 'Type') &&
                member.name.toLowerCase() === bare
            ) {
                return true;
            }
        }
    }

    if (projectClassMembers) {
        for (const candidate of projectClassMembers) {
            if (
                (candidate.kind === 'enum' || candidate.kind === 'userType') &&
                candidate.name.toLowerCase() === bare &&
                matchesProjectQualifier(qualifier, candidate.moduleName, projectName)
            ) {
                return true;
            }
        }
    }

    const model = hostModel ?? getExcelObjectModel();
    const hostEnum = resolveHostEnum(bare, model);
    if (hostEnum !== undefined) {
        if (qualifier === undefined) {
            return true;
        }
        const enumLib = (hostEnum.library ?? model.hostName ?? 'Excel').toLowerCase();
        if (qualifier === enumLib) {
            return true;
        }
    }

    return false;
}

/**
 * True when `typeName` names a VBA user-defined Type (UDT). VBA forbids passing UDTs ByVal, so
 * refactorings that synthesize parameters or Property Let accessors must pass them ByRef.
 */
export function isUserDefinedTypeName(
    typeName: string,
    module?: ModuleNode,
    projectClassMembers?: MemberCompletionContext['projectClassMembers'],
    moduleName?: string,
    projectName?: string,
): boolean {
    const trimmed = typeName.trim();
    const lower = trimmed.toLowerCase();
    const dot = lower.lastIndexOf('.');
    const qualifier = dot >= 0 ? lower.slice(0, dot) : undefined;
    const bare = dot >= 0 ? lower.slice(dot + 1) : lower;

    if (module && matchesProjectQualifier(qualifier, moduleName, projectName)) {
        for (const member of module.members) {
            if (member.kind === 'Type' && member.name.toLowerCase() === bare) {
                return true;
            }
        }
    }

    if (projectClassMembers) {
        for (const candidate of projectClassMembers) {
            if (
                candidate.kind === 'userType' &&
                candidate.name.toLowerCase() === bare &&
                matchesProjectQualifier(qualifier, candidate.moduleName, projectName)
            ) {
                return true;
            }
        }
    }

    return false;
}

/** `Long` from `&`, and so on; `Variant` when a declaration carries no type suffix. */
export function typeOfSuffix(suffix: string | undefined): string {
    switch (suffix) {
        case '%':
            return 'Integer';
        case '&':
            return 'Long';
        case '^':
            return 'LongLong';
        case '@':
            return 'Currency';
        case '!':
            return 'Single';
        case '#':
            return 'Double';
        case '$':
            return 'String';
        default:
            return 'Variant';
    }
}

/** Every node in a procedure body, blocks and their nested statements alike. */
export function flattenBody(body: readonly BodyNode[]): BodyNode[] {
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

/** Every identifier a stretch of code mentions outside strings and comments, lowercased. */
export function namesIn(text: string): Set<string> {
    const found = new Set<string>();
    for (const match of blankStringsAndComments(text).matchAll(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu)) {
        found.add(match[0].toLowerCase());
    }
    return found;
}

/** Every bare identifier in `text` (outside strings, comments, and `.` / `!` member accesses), lowercased. */
export function bareNamesInExpression(text: string): Set<string> {
    const names = new Set<string>();
    const code = blankStringsAndComments(text);
    for (const match of code.matchAll(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu)) {
        const at = match.index ?? 0;
        if (!precededByMemberOp(code, at)) {
            names.add(match[0].toLowerCase());
        }
    }
    return names;
}

const IDENTIFIER_SCAN = new RegExp(`(?<![\\p{L}\\p{M}\\p{N}_])${VBA_IDENTIFIER_PATTERN}`, 'gu');

/** The VBA identifier covering or immediately preceding `offset` on its line, or `null`. */
export function identifierAt(
    source: string,
    offset: number,
): { name: string; start: number; end: number } | null {
    if (offset < 0 || offset > source.length) {
        return null;
    }
    let lineStart = offset;
    while (lineStart > 0 && source[lineStart - 1] !== '\n' && source[lineStart - 1] !== '\r') {
        lineStart -= 1;
    }
    let lineEnd = offset;
    while (lineEnd < source.length && source[lineEnd] !== '\n' && source[lineEnd] !== '\r') {
        lineEnd += 1;
    }
    const line = source.slice(lineStart, lineEnd);
    const wanted = offset - lineStart;

    IDENTIFIER_SCAN.lastIndex = 0;
    for (
        let found = IDENTIFIER_SCAN.exec(line);
        found !== null;
        found = IDENTIFIER_SCAN.exec(line)
    ) {
        const start = found.index;
        const end = start + found[0].length;
        if (wanted >= start && wanted <= end) {
            return { name: found[0], start: lineStart + start, end: lineStart + end };
        }
        if (start > wanted) {
            break;
        }
    }

    return null;
}

/** Whether `lower` collides with a module-level procedure or non-procedure declaration in `module`. */
export function moduleNameCollisionKind(
    module: ModuleNode,
    lower: string,
): 'procedure' | 'declaration' | null {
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
                if (
                    member.name.toLowerCase() === lower ||
                    member.members.some((item) => item.name.toLowerCase() === lower)
                ) {
                    return 'declaration';
                }
                break;
            default:
                break;
        }
    }
    return null;
}

/** Named (`Fail:`) and numeric (`10:`, `100 stmt`) line labels in already-blanked VBA code, lowercased. */
export function labelsInCode(blankedCode: string): Set<string> {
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

export interface AssignedRhsResult {
    text?: string;
    /** Exact UTF-16 offset in `source` where `text` begins. */
    valueOffset?: number;
    lineStart: number;
    lineEnd: number;
    refused?: string;
}

/**
 * Extracts the trimmed RHS expression of a single-line `[Let|Set] <declared> = <rhs>` assignment,
 * stripping trailing `' ...` and `: Rem ...` comments outside string literals while refusing `:`
 * multi-statement lines and `_` line continuations.
 */
export function extractAssignedRhs(
    source: string,
    starts: readonly number[],
    assignmentLine: number,
    declared: string,
): AssignedRhsResult {
    const lineStart = starts[assignmentLine - 1] as number;
    const lineEnd =
        assignmentLine < starts.length ? (starts[assignmentLine] as number) : source.length;
    const line = source.slice(lineStart, lineEnd);

    const equals = line.indexOf('=');
    if (equals < 0) {
        return {
            lineStart,
            lineEnd,
            refused: `'${declared}' is not assigned with '=' on its own line, which is the only shape this can read.`,
        };
    }

    const before = line.slice(0, equals);
    const escaped = declared.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    if (!new RegExp(`^\\s*(?:(?:Let|Set)\\s+)?${escaped}\\s*$`, 'iu').test(before)) {
        return {
            lineStart,
            lineEnd,
            refused: `The line assigning '${declared}' does more than assign it, so what it stands for cannot be read from it.`,
        };
    }

    const rhsRaw = line.slice(equals + 1).replace(/\r|\n/g, '');
    let inString = false;
    let codeEnd = rhsRaw.length;
    for (let i = 0; i < rhsRaw.length; i += 1) {
        const ch = rhsRaw[i] as string;
        if (ch === '"') {
            if (inString && rhsRaw[i + 1] === '"') {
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
            codeEnd = i;
            break;
        }
        if (ch === ':') {
            if (rhsRaw[i + 1] === '=') {
                i += 1;
            } else if (/^[ \t]*rem(?:$|[ \t])/i.test(rhsRaw.slice(i + 1))) {
                codeEnd = i;
                break;
            } else {
                return {
                    lineStart,
                    lineEnd,
                    refused: `The line assigning '${declared}' contains another statement after ':', so it cannot be removed safely.`,
                };
            }
        }
    }

    const codeSlice = rhsRaw.slice(0, codeEnd);
    const text = codeSlice.trim();
    if (/(?:^|[ \t])_$/.test(codeSlice.trimEnd())) {
        return {
            lineStart,
            lineEnd,
            refused: `'${declared}' is assigned over more than one line. Put the value on one line first.`,
        };
    }
    if (text.length === 0) {
        return {
            lineStart,
            lineEnd,
            refused: `'${declared}' is assigned nothing this can read.`,
        };
    }

    const leadingWs = codeSlice.length - codeSlice.trimStart().length;
    const valueOffset = lineStart + equals + 1 + leadingWs;
    return { text, valueOffset, lineStart, lineEnd };
}
