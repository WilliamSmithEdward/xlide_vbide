import {
    getExcelObjectModel,
    type HostObjectModel,
    type MemberCompletionContext,
    type ModuleNode,
} from '../../../xlide_vscode/src/analyzer';
import { resolveHostEnum } from '../../../xlide_vscode/src/analyzer/host/hostModel';

export interface OffsetEdit {
    start: number;
    end: number;
    text: string;
}

/**
 * Applies non-overlapping offset edits in a single O(N + M log M) pass instead of rebuilding
 * the whole module string per edit.
 */
export function applyOffsetEdits(source: string, edits: readonly OffsetEdit[]): string {
    if (edits.length === 0) {
        return source;
    }

    const ordered = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
    const parts: string[] = [];
    let cursor = 0;

    for (const edit of ordered) {
        if (edit.start < cursor) {
            continue;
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

        if (atStatementStart
            && (ch === 'R' || ch === 'r')
            && (text[i + 1] === 'E' || text[i + 1] === 'e')
            && (text[i + 2] === 'M' || text[i + 2] === 'm')) {
            const after = text[i + 3];
            if (after === undefined || after === ' ' || after === '\t' || after === '\r' || after === '\n') {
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
    'boolean', 'byte', 'currency', 'date', 'double', 'integer', 'long', 'longlong', 'longptr',
    'single', 'string', 'variant',
]);

const VBA_RUNTIME_VALUE_ENUMS = new Set([
    'colorconstants', 'formshowconstants', 'keycodeconstants', 'systemcolorconstants',
    'vbappwinstyle', 'vbcalendar', 'vbcalltype', 'vbcomparemethod', 'vbdatetimeformat',
    'vbdayofweek', 'vbfileattribute', 'vbfirstweekofyear', 'vbimestatus', 'vbmsgboxresult',
    'vbmsgboxstyle', 'vbqueryclose', 'vbstrconv', 'vbtristate', 'vbvartype',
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
        if (nl > 0 && source[nl - 1] === '_' && (nl === 1 || source[nl - 2] === ' ' || source[nl - 2] === '\t')) {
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
            if ((member.kind === 'Enum' || member.kind === 'Type')
                && member.name.toLowerCase() === bare) {
                return true;
            }
        }
    }

    if (projectClassMembers) {
        for (const candidate of projectClassMembers) {
            if ((candidate.kind === 'enum' || candidate.kind === 'userType')
                && candidate.name.toLowerCase() === bare
                && matchesProjectQualifier(qualifier, candidate.moduleName, projectName)) {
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
            if (candidate.kind === 'userType'
                && candidate.name.toLowerCase() === bare
                && matchesProjectQualifier(qualifier, candidate.moduleName, projectName)) {
                return true;
            }
        }
    }

    return false;
}
