// Serves the typing-time edits: Smart Enter block completion, canonical casing, and loop
// iterator sync, by reusing the editor extension's own smart-editing helpers.
//
// These are the behaviours a developer feels between keystrokes, and the extension is the
// specification for them, down to the small details: Enter after `Sub Test` leaves `Sub Test()`
// with `End Sub` below, `msgbox` becomes `MsgBox` when the line goes idle, renaming a `For`
// iterator renames its `Next`. Reusing the helpers keeps one behaviour shared between the two
// products instead of two that drift.
//
// The surface applies what comes back as ordinary editor edits, so everything here flows through
// the same write-back path a keystroke does.

import {
    resolveCanonicalCaseEdit,
    resolveCanonicalCaseEdits,
    tokenizeCached,
    type CanonicalCaseContext,
} from '../../../xlide_vscode/src/analyzer';
import { lexerStrippedLine } from '../../../xlide_vscode/src/analyzer/lexer/strippedLines';
import {
    commentContinuationForLine,
    detectSmartBlockOpener,
    procedureHeaderParensEdit,
    resolveLoopIteratorSyncEdit,
    smartBlockInsertion,
    withMemberContinuationText,
    type VbaSmartBlockOpener,
} from '../../../xlide_vscode/src/vbaSmartEnter';
import { applyImplicitMemberCanonicalCase } from './implicitMemberCompletion';
import { assembleContext } from './moduleContext';
import type {
    CanonicalCaseParams,
    LoopSyncParams,
    ModulePayload,
    SmartEnterParams,
    SmartEnterResult,
    TextEditPayload,
} from './protocol';

/*
 * The defaults, used only when a caller sends no settings.
 *
 * These were constants, and the comment above them said the surface had no settings page yet.
 * It did: the dialog offered all three, the page persisted them, the shim stored them, the api
 * reported them, and none of them reached here. The settings ride the request now.
 */
const DEFAULT_BLOCK_LAYOUT = 'comfy' as const;
const DEFAULT_CONTINUE_COMMENT = true;
const DEFAULT_MIRROR_COMMENT_SPACING = true;

/**
 * One indent level when the caller does not say.
 *
 * A tab, which is what the analyzer has always defaulted to and what this product's own indent
 * setting ships as. The caller SHOULD say: the surface knows whether the developer chose tabs or
 * spaces, and this file cannot.
 */
const DEFAULT_INDENT_UNIT = '	';

const PROCEDURE_MODIFIERS =
    '(?:(?:Public|Private|Friend|Global)\\s+(?:Static\\s+)?|Static\\s+(?:(?:Public|Private|Friend|Global)\\s+)?)?';
const PROCEDURE_OPENER_RE = new RegExp(`^${PROCEDURE_MODIFIERS}(?:Sub|Function|Property)\\b`, 'i');

interface PhysicalLine {
    text: string;
    start: number;
    end: number;
}

/**
 * What Enter should leave behind, given the text as it stands just after the newline went in.
 * The offset names where the newline was inserted, which is the end of the line Enter was
 * pressed on; the caret in the result is an offset into the text as it stands after the edits.
 */
export function smartEnterFor(params: SmartEnterParams & { source: string }): SmartEnterResult {
    const source = params.source;
    const around = linesAroundOffset(source, params.offset);
    if (!around) {
        return { edits: [], caret: null };
    }

    const { opener, body } = around;
    if (!body || !/^[ \t]*$/.test(body.text)) {
        // Enter mid-line pushed text down, or Enter on the last line: nothing is owed. The
        // header parens are deliberately not applied alone; the extension leaves the line too.
        return { edits: [], caret: null };
    }

    const headerEdit = procedureHeaderParensEdit(opener.text);
    const normalized = headerEdit
        ? `${opener.text.slice(0, headerEdit.startCol)}${headerEdit.newText}${opener.text.slice(headerEdit.endCol)}`
        : opener.text;

    const blockOpener = detectSmartBlockOpener(lexerStrippedLine(normalized));
    if (!blockOpener) {
        // Not a block: a whole-line comment continues its apostrophes, and a `.member` line
        // inside an open With seeds the next dot. Checked in the extension's order.
        const continueComment = params.continueCommentOnNewline ?? DEFAULT_CONTINUE_COMMENT;
        const mirrorSpacing = params.mirrorCommentSpacing ?? DEFAULT_MIRROR_COMMENT_SPACING;
        const continuation = continueComment
            ? commentContinuationForLine(opener.text, mirrorSpacing)
            : undefined;
        const lineText =
            continuation ??
            (/^[ \t]*\./.test(opener.text)
                ? withMemberContinuationText(source, lineIndexBefore(source, opener.start))
                : undefined);
        if (lineText === undefined || lineText.length === 0) {
            return { edits: [], caret: null };
        }

        return {
            edits: [{ start: body.start, end: body.end, text: lineText }],
            caret: body.start + lineText.length,
        };
    }

    const eol =
        source[opener.end] === '\r' && source[opener.end + 1] === '\n'
            ? '\r\n'
            : source.includes('\r\n')
              ? '\r\n'
              : '\n';
    const closedAhead = isSmartBlockClosedAheadFrom(source, body.start, blockOpener);

    const insertion = smartBlockInsertion(normalized, body.text, blockOpener, {
        eol,
        insertCloser: !closedAhead,
        indentUnit: params.indentUnit ?? DEFAULT_INDENT_UNIT,
        layout: params.blockLayout ?? DEFAULT_BLOCK_LAYOUT,
    });

    const edits: TextEditPayload[] = [];
    let headerShift = 0;
    if (headerEdit) {
        edits.push({
            start: opener.start + headerEdit.startCol,
            end: opener.start + headerEdit.endCol,
            text: headerEdit.newText,
        });
        headerShift = headerEdit.newText.length - (headerEdit.endCol - headerEdit.startCol);
    }

    edits.push({ start: body.start, end: body.end, text: insertion.replacementText });

    // The caret lands at the end of the editable body line: past the spacer line the comfy
    // layout opens with, at the start when the closer was already there.
    const bodyPrefix = insertion.bodyLineOffset > 0 ? eol.length * insertion.bodyLineOffset : 0;
    return {
        edits,
        caret: body.start + headerShift + bodyPrefix + insertion.bodyText.length,
    };
}

/**
 * The case corrections for a span of a module: keywords to their canonical spelling,
 * identifiers to the casing of their declarations, with the same project facts completion uses.
 * The single form corrects only the identifier ending at the span's end, which is what a caret
 * leaves behind when it moves within a line.
 */
export function canonicalCaseFor(
    seeded: readonly ModulePayload[],
    params: CanonicalCaseParams & { source: string },
): TextEditPayload[] {
    const ctx = assembleContext(seeded, params);
    const caseContext: CanonicalCaseContext = {
        member: {
            codeNames: ctx.codeNames,
            meType: ctx.meType,
            meProjectType: ctx.meProjectType,
            implicitMembers: ctx.implicitMembers,
            projectClassMembers: ctx.projectClassMembers,
            projectSymbols: ctx.projectSymbols,
            model: ctx.hostModel,
            ...(ctx.referencedProjectSurfaces?.length
                ? {
                      referencedProjectSurfaces: ctx.referencedProjectSurfaces,
                      referencedLookupOrder: ctx.referencedLookupOrder,
                  }
                : {}),
        },
        identifier: {
            codeNames: ctx.codeNameList,
            codeNameTypes: ctx.codeNames,
            moduleName: ctx.current.name,
            moduleKind: ctx.moduleKind,
            projectMemberSurfaces: ctx.projectClassMembers,
            projectProcedures: ctx.projectProcedures,
            projectSymbols: ctx.projectSymbols,
            model: ctx.hostModel,
        },
        type: {
            projectTypes: ctx.projectTypes,
            model: ctx.hostModel,
        },
    };

    const edits: TextEditPayload[] = [];
    if (params.single) {
        const edit = resolveCanonicalCaseEdit(params.source, params.end, caseContext);
        if (edit) {
            edits.push(edit);
        }
    } else {
        edits.push(
            ...resolveCanonicalCaseEdits(
                params.source,
                { start: params.start, end: params.end },
                caseContext,
            ),
        );
    }

    const withControls = applyImplicitMemberCanonicalCase(
        params.source,
        { start: params.start, end: params.end },
        Boolean(params.single),
        ctx,
        edits,
    );

    // Leaving a bare `Sub Test` line also completes its parentheses, the way the editor's own
    // rewrite would. Only meaningful when the span is the whole line, which is how it is asked.
    if (params.completeHeader) {
        const line = params.source.slice(params.start, params.end);
        const headerEdit = procedureHeaderParensEdit(line);
        if (headerEdit) {
            withControls.push({
                start: params.start + headerEdit.startCol,
                end: params.start + headerEdit.endCol,
                text: headerEdit.newText,
            });
        }
    }

    return withControls;
}

/**
 * The paired rename when an edit touches a simple `For`/`For Each` iterator or its `Next` name:
 * the other side of the pair, respelled to match. At most one edit.
 */
export function loopSyncFor(params: LoopSyncParams & { source: string }): TextEditPayload[] {
    const edit = resolveLoopIteratorSyncEdit(params.source, params.offset);
    return edit ? [{ start: edit.span.start, end: edit.span.end, text: edit.newText }] : [];
}

/** Extracts only the line containing `offset` and the line after it in O(line length). */
function linesAroundOffset(
    source: string,
    offset: number,
): { opener: PhysicalLine; body: PhysicalLine | undefined } | undefined {
    const clamped = Math.max(0, Math.min(offset, source.length));
    // If `clamped` sits directly on `\n` of a `\r\n` pair, step back to the preceding line end so
    // `lastIndexOf('\n')` finds the same line that `physicalLines` + `lineIndexAt` did.
    const probe =
        clamped > 0 && source[clamped - 1] === '\r' && source[clamped] === '\n'
            ? clamped - 1
            : clamped;

    const prevNl = probe > 0 ? source.lastIndexOf('\n', probe - 1) : -1;
    const openerStart = prevNl + 1;
    const nextNl = source.indexOf('\n', openerStart);
    const openerEnd =
        nextNl < 0
            ? source.length
            : nextNl > openerStart && source[nextNl - 1] === '\r'
              ? nextNl - 1
              : nextNl;
    const opener: PhysicalLine = {
        text: source.slice(openerStart, openerEnd),
        start: openerStart,
        end: openerEnd,
    };

    if (nextNl < 0) {
        return { opener, body: undefined };
    }

    const bodyStart = nextNl + 1;
    const bodyNl = source.indexOf('\n', bodyStart);
    const bodyEnd =
        bodyNl < 0
            ? source.length
            : bodyNl > bodyStart && source[bodyNl - 1] === '\r'
              ? bodyNl - 1
              : bodyNl;
    const body: PhysicalLine = {
        text: source.slice(bodyStart, bodyEnd),
        start: bodyStart,
        end: bodyEnd,
    };

    return { opener, body };
}

/** Counts newline characters strictly before `offset`, giving its 0-based line index. */
function lineIndexBefore(source: string, offset: number): number {
    let line = 0;
    for (let at = source.indexOf('\n'); at >= 0 && at < offset; at = source.indexOf('\n', at + 1)) {
        line += 1;
    }
    return line;
}

function smartCloserRegex(endKeyword: string): RegExp {
    if (/^Next\b/i.test(endKeyword)) {
        return /^Next\b/i;
    }
    if (/^End\s+If$/i.test(endKeyword)) {
        return /^End\s*If\b/i;
    }
    const escaped = endKeyword.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s+');
    return new RegExp(`^${escaped}(?:\\b|$)`, 'i');
}

function smartCloserKey(endKeyword: string): string {
    return /^Next\b/i.test(endKeyword) ? 'next' : endKeyword.toLowerCase();
}

function nextCloseCount(trimmedLine: string): number {
    const rest = trimmedLine.replace(/^Next\b/i, '').trim();
    if (!rest) {
        return 1;
    }
    let count = 1;
    let parens = 0;
    for (let i = 0; i < rest.length; i += 1) {
        const ch = rest[i];
        if (ch === '(') parens += 1;
        else if (ch === ')' && parens > 0) parens -= 1;
        else if (ch === ',' && parens === 0) count += 1;
    }
    return count;
}

/**
 * Strips physical lines lazily forward from `startOffset` until a compatible closer at nesting
 * depth 0, the next procedure header, or EOF is reached, avoiding a full-module lex on every
 * Enter keystroke while staying accurate when an outer block wraps an already-closed inner block.
 */
function isSmartBlockClosedAheadFrom(
    source: string,
    startOffset: number,
    blockOpener: VbaSmartBlockOpener,
): boolean {
    const endRe = smartCloserRegex(blockOpener.endKeyword);
    const openerKey = smartCloserKey(blockOpener.endKeyword);
    const isForLoop = openerKey === 'next';
    let pos = startOffset;
    let inContinuedComment = false;
    let depth = 0;

    while (pos < source.length) {
        const nextNl = source.indexOf('\n', pos);
        const lineEnd =
            nextNl < 0
                ? source.length
                : nextNl > pos && source[nextNl - 1] === '\r'
                  ? nextNl - 1
                  : nextNl;
        const rawLine = source.slice(pos, lineEnd);
        pos = nextNl < 0 ? source.length : nextNl + 1;

        if (inContinuedComment) {
            inContinuedComment = /[ \t]_[ \t]*$/.test(rawLine);
            continue;
        }

        if (/^[ \t]*$/.test(rawLine)) {
            continue;
        }

        const stripped = lexerStrippedLine(rawLine);
        if (/[ \t]_[ \t]*$/.test(rawLine)) {
            const tokens = tokenizeCached(rawLine);
            const last = tokens[tokens.length - 1];
            inContinuedComment = last?.kind === 'comment' && /[ \t]_[ \t]*$/.test(last.rawText);
        }

        const trimmed = stripped.trim();
        if (!trimmed) {
            continue;
        }

        if (endRe.test(trimmed)) {
            const closeCount = isForLoop ? nextCloseCount(trimmed) : 1;
            if (closeCount > depth) {
                return true;
            }
            depth -= closeCount;
            continue;
        }

        if (PROCEDURE_OPENER_RE.test(trimmed)) {
            return false;
        }

        const nested = detectSmartBlockOpener(trimmed);
        if (nested && smartCloserKey(nested.endKeyword) === openerKey) {
            depth += 1;
        }
    }

    return false;
}
