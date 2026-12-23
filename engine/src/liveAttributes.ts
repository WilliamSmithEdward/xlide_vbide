import type { VbaModuleAnalysisDiagnostic } from '../../../xlide_vscode/src/vbaModuleAnalysis';
import type { AnalysisRulePayload, CodeActionPayload, TextEditPayload } from './protocol';

export const LIVE_ATTRIBUTE_CODE = 'vbe-attribute-line';

export const LIVE_ATTRIBUTE_RULE: AnalysisRulePayload = {
    code: LIVE_ATTRIBUTE_CODE,
    title: 'Exported Attribute line in live code pane',
    category: 'Syntax',
    defaultSeverity: 'error',
    allowed: [],
    suppressionScopes: [],
};

// Matches exported VBA file-header and member attribute lines such as:
//   Attribute VB_Name = "Module1"
//   Attribute VB_PredeclaredId = True
//   Attribute Item.VB_UserMemId = 0
//   Attribute MySub.VB_ProcData.VB_Invoke_Func = " \n14"
const LIVE_ATTRIBUTE_LINE_RE =
    /^[ \t]*Attribute[ \t]+(?:[\p{L}_][\p{L}\p{N}_]*\.)?VB_[A-Za-z_]+(?:\.VB_[A-Za-z_]+)?[ \t]*=/iu;

/**
 * Flags exported VBA `Attribute VB_* = ...` lines pasted into a live code module (#489).
 *
 * The upstream analyzer accepts `Attribute` lines because exported `.bas`/`.cls`/`.frm` files on
 * disk carry them, but VBE's live `CodeModule` rejects them as compile errors. Detecting them on
 * the raw live editor text surfaces an immediate red squiggle and Problems entry with a quick fix.
 */
export function liveAttributeDiagnostics(source: string): VbaModuleAnalysisDiagnostic[] {
    if (!source || !/attribute/i.test(source)) {
        return [];
    }

    const findings: VbaModuleAnalysisDiagnostic[] = [];
    let offset = 0;

    while (offset <= source.length) {
        const nl = source.indexOf('\n', offset);
        const lineEnd = nl === -1 ? source.length : nl;
        const rawLine = source.slice(offset, lineEnd);
        const contentLine = rawLine.endsWith('\r') ? rawLine.slice(0, -1) : rawLine;

        if (LIVE_ATTRIBUTE_LINE_RE.test(contentLine)) {
            const leadingSpaces = contentLine.length - contentLine.trimStart().length;
            const trimmedLength = contentLine.trim().length;
            const start = offset + leadingSpaces;
            const end = start + Math.max(1, trimmedLength);

            findings.push({
                code: LIVE_ATTRIBUTE_CODE,
                severity: 'error',
                message:
                    "VBE code panes cannot compile exported 'Attribute' lines. Remove this line (for supported class or member attributes, use '@PredeclaredId, '@DefaultMember, or '@Enumerator comments instead).",
                span: { start, end },
            });
        }

        if (nl === -1) {
            break;
        }
        offset = nl + 1;
    }

    return findings;
}

function lineRemovalEdit(source: string, spanStart: number): TextEditPayload {
    const lineStart = source.lastIndexOf('\n', Math.max(0, spanStart - 1)) + 1;
    const nl = source.indexOf('\n', spanStart);
    const lineEnd = nl === -1 ? source.length : nl + 1;
    return { start: lineStart, end: lineEnd, text: '' };
}

function overlaps(a: { start: number; end: number }, b: { start: number; end: number }): boolean {
    if (b.start === b.end) {
        return b.start >= a.start && b.start <= a.end;
    }
    return a.start < b.end && b.start < a.end;
}

/**
 * Quick fixes for `vbe-attribute-line` diagnostics: remove the current `Attribute` line, or
 * remove all `Attribute` lines in the module when multiple were pasted together (#489).
 */
export function liveAttributeCodeActions(
    source: string,
    diagnostics: readonly VbaModuleAnalysisDiagnostic[],
    span: { start: number; end: number },
): CodeActionPayload[] {
    const allAttrDiags = diagnostics.filter((d) => d.code === LIVE_ATTRIBUTE_CODE);
    if (allAttrDiags.length === 0) {
        return [];
    }

    const overlapping = allAttrDiags.filter((d) => overlaps(d.span, span));
    if (overlapping.length === 0) {
        return [];
    }

    const actions: CodeActionPayload[] = [];
    const primary = overlapping[0]!;
    actions.push({
        title: 'Remove Attribute line',
        isPreferred: true,
        code: LIVE_ATTRIBUTE_CODE,
        span: { start: primary.span.start, end: primary.span.end },
        edits: [lineRemovalEdit(source, primary.span.start)],
    });

    if (allAttrDiags.length > 1) {
        actions.push({
            title: `Remove all ${allAttrDiags.length} Attribute lines in module`,
            isPreferred: false,
            code: LIVE_ATTRIBUTE_CODE,
            span: { start: primary.span.start, end: primary.span.end },
            edits: allAttrDiags.map((d) => lineRemovalEdit(source, d.span.start)),
        });
    }

    return actions;
}
