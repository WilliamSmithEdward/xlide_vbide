// Power Query M static analysis, imported directly from xlide_vscode so the engine sidecar
// and the VS Code extension share a single upstream M analyzer implementation.

import {
    analyzeMFormula,
    analyzePowerQueryGraph,
    formatMFormula,
    inferKnownColumns,
} from '../../../xlide_vscode/src/powerQuery/mLanguage';
import {
    M_STDLIB_BY_NAME,
    M_STDLIB_BY_NAMESPACE,
} from '../../../xlide_vscode/src/powerQuery/mStdLib';
import type {
    PowerQueryAnalyzeParams,
    PowerQueryAnalyzeResult,
    PowerQueryDiagnosticRow,
    PowerQueryFormatParams,
    PowerQueryFormatResult,
} from './protocol';

function lineStartsOf(text: string): number[] {
    const starts = [0];
    for (let i = 0; i < text.length; i++) {
        const ch = text[i];
        if (ch === '\n') {
            starts.push(i + 1);
        } else if (ch === '\r') {
            if (text[i + 1] === '\n') {
                starts.push(i + 2);
                i++;
            } else {
                starts.push(i + 1);
            }
        }
    }
    return starts;
}

function positionAt(
    starts: readonly number[],
    textLength: number,
    offset: number,
): { line: number; column: number } {
    const clamped = Math.max(0, Math.min(offset, textLength));
    let low = 0;
    let high = starts.length - 1;
    while (low < high) {
        const mid = Math.ceil((low + high) / 2);
        if ((starts[mid] as number) <= clamped) {
            low = mid;
        } else {
            high = mid - 1;
        }
    }
    return { line: low + 1, column: clamped - (starts[low] as number) + 1 };
}

function levenshtein(a: string, b: string): number {
    const m = a.length;
    const n = b.length;
    const dp: number[] = Array.from({ length: n + 1 }, (_, j) => j);
    for (let i = 1; i <= m; i++) {
        let prev = dp[0]!;
        dp[0] = i;
        for (let j = 1; j <= n; j++) {
            const tmp = dp[j]!;
            const cost = a[i - 1]!.toLowerCase() === b[j - 1]!.toLowerCase() ? 0 : 1;
            dp[j] = Math.min(dp[j]! + 1, dp[j - 1]! + 1, prev + cost);
            prev = tmp;
        }
    }
    return dp[n]!;
}

/**
 * Deterministically computes the canonical stdlib member suggestion (`"Namespace.Member"`) for an
 * unknown stdlib member slice, matching upstream `closestMember` scoring regardless of UI locale.
 */
function suggestionForUnknownMember(slice: string): string | undefined {
    const dot = slice.indexOf('.');
    if (dot <= 0 || dot >= slice.length - 1) {
        return undefined;
    }
    const nsMatch = /^[A-Za-z_][A-Za-z0-9_]*/.exec(slice.slice(0, dot).trim());
    const memberMatch = /[A-Za-z_][A-Za-z0-9_]*$/.exec(slice.slice(dot + 1).trim());
    if (!nsMatch || !memberMatch) {
        return undefined;
    }
    const ns = nsMatch[0];
    const member = memberMatch[0];
    if (M_STDLIB_BY_NAME.has(`${ns}.${member}`)) {
        return undefined;
    }
    const entries = M_STDLIB_BY_NAMESPACE.get(ns);
    if (!entries) {
        return undefined;
    }
    let best: string | undefined;
    let bestDist = 4;
    for (const entry of entries) {
        const dist = levenshtein(member, entry.member);
        if (dist < bestDist) {
            bestDist = dist;
            best = entry.name;
        }
    }
    return best;
}

function analyzeFormulaRows(text: string): PowerQueryDiagnosticRow[] {
    if (text.length === 0) {
        return [];
    }
    const raw = analyzeMFormula(text);
    if (raw.length === 0) {
        return [];
    }
    const starts = lineStartsOf(text);
    return raw.map((d) => {
        const startPos = positionAt(starts, text.length, d.start);
        const endPos = positionAt(starts, text.length, d.end);
        const suggestion =
            d.code === 'pq-unknown-stdlib-member'
                ? suggestionForUnknownMember(text.slice(d.start, d.end))
                : undefined;
        return {
            code: d.code,
            severity: d.severity,
            message: d.message,
            start: d.start,
            end: d.end,
            startLine: startPos.line,
            startColumn: startPos.column,
            endLine: endPos.line,
            endColumn: endPos.column,
            ...(suggestion !== undefined ? { suggestion } : {}),
        };
    });
}

/** Runs upstream xlide_vscode M static analysis on one formula, a workbook batch, and/or dependency graph. */
export function analyzePowerQuery(params: PowerQueryAnalyzeParams): PowerQueryAnalyzeResult {
    const formula = typeof params.formula === 'string' ? params.formula : '';
    const diagnostics = analyzeFormulaRows(formula);

    let errorCount = 0;
    let warningCount = 0;
    let infoCount = 0;
    for (const d of diagnostics) {
        if (d.severity === 'error') {
            errorCount += 1;
        } else if (d.severity === 'warning') {
            warningCount += 1;
        } else {
            infoCount += 1;
        }
    }

    let byQuery: Record<string, PowerQueryDiagnosticRow[]> | undefined;
    if (Array.isArray(params.queries) && params.queries.length > 0) {
        byQuery = Object.create(null) as Record<string, PowerQueryDiagnosticRow[]>;
        for (const item of params.queries) {
            if (!item || typeof item.name !== 'string') continue;
            const text = typeof item.formula === 'string' ? item.formula : '';
            byQuery[item.name] = analyzeFormulaRows(text);
        }
    }

    const sanitizedGraph = Array.isArray(params.graph)
        ? params.graph
              .filter((g) => g && typeof g.name === 'string' && Array.isArray(g.dependencies))
              .map((g) => ({
                  name: g.name,
                  dependencies: g.dependencies.filter((d): d is string => typeof d === 'string'),
              }))
        : [];

    const cycles =
        sanitizedGraph.length > 0
            ? analyzePowerQueryGraph(sanitizedGraph).map((c) => ({
                  queryName: c.queryName,
                  cycle: [...c.cycle],
                  message: c.message,
              }))
            : [];

    const columns =
        params.includeColumns === true && formula.length > 0 ? inferKnownColumns(formula) : [];

    return {
        source: 'upstream',
        diagnostics,
        errorCount,
        warningCount,
        infoCount,
        ...(byQuery ? { byQuery } : {}),
        cycles,
        columns,
    };
}

/** Formats a Power Query M formula with upstream xlide_vscode's formatter. */
export function formatPowerQuery(params: PowerQueryFormatParams): PowerQueryFormatResult {
    const formula = typeof params.formula === 'string' ? params.formula : '';
    return {
        source: 'upstream',
        formatted: formatMFormula(formula),
    };
}
