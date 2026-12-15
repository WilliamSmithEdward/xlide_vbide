// Power Query M static analysis, imported directly from xlide_vscode so the engine sidecar
// and the VS Code extension share a single upstream M analyzer implementation.

import {
    analyzeMFormula,
    analyzePowerQueryGraph,
    formatMFormula,
    inferKnownColumns,
} from '../../../xlide_vscode/src/powerQuery/mLanguage';
import type {
    PowerQueryAnalyzeParams,
    PowerQueryAnalyzeResult,
    PowerQueryFormatParams,
    PowerQueryFormatResult,
} from './protocol';

/** Runs upstream xlide_vscode M static analysis on one formula, a workbook batch, and/or dependency graph. */
export function analyzePowerQuery(params: PowerQueryAnalyzeParams): PowerQueryAnalyzeResult {
    const formula = typeof params.formula === 'string' ? params.formula : '';
    const diagnostics = formula.length > 0
        ? analyzeMFormula(formula).map((d) => ({
            code: d.code,
            severity: d.severity,
            message: d.message,
            start: d.start,
            end: d.end,
        }))
        : [];

    let byQuery: Record<string, PowerQueryAnalyzeResult['diagnostics']> | undefined;
    if (Array.isArray(params.queries) && params.queries.length > 0) {
        byQuery = Object.create(null) as Record<string, PowerQueryAnalyzeResult['diagnostics']>;
        for (const item of params.queries) {
            if (!item || typeof item.name !== 'string') continue;
            const text = typeof item.formula === 'string' ? item.formula : '';
            byQuery[item.name] = text.length > 0
                ? analyzeMFormula(text).map((d) => ({
                    code: d.code,
                    severity: d.severity,
                    message: d.message,
                    start: d.start,
                    end: d.end,
                }))
                : [];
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

    const cycles = sanitizedGraph.length > 0
        ? analyzePowerQueryGraph(sanitizedGraph).map((c) => ({
            queryName: c.queryName,
            cycle: [...c.cycle],
            message: c.message,
        }))
        : [];

    const columns = formula.length > 0 ? inferKnownColumns(formula) : [];

    return {
        source: 'upstream',
        diagnostics,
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
