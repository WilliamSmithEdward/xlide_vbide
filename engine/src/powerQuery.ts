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

/** Runs upstream xlide_vscode M static analysis on one formula and optional workbook dependency graph. */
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

    const cycles = Array.isArray(params.graph) && params.graph.length > 0
        ? analyzePowerQueryGraph(params.graph).map((c) => ({
            queryName: c.queryName,
            cycle: [...c.cycle],
            message: c.message,
        }))
        : [];

    const columns = formula.length > 0 ? inferKnownColumns(formula) : [];

    return {
        source: 'upstream',
        diagnostics,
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
