// Serves a module's outline: its procedures, declarations, visibility, and child symbols,
// in declaration order. The analyzer's symbol builder is the source of truth so Explorer,
// the Outline pane, and diagnostics all describe the same declarations.

import {
    buildModuleSymbols,
    parseModule,
    type ModuleSymbolKind,
    type SymbolVisibility,
    type VbaSymbol,
} from '../../../xlide_vscode/src/analyzer';
import { isAccessDesignType } from './accessDesigns';
import { seededModuleOf } from './moduleContext';
import { lineStarts, toLineColumn } from './navigation';
import type { ModulePayload, OutlineParams, OutlineProcedure, OutlineResult } from './protocol';

const SYMBOL_KIND_LABELS: Record<string, string> = {
    sub: 'Sub',
    function: 'Function',
    propertyGet: 'Property Get',
    propertyLet: 'Property Let',
    propertySet: 'Property Set',
    enum: 'Enum',
    type: 'Type',
    constant: 'Const',
    moduleVariable: 'Variable',
    event: 'Event',
    declare: 'Declare',
    parameter: 'Parameter',
    localVariable: 'Local',
    enumMember: 'EnumMember',
    typeField: 'Field',
};

const EXPLORER_KINDS = new Set([
    'Sub',
    'Function',
    'Property Get',
    'Property Let',
    'Property Set',
    'Enum',
    'Type',
    'Const',
]);

function effectiveVisibility(symbol: VbaSymbol): 'Public' | 'Private' | 'Friend' | undefined {
    if (symbol.containerName) {
        return undefined;
    }
    const norm = (
        vis: SymbolVisibility | undefined,
        fallback: 'Public' | 'Private',
    ): 'Public' | 'Private' | 'Friend' => {
        if (vis === 'Private' || vis === 'Dim') {
            return 'Private';
        }
        if (vis === 'Friend') {
            return 'Friend';
        }
        if (vis === 'Public' || vis === 'Global') {
            return 'Public';
        }
        return fallback;
    };
    switch (symbol.kind) {
        case 'sub':
        case 'function':
        case 'propertyGet':
        case 'propertyLet':
        case 'propertySet':
        case 'enum':
        case 'type':
        case 'event':
        case 'declare':
            return norm(symbol.visibility, 'Public');
        case 'constant':
        case 'moduleVariable':
            return norm(symbol.visibility, 'Private');
        default:
            return undefined;
    }
}

function formatTypeClause(
    asType: string | undefined,
    isArray: boolean | undefined,
): string | undefined {
    if (asType) {
        return isArray && !/\(\s*\)\s*$/.test(asType) ? `As ${asType}()` : `As ${asType}`;
    }
    return isArray ? '()' : undefined;
}

function formatDetail(symbol: VbaSymbol): string | undefined {
    if (symbol.kind === 'parameter') {
        const parts: string[] = [];
        if (symbol.optional) {
            parts.push('Optional');
        }
        if (symbol.paramArray) {
            parts.push('ParamArray');
        } else if (symbol.byVal) {
            parts.push('ByVal');
        } else {
            parts.push('ByRef');
        }
        const typeClause = formatTypeClause(symbol.asType, symbol.isArray);
        if (typeClause) {
            parts.push(typeClause);
        }
        const def = symbol.defaultRaw?.trim();
        if (def) {
            parts.push(`= ${def}`);
        }
        return parts.join(' ');
    }
    if (symbol.kind === 'enumMember') {
        const def = symbol.defaultRaw?.trim();
        return def ? `= ${def}` : undefined;
    }
    if (symbol.kind === 'constant') {
        const parts: string[] = [];
        const typeClause = formatTypeClause(symbol.asType, symbol.isArray);
        if (typeClause) {
            parts.push(typeClause);
        }
        const def = symbol.defaultRaw?.trim();
        if (def) {
            parts.push(`= ${def}`);
        }
        return parts.length > 0 ? parts.join(' ') : undefined;
    }
    if (symbol.kind === 'function' || symbol.kind === 'propertyGet' || symbol.kind === 'declare') {
        return formatTypeClause(symbol.asType, symbol.isArray);
    }
    if (
        symbol.kind === 'moduleVariable' ||
        symbol.kind === 'localVariable' ||
        symbol.kind === 'typeField'
    ) {
        return formatTypeClause(symbol.asType, symbol.isArray);
    }
    return undefined;
}

function toOutlineEntry(symbol: VbaSymbol, starts: number[]): OutlineProcedure | null {
    if (!symbol.name) {
        return null;
    }
    const kind = SYMBOL_KIND_LABELS[symbol.kind];
    if (!kind) {
        return null;
    }
    const line = toLineColumn(starts, symbol.nameSpan.start).line;
    const endLine = toLineColumn(
        starts,
        Math.max(symbol.nameSpan.start, symbol.fullSpan.end - 1),
    ).line;
    const visibility = effectiveVisibility(symbol);
    const detail = formatDetail(symbol);
    const children: OutlineProcedure[] = [];
    for (const child of symbol.children ?? []) {
        const mapped = toOutlineEntry(child, starts);
        if (mapped) {
            children.push(mapped);
        }
    }
    return {
        name: symbol.name,
        kind,
        line,
        ...(endLine >= line ? { endLine } : {}),
        ...(visibility ? { visibility } : {}),
        ...(detail ? { detail } : {}),
        ...(children.length > 0 ? { children } : {}),
    };
}

function moduleSymbolKindOf(moduleType?: string): ModuleSymbolKind {
    switch ((moduleType ?? '').toLowerCase()) {
        case 'class':
            return 'class';
        case 'userform':
            return 'userform';
        case 'document':
            return 'document';
        default:
            return 'standard';
    }
}

export function outlineResultFor(
    seeded: readonly ModulePayload[],
    params: OutlineParams,
): OutlineResult {
    const matched = seededModuleOf(seeded, params.moduleName);
    const source = params.source ?? matched?.source;
    if (source === undefined) {
        return { procedures: [], symbols: [] };
    }

    const starts = lineStarts(source);
    const moduleKind = moduleSymbolKindOf(params.moduleType ?? matched?.type);
    const built = buildModuleSymbols(params.moduleName, moduleKind, source);
    const symbols: OutlineProcedure[] = [];
    for (const child of built.root.children ?? []) {
        const mapped = toOutlineEntry(child, starts);
        if (mapped) {
            symbols.push(mapped);
        }
    }
    const procedures: OutlineProcedure[] = symbols
        .filter((entry) => EXPLORER_KINDS.has(entry.kind))
        .map(({ name, kind, line, visibility, detail }) => ({
            name,
            kind,
            line,
            ...(visibility ? { visibility } : {}),
            ...(detail ? { detail } : {}),
        }));
    return { procedures, symbols };
}

/**
 * The project's own words: every name that denotes a type (class and document modules, Type and
 * Enum declarations) and every procedure name, across the whole project. The surface's tokenizer
 * takes these as word lists, which is how a name reads as what it is wherever it appears.
 */
export function projectWordsFor(
    projectId: string,
    modules: readonly ModulePayload[],
): { types: string[]; procedures: string[] } {
    const types = new Set<string>();
    const procedures = new Set<string>();

    const held = wordsByModule.get(projectId) ?? new Map();
    const fresh = new Map<string, WordsEntry>();

    for (const module of modules) {
        if (
            module.type === 'class' ||
            module.type === 'document' ||
            module.type === 'userform' ||
            isAccessDesignType(module.type)
        ) {
            types.add(module.moduleName);
        }

        const key = module.moduleName.toLowerCase();
        const was = held.get(key);
        const entry =
            was?.source === module.source
                ? was
                : { source: module.source, words: wordsOf(module.source) };
        fresh.set(key, entry);

        for (const name of entry.words.procedures) {
            procedures.add(name);
        }
        for (const name of entry.words.types) {
            types.add(name);
        }
    }

    wordsByModule.set(projectId, fresh);
    return { types: [...types].sort(), procedures: [...procedures].sort() };
}

/** Drops a project's cached words. Called when the project closes. */
export function forgetProjectWords(projectId: string): void {
    wordsByModule.delete(projectId);
}

interface WordsEntry {
    source: string;
    words: { types: string[]; procedures: string[] };
}

const wordsByModule = new Map<string, Map<string, WordsEntry>>();

function wordsOf(source: string): { types: string[]; procedures: string[] } {
    const types: string[] = [];
    const procedures: string[] = [];

    try {
        for (const member of parseModule(source).members) {
            if (member.kind === 'Procedure' && member.name) {
                procedures.push(member.name);
            } else if (member.kind === 'Type' || member.kind === 'Enum') {
                const name =
                    'name' in member && typeof member.name === 'string' ? member.name : undefined;
                if (name) {
                    types.push(name);
                }
            }
        }
    } catch {
        // A module that will not parse lends no words; the rest still do.
    }

    return { types, procedures };
}
