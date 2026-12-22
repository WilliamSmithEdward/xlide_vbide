// What the OTHER VBA projects a project references offer it (#207).
//
// A reference in the VBE is a type library or another VBA project: a workbook referencing an
// .xlam, a Word document referencing its template. The second kind has no GUID and no type
// library to read, so it was skipped, and every Public name it offers was reported as
// `Variable not defined` in code the VBE compiles.
//
// The analyzer already judges this (xlide_vscode#1503): an analysis request names the
// referenced projects and carries each one's surface, which the analyzer builds from that
// project's module sources. This engine holds those sources, because every open project is
// seeded here, so the surface is built from the seed of the project the reference points at.

import {
    referencedProjectSurface,
    type ReferencedProjectModuleSource,
    type ReferencedProjectSurface,
} from '../../../xlide_vscode/src/analyzer/symbols/referencedProjects';
import { moduleKindFromType } from '../../../xlide_vscode/src/vbaProjectAnalysis';
import type { ModulePayload, ReferenceProjectPayload } from './protocol';
import { appendUserMemIdAttributes } from './analyzerInput';

/** What an analysis request is told about the projects its project references. */
export interface ReferencedProjectFacts {
    /** The name of every referenced project, read or not. */
    names: readonly string[];
    /** The surface of each one whose project is seeded here. */
    surfaces: readonly ReferencedProjectSurface[];
    /** Changes whenever a surface could have: what a memo of findings compares. */
    token: string;
}

/**
 * A module's text as the analyzer's surface reader wants it: with the attribute header a code
 * pane never shows, as far as the host could vouch for it.
 *
 * The reader decides from `Attribute VB_Exposed` whether another project can name a class at
 * all. THREE STATES, and unknown is not false: a class the saved file cannot answer for is
 * written as exposed, because the other answer reports `Dim w As Lib.Widget` as an undefined
 * type in code that compiles. Only a vouched-for `false` hides a class.
 */
function sourceWithHeader(module: ModulePayload): string {
    if ((module.type ?? 'standard') === 'standard') {
        return module.source;
    }

    const header: string[] = [];
    if (module.exposed !== false) {
        header.push('Attribute VB_Exposed = True');
    }

    if (module.predeclaredId === true) {
        header.push('Attribute VB_PredeclaredId = True');
    }

    const body = appendUserMemIdAttributes(module.source, module.userMemIds);
    return header.length === 0 ? body : `${header.join('\r\n')}\r\n${body}`;
}

/**
 * One surface per seed. A re-seed replaces the array a project's modules are held in, so the
 * array is the identity of "these sources", and a referenced project that has not changed
 * costs nothing the second time it is asked about.
 */
const surfaces = new WeakMap<readonly ModulePayload[], Map<string, ReferencedProjectSurface>>();
const seedSerials = new WeakMap<readonly ModulePayload[], number>();
let nextSeedSerial = 1;

function seedSerialOf(modules: readonly ModulePayload[]): number {
    let serial = seedSerials.get(modules);
    if (serial === undefined) {
        serial = nextSeedSerial++;
        seedSerials.set(modules, serial);
    }
    return serial;
}

function surfaceOf(name: string, modules: readonly ModulePayload[]): ReferencedProjectSurface {
    let byName = surfaces.get(modules);
    if (!byName) {
        byName = new Map();
        surfaces.set(modules, byName);
    }

    let surface = byName.get(name);
    if (!surface) {
        const sources: ReferencedProjectModuleSource[] = modules.map((module) => ({
            name: module.moduleName,
            kind: moduleKindFromType(module.type),
            source: sourceWithHeader(module),
        }));
        surface = referencedProjectSurface(name, sources);
        byName.set(name, surface);
    }

    return surface;
}

export interface SeededProjectView {
    readonly generation: number;
    readonly modules: readonly ModulePayload[];
}

/**
 * The facts for one project's analyses, or undefined when it references no other project (or
 * its references could not be read, which the host says by sending nothing).
 *
 * A referenced project that is not seeded here is named and has no surface. The analyzer then
 * treats its names as it did before this existed, which is the honest answer to "not read".
 */
export function referencedProjectFacts(
    references: readonly ReferenceProjectPayload[] | undefined,
    projects: ReadonlyMap<string, SeededProjectView>,
): ReferencedProjectFacts | undefined {
    if (!references || references.length === 0) {
        return undefined;
    }

    const read: ReferencedProjectSurface[] = [];
    const token: string[] = [];
    for (const reference of references) {
        const target = reference.projectId === undefined ? undefined : projects.get(reference.projectId);
        const modules = target?.modules;
        if (modules) {
            read.push(surfaceOf(reference.name, modules));
        }

        const idPart = reference.projectId ?? '-';
        const seedPart = target && modules
            ? `${target.generation}#${seedSerialOf(modules)}`
            : '-';
        token.push(`${reference.name}@${idPart}:${seedPart}`);
    }

    return { names: references.map((one) => one.name), surfaces: read, token: token.join('|') };
}
