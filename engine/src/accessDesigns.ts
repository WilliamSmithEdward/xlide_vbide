// An Access form's or report's design, read for the module behind it (#240).
//
// In Excel, Word and PowerPoint a form is a component of the VBA project, and the host reads its
// controls off the designer. An Access form is not: it is an object in the DATABASE, the module
// the VBE lists as `Form_Orders` is only the code behind it, and nothing in the project says the
// module is a form at all, let alone what controls it has. So `Me.` offered nothing there and
// `Me.Email.` less.
//
// The analyzer already reads a database's designs from its file, which is how the editor
// extension types the same module: the class the design is (`Access.Form`, `Access.Report`) and
// every member that class gains from the design - its named sections and controls, and a bound
// design's record-source fields. That reader is used here unchanged, so the two products cannot
// come to describe one form differently.
//
// WHAT IS READ IS THE SAVED FILE. A control added in design view and not yet saved is not in it,
// and it arrives with the next save. The members are the list Access compiles `Me.` against, so
// they are vouched for as a whole list; a design the file cannot answer for stays unknown.

import { closeSync, fstatSync, openSync, readFileSync } from 'node:fs';

import { ACCESS_DESIGN_CLASSES } from '../../../xlide_vscode/src/vba/access/accessDesign';
import { openMacroContainer } from '../../../xlide_vscode/src/vba/macroContainer';
import { VbaProject } from '../../../xlide_vscode/src/vba/vbaProject';
import type { ModulePayload } from './protocol';

/** What a design says about the module behind it. */
export interface AccessDesignFacts {
    type: 'accessform' | 'accessreport';
    designerClass: string;
    implicitMembers?: ModulePayload['implicitMembers'];
}

/**
 * Past this the file is not read. The reader takes a database whole, and a front end that holds
 * forms is small; a file this large is data, and reading it on the engine's one thread would
 * stall every answer behind it.
 */
const LARGEST_READ = 512 * 1024 * 1024;

/** Maximum databases retained in the design cache across a session. */
const MAX_HELD = 16;

interface Held {
    stamp: string;
    designs: ReadonlyMap<string, AccessDesignFacts>;
}

/** The designs last read from each file, kept until the file's size or write time moves. */
const held = new Map<string, Held>();

const NONE: ReadonlyMap<string, AccessDesignFacts> = new Map();

/** Releases cached designs for a closed database path. */
export function forgetAccessDesigns(filePath: string | undefined): void {
    if (filePath) {
        held.delete(filePath.toLowerCase());
    }
}

/**
 * The designs in a database, by the lowercased name of the module behind each. Empty for a file
 * that cannot be read, is not a database, is too large, or holds no forms: all of those mean
 * "nothing known", and a module with no entry is typed by its name alone (designByName).
 */
function accessDesignsOf(filePath: string | undefined): ReadonlyMap<string, AccessDesignFacts> {
    if (!filePath) {
        return NONE;
    }

    const key = filePath.toLowerCase();
    let fd: number | undefined;
    let stamp: string;
    let raw: Buffer;
    try {
        fd = openSync(filePath, 'r');
        const stat = fstatSync(fd);
        if (!stat.isFile() || stat.size > LARGEST_READ) {
            held.delete(key);
            return NONE;
        }

        stamp = `${stat.size}@${stat.mtimeMs}`;
        const known = held.get(key);
        if (known?.stamp === stamp) {
            // Refresh LRU order.
            held.delete(key);
            held.set(key, known);
            return known.designs;
        }

        raw = readFileSync(fd);
    } catch (error) {
        const code = (error as NodeJS.ErrnoException | undefined)?.code;
        if (code === 'ENOENT' || code === 'ENOTDIR') {
            held.delete(key);
        }
        // A missing file, a database Access holds exclusively, or a file caught half written:
        // not remembered, so the next seed asks again.
        return NONE;
    } finally {
        if (fd !== undefined) {
            try {
                closeSync(fd);
            } catch {
                // Best-effort descriptor close.
            }
        }
    }

    const designs = new Map<string, AccessDesignFacts>();
    try {
        // Read directly via openMacroContainer rather than projectService.listModules so the raw
        // database Buffer is released immediately instead of pinned in projectService's cache.
        const container = openMacroContainer(raw);
        const containerDesigns = container.designs?.();
        if (containerDesigns && containerDesigns.length > 0) {
            let codePage: number | undefined;
            try {
                codePage = VbaProject.parse(container.vbaCfb()).codePage;
            } catch {
                // Newly created or locked VBA projects still expose design metadata in CP1252.
                codePage = undefined;
            }
            for (const design of containerDesigns) {
                const members = design.members(codePage);
                designs.set(design.moduleName.toLowerCase(), {
                    type: design.kind === 'form' ? 'accessform' : 'accessreport',
                    designerClass: ACCESS_DESIGN_CLASSES[design.kind],
                    ...(members ? { implicitMembers: members } : {}),
                });
            }
        }
    } catch {
        // A database Access holds exclusively or a file caught half written: not remembered, so
        // the next seed asks again.
        return NONE;
    }

    held.delete(key);
    if (held.size >= MAX_HELD) {
        const oldest = held.keys().next().value;
        if (oldest !== undefined) {
            held.delete(oldest);
        }
    }
    held.set(key, { stamp, designs });
    return designs;
}

/**
 * The seeded modules, with each one that is the code behind a design told so: retyped, given its
 * class, and given the design's members. A module the host already described is left alone.
 */
export function withAccessDesigns(
    modules: ModulePayload[],
    filePath: string | undefined,
): ModulePayload[] {
    const needsDesign = modules.some(
        (module) =>
            module.designerClass === undefined &&
            module.implicitMembers === undefined &&
            module.type === 'document',
    );
    if (!needsDesign) {
        return modules;
    }

    const designs = accessDesignsOf(filePath);
    return modules.map((module) => {
        if (module.designerClass !== undefined || module.implicitMembers !== undefined) {
            return module;
        }
        const facts = designs.get(module.moduleName.toLowerCase()) ?? designByName(module);
        return facts ? { ...module, ...facts } : module;
    });
}

/**
 * What a module's name alone says, when the file could not: the database is held exclusively,
 * has never been saved, or the design was added since.
 *
 * Access has two kinds of document module and names them itself, `Form_<name>` and
 * `Report_<name>`, so the kind and the class are certain. The members are not known, and are
 * left out: the analyzer then makes no claim about a name it cannot place, where a plain
 * document module had a bare control name reported as an undeclared variable in code that
 * compiles.
 */
function designByName(module: ModulePayload): AccessDesignFacts | undefined {
    if (module.type !== 'document') {
        return undefined;
    }
    const kind = /^Form_/i.test(module.moduleName)
        ? 'form'
        : /^Report_/i.test(module.moduleName)
          ? 'report'
          : undefined;
    return kind === undefined
        ? undefined
        : {
              type: kind === 'form' ? 'accessform' : 'accessreport',
              designerClass: ACCESS_DESIGN_CLASSES[kind],
          };
}

/** Whether a module type is the code behind an Access design. */
export function isAccessDesignType(type: string | undefined): boolean {
    return type === 'accessform' || type === 'accessreport';
}

/**
 * The type a request's module is. The host names a design's module `document`, which is all the
 * VBE says about it, on every request; the seed is where it was told what the module really is.
 */
export function moduleTypeWithDesign(
    requested: string | undefined,
    seeded: string | undefined,
): string | undefined {
    return isAccessDesignType(seeded) ? seeded : (requested ?? seeded);
}
