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

import { statSync } from 'node:fs';

import { ACCESS_DESIGN_CLASSES } from '../../../xlide_vscode/src/vba/access/accessDesign';
import { listModules, type ModuleEntry } from '../../../xlide_vscode/src/vba/projectService';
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

interface Held {
    stamp: string;
    designs: ReadonlyMap<string, AccessDesignFacts>;
}

/** The designs last read from each file, kept until the file's size or write time moves. */
const held = new Map<string, Held>();

const NONE: ReadonlyMap<string, AccessDesignFacts> = new Map();

/**
 * The designs in a database, by the lowercased name of the module behind each. Empty for a file
 * that cannot be read, is not a database, is too large, or holds no forms: all of those mean
 * "nothing known", and a module with no entry is typed by its name alone (designByName).
 */
export function accessDesignsOf(filePath: string | undefined): ReadonlyMap<string, AccessDesignFacts> {
    if (!filePath) {
        return NONE;
    }

    let stamp: string;
    try {
        const stat = statSync(filePath);
        if (!stat.isFile() || stat.size > LARGEST_READ) {
            return NONE;
        }
        stamp = `${stat.size}@${stat.mtimeMs}`;
    } catch {
        return NONE;
    }

    const key = filePath.toLowerCase();
    const known = held.get(key);
    if (known?.stamp === stamp) {
        return known.designs;
    }

    const designs = new Map<string, AccessDesignFacts>();
    try {
        for (const entry of listModules(filePath)) {
            const facts = factsOf(entry);
            if (facts) {
                designs.set(entry.name.toLowerCase(), facts);
            }
        }
    } catch {
        // A database Access holds exclusively, one whose project is locked, a file caught half
        // written: not remembered, so the next seed asks again.
        return NONE;
    }

    held.set(key, { stamp, designs });
    return designs;
}

function factsOf(entry: ModuleEntry): AccessDesignFacts | undefined {
    if ((entry.type !== 'accessform' && entry.type !== 'accessreport') || !entry.designerClass) {
        return undefined;
    }
    return {
        type: entry.type,
        designerClass: entry.designerClass,
        ...(entry.implicitMembers ? { implicitMembers: entry.implicitMembers } : {}),
    };
}

/**
 * The seeded modules, with each one that is the code behind a design told so: retyped, given its
 * class, and given the design's members. A module the host already described is left alone.
 */
export function withAccessDesigns(modules: ModulePayload[], filePath: string | undefined): ModulePayload[] {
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
    const kind = /^Form_/i.test(module.moduleName) ? 'form' : /^Report_/i.test(module.moduleName) ? 'report' : undefined;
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
export function moduleTypeWithDesign(requested: string | undefined, seeded: string | undefined): string | undefined {
    return isAccessDesignType(seeded) ? seeded : requested ?? seeded;
}
