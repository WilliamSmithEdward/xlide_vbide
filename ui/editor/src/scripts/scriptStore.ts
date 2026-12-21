/*
 * The Office Scripts in OneDrive as the host last read them, and the code typed into a script's
 * tab but not yet saved. The host shapes the scripts as one "workbook" (Office Scripts), so they
 * keep with the same store as defined names and Python cells.
 */

import { WorkbookItemStore } from "../names/itemStore.js";

export interface OfficeScript {
  readonly fullName: string;
  readonly name: string;
  /** The label of the folder it is in: the OneDrive's name, or an added folder's. */
  readonly location: string;
  readonly body: string;
  readonly description: string;
  /** The file as it was read: a save sends it back so a newer file is not written over. */
  readonly stamp: string;
  readonly modified: string;
  /** Why the file is not shown as a script, when it is not. */
  readonly refusal?: string | null;
}

/** One folder scripts are listed from. */
export interface ScriptLocation {
  readonly label: string;
  readonly path: string;
  /** False for a OneDrive whose Office Scripts folder is not made yet, or an added folder that has gone. */
  readonly exists: boolean;
  /** A folder the developer added (settings: officeScripts.folders), which they can remove. */
  readonly added: boolean;
}

export interface ScriptsFolder {
  readonly projectId: string;
  readonly display: string;
  readonly scripts: readonly OfficeScript[];
  readonly refusal?: string | null;
  /** Where a new script goes. */
  readonly folder?: string | null;
  readonly folderExists: boolean;
  /** Every folder scripts are listed from, in order. */
  readonly locations?: readonly ScriptLocation[];
}

export interface ScriptsListReply {
  readonly ok: boolean;
  readonly host: string;
  readonly workbooks: readonly ScriptsFolder[];
  readonly refusal?: string | null;
}

export interface ScriptMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly project?: string | null;
  readonly script?: string | null;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly workbook?: ScriptsFolder | null;
}

export class ScriptStore extends WorkbookItemStore<ScriptsFolder, OfficeScript> {
  protected itemsOf(folder: ScriptsFolder): readonly OfficeScript[] {
    return folder.scripts;
  }

  protected textOf(item: OfficeScript): string {
    return item.body;
  }

  /** The one folder the host lists, if it has listed it. */
  folder(): ScriptsFolder | undefined {
    return this.getWorkbooks()[0];
  }

  findScript(fullName: string): OfficeScript | undefined {
    const folder = this.folder();
    return folder ? this.findItem(folder.display, fullName) : undefined;
  }

  dirtyScripts(): { project: string; fullName: string }[] {
    return this.dirtyItems();
  }
}
