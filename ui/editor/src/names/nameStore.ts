/*
 * The workbooks' defined names as the host last read them, and the definitions the developer
 * has typed into a name's tab but not yet applied to Excel. The draft keeping is
 * WorkbookItemStore's, shared with the Python cells.
 */

import { WorkbookItemStore } from "./itemStore.js";

export type DefinedNameKind = "lambda" | "range" | "constant" | "formula" | "broken";

export interface DefinedName {
  readonly fullName: string;
  readonly name: string;
  readonly scope?: string | null;
  readonly refersTo: string;
  readonly comment: string;
  readonly visible: boolean;
  readonly kind: DefinedNameKind;
}

export interface NamesWorkbook {
  readonly projectId: string;
  readonly display: string;
  readonly names: readonly DefinedName[];
  readonly refusal?: string | null;
}

export interface NamesListReply {
  readonly ok: boolean;
  readonly host: string;
  readonly workbooks: readonly NamesWorkbook[];
  readonly refusal?: string | null;
}

export interface NamesMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly project?: string | null;
  readonly name?: string | null;
  readonly newName?: string | null;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly workbook?: NamesWorkbook | null;
}

export class NameStore extends WorkbookItemStore<NamesWorkbook, DefinedName> {
  protected itemsOf(workbook: NamesWorkbook): readonly DefinedName[] {
    return workbook.names;
  }

  protected textOf(item: DefinedName): string {
    return item.refersTo;
  }

  findName(project: string | null | undefined, fullName: string): DefinedName | undefined {
    return this.findItem(project, fullName);
  }

  /** Every name with a draft, as (project, full name). */
  dirtyNames(): { project: string; fullName: string }[] {
    return this.dirtyItems();
  }
}
