/*
 * The workbooks' Python in Excel cells as the host last read them, and the code typed into a
 * cell's tab but not yet applied. A cell made from the Explorer exists only here until its code
 * is first applied: Excel has nothing to hold until there is code to run.
 */

import { WorkbookItemStore } from "../names/itemStore.js";
import { isPythonBusy } from "./pythonShown.js";

export { isPythonBusy, isPythonError } from "./pythonShown.js";

/** The PY function's second argument. 0: the cell returns Excel values; 1: a Python object. */
export type PythonOutput = 0 | 1;

export interface PythonCell {
  readonly fullName: string;
  readonly sheet: string;
  readonly address: string;
  readonly code: string;
  readonly output: PythonOutput;
  /** What the cell shows: a result, or #BUSY! while Excel waits for the cloud. */
  readonly shown?: string | null;
  /** Its place in the order Excel runs the workbook's Python cells. */
  readonly order: number;
}

export interface PythonWorkbook {
  readonly projectId: string;
  readonly display: string;
  readonly cells: readonly PythonCell[];
  readonly refusal?: string | null;
}

export interface PythonListReply {
  readonly ok: boolean;
  readonly host: string;
  readonly workbooks: readonly PythonWorkbook[];
  readonly refusal?: string | null;
}

export interface PythonMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly project?: string | null;
  readonly cell?: string | null;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly empty?: boolean | null;
  readonly workbook?: PythonWorkbook | null;
  /** For a peek: what the cell shows now. */
  readonly shown?: string | null;
}

export class PythonStore extends WorkbookItemStore<PythonWorkbook, PythonCell> {
  protected itemsOf(workbook: PythonWorkbook): readonly PythonCell[] {
    return workbook.cells;
  }

  protected textOf(item: PythonCell): string {
    return item.code;
  }

  findCell(project: string | null | undefined, fullName: string): PythonCell | undefined {
    return this.findItem(project, fullName);
  }

  /** A cell opened from the Explorer that Excel does not hold yet: its tab starts as a draft. */
  startNewCell(project: string, fullName: string, text: string): void {
    this.rememberSpelling(project, fullName);
    this.setDraft(project, fullName, text);
  }

  dirtyCells(): { project: string; fullName: string }[] {
    return this.dirtyItems();
  }

  /** True while any listed cell in a workbook shows #BUSY!. */
  anyBusy(project: string): boolean {
    return (this.findWorkbook(project)?.cells ?? []).some((cell) => isPythonBusy(cell.shown));
  }
}
