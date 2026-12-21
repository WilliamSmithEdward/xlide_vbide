/*
 * The code library as the host last read it, and the code typed into an item's tab but not yet
 * saved. The host shapes the library as one "workbook" (Library), so it keeps with the same
 * store as defined names, Python cells and Office Scripts.
 */

import { WorkbookItemStore } from "../names/itemStore.js";

/** The kinds of code the library keeps, as the host stores them. */
export type LibraryKind = "vba" | "name" | "pq" | "python" | "script";

export const LIBRARY_KINDS: readonly LibraryKind[] = ["vba", "name", "pq", "python", "script"];

export function libraryKindLabel(kind: string): string {
  switch (kind) {
    case "vba": return "VBA";
    case "name": return "Name";
    case "pq": return "Power Query";
    case "python": return "Python";
    case "script": return "Office Script";
    default: return kind;
  }
}

export interface LibraryItem {
  /** How its tab knows it: "VBA/Tools". */
  readonly fullName: string;
  readonly id: number;
  readonly kind: LibraryKind;
  readonly name: string;
  readonly content: string;
  readonly description: string;
  /** Where it was saved from. */
  readonly source: string;
  readonly created: string;
  readonly modified: string;
  /** How many earlier texts are kept for it. */
  readonly versions: number;
}

export interface LibraryFolder {
  readonly projectId: string;
  readonly display: string;
  readonly items: readonly LibraryItem[];
  readonly refusal?: string | null;
  /** The database file. */
  readonly path?: string | null;
}

export interface LibraryListReply {
  readonly ok: boolean;
  readonly host: string;
  readonly workbooks: readonly LibraryFolder[];
  readonly refusal?: string | null;
}

export interface LibraryMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly item?: string | null;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly workbook?: LibraryFolder | null;
  /** For a VBA insert: the module made. */
  readonly module?: string | null;
}

export class LibraryStore extends WorkbookItemStore<LibraryFolder, LibraryItem> {
  protected itemsOf(folder: LibraryFolder): readonly LibraryItem[] {
    return folder.items;
  }

  protected textOf(item: LibraryItem): string {
    return item.content;
  }

  /** The library works in every Office host: it is a database, not a workbook. */
  override isSupported(): boolean {
    return this.getWorkbooks().length > 0;
  }

  folder(): LibraryFolder | undefined {
    return this.getWorkbooks()[0];
  }

  findLibraryItem(fullName: string): LibraryItem | undefined {
    const folder = this.folder();
    return folder ? this.findItem(folder.display, fullName) : undefined;
  }

  dirtyLibraryItems(): { project: string; fullName: string }[] {
    return this.dirtyItems();
  }
}
