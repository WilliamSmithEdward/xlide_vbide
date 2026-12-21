/*
 * The workbooks' custom UI as the host last read it from their files, and what the page has
 * changed but not yet applied: the parts' text (drafts, as for names and Python cells), and the
 * pictures added, removed or renamed and the parts removed (pending changes). All of a
 * workbook's changes are applied together, because each apply closes and reopens the workbook.
 */

import { WorkbookItemStore } from "../names/itemStore.js";

export type RibbonKind = "2010" | "2007";

export const PART_2010 = "customUI14.xml";
export const PART_2007 = "customUI.xml";

export function kindOfPart(name: string): RibbonKind {
  return name.toLowerCase() === PART_2007.toLowerCase() ? "2007" : "2010";
}

export function partOfKind(kind: RibbonKind): string {
  return kind === "2007" ? PART_2007 : PART_2010;
}

export interface RibbonImage {
  readonly id: string;
  readonly file: string;
  readonly size: number;
  readonly dataUrl?: string | null;
}

export interface RibbonPart {
  readonly fullName: string;
  readonly kind: RibbonKind;
  readonly text: string;
  readonly hash: string;
  readonly images: readonly RibbonImage[];
}

export interface RibbonWorkbook {
  readonly projectId: string;
  readonly display: string;
  readonly path?: string | null;
  readonly parts: readonly RibbonPart[];
  readonly refusal?: string | null;
  /** Why the workbook cannot take a custom ribbon (unsaved, or an .xls). */
  readonly note?: string | null;
  readonly isAddIn?: boolean;
}

export interface RibbonListReply {
  readonly ok: boolean;
  readonly host: string;
  readonly workbooks: readonly RibbonWorkbook[];
  readonly refusal?: string | null;
}

export interface RibbonMutationReply {
  readonly ok: boolean;
  readonly action: string;
  readonly project?: string | null;
  readonly part?: string | null;
  readonly detail?: string | null;
  readonly refusal?: string | null;
  readonly workbook?: RibbonWorkbook | null;
  readonly module?: string | null;
}

/** A picture chosen to add: its bytes in base64, and a data: URL to show it before it is applied. */
export interface PendingImage {
  readonly part: string;
  readonly id: string;
  readonly extension: string;
  readonly data: string;
  readonly dataUrl: string;
  readonly size: number;
}

export interface PendingChanges {
  addImages: PendingImage[];
  removeImages: { part: string; id: string }[];
  renameImages: { part: string; id: string; newId: string }[];
  removeParts: string[];
}

/** A picture as the Explorer shows it: the file's, renamed, or added and not applied yet. */
export interface ShownImage {
  readonly id: string;
  readonly dataUrl?: string | null;
  readonly size: number;
  readonly state: "saved" | "added" | "renamed";
  /** Its name in the file, for a renamed one. */
  readonly savedId?: string;
}

const emptyPending = (): PendingChanges => ({ addImages: [], removeImages: [], renameImages: [], removeParts: [] });
const keyOf = (project: string): string => project.toLowerCase();

export class RibbonStore extends WorkbookItemStore<RibbonWorkbook, RibbonPart> {
  private readonly pending = new Map<string, PendingChanges>();

  protected itemsOf(workbook: RibbonWorkbook): readonly RibbonPart[] {
    return workbook.parts;
  }

  protected textOf(item: RibbonPart): string {
    return item.text;
  }

  findPart(project: string | null | undefined, fullName: string): RibbonPart | undefined {
    return this.findItem(project, fullName);
  }

  /** A part made here and not applied yet: its tab starts as a draft. */
  startNewPart(project: string, fullName: string, text: string): void {
    this.rememberSpelling(project, fullName);
    const pending = this.pending.get(keyOf(this.canonicalProject(project)));
    if (pending) {
      pending.removeParts = pending.removeParts.filter((one) => one.toLowerCase() !== fullName.toLowerCase());
    }
    this.setDraft(project, fullName, text);
  }

  pendingOf(project: string): PendingChanges {
    return this.pending.get(keyOf(this.canonicalProject(project))) ?? emptyPending();
  }

  private edit(project: string, change: (pending: PendingChanges) => void): void {
    const key = keyOf(this.canonicalProject(project));
    const pending = this.pending.get(key) ?? emptyPending();
    change(pending);
    const empty = pending.addImages.length === 0 && pending.removeImages.length === 0
      && pending.renameImages.length === 0 && pending.removeParts.length === 0;
    if (empty) this.pending.delete(key);
    else this.pending.set(key, pending);
    this.changed();
  }

  /** The parts a workbook will have once applied: the file's, less those removed, with new ones. */
  partsOf(project: string): string[] {
    const wb = this.findWorkbook(project);
    const removed = new Set(this.pendingOf(project).removeParts.map((one) => one.toLowerCase()));
    const names = (wb?.parts ?? []).map((one) => one.fullName).filter((one) => !removed.has(one.toLowerCase()));
    for (const { project: p, fullName } of this.dirtyItems()) {
      if (p.toLowerCase() === (this.canonicalProject(project)).toLowerCase()
        && !names.some((one) => one.toLowerCase() === fullName.toLowerCase())) {
        names.push(fullName);
      }
    }
    return names.sort((a, b) => (kindOfPart(a) === "2010" ? 0 : 1) - (kindOfPart(b) === "2010" ? 0 : 1));
  }

  /** Whether a part exists only as a draft, not yet in the file. */
  isNewPart(project: string, fullName: string): boolean {
    return this.findPart(project, fullName) === undefined && this.isDirty(project, fullName);
  }

  /** The pictures a part will have once applied. */
  imagesOf(project: string, part: string): ShownImage[] {
    const pending = this.pendingOf(project);
    const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
    const saved = this.findPart(project, part)?.images ?? [];
    const shown: ShownImage[] = [];
    for (const image of saved) {
      if (pending.removeImages.some((one) => same(one.part, part) && one.id === image.id)) continue;
      const renamed = pending.renameImages.find((one) => same(one.part, part) && one.id === image.id);
      shown.push(renamed
        ? { id: renamed.newId, dataUrl: image.dataUrl ?? null, size: image.size, state: "renamed", savedId: image.id }
        : { id: image.id, dataUrl: image.dataUrl ?? null, size: image.size, state: "saved" });
    }
    for (const added of pending.addImages) {
      if (same(added.part, part)) shown.push({ id: added.id, dataUrl: added.dataUrl, size: added.size, state: "added" });
    }
    return shown.sort((a, b) => a.id.localeCompare(b.id));
  }

  addImage(project: string, image: PendingImage): void {
    this.edit(project, (pending) => {
      pending.addImages.push(image);
    });
  }

  /** Takes a picture away: an added one is forgotten, a saved one is marked for removal. */
  removeImage(project: string, part: string, id: string): void {
    this.edit(project, (pending) => {
      const same = (p: string): boolean => p.toLowerCase() === part.toLowerCase();
      const added = pending.addImages.findIndex((one) => same(one.part) && one.id === id);
      if (added >= 0) {
        pending.addImages.splice(added, 1);
        return;
      }
      const renamed = pending.renameImages.find((one) => same(one.part) && one.newId === id);
      pending.renameImages = pending.renameImages.filter((one) => one !== renamed);
      pending.removeImages.push({ part, id: renamed?.id ?? id });
    });
  }

  renameImage(project: string, part: string, id: string, newId: string): void {
    this.edit(project, (pending) => {
      const same = (p: string): boolean => p.toLowerCase() === part.toLowerCase();
      const added = pending.addImages.findIndex((one) => same(one.part) && one.id === id);
      if (added >= 0) {
        pending.addImages[added] = { ...pending.addImages[added]!, id: newId };
        return;
      }
      const renamed = pending.renameImages.find((one) => same(one.part) && one.newId === id);
      const savedId = renamed?.id ?? id;
      pending.renameImages = pending.renameImages.filter((one) => one !== renamed);
      if (savedId !== newId) pending.renameImages.push({ part, id: savedId, newId });
    });
  }

  /** Removes a part: a new one is forgotten, one in the file is marked for removal with its pictures. */
  removePart(project: string, part: string): void {
    const inFile = this.findPart(project, part) !== undefined;
    this.clearDraft(project, part);
    this.edit(project, (pending) => {
      const same = (p: string): boolean => p.toLowerCase() === part.toLowerCase();
      pending.addImages = pending.addImages.filter((one) => !same(one.part));
      pending.removeImages = pending.removeImages.filter((one) => !same(one.part));
      pending.renameImages = pending.renameImages.filter((one) => !same(one.part));
      if (inFile && !pending.removeParts.some(same)) pending.removeParts.push(part);
    });
  }

  isPartRemoved(project: string, part: string): boolean {
    return this.pendingOf(project).removeParts.some((one) => one.toLowerCase() === part.toLowerCase());
  }

  /** Whether a workbook holds anything not applied: a part's text, or a pending change. */
  isWorkbookDirty(project: string): boolean {
    const canon = this.canonicalProject(project).toLowerCase();
    return this.pending.has(canon) || this.dirtyItems().some((one) => one.project.toLowerCase() === canon);
  }

  /** The workbooks holding anything not applied. */
  dirtyWorkbooks(): string[] {
    const out = new Map<string, string>();
    for (const one of this.dirtyItems()) out.set(one.project.toLowerCase(), one.project);
    for (const key of this.pending.keys()) {
      out.set(key, this.getWorkbooks().find((wb) => wb.display.toLowerCase() === key)?.display ?? key);
    }
    return [...out.values()];
  }

  /** Forgets everything not applied in a workbook: after an apply, or a discard. */
  clearWorkbook(project: string): void {
    const canon = this.canonicalProject(project);
    for (const one of this.dirtyItems()) {
      if (one.project.toLowerCase() === canon.toLowerCase()) this.clearDraft(one.project, one.fullName);
    }
    if (this.pending.delete(keyOf(canon))) this.changed();
  }

  override anyDirty(): boolean {
    return super.anyDirty() || this.pending.size > 0;
  }
}
