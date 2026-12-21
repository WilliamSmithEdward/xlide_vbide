/*
 * A workbook's items as the host last read them (defined names, Python cells), and the text
 * the developer has typed into an item's tab but not yet applied to Excel.
 *
 * Excel is the truth for what an item says; a draft is only what the tab holds. A draft equal to
 * Excel's text is no draft at all, so retyping an item back to what it was clears the dirty mark
 * rather than leaving a tab that claims an edit nobody could find.
 */

import { namesTheSameProject } from "../documents.js";

export interface ItemWorkbook {
  readonly projectId: string;
  readonly display: string;
  readonly refusal?: string | null;
}

export interface ItemListReply<W extends ItemWorkbook> {
  readonly ok: boolean;
  readonly host: string;
  readonly workbooks: readonly W[];
  readonly refusal?: string | null;
}

const keyOf = (project: string, fullName: string): string =>
  `${project.toLowerCase()}\0${fullName.toLowerCase()}`;

/** Line endings as Excel keeps them, so a draft compares equal to the text it came from. */
const normal = (text: string): string => text.replace(/\r\n?/g, "\n").replace(/\s+$/, "");

export abstract class WorkbookItemStore<W extends ItemWorkbook, I extends { readonly fullName: string }> {
  private workbooks: W[] = [];
  private host = "";
  private readonly drafts = new Map<string, string>();
  private readonly listeners = new Set<() => void>();

  /** The workbook's items of this kind. */
  protected abstract itemsOf(workbook: W): readonly I[];

  /** The text an item's tab edits. */
  protected abstract textOf(item: I): string;

  /** True once the host has said it is Excel: these items belong to Excel workbooks only. */
  isSupported(): boolean {
    return this.host === "excel";
  }

  setSnapshot(reply: ItemListReply<W>): void {
    this.host = reply.host;
    this.workbooks = [...reply.workbooks];
    this.changed();
  }

  /** One workbook's items as a change left them, without re-reading the others. */
  replaceWorkbook(workbook: W): void {
    const at = this.workbooks.findIndex((wb) => wb.projectId === workbook.projectId
      || namesTheSameProject(wb.display, workbook.display));
    if (at >= 0) {
      this.workbooks[at] = workbook;
    } else {
      this.workbooks.push(workbook);
    }
    this.changed();
  }

  getWorkbooks(): readonly W[] {
    return this.workbooks;
  }

  findWorkbook(project: string | null | undefined): W | undefined {
    if (!project) return undefined;
    return this.workbooks.find((wb) => namesTheSameProject(wb.display, project)
      || wb.projectId.toLowerCase() === project.toLowerCase());
  }

  /** The display a project is known by here, so every key spells it the same way. */
  canonicalProject(project: string): string {
    return this.findWorkbook(project)?.display ?? project;
  }

  protected findItem(project: string | null | undefined, fullName: string): I | undefined {
    const wb = this.findWorkbook(project);
    if (!wb) return undefined;
    const wanted = fullName.toLowerCase();
    return this.itemsOf(wb).find((one) => one.fullName.toLowerCase() === wanted);
  }

  /** What the tab should hold: the draft when there is one, else Excel's text. */
  getEffective(project: string, fullName: string): string {
    const item = this.findItem(project, fullName);
    return this.drafts.get(keyOf(this.canonicalProject(project), fullName))
      ?? (item ? this.textOf(item) : "");
  }

  getDraft(project: string, fullName: string): string | undefined {
    return this.drafts.get(keyOf(this.canonicalProject(project), fullName));
  }

  /** Records what the tab holds; returns whether it now differs from what Excel holds. */
  setDraft(project: string, fullName: string, text: string): boolean {
    const key = keyOf(this.canonicalProject(project), fullName);
    const item = this.findItem(project, fullName);
    const saved = item ? this.textOf(item) : undefined;
    const dirty = saved === undefined || normal(saved) !== normal(text);
    const was = this.drafts.has(key);
    if (dirty) {
      this.drafts.set(key, text);
    } else {
      this.drafts.delete(key);
    }
    if (was !== dirty) this.changed();
    return dirty;
  }

  clearDraft(project: string, fullName: string): void {
    if (this.drafts.delete(keyOf(this.canonicalProject(project), fullName))) {
      this.changed();
    }
  }

  /** Moves a draft along with a rename, so the tab keeps what was typed. */
  renameDraft(project: string, oldName: string, newName: string): void {
    const from = keyOf(this.canonicalProject(project), oldName);
    const draft = this.drafts.get(from);
    if (draft === undefined) return;
    this.drafts.delete(from);
    this.drafts.set(keyOf(this.canonicalProject(project), newName), draft);
  }

  isDirty(project: string | null | undefined, fullName: string): boolean {
    return !!project && this.drafts.has(keyOf(this.canonicalProject(project), fullName));
  }

  /** Every item with a draft, as (project, full name). */
  dirtyItems(): { project: string; fullName: string }[] {
    const out: { project: string; fullName: string }[] = [];
    for (const key of this.drafts.keys()) {
      const [projectLower, nameLower] = key.split("\0");
      const wb = this.workbooks.find((one) => one.display.toLowerCase() === projectLower);
      const found = wb ? this.itemsOf(wb).find((one) => one.fullName.toLowerCase() === nameLower) : undefined;
      out.push({ project: wb?.display ?? projectLower ?? "", fullName: found?.fullName ?? this.draftNames.get(key) ?? nameLower ?? "" });
    }
    return out;
  }

  /** How a draft's item was spelled when typed, for an item Excel does not hold yet. */
  private readonly draftNames = new Map<string, string>();

  /** Remembers the spelling of an item that exists only as a draft (a new Python cell). */
  protected rememberSpelling(project: string, fullName: string): void {
    this.draftNames.set(keyOf(this.canonicalProject(project), fullName), fullName);
  }

  anyDirty(): boolean {
    return this.drafts.size > 0;
  }

  onChanged(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  protected changed(): void {
    for (const listener of [...this.listeners]) listener();
  }
}
