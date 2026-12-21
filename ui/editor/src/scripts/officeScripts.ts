/*
 * OFFICE SCRIPTS: the page's half. The host lists the .osts files in OneDrive and writes them
 * (AddInSession.Scripts.cs); this keeps the list, the tabs' drafts and the Explorer's actions.
 *
 * Code typed into a script's tab stays a draft until it is saved (Ctrl+S, Save Script, or Save
 * when the tab closes): saving writes the file, and OneDrive carries it to Excel. Each save sends
 * the stamp of the file the tab was opened from, and the host refuses to write over a newer one.
 *
 * Requests go over the Names channel with a "scripts." prefix; the tabs are the item tabs with
 * the "osts" face, all under the one project "Office Scripts".
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge } from "../bridge.js";
import { showContextMenu } from "../contextmenu.js";
import { SCRIPT_FACE, SCRIPTS_PROJECT, isScriptFace, type DocumentId, type DocumentStore } from "../documents.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import { confirmDeleteScript } from "../names/nameDialogs.js";
import { ScriptStore, type ScriptMutationReply, type ScriptsListReply } from "./scriptStore.js";

export interface OfficeScriptsDeps {
  readonly bridge: EditorBridge;
  readonly documents: DocumentStore;
  readonly shell: () => Shell | undefined;
  readonly workspace: () => Workspace | undefined;
  /** Replaces a model's text as one undoable edit. */
  readonly replaceText: (model: monaco.editor.ITextModel, text: string) => void;
  readonly prompt: (title: string, label: string, initial: string, confirm: string, submit: (value: string) => Promise<void>) => void;
  /** Tells the host whether any item holds unapplied text. */
  readonly reportDirty: () => void;
  /** Keeps a script's code in the code library. */
  readonly saveToLibrary?: (name: string, body: string, description: string, source: string) => void;
}

export class OfficeScripts {
  readonly store = new ScriptStore();
  private refreshSeq = 0;
  private suppressEcho = false;
  /** The stamp of the file each open tab was filled from, so a save can say what it edited. */
  private readonly baseStamps = new Map<string, string>();

  constructor(private readonly deps: OfficeScriptsDeps) {}

  private request(args: Record<string, string>, body = "", timeoutMs?: number): Promise<ScriptMutationReply> {
    return this.deps.bridge.requestNames(args, body, timeoutMs) as unknown as Promise<ScriptMutationReply>;
  }

  private notify(text: string): void {
    this.deps.shell()?.notify(text);
  }

  private idOf(fullName: string): DocumentId {
    return { module: fullName, project: SCRIPTS_PROJECT, face: SCRIPT_FACE };
  }

  private stampKey(fullName: string): string {
    return fullName.toLowerCase();
  }

  /** Puts the file's code into an open model, as the file's own change rather than a typed one. */
  private adopt(model: monaco.editor.ITextModel, text: string): void {
    if (model.getValue() === text) return;
    this.suppressEcho = true;
    try {
      this.deps.replaceText(model, text);
    } finally {
      this.suppressEcho = false;
    }
  }

  /** Open tabs with nothing typed follow the file: a newer version synced by OneDrive shows here. */
  private syncCleanModels(): void {
    for (const script of this.store.folder()?.scripts ?? []) {
      const model = this.deps.documents.get(script.fullName, SCRIPTS_PROJECT, SCRIPT_FACE);
      if (model && !this.store.isDirty(SCRIPTS_PROJECT, script.fullName)) {
        this.adopt(model, script.body);
        this.baseStamps.set(this.stampKey(script.fullName), script.stamp);
      }
    }
  }

  private take(reply: ScriptMutationReply | undefined): void {
    if (reply?.workbook) {
      this.store.replaceWorkbook(reply.workbook);
      this.syncCleanModels();
    }
  }

  async refresh(): Promise<void> {
    const seq = ++this.refreshSeq;
    const raw = await this.deps.bridge.requestNames({ action: "scripts.list" });
    if (seq !== this.refreshSeq) return;
    const reply = raw as unknown as ScriptsListReply;
    if (reply && reply.ok && Array.isArray(reply.workbooks)) {
      this.store.setSnapshot(reply);
      this.syncCleanModels();
    }
  }

  ensureModel(id: DocumentId): monaco.editor.ITextModel | null {
    if (!isScriptFace(id)) return null;
    const script = this.store.findScript(id.module);
    if (script && !this.baseStamps.has(this.stampKey(id.module))) {
      this.baseStamps.set(this.stampKey(id.module), script.stamp);
    }
    const model = this.deps.documents.openScript(id.module, this.store.getEffective(SCRIPTS_PROJECT, id.module));
    this.deps.workspace()?.setFaceDirty(id, this.store.isDirty(SCRIPTS_PROJECT, id.module));
    return model;
  }

  canReopen(id: DocumentId): boolean {
    return this.store.findScript(id.module) !== undefined || this.store.isDirty(SCRIPTS_PROJECT, id.module);
  }

  isDirty(id: DocumentId): boolean {
    return this.store.isDirty(SCRIPTS_PROJECT, id.module);
  }

  open(fullName: string): void {
    const script = this.store.findScript(fullName);
    if (script?.refusal) {
      this.notify(script.refusal);
      return;
    }
    void this.request({ action: "scripts.open", script: fullName }).then((reply) => {
      if (reply && reply.ok === false) {
        this.take(reply);
        if (reply.refusal) this.notify(reply.refusal);
      }
    });
  }

  onTextChanged(fullName: string, model: monaco.editor.ITextModel): void {
    if (this.suppressEcho) return;
    const dirty = this.store.setDraft(SCRIPTS_PROJECT, fullName, model.getValue());
    this.deps.workspace()?.setFaceDirty(this.idOf(fullName), dirty);
    this.deps.reportDirty();
  }

  /** Writes one script's draft to its file. True when it was written (or there was nothing to write). */
  async applyDraft(fullName: string): Promise<boolean> {
    const model = this.deps.documents.get(fullName, SCRIPTS_PROJECT, SCRIPT_FACE);
    const sent = model && !model.isDisposed() ? model.getValue() : this.store.getEffective(SCRIPTS_PROJECT, fullName);
    const stamp = this.baseStamps.get(this.stampKey(fullName)) ?? this.store.findScript(fullName)?.stamp ?? "";
    const reply = await this.request({ action: "scripts.update", script: fullName }, JSON.stringify({ body: sent, stamp }));
    if (!reply?.ok) {
      // The list is news, but a tab holding typed code must not follow it: take it without syncing.
      if (reply?.workbook) this.store.replaceWorkbook(reply.workbook);
      this.notify(reply?.refusal ?? `'${fullName}' was not saved.`);
      return false;
    }

    this.take(reply);
    const saved = this.store.findScript(fullName);
    if (saved) this.baseStamps.set(this.stampKey(fullName), saved.stamp);
    const typedSince = model !== null && !model.isDisposed() && model.getValue() !== sent;
    if (typedSince && model) {
      this.store.setDraft(SCRIPTS_PROJECT, fullName, model.getValue());
    } else {
      this.store.clearDraft(SCRIPTS_PROJECT, fullName);
      if (model && saved) this.adopt(model, saved.body);
    }
    this.deps.workspace()?.setFaceDirty(this.idOf(fullName), this.store.isDirty(SCRIPTS_PROJECT, fullName));
    this.deps.reportDirty();
    this.notify(reply.detail ?? `Saved '${fullName}'.`);
    return true;
  }

  /** Drops what was typed and shows the file as it is now, newer version included. */
  discardDraft(fullName: string): void {
    this.store.clearDraft(SCRIPTS_PROJECT, fullName);
    const model = this.deps.documents.get(fullName, SCRIPTS_PROJECT, SCRIPT_FACE);
    const saved = this.store.findScript(fullName);
    if (saved) this.baseStamps.set(this.stampKey(fullName), saved.stamp);
    if (model && saved) this.adopt(model, saved.body);
    this.deps.workspace()?.setFaceDirty(this.idOf(fullName), false);
    this.deps.reportDirty();
  }

  /** Saves every script with a draft, in order; false at the first the host refuses. */
  async applyAll(): Promise<boolean> {
    for (const pending of this.store.dirtyScripts()) {
      if (!(await this.applyDraft(pending.fullName))) {
        return false;
      }
    }
    return true;
  }

  /**
   * New Office Script: asks for a name, then makes the file, holding the given code when there is
   * some. In the first OneDrive's folder, or in <paramref name="into"/> when a folder's menu asks.
   */
  newScript(suggestedName = "Script 1", body?: string, into?: string): void {
    const folder = this.store.folder();
    const target = into ?? folder?.folder;
    if (!target) {
      this.notify(folder?.refusal ?? "There is no OneDrive folder on this PC to keep Office Scripts in.");
      return;
    }
    this.deps.prompt("New Office Script", `Script name (saved in ${target})`, suggestedName, "Create", async (raw) => {
      const name = raw.trim();
      if (!name) return;
      const args: Record<string, string> = { action: "scripts.create", name };
      if (into) args.folder = into;
      const reply = await this.request(args, body === undefined ? "" : JSON.stringify({ body }));
      this.take(reply);
      if (reply?.ok && reply.script) {
        const made = this.store.findScript(reply.script);
        if (made) this.baseStamps.set(this.stampKey(made.fullName), made.stamp);
      }
      this.notify(reply?.ok ? (reply.detail ?? `Made '${name}'.`) : (reply?.refusal ?? `'${name}' was not made.`));
    });
  }

  private rename(fullName: string): void {
    if (this.store.isDirty(SCRIPTS_PROJECT, fullName)) {
      this.notify(`Save or discard the changes to '${fullName}' before renaming it.`);
      return;
    }
    const script = this.store.findScript(fullName);
    this.deps.prompt("Rename Office Script", "New name", script?.name ?? fullName, "Rename", async (raw) => {
      const name = raw.trim();
      if (!name) return;
      const reply = await this.request({ action: "scripts.rename", script: fullName, newName: name });
      if (reply?.ok && reply.script && reply.script !== fullName) {
        const stamp = this.baseStamps.get(this.stampKey(fullName));
        this.baseStamps.delete(this.stampKey(fullName));
        if (stamp) this.baseStamps.set(this.stampKey(reply.script), stamp);
      }
      this.take(reply);
      this.notify(reply?.ok ? (reply.detail ?? `Renamed '${fullName}'.`) : (reply?.refusal ?? `'${fullName}' was not renamed.`));
    });
  }

  private async remove(fullName: string): Promise<void> {
    if (!(await confirmDeleteScript(fullName))) return;
    this.store.clearDraft(SCRIPTS_PROJECT, fullName);
    this.deps.reportDirty();
    const reply = await this.request({ action: "scripts.delete", script: fullName });
    this.take(reply);
    if (reply?.ok) this.baseStamps.delete(this.stampKey(fullName));
    this.notify(reply?.ok ? (reply.detail ?? `Deleted '${fullName}'.`) : (reply?.refusal ?? `'${fullName}' was not deleted.`));
  }

  private async reveal(fullName: string | null, folder?: string): Promise<void> {
    const reply = await this.request({ action: "scripts.reveal", ...(fullName ? { script: fullName } : {}), ...(folder ? { folder } : {}) });
    if (!reply?.ok) this.notify(reply?.refusal ?? "File Explorer did not open.");
  }

  /**
   * Adding or removing a folder can rename the other folders' scripts (a full name carries its
   * folder's label only while there is more than one folder), and a draft is kept by name.
   */
  private refuseWhileDirty(what: string): boolean {
    const dirty = this.store.dirtyScripts();
    if (dirty.length === 0) return false;
    this.notify(`Save or discard the changes to '${dirty[0]!.fullName}' before ${what}.`);
    return true;
  }

  /** Add Folder...: the host asks for the folder with the system's own chooser. */
  async addFolder(): Promise<void> {
    if (this.refuseWhileDirty("adding a folder")) return;
    // The chooser waits for the developer, so the request waits as long as they might.
    const reply = await this.request({ action: "scripts.addFolder" }, "", 15 * 60 * 1000);
    this.take(reply);
    if (reply?.ok) {
      this.notify(reply.detail ?? "Added the folder.");
    } else if (reply?.refusal) {
      this.notify(reply.refusal);
    }
  }

  async removeFolder(path: string, label: string): Promise<void> {
    if (this.refuseWhileDirty(`removing '${label}'`)) return;
    const reply = await this.request({ action: "scripts.removeFolder", folder: path });
    this.take(reply);
    this.notify(reply?.ok ? (reply.detail ?? `Stopped listing ${path}.`) : (reply?.refusal ?? `${path} was not removed.`));
  }

  /** The Explorer's handlers: open, make, the script's menu and the folder's. */
  explorerHandlers(): ExplorerScriptHandlers {
    return {
      openScript: (fullName) => this.open(fullName),
      newScript: () => this.newScript(),
      scriptContext: (fullName, x, y) => {
        const script = this.store.findScript(fullName);
        const dirty = this.store.isDirty(SCRIPTS_PROJECT, fullName);
        showContextMenu(x, y, [
          { label: "Open", enabled: !script?.refusal, run: () => this.open(fullName) },
          { label: "Save Script", enabled: dirty, run: () => { void this.applyDraft(fullName); } },
          { label: "Discard Changes", enabled: dirty, run: () => this.discardDraft(fullName) },
          {},
          { label: "Rename...", enabled: !!script, run: () => this.rename(fullName) },
          { label: "Reveal in File Explorer", run: () => { void this.reveal(fullName); } },
          { label: "Copy Name", run: () => { void navigator.clipboard?.writeText(script?.name ?? fullName).catch(() => {}); } },
          { label: "Copy Code", enabled: !!script && !script.refusal, run: () => { void navigator.clipboard?.writeText(script?.body ?? "").catch(() => {}); } },
          { label: "Save to Library...", enabled: !!script && !script.refusal && !!this.deps.saveToLibrary, run: () => this.deps.saveToLibrary?.(script?.name ?? fullName, this.store.getEffective(SCRIPTS_PROJECT, fullName), script?.description ?? "", script?.location ?? "OneDrive") },
          {},
          { label: "Delete...", enabled: !!script, run: () => { void this.remove(fullName); } },
        ]);
      },
      sectionContext: (x, y) => {
        showContextMenu(x, y, [
          { label: "New Office Script...", run: () => this.newScript() },
          { label: "Add Folder...", run: () => { void this.addFolder(); } },
          { label: "Open Folder in File Explorer", run: () => { void this.reveal(null); } },
          {},
          { label: "Reload Office Scripts", run: () => { void this.refresh().then(() => this.notify("Reloaded the Office Scripts.")); } },
        ]);
      },
      locationContext: (path, x, y) => {
        const location = this.store.folder()?.locations?.find((one) => one.path === path);
        if (!location) return;
        showContextMenu(x, y, [
          { label: "New Office Script Here...", run: () => this.newScript("Script 1", undefined, location.path) },
          { label: "Open Folder in File Explorer", enabled: location.exists, run: () => { void this.reveal(null, location.path); } },
          { label: "Copy Path", run: () => { void navigator.clipboard?.writeText(location.path).catch(() => {}); } },
          {},
          { label: "Add Folder...", run: () => { void this.addFolder(); } },
          { label: "Remove Folder", enabled: location.added, run: () => { void this.removeFolder(location.path, location.label); } },
        ]);
      },
    };
  }
}

export interface ExplorerScriptHandlers {
  openScript(fullName: string): void;
  newScript(): void;
  scriptContext(fullName: string, x: number, y: number): void;
  sectionContext(x: number, y: number): void;
  /** A folder's own menu, when the scripts are shown by folder. */
  locationContext(path: string, x: number, y: number): void;
}
