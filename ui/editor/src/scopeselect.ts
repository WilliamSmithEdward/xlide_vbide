/*
 * The scope control: which file's, and which module's, rows a list pane is showing.
 *
 * Both list panes answer for a whole session - the analyzer reads every module of every open
 * project, because VBA compiles per project and a module the developer has never opened still
 * breaks the build, and the runner discovers every test in every open file. That breadth is
 * right and it is also a lot of rows, so each pane carries this to narrow the view without
 * narrowing what the product knows.
 *
 * TWO SELECTS, NOT ONE TREE (the owner, 2026-08-20). The two boundaries in a session are a
 * FILE - a workbook in Excel, a document in Word; "file" is the word that is true in every
 * host - and a MODULE inside one, and they are independent questions. One control offering
 * both as a grouped list makes the reader parse a hierarchy to answer either; two say plainly
 * which is being asked. The file select hides itself when a single file is open, because then
 * it is a choice between one thing and everything.
 *
 * The module list is the SELECTED FILE'S. Narrowing the file narrows what modules exist to
 * choose from, which is the whole reason the two sit together - and a module choice that the
 * new file does not hold falls back to All Modules rather than filtering against nothing.
 *
 * Both lists are rebuilt from the rows on every render, which is what makes them follow the
 * session as files and modules come and go.
 */

import { getActiveUiLanguage, onDidChangeUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { sf } from "./sf.js";

export const SCOPE_ALL = "@all";
export const SCOPE_CURRENT = "@current";
export const SCOPE_ALL_FILES = "@allfiles";

/** One module the control can narrow to, as the pane's rows know it. */
export interface ScopeEntry {
  /** Case-folded identity, unique across files. Rows are matched on this. */
  key: string;
  /** The module's own name, for a run target and for what the empty state calls the scope. */
  name: string;
  /** The file it lives in, as the rows name it. */
  file: string;
  /** How many rows it holds right now, shown beside the name. */
  count: number;
}

/** One open file the control can narrow to. */
export interface ScopeFile {
  name: string;
  count: number;
}

export type ScopeKind = "all" | "current" | "file" | "module";

export class ScopeSelect {
  /** The pair, to be put in a toolbar as one thing. */
  readonly element: HTMLElement;
  readonly files: HTMLSelectElement;
  readonly modules: HTMLSelectElement;

  private readonly ariaLabelSource: string | (() => string);
  private readonly nounSource: string | (() => string);
  private entries: ScopeEntry[] = [];
  private known: ScopeFile[] = [];
  private currentKey: string | null = null;
  private currentName: string | null = null;
  private currentFile: string | null = null;

  /** What each list was last built from, so an unchanged render leaves an open popup alone. */
  private fileSignature = "";
  private moduleSignature = "";

  /**
   * @param id base for the two selects' ids: `<id>-file` and `<id>-module`.
   * @param noun what the counts are counting, said in the labels ("problems", "tests").
   */
  constructor(
    id: string,
    ariaLabel: string | (() => string),
    noun: string | (() => string),
    onChange: () => void,
  ) {
    this.ariaLabelSource = ariaLabel;
    this.nounSource = noun;

    this.element = document.createElement("span");
    this.element.className = "scope-select-pair";
    this.element.id = id;

    this.files = document.createElement("select");
    this.files.id = `${id}-file`;
    this.files.dataset.sf = sf("xl-select", "compact");
    this.files.className = "scope-select scope-select-file";

    this.modules = document.createElement("select");
    this.modules.id = `${id}-module`;
    this.modules.dataset.sf = sf("xl-select", "compact");
    this.modules.className = "scope-select";
    this.refreshAriaLabels();

    // A file choice changes WHICH MODULES EXIST, so the module list is rebuilt under it before
    // anyone is told the scope moved.
    this.files.addEventListener("change", () => {
      this.buildModules(true);
      this.mark();
      onChange();
    });

    this.modules.addEventListener("change", () => {
      this.mark();
      onChange();
    });

    this.element.append(this.files, this.modules);
    this.setEntries([], null, []);
    onDidChangeUiLanguage(() => {
      this.refreshAriaLabels();
      this.setEntries(
        this.entries,
        this.currentKey && this.currentName
          ? { key: this.currentKey, name: this.currentName, file: this.currentFile ?? "" }
          : null,
        this.known,
      );
    });
  }

  private resolveAriaLabel(): string {
    return typeof this.ariaLabelSource === "function"
      ? this.ariaLabelSource()
      : this.ariaLabelSource;
  }

  private resolveNoun(): string {
    return typeof this.nounSource === "function" ? this.nounSource() : this.nounSource;
  }

  private refreshAriaLabels(): void {
    const label = this.resolveAriaLabel();
    this.files.setAttribute("aria-label", uiT("ui.vbide.scope.fileAria", { label }));
    this.modules.setAttribute("aria-label", uiT("ui.vbide.scope.moduleAria", { label }));
  }

  /**
   * Rebuilds both lists from the rows the pane is holding. `current` is the active tab's
   * module, or null when the active tab is not a module the pane knows; `files` are the open
   * files in the order the pane lists them.
   */
  setEntries(
    entries: ScopeEntry[],
    current: { key: string; name: string; file: string } | null,
    files: ScopeFile[],
  ): void {
    this.entries = entries;
    this.known = files;
    this.currentKey = current?.key ?? null;
    this.currentName = current?.name ?? null;
    this.currentFile = current?.file ?? null;

    const total = files.reduce((sum, file) => sum + file.count, 0);
    const fileSignature = JSON.stringify([
      getActiveUiLanguage(),
      total,
      files.map((file) => [file.name, file.count]),
    ]);
    if (fileSignature !== this.fileSignature) {
      this.fileSignature = fileSignature;
      const chosen = this.files.value || SCOPE_ALL_FILES;
      const keep =
        chosen === SCOPE_ALL_FILES || files.some((file) => fileKey(file.name) === chosen);

      const options = [option(SCOPE_ALL_FILES, uiT("ui.vbide.scope.allFiles", { total }))];
      for (const file of files) {
        options.push(option(fileKey(file.name), `${file.name} (${file.count})`));
      }

      this.files.replaceChildren(...options);
      this.files.value = files.length < 2 ? SCOPE_ALL_FILES : keep ? chosen : SCOPE_ALL_FILES;

      // One file is not a choice; the module select speaks for the whole session on its own.
      this.files.hidden = files.length < 2;
    }

    this.buildModules(false);
    this.mark();
  }

  /** Updates only the active tab's module metadata without rebuilding the file list. */
  setCurrent(current: { key: string; name: string; file: string } | null): void {
    this.currentKey = current?.key ?? null;
    this.currentName = current?.name ?? null;
    this.currentFile = current?.file ?? null;
    this.buildModules(false);
    this.mark();
  }

  /**
   * Migrates the active file and module filter selections in place when an unsaved project is
   * saved under a new display name (e.g. `Book2` -> `Saved.xlsm`), so narrowed panes stay
   * narrowed instead of resetting to All Files on the next `setEntries` refresh.
   */
  renameProject(oldProject: string, newProject: string): void {
    const oldTrimmed = oldProject.trim();
    const oldLow = oldTrimmed.toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }

    const nullPrefix = `${oldLow}\0`;
    const nextNullPrefix = `${nextLow}\0`;
    const pqPrefix = `pq\0${oldLow}\0`;
    const nextPqPrefix = `pq\0${nextLow}\0`;
    const slashPrefix = `${oldLow}/`;
    const nextSlashPrefix = `${nextLow}/`;
    const rekeyModuleKey = (key: string): string => {
      if (key.startsWith(nullPrefix)) {
        return `${nextNullPrefix}${key.slice(nullPrefix.length)}`;
      }
      if (key.startsWith(pqPrefix)) {
        return `${nextPqPrefix}${key.slice(pqPrefix.length)}`;
      }
      if (key.startsWith(slashPrefix)) {
        return `${nextSlashPrefix}${key.slice(slashPrefix.length)}`;
      }
      return key;
    };

    this.known = this.known.map((file) =>
      file.name.toLowerCase() === oldLow ? { ...file, name: nextTrimmed } : file,
    );
    this.entries = this.entries.map((entry) => {
      const nextKey = rekeyModuleKey(entry.key);
      const renamedFile = entry.file.toLowerCase() === oldLow;
      if (!renamedFile && nextKey === entry.key) {
        return entry;
      }
      return {
        ...entry,
        key: nextKey,
        file: renamedFile ? nextTrimmed : entry.file,
      };
    });
    if (this.currentFile !== null && this.currentFile.toLowerCase() === oldLow) {
      this.currentFile = nextTrimmed;
    }
    if (this.currentKey !== null) {
      this.currentKey = rekeyModuleKey(this.currentKey);
    }

    const oldFileVal = fileKey(oldTrimmed);
    const nextFileVal = fileKey(nextTrimmed);
    const wasSelectedFile = this.files.value === oldFileVal;
    let oldOpt: HTMLOptionElement | null = null;
    let existingNextOpt: HTMLOptionElement | null = null;
    for (const opt of [...this.files.options]) {
      if (opt.value === oldFileVal) {
        oldOpt = opt;
      } else if (opt.value === nextFileVal) {
        existingNextOpt = opt;
      }
    }
    if (oldOpt) {
      if (existingNextOpt) {
        oldOpt.remove();
      } else {
        oldOpt.value = nextFileVal;
        const countMatch = /\s*\(\d+\)\s*$/.exec(oldOpt.textContent ?? "");
        oldOpt.textContent = countMatch ? `${nextTrimmed}${countMatch[0]}` : nextTrimmed;
      }
    }
    if (wasSelectedFile) {
      this.files.value = nextFileVal;
    }

    const prevModVal = this.modules.value;
    const nextModVal = rekeyModuleKey(prevModVal);
    for (const opt of [...this.modules.options]) {
      const updated = rekeyModuleKey(opt.value);
      if (updated !== opt.value) {
        opt.value = updated;
        if (opt.textContent && opt.textContent.includes(` - ${oldTrimmed} (`)) {
          opt.textContent = opt.textContent.replace(` - ${oldTrimmed} (`, ` - ${nextTrimmed} (`);
        }
      }
    }
    if (nextModVal !== prevModVal) {
      this.modules.value = nextModVal;
    }

    this.fileSignature = "";
    this.moduleSignature = "";
    this.mark();
  }

  /** True when `file` currently appears in the file filter's options. */
  hasFile(file: string): boolean {
    const key = fileKey(file);
    return [...this.files.options].some((one) => one.value === key);
  }

  /**
   * Selects `file` in the file filter (inserting a placeholder `<option>` when not yet listed,
   * or selecting All Files when `SCOPE_ALL_FILES` is passed) and dispatches a `change` event.
   */
  selectOrInsertFile(file: string): void {
    const value = file === SCOPE_ALL_FILES ? SCOPE_ALL_FILES : fileKey(file);
    let opt = [...this.files.options].find((one) => one.value === value);
    if (!opt && value !== SCOPE_ALL_FILES) {
      opt = option(value, `${file} (0)`);
      this.files.appendChild(opt);
      if (!this.known.some((k) => fileKey(k.name) === value)) {
        this.known.push({ name: file, count: 0 });
      }
      this.fileSignature = "";
    }
    this.files.value = value;
    this.files.dispatchEvent(new Event("change"));
  }

  /**
   * The module list for the file now chosen. `reset` is true when the FILE just changed, where
   * a module from the file being left has to go rather than silently filtering everything away.
   */
  private buildModules(reset: boolean): void {
    const file = this.files.value;
    const mine =
      file === SCOPE_ALL_FILES
        ? this.entries
        : this.entries.filter((entry) => fileKey(entry.file) === file);
    const total = mine.reduce((sum, entry) => sum + entry.count, 0);

    // A module name is only unique inside its file, so across files a shared name says which -
    // and inside one file it never has to.
    const seen = new Map<string, number>();
    for (const entry of mine) {
      const lower = entry.name.toLowerCase();
      seen.set(lower, (seen.get(lower) ?? 0) + 1);
    }

    const current = this.currentInScope();
    const keepEmptyCurrent = current === null && this.modules.value === SCOPE_CURRENT;
    const signature = JSON.stringify([
      getActiveUiLanguage(),
      file,
      total,
      keepEmptyCurrent,
      current?.key ?? "",
      current?.name ?? "",
      current?.count ?? -1,
      mine.map((entry) => [entry.key, entry.name, entry.file, entry.count]),
    ]);
    if (signature === this.moduleSignature && !reset) {
      return;
    }
    this.moduleSignature = signature;

    const chosen = this.modules.value || SCOPE_ALL;
    const keep =
      !reset &&
      (chosen === SCOPE_ALL ||
        chosen === SCOPE_CURRENT ||
        mine.some((entry) => entry.key === chosen));

    const options = [option(SCOPE_ALL, uiT("ui.vbide.scope.allModules", { total }))];
    if (current !== null) {
      options.push(
        option(
          SCOPE_CURRENT,
          uiT("ui.vbide.scope.currentModuleNamed", { name: current.name, count: current.count }),
        ),
      );
    } else if (keep && chosen === SCOPE_CURRENT) {
      // Chosen, and for the moment there is no current module (the last tab closed, or the
      // file chosen does not hold it). The option stays so the choice does: without it the
      // select went blank, and the next tab found the scope back on All Modules.
      options.push(option(SCOPE_CURRENT, uiT("ui.vbide.scope.currentModuleZero")));
    }

    for (const entry of mine) {
      const shared = (seen.get(entry.name.toLowerCase()) ?? 0) > 1;
      options.push(
        option(entry.key, `${entry.name}${shared ? ` - ${entry.file}` : ""} (${entry.count})`),
      );
    }

    this.modules.replaceChildren(...options);
    this.modules.value = keep ? chosen : SCOPE_ALL;
  }

  /** The active tab's module, when the chosen file holds it. */
  private currentInScope(): { key: string; name: string; count: number } | null {
    if (this.currentKey === null || this.currentName === null) {
      return null;
    }

    const file = this.files.value;
    if (file !== SCOPE_ALL_FILES && fileKey(this.currentFile ?? "") !== file) {
      return null;
    }

    const held = this.entries.find((entry) => entry.key === this.currentKey);
    return { key: this.currentKey, name: this.currentName, count: held?.count ?? 0 };
  }

  /**
   * A narrowed pane must SAY it is narrowed, or a developer who left it on one module reads an
   * empty list as a clean project. Whichever select is doing the narrowing wears it.
   */
  private mark(): void {
    const noun = this.resolveNoun();
    const narrowedFile = this.files.value !== SCOPE_ALL_FILES;
    const narrowedModule = this.modules.value !== SCOPE_ALL;
    this.files.classList.toggle("scope-narrowed", narrowedFile);
    this.modules.classList.toggle("scope-narrowed", narrowedModule);
    this.files.title = narrowedFile
      ? uiT("ui.vbide.scope.showingFileOnly", {
          noun,
          file: this.fileName() ?? uiT("ui.vbide.scope.oneFile"),
        })
      : uiT("ui.vbide.scope.showingAllFiles", { noun });
    this.modules.title = narrowedModule
      ? uiT("ui.vbide.scope.showingModuleOnly", {
          noun,
          module: this.moduleName() ?? uiT("ui.vbide.scope.oneModule"),
        })
      : uiT("ui.vbide.scope.showingAllModules", { noun });
  }

  /** True when a row with this module key, in this file, belongs in the current scope. */
  admits(key: string, file: string): boolean {
    if (this.files.value !== SCOPE_ALL_FILES && fileKey(file) !== this.files.value) {
      return false;
    }

    const module = this.modules.value;
    if (module === SCOPE_ALL) {
      return true;
    }

    if (module === SCOPE_CURRENT) {
      return this.currentKey !== null && key === this.currentKey;
    }

    return key === module;
  }

  /** True while every row shows - the pane is not narrowed at all. */
  showsEverything(): boolean {
    return this.files.value === SCOPE_ALL_FILES && this.modules.value === SCOPE_ALL;
  }

  /** Both choices in one string, for a caller's own "has anything changed" key. */
  stateKey(): string {
    return `${this.files.value}|${this.modules.value}`;
  }

  /** Which tier the scope is on, so a caller can target a run at the right thing. */
  scopeKind(): ScopeKind {
    if (this.modules.value === SCOPE_CURRENT) {
      return "current";
    }

    if (this.modules.value !== SCOPE_ALL) {
      return "module";
    }

    return this.files.value === SCOPE_ALL_FILES ? "all" : "file";
  }

  /**
   * What the scope is called, for the empty state and for a run target: the module's own name,
   * the file's name when only the file is narrowed, or null while the pane is unscoped.
   */
  scopeName(): string | null {
    switch (this.scopeKind()) {
      case "all":
        return null;
      case "file":
        return this.fileName();
      default:
        return this.moduleName();
    }
  }

  /**
   * The file the scope sits in: the chosen file, or the chosen module's own file, and null
   * while every file is showing. A run has to be told this, because a module name alone does
   * not say which file's copy to run.
   */
  scopeFile(): string | null {
    if (this.files.value !== SCOPE_ALL_FILES) {
      return this.fileName();
    }

    switch (this.scopeKind()) {
      case "current":
        return this.currentFile;
      case "module":
        return this.entries.find((entry) => entry.key === this.modules.value)?.file || null;
      default:
        return null;
    }
  }

  /** Back to everything, from the empty state's own way out. */
  reset(): void {
    this.files.value = SCOPE_ALL_FILES;
    this.buildModules(true);
    this.mark();
  }

  private fileName(): string | null {
    return this.known.find((file) => fileKey(file.name) === this.files.value)?.name ?? null;
  }

  private moduleName(): string | null {
    return this.modules.value === SCOPE_CURRENT
      ? this.currentName
      : (this.entries.find((entry) => entry.key === this.modules.value)?.name ?? null);
  }
}

function option(value: string, label: string): HTMLOptionElement {
  const made = document.createElement("option");
  made.value = value;
  made.textContent = label;
  return made;
}

/** The option value for a file. */
function fileKey(name: string): string {
  return `file:${name.toLowerCase()}`;
}
