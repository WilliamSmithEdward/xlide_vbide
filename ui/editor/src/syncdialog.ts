/*
 * Import and export, in one window.
 *
 * The companion editor spells this as three commands and a preview panel. Here it is one surface
 * with a direction on it, because the two directions ask the same questions, namely which folder, which
 * modules, and what happens to the ones only one side has, and answering them in two places is
 * how the two ends of a round trip drift apart.
 *
 * NOTHING IS DECIDED HERE. The host works out the plan and the host carries it out; this draws the
 * plan and sends back the rows that are ticked. The xlide api's `sync` route reaches the very same
 * call in the host, so a plan read by a harness is the plan drawn here, and Apply leaves the
 * project exactly where the api would have left it. That is the whole reason the dialog is thin.
 */

import { drawDiffRows, formatUnifiedDiff, type SyncDiffLine } from "./diffview.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import { isImeComposing, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import { sf, sfSlot } from "./sf.js";

interface SyncItem {
  id: string;
  module: string;
  kind: string;
  file: string;
  status: string;
  checked: boolean;
  detail: string;
  warning?: string;
  inProject: boolean;
  inFolder: boolean;
  cannotCreate: boolean;
  leftTitle: string;
  rightTitle: string;
  diff: SyncDiffLine[];
  diffWithHeaders: SyncDiffLine[];
  diskFolder?: string | null;
  annotatedFolder?: string | null;
  folderAnnotationMismatch?: boolean;
}

interface SyncPlan {
  direction: "export" | "import";
  project: string;
  projectId: string;
  folder: string;
  mode: string;
  folderLayout?: "folders" | "flat";
  items: SyncItem[];
  warnings: string[];
  error?: string;
}

/** How the host is reached. One function, because there is only one kind of request. */
export type SyncRequest = (
  args: Record<string, string>,
  body?: string,
) => Promise<Record<string, unknown>>;

/** The projects this session has open, and the one the developer is looking at. */
export interface OpenProjects {
  names: string[];
  current: string | null;
}

/**
 * The OPEN dialog, readable and drivable for the dev surface. Everything a driver does goes
 * through the dialog's own controls - the checkbox's change, the button's click, the input's
 * change event - so a driven Apply is the developer's Apply, which is the property module-sync
 * exists to prove and used to reach by document.querySelector from eight files away.
 */
export interface SyncDialogProbe {
  state(): {
    direction: string;
    folder: string;
    mode: string;
    folderLayout: string;
    busy: boolean;
    status: string;
    /** The project this dialog is acting on, and the ones it could be pointed at. */
    project: string;
    projects: string[];
    rows: { file: string; status: string; detail: string; ticked: boolean; actionable: boolean }[];
  };
  /** Presses a named control: apply, close, all, none, export, import. False when unknown. */
  press(control: string): boolean;
  /** Ticks or unticks a row by file name, through its checkbox. False when no such row. */
  tick(file: string, on: boolean): boolean;
  /** Types a folder path, through the input's own change event. */
  setFolder(path: string): void;
  /** Points the dialog at another open project, through the select's own change event. */
  chooseProject(name: string): boolean;
}

let liveDialog: SyncDialogProbe | null = null;

/** The open dialog's probe, or null when none is open. */
export const syncDialogProbe = (): SyncDialogProbe | null => liveDialog;

/** The word each status is drawn with, and the tone it is drawn in. */
const STATUS_TONE: Record<string, { labelKey: string; tone: string }> = {
  "will-create": { labelKey: "ui.vbide.sync.statusNew", tone: "create" },
  "will-write": { labelKey: "ui.vbide.sync.statusOverwrite", tone: "write" },
  "will-update": { labelKey: "ui.vbide.sync.statusUpdate", tone: "write" },
  "will-remove": { labelKey: "ui.vbide.sync.statusDelete", tone: "remove" },
  "skipping-import": { labelKey: "ui.vbide.sync.statusSkipped", tone: "muted" },
  "read-error": { labelKey: "ui.vbide.sync.statusUnreadable", tone: "error" },
  unchanged: { labelKey: "ui.vbide.sync.statusSame", tone: "muted" },
};

/**
 * Opens the dialog. One at a time: opening while open focuses the one that exists, the way the
 * settings card behaves.
 */
export function openSyncDialog(
  request: SyncRequest,
  closed: () => void,
  session: OpenProjects = { names: [], current: null },
): void {
  if (focusExistingModal("sync-backdrop", "#sync-folder")) {
    return;
  }

  let direction: "export" | "import" = "export";
  let folder = "";
  let folderLayout: "folders" | "flat" = "folders";
  let layoutTouched = false;
  /*
   * WHICH PROJECT, SENT WITH EVERY REQUEST.
   *
   * The dialog used to name none, and the host filled the gap with two different fallbacks: the
   * plan's identity from the SHOWN project and its modules from the editor's ACTIVE one. With two
   * projects open those are routinely different - measured 2026-08-21 with nothing contrived,
   * seconds after opening two fixtures side by side, a plan titled DebugFixture.xlsm whose rows
   * were TwinFixture's six modules. Applying it would have exported one project's modules into
   * the other's folder, or imported that folder over the other project's code.
   *
   * Naming it here closes the other half of that too: the plan on screen and the Apply that
   * carries it out cannot drift apart while the dialog is open, whatever the editor does behind
   * it. An empty string means the session offered nothing to choose from, and the host falls back
   * to the shown project exactly as before.
   */
  const validInitialProject = session.current
    ? session.names.find((name) => name.toLowerCase() === session.current!.toLowerCase())
    : undefined;
  let project = validInitialProject ?? session.names[0] ?? "";
  let plan: SyncPlan | null = null;
  let selectedId: string | null = null;
  let showHeaders = false;
  let busy = false;
  /** Something asked for a refresh while one was already running. */
  let wanted = false;
  const ticked = new Set<string>();

  let disposed = false;

  const { card, dismiss } = openModal({
    backdropId: "sync-backdrop",
    cardId: "sync-card",
    label: uiT("ui.vbide.toolbar.cmd.openSync"),
    closed: () => {
      disposed = true;
      liveDialog = null;
      closed();
    },
  });
  card.dataset.sf = sf("xl-sync-card");

  // ---- head -------------------------------------------------------------------------------
  const head = document.createElement("div");
  head.id = "sync-head";
  head.className = "modal-head";
  head.dataset.sf = sfSlot("xl-sync-card", "@head");

  const title = document.createElement("span");
  title.id = "sync-title";
  title.dataset.sf = sfSlot("xl-sync-card", "@title");
  title.textContent = uiT("ui.vbide.sync.title");

  const close = createModalCloseButton({
    id: "sync-close",
    onClose: () => dismiss(),
  });

  head.append(title, close);

  // ---- direction --------------------------------------------------------------------------
  const directions = document.createElement("div");
  directions.className = "sync-directions";
  directions.setAttribute("role", "radiogroup");
  directions.setAttribute("aria-label", uiT("ui.vbide.sync.directionAria"));

  const makeDirection = (
    value: "export" | "import",
    icon: string,
    label: string,
    hint: string,
  ): HTMLButtonElement => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "sync-direction";
    button.dataset.direction = value;
    button.setAttribute("role", "radio");

    const glyph = document.createElement("span");
    glyph.className = `codicon codicon-${icon}`;
    glyph.setAttribute("aria-hidden", "true");

    const text = document.createElement("span");
    text.className = "sync-direction-text";
    const strong = document.createElement("span");
    strong.className = "sync-direction-label";
    strong.textContent = label;
    const small = document.createElement("span");
    small.className = "sync-direction-hint";
    small.textContent = hint;
    text.append(strong, small);

    button.append(glyph, text);
    button.addEventListener("click", () => {
      if (direction !== value) {
        direction = value;
        selectedId = null;
        void refresh();
      }
    });
    return button;
  };

  const exportButton = makeDirection(
    "export",
    "export",
    uiT("ui.vbide.shell.scmExport"),
    uiT("ui.vbide.sync.exportHint"),
  );
  const importButton = makeDirection(
    "import",
    "cloud-download",
    uiT("ui.vbide.shell.scmImport"),
    uiT("ui.vbide.sync.importHint"),
  );
  directions.addEventListener("keydown", (event) => {
    if (event.key === "ArrowLeft" || event.key === "ArrowRight") {
      event.preventDefault();
      const next = direction === "export" ? importButton : exportButton;
      next.click();
      next.focus();
    }
  });
  directions.append(exportButton, importButton);

  // ---- folder -----------------------------------------------------------------------------
  // ---- project ----------------------------------------------------------------------------
  //
  // "Project", not "File", though a file is this product's word for a project everywhere else
  // (see scopeselect.ts). Here the rows below ARE files - the .bas and .cls on disk - and one
  // dialog cannot use the word for both without the reader having to work out which is meant.
  // Project is what VBA calls it, what the plan's own field is called, and what the tree holds.
  //
  // Hidden with one project open, the same rule the list panes' file select follows: a choice
  // between one thing and nothing is not a choice, and the title names it anyway.
  const projectRow = document.createElement("div");
  projectRow.className = "sync-row";
  projectRow.hidden = session.names.length < 2;

  const projectLabel = document.createElement("label");
  projectLabel.className = "sync-row-label";
  projectLabel.textContent = uiT("ui.vbide.refmap.project");
  projectLabel.htmlFor = "sync-project";

  const projectSelect = document.createElement("select");
  projectSelect.id = "sync-project";
  projectSelect.dataset.sf = sf("xl-select");
  projectSelect.className = "sync-mode";
  for (const name of session.names) {
    const option = document.createElement("option");
    option.value = name;
    option.textContent = name;
    projectSelect.appendChild(option);
  }
  if (project) {
    projectSelect.value = project;
  }

  // READ BACK, so the control and the value sent cannot disagree. Assigning a value the list does
  // not hold leaves a select showing its FIRST option and reports nothing - and then the dialog
  // would say one project on screen and name another in every request, which is the exact failure
  // this control was added to end.
  project = projectSelect.value;

  const projectHint = document.createElement("span");
  projectHint.className = "sync-row-hint";
  projectHint.textContent = uiT("ui.vbide.sync.projectHint");

  projectSelect.addEventListener("change", () => {
    project = projectSelect.value;

    // FORGOTTEN ON PURPOSE. Every project remembers its own folder, and carrying this one's over
    // would offer the new project the old one's folder as though it had chosen it - which is the
    // shape of the mistake this whole control exists to prevent. Cleared, the host answers with
    // what the newly chosen project remembers, and the plan puts it back in the box.
    folder = "";
    folderInput.value = "";
    layoutTouched = false;
    void refresh();
  });

  projectRow.append(projectLabel, projectSelect, projectHint);

  const folderRow = document.createElement("div");
  folderRow.className = "sync-row";

  const folderLabel = document.createElement("label");
  folderLabel.className = "sync-row-label";
  folderLabel.textContent = uiT("ui.vbide.sync.folderLabel");
  folderLabel.htmlFor = "sync-folder";

  const folderInput = document.createElement("input");
  folderInput.id = "sync-folder";
  folderInput.type = "text";
  folderInput.className = "sync-folder";
  folderInput.spellcheck = false;
  folderInput.placeholder = uiT("ui.vbide.sync.folderPlaceholder");
  folderInput.addEventListener("change", () => {
    folder = folderInput.value.trim();
    void refresh();
  });
  folderInput.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Enter") {
      event.preventDefault();
      folder = folderInput.value.trim();
      void refresh();
    }
  });

  const browse = document.createElement("button");
  browse.type = "button";
  browse.className = "sync-button";
  browse.textContent = uiT("ui.vbide.sync.browse");
  browse.addEventListener("click", () => void chooseFolder());

  folderRow.append(folderLabel, folderInput, browse);

  // ---- mode -------------------------------------------------------------------------------
  const modeRow = document.createElement("div");
  modeRow.className = "sync-row";

  const modeLabel = document.createElement("label");
  modeLabel.className = "sync-row-label";
  modeLabel.textContent = uiT("ui.vbide.sync.missingLabel");
  modeLabel.htmlFor = "sync-mode";

  const modeSelect = document.createElement("select");
  modeSelect.id = "sync-mode";
  modeSelect.dataset.sf = sf("xl-select");
  modeSelect.className = "sync-mode";

  /*
   * THE CHOSEN MODE, REMEMBERED, BECAUSE THE CONTROL CANNOT REMEMBER IT ITSELF.
   *
   * Each direction has its own two options, so drawDirection rebuilds the list every time it runs
   * - and it runs at the top of every refresh. replaceChildren threw the selection away, and the
   * request four lines later read `modeSelect.value` back off the rebuilt list: the first option.
   *
   * So choosing "Delete them" did nothing at all. The plan was asked for with the keeping mode
   * every time, the dropdown snapped back on its own, and the row that would have offered the
   * delete never appeared. Measured 2026-08-09: set to trueUp, dispatch change, read back
   * exportAll, synchronously. The api was never affected, which is why nothing caught it: a caller
   * passes the mode as an argument and never touches this control.
   *
   * Kept per direction rather than as one value, because trueUp means nothing to an import.
   */
  const modeFor: Record<"export" | "import", string> = {
    export: "exportAll",
    import: "updateOnly",
  };

  modeSelect.addEventListener("change", () => {
    modeFor[direction] = modeSelect.value;

    // The sentence beside it follows the choice immediately, rather than waiting for the plan to
    // come back: a hint that lags the control it explains is the confusion this replaced.
    drawModeHint();
    void refresh();
  });

  const modeHint = document.createElement("span");
  modeHint.className = "sync-row-hint";

  modeRow.append(modeLabel, modeSelect, modeHint);

  // ---- folder layout (#347) ---------------------------------------------------------------
  const layoutRow = document.createElement("div");
  layoutRow.className = "sync-row";

  const layoutLabel = document.createElement("label");
  layoutLabel.className = "sync-row-label";
  layoutLabel.textContent = uiT("ui.vbide.sync.layoutLabel");
  layoutLabel.htmlFor = "sync-layout";

  const layoutSelect = document.createElement("select");
  layoutSelect.id = "sync-layout";
  layoutSelect.dataset.sf = sf("xl-select");
  layoutSelect.className = "sync-mode";
  for (const choice of [
    { value: "folders", label: uiT("ui.vbide.sync.layoutFolders") },
    { value: "flat", label: uiT("ui.vbide.sync.layoutFlat") },
  ]) {
    const option = document.createElement("option");
    option.value = choice.value;
    option.textContent = choice.label;
    layoutSelect.appendChild(option);
  }
  layoutSelect.value = folderLayout;

  const layoutHint = document.createElement("span");
  layoutHint.className = "sync-row-hint";

  const drawLayoutHint = (): void => {
    layoutHint.textContent =
      layoutSelect.value === "flat"
        ? uiT("ui.vbide.sync.layoutFlatHint")
        : uiT("ui.vbide.sync.layoutFoldersHint");
  };
  drawLayoutHint();

  layoutSelect.addEventListener("change", () => {
    folderLayout = layoutSelect.value === "flat" ? "flat" : "folders";
    layoutTouched = true;
    drawLayoutHint();
    void refresh();
  });

  layoutRow.append(layoutLabel, layoutSelect, layoutHint);

  // ---- list and diff ----------------------------------------------------------------------
  const body = document.createElement("div");
  body.id = "sync-body";

  const listSide = document.createElement("div");
  listSide.id = "sync-list-side";

  const listHead = document.createElement("div");
  listHead.className = "sync-list-head";

  const filterInput = document.createElement("input");
  filterInput.id = "sync-filter";
  filterInput.type = "search";
  filterInput.className = "modal-text-input";
  filterInput.placeholder = uiT("ui.vbide.explorer.filterPlaceholder");
  filterInput.setAttribute("aria-label", uiT("ui.vbide.sync.filterAria"));
  filterInput.dataset.escapeClear = "true";

  const visibleItems = (): SyncItem[] => {
    const needle = filterInput.value.trim().toLowerCase();
    const all = plan?.items ?? [];
    if (needle.length === 0) {
      return all;
    }
    return all.filter(
      (item) =>
        item.module.toLowerCase().includes(needle) ||
        item.file.toLowerCase().includes(needle) ||
        item.status.toLowerCase().includes(needle) ||
        item.detail.toLowerCase().includes(needle) ||
        localizeHostMessage(item.detail, uiT).toLowerCase().includes(needle),
    );
  };

  const selectAll = document.createElement("button");
  selectAll.type = "button";
  selectAll.className = "sync-link";
  selectAll.textContent = uiT("ui.vbide.settings.cat.all");
  selectAll.addEventListener("click", () => {
    for (const item of visibleItems()) {
      if (actionable(item)) {
        ticked.add(item.id);
      }
    }

    drawList();
  });

  const selectNone = document.createElement("button");
  selectNone.type = "button";
  selectNone.className = "sync-link";
  selectNone.textContent = uiT("ui.vbide.sync.none");
  selectNone.addEventListener("click", () => {
    for (const item of visibleItems()) {
      ticked.delete(item.id);
    }
    drawList();
  });

  const counts = document.createElement("span");
  counts.className = "sync-counts";

  listHead.append(counts, selectAll, selectNone);

  filterInput.addEventListener("input", () => drawList());
  filterInput.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape" && filterInput.value.length > 0) {
      event.preventDefault();
      filterInput.value = "";
      drawList();
    } else if (event.key === "ArrowDown") {
      event.preventDefault();
      list.focus();
    }
  });

  const list = document.createElement("div");
  list.id = "sync-list";
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", uiT("ui.vbide.sync.modulesAria"));

  // A LISTBOX HAS TO BEHAVE LIKE ONE.
  //
  // The rows were drawn with role="option" inside role="listbox" and none of the behaviour that
  // role promises: nothing here could be reached, moved through or chosen without a mouse, and
  // anything reading the page aloud was told it was a listbox regardless. Declaring the role and
  // not the behaviour is worse than declaring neither, because it announces something untrue
  // (2026-08-09).
  //
  // Focus stays on the LIST and the current row is named by aria-activedescendant, which is the
  // pattern for a list whose rows also carry a checkbox: the tick is a Tab stop in its own right,
  // so the rows must not compete for the same stops.
  list.tabIndex = 0;
  list.addEventListener("keydown", (event) => {
    // The list's own keys only. A key pressed on a row's checkbox bubbles up to here, and Space
    // there ticked the SELECTED row instead of the one the checkbox belongs to.
    if (event.target !== list) {
      return;
    }

    const items = visibleItems();
    if (items.length === 0) {
      return;
    }

    const found = items.findIndex((item) => item.id === selectedId);

    if (event.key === " ") {
      // Space ticks the current row, the way it ticks a focused checkbox.
      const item = found >= 0 ? items[found] : undefined;
      if (item && actionable(item)) {
        event.preventDefault();
        if (ticked.has(item.id)) {
          ticked.delete(item.id);
        } else {
          ticked.add(item.id);
        }

        drawList();
      }

      return;
    }

    const next =
      event.key === "ArrowDown"
        ? found < 0
          ? 0
          : Math.min(items.length - 1, found + 1)
        : event.key === "ArrowUp"
          ? found < 0
            ? items.length - 1
            : Math.max(0, found - 1)
          : event.key === "Home"
            ? 0
            : event.key === "End"
              ? items.length - 1
              : -1;

    if (next < 0) {
      return;
    }

    event.preventDefault();
    if (items[next] && items[next].id !== selectedId) {
      selectedId = items[next].id;
      updateSelection(items);
      drawDiff();
    }
  });

  listSide.append(filterInput, listHead, list);

  const diffSide = document.createElement("div");
  diffSide.id = "sync-diff-side";

  const diffHead = document.createElement("div");
  diffHead.className = "sync-diff-head";

  const leftTitle = document.createElement("span");
  leftTitle.className = "sync-diff-title";
  const rightTitle = document.createElement("span");
  rightTitle.className = "sync-diff-title";

  const headerToggle = document.createElement("label");
  headerToggle.className = "sync-header-toggle";
  const headerCheck = document.createElement("input");
  headerCheck.type = "checkbox";
  headerCheck.addEventListener("change", () => {
    showHeaders = headerCheck.checked;
    drawDiff();
  });
  const headerText = document.createElement("span");
  headerText.textContent = uiT("ui.vbide.sync.attributes");
  headerToggle.append(headerCheck, headerText);
  headerToggle.title = uiT("ui.vbide.sync.attributesTooltip");

  const copyDiffBtn = document.createElement("button");
  copyDiffBtn.type = "button";
  copyDiffBtn.dataset.sf = sf("xl-icon-btn");
  copyDiffBtn.className = "sync-copy-diff";
  copyDiffBtn.title = uiT("ui.vbide.sync.copyUnifiedDiff");
  copyDiffBtn.setAttribute("aria-label", uiT("ui.vbide.sync.copyUnifiedDiff"));
  copyDiffBtn.innerHTML = '<span class="codicon codicon-copy" aria-hidden="true"></span>';
  copyDiffBtn.disabled = true;
  copyDiffBtn.addEventListener("click", () => {
    const item = (plan?.items ?? []).find((candidate) => candidate.id === selectedId);
    if (!item) {
      return;
    }
    const lines = showHeaders ? item.diffWithHeaders : item.diff;
    if (lines.length > 0) {
      void navigator.clipboard?.writeText(formatUnifiedDiff(item.file, lines)).catch(() => {});
    }
  });

  diffHead.append(leftTitle, rightTitle, headerToggle, copyDiffBtn);

  const diff = document.createElement("div");
  diff.id = "sync-diff";

  diffSide.append(diffHead, diff);
  body.append(listSide, diffSide);

  // ---- foot -------------------------------------------------------------------------------
  const foot = document.createElement("div");
  foot.id = "sync-foot";

  const status = document.createElement("div");
  status.id = "sync-status";
  status.setAttribute("role", "status");

  const cancel = document.createElement("button");
  cancel.type = "button";
  cancel.className = "sync-button";
  cancel.textContent = uiT("ui.vbide.tabs.menuClose");
  cancel.addEventListener("click", () => dismiss());

  const apply = document.createElement("button");
  apply.type = "button";
  apply.className = "sync-button sync-primary";
  apply.textContent = uiT("ui.vbide.sync.apply");
  apply.addEventListener("click", () => void applyPlan());

  foot.append(status, cancel, apply);

  card.append(head, directions, projectRow, folderRow, modeRow, layoutRow, body, foot);

  // ---- behaviour --------------------------------------------------------------------------
  const actionable = (item: SyncItem): boolean =>
    item.status !== "unchanged" &&
    item.status !== "skipping-import" &&
    item.status !== "read-error";

  const say = (text: string, tone: "" | "error" | "good" = ""): void => {
    status.textContent = text;
    status.dataset.tone = tone;
  };

  function drawDirection(): void {
    for (const button of [exportButton, importButton]) {
      const active = button.dataset.direction === direction;
      button.classList.toggle("active", active);
      button.setAttribute("aria-checked", String(active));
    }

    modeSelect.replaceChildren();
    const choices =
      direction === "export"
        ? [
            { value: "exportAll", label: uiT("ui.vbide.sync.modeKeep") },
            { value: "trueUp", label: uiT("ui.vbide.sync.modeDelete") },
          ]
        : [
            { value: "updateOnly", label: uiT("ui.vbide.sync.modeKeep") },
            { value: "trueUpStandardClass", label: uiT("ui.vbide.sync.modeDelete") },
          ];

    for (const choice of choices) {
      const option = document.createElement("option");
      option.value = choice.value;
      option.textContent = choice.label;
      modeSelect.appendChild(option);
    }

    // Put the choice back on the list that was just rebuilt under it.
    modeSelect.value = modeFor[direction];

    // PLURAL, because this is a rule about a class of things and not about one file. "A file with
    // no module" reads as though the dialog has one in mind and is asking what to do with it.
    modeLabel.textContent =
      direction === "export"
        ? uiT("ui.vbide.sync.filesWithNoModule")
        : uiT("ui.vbide.sync.modulesWithNoFile");

    drawModeHint();
  }

  /**
   * What the CHOSEN option does, in the present tense.
   *
   * This said "Deleting makes the folder match the project exactly" whatever was selected, so a
   * reader who had chosen to keep their files was being told about deleting, next to a control
   * that said Keep. The one sentence beside a choice has to be about the choice that is made, or
   * it reads as a warning about what is happening rather than a note about what is not.
   */
  function drawModeHint(): void {
    const deleting = modeSelect.value === "trueUp" || modeSelect.value === "trueUpStandardClass";

    modeHint.textContent =
      direction === "export"
        ? deleting
          ? uiT("ui.vbide.sync.hintExportDelete")
          : uiT("ui.vbide.sync.hintExportKeep")
        : deleting
          ? uiT("ui.vbide.sync.hintImportDelete")
          : uiT("ui.vbide.sync.hintImportKeep");
  }

  function drawList(): void {
    const scrollTop = list.scrollTop;
    const fragment = document.createDocumentFragment();

    const allItems = plan?.items ?? [];
    const items = visibleItems();
    if (allItems.length === 0) {
      const empty = document.createElement("div");
      empty.className = "sync-empty";
      empty.textContent =
        direction === "export"
          ? uiT("ui.vbide.sync.emptyExport")
          : uiT("ui.vbide.sync.emptyImport");
      fragment.appendChild(empty);
    } else if (items.length === 0) {
      const empty = document.createElement("div");
      empty.className = "sync-empty";
      empty.textContent = uiT("ui.vbide.explorer.noMatches", { query: filterInput.value.trim() });
      fragment.appendChild(empty);
    }

    items.forEach((item, index) => {
      const row = document.createElement("div");
      row.dataset.sf = sf("xl-list-row");
      row.className = "sync-item";
      row.dataset.id = item.id;
      row.id = `sync-row-${index}`;
      row.setAttribute("role", "option");
      row.setAttribute("aria-selected", String(item.id === selectedId));
      row.classList.toggle("selected", item.id === selectedId);

      const localizedDetail = localizeHostMessage(item.detail, uiT);
      const tick = document.createElement("input");
      tick.type = "checkbox";
      tick.className = "sync-tick";
      tick.checked = ticked.has(item.id);
      tick.disabled = !actionable(item);
      tick.setAttribute("aria-label", `${localizedDetail}: ${item.file}`);
      tick.addEventListener("click", (event) => event.stopPropagation());
      tick.addEventListener("change", () => {
        if (tick.checked) {
          ticked.add(item.id);
        } else {
          ticked.delete(item.id);
        }

        drawCounts();
      });

      const text = document.createElement("div");
      text.className = "sync-item-text";

      const name = document.createElement("span");
      name.className = "sync-item-name";
      name.textContent = item.file;

      const detail = document.createElement("span");
      detail.className = "sync-item-detail";
      detail.textContent = localizedDetail;

      text.append(name, detail);

      const chip = document.createElement("span");
      const tone = STATUS_TONE[item.status];
      chip.className = "sync-chip";
      chip.dataset.tone = tone?.tone ?? "muted";
      chip.textContent = tone ? uiT(tone.labelKey) : item.status;

      row.append(tick, text, chip);

      if (item.warning) {
        const warn = document.createElement("span");
        warn.className = "codicon codicon-warning sync-item-warning";
        warn.title = localizeHostMessage(item.warning, uiT);
        row.appendChild(warn);
      }

      row.addEventListener("click", () => {
        if (selectedId === item.id) {
          return;
        }
        selectedId = item.id;
        updateSelection(items);
        drawDiff();
      });

      fragment.appendChild(row);
    });

    list.replaceChildren(fragment);
    if (scrollTop !== 0) {
      list.scrollTop = scrollTop;
    }

    updateSelection(items);
    drawCounts();
  }

  function updateSelection(items: SyncItem[]): void {
    let activeIndex = -1;
    const rows = list.children;
    for (let i = 0; i < items.length && i < rows.length; i++) {
      const row = rows[i] as HTMLElement;
      const isSelected = items[i]!.id === selectedId;
      row.classList.toggle("selected", isSelected);
      row.setAttribute("aria-selected", isSelected ? "true" : "false");
      if (isSelected) {
        activeIndex = i;
      }
    }
    if (activeIndex >= 0) {
      list.setAttribute("aria-activedescendant", `sync-row-${activeIndex}`);
      rows[activeIndex]?.scrollIntoView({ block: "nearest" });
    } else {
      list.removeAttribute("aria-activedescendant");
    }
  }

  function drawCounts(): void {
    const allItems = plan?.items ?? [];
    const shown = visibleItems();
    const willAct = allItems.filter((item) => ticked.has(item.id)).length;
    counts.textContent =
      shown.length !== allItems.length
        ? uiT("ui.vbide.sync.countsFiltered", {
            shown: shown.length,
            total: allItems.length,
            selected: willAct,
          })
        : allItems.length === 1
          ? uiT("ui.vbide.sync.countsOne", { selected: willAct })
          : uiT("ui.vbide.sync.countsMany", { total: allItems.length, selected: willAct });
    apply.disabled = busy || willAct === 0;
  }

  function drawDiff(): void {
    diff.replaceChildren();

    const item = (plan?.items ?? []).find((candidate) => candidate.id === selectedId);
    if (!item) {
      leftTitle.textContent = "";
      rightTitle.textContent = "";
      copyDiffBtn.disabled = true;
      const hint = document.createElement("div");
      hint.className = "sync-empty";
      hint.textContent = uiT("ui.vbide.sync.chooseModuleHint");
      diff.appendChild(hint);
      return;
    }

    leftTitle.textContent = localizeHostMessage(item.leftTitle, uiT);
    rightTitle.textContent = localizeHostMessage(item.rightTitle, uiT);

    const lines = showHeaders ? item.diffWithHeaders : item.diff;
    copyDiffBtn.disabled = lines.length === 0;
    if (lines.length === 0) {
      const hint = document.createElement("div");
      hint.className = "sync-empty";
      hint.textContent = uiT("ui.vbide.sync.nothingEitherSide");
      diff.appendChild(hint);
      return;
    }

    // Drawn by the shared renderer, which the Changes pane uses too: one idea of what a removed
    // line looks like, in one place.
    drawDiffRows(diff, lines, "sync", (raw) => localizeHostMessage(raw, uiT));
  }

  function drawWarnings(): void {
    const warnings = plan?.warnings ?? [];
    if (warnings.length > 0) {
      say(warnings.map((w) => localizeHostMessage(w, uiT)).join("  "), "error");
    }
  }

  function setApplyingControls(locked: boolean): void {
    exportButton.disabled = locked;
    importButton.disabled = locked;
    projectSelect.disabled = locked;
    folderInput.disabled = locked;
    browse.disabled = locked;
    modeSelect.disabled = locked;
    layoutSelect.disabled = locked;
    selectAll.disabled = locked;
    selectNone.disabled = locked;
  }

  async function refresh(): Promise<boolean> {
    drawDirection();

    // A REFRESH ASKED FOR WHILE ONE IS IN FLIGHT IS REMEMBERED, NOT DROPPED.
    //
    // This used to return here, which reads as harmless and is not: pressing Import while the
    // export plan is still being worked out changed the direction, threw the refresh away, and
    // left the export's rows on screen under the Import heading. The developer is then looking at
    // a list that does not match the direction they chose, and Apply would do what the list says.
    //
    // Only ever one pending: what matters is that the LAST thing asked for is what ends up drawn,
    // not that every intermediate state is rendered on the way.
    if (busy) {
      wanted = true;
      return true;
    }

    busy = true;
    wanted = false;
    apply.disabled = true;
    say(uiT("ui.vbide.sync.planning"));

    let answer: Record<string, unknown>;
    try {
      answer = await request({
        direction,
        ...(project ? { project } : {}),
        ...(folder ? { folder } : {}),
        mode: modeSelect.value,
        ...(layoutTouched ? { folderLayout } : {}),
      });
    } catch (error) {
      answer = { error: error instanceof Error ? error.message : String(error) };
    } finally {
      busy = false;
    }

    if (disposed) {
      return false;
    }

    // AN ANSWER TO A QUESTION THAT HAS SINCE CHANGED IS NOT APPLIED. It names the folder it was
    // planned against, and adopting that put the old project's folder back in the box after a
    // project change had cleared it on purpose: the queued refresh then planned the new project
    // against the old one's files, and Apply would have written or deleted them.
    if (wanted) {
      wanted = false;
      return await refresh();
    }

    if (typeof answer.error === "string") {
      plan = null;
      ticked.clear();
      selectedId = null;
      // No plan, so no project's name over the empty list: the last plan's stayed in the title
      // after a change of project whose own plan failed.
      title.textContent = uiT("ui.vbide.sync.title");
      drawList();
      drawDiff();
      say(localizeHostMessage(answer.error, uiT), "error");
      return false;
    }

    plan = answer as unknown as SyncPlan;
    folder = plan.folder;
    folderInput.value = plan.folder;
    if (plan.folderLayout === "flat" || plan.folderLayout === "folders") {
      folderLayout = plan.folderLayout;
      layoutSelect.value = folderLayout;
      drawLayoutHint();
    }
    title.textContent = uiT("ui.vbide.sync.titleProject", { project: plan.project });

    // The plan's own ticks are the starting point, and they are re-read on every refresh: a row
    // that has become "unchanged" since the last look should not stay ticked from before.
    ticked.clear();
    for (const item of plan.items) {
      if (item.checked) {
        ticked.add(item.id);
      }
    }

    if (!plan.items.some((item) => item.id === selectedId)) {
      selectedId = plan.items[0]?.id ?? null;
    }

    drawList();
    drawDiff();

    const willAct = plan.items.filter((item) => ticked.has(item.id)).length;
    say(
      willAct === 0
        ? uiT("ui.vbide.sync.everythingMatches")
        : uiT("ui.vbide.sync.wouldChange", { count: willAct, total: plan.items.length }),
    );
    drawWarnings();

    if (wanted) {
      wanted = false;
      return await refresh();
    }
    return true;
  }

  async function chooseFolder(): Promise<void> {
    if (busy || disposed) {
      return;
    }
    const askedProject = project;
    const previousStatus = status.textContent ?? "";
    const previousTone = (status.dataset.tone as "" | "error" | "good" | undefined) ?? "";
    const waitingMsg = uiT("ui.vbide.sync.waitingFolder");
    busy = true;
    apply.disabled = true;
    setApplyingControls(true);
    say(waitingMsg);
    let answer: Record<string, unknown>;
    try {
      answer = await request({ action: "browse", direction, ...(folder ? { folder } : {}) });
    } catch (error) {
      if (!disposed) {
        say(error instanceof Error ? error.message : String(error), "error");
        apply.disabled = !plan || ticked.size === 0;
      }
      return;
    } finally {
      busy = false;
      setApplyingControls(false);
    }

    if (disposed) {
      return;
    }

    if (project !== askedProject) {
      if (wanted) {
        wanted = false;
        await refresh();
      } else {
        apply.disabled = !plan || ticked.size === 0;
      }
      return;
    }

    if (typeof answer.error === "string") {
      say(localizeHostMessage(answer.error, uiT), "error");
      apply.disabled = !plan || ticked.size === 0;
    } else if (typeof answer.folder === "string" && answer.folder.length > 0) {
      folder = answer.folder;
      folderInput.value = folder;
      await refresh();
    } else if (wanted) {
      wanted = false;
      await refresh();
    } else {
      apply.disabled = !plan || ticked.size === 0;
      if (status.textContent === waitingMsg) {
        say(previousStatus, previousTone);
      }
    }
  }

  function promptFolderMismatch(mismatched: SyncItem[]): Promise<"adjust" | "keep" | "cancel"> {
    return new Promise((resolve) => {
      let settled = false;
      const finish = (choice: "adjust" | "keep" | "cancel"): void => {
        if (settled) {
          return;
        }
        settled = true;
        dismissPrompt();
        resolve(choice);
      };

      const { card: promptCard, dismiss: dismissPrompt } = openModal({
        backdropId: "sync-folder-mismatch-backdrop",
        cardId: "sync-folder-mismatch-card",
        role: "alertdialog",
        label: uiT("ui.vbide.sync.mismatchDialogLabel"),
        closed: () => {
          if (!settled) {
            settled = true;
            resolve("cancel");
          }
        },
      });

      const heading = document.createElement("div");
      heading.className = "sync-mismatch-title";
      heading.textContent = uiT("ui.vbide.sync.mismatchTitle");

      const summary = document.createElement("div");
      summary.className = "sync-mismatch-body";
      summary.textContent =
        mismatched.length === 1
          ? uiT("ui.vbide.sync.mismatchSummaryOne")
          : uiT("ui.vbide.sync.mismatchSummaryMany", { count: mismatched.length });

      const examples = document.createElement("ul");
      examples.className = "sync-mismatch-list";
      for (const item of mismatched.slice(0, 5)) {
        const li = document.createElement("li");
        const disk = item.diskFolder ?? uiT("ui.vbide.sync.mismatchRoot");
        const ann = item.annotatedFolder ?? uiT("ui.vbide.sync.mismatchNone");
        li.textContent = uiT("ui.vbide.sync.mismatchItem", {
          module: item.module,
          disk,
          annotation: ann,
        });
        examples.appendChild(li);
      }
      if (mismatched.length > 5) {
        const more = document.createElement("li");
        more.textContent = uiT("ui.vbide.sync.mismatchMore", { count: mismatched.length - 5 });
        examples.appendChild(more);
      }

      const actions = document.createElement("div");
      actions.className = "sync-mismatch-actions";

      const cancelBtn = document.createElement("button");
      cancelBtn.type = "button";
      cancelBtn.className = "sync-button";
      cancelBtn.textContent = uiT("ui.vbide.common.cancel");
      cancelBtn.addEventListener("click", () => finish("cancel"));

      const keepBtn = document.createElement("button");
      keepBtn.type = "button";
      keepBtn.className = "sync-button";
      keepBtn.textContent = uiT("ui.vbide.sync.mismatchKeep");
      keepBtn.addEventListener("click", () => finish("keep"));

      const adjustBtn = document.createElement("button");
      adjustBtn.type = "button";
      adjustBtn.className = "sync-button sync-primary";
      adjustBtn.textContent = uiT("ui.vbide.sync.mismatchAdjust");
      adjustBtn.addEventListener("click", () => finish("adjust"));

      actions.append(cancelBtn, keepBtn, adjustBtn);
      promptCard.append(heading, summary, examples, actions);
      adjustBtn.focus();
    });
  }

  let prompting = false;

  async function applyPlan(): Promise<void> {
    if (busy || prompting || disposed || !plan || ticked.size === 0) {
      return;
    }

    let adjustFolder: "adjust" | "keep" | undefined;
    if (direction === "import" && folderLayout === "folders") {
      const mismatched = (plan?.items ?? []).filter(
        (item) => ticked.has(item.id) && item.folderAnnotationMismatch === true,
      );
      if (mismatched.length > 0) {
        prompting = true;
        let choice: "adjust" | "keep" | "cancel";
        try {
          choice = await promptFolderMismatch(mismatched);
        } finally {
          prompting = false;
        }
        if (choice === "cancel" || busy || disposed || !plan || ticked.size === 0) {
          return;
        }
        adjustFolder = choice;
      }
    }

    busy = true;
    apply.disabled = true;
    setApplyingControls(true);
    say(
      direction === "export"
        ? uiT("ui.vbide.sync.writingFolder")
        : uiT("ui.vbide.sync.writingProject"),
    );

    let answer: Record<string, unknown>;
    try {
      answer = await request(
        // The SAME project the plan above was read for. Without it the apply resolved itself
        // all over again, so a plan drawn for one project could be carried out against another.
        {
          action: "apply",
          direction,
          ...(project ? { project } : {}),
          folder,
          mode: modeSelect.value,
          folderLayout,
          ...(adjustFolder ? { adjustFolder } : {}),
        },
        [...ticked].join("\n"),
      );
    } catch (error) {
      answer = { error: error instanceof Error ? error.message : String(error) };
    } finally {
      busy = false;
      setApplyingControls(false);
    }

    if (disposed) {
      return;
    }

    if (typeof answer.error === "string") {
      if (wanted) {
        wanted = false;
        await refresh();
      } else {
        apply.disabled = ticked.size === 0;
      }
      if (!disposed) {
        say(localizeHostMessage(answer.error, uiT), "error");
      }
      return;
    }

    const failed = ((answer.failed as string[] | undefined) ?? []).map((entry) =>
      localizeHostMessage(entry, uiT),
    );
    const summary = localizeHostMessage(String(answer.summary ?? ""), uiT);

    // Straight back to a fresh plan, which is the honest confirmation: everything that was applied
    // now reads as "same", and anything that did not is still sitting there saying so.
    wanted = false;
    const refreshedOk = await refresh();
    if (!disposed) {
      if (!refreshedOk) {
        // Keep the post-apply refresh error visible rather than overwriting it with "good".
      } else if (failed.length > 0) {
        say(`${summary}: ${failed.join("; ")}`, "error");
      } else if (plan && plan.warnings.length > 0) {
        const warnings = plan.warnings.map((w) => localizeHostMessage(w, uiT));
        say(`${summary} (${warnings.join("; ")})`, "good");
      } else {
        say(summary, "good");
      }
    }
  }

  // Registered for the dev surface the moment the controls exist, cleared by dismiss. Every
  // probe action lands on a control's own handler, so what a driver does IS what a click does.
  liveDialog = {
    state: () => ({
      direction,
      folder: folderInput.value,
      mode: modeSelect.value,
      folderLayout: layoutSelect.value,
      busy,
      status: status.textContent ?? "",
      project: projectSelect.value,
      projects: [...projectSelect.options].map((one) => one.value),
      rows: (plan?.items ?? []).map((item) => ({
        file: item.file,
        status: item.status,
        detail: item.detail,
        ticked: ticked.has(item.id),
        actionable: actionable(item),
      })),
    }),
    press: (control) => {
      const button =
        control === "apply"
          ? apply
          : control === "close"
            ? close
            : control === "all"
              ? selectAll
              : control === "none"
                ? selectNone
                : control === "export"
                  ? exportButton
                  : control === "import"
                    ? importButton
                    : null;
      button?.click();
      return button !== null;
    },
    tick: (file, on) => {
      const item = (plan?.items ?? []).find((one) => one.file === file);
      if (!item) {
        return false;
      }

      const box = list.querySelector<HTMLInputElement>(
        `[data-id="${CSS.escape(item.id)}"] .sync-tick`,
      );
      if (!box) {
        return false;
      }

      if (box.checked !== on) {
        box.click();
      }

      return true;
    },
    chooseProject: (name) => {
      const option = [...projectSelect.options].find((one) => one.value === name);
      if (!option) {
        return false;
      }
      projectSelect.value = name;
      projectSelect.dispatchEvent(new Event("change"));
      return true;
    },
    setFolder: (path) => {
      folderInput.value = path;
      folderInput.dispatchEvent(new Event("change"));
    },
  };

  drawDirection();
  drawList();
  drawDiff();
  void refresh();
  folderInput.focus();
}
