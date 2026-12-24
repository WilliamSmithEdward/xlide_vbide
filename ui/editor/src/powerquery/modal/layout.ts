import { TEMPLATES } from "./dialogs.js";
import type { ModalDomRefs } from "./types.js";

export interface ModalLayoutCallbacks {
  readonly initialInspectorTab: "steps" | "lineage";
  readonly initialInspectorOpen: boolean;
  readonly onWorkbookChange: (project: string) => void;
  readonly onCreateTemplate: (templateId: string) => void;
  readonly onOpenDbWizard: () => void;
  readonly onRefreshAll: () => void;
  readonly onReload: () => void;
  readonly onToggleInspector: () => void;
  readonly onToggleMaximize: () => void;
  readonly onClose: () => void;
  readonly onToggleGrouped: () => boolean;
  readonly onFilterChange: (text: string) => void;
  readonly onDuplicate: () => void;
  readonly onCopyM: () => void;
  readonly onDelete: () => void;
  readonly onNameInput: (trimmed: string) => void;
  readonly onDescInput: (value: string) => void;
  readonly onApply: () => void;
  readonly onDiscard: () => void;
  readonly onFormat: () => void;
  readonly onRefreshQuery: () => void;
  readonly onOpenCodeTab: () => void;
  readonly onSelectInspectorTab: (tab: "steps" | "lineage") => void;
  readonly previewRoot: HTMLElement;
}

export function buildPowerQueryModalLayout(
  card: HTMLElement,
  cb: ModalLayoutCallbacks,
): ModalDomRefs {
  // --- Header ---
  const head = document.createElement("div");
  head.className = "modal-head pq-modal-head";
  head.dataset.sf = "@pq-head";

  const titleWrap = document.createElement("div");
  titleWrap.className = "pq-modal-title-wrap";
  const dbIcon = document.createElement("span");
  dbIcon.className = "codicon codicon-database";
  const titleEl = document.createElement("h2");
  titleEl.className = "modal-title";
  titleEl.textContent = "Power Query Explorer & Editor";

  const wbSelect = document.createElement("select");
  wbSelect.className = "pq-wb-select";
  wbSelect.setAttribute("aria-label", "Workbook");
  wbSelect.addEventListener("change", () => cb.onWorkbookChange(wbSelect.value));

  const fastCombineBadge = document.createElement("span");
  fastCombineBadge.className = "pq-pill accent";
  fastCombineBadge.textContent = "Fast Combine";
  fastCombineBadge.hidden = true;

  titleWrap.append(dbIcon, titleEl, wbSelect, fastCombineBadge);

  const headActions = document.createElement("div");
  headActions.className = "pq-modal-head-actions";

  const templateSelect = document.createElement("select");
  templateSelect.className = "pq-template-select";
  templateSelect.setAttribute("aria-label", "New query template");
  for (const tpl of TEMPLATES) {
    const opt = document.createElement("option");
    opt.value = tpl.id;
    opt.textContent = `+ ${tpl.label}`;
    templateSelect.appendChild(opt);
  }

  const newBtn = document.createElement("button");
  newBtn.type = "button";
  newBtn.className = "modal-button primary";
  newBtn.textContent = "Create";
  newBtn.addEventListener("click", () => cb.onCreateTemplate(templateSelect.value));

  const dbWizardBtn = document.createElement("button");
  dbWizardBtn.type = "button";
  dbWizardBtn.className = "modal-button";
  dbWizardBtn.textContent = "+ Database";
  dbWizardBtn.title =
    "Create a Power Query from SQL Server, SQLite, ODBC, OLE DB, Access, PostgreSQL, MySQL, or Oracle";
  dbWizardBtn.addEventListener("click", () => cb.onOpenDbWizard());

  const refreshAllBtn = document.createElement("button");
  refreshAllBtn.type = "button";
  refreshAllBtn.className = "modal-button";
  refreshAllBtn.textContent = "Refresh All";
  refreshAllBtn.title = "Trigger Workbook.RefreshAll in Excel";
  refreshAllBtn.addEventListener("click", () => cb.onRefreshAll());

  const syncBtn = document.createElement("button");
  syncBtn.type = "button";
  syncBtn.className = "modal-button";
  syncBtn.textContent = "Reload";
  syncBtn.title = "Re-read Workbook.Queries from Excel";
  syncBtn.addEventListener("click", () => cb.onReload());

  const inspectorToggleEl = document.createElement("button");
  inspectorToggleEl.type = "button";
  inspectorToggleEl.className =
    "pq-icon-btn pq-inspector-toggle codicon codicon-layout-sidebar-right";
  inspectorToggleEl.title = "Hide Steps & Lineage Inspector";
  inspectorToggleEl.setAttribute("aria-label", "Toggle Steps & Lineage Inspector");
  inspectorToggleEl.setAttribute("aria-expanded", String(cb.initialInspectorOpen));
  inspectorToggleEl.addEventListener("click", () => cb.onToggleInspector());

  const maximizeBtnEl = document.createElement("button");
  maximizeBtnEl.type = "button";
  maximizeBtnEl.className = "pq-icon-btn pq-modal-maximize codicon codicon-screen-full";
  maximizeBtnEl.title = "Maximize Window";
  maximizeBtnEl.setAttribute("aria-label", "Maximize Power Query Explorer");
  maximizeBtnEl.setAttribute("aria-pressed", "false");
  maximizeBtnEl.addEventListener("click", () => cb.onToggleMaximize());

  head.addEventListener("dblclick", (ev) => {
    const target = ev.target as HTMLElement | null;
    if (target?.closest("button, select, input, a")) return;
    cb.onToggleMaximize();
  });

  const closeBtn = document.createElement("button");
  closeBtn.type = "button";
  closeBtn.className = "modal-close codicon codicon-close";
  closeBtn.title = "Close (Esc)";
  closeBtn.setAttribute("aria-label", "Close Power Query Explorer");
  closeBtn.addEventListener("click", () => cb.onClose());

  const winControls = document.createElement("div");
  winControls.className = "pq-modal-win-controls";
  winControls.append(inspectorToggleEl, maximizeBtnEl, closeBtn);

  headActions.append(templateSelect, newBtn, dbWizardBtn, refreshAllBtn, syncBtn);
  head.append(titleWrap, headActions, winControls);

  // --- 3-Pane Body ---
  const modalBodyEl = document.createElement("div");
  modalBodyEl.className = "pq-modal-body";
  modalBodyEl.dataset.sf = "@pq-body";

  // Left: Explorer Sidebar
  const sidebar = document.createElement("div");
  sidebar.className = "pq-modal-sidebar";

  const sideHead = document.createElement("div");
  sideHead.className = "pq-pane-head";
  const sideTitle = document.createElement("span");
  sideTitle.textContent = "Queries";
  const queryCountEl = document.createElement("span");
  queryCountEl.className = "pq-count-pill";
  const groupToggleBtn = document.createElement("button");
  groupToggleBtn.type = "button";
  groupToggleBtn.className = "pq-icon-btn codicon codicon-list-tree";
  groupToggleBtn.title = "Toggle Query Groups / Flat list";
  groupToggleBtn.setAttribute("aria-label", "Toggle Query Groups");
  groupToggleBtn.setAttribute("aria-pressed", "true");
  groupToggleBtn.addEventListener("click", () => {
    const grouped = cb.onToggleGrouped();
    groupToggleBtn.className = `pq-icon-btn codicon ${grouped ? "codicon-list-tree" : "codicon-list-flat"}`;
    groupToggleBtn.setAttribute("aria-pressed", String(grouped));
  });
  sideHead.append(sideTitle, queryCountEl, groupToggleBtn);

  const searchInput = document.createElement("input");
  searchInput.type = "search";
  searchInput.className = "modal-text-input pq-search-input";
  searchInput.placeholder = "Filter queries or M code...";
  searchInput.setAttribute("aria-label", "Filter queries or M code");
  searchInput.dataset.escapeClear = "true";
  searchInput.addEventListener("input", () => cb.onFilterChange(searchInput.value));

  const treeContainer = document.createElement("div");
  treeContainer.className = "pq-tree-list";

  const sideFoot = document.createElement("div");
  sideFoot.className = "pq-sidebar-foot";

  const dupBtn = document.createElement("button");
  dupBtn.type = "button";
  dupBtn.className = "pq-mini-btn";
  dupBtn.textContent = "Duplicate";
  dupBtn.addEventListener("click", () => cb.onDuplicate());

  const copyMBtn = document.createElement("button");
  copyMBtn.type = "button";
  copyMBtn.className = "pq-mini-btn";
  copyMBtn.textContent = "Copy M";
  copyMBtn.addEventListener("click", () => cb.onCopyM());

  const delBtn = document.createElement("button");
  delBtn.type = "button";
  delBtn.className = "pq-mini-btn danger";
  delBtn.textContent = "Delete";
  delBtn.addEventListener("click", () => cb.onDelete());

  sideFoot.append(dupBtn, copyMBtn, delBtn);
  sidebar.append(sideHead, searchInput, treeContainer, sideFoot);

  // Center: Metadata + Toolbar + Full Monaco M Editor + Diagnostics Footer + Live Preview Pane
  const main = document.createElement("div");
  main.className = "pq-modal-main";

  const metaGrid = document.createElement("div");
  metaGrid.className = "pq-meta-bar";

  const nameRow = document.createElement("div");
  nameRow.className = "pq-meta-field";
  const nameLbl = document.createElement("label");
  nameLbl.textContent = "Name";
  nameLbl.htmlFor = "pq-modal-name-input";
  const nameInput = document.createElement("input");
  nameInput.id = "pq-modal-name-input";
  nameInput.type = "text";
  nameInput.className = "modal-text-input pq-name-input";
  nameInput.addEventListener("input", () => cb.onNameInput(nameInput.value.trim()));
  const renameRefsWrap = document.createElement("label");
  renameRefsWrap.className = "pq-rename-refs";
  renameRefsWrap.hidden = true;
  const renameRefsCheck = document.createElement("input");
  renameRefsCheck.type = "checkbox";
  renameRefsCheck.checked = true;
  const renameRefsSpan = document.createElement("span");
  renameRefsSpan.textContent = "Update references";
  renameRefsWrap.append(renameRefsCheck, renameRefsSpan);
  nameRow.append(nameLbl, nameInput, renameRefsWrap);

  const descRow = document.createElement("div");
  descRow.className = "pq-meta-field pq-meta-desc";
  const descLbl = document.createElement("label");
  descLbl.textContent = "Description";
  descLbl.htmlFor = "pq-modal-desc-input";
  const descInput = document.createElement("input");
  descInput.id = "pq-modal-desc-input";
  descInput.type = "text";
  descInput.className = "modal-text-input";
  descInput.placeholder = "Optional query description...";
  descInput.addEventListener("input", () => cb.onDescInput(descInput.value));
  descRow.append(descLbl, descInput);

  metaGrid.append(nameRow, descRow);

  const editorBar = document.createElement("div");
  editorBar.className = "pq-editor-bar";

  const metaPills = document.createElement("div");
  metaPills.className = "pq-meta-pills";
  const metaGroupEl = document.createElement("span");
  metaGroupEl.className = "pq-pill";
  const metaLoadEl = document.createElement("span");
  metaLoadEl.className = "pq-pill";
  const metaRefreshedEl = document.createElement("span");
  metaRefreshedEl.className = "pq-pill muted";
  metaPills.append(metaGroupEl, metaLoadEl, metaRefreshedEl);

  const editorActions = document.createElement("div");
  editorActions.className = "pq-editor-actions";

  const applyBtn = document.createElement("button");
  applyBtn.type = "button";
  applyBtn.className = "modal-button primary";
  applyBtn.textContent = "Apply";
  applyBtn.title = "Write formula, description, and name to Excel (Ctrl+S)";
  applyBtn.addEventListener("click", () => cb.onApply());

  const discardBtn = document.createElement("button");
  discardBtn.type = "button";
  discardBtn.className = "modal-button";
  discardBtn.textContent = "Discard";
  discardBtn.addEventListener("click", () => cb.onDiscard());

  const formatBtn = document.createElement("button");
  formatBtn.type = "button";
  formatBtn.className = "modal-button";
  formatBtn.textContent = "Format M";
  formatBtn.title = "Format Power Query M formula (Ctrl+Shift+F)";
  formatBtn.addEventListener("click", () => cb.onFormat());

  const refreshBtn = document.createElement("button");
  refreshBtn.type = "button";
  refreshBtn.className = "modal-button";
  refreshBtn.textContent = "Refresh";
  refreshBtn.addEventListener("click", () => cb.onRefreshQuery());

  const openTabBtn = document.createElement("button");
  openTabBtn.type = "button";
  openTabBtn.className = "modal-button";
  openTabBtn.textContent = "Code Tab";
  openTabBtn.title = "Open this query as a first-class editor tab in the main workspace";
  openTabBtn.addEventListener("click", () => cb.onOpenCodeTab());

  editorActions.append(applyBtn, discardBtn, formatBtn, refreshBtn, openTabBtn);
  editorBar.append(metaPills, editorActions);

  const editorStageEl = document.createElement("div");
  editorStageEl.className = "pq-editor-stage";
  const editorHost = document.createElement("div");
  editorHost.className = "pq-monaco-host";
  const emptyEditorEl = document.createElement("div");
  emptyEditorEl.className = "pq-empty-editor";
  emptyEditorEl.textContent =
    "Select a Power Query on the left or create a new query to edit its M formula.";
  editorStageEl.append(editorHost, emptyEditorEl);

  const diagFooter = document.createElement("div");
  diagFooter.className = "pq-diag-bar";

  // Draggable horizontal splitter between Monaco editor and Live Data Preview pane
  const previewSplitterEl = document.createElement("div");
  previewSplitterEl.className = "pq-preview-splitter";
  previewSplitterEl.tabIndex = 0;
  previewSplitterEl.setAttribute("role", "separator");
  previewSplitterEl.setAttribute("aria-orientation", "horizontal");
  previewSplitterEl.setAttribute("aria-label", "Resize preview pane");
  previewSplitterEl.title =
    "Drag or use Up/Down arrows to resize preview pane (double-click to reset)";

  main.append(metaGrid, editorBar, editorStageEl, diagFooter, previewSplitterEl, cb.previewRoot);

  // Right: Applied Steps (Outline + Step Time Travel) & Lineage / Load Destination
  const inspectorEl = document.createElement("div");
  inspectorEl.className = "pq-modal-inspector";
  inspectorEl.dataset.sf = "xl-pq-inspector";

  const inspTabs = document.createElement("div");
  inspTabs.className = "pq-inspector-tabs";
  inspTabs.dataset.sf = "@tabs";
  inspTabs.setAttribute("role", "tablist");
  inspTabs.setAttribute("aria-label", "Power Query Inspector");

  const stepsTabBtn = document.createElement("button");
  stepsTabBtn.id = "pq-insp-tab-steps";
  stepsTabBtn.type = "button";
  stepsTabBtn.className = "pq-insp-tab" + (cb.initialInspectorTab === "steps" ? " active" : "");
  stepsTabBtn.setAttribute("role", "tab");
  stepsTabBtn.setAttribute("aria-selected", String(cb.initialInspectorTab === "steps"));
  stepsTabBtn.setAttribute("aria-controls", "pq-inspector-panel");
  stepsTabBtn.textContent = "Applied Steps";

  const lineageTabBtn = document.createElement("button");
  lineageTabBtn.id = "pq-insp-tab-lineage";
  lineageTabBtn.type = "button";
  lineageTabBtn.className = "pq-insp-tab" + (cb.initialInspectorTab === "lineage" ? " active" : "");
  lineageTabBtn.setAttribute("role", "tab");
  lineageTabBtn.setAttribute("aria-selected", String(cb.initialInspectorTab === "lineage"));
  lineageTabBtn.setAttribute("aria-controls", "pq-inspector-panel");
  lineageTabBtn.textContent = "Lineage & Load";

  const inspectorBody = document.createElement("div");
  inspectorBody.id = "pq-inspector-panel";
  inspectorBody.className = "pq-inspector-body";
  inspectorBody.dataset.sf = "@body";
  inspectorBody.setAttribute("role", "tabpanel");
  inspectorBody.setAttribute(
    "aria-labelledby",
    cb.initialInspectorTab === "steps" ? stepsTabBtn.id : lineageTabBtn.id,
  );

  let activeTab: "steps" | "lineage" = cb.initialInspectorTab;
  const setInspectorTabUi = (tab: "steps" | "lineage"): void => {
    activeTab = tab;
    stepsTabBtn.classList.toggle("active", tab === "steps");
    stepsTabBtn.setAttribute("aria-selected", String(tab === "steps"));
    lineageTabBtn.classList.toggle("active", tab === "lineage");
    lineageTabBtn.setAttribute("aria-selected", String(tab === "lineage"));
    inspectorBody.setAttribute(
      "aria-labelledby",
      tab === "steps" ? stepsTabBtn.id : lineageTabBtn.id,
    );
  };

  stepsTabBtn.addEventListener("click", () => {
    setInspectorTabUi("steps");
    cb.onSelectInspectorTab("steps");
  });
  lineageTabBtn.addEventListener("click", () => {
    setInspectorTabUi("lineage");
    cb.onSelectInspectorTab("lineage");
  });
  inspTabs.addEventListener("keydown", (ev) => {
    if (
      ev.key === "ArrowLeft" ||
      ev.key === "ArrowRight" ||
      ev.key === "Home" ||
      ev.key === "End"
    ) {
      ev.preventDefault();
      const nextTab: "steps" | "lineage" =
        ev.key === "Home"
          ? "steps"
          : ev.key === "End"
            ? "lineage"
            : activeTab === "steps"
              ? "lineage"
              : "steps";
      setInspectorTabUi(nextTab);
      cb.onSelectInspectorTab(nextTab);
      (nextTab === "steps" ? stepsTabBtn : lineageTabBtn).focus();
    }
  });
  inspTabs.append(stepsTabBtn, lineageTabBtn);
  inspectorEl.append(inspTabs, inspectorBody);

  modalBodyEl.append(sidebar, main, inspectorEl);

  // Footer status strip
  const foot = document.createElement("div");
  foot.className = "pq-modal-foot";
  const statusEl = document.createElement("span");
  statusEl.className = "pq-status-text";
  statusEl.setAttribute("role", "status");
  statusEl.setAttribute("aria-live", "polite");
  statusEl.textContent =
    "Full Excel Power Query M IntelliSense + Live Data Preview active (Ctrl+Space completions, Ctrl+Enter preview, Ctrl+S apply).";
  foot.appendChild(statusEl);

  card.append(head, modalBodyEl, foot);

  return {
    head,
    main,
    wbSelect,
    fastCombineBadge,
    searchInput,
    treeContainer,
    queryCountEl,
    nameInput,
    renameRefsWrap,
    renameRefsCheck,
    descInput,
    metaLoadEl,
    metaGroupEl,
    metaRefreshedEl,
    applyBtn,
    discardBtn,
    formatBtn,
    openTabBtn,
    refreshBtn,
    dupBtn,
    copyMBtn,
    delBtn,
    newBtn,
    dbWizardBtn,
    refreshAllBtn,
    syncBtn,
    diagFooter,
    inspectorEl,
    inspectorToggleEl,
    inspectorBody,
    modalBodyEl,
    maximizeBtnEl,
    statusEl,
    editorStageEl,
    editorHost,
    emptyEditorEl,
    previewSplitterEl,
    setInspectorTabUi,
  };
}
