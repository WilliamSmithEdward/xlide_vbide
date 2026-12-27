import { isImeComposing, uiT } from "../../i18n.js";
import { createModalCloseButton } from "../../modal.js";
import { TEMPLATES } from "./dialogs.js";
import type { ModalDomRefs } from "./types.js";
import { sf, sfSlot } from "../../sf.js";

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
  head.dataset.sf = sfSlot("xl-pq-shell", "@pq-head");

  const titleWrap = document.createElement("div");
  titleWrap.className = "pq-modal-title-wrap";
  const dbIcon = document.createElement("span");
  dbIcon.className = "codicon codicon-database";
  const titleEl = document.createElement("h2");
  titleEl.className = "modal-title";
  titleEl.textContent = uiT("ui.vbide.toolbar.cmd.openPowerQuery");

  const wbSelect = document.createElement("select");
  wbSelect.dataset.sf = sf("xl-select");
  wbSelect.className = "pq-wb-select";
  wbSelect.setAttribute("aria-label", uiT("ui.vbide.pq.layout.workbookAria"));
  wbSelect.addEventListener("change", () => cb.onWorkbookChange(wbSelect.value));

  const fastCombineBadge = document.createElement("span");
  fastCombineBadge.className = "pq-pill accent";
  fastCombineBadge.textContent = uiT("ui.vbide.pq.layout.fastCombine");
  fastCombineBadge.hidden = true;

  titleWrap.append(dbIcon, titleEl, wbSelect, fastCombineBadge);

  const headActions = document.createElement("div");
  headActions.className = "pq-modal-head-actions";

  const templateSelect = document.createElement("select");
  templateSelect.dataset.sf = sf("xl-select");
  templateSelect.className = "pq-template-select";
  templateSelect.setAttribute("aria-label", uiT("ui.vbide.pq.layout.newTemplateAria"));
  for (const tpl of TEMPLATES) {
    const opt = document.createElement("option");
    opt.value = tpl.id;
    opt.textContent = `+ ${uiT(tpl.labelKey)}`;
    templateSelect.appendChild(opt);
  }

  const newBtn = document.createElement("button");
  newBtn.type = "button";
  newBtn.className = "modal-button primary";
  newBtn.textContent = uiT("ui.vbide.pq.layout.create");
  newBtn.addEventListener("click", () => cb.onCreateTemplate(templateSelect.value));

  const dbWizardBtn = document.createElement("button");
  dbWizardBtn.type = "button";
  dbWizardBtn.className = "modal-button";
  dbWizardBtn.textContent = uiT("ui.vbide.pq.layout.addDatabase");
  dbWizardBtn.title = uiT("ui.vbide.pq.layout.addDatabaseTitle");
  dbWizardBtn.addEventListener("click", () => cb.onOpenDbWizard());

  const refreshAllBtn = document.createElement("button");
  refreshAllBtn.type = "button";
  refreshAllBtn.className = "modal-button";
  refreshAllBtn.textContent = uiT("ui.vbide.pq.layout.refreshAll");
  refreshAllBtn.title = uiT("ui.vbide.pq.layout.refreshAllTitle");
  refreshAllBtn.addEventListener("click", () => cb.onRefreshAll());

  const syncBtn = document.createElement("button");
  syncBtn.type = "button";
  syncBtn.className = "modal-button";
  syncBtn.textContent = uiT("ui.vbide.pq.layout.reload");
  syncBtn.title = uiT("ui.vbide.pq.layout.reloadTitle");
  syncBtn.addEventListener("click", () => cb.onReload());

  const inspectorToggleEl = document.createElement("button");
  inspectorToggleEl.type = "button";
  inspectorToggleEl.className =
    "pq-icon-btn pq-inspector-toggle codicon codicon-layout-sidebar-right";
  inspectorToggleEl.title = uiT("ui.vbide.pq.modal.hideInspector");
  inspectorToggleEl.setAttribute("aria-label", uiT("ui.vbide.pq.layout.toggleInspectorAria"));
  inspectorToggleEl.setAttribute("aria-expanded", String(cb.initialInspectorOpen));
  inspectorToggleEl.addEventListener("click", () => cb.onToggleInspector());

  const maximizeBtnEl = document.createElement("button");
  maximizeBtnEl.type = "button";
  maximizeBtnEl.className = "pq-icon-btn codicon codicon-screen-full";
  maximizeBtnEl.title = uiT("ui.vbide.pq.modal.maximizeWindow");
  maximizeBtnEl.setAttribute("aria-label", uiT("ui.vbide.pq.modal.maximizeExplorerAria"));
  maximizeBtnEl.setAttribute("aria-pressed", "false");
  maximizeBtnEl.addEventListener("click", () => cb.onToggleMaximize());

  head.addEventListener("dblclick", (ev) => {
    const target = ev.target as HTMLElement | null;
    if (target?.closest("button, select, input, a")) return;
    cb.onToggleMaximize();
  });

  const closeBtn = createModalCloseButton({
    title: uiT("ui.vbide.settings.closeEsc"),
    ariaLabel: uiT("ui.vbide.pq.layout.closeExplorerAria"),
    onClose: () => cb.onClose(),
  });

  const winControls = document.createElement("div");
  winControls.className = "pq-modal-win-controls";
  winControls.append(inspectorToggleEl, maximizeBtnEl, closeBtn);

  headActions.append(templateSelect, newBtn, dbWizardBtn, refreshAllBtn, syncBtn);
  head.append(titleWrap, headActions, winControls);

  // --- 3-Pane Body ---
  const modalBodyEl = document.createElement("div");
  modalBodyEl.className = "pq-modal-body";
  modalBodyEl.dataset.sf = sfSlot("xl-pq-shell", "@pq-body");

  // Left: Explorer Sidebar
  const sidebar = document.createElement("div");
  sidebar.className = "pq-modal-sidebar";

  const sideHead = document.createElement("div");
  sideHead.className = "pq-pane-head";
  const sideTitle = document.createElement("span");
  sideTitle.textContent = uiT("ui.vbide.pq.layout.queries");
  const queryCountEl = document.createElement("span");
  queryCountEl.className = "pq-count-pill";
  const groupToggleBtn = document.createElement("button");
  groupToggleBtn.type = "button";
  groupToggleBtn.className = "pq-icon-btn codicon codicon-list-tree";
  groupToggleBtn.title = uiT("ui.vbide.pq.layout.toggleGroupsTitle");
  groupToggleBtn.setAttribute("aria-label", uiT("ui.vbide.pq.layout.toggleGroupsAria"));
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
  searchInput.placeholder = uiT("ui.vbide.pq.layout.filterPlaceholder");
  searchInput.setAttribute("aria-label", uiT("ui.vbide.pq.layout.filterAria"));
  searchInput.dataset.escapeClear = "true";
  searchInput.addEventListener("input", () => cb.onFilterChange(searchInput.value));

  const treeContainer = document.createElement("div");
  treeContainer.className = "pq-tree-list";

  const sideFoot = document.createElement("div");
  sideFoot.className = "pq-sidebar-foot";

  const dupBtn = document.createElement("button");
  dupBtn.type = "button";
  dupBtn.className = "pq-mini-btn";
  dupBtn.textContent = uiT("ui.vbide.pq.layout.duplicate");
  dupBtn.addEventListener("click", () => cb.onDuplicate());

  const copyMBtn = document.createElement("button");
  copyMBtn.type = "button";
  copyMBtn.className = "pq-mini-btn";
  copyMBtn.textContent = uiT("ui.vbide.pq.layout.copyM");
  copyMBtn.addEventListener("click", () => cb.onCopyM());

  const delBtn = document.createElement("button");
  delBtn.type = "button";
  delBtn.className = "pq-mini-btn danger";
  delBtn.textContent = uiT("ui.vbide.pq.layout.delete");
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
  nameLbl.textContent = uiT("ui.vbide.pq.layout.name");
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
  renameRefsSpan.textContent = uiT("ui.vbide.pq.layout.updateReferences");
  renameRefsWrap.append(renameRefsCheck, renameRefsSpan);
  nameRow.append(nameLbl, nameInput, renameRefsWrap);

  const descRow = document.createElement("div");
  descRow.className = "pq-meta-field pq-meta-desc";
  const descLbl = document.createElement("label");
  descLbl.textContent = uiT("ui.vbide.pq.layout.description");
  descLbl.htmlFor = "pq-modal-desc-input";
  const descInput = document.createElement("input");
  descInput.id = "pq-modal-desc-input";
  descInput.type = "text";
  descInput.className = "modal-text-input";
  descInput.placeholder = uiT("ui.vbide.pq.layout.descPlaceholder");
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
  applyBtn.textContent = uiT("ui.vbide.pq.apply");
  applyBtn.title = uiT("ui.vbide.pq.layout.applyTitle");
  applyBtn.addEventListener("click", () => cb.onApply());

  const discardBtn = document.createElement("button");
  discardBtn.type = "button";
  discardBtn.className = "modal-button";
  discardBtn.textContent = uiT("ui.vbide.pq.layout.discard");
  discardBtn.addEventListener("click", () => cb.onDiscard());

  const formatBtn = document.createElement("button");
  formatBtn.type = "button";
  formatBtn.className = "modal-button";
  formatBtn.textContent = uiT("ui.vbide.pq.layout.formatM");
  formatBtn.title = uiT("ui.vbide.pq.layout.formatMTitle");
  formatBtn.addEventListener("click", () => cb.onFormat());

  const refreshBtn = document.createElement("button");
  refreshBtn.type = "button";
  refreshBtn.className = "modal-button";
  refreshBtn.textContent = uiT("ui.vbide.pq.layout.refresh");
  refreshBtn.addEventListener("click", () => cb.onRefreshQuery());

  const openTabBtn = document.createElement("button");
  openTabBtn.type = "button";
  openTabBtn.className = "modal-button";
  openTabBtn.textContent = uiT("ui.vbide.pq.layout.codeTab");
  openTabBtn.title = uiT("ui.vbide.pq.layout.codeTabTitle");
  openTabBtn.addEventListener("click", () => cb.onOpenCodeTab());

  editorActions.append(applyBtn, discardBtn, formatBtn, refreshBtn, openTabBtn);
  editorBar.append(metaPills, editorActions);

  const editorStageEl = document.createElement("div");
  editorStageEl.className = "pq-editor-stage";
  const editorHost = document.createElement("div");
  editorHost.className = "pq-monaco-host";
  const emptyEditorEl = document.createElement("div");
  emptyEditorEl.className = "pq-empty-editor";
  emptyEditorEl.textContent = uiT("ui.vbide.pq.layout.emptyEditor");
  editorStageEl.append(editorHost, emptyEditorEl);

  const diagFooter = document.createElement("div");
  diagFooter.className = "pq-diag-bar";

  // Draggable horizontal splitter between Monaco editor and Live Data Preview pane
  const previewSplitterEl = document.createElement("div");
  previewSplitterEl.className = "pq-preview-splitter";
  previewSplitterEl.tabIndex = 0;
  previewSplitterEl.setAttribute("role", "separator");
  previewSplitterEl.setAttribute("aria-orientation", "horizontal");
  previewSplitterEl.setAttribute("aria-label", uiT("ui.vbide.pq.layout.resizePreviewAria"));
  previewSplitterEl.title = uiT("ui.vbide.pq.layout.resizePreviewTitle");

  main.append(metaGrid, editorBar, editorStageEl, diagFooter, previewSplitterEl, cb.previewRoot);

  // Right: Applied Steps (Outline + Step Time Travel) & Lineage / Load Destination
  const inspectorEl = document.createElement("div");
  inspectorEl.className = "pq-modal-inspector";
  inspectorEl.dataset.sf = sf("xl-pq-inspector");

  const inspTabs = document.createElement("div");
  inspTabs.className = "pq-inspector-tabs";
  inspTabs.dataset.sf = sfSlot("xl-pq-inspector", "@tabs");
  inspTabs.setAttribute("role", "tablist");
  inspTabs.setAttribute("aria-label", uiT("ui.vbide.pq.layout.inspectorAria"));

  const stepsTabBtn = document.createElement("button");
  stepsTabBtn.id = "pq-insp-tab-steps";
  stepsTabBtn.type = "button";
  stepsTabBtn.className = "pq-insp-tab" + (cb.initialInspectorTab === "steps" ? " active" : "");
  stepsTabBtn.setAttribute("role", "tab");
  stepsTabBtn.setAttribute("aria-selected", String(cb.initialInspectorTab === "steps"));
  stepsTabBtn.setAttribute("aria-controls", "pq-inspector-panel");
  stepsTabBtn.textContent = uiT("ui.vbide.pq.layout.appliedSteps");

  const lineageTabBtn = document.createElement("button");
  lineageTabBtn.id = "pq-insp-tab-lineage";
  lineageTabBtn.type = "button";
  lineageTabBtn.className = "pq-insp-tab" + (cb.initialInspectorTab === "lineage" ? " active" : "");
  lineageTabBtn.setAttribute("role", "tab");
  lineageTabBtn.setAttribute("aria-selected", String(cb.initialInspectorTab === "lineage"));
  lineageTabBtn.setAttribute("aria-controls", "pq-inspector-panel");
  lineageTabBtn.textContent = uiT("ui.vbide.pq.layout.lineageAndLoad");

  const inspectorBody = document.createElement("div");
  inspectorBody.id = "pq-inspector-panel";
  inspectorBody.className = "pq-inspector-body";
  inspectorBody.dataset.sf = sfSlot("xl-pq-inspector", "@body");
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
    if (isImeComposing(ev)) return;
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
  statusEl.textContent = uiT("ui.vbide.pq.layout.statusReady");
  foot.appendChild(statusEl);

  card.append(head, modalBodyEl, foot);

  const retranslate = (): void => {
    titleEl.textContent = uiT("ui.vbide.toolbar.cmd.openPowerQuery");
    wbSelect.setAttribute("aria-label", uiT("ui.vbide.pq.layout.workbookAria"));
    fastCombineBadge.textContent = uiT("ui.vbide.pq.layout.fastCombine");
    templateSelect.setAttribute("aria-label", uiT("ui.vbide.pq.layout.newTemplateAria"));
    for (let i = 0; i < TEMPLATES.length; i++) {
      const opt = templateSelect.options[i];
      if (opt) opt.textContent = `+ ${uiT(TEMPLATES[i]!.labelKey)}`;
    }
    newBtn.textContent = uiT("ui.vbide.pq.layout.create");
    dbWizardBtn.textContent = uiT("ui.vbide.pq.layout.addDatabase");
    dbWizardBtn.title = uiT("ui.vbide.pq.layout.addDatabaseTitle");
    refreshAllBtn.textContent = uiT("ui.vbide.pq.layout.refreshAll");
    refreshAllBtn.title = uiT("ui.vbide.pq.layout.refreshAllTitle");
    syncBtn.textContent = uiT("ui.vbide.pq.layout.reload");
    syncBtn.title = uiT("ui.vbide.pq.layout.reloadTitle");
    inspectorToggleEl.setAttribute("aria-label", uiT("ui.vbide.pq.layout.toggleInspectorAria"));
    maximizeBtnEl.setAttribute("aria-label", uiT("ui.vbide.pq.modal.maximizeExplorerAria"));
    closeBtn.title = uiT("ui.vbide.settings.closeEsc");
    closeBtn.setAttribute("aria-label", uiT("ui.vbide.pq.layout.closeExplorerAria"));
    sideTitle.textContent = uiT("ui.vbide.pq.layout.queries");
    groupToggleBtn.title = uiT("ui.vbide.pq.layout.toggleGroupsTitle");
    groupToggleBtn.setAttribute("aria-label", uiT("ui.vbide.pq.layout.toggleGroupsAria"));
    searchInput.placeholder = uiT("ui.vbide.pq.layout.filterPlaceholder");
    searchInput.setAttribute("aria-label", uiT("ui.vbide.pq.layout.filterAria"));
    dupBtn.textContent = uiT("ui.vbide.pq.layout.duplicate");
    copyMBtn.textContent = uiT("ui.vbide.pq.layout.copyM");
    delBtn.textContent = uiT("ui.vbide.pq.layout.delete");
    nameLbl.textContent = uiT("ui.vbide.pq.layout.name");
    renameRefsSpan.textContent = uiT("ui.vbide.pq.layout.updateReferences");
    descLbl.textContent = uiT("ui.vbide.pq.layout.description");
    descInput.placeholder = uiT("ui.vbide.pq.layout.descPlaceholder");
    applyBtn.title = uiT("ui.vbide.pq.layout.applyTitle");
    discardBtn.textContent = uiT("ui.vbide.pq.layout.discard");
    formatBtn.textContent = uiT("ui.vbide.pq.layout.formatM");
    formatBtn.title = uiT("ui.vbide.pq.layout.formatMTitle");
    refreshBtn.textContent = uiT("ui.vbide.pq.layout.refresh");
    openTabBtn.textContent = uiT("ui.vbide.pq.layout.codeTab");
    openTabBtn.title = uiT("ui.vbide.pq.layout.codeTabTitle");
    emptyEditorEl.textContent = uiT("ui.vbide.pq.layout.emptyEditor");
    previewSplitterEl.setAttribute("aria-label", uiT("ui.vbide.pq.layout.resizePreviewAria"));
    previewSplitterEl.title = uiT("ui.vbide.pq.layout.resizePreviewTitle");
    inspTabs.setAttribute("aria-label", uiT("ui.vbide.pq.layout.inspectorAria"));
    stepsTabBtn.textContent = uiT("ui.vbide.pq.layout.appliedSteps");
    lineageTabBtn.textContent = uiT("ui.vbide.pq.layout.lineageAndLoad");
  };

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
    retranslate,
  };
}
