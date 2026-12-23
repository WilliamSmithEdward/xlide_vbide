import * as monaco from "monaco-editor/editor/editor.api.js";
import { installSplitterDrag } from "../livedrag.js";
import { memberGlyphElement, pqQueryGlyphClass } from "../membericons.js";
import { openModal, type OpenModal } from "../modal.js";
import {
  currentSettings,
  editorFontFamilyCss,
  editorFontPixels,
  onSettingsApplied,
} from "../settings.js";
import { effectiveTheme } from "../theme.js";
import { escapeMStringLiteral } from "./mCatalog.js";
import { formatMDocument } from "./mFormat.js";
import {
  POWER_QUERY_LANGUAGE_ID,
  POWER_QUERY_MARKER_OWNER,
  applyPowerQueryMarkers,
  getModelMParse,
} from "./mLanguage.js";
import {
  computeRelatedQueryRewrites,
  computeWorkbookLineage,
  rewriteQueryReferences,
} from "./mLineage.js";
import {
  PqPreviewPane,
  computePreviewDelta,
  insertStepIntoMFormulaDetailed,
  type PreviewRequestOptions,
} from "./pqpreview.js";
export { insertStepIntoMFormulaDetailed };
import {
  buildWorkbookQueryHierarchy,
  loadTargetBadge,
  loadTargetLabel,
  type PowerQueryItem,
  type PowerQueryMutationReply,
  type PowerQueryPreviewReply,
  type PowerQueryStore,
  type PowerQueryWorkbook,
} from "./pqStore.js";

export const PQ_MODAL_URI_SCHEME = "xlide-pq-modal";

export interface PowerQueryLoadPayload {
  readonly target: "connectionOnly" | "worksheet" | "dataModel" | "worksheetAndModel";
  readonly sheet?: string;
  readonly cell?: string;
}

export interface PowerQueryModalHost {
  readonly store: PowerQueryStore;
  readonly refreshList: () => Promise<void>;
  readonly createQuery: (
    project: string,
    name: string,
    formula: string,
    description: string,
  ) => Promise<PowerQueryMutationReply>;
  readonly updateQuery: (
    project: string,
    queryName: string,
    payload: {
      formula?: string;
      description?: string;
      newName?: string;
      relatedUpdates?: { name: string; formula: string }[];
    },
  ) => Promise<PowerQueryMutationReply>;
  readonly deleteQuery: (
    project: string,
    queryName: string,
    deleteConnection: boolean,
  ) => Promise<PowerQueryMutationReply>;
  readonly refreshQuery: (project: string, queryName: string) => Promise<PowerQueryMutationReply>;
  readonly refreshAll: (project: string) => Promise<PowerQueryMutationReply>;
  readonly loadQuery: (
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ) => Promise<PowerQueryMutationReply>;
  readonly previewQuery: (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ) => Promise<PowerQueryPreviewReply>;
  readonly openInCodeTab: (project: string, queryName: string, line?: number) => void;
  readonly syncOpenCodeModel: (project: string, queryName: string, formula: string) => void;
  readonly setCodeTabDirty?: (project: string, queryName: string, dirty: boolean) => void;
  readonly analyzeQuery?: (project: string, queryName: string, formula: string) => void;
  readonly notifyModalState?: (open: boolean) => void;
}

export interface PowerQueryModalOpenOptions {
  readonly project?: string | undefined;
  readonly queryName?: string | undefined;
  readonly inspectorTab?: "steps" | "lineage" | undefined;
}

export interface PowerQueryModalController {
  readonly open: (opts?: PowerQueryModalOpenOptions) => void;
  readonly close: () => void;
  readonly selectQuery: (project: string, queryName: string) => void;
  readonly applyCurrent: () => Promise<boolean>;
  readonly isOpen: () => boolean;
  readonly state: () => { open: boolean; project: string | null; queryName: string | null };
  readonly resolveModalContext: (
    model: monaco.editor.ITextModel,
  ) => { project: string; queryName: string } | null;
}

type DatabaseConnectorKind =
  "sqlserver" | "sqlite" | "odbc" | "oledb" | "access" | "postgresql" | "mysql" | "oracle";

interface DatabaseWizardSpec {
  readonly kind: DatabaseConnectorKind;
  readonly server?: string;
  readonly database?: string;
  readonly connectionString?: string;
  readonly filePath?: string;
  readonly sqlQuery?: string;
}

/** Builds a ready-to-run Power Query M database connector formula with safe M string escaping. */
function buildDatabaseQueryFormula(spec: DatabaseWizardSpec): {
  readonly formula: string;
  readonly description: string;
  readonly defaultName: string;
} {
  const server = escapeMStringLiteral((spec.server ?? "").trim() || "localhost");
  const database = escapeMStringLiteral((spec.database ?? "").trim() || "MyDatabase");
  const connStr = escapeMStringLiteral((spec.connectionString ?? "").trim() || "dsn=MyDSN");
  const filePath = escapeMStringLiteral((spec.filePath ?? "").trim() || "C:\\Data\\Database.accdb");
  const sql = (spec.sqlQuery ?? "").trim();
  const sqlEsc = escapeMStringLiteral(sql);

  switch (spec.kind) {
    case "sqlserver":
      return {
        defaultName: "SqlServerQuery1",
        description: "SQL Server database query.",
        formula: sql
          ? `let\r\n    Source = Sql.Database("${server}", "${database}", [Query="${sqlEsc}"])\r\nin\r\n    Source`
          : `let\r\n    Source = Sql.Database("${server}", "${database}")\r\nin\r\n    Source`,
      };
    case "sqlite": {
      const rawSqlitePath = (spec.filePath ?? "").trim() || "C:\\Data\\app.db";
      const odbcSqlitePath = /[;{}]/.test(rawSqlitePath)
        ? `{${rawSqlitePath.replace(/}/g, "}}")}}`
        : rawSqlitePath;
      const sqliteConn = escapeMStringLiteral(
        `Driver=SQLite3 ODBC Driver;Database=${odbcSqlitePath};`,
      );
      return {
        defaultName: "SqliteQuery1",
        description: "SQLite database query via ODBC.",
        formula: sql
          ? `let\r\n    Source = Odbc.Query("${sqliteConn}", "${sqlEsc}")\r\nin\r\n    Source`
          : `let\r\n    Source = Odbc.DataSource("${sqliteConn}", [HierarchicalNavigation=true])\r\nin\r\n    Source`,
      };
    }
    case "odbc":
      return {
        defaultName: "OdbcQuery1",
        description: "ODBC data source query.",
        formula: sql
          ? `let\r\n    Source = Odbc.Query("${connStr}", "${sqlEsc}")\r\nin\r\n    Source`
          : `let\r\n    Source = Odbc.DataSource("${connStr}", [HierarchicalNavigation=true])\r\nin\r\n    Source`,
      };
    case "oledb":
      return {
        defaultName: "OleDbQuery1",
        description: "OLE DB data source query.",
        formula: sql
          ? `let\r\n    Source = OleDb.Query("${connStr}", "${sqlEsc}")\r\nin\r\n    Source`
          : `let\r\n    Source = OleDb.DataSource("${connStr}")\r\nin\r\n    Source`,
      };
    case "access":
      return {
        defaultName: "AccessQuery1",
        description: "Microsoft Access database query.",
        formula: `let\r\n    Source = Access.Database(File.Contents("${filePath}"), [CreateNavigationProperties=true])\r\nin\r\n    Source`,
      };
    case "postgresql":
      return {
        defaultName: "PostgresQuery1",
        description: "PostgreSQL database query.",
        formula: sql
          ? `let\r\n    Source = PostgreSQL.Database("${server}", "${database}", [Query="${sqlEsc}"])\r\nin\r\n    Source`
          : `let\r\n    Source = PostgreSQL.Database("${server}", "${database}")\r\nin\r\n    Source`,
      };
    case "mysql":
      return {
        defaultName: "MySqlQuery1",
        description: "MySQL database query.",
        formula: sql
          ? `let\r\n    Source = MySQL.Database("${server}", "${database}", [Query="${sqlEsc}"])\r\nin\r\n    Source`
          : `let\r\n    Source = MySQL.Database("${server}", "${database}")\r\nin\r\n    Source`,
      };
    case "oracle":
      return {
        defaultName: "OracleQuery1",
        description: "Oracle database query.",
        formula: sql
          ? `let\r\n    Source = Oracle.Database("${server}", [Query="${sqlEsc}"])\r\nin\r\n    Source`
          : `let\r\n    Source = Oracle.Database("${server}", [HierarchicalNavigation=true])\r\nin\r\n    Source`,
      };
  }
}

const DB_CONNECTOR_OPTIONS: readonly { kind: DatabaseConnectorKind; label: string }[] = [
  { kind: "sqlserver", label: "SQL Server" },
  { kind: "sqlite", label: "SQLite (ODBC)" },
  { kind: "odbc", label: "ODBC (DSN / Connection String)" },
  { kind: "oledb", label: "OLE DB" },
  { kind: "access", label: "Microsoft Access" },
  { kind: "postgresql", label: "PostgreSQL" },
  { kind: "mysql", label: "MySQL" },
  { kind: "oracle", label: "Oracle" },
];

function openDatabaseWizardModal(
  uniqueName: (base: string) => string,
  existingNames: ReadonlySet<string>,
): Promise<{ name: string; formula: string; description: string } | null> {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (
      result: { name: string; formula: string; description: string } | null,
    ): void => {
      if (settled) return;
      settled = true;
      resolve(result);
    };

    const dlg = openModal({
      backdropId: "pq-db-wizard-backdrop",
      cardId: "pq-db-wizard-card",
      label: "New Database Power Query",
      role: "dialog",
      closed: () => finish(null),
    });

    const head = document.createElement("div");
    head.className = "modal-head";
    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = "New Database Query";
    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = "modal-close codicon codicon-close";
    closeBtn.setAttribute("aria-label", "Close");
    closeBtn.addEventListener("click", () => dlg.dismiss());
    head.append(title, closeBtn);

    const form = document.createElement("div");
    form.className = "pq-db-wizard-body";

    const kindSelect = document.createElement("select");
    kindSelect.id = "pq-db-kind";
    kindSelect.className = "pq-template-select";
    for (const opt of DB_CONNECTOR_OPTIONS) {
      const el = document.createElement("option");
      el.value = opt.kind;
      el.textContent = opt.label;
      kindSelect.appendChild(el);
    }

    const nameInput = document.createElement("input");
    nameInput.id = "pq-db-name";
    nameInput.type = "text";
    nameInput.className = "modal-text-input";

    const serverInput = document.createElement("input");
    serverInput.id = "pq-db-server";
    serverInput.type = "text";
    serverInput.className = "modal-text-input";
    serverInput.placeholder = "localhost";

    const dbInput = document.createElement("input");
    dbInput.id = "pq-db-database";
    dbInput.type = "text";
    dbInput.className = "modal-text-input";
    dbInput.placeholder = "MyDatabase";

    const connInput = document.createElement("input");
    connInput.id = "pq-db-conn";
    connInput.type = "text";
    connInput.className = "modal-text-input";
    connInput.placeholder = "dsn=MyDSN";

    const fileInput = document.createElement("input");
    fileInput.id = "pq-db-file";
    fileInput.type = "text";
    fileInput.className = "modal-text-input";
    fileInput.placeholder = "C:\\Data\\Database.accdb";

    const sqlInput = document.createElement("textarea");
    sqlInput.id = "pq-db-sql";
    sqlInput.className = "modal-text-input pq-db-sql";
    sqlInput.rows = 3;
    sqlInput.placeholder = "Optional native SQL query (leave blank to browse tables)";

    const previewPre = document.createElement("pre");
    previewPre.className = "pq-db-preview";

    const errEl = document.createElement("div");
    errEl.className = "pq-db-error";
    errEl.setAttribute("role", "alert");
    errEl.hidden = true;

    const makeRow = (labelText: string, input: HTMLElement): HTMLElement => {
      const row = document.createElement("div");
      row.className = "pq-db-row";
      const lbl = document.createElement("label");
      lbl.textContent = labelText;
      if (input.id) lbl.htmlFor = input.id;
      row.append(lbl, input);
      return row;
    };

    const kindRow = makeRow("Connector", kindSelect);
    const nameRow = makeRow("Query Name", nameInput);
    const serverRow = makeRow("Server / Host", serverInput);
    const dbRow = makeRow("Database", dbInput);
    const connRow = makeRow("Connection String", connInput);
    const fileRow = makeRow("File Path", fileInput);
    const sqlRow = makeRow("SQL Query (optional)", sqlInput);

    form.append(kindRow, nameRow, serverRow, dbRow, connRow, fileRow, sqlRow, previewPre, errEl);

    const currentSpec = (): DatabaseWizardSpec => ({
      kind: kindSelect.value as DatabaseConnectorKind,
      server: serverInput.value,
      database: dbInput.value,
      connectionString: connInput.value,
      filePath: fileInput.value,
      sqlQuery: sqlInput.value,
    });

    let nameTouched = false;
    nameInput.addEventListener("input", () => {
      nameTouched = true;
      errEl.hidden = true;
    });

    const syncVisibilityAndPreview = (): void => {
      const kind = kindSelect.value as DatabaseConnectorKind;
      serverRow.hidden = !(
        kind === "sqlserver" ||
        kind === "postgresql" ||
        kind === "mysql" ||
        kind === "oracle"
      );
      dbRow.hidden = !(kind === "sqlserver" || kind === "postgresql" || kind === "mysql");
      connRow.hidden = !(kind === "odbc" || kind === "oledb");
      fileRow.hidden = !(kind === "sqlite" || kind === "access");
      sqlRow.hidden = kind === "access";
      fileInput.placeholder = kind === "sqlite" ? "C:\\Data\\app.db" : "C:\\Data\\Database.accdb";
      const built = buildDatabaseQueryFormula(currentSpec());
      if (!nameTouched) {
        nameInput.value = uniqueName(built.defaultName);
      }
      previewPre.textContent = built.formula;
    };

    kindSelect.addEventListener("change", syncVisibilityAndPreview);
    for (const inp of [serverInput, dbInput, connInput, fileInput, sqlInput]) {
      inp.addEventListener("input", syncVisibilityAndPreview);
    }
    syncVisibilityAndPreview();

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";
    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "modal-button";
    cancelBtn.textContent = "Cancel";
    cancelBtn.addEventListener("click", () => dlg.dismiss());

    const submit = (): void => {
      const built = buildDatabaseQueryFormula(currentSpec());
      const chosen = nameInput.value.trim();
      if (!chosen) {
        errEl.textContent = "Query name cannot be empty.";
        errEl.hidden = false;
        nameInput.focus();
        return;
      }
      if (existingNames.has(chosen.toLowerCase())) {
        errEl.textContent = `A query named '${chosen}' already exists in this workbook.`;
        errEl.hidden = false;
        nameInput.focus();
        nameInput.select();
        return;
      }
      finish({ name: chosen, formula: built.formula, description: built.description });
      dlg.dismiss();
    };

    form.addEventListener("keydown", (ev) => {
      if (ev.key !== "Enter") return;
      if (ev.target === sqlInput) {
        if (ev.ctrlKey || ev.metaKey) {
          ev.preventDefault();
          submit();
        }
        return;
      }
      ev.preventDefault();
      submit();
    });

    const createBtn = document.createElement("button");
    createBtn.type = "button";
    createBtn.className = "modal-button primary";
    createBtn.textContent = "Create Query";
    createBtn.addEventListener("click", submit);

    buttons.append(cancelBtn, createBtn);
    dlg.card.append(head, form, buttons);
    kindSelect.focus();
  });
}

const TEMPLATES: readonly {
  id: string;
  label: string;
  defaultName: string;
  formula: string;
  description: string;
}[] = [
  {
    id: "blank",
    label: "Blank Query",
    defaultName: "Query1",
    formula: 'let\r\n    Source = ""\r\nin\r\n    Source',
    description: "",
  },
  {
    id: "table",
    label: "From Excel Table",
    defaultName: "TableQuery1",
    formula:
      'let\r\n    Source = Excel.CurrentWorkbook(){[Name="Table1"]}[Content]\r\nin\r\n    Source',
    description: "Loads an Excel table from the current workbook.",
  },
  {
    id: "parameter",
    label: "Parameter",
    defaultName: "Param1",
    formula: '"Value" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]',
    description: "Power Query parameter.",
  },
  {
    id: "function",
    label: "Custom Function",
    defaultName: "fnTransform",
    formula:
      "(input as text) as text =>\r\nlet\r\n    Cleaned = Text.Trim(input)\r\nin\r\n    Cleaned",
    description: "Reusable M function.",
  },
];

/**
 * Shows an accessible confirmation alertdialog before deleting a Power Query, listing any
 * downstream queries that reference it and letting the user choose whether to delete the
 * workbook connection and bound worksheet tables.
 */
export function confirmDeletePowerQuery(
  store: PowerQueryStore,
  project: string,
  queryName: string,
): Promise<{ confirmed: boolean; deleteConnection: boolean }> {
  return new Promise((resolve) => {
    const wb = store.findWorkbook(project);
    const found = store.findQuery(project, queryName);
    const isDirty = store.isDirty(project, queryName);
    let downstream: readonly string[] = [];
    if (wb) {
      const refs = wb.queries.map((q) => ({
        name: q.name,
        formula: store.getEffectiveFormula(wb.display, q.name),
      }));
      downstream =
        computeWorkbookLineage(refs).get(found?.query.name ?? queryName)?.downstream ?? [];
    }

    let settled = false;
    const finish = (confirmed: boolean, deleteConnection: boolean): void => {
      if (settled) return;
      settled = true;
      resolve({ confirmed, deleteConnection });
    };

    const dlg = openModal({
      backdropId: "pq-delete-backdrop",
      cardId: "pq-delete-card",
      label: `Delete Power Query ${queryName}`,
      role: "alertdialog",
      closed: () => finish(false, false),
    });

    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = `Delete Power Query "${queryName}"?`;

    const desc = document.createElement("p");
    desc.id = "pq-delete-desc";
    desc.className = "pq-confirm-desc";
    desc.textContent =
      "This removes the query from the Excel workbook immediately and cannot be undone with Ctrl+Z.";
    dlg.card.setAttribute("aria-describedby", desc.id);

    dlg.card.append(title, desc);

    if (isDirty) {
      const dirtyWarn = document.createElement("p");
      dirtyWarn.className = "pq-confirm-warn";
      dirtyWarn.textContent = "This query has unsaved edits that will be lost.";
      dlg.card.appendChild(dirtyWarn);
    }

    if (downstream.length > 0) {
      const depWarn = document.createElement("p");
      depWarn.className = "pq-confirm-warn";
      const listPreview =
        downstream.slice(0, 6).join(", ") +
        (downstream.length > 6 ? `, +${downstream.length - 6} more` : "");
      depWarn.textContent = `Referenced by ${downstream.length} downstream quer${downstream.length === 1 ? "y" : "ies"}: ${listPreview}. Deleting it will break those queries.`;
      dlg.card.appendChild(depWarn);
    }

    const connLabel = document.createElement("label");
    connLabel.className = "pq-confirm-check";
    const connCheck = document.createElement("input");
    connCheck.type = "checkbox";
    connCheck.checked = true;
    const connText = document.createElement("span");
    connText.textContent = "Also remove workbook connection and bound worksheet tables";
    connLabel.append(connCheck, connText);
    dlg.card.appendChild(connLabel);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "modal-button";
    cancelBtn.textContent = "Cancel";
    cancelBtn.addEventListener("click", () => {
      finish(false, false);
      dlg.forceDismiss();
    });

    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "modal-button danger";
    delBtn.textContent = "Delete Query";
    delBtn.addEventListener("click", () => {
      const deleteConnection = connCheck.checked;
      finish(true, deleteConnection);
      dlg.forceDismiss();
    });

    buttons.append(cancelBtn, delBtn);
    dlg.card.appendChild(buttons);
    cancelBtn.focus();
  });
}

/**
 * Inserts a new step at the end of a top-level `let ... in <prevStep>` M formula, replacing
 * `__PREV__` in `expressionTemplate` with the previous step's identifier and updating `in`.
 */
function isElementVisiblyShown(el: Element | null): boolean {
  if (!(el instanceof HTMLElement)) return false;
  const style = getComputedStyle(el);
  if (style.display === "none" || style.visibility === "hidden" || style.opacity === "0") {
    return false;
  }
  const rect = el.getBoundingClientRect();
  return rect.width > 0 && rect.height > 0;
}

function hasOpenMonacoPopup(
  container: HTMLElement | null,
  editor: monaco.editor.IStandaloneCodeEditor | null,
): boolean {
  if (editor && editor.hasTextFocus()) {
    const sel = editor.getSelection();
    if (sel && !sel.isEmpty()) return true;
  }
  if (!container) return false;
  // Monaco widgets can mount inside container, in document.body (fixedOverflowWidgets: true, where
  // offsetParent is always null for position:fixed), or inside .shadow-root-host (context menu).
  const selectors = [
    ".suggest-widget.visible",
    ".parameter-hints-widget.visible",
    ".monaco-hover.visible",
    ".find-widget.visible",
    ".rename-box.visible",
    ".action-widget.visible",
    ".context-view .action-widget",
    ".context-view .monaco-menu-container",
  ];
  for (const sel of selectors) {
    const el =
      container.querySelector(sel) ??
      (editor?.hasWidgetFocus()
        ? document.querySelector(`.overflowingContentWidgets ${sel}`)
        : null);
    if (isElementVisiblyShown(el)) {
      return true;
    }
  }
  for (const hostEl of document.querySelectorAll(".shadow-root-host")) {
    const menu = hostEl.shadowRoot?.querySelector(".monaco-menu-container");
    if (isElementVisiblyShown(menu ?? null)) {
      return true;
    }
  }
  return false;
}

export function createPowerQueryModal(host: PowerQueryModalHost): PowerQueryModalController {
  let modal: OpenModal | null = null;
  let editor: monaco.editor.IStandaloneCodeEditor | null = null;
  let model: monaco.editor.ITextModel | null = null;
  let previewPane: PqPreviewPane | null = null;
  let unsubStore: (() => void) | null = null;
  let unsubPreview: (() => void) | null = null;
  let unsubSettings: (() => void) | null = null;
  let editTimer: ReturnType<typeof setTimeout> | undefined;
  let searchTimer: ReturnType<typeof setTimeout> | undefined;
  let abortSplitterDrag: (() => void) | null = null;
  let lastLoadedQueryKey = "";

  let selectedProject = "";
  let selectedQuery = "";
  let pendingOpenTarget: PowerQueryModalOpenOptions | null = null;
  let openSeq = 0;
  let filterText = "";
  let groupedView = true;
  let inspectorTab: "steps" | "lineage" = "steps";
  let inspectorOpen = true;
  let modalMaximized = false;
  let savedModalSize: { width: number; height: number } | null = null;
  let previewMaximized = false;
  let suppressEditorSync = false;
  let suppressStoreSync = false;
  const collapsedGroups = new Set<string>();
  let busy = false;
  let diagCursorIndex = 0;
  let diagNavigatedOnce = false;

  // DOM refs inside active modal
  let wbSelect: HTMLSelectElement | null = null;
  let fastCombineBadge: HTMLElement | null = null;
  let treeContainer: HTMLElement | null = null;
  let queryCountEl: HTMLElement | null = null;
  let nameInput: HTMLInputElement | null = null;
  let renameRefsWrap: HTMLElement | null = null;
  let renameRefsCheck: HTMLInputElement | null = null;
  let descInput: HTMLInputElement | null = null;
  let metaLoadEl: HTMLElement | null = null;
  let metaGroupEl: HTMLElement | null = null;
  let metaRefreshedEl: HTMLElement | null = null;
  let applyBtn: HTMLButtonElement | null = null;
  let discardBtn: HTMLButtonElement | null = null;
  let formatBtn: HTMLButtonElement | null = null;
  let openTabBtn: HTMLButtonElement | null = null;
  let refreshBtn: HTMLButtonElement | null = null;
  let dupBtn: HTMLButtonElement | null = null;
  let copyMBtn: HTMLButtonElement | null = null;
  let delBtn: HTMLButtonElement | null = null;
  let newBtn: HTMLButtonElement | null = null;
  let dbWizardBtn: HTMLButtonElement | null = null;
  let refreshAllBtn: HTMLButtonElement | null = null;
  let syncBtn: HTMLButtonElement | null = null;
  let diagFooter: HTMLElement | null = null;
  let inspectorEl: HTMLElement | null = null;
  let inspectorToggleEl: HTMLButtonElement | null = null;
  let inspectorBody: HTMLElement | null = null;
  let modalBodyEl: HTMLElement | null = null;
  let maximizeBtnEl: HTMLButtonElement | null = null;
  let modalResizeObserver: ResizeObserver | null = null;
  let abortWindowResize: (() => void) | null = null;
  let statusEl: HTMLElement | null = null;
  let editorStageEl: HTMLElement | null = null;
  let editorHost: HTMLElement | null = null;
  let emptyEditorEl: HTMLElement | null = null;
  let previewSplitterEl: HTMLElement | null = null;
  let lastLoadedHostFormula = "";

  const clearDomRefs = (): void => {
    wbSelect = null;
    fastCombineBadge = null;
    treeContainer = null;
    queryCountEl = null;
    nameInput = null;
    renameRefsWrap = null;
    renameRefsCheck = null;
    descInput = null;
    metaLoadEl = null;
    metaGroupEl = null;
    metaRefreshedEl = null;
    applyBtn = null;
    discardBtn = null;
    formatBtn = null;
    openTabBtn = null;
    refreshBtn = null;
    dupBtn = null;
    copyMBtn = null;
    delBtn = null;
    newBtn = null;
    dbWizardBtn = null;
    refreshAllBtn = null;
    syncBtn = null;
    diagFooter = null;
    inspectorEl = null;
    inspectorToggleEl = null;
    inspectorBody = null;
    modalBodyEl = null;
    maximizeBtnEl = null;
    statusEl = null;
    editorStageEl = null;
    editorHost = null;
    emptyEditorEl = null;
    previewSplitterEl = null;
  };

  const setStatus = (text: string, isError = false): void => {
    if (!statusEl) return;
    statusEl.textContent = text;
    statusEl.classList.toggle("error", isError);
  };

  const runBusy = async <T>(fn: () => Promise<T>): Promise<T | undefined> => {
    if (busy) return undefined;
    const mySeq = openSeq;
    busy = true;
    syncActionDisabled();
    try {
      return await fn();
    } catch (err) {
      if (modal && openSeq === mySeq) {
        const msg = err instanceof Error ? err.message : String(err);
        setStatus(msg || "Power Query operation failed.", true);
      }
      return undefined;
    } finally {
      busy = false;
      syncActionDisabled();
    }
  };

  const currentWorkbook = (): PowerQueryWorkbook | undefined => {
    const snap = host.store.getSnapshot();
    if (selectedProject) {
      const exact = host.store.findWorkbook(selectedProject);
      if (exact) return exact;
    }
    return snap.workbooks[0];
  };

  const currentQueryItem = (): PowerQueryItem | undefined => {
    const wb = currentWorkbook();
    if (!wb || !selectedQuery) return undefined;
    const lower = selectedQuery.toLowerCase();
    return wb.queries.find((q) => q.name.toLowerCase() === lower);
  };

  const uniqueNameInWorkbook = (wb: PowerQueryWorkbook, base: string): string => {
    const existing = new Set(wb.queries.map((q) => q.name.toLowerCase()));
    if (!existing.has(base.toLowerCase())) return base;
    const stripped = base.replace(/\d+$/, "");
    let n = 1;
    while (existing.has(`${stripped}${n}`.toLowerCase())) n++;
    return `${stripped}${n}`;
  };

  const updateRenameVisibility = (): void => {
    if (!nameInput || !renameRefsWrap) return;
    const changed =
      Boolean(selectedQuery) &&
      nameInput.value.trim() !== "" &&
      nameInput.value.trim() !== selectedQuery;
    renameRefsWrap.hidden = !changed;
  };

  const syncActionDisabled = (): void => {
    const hasWb = Boolean(currentWorkbook());
    const hasQuery = Boolean(currentQueryItem());
    const dirty =
      selectedProject && selectedQuery ? host.store.isDirty(selectedProject, selectedQuery) : false;

    if (applyBtn) {
      applyBtn.disabled = busy || !hasQuery || !dirty;
      applyBtn.textContent = dirty ? "Apply *" : "Apply";
    }
    if (discardBtn) discardBtn.disabled = busy || !hasQuery || !dirty;
    if (formatBtn) formatBtn.disabled = busy || !hasQuery;
    if (refreshBtn) refreshBtn.disabled = busy || !hasQuery;
    if (openTabBtn) openTabBtn.disabled = busy || !hasQuery;
    if (dupBtn) dupBtn.disabled = busy || !hasQuery;
    if (copyMBtn) copyMBtn.disabled = busy || !hasQuery;
    if (delBtn) delBtn.disabled = busy || !hasQuery;
    if (newBtn) newBtn.disabled = busy || !hasWb;
    if (dbWizardBtn) dbWizardBtn.disabled = busy || !hasWb;
    if (refreshAllBtn) refreshAllBtn.disabled = busy || !hasWb;
    if (syncBtn) syncBtn.disabled = busy;
  };

  const renderDiagnosticsBar = (): void => {
    if (!diagFooter || !model || !currentQueryItem()) {
      if (diagFooter) diagFooter.replaceChildren();
      return;
    }
    const matchedDiags =
      selectedProject && selectedQuery
        ? host.store.getDiagnosticsForFormula(selectedProject, selectedQuery, model.getValue())
        : [];
    const diags = matchedDiags !== null ? applyPowerQueryMarkers(model, matchedDiags) : [];
    const errors = diags.filter((d) => d.severity === "error");
    const warnings = diags.filter((d) => d.severity === "warning");
    const infos = diags.filter((d) => d.severity === "info");
    const ordered = [...errors, ...warnings, ...infos];

    if (diagCursorIndex >= ordered.length) {
      diagCursorIndex = 0;
      diagNavigatedOnce = false;
    }

    const frag = document.createDocumentFragment();
    const summary = document.createElement("button");
    summary.type = "button";
    summary.className =
      "pq-diag-summary" +
      (errors.length > 0 ? " has-error" : warnings.length > 0 ? " has-warning" : "");
    const parts: string[] = [];
    if (errors.length > 0 || warnings.length > 0) {
      parts.push(`${errors.length} error${errors.length === 1 ? "" : "s"}`);
      parts.push(`${warnings.length} warning${warnings.length === 1 ? "" : "s"}`);
    }
    if (infos.length > 0) {
      parts.push(`${infos.length} info`);
    }
    summary.textContent =
      ordered.length === 0 ? "No Power Query M syntax or semantic issues" : parts.join(", ");
    summary.disabled = ordered.length === 0;
    summary.title = ordered.length > 0 ? "Click to cycle through diagnostics" : "";
    summary.addEventListener("click", () => {
      if (ordered.length === 0 || !editor) return;
      if (diagNavigatedOnce) {
        diagCursorIndex = (diagCursorIndex + 1) % ordered.length;
      } else {
        diagNavigatedOnce = true;
      }
      const target = ordered[diagCursorIndex]!;
      editor.revealLineInCenter(target.startLine);
      editor.setPosition({ lineNumber: target.startLine, column: target.startColumn });
      editor.focus();
      renderDiagnosticsBar();
    });
    frag.appendChild(summary);

    const activeDiag = ordered[diagCursorIndex] ?? ordered[0];
    if (activeDiag) {
      const preview = document.createElement("span");
      preview.className = "pq-diag-first";
      const idxNote = ordered.length > 1 ? `[${diagCursorIndex + 1}/${ordered.length}] ` : "";
      preview.textContent = `${idxNote}Ln ${activeDiag.startLine}: ${activeDiag.message}`;
      frag.appendChild(preview);
    }
    diagFooter.replaceChildren(frag);
  };

  const highlightActiveStepRow = (): void => {
    if (!inspectorBody || inspectorTab !== "steps" || !editor) return;
    const caretLine = editor.getPosition()?.lineNumber ?? 1;
    const rows = inspectorBody.querySelectorAll<HTMLElement>(".pq-step-row[data-step-line]");
    for (const row of rows) {
      const start = Number(row.dataset.stepLine);
      const end = Number(row.dataset.stepEndLine);
      row.classList.toggle("current", caretLine >= start && caretLine <= end);
    }
  };

  const triggerStepPreview = async (
    stepName: string | null,
    prevStepName: string | null,
  ): Promise<void> => {
    if (!previewPane || !selectedProject || !selectedQuery) return;
    const proj = selectedProject;
    const qName = selectedQuery;
    const reply = await previewPane.triggerPreview(stepName ? "live" : "auto", stepName);
    if (
      !reply ||
      !modal ||
      selectedProject !== proj ||
      selectedQuery !== qName ||
      previewPane?.getActiveStep() !== stepName
    ) {
      return;
    }
    if (prevStepName && !host.store.isPreviewStale(proj, qName, prevStepName)) {
      const prevCached = host.store.getPreview(proj, qName, prevStepName)?.reply;
      previewPane.setDelta(computePreviewDelta(prevCached, reply));
    } else {
      previewPane.setDelta(null);
    }
    if (inspectorTab === "steps") {
      renderInspector();
    }
  };

  const renderInspector = (): void => {
    if (!inspectorBody) return;
    const wb = currentWorkbook();
    const q = currentQueryItem();
    if (!wb || !q || !model) {
      const empty = document.createElement("div");
      empty.className = "pq-empty-note";
      empty.textContent =
        "Select a query to inspect its applied steps, dependencies, and load target.";
      inspectorBody.replaceChildren(empty);
      return;
    }

    if (inspectorTab === "steps") {
      const analysis = getModelMParse(model);
      const caretLine = editor?.getPosition()?.lineNumber ?? 1;
      const activePreviewStep = previewPane?.getActiveStep() ?? null;
      const canPreviewSteps = analysis.queryKind !== "function";
      const frag = document.createDocumentFragment();

      if (analysis.outline.length === 0) {
        const empty = document.createElement("div");
        empty.className = "pq-empty-note";
        empty.textContent = "Single expression (no let ... in steps).";
        frag.appendChild(empty);
      } else {
        const topSteps = analysis.outline;
        const appendStep = (
          item: (typeof analysis.outline)[number],
          depth: number,
          prevTopStepName: string | null,
        ): void => {
          const rowWrap = document.createElement("div");
          rowWrap.className =
            "pq-step-item" + (activePreviewStep === item.name ? " previewing" : "");

          const btn = document.createElement("button");
          btn.type = "button";
          const isCurrent = caretLine >= item.line && caretLine <= item.endLine;
          btn.className =
            "pq-step-row" + (isCurrent ? " current" : "") + (item.isResultStep ? " result" : "");
          btn.style.paddingLeft = `${10 + depth * 14}px`;
          btn.dataset.stepLine = String(item.line);
          btn.dataset.stepEndLine = String(item.endLine);

          const glyph = memberGlyphElement(item.kind);
          const nameSpan = document.createElement("span");
          nameSpan.className = "pq-step-name";
          nameSpan.textContent = item.name;

          const detailSpan = document.createElement("span");
          detailSpan.className = "pq-step-detail";
          detailSpan.textContent = item.isResultStep
            ? item.operation
              ? `${item.operation} · in`
              : "in"
            : item.operation || item.detail || item.kind;

          btn.append(glyph, nameSpan, detailSpan);
          btn.addEventListener("click", () => {
            if (!editor) return;
            editor.revealLineInCenter(item.line);
            editor.setPosition({ lineNumber: item.line, column: 1 });
            editor.focus();
            highlightActiveStepRow();
          });
          rowWrap.appendChild(btn);

          // Top-level `let` steps (on non-function queries) can be previewed directly via Step Time Travel!
          if (canPreviewSteps && depth === 0 && item.kind !== "Parameter") {
            const isPreviewing = activePreviewStep === item.name;
            const eyeBtn = document.createElement("button");
            eyeBtn.type = "button";
            eyeBtn.className =
              "pq-step-preview-btn codicon codicon-eye" + (isPreviewing ? " active" : "");
            eyeBtn.title = isPreviewing
              ? `Return from step '${item.name}' to final query output`
              : `Preview real data at step '${item.name}'`;
            eyeBtn.setAttribute("aria-label", `Preview step ${item.name}`);
            eyeBtn.setAttribute("aria-pressed", String(isPreviewing));
            eyeBtn.addEventListener("click", (ev) => {
              ev.stopPropagation();
              if (isPreviewing) {
                void triggerStepPreview(null, null);
              } else {
                void triggerStepPreview(item.name, prevTopStepName);
              }
            });
            rowWrap.appendChild(eyeBtn);
          }

          frag.appendChild(rowWrap);

          for (const child of item.children) {
            appendStep(child, depth + 1, null);
          }
        };

        for (let idx = 0; idx < topSteps.length; idx++) {
          const prevName = idx > 0 ? topSteps[idx - 1]!.name : null;
          appendStep(topSteps[idx]!, 0, prevName);
        }
      }
      inspectorBody.replaceChildren(frag);
      return;
    }

    // Lineage & Load tab
    const queryRefs = wb.queries.map((item) => ({
      name: item.name,
      formula: host.store.getEffectiveFormula(wb.display, item.name),
    }));
    const lineageMap = computeWorkbookLineage(queryRefs);
    const lineage = lineageMap.get(q.name) ?? { upstream: [], downstream: [], circular: false };

    const frag = document.createDocumentFragment();

    if (lineage.circular) {
      const warn = document.createElement("div");
      warn.className = "pq-lineage-warn";
      warn.textContent = "Circular query reference detected in this dependency chain.";
      frag.appendChild(warn);
    }

    const addSection = (title: string, items: readonly string[], emptyText: string): void => {
      const head = document.createElement("div");
      head.className = "pq-inspector-heading";
      head.textContent = `${title} (${items.length})`;
      frag.appendChild(head);

      if (items.length === 0) {
        const none = document.createElement("div");
        none.className = "pq-empty-note";
        none.textContent = emptyText;
        frag.appendChild(none);
        return;
      }

      for (const targetName of items) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "pq-lineage-link";
        const targetItem = wb.queries.find(
          (item) => item.name.toLowerCase() === targetName.toLowerCase(),
        );
        const targetAnalysis = host.store.getAnalysis(wb.display, targetItem?.name ?? targetName);
        const ic = document.createElement("span");
        ic.className = `codicon ${pqQueryGlyphClass(targetItem?.isParameterQuery === true, targetAnalysis.queryKind)}`;
        const tx = document.createElement("span");
        tx.className = "pq-lineage-link-text";
        tx.textContent = targetName;
        btn.append(ic, tx);
        btn.addEventListener("click", () => {
          selectQueryInternal(wb.display, targetName);
        });
        frag.appendChild(btn);
      }
    };

    addSection(
      "Upstream Dependencies",
      lineage.upstream,
      "No references to other queries in this workbook.",
    );
    addSection(
      "Referenced By (Downstream)",
      lineage.downstream,
      "No other queries in this workbook reference this query.",
    );

    // Load Destination controls (`action=load`)
    const loadHead = document.createElement("div");
    loadHead.className = "pq-inspector-heading";
    loadHead.textContent = "Load Destination";
    frag.appendChild(loadHead);

    const loadForm = document.createElement("div");
    loadForm.className = "pq-load-form";

    const targetSelect = document.createElement("select");
    targetSelect.className = "pq-load-select";
    targetSelect.setAttribute("aria-label", "Load destination");
    for (const [val, label] of [
      ["connectionOnly", "Connection only"],
      ["worksheet", "Worksheet table"],
      ["dataModel", "Data Model"],
      ["worksheetAndModel", "Worksheet + Data Model"],
    ] as const) {
      const opt = document.createElement("option");
      opt.value = val;
      opt.textContent = label;
      targetSelect.appendChild(opt);
    }
    const initialTarget =
      q.connection.loadTarget === "worksheet" ||
      q.connection.loadTarget === "dataModel" ||
      q.connection.loadTarget === "worksheetAndModel"
        ? q.connection.loadTarget
        : "connectionOnly";
    targetSelect.value = initialTarget;

    const sheetRow = document.createElement("div");
    sheetRow.className = "pq-load-sheet-row";
    const sheetInput = document.createElement("input");
    sheetInput.type = "text";
    sheetInput.className = "modal-text-input pq-load-input";
    sheetInput.placeholder = "Sheet (optional)";
    sheetInput.setAttribute("aria-label", "Destination worksheet name");
    const cellInput = document.createElement("input");
    cellInput.type = "text";
    cellInput.className = "modal-text-input pq-load-cell";
    cellInput.placeholder = "A1";
    cellInput.value = "A1";
    cellInput.setAttribute("aria-label", "Destination cell address");
    sheetRow.append(sheetInput, cellInput);

    const syncSheetRow = (): void => {
      const needsSheet =
        targetSelect.value === "worksheet" || targetSelect.value === "worksheetAndModel";
      sheetRow.hidden = !needsSheet;
    };
    syncSheetRow();
    targetSelect.addEventListener("change", syncSheetRow);

    const loadApplyBtn = document.createElement("button");
    loadApplyBtn.type = "button";
    loadApplyBtn.className = "modal-button pq-load-btn";
    loadApplyBtn.textContent = "Apply Load Target";
    loadApplyBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const mySeq = openSeq;
        const proj = wb.display;
        const qName = q.name;
        const target = targetSelect.value as PowerQueryLoadPayload["target"];
        const sheet = sheetInput.value.trim();
        const cell = cellInput.value.trim();
        setStatus(`Loading '${qName}' to ${target}...`);
        suppressStoreSync = true;
        let reply: PowerQueryMutationReply;
        try {
          reply = await host.loadQuery(proj, qName, {
            target,
            ...(sheet ? { sheet } : {}),
            ...(cell ? { cell } : {}),
          });
        } finally {
          suppressStoreSync = false;
        }
        if (reply.ok) {
          host.store.invalidatePreview(proj, qName);
        }
        if (!modal || openSeq !== mySeq) return;
        setStatus(
          reply.ok
            ? (reply.detail ?? `Updated load target for '${qName}'.`)
            : (reply.refusal ?? "Load failed."),
          !reply.ok,
        );
        if (reply.ok) {
          renderTree();
          if (
            selectedProject.toLowerCase() === proj.toLowerCase() &&
            selectedQuery.toLowerCase() === qName.toLowerCase()
          ) {
            loadSelectedIntoEditor(false);
          } else {
            syncActionDisabled();
          }
        }
      });
    });

    loadForm.append(targetSelect, sheetRow, loadApplyBtn);
    frag.appendChild(loadForm);

    const connHead = document.createElement("div");
    connHead.className = "pq-inspector-heading";
    connHead.textContent = "Connection Details";
    frag.appendChild(connHead);

    const rows: [string, string][] = [
      ["Load target", loadTargetLabel(q.connection)],
      ["Connection", q.connection.name ?? "(none)"],
      [
        "Worksheet ranges",
        q.connection.ranges.length > 0 ? q.connection.ranges.join(", ") : "(none)",
      ],
      [
        "Data Model",
        q.connection.inModel
          ? typeof q.connection.recordCount === "number"
            ? `Yes (${q.connection.recordCount.toLocaleString()} rows)`
            : "Yes"
          : "No",
      ],
      ["Last refreshed", q.connection.refreshDate ?? "(never / unknown)"],
      ["Refresh All", q.connection.refreshWithRefreshAll ? "Included" : "Excluded"],
      ["Background refresh", q.connection.backgroundQuery ? "Enabled" : "Synchronous"],
    ];

    const dl = document.createElement("div");
    dl.className = "pq-conn-grid";
    for (const [k, v] of rows) {
      const row = document.createElement("div");
      row.className = "pq-conn-row";
      const keyEl = document.createElement("span");
      keyEl.className = "pq-conn-key";
      keyEl.textContent = k;
      const valEl = document.createElement("span");
      valEl.className = "pq-conn-val";
      valEl.textContent = v;
      row.append(keyEl, valEl);
      dl.appendChild(row);
    }
    frag.appendChild(dl);
    inspectorBody.replaceChildren(frag);
  };

  const renderTree = (): void => {
    if (!treeContainer) return;
    const wb = currentWorkbook();
    const frag = document.createDocumentFragment();

    if (!wb) {
      if (queryCountEl) queryCountEl.textContent = "0";
      const empty = document.createElement("div");
      empty.className = "pq-empty-note";
      empty.textContent = host.store.getSnapshot().refusal ?? "No open Excel workbook found.";
      frag.appendChild(empty);
      treeContainer.replaceChildren(frag);
      return;
    }

    if (queryCountEl) queryCountEl.textContent = String(wb.queries.length);
    if (fastCombineBadge) {
      fastCombineBadge.hidden = !wb.fastCombine;
    }

    const needle = filterText.trim().toLowerCase();
    const filtered = needle
      ? wb.queries.filter(
          (q) =>
            q.name.toLowerCase().includes(needle) ||
            q.description.toLowerCase().includes(needle) ||
            host.store.getEffectiveFormula(wb.display, q.name).toLowerCase().includes(needle),
        )
      : wb.queries;

    if (filtered.length === 0) {
      const empty = document.createElement("div");
      empty.className = "pq-empty-note";
      empty.textContent = needle
        ? `No queries matching "${filterText}".`
        : "No Power Queries in this workbook. Click Create to add one.";
      frag.appendChild(empty);
      treeContainer.replaceChildren(frag);
      return;
    }

    const appendQueryRow = (q: PowerQueryItem, depth: number): void => {
      const analysis = host.store.getAnalysis(wb.display, q.name);
      const isSelected = q.name.toLowerCase() === selectedQuery.toLowerCase();
      const isDirty = host.store.isDirty(wb.display, q.name);
      const diags = host.store.getDiagnostics(wb.display, q.name);
      const errCount = diags.filter((d) => d.severity === "error").length;
      const warnCount = diags.filter((d) => d.severity === "warning").length;
      const issueCount = diags.length;

      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pq-tree-row" + (isSelected ? " active" : "") + (isDirty ? " dirty" : "");
      btn.dataset.queryName = q.name;
      if (isSelected) btn.setAttribute("aria-current", "true");
      btn.style.paddingLeft = `${10 + depth * 14}px`;

      const icon = document.createElement("span");
      const kindIcon = pqQueryGlyphClass(q.isParameterQuery, analysis.queryKind);
      icon.className = `codicon ${kindIcon} pq-tree-icon`;

      const label = document.createElement("span");
      label.className = "pq-tree-name";
      label.textContent = isDirty ? `${q.name} *` : q.name;

      const badge = document.createElement("span");
      badge.className = "pq-tree-badge";
      badge.textContent = loadTargetBadge(q.connection);

      btn.append(icon, label);
      if (issueCount > 0) {
        const err = document.createElement("span");
        err.className = "pq-tree-err" + (errCount > 0 ? "" : warnCount > 0 ? " warn" : " info");
        err.textContent = String(issueCount);
        const parts: string[] = [];
        if (errCount > 0) parts.push(`${errCount} error${errCount === 1 ? "" : "s"}`);
        if (warnCount > 0) parts.push(`${warnCount} warning${warnCount === 1 ? "" : "s"}`);
        const infoCount = issueCount - errCount - warnCount;
        if (infoCount > 0) parts.push(`${infoCount} info`);
        err.title = parts.join(", ");
        btn.appendChild(err);
      }
      btn.appendChild(badge);
      btn.addEventListener("click", () => selectQueryInternal(wb.display, q.name));
      frag.appendChild(btn);
    };

    const liveGroupIds = new Set<string>();
    for (const oneWb of host.store.getSnapshot().workbooks) {
      for (const g of oneWb.groups) liveGroupIds.add(g.id);
    }
    for (const id of [...collapsedGroups]) {
      if (!liveGroupIds.has(id)) collapsedGroups.delete(id);
    }

    if (!groupedView || needle || wb.groups.length === 0) {
      for (const q of filtered) {
        appendQueryRow(q, 0);
      }
      treeContainer.replaceChildren(frag);
      return;
    }

    const { childrenByParent, queriesByGroup } = buildWorkbookQueryHierarchy({
      groups: wb.groups,
      queries: filtered,
    });

    const walk = (parentId: string, depth: number, visited: Set<string>): void => {
      for (const g of childrenByParent.get(parentId) ?? []) {
        if (visited.has(g.id)) continue;
        visited.add(g.id);
        const isOpen = !collapsedGroups.has(g.id);
        const gBtn = document.createElement("button");
        gBtn.type = "button";
        gBtn.className = "pq-tree-group";
        gBtn.dataset.groupId = g.id;
        gBtn.setAttribute("aria-expanded", String(isOpen));
        gBtn.style.paddingLeft = `${8 + depth * 14}px`;
        const chev = document.createElement("span");
        chev.className = `codicon codicon-chevron-${isOpen ? "down" : "right"}`;
        const folder = document.createElement("span");
        folder.className = `codicon codicon-folder${isOpen ? "-opened" : ""}`;
        const gName = document.createElement("span");
        gName.className = "pq-tree-name";
        gName.textContent = g.name;
        gBtn.append(chev, folder, gName);
        gBtn.addEventListener("click", () => {
          const groupId = g.id;
          if (collapsedGroups.has(groupId)) collapsedGroups.delete(groupId);
          else collapsedGroups.add(groupId);
          renderTree();
          treeContainer
            ?.querySelector<HTMLElement>(`.pq-tree-group[data-group-id="${CSS.escape(groupId)}"]`)
            ?.focus();
        });
        frag.appendChild(gBtn);
        if (isOpen) {
          walk(g.id, depth + 1, visited);
          for (const q of queriesByGroup.get(g.id) ?? []) {
            appendQueryRow(q, depth + 1);
          }
        }
      }
    };

    walk("", 0, new Set());
    for (const q of queriesByGroup.get("") ?? []) {
      appendQueryRow(q, 0);
    }

    treeContainer.replaceChildren(frag);
  };

  const updateTreeRowBadgesInPlace = (): void => {
    const wb = currentWorkbook();
    if (!treeContainer || !wb) {
      renderTree();
      return;
    }
    const rows = treeContainer.querySelectorAll<HTMLButtonElement>(".pq-tree-row[data-query-name]");
    if (rows.length === 0) {
      renderTree();
      return;
    }
    for (const btn of rows) {
      const qName = btn.dataset.queryName ?? "";
      if (!qName) continue;
      const isDirty = host.store.isDirty(wb.display, qName);
      btn.classList.toggle("dirty", isDirty);
      const label = btn.querySelector<HTMLElement>(".pq-tree-name");
      if (label) {
        const nextText = isDirty ? `${qName} *` : qName;
        if (label.textContent !== nextText) label.textContent = nextText;
      }
      const diags = host.store.getDiagnostics(wb.display, qName);
      const issueCount = diags.length;
      let errEl = btn.querySelector<HTMLElement>(".pq-tree-err");
      if (issueCount > 0) {
        let errCount = 0;
        let warnCount = 0;
        for (const d of diags) {
          if (d.severity === "error") errCount++;
          else if (d.severity === "warning") warnCount++;
        }
        const infoCount = issueCount - errCount - warnCount;
        const parts: string[] = [];
        if (errCount > 0) parts.push(`${errCount} error${errCount === 1 ? "" : "s"}`);
        if (warnCount > 0) parts.push(`${warnCount} warning${warnCount === 1 ? "" : "s"}`);
        if (infoCount > 0) parts.push(`${infoCount} info`);
        if (!errEl) {
          errEl = document.createElement("span");
          const badge = btn.querySelector(".pq-tree-badge");
          btn.insertBefore(errEl, badge);
        }
        errEl.className = "pq-tree-err" + (errCount > 0 ? "" : warnCount > 0 ? " warn" : " info");
        errEl.textContent = String(issueCount);
        errEl.title = parts.join(", ");
      } else if (errEl) {
        errEl.remove();
      }
    }
  };

  const loadSelectedIntoEditor = (autoLoadedPreview = true): void => {
    const wb = currentWorkbook();
    const q = currentQueryItem();

    const hasQuery = Boolean(wb && q);
    if (editorStageEl) editorStageEl.hidden = previewMaximized;
    if (editorHost) editorHost.hidden = !hasQuery;
    if (emptyEditorEl) emptyEditorEl.hidden = hasQuery;

    if (!wb || !q) {
      if (model) {
        editor?.setModel(null);
        monaco.editor.setModelMarkers(model, POWER_QUERY_MARKER_OWNER, []);
        model.dispose();
        model = null;
      }
      lastLoadedHostFormula = "";
      if (nameInput) {
        nameInput.value = "";
        nameInput.disabled = true;
      }
      if (descInput) {
        descInput.value = "";
        descInput.disabled = true;
      }
      if (metaLoadEl) {
        metaLoadEl.textContent = "";
        metaLoadEl.hidden = true;
      }
      if (metaGroupEl) {
        metaGroupEl.textContent = "";
        metaGroupEl.hidden = true;
      }
      if (metaRefreshedEl) {
        metaRefreshedEl.textContent = "";
        metaRefreshedEl.hidden = true;
      }
      previewPane?.setTargetQuery("", null, null);
      updateRenameVisibility();
      syncActionDisabled();
      renderDiagnosticsBar();
      renderInspector();
      return;
    }

    const draft = host.store.getDraft(wb.display, q.name);
    const effectiveFormula = draft?.formula ?? q.formula;
    const effectiveDesc = draft?.description ?? q.description;
    const effectiveName = draft?.name ?? q.name;
    lastLoadedHostFormula = q.formula;

    const loadedKey = `${wb.display.toLowerCase()}\0${q.name.toLowerCase()}`;
    const switchedQuery = loadedKey !== lastLoadedQueryKey;
    lastLoadedQueryKey = loadedKey;

    if (nameInput) {
      nameInput.disabled = false;
      if (switchedQuery || document.activeElement !== nameInput) {
        nameInput.value = effectiveName;
      }
    }
    if (descInput) {
      descInput.disabled = false;
      if (switchedQuery || document.activeElement !== descInput) {
        descInput.value = effectiveDesc;
      }
    }
    const groupName = q.groupId ? wb.groups.find((g) => g.id === q.groupId)?.name : undefined;
    if (metaGroupEl) {
      metaGroupEl.textContent = groupName ? `Group: ${groupName}` : "Ungrouped";
      metaGroupEl.hidden = false;
    }
    if (metaLoadEl) {
      metaLoadEl.textContent = loadTargetLabel(q.connection);
      metaLoadEl.hidden = false;
    }
    if (metaRefreshedEl) {
      metaRefreshedEl.textContent = q.connection.refreshDate
        ? `Refreshed ${q.connection.refreshDate}`
        : "";
      metaRefreshedEl.hidden = !q.connection.refreshDate;
    }

    if (editor) {
      const targetUri = monaco.Uri.from({
        scheme: PQ_MODAL_URI_SCHEME,
        authority: "doc",
        path: "/active",
        query: new URLSearchParams({ project: wb.display.toLowerCase(), query: q.name }).toString(),
      });
      suppressEditorSync = true;
      try {
        if (model && model.uri.toString() !== targetUri.toString()) {
          editor.setModel(null);
          monaco.editor.setModelMarkers(model, POWER_QUERY_MARKER_OWNER, []);
          model.dispose();
          model = null;
        }
        if (!model) {
          model = monaco.editor.createModel(effectiveFormula, POWER_QUERY_LANGUAGE_ID, targetUri);
          editor.setModel(model);
        } else if (model.getValue() !== effectiveFormula) {
          model.pushEditOperations(
            [],
            [{ range: model.getFullModelRange(), text: effectiveFormula }],
            () => null,
          );
        }
      } finally {
        suppressEditorSync = false;
      }
      editor.layout();
    }

    const cachedPreview = host.store.getPreview(wb.display, q.name, null)?.reply ?? null;
    previewPane?.setTargetQuery(q.name, cachedPreview, null);

    // Tier 1 instant preview: automatically read worksheet/Data Model data (zero Mashup eval, <10ms!)
    // so the user sees live data immediately AND schema-aware M completions activate right away!
    const hasLoadedSource =
      q.connection.loadTarget === "worksheet" ||
      q.connection.loadTarget === "dataModel" ||
      q.connection.loadTarget === "worksheetAndModel";
    if (
      autoLoadedPreview &&
      !cachedPreview &&
      hasLoadedSource &&
      !host.store.isDirty(wb.display, q.name) &&
      !previewPane?.isCollapsed()
    ) {
      void previewPane?.triggerPreview("loaded", null);
    }

    if (host.store.getDiagnosticsForFormula(wb.display, q.name, effectiveFormula) === null) {
      host.analyzeQuery?.(wb.display, q.name, effectiveFormula);
    }

    diagCursorIndex = 0;
    diagNavigatedOnce = false;
    updateRenameVisibility();
    syncActionDisabled();
    renderDiagnosticsBar();
    renderInspector();
  };

  const flushPendingEditSync = (): void => {
    if (editTimer !== undefined) {
      clearTimeout(editTimer);
      editTimer = undefined;
      if (modal && model && selectedProject && selectedQuery) {
        host.syncOpenCodeModel(selectedProject, selectedQuery, model.getValue());
      }
    }
  };

  const selectQueryInternal = (project: string, queryName: string): void => {
    flushPendingEditSync();
    pendingOpenTarget = null;
    const canonProj = host.store.canonicalProject(project);
    selectedProject = canonProj;
    selectedQuery = queryName;
    if (wbSelect) wbSelect.value = canonProj;
    renderTree();
    loadSelectedIntoEditor(true);
  };

  const applyCurrentDraft = async (): Promise<boolean> => {
    let appliedOk = false;
    await runBusy(async () => {
      const wb = currentWorkbook();
      const q = currentQueryItem();
      if (!wb || !q || !model) {
        appliedOk = true;
        return;
      }
      const proj = wb.display;
      const origName = q.name;

      const newFormula = model.getValue();
      const newDesc = descInput?.value ?? q.description;
      const requestedName = (nameInput?.value ?? origName).trim();
      if (!requestedName) {
        setStatus("Query name cannot be empty.", true);
        return;
      }

      if (!host.store.isDirty(proj, origName)) {
        appliedOk = true;
        return;
      }

      const isRename = requestedName !== origName;
      let relatedUpdates: { name: string; formula: string }[] | undefined;
      if (isRename && renameRefsCheck?.checked) {
        const otherQueries = wb.queries
          .filter((other) => other.name !== origName)
          .map((other) => ({
            name: other.name,
            formula: host.store.getEffectiveFormula(proj, other.name),
          }));
        relatedUpdates = computeRelatedQueryRewrites(otherQueries, origName, requestedName).map(
          ({ name, formula }) => ({ name, formula }),
        );
      }

      const selfRewritten = isRename
        ? rewriteQueryReferences(newFormula, origName, requestedName)
        : null;
      const formulaToSave =
        selfRewritten && selfRewritten.count > 0 ? selfRewritten.formula : newFormula;

      setStatus(`Applying '${requestedName}' to ${proj}...`);
      const mySeq = openSeq;
      suppressStoreSync = true;
      let reply: PowerQueryMutationReply;
      try {
        reply = await host.updateQuery(proj, origName, {
          formula: formulaToSave,
          description: newDesc,
          ...(isRename ? { newName: requestedName } : {}),
          ...(relatedUpdates && relatedUpdates.length > 0 ? { relatedUpdates } : {}),
        });
      } finally {
        suppressStoreSync = false;
      }

      if (!modal || openSeq !== mySeq) return;
      if (!reply.ok) {
        setStatus(reply.refusal ?? "Could not update Power Query.", true);
        return;
      }

      appliedOk = true;
      const stillOnSameQuery =
        selectedProject.toLowerCase() === proj.toLowerCase() &&
        selectedQuery.toLowerCase() === origName.toLowerCase();
      const liveFormula =
        stillOnSameQuery && model && !model.isDisposed() ? model.getValue() : newFormula;
      const liveDesc = stillOnSameQuery ? (descInput?.value ?? newDesc) : newDesc;
      const liveName = stillOnSameQuery
        ? (nameInput?.value ?? requestedName).trim()
        : requestedName;
      const editedWhileSaving =
        stillOnSameQuery &&
        (liveFormula !== newFormula || liveDesc !== newDesc || liveName !== requestedName);

      host.store.clearDraft(proj, origName);
      host.setCodeTabDirty?.(proj, origName, false);

      // Clear/sync downstream drafts and open Code View tabs that were updated on rename!
      if (relatedUpdates) {
        for (const dep of relatedUpdates) {
          host.store.clearDraft(proj, dep.name);
          host.syncOpenCodeModel(proj, dep.name, dep.formula);
          host.setCodeTabDirty?.(proj, dep.name, false);
        }
      }

      const finalName = isRename ? requestedName : origName;
      if (stillOnSameQuery && isRename) {
        selectedQuery = requestedName;
      }
      if (editedWhileSaving) {
        const stillDirty = host.store.setDraft(proj, finalName, liveFormula, liveDesc, liveName);
        host.syncOpenCodeModel(proj, finalName, liveFormula);
        host.setCodeTabDirty?.(proj, finalName, stillDirty);
      } else {
        host.syncOpenCodeModel(proj, finalName, formulaToSave);
        host.setCodeTabDirty?.(proj, finalName, false);
      }

      const refNote =
        reply.updatedReferences && reply.updatedReferences > 0
          ? ` (updated ${reply.updatedReferences} dependent quer${reply.updatedReferences === 1 ? "y" : "ies"})`
          : "";
      setStatus(`${reply.detail ?? `Applied '${finalName}'.`}${refNote}`);
      syncWorkbooksDropdown();
      renderTree();
      if (stillOnSameQuery && !editedWhileSaving) {
        loadSelectedIntoEditor(false);
      } else {
        syncActionDisabled();
      }
    });
    return appliedOk;
  };

  const syncWorkbooksDropdown = (): void => {
    if (!wbSelect) return;
    const snap = host.store.getSnapshot();
    const frag = document.createDocumentFragment();
    for (const wb of snap.workbooks) {
      const opt = document.createElement("option");
      opt.value = wb.display;
      opt.textContent = `${wb.display} (${wb.queries.length})`;
      frag.appendChild(opt);
    }
    wbSelect.replaceChildren(frag);
    const activeWb = currentWorkbook();
    if (activeWb) {
      selectedProject = activeWb.display;
      wbSelect.value = activeWb.display;
    }
  };

  const confirmCloseWithDirtyDrafts = (): boolean => {
    const dirtyList = host.store.listDirtyDrafts();
    if (dirtyList.length === 0) {
      flushPendingEditSync();
      return true;
    }

    const dlg = openModal({
      backdropId: "pq-unsaved-backdrop",
      cardId: "pq-unsaved-card",
      label: "Unsaved Power Query changes",
      role: "alertdialog",
    });

    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = "Unsaved Power Query edits";

    const desc = document.createElement("p");
    desc.id = "pq-unsaved-desc";
    desc.className = "pq-confirm-desc";
    const names = dirtyList
      .slice(0, 4)
      .map((d) => d.queryName)
      .join(", ");
    desc.textContent = `${dirtyList.length} quer${dirtyList.length === 1 ? "y has" : "ies have"} unapplied changes (${names}${dirtyList.length > 4 ? ", ..." : ""}). Close and keep drafts in memory, discard them, or keep editing?`;
    dlg.card.setAttribute("aria-describedby", desc.id);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const keepEditingBtn = document.createElement("button");
    keepEditingBtn.type = "button";
    keepEditingBtn.className = "modal-button";
    keepEditingBtn.textContent = "Keep Editing";
    keepEditingBtn.addEventListener("click", () => dlg.forceDismiss());

    const discardCloseBtn = document.createElement("button");
    discardCloseBtn.type = "button";
    discardCloseBtn.className = "modal-button danger";
    discardCloseBtn.textContent = "Discard & Close";
    discardCloseBtn.addEventListener("click", () => {
      for (const item of dirtyList) {
        host.store.clearDraft(item.project, item.queryName);
        const saved = host.store.findQuery(item.project, item.queryName)?.query;
        if (saved) {
          host.syncOpenCodeModel(item.project, item.queryName, saved.formula);
          if (
            host.store.getDiagnosticsForFormula(item.project, item.queryName, saved.formula) ===
            null
          ) {
            host.analyzeQuery?.(item.project, item.queryName, saved.formula);
          }
        }
        host.setCodeTabDirty?.(item.project, item.queryName, false);
      }
      dlg.forceDismiss();
      modal?.forceDismiss();
    });

    const keepDraftsCloseBtn = document.createElement("button");
    keepDraftsCloseBtn.type = "button";
    keepDraftsCloseBtn.className = "modal-button primary";
    keepDraftsCloseBtn.textContent = "Keep Drafts & Close";
    keepDraftsCloseBtn.addEventListener("click", () => {
      // Sync kept modal drafts into any open Code View tabs so switching back or saving
      // from a code tab never sees stale pre-modal text and overwrites the draft.
      for (const item of dirtyList) {
        host.syncOpenCodeModel(item.project, item.queryName, item.draft.formula);
        host.setCodeTabDirty?.(item.project, item.queryName, true);
      }
      dlg.forceDismiss();
      modal?.forceDismiss();
    });

    buttons.append(keepEditingBtn, discardCloseBtn, keepDraftsCloseBtn);
    dlg.card.append(title, desc, buttons);
    keepEditingBtn.focus();
    return false;
  };

  const open = (opts?: PowerQueryModalOpenOptions): void => {
    if (modal) {
      if (opts?.inspectorTab && opts.inspectorTab !== inspectorTab) {
        inspectorTab = opts.inspectorTab;
        const tabBtns = modal.card.querySelectorAll<HTMLButtonElement>(".pq-insp-tab");
        tabBtns[0]?.classList.toggle("active", inspectorTab === "steps");
        tabBtns[0]?.setAttribute("aria-selected", String(inspectorTab === "steps"));
        tabBtns[1]?.classList.toggle("active", inspectorTab === "lineage");
        tabBtns[1]?.setAttribute("aria-selected", String(inspectorTab === "lineage"));
        inspectorBody?.setAttribute(
          "aria-labelledby",
          inspectorTab === "steps" ? "pq-insp-tab-steps" : "pq-insp-tab-lineage",
        );
      }
      if (opts?.project && opts?.queryName) {
        selectQueryInternal(opts.project, opts.queryName);
      } else if (opts?.inspectorTab) {
        renderInspector();
      }
      return;
    }

    // Reset per-open UI state cleanly so stale filter/tab state never leaks across reopens
    const myOpenSeq = ++openSeq;
    filterText = "";
    groupedView = true;
    inspectorTab = opts?.inspectorTab ?? "steps";
    inspectorOpen = window.innerWidth > 960;
    previewMaximized = false;
    diagCursorIndex = 0;
    diagNavigatedOnce = false;
    pendingOpenTarget = opts?.project || opts?.queryName ? opts : null;

    const snap = host.store.getSnapshot();
    const initWb =
      (opts?.project ? host.store.findWorkbook(opts.project) : undefined) ?? snap.workbooks[0];
    selectedProject = initWb?.display ?? "";
    selectedQuery =
      opts?.queryName &&
      initWb?.queries.some((q) => q.name.toLowerCase() === opts.queryName!.toLowerCase())
        ? initWb.queries.find((q) => q.name.toLowerCase() === opts.queryName!.toLowerCase())!.name
        : (initWb?.queries[0]?.name ?? "");

    const editorActionDisposables: monaco.IDisposable[] = [];
    const isNarrowModal = (): boolean => {
      const width = modal?.card.clientWidth || window.innerWidth;
      return width <= 960 || window.innerWidth <= 960;
    };
    const syncInspectorLayout = (): void => {
      const narrow = isNarrowModal();
      modalBodyEl?.classList.toggle("pq-narrow", narrow);
      if (narrow) {
        modalBodyEl?.classList.remove("inspector-collapsed");
        inspectorEl?.classList.toggle("open", inspectorOpen);
      } else {
        inspectorEl?.classList.remove("open");
        modalBodyEl?.classList.toggle("inspector-collapsed", !inspectorOpen);
      }
      if (inspectorToggleEl) {
        inspectorToggleEl.setAttribute("aria-expanded", String(inspectorOpen));
        inspectorToggleEl.classList.toggle("active", inspectorOpen);
        inspectorToggleEl.title = inspectorOpen
          ? "Hide Steps & Lineage Inspector"
          : "Show Steps & Lineage Inspector";
      }
      editor?.layout();
    };

    modal = openModal({
      backdropId: "pq-modal-backdrop",
      cardId: "pq-modal",
      label: "Power Query Explorer and Editor",
      shouldDismissOnEscape: () => {
        if (isNarrowModal() && inspectorOpen) {
          inspectorOpen = false;
          syncInspectorLayout();
          return false;
        }
        return !hasOpenMonacoPopup(editorHost, editor);
      },
      beforeDismiss: () => confirmCloseWithDirtyDrafts(),
      closed: () => {
        openSeq++;
        abortSplitterDrag?.();
        abortSplitterDrag = null;
        abortWindowResize?.();
        abortWindowResize = null;
        modalResizeObserver?.disconnect();
        modalResizeObserver = null;
        if (searchTimer !== undefined) {
          clearTimeout(searchTimer);
          searchTimer = undefined;
        }
        if (editTimer !== undefined) {
          clearTimeout(editTimer);
          editTimer = undefined;
        }
        lastLoadedQueryKey = "";
        unsubStore?.();
        unsubStore = null;
        unsubPreview?.();
        unsubPreview = null;
        unsubSettings?.();
        unsubSettings = null;
        previewPane?.dispose();
        previewPane = null;
        for (const action of editorActionDisposables.splice(0)) {
          action.dispose();
        }
        editor?.dispose();
        editor = null;
        if (model) {
          monaco.editor.setModelMarkers(model, POWER_QUERY_MARKER_OWNER, []);
          model.dispose();
          model = null;
        }
        modal = null;
        pendingOpenTarget = null;
        clearDomRefs();
        host.notifyModalState?.(false);
      },
    });
    host.notifyModalState?.(true);

    const card = modal.card;
    card.dataset.sf = "xl-pq-shell";

    const formatActiveFormula = (): void => {
      if (!editor || !model) return;
      const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
      const original = model.getValue();
      const formatted = formatMDocument(original, indent, model.getEOL());
      if (formatted !== original) {
        editor.pushUndoStop();
        editor.executeEdits("pq-modal-format", [
          { range: model.getFullModelRange(), text: formatted },
        ]);
        editor.pushUndoStop();
      }
      editor.focus();
    };

    // Card-level keyboard shortcuts so Ctrl+S, Ctrl+Enter, and Ctrl+Shift+F work even when focus is outside Monaco
    card.addEventListener("keydown", (ev) => {
      if (ev.defaultPrevented) return;
      const mod = ev.ctrlKey || ev.metaKey;
      if (!mod) return;
      const key = ev.key.toLowerCase();
      if (key === "s" && !ev.shiftKey && !ev.altKey) {
        ev.preventDefault();
        if (
          !busy &&
          selectedProject &&
          selectedQuery &&
          host.store.isDirty(selectedProject, selectedQuery)
        ) {
          void applyCurrentDraft();
        }
      } else if (ev.key === "Enter" && !ev.shiftKey && !ev.altKey) {
        if (!selectedProject || !selectedQuery) return;
        ev.preventDefault();
        void previewPane?.triggerPreview();
      } else if (key === "f" && ev.shiftKey && !ev.altKey) {
        ev.preventDefault();
        formatActiveFormula();
      }
    });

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

    wbSelect = document.createElement("select");
    wbSelect.className = "pq-wb-select";
    wbSelect.setAttribute("aria-label", "Workbook");
    wbSelect.addEventListener("change", () => {
      flushPendingEditSync();
      pendingOpenTarget = null;
      selectedProject = wbSelect!.value;
      const wb = currentWorkbook();
      selectedQuery = wb?.queries[0]?.name ?? "";
      renderTree();
      loadSelectedIntoEditor(true);
    });

    fastCombineBadge = document.createElement("span");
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

    newBtn = document.createElement("button");
    newBtn.type = "button";
    newBtn.className = "modal-button primary";
    newBtn.textContent = "Create";
    newBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const wb = currentWorkbook();
        if (!wb) {
          setStatus("No Excel workbook available.", true);
          return;
        }
        const tpl = TEMPLATES.find((t) => t.id === templateSelect.value) ?? TEMPLATES[0]!;
        const proj = wb.display;
        const name = uniqueNameInWorkbook(wb, tpl.defaultName);
        setStatus(`Creating '${name}'...`);
        const mySeq = openSeq;
        suppressStoreSync = true;
        let reply: PowerQueryMutationReply;
        try {
          reply = await host.createQuery(proj, name, tpl.formula, tpl.description);
        } finally {
          suppressStoreSync = false;
        }
        if (!modal || openSeq !== mySeq) return;
        if (!reply.ok) {
          setStatus(reply.refusal ?? "Could not create query.", true);
          return;
        }
        setStatus(reply.detail ?? `Created '${name}'.`);
        syncWorkbooksDropdown();
        selectQueryInternal(proj, name);
        nameInput?.focus();
        nameInput?.select();
      });
    });

    dbWizardBtn = document.createElement("button");
    dbWizardBtn.type = "button";
    dbWizardBtn.className = "modal-button";
    dbWizardBtn.textContent = "+ Database";
    dbWizardBtn.title =
      "Create a Power Query from SQL Server, SQLite, ODBC, OLE DB, Access, PostgreSQL, MySQL, or Oracle";
    dbWizardBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const mySeq = openSeq;
        const wb = currentWorkbook();
        if (!wb) {
          setStatus("No Excel workbook available.", true);
          return;
        }
        const existingNames = new Set(wb.queries.map((q) => q.name.toLowerCase()));
        const chosen = await openDatabaseWizardModal(
          (base) => uniqueNameInWorkbook(wb, base),
          existingNames,
        );
        if (!chosen || !modal || openSeq !== mySeq) return;
        const proj = wb.display;
        setStatus(`Creating '${chosen.name}'...`);
        suppressStoreSync = true;
        let reply: PowerQueryMutationReply;
        try {
          reply = await host.createQuery(proj, chosen.name, chosen.formula, chosen.description);
        } finally {
          suppressStoreSync = false;
        }
        if (!modal || openSeq !== mySeq) return;
        if (!reply.ok) {
          setStatus(reply.refusal ?? "Could not create database query.", true);
          return;
        }
        setStatus(reply.detail ?? `Created '${chosen.name}'.`);
        syncWorkbooksDropdown();
        selectQueryInternal(proj, chosen.name);
      });
    });

    refreshAllBtn = document.createElement("button");
    refreshAllBtn.type = "button";
    refreshAllBtn.className = "modal-button";
    refreshAllBtn.textContent = "Refresh All";
    refreshAllBtn.title = "Trigger Workbook.RefreshAll in Excel";
    refreshAllBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const mySeq = openSeq;
        const wb = currentWorkbook();
        if (!wb) return;
        setStatus(`Refreshing all connections in ${wb.display}...`);
        const reply = await host.refreshAll(wb.display);
        if (reply.ok) {
          host.store.invalidatePreview(wb.display);
        }
        if (!modal || openSeq !== mySeq) return;
        setStatus(
          reply.ok
            ? (reply.detail ?? "Refreshed all queries.")
            : (reply.refusal ?? "RefreshAll failed."),
          !reply.ok,
        );
      });
    });

    syncBtn = document.createElement("button");
    syncBtn.type = "button";
    syncBtn.className = "modal-button";
    syncBtn.textContent = "Reload";
    syncBtn.title = "Re-read Workbook.Queries from Excel";
    syncBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const mySeq = openSeq;
        setStatus("Reloading Power Queries from Excel...");
        await host.refreshList();
        if (!modal || openSeq !== mySeq) return;
        syncWorkbooksDropdown();
        renderTree();
        loadSelectedIntoEditor(false);
        setStatus("Reloaded from Excel.");
      });
    });

    const inspectorToggleBtn = document.createElement("button");
    inspectorToggleEl = inspectorToggleBtn;
    inspectorToggleBtn.type = "button";
    inspectorToggleBtn.className =
      "pq-icon-btn pq-inspector-toggle codicon codicon-layout-sidebar-right";
    inspectorToggleBtn.title = "Hide Steps & Lineage Inspector";
    inspectorToggleBtn.setAttribute("aria-label", "Toggle Steps & Lineage Inspector");
    inspectorToggleBtn.setAttribute("aria-expanded", String(inspectorOpen));
    inspectorToggleBtn.addEventListener("click", () => {
      inspectorOpen = !inspectorOpen;
      syncInspectorLayout();
    });

    const maximizeBtn = document.createElement("button");
    maximizeBtnEl = maximizeBtn;
    maximizeBtn.type = "button";
    maximizeBtn.className = "pq-icon-btn pq-modal-maximize codicon codicon-screen-full";
    maximizeBtn.title = "Maximize Window";
    maximizeBtn.setAttribute("aria-label", "Maximize Power Query Explorer");
    maximizeBtn.setAttribute("aria-pressed", "false");

    const applyModalGeometry = (): void => {
      if (!modal) return;
      card.classList.toggle("pq-modal-maximized", modalMaximized);
      if (modalMaximized) {
        card.style.width = "";
        card.style.height = "";
      } else if (savedModalSize) {
        const maxW = Math.max(640, window.innerWidth - 16);
        const maxH = Math.max(420, window.innerHeight - 16);
        card.style.width = `${Math.max(640, Math.min(maxW, savedModalSize.width))}px`;
        card.style.height = `${Math.max(420, Math.min(maxH, savedModalSize.height))}px`;
      } else {
        card.style.width = "";
        card.style.height = "";
      }
      if (maximizeBtnEl) {
        maximizeBtnEl.classList.toggle("codicon-screen-full", !modalMaximized);
        maximizeBtnEl.classList.toggle("codicon-screen-normal", modalMaximized);
        maximizeBtnEl.title = modalMaximized ? "Restore Window" : "Maximize Window";
        maximizeBtnEl.setAttribute(
          "aria-label",
          modalMaximized ? "Restore Power Query Explorer" : "Maximize Power Query Explorer",
        );
        maximizeBtnEl.setAttribute("aria-pressed", String(modalMaximized));
      }
      requestAnimationFrame(() => {
        if (!modal) return;
        head.classList.toggle("pq-head-stacked", card.clientWidth > 0 && card.clientWidth < 1040);
        syncInspectorLayout();
      });
    };

    maximizeBtn.addEventListener("click", () => {
      modalMaximized = !modalMaximized;
      applyModalGeometry();
    });

    head.addEventListener("dblclick", (ev) => {
      const target = ev.target as HTMLElement | null;
      if (target?.closest("button, select, input, a")) return;
      modalMaximized = !modalMaximized;
      applyModalGeometry();
    });

    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = "modal-close codicon codicon-close";
    closeBtn.title = "Close (Esc)";
    closeBtn.setAttribute("aria-label", "Close Power Query Explorer");
    closeBtn.addEventListener("click", () => modal?.dismiss());

    const winControls = document.createElement("div");
    winControls.className = "pq-modal-win-controls";
    winControls.append(inspectorToggleBtn, maximizeBtn, closeBtn);

    headActions.append(templateSelect, newBtn, dbWizardBtn, refreshAllBtn, syncBtn);
    head.append(titleWrap, headActions, winControls);

    // --- 3-Pane Body ---
    const body = document.createElement("div");
    body.className = "pq-modal-body";
    body.dataset.sf = "@pq-body";
    modalBodyEl = body;

    // Left: Explorer Sidebar
    const sidebar = document.createElement("div");
    sidebar.className = "pq-modal-sidebar";

    const sideHead = document.createElement("div");
    sideHead.className = "pq-pane-head";
    const sideTitle = document.createElement("span");
    sideTitle.textContent = "Queries";
    queryCountEl = document.createElement("span");
    queryCountEl.className = "pq-count-pill";
    const groupToggleBtn = document.createElement("button");
    groupToggleBtn.type = "button";
    groupToggleBtn.className = "pq-icon-btn codicon codicon-list-tree";
    groupToggleBtn.title = "Toggle Query Groups / Flat list";
    groupToggleBtn.setAttribute("aria-label", "Toggle Query Groups");
    groupToggleBtn.setAttribute("aria-pressed", "true");
    groupToggleBtn.addEventListener("click", () => {
      groupedView = !groupedView;
      groupToggleBtn.className = `pq-icon-btn codicon ${groupedView ? "codicon-list-tree" : "codicon-list-flat"}`;
      groupToggleBtn.setAttribute("aria-pressed", String(groupedView));
      renderTree();
    });
    sideHead.append(sideTitle, queryCountEl, groupToggleBtn);

    const searchInput = document.createElement("input");
    searchInput.type = "search";
    searchInput.className = "modal-text-input pq-search-input";
    searchInput.placeholder = "Filter queries or M code...";
    searchInput.setAttribute("aria-label", "Filter queries or M code");
    searchInput.dataset.escapeClear = "true";
    searchInput.addEventListener("input", () => {
      filterText = searchInput.value;
      if (searchTimer !== undefined) {
        clearTimeout(searchTimer);
        searchTimer = undefined;
      }
      if (filterText.length === 0) {
        renderTree();
      } else {
        searchTimer = setTimeout(() => {
          searchTimer = undefined;
          if (modal) renderTree();
        }, 100);
      }
    });

    treeContainer = document.createElement("div");
    treeContainer.className = "pq-tree-list";

    const sideFoot = document.createElement("div");
    sideFoot.className = "pq-sidebar-foot";

    dupBtn = document.createElement("button");
    dupBtn.type = "button";
    dupBtn.className = "pq-mini-btn";
    dupBtn.textContent = "Duplicate";
    dupBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const wb = currentWorkbook();
        const q = currentQueryItem();
        if (!wb || !q) return;
        const proj = wb.display;
        const origName = q.name;
        const copyName = uniqueNameInWorkbook(wb, `${origName}_Copy`);
        const draft = host.store.getDraft(proj, origName);
        const formula = draft?.formula ?? q.formula;
        const description = draft?.description ?? q.description;
        const mySeq = openSeq;
        suppressStoreSync = true;
        let reply: PowerQueryMutationReply;
        try {
          reply = await host.createQuery(proj, copyName, formula, description);
        } finally {
          suppressStoreSync = false;
        }
        if (!modal || openSeq !== mySeq) return;
        if (!reply.ok) {
          setStatus(reply.refusal ?? "Could not duplicate query.", true);
          return;
        }
        setStatus(`Duplicated '${origName}' as '${copyName}'.`);
        syncWorkbooksDropdown();
        selectQueryInternal(proj, copyName);
      });
    });

    copyMBtn = document.createElement("button");
    copyMBtn.type = "button";
    copyMBtn.className = "pq-mini-btn";
    copyMBtn.textContent = "Copy M";
    copyMBtn.addEventListener("click", () => {
      const text = model?.getValue() ?? "";
      if (!text) return;
      const qName = selectedQuery;
      const clip = navigator.clipboard;
      if (!clip?.writeText) {
        setStatus("Clipboard is unavailable in this host.", true);
        return;
      }
      void clip.writeText(text).then(
        () => setStatus(`Copied M formula for '${qName}'.`),
        () => setStatus("Could not write M formula to clipboard.", true),
      );
    });

    delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "pq-mini-btn danger";
    delBtn.textContent = "Delete";
    delBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const wb = currentWorkbook();
        const q = currentQueryItem();
        if (!wb || !q) return;
        const proj = wb.display;
        const qName = q.name;
        const mySeq = openSeq;
        const choice = await confirmDeletePowerQuery(host.store, proj, qName);
        if (!choice.confirmed || !modal || openSeq !== mySeq) return;
        setStatus(`Deleting '${qName}'...`);
        suppressStoreSync = true;
        let reply: PowerQueryMutationReply;
        try {
          reply = await host.deleteQuery(proj, qName, choice.deleteConnection);
        } finally {
          suppressStoreSync = false;
        }
        if (!modal || openSeq !== mySeq) return;
        if (!reply.ok) {
          setStatus(reply.refusal ?? "Could not delete query.", true);
          return;
        }
        setStatus(reply.detail ?? `Deleted '${qName}'.`);
        syncWorkbooksDropdown();
        const deletedWasSelected =
          selectedProject.toLowerCase() === proj.toLowerCase() &&
          selectedQuery.toLowerCase() === qName.toLowerCase();
        if (deletedWasSelected || !currentQueryItem()) {
          const nextWb = currentWorkbook();
          selectedQuery = nextWb?.queries[0]?.name ?? "";
          renderTree();
          loadSelectedIntoEditor(true);
        } else {
          renderTree();
          syncActionDisabled();
        }
      });
    });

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
    nameInput = document.createElement("input");
    nameInput.id = "pq-modal-name-input";
    nameInput.type = "text";
    nameInput.className = "modal-text-input pq-name-input";
    nameInput.addEventListener("input", () => {
      if (selectedProject && selectedQuery && model) {
        const dirty = host.store.setDraft(
          selectedProject,
          selectedQuery,
          model.getValue(),
          descInput?.value,
          nameInput!.value.trim(),
        );
        host.setCodeTabDirty?.(selectedProject, selectedQuery, dirty);
        updateRenameVisibility();
        syncActionDisabled();
      }
    });
    renameRefsWrap = document.createElement("label");
    renameRefsWrap.className = "pq-rename-refs";
    renameRefsWrap.hidden = true;
    renameRefsCheck = document.createElement("input");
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
    descInput = document.createElement("input");
    descInput.id = "pq-modal-desc-input";
    descInput.type = "text";
    descInput.className = "modal-text-input";
    descInput.placeholder = "Optional query description...";
    descInput.addEventListener("input", () => {
      if (selectedProject && selectedQuery && model) {
        const dirty = host.store.setDraft(
          selectedProject,
          selectedQuery,
          model.getValue(),
          descInput!.value,
          nameInput?.value.trim(),
        );
        host.setCodeTabDirty?.(selectedProject, selectedQuery, dirty);
        syncActionDisabled();
      }
    });
    descRow.append(descLbl, descInput);

    metaGrid.append(nameRow, descRow);

    const editorBar = document.createElement("div");
    editorBar.className = "pq-editor-bar";

    const metaPills = document.createElement("div");
    metaPills.className = "pq-meta-pills";
    metaGroupEl = document.createElement("span");
    metaGroupEl.className = "pq-pill";
    metaLoadEl = document.createElement("span");
    metaLoadEl.className = "pq-pill";
    metaRefreshedEl = document.createElement("span");
    metaRefreshedEl.className = "pq-pill muted";
    metaPills.append(metaGroupEl, metaLoadEl, metaRefreshedEl);

    const editorActions = document.createElement("div");
    editorActions.className = "pq-editor-actions";

    applyBtn = document.createElement("button");
    applyBtn.type = "button";
    applyBtn.className = "modal-button primary";
    applyBtn.textContent = "Apply";
    applyBtn.title = "Write formula, description, and name to Excel (Ctrl+S)";
    applyBtn.addEventListener("click", () => {
      void applyCurrentDraft();
    });

    discardBtn = document.createElement("button");
    discardBtn.type = "button";
    discardBtn.className = "modal-button";
    discardBtn.textContent = "Discard";
    discardBtn.addEventListener("click", () => {
      if (busy || !selectedProject || !selectedQuery) return;
      const proj = selectedProject;
      const qName = selectedQuery;
      host.store.clearDraft(proj, qName);
      host.setCodeTabDirty?.(proj, qName, false);
      const q = currentQueryItem();
      if (q) {
        host.syncOpenCodeModel(proj, qName, q.formula);
      }
      loadSelectedIntoEditor(false);
      updateTreeRowBadgesInPlace();
      setStatus(`Reverted unsaved changes to '${qName}'.`);
    });

    formatBtn = document.createElement("button");
    formatBtn.type = "button";
    formatBtn.className = "modal-button";
    formatBtn.textContent = "Format M";
    formatBtn.title = "Format Power Query M formula (Ctrl+Shift+F)";
    formatBtn.addEventListener("click", () => formatActiveFormula());

    refreshBtn = document.createElement("button");
    refreshBtn.type = "button";
    refreshBtn.className = "modal-button";
    refreshBtn.textContent = "Refresh";
    refreshBtn.addEventListener("click", () => {
      void runBusy(async () => {
        const mySeq = openSeq;
        const q = currentQueryItem();
        if (!selectedProject || !selectedQuery || !q) return;
        const proj = selectedProject;
        const qName = selectedQuery;
        const hasLoaded =
          q.connection.loadTarget === "worksheet" ||
          q.connection.loadTarget === "dataModel" ||
          q.connection.loadTarget === "worksheetAndModel";
        setStatus(`Refreshing '${qName}'...`);
        const reply = await host.refreshQuery(proj, qName);
        if (reply.ok) {
          host.store.invalidatePreview(proj, qName);
        }
        if (!modal || openSeq !== mySeq) return;
        setStatus(
          reply.ok
            ? (reply.detail ?? `Refreshed '${qName}'.`)
            : (reply.refusal ?? "Refresh failed."),
          !reply.ok,
        );
        if (reply.ok && selectedProject === proj && selectedQuery === qName && hasLoaded) {
          void previewPane?.triggerPreview("loaded", null);
        }
      });
    });

    openTabBtn = document.createElement("button");
    openTabBtn.type = "button";
    openTabBtn.className = "modal-button";
    openTabBtn.textContent = "Code Tab";
    openTabBtn.title = "Open this query as a first-class editor tab in the main workspace";
    openTabBtn.addEventListener("click", () => {
      if (!selectedProject || !selectedQuery) return;
      const line = editor?.getPosition()?.lineNumber ?? 1;
      const proj = selectedProject;
      const qName = selectedQuery;
      // Flush any pending debounced edit and sync all dirty drafts into open Code View models
      // before dismissing the modal so the Code Tab sees the exact latest text.
      flushPendingEditSync();
      for (const item of host.store.listDirtyDrafts()) {
        host.syncOpenCodeModel(item.project, item.queryName, item.draft.formula);
        host.setCodeTabDirty?.(item.project, item.queryName, true);
      }
      modal?.forceDismiss();
      host.openInCodeTab(proj, qName, line);
    });

    editorActions.append(applyBtn, discardBtn, formatBtn, refreshBtn, openTabBtn);
    editorBar.append(metaPills, editorActions);

    const editorStage = document.createElement("div");
    editorStageEl = editorStage;
    editorStage.className = "pq-editor-stage";
    editorHost = document.createElement("div");
    editorHost.className = "pq-monaco-host";
    emptyEditorEl = document.createElement("div");
    emptyEditorEl.className = "pq-empty-editor";
    emptyEditorEl.textContent =
      "Select a Power Query on the left or create a new query to edit its M formula.";
    editorStage.append(editorHost, emptyEditorEl);

    diagFooter = document.createElement("div");
    diagFooter.className = "pq-diag-bar";

    // Draggable horizontal splitter between Monaco editor and Live Data Preview pane
    const previewSplitter = document.createElement("div");
    previewSplitterEl = previewSplitter;
    previewSplitter.className = "pq-preview-splitter";
    previewSplitter.tabIndex = 0;
    previewSplitter.setAttribute("role", "separator");
    previewSplitter.setAttribute("aria-orientation", "horizontal");
    previewSplitter.setAttribute("aria-label", "Resize preview pane");
    previewSplitter.title =
      "Drag or use Up/Down arrows to resize preview pane (double-click to reset)";

    const setPreviewMaximized = (next: boolean): void => {
      previewMaximized = next;
      if (editorStageEl) editorStageEl.hidden = next;
      if (previewSplitterEl) previewSplitterEl.hidden = next;
      previewPane?.root.classList.toggle("maximized", next);
      previewPane?.syncMaximizedButton(next);
      if (!next) {
        editor?.layout();
      }
    };

    // Live Data Preview Pane inside the modal workbench!
    previewPane = new PqPreviewPane({
      runPreview: async (reqOpts) => {
        const wb = currentWorkbook();
        const q = currentQueryItem();
        if (!wb || !q) {
          return {
            ok: false,
            source: reqOpts.mode,
            kind: "none",
            elapsedMs: 0,
            draft: false,
            truncated: false,
            refusal: "No query selected.",
          };
        }
        const effectiveFormula =
          model?.getValue() ?? host.store.getEffectiveFormula(wb.display, q.name);
        const isDirty = host.store.isDirty(wb.display, q.name);
        const reply = await host.previewQuery(wb.display, q.name, {
          ...reqOpts,
          ...(isDirty ? { formula: effectiveFormula } : {}),
        });
        if (reply.ok && reqOpts.drillPath.length === 0) {
          host.store.setPreview(wb.display, q.name, reqOpts.step, effectiveFormula, reply);
        }
        return reply;
      },
      onInsertStep: (stepName, mExprTemplate) => {
        if (!editor || !model) return false;
        const indent = " ".repeat(Math.max(1, currentSettings().formatIndentSize));
        const inserted = insertStepIntoMFormulaDetailed(
          model.getValue(),
          stepName,
          mExprTemplate,
          indent,
        );
        if (!inserted) {
          setStatus("Step insertion requires a top-level 'let ... in <Step>' M query.", true);
          return false;
        }
        editor.pushUndoStop();
        editor.executeEdits("pq-preview-insert-step", [
          { range: model.getFullModelRange(), text: inserted.formula },
        ]);
        editor.pushUndoStop();
        editor.focus();
        setStatus(
          `Inserted step '${inserted.stepName}'. Press Ctrl+Enter to preview or Ctrl+S to apply.`,
        );
        return true;
      },
      onStatus: (text, isErr) => setStatus(text, isErr),
      isStale: () =>
        Boolean(
          selectedProject &&
          selectedQuery &&
          host.store.isPreviewStale(
            selectedProject,
            selectedQuery,
            previewPane?.getActiveStep() ?? null,
          ),
        ),
      onStepCleared: () => {
        if (inspectorTab === "steps") renderInspector();
      },
      onCollapsedChange: (collapsed) => {
        if (collapsed && previewMaximized) setPreviewMaximized(false);
        if (previewSplitterEl) previewSplitterEl.hidden = collapsed || previewMaximized;
        editor?.layout();
      },
      onToggleMaximize: () => {
        setPreviewMaximized(!previewMaximized);
        return previewMaximized;
      },
    });

    previewSplitter.addEventListener("dblclick", () => {
      if (!previewPane) return;
      previewPane.root.style.removeProperty("--pq-preview-flex");
      previewPane.root.style.removeProperty("--pq-preview-max-height");
      editor?.layout();
    });
    previewSplitter.addEventListener("keydown", (ev) => {
      if (!previewPane || previewPane.isCollapsed()) return;
      if (ev.key === "ArrowUp" || ev.key === "ArrowDown") {
        ev.preventDefault();
        const step = ev.shiftKey ? 48 : 16;
        const curH = previewPane.root.getBoundingClientRect().height;
        const maxH = Math.max(180, Math.round(main.getBoundingClientRect().height * 0.75));
        const nextH = Math.max(
          110,
          Math.min(maxH, Math.round(curH + (ev.key === "ArrowUp" ? step : -step))),
        );
        previewPane.root.style.setProperty("--pq-preview-flex", `0 0 ${nextH}px`);
        previewPane.root.style.setProperty("--pq-preview-max-height", "none");
        editor?.layout();
      } else if (ev.key === "Home") {
        ev.preventDefault();
        previewPane.root.style.removeProperty("--pq-preview-flex");
        previewPane.root.style.removeProperty("--pq-preview-max-height");
        editor?.layout();
      }
    });
    let dragHeight = 0;
    let dragMaxH = 180;
    abortSplitterDrag = installSplitterDrag(previewSplitter, {
      positionOf: (ev) => ev.clientY,
      canStart: () => Boolean(previewPane && !previewPane.isCollapsed()),
      onStart: () => {
        dragHeight = previewPane?.root.getBoundingClientRect().height ?? 0;
        dragMaxH = Math.max(180, Math.round(main.getBoundingClientRect().height * 0.75));
      },
      apply: (delta) => {
        if (!previewPane) return;
        dragHeight -= delta;
        const nextH = Math.max(110, Math.min(dragMaxH, Math.round(dragHeight)));
        previewPane.root.style.setProperty("--pq-preview-flex", `0 0 ${nextH}px`);
        previewPane.root.style.setProperty("--pq-preview-max-height", "none");
      },
      settle: () => editor?.layout(),
    });

    main.append(metaGrid, editorBar, editorStage, diagFooter, previewSplitter, previewPane.root);

    // Right: Applied Steps (Outline + Step Time Travel) & Lineage / Load Destination
    inspectorEl = document.createElement("div");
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
    stepsTabBtn.className = "pq-insp-tab" + (inspectorTab === "steps" ? " active" : "");
    stepsTabBtn.setAttribute("role", "tab");
    stepsTabBtn.setAttribute("aria-selected", String(inspectorTab === "steps"));
    stepsTabBtn.setAttribute("aria-controls", "pq-inspector-panel");
    stepsTabBtn.textContent = "Applied Steps";

    const lineageTabBtn = document.createElement("button");
    lineageTabBtn.id = "pq-insp-tab-lineage";
    lineageTabBtn.type = "button";
    lineageTabBtn.className = "pq-insp-tab" + (inspectorTab === "lineage" ? " active" : "");
    lineageTabBtn.setAttribute("role", "tab");
    lineageTabBtn.setAttribute("aria-selected", String(inspectorTab === "lineage"));
    lineageTabBtn.setAttribute("aria-controls", "pq-inspector-panel");
    lineageTabBtn.textContent = "Lineage & Load";

    const setInspTab = (tab: "steps" | "lineage"): void => {
      inspectorTab = tab;
      stepsTabBtn.classList.toggle("active", tab === "steps");
      stepsTabBtn.setAttribute("aria-selected", String(tab === "steps"));
      lineageTabBtn.classList.toggle("active", tab === "lineage");
      lineageTabBtn.setAttribute("aria-selected", String(tab === "lineage"));
      inspectorBody?.setAttribute(
        "aria-labelledby",
        tab === "steps" ? stepsTabBtn.id : lineageTabBtn.id,
      );
      renderInspector();
    };
    stepsTabBtn.addEventListener("click", () => setInspTab("steps"));
    lineageTabBtn.addEventListener("click", () => setInspTab("lineage"));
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
              : inspectorTab === "steps"
                ? "lineage"
                : "steps";
        setInspTab(nextTab);
        (nextTab === "steps" ? stepsTabBtn : lineageTabBtn).focus();
      }
    });
    inspTabs.append(stepsTabBtn, lineageTabBtn);

    inspectorBody = document.createElement("div");
    inspectorBody.id = "pq-inspector-panel";
    inspectorBody.className = "pq-inspector-body";
    inspectorBody.dataset.sf = "@body";
    inspectorBody.setAttribute("role", "tabpanel");
    inspectorBody.setAttribute(
      "aria-labelledby",
      inspectorTab === "steps" ? stepsTabBtn.id : lineageTabBtn.id,
    );
    inspectorEl.append(inspTabs, inspectorBody);

    body.append(sidebar, main, inspectorEl);

    // Footer status strip
    const foot = document.createElement("div");
    foot.className = "pq-modal-foot";
    statusEl = document.createElement("span");
    statusEl.className = "pq-status-text";
    statusEl.setAttribute("role", "status");
    statusEl.setAttribute("aria-live", "polite");
    statusEl.textContent =
      "Full Excel Power Query M IntelliSense + Live Data Preview active (Ctrl+Space completions, Ctrl+Enter preview, Ctrl+S apply).";
    foot.appendChild(statusEl);

    card.append(head, body, foot);

    // Edge and corner resize handles for the modal window
    const resizeDirs = ["n", "s", "e", "w", "ne", "nw", "se", "sw"] as const;
    for (const dir of resizeDirs) {
      const handle = document.createElement("div");
      handle.className = `pq-resize-handle pq-resize-${dir}`;
      handle.setAttribute("aria-hidden", "true");
      handle.addEventListener("pointerdown", (downEvent) => {
        if (downEvent.button !== 0 || modalMaximized) return;
        downEvent.preventDefault();
        downEvent.stopPropagation();
        const startX = downEvent.clientX;
        const startY = downEvent.clientY;
        const rect = card.getBoundingClientRect();
        const startW = rect.width;
        const startH = rect.height;
        const hasE = dir.includes("e");
        const hasW = dir.includes("w");
        const hasS = dir.includes("s");
        const hasN = dir.includes("n");
        let rafId = 0;

        try {
          handle.setPointerCapture(downEvent.pointerId);
        } catch {
          // Synthetic pointer events in tests may not have an active pointerId.
        }

        const onMove = (moveEvent: PointerEvent): void => {
          const dx = moveEvent.clientX - startX;
          const dy = moveEvent.clientY - startY;
          const maxW = Math.max(640, window.innerWidth - 16);
          const maxH = Math.max(420, window.innerHeight - 16);
          // Modal is flex-centered in backdrop, so doubling delta keeps the dragged edge under the cursor.
          let nextW = startW;
          let nextH = startH;
          if (hasE) nextW = startW + dx * 2;
          else if (hasW) nextW = startW - dx * 2;
          if (hasS) nextH = startH + dy * 2;
          else if (hasN) nextH = startH - dy * 2;

          nextW = Math.round(Math.max(640, Math.min(maxW, nextW)));
          nextH = Math.round(Math.max(420, Math.min(maxH, nextH)));
          card.style.width = `${nextW}px`;
          card.style.height = `${nextH}px`;
          savedModalSize = { width: nextW, height: nextH };

          if (!rafId) {
            rafId = requestAnimationFrame(() => {
              rafId = 0;
              if (!modal) return;
              head.classList.toggle(
                "pq-head-stacked",
                card.clientWidth > 0 && card.clientWidth < 1040,
              );
              syncInspectorLayout();
            });
          }
        };

        const cleanup = (): void => {
          if (rafId) {
            cancelAnimationFrame(rafId);
            rafId = 0;
          }
          handle.removeEventListener("pointermove", onMove);
          handle.removeEventListener("pointerup", onUp);
          handle.removeEventListener("pointercancel", onUp);
          handle.removeEventListener("lostpointercapture", onUp);
          try {
            if (handle.hasPointerCapture(downEvent.pointerId)) {
              handle.releasePointerCapture(downEvent.pointerId);
            }
          } catch {
            // ignore
          }
          if (abortWindowResize === cleanup) {
            abortWindowResize = null;
          }
        };

        const onUp = (): void => {
          cleanup();
          editor?.layout();
        };

        abortWindowResize?.();
        abortWindowResize = cleanup;
        handle.addEventListener("pointermove", onMove);
        handle.addEventListener("pointerup", onUp);
        handle.addEventListener("pointercancel", onUp);
        handle.addEventListener("lostpointercapture", onUp);
      });
      card.appendChild(handle);
    }

    if (typeof ResizeObserver !== "undefined") {
      modalResizeObserver = new ResizeObserver(() => {
        if (!modal) return;
        head.classList.toggle("pq-head-stacked", card.clientWidth > 0 && card.clientWidth < 1040);
        syncInspectorLayout();
      });
      modalResizeObserver.observe(card);
    }

    applyModalGeometry();

    // Mount Monaco editor with full M IntelliSense
    const settings = currentSettings();
    editor = monaco.editor.create(editorHost, {
      model: null,
      language: POWER_QUERY_LANGUAGE_ID,
      theme: effectiveTheme(settings.theme),
      automaticLayout: true,
      fontFamily: editorFontFamilyCss(settings),
      fontSize: editorFontPixels(settings),
      tabSize: settings.formatIndentSize,
      insertSpaces: true,
      minimap: { enabled: false },
      lineNumbers: "on",
      wordWrap: "off",
      scrollBeyondLastLine: false,
      quickSuggestions: { other: true, comments: false, strings: false },
      suggestOnTriggerCharacters: true,
      parameterHints: { enabled: true },
      hover: { enabled: "on", delay: 180 },
      fixedOverflowWidgets: true,
    });

    unsubSettings = onSettingsApplied((next) => {
      editor?.updateOptions({
        fontFamily: editorFontFamilyCss(next),
        fontSize: editorFontPixels(next),
        tabSize: next.formatIndentSize,
      });
    });

    // Scope modal shortcuts to this editor instance via a context key and dispose them on close
    // so they never hijack Ctrl+S / Ctrl+Enter / Ctrl+Shift+F in other Monaco editors.
    editor.createContextKey("xlidePqModalEditor", true);
    editorActionDisposables.push(
      editor.addAction({
        id: "xlide.pqModal.apply",
        label: "Apply Power Query",
        keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS],
        precondition: "xlidePqModalEditor",
        run: () => {
          if (
            !busy &&
            selectedProject &&
            selectedQuery &&
            host.store.isDirty(selectedProject, selectedQuery)
          ) {
            void applyCurrentDraft();
          }
        },
      }),
      editor.addAction({
        id: "xlide.pqModal.preview",
        label: "Refresh Power Query Preview",
        keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.Enter],
        precondition: "xlidePqModalEditor",
        run: () => {
          void previewPane?.triggerPreview();
        },
      }),
      editor.addAction({
        id: "xlide.pqModal.format",
        label: "Format Power Query M Formula",
        keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyF],
        precondition: "xlidePqModalEditor",
        run: () => {
          formatActiveFormula();
        },
      }),
    );

    editor.onDidChangeModelContent(() => {
      if (suppressEditorSync || !model || !selectedProject || !selectedQuery) return;
      const proj = selectedProject;
      const qName = selectedQuery;
      const value = model.getValue();
      const dirty = host.store.setDraft(
        proj,
        qName,
        value,
        descInput?.value,
        nameInput?.value.trim(),
      );
      host.setCodeTabDirty?.(proj, qName, dirty);
      syncActionDisabled();
      previewPane?.refreshStaleIndicator(true);
      if (editTimer !== undefined) clearTimeout(editTimer);
      editTimer = setTimeout(() => {
        editTimer = undefined;
        if (!modal || !model || selectedProject !== proj || selectedQuery !== qName) return;
        const text = model.getValue();
        host.syncOpenCodeModel(proj, qName, text);
        // Never wipe in-progress Load Destination form inputs while typing in the editor.
        if (!(inspectorTab === "lineage" && inspectorBody?.contains(document.activeElement))) {
          const prevScroll = inspectorBody?.scrollTop ?? 0;
          renderInspector();
          if (inspectorBody) inspectorBody.scrollTop = prevScroll;
        }
      }, 150);
    });

    editor.onDidChangeCursorPosition(() => {
      if (inspectorTab === "steps") {
        highlightActiveStepRow();
      }
    });

    syncWorkbooksDropdown();
    renderTree();
    loadSelectedIntoEditor(true);

    // Set initial accessible focus inside the modal
    if (selectedQuery && editor) {
      editor.focus();
    } else {
      searchInput.focus();
    }

    unsubPreview = host.store.onPreviewChanged(() => {
      if (modal) {
        previewPane?.refreshStaleIndicator();
      }
    });

    unsubStore = host.store.onChanged((reason) => {
      if (!modal || suppressStoreSync) return;
      if (reason === "draft" || reason === "diagnostics") {
        // Lightweight in-place update: never wipe the tree DOM or reset Lineage/Load inputs on every keystroke!
        updateTreeRowBadgesInPlace();
        syncActionDisabled();
        if (reason === "diagnostics") {
          renderDiagnosticsBar();
        }
        return;
      }
      syncWorkbooksDropdown();
      const wb = currentWorkbook();
      const q = currentQueryItem();
      if (!q && wb && wb.queries.length > 0 && selectedQuery) {
        // Selected query was deleted externally; pick first available query
        selectedQuery = wb.queries[0]!.name;
        loadSelectedIntoEditor(true);
      } else if (!q && selectedQuery) {
        selectedQuery = "";
        loadSelectedIntoEditor(false);
      } else if (wb && q && q.formula !== lastLoadedHostFormula) {
        // External edit/refresh arrived from Excel or HTTP API
        if (!host.store.isDirty(wb.display, q.name)) {
          loadSelectedIntoEditor(false);
        } else {
          setStatus(
            `'${q.name}' changed in Excel while you have unsaved edits. Click Discard to reload or Apply to overwrite.`,
            true,
          );
        }
      } else {
        // Refresh metadata pills (load target, refresh date, group) without resetting editor or active form inputs
        if (wb && q) {
          const groupName = q.groupId ? wb.groups.find((g) => g.id === q.groupId)?.name : undefined;
          if (metaGroupEl) {
            metaGroupEl.textContent = groupName ? `Group: ${groupName}` : "Ungrouped";
            metaGroupEl.hidden = false;
          }
          if (metaLoadEl) {
            metaLoadEl.textContent = loadTargetLabel(q.connection);
            metaLoadEl.hidden = false;
          }
          if (metaRefreshedEl) {
            metaRefreshedEl.textContent = q.connection.refreshDate
              ? `Refreshed ${q.connection.refreshDate}`
              : "";
            metaRefreshedEl.hidden = !q.connection.refreshDate;
          }
          const activeInInspector = inspectorBody?.contains(document.activeElement) ?? false;
          if (inspectorTab === "lineage" && !activeInInspector) renderInspector();
        }
      }
      renderTree();
      syncActionDisabled();
    });

    // Fetch fresh Excel state on open while preserving any explicit pre-hydration target!
    void host
      .refreshList()
      .then(() => {
        if (!modal || openSeq !== myOpenSeq) return;
        const prevProject = selectedProject;
        const prevQuery = selectedQuery;
        syncWorkbooksDropdown();
        if (pendingOpenTarget) {
          const targetWb = pendingOpenTarget.project
            ? host.store.findWorkbook(pendingOpenTarget.project)
            : currentWorkbook();
          if (targetWb) {
            selectedProject = targetWb.display;
            if (wbSelect) wbSelect.value = targetWb.display;
            if (pendingOpenTarget.queryName) {
              const found = targetWb.queries.find(
                (q) => q.name.toLowerCase() === pendingOpenTarget!.queryName!.toLowerCase(),
              );
              if (found) selectedQuery = found.name;
            }
          }
          pendingOpenTarget = null;
        }
        if (!selectedQuery) {
          const wb = currentWorkbook();
          selectedQuery = wb?.queries[0]?.name ?? "";
        }
        renderTree();
        if (
          selectedProject !== prevProject ||
          selectedQuery !== prevQuery ||
          (!model && Boolean(selectedQuery))
        ) {
          loadSelectedIntoEditor(true);
        }
      })
      .catch((err) => {
        if (modal && openSeq === myOpenSeq) {
          setStatus(err instanceof Error ? err.message : String(err), true);
        }
      });
  };

  return {
    open,
    close: () => modal?.dismiss(),
    selectQuery: (project, queryName) => {
      if (modal) {
        selectQueryInternal(project, queryName);
      } else {
        open({ project, queryName });
      }
    },
    applyCurrent: () => applyCurrentDraft(),
    isOpen: () => modal !== null,
    state: () => ({
      open: modal !== null,
      project: modal && selectedProject ? selectedProject : null,
      queryName: modal && selectedQuery ? selectedQuery : null,
    }),
    resolveModalContext: (targetModel) => {
      if (model && targetModel === model && selectedProject && selectedQuery) {
        return { project: selectedProject, queryName: selectedQuery };
      }
      return null;
    },
  };
}
