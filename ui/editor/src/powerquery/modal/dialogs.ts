import { isImeComposing, uiT } from "../../i18n.js";
import { createModalCloseButton, openModal, type OpenModal } from "../../modal.js";
import { escapeMStringLiteral } from "../mCatalog.js";
import { computeWorkbookLineage } from "../mLineage.js";
import type { PowerQueryStore } from "../pqStore.js";
import type { PowerQueryModalHost } from "./types.js";
import { sf } from "../../sf.js";

export type DatabaseConnectorKind =
  "sqlserver" | "sqlite" | "odbc" | "oledb" | "access" | "postgresql" | "mysql" | "oracle";

export interface DatabaseWizardSpec {
  readonly kind: DatabaseConnectorKind;
  readonly server?: string;
  readonly database?: string;
  readonly connectionString?: string;
  readonly filePath?: string;
  readonly sqlQuery?: string;
}

/** Builds a ready-to-run Power Query M database connector formula with safe M string escaping. */
export function buildDatabaseQueryFormula(spec: DatabaseWizardSpec): {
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
        description: uiT("ui.vbide.pq.db.desc.sqlserver"),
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
        description: uiT("ui.vbide.pq.db.desc.sqlite"),
        formula: sql
          ? `let\r\n    Source = Odbc.Query("${sqliteConn}", "${sqlEsc}")\r\nin\r\n    Source`
          : `let\r\n    Source = Odbc.DataSource("${sqliteConn}", [HierarchicalNavigation=true])\r\nin\r\n    Source`,
      };
    }
    case "odbc":
      return {
        defaultName: "OdbcQuery1",
        description: uiT("ui.vbide.pq.db.desc.odbc"),
        formula: sql
          ? `let\r\n    Source = Odbc.Query("${connStr}", "${sqlEsc}")\r\nin\r\n    Source`
          : `let\r\n    Source = Odbc.DataSource("${connStr}", [HierarchicalNavigation=true])\r\nin\r\n    Source`,
      };
    case "oledb":
      return {
        defaultName: "OleDbQuery1",
        description: uiT("ui.vbide.pq.db.desc.oledb"),
        formula: sql
          ? `let\r\n    Source = OleDb.Query("${connStr}", "${sqlEsc}")\r\nin\r\n    Source`
          : `let\r\n    Source = OleDb.DataSource("${connStr}")\r\nin\r\n    Source`,
      };
    case "access":
      return {
        defaultName: "AccessQuery1",
        description: uiT("ui.vbide.pq.db.desc.access"),
        formula: `let\r\n    Source = Access.Database(File.Contents("${filePath}"), [CreateNavigationProperties=true])\r\nin\r\n    Source`,
      };
    case "postgresql":
      return {
        defaultName: "PostgresQuery1",
        description: uiT("ui.vbide.pq.db.desc.postgresql"),
        formula: sql
          ? `let\r\n    Source = PostgreSQL.Database("${server}", "${database}", [Query="${sqlEsc}"])\r\nin\r\n    Source`
          : `let\r\n    Source = PostgreSQL.Database("${server}", "${database}")\r\nin\r\n    Source`,
      };
    case "mysql":
      return {
        defaultName: "MySqlQuery1",
        description: uiT("ui.vbide.pq.db.desc.mysql"),
        formula: sql
          ? `let\r\n    Source = MySQL.Database("${server}", "${database}", [Query="${sqlEsc}"])\r\nin\r\n    Source`
          : `let\r\n    Source = MySQL.Database("${server}", "${database}")\r\nin\r\n    Source`,
      };
    case "oracle":
      return {
        defaultName: "OracleQuery1",
        description: uiT("ui.vbide.pq.db.desc.oracle"),
        formula: sql
          ? `let\r\n    Source = Oracle.Database("${server}", [Query="${sqlEsc}"])\r\nin\r\n    Source`
          : `let\r\n    Source = Oracle.Database("${server}", [HierarchicalNavigation=true])\r\nin\r\n    Source`,
      };
  }
}

const DB_CONNECTOR_OPTIONS: readonly {
  kind: DatabaseConnectorKind;
  label: string;
  labelKey?: string;
}[] = [
  { kind: "sqlserver", label: "SQL Server" },
  { kind: "sqlite", label: "SQLite (ODBC)" },
  {
    kind: "odbc",
    label: "ODBC (DSN / Connection String)",
    labelKey: "ui.vbide.pq.db.label.odbc",
  },
  { kind: "oledb", label: "OLE DB" },
  { kind: "access", label: "Microsoft Access" },
  { kind: "postgresql", label: "PostgreSQL" },
  { kind: "mysql", label: "MySQL" },
  { kind: "oracle", label: "Oracle" },
];

export function openDatabaseWizardModal(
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
      label: uiT("ui.vbide.pq.dbWizard.title"),
      role: "dialog",
      closed: () => finish(null),
    });

    const head = document.createElement("div");
    head.className = "modal-head";
    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = uiT("ui.vbide.pq.dbWizard.title");
    const closeBtn = createModalCloseButton({
      ariaLabel: uiT("ui.vbide.pq.close"),
      onClose: () => dlg.dismiss(),
    });
    head.append(title, closeBtn);

    const form = document.createElement("div");
    form.className = "pq-db-wizard-body";

    const kindSelect = document.createElement("select");
    kindSelect.id = "pq-db-kind";
    kindSelect.dataset.sf = sf("xl-select");
    kindSelect.className = "pq-template-select";
    for (const opt of DB_CONNECTOR_OPTIONS) {
      const el = document.createElement("option");
      el.value = opt.kind;
      el.textContent = opt.labelKey ? uiT(opt.labelKey) : opt.label;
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
    serverInput.placeholder = uiT("ui.vbide.pq.dbWizard.serverPlaceholder");

    const dbInput = document.createElement("input");
    dbInput.id = "pq-db-database";
    dbInput.type = "text";
    dbInput.className = "modal-text-input";
    dbInput.placeholder = uiT("ui.vbide.pq.dbWizard.databasePlaceholder");

    const connInput = document.createElement("input");
    connInput.id = "pq-db-conn";
    connInput.type = "text";
    connInput.className = "modal-text-input";
    connInput.placeholder = uiT("ui.vbide.pq.dbWizard.connPlaceholder");

    const fileInput = document.createElement("input");
    fileInput.id = "pq-db-file";
    fileInput.type = "text";
    fileInput.className = "modal-text-input";
    fileInput.placeholder = uiT("ui.vbide.pq.dbWizard.accessFilePlaceholder");

    const sqlInput = document.createElement("textarea");
    sqlInput.id = "pq-db-sql";
    sqlInput.className = "modal-text-input pq-db-sql";
    sqlInput.rows = 3;
    sqlInput.placeholder = uiT("ui.vbide.pq.dbWizard.sqlPlaceholder");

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
      fileInput.placeholder =
        kind === "sqlite"
          ? uiT("ui.vbide.pq.dbWizard.sqliteFilePlaceholder")
          : uiT("ui.vbide.pq.dbWizard.accessFilePlaceholder");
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
    cancelBtn.textContent = uiT("ui.vbide.common.cancel");
    cancelBtn.addEventListener("click", () => dlg.dismiss());

    const submit = (): void => {
      const built = buildDatabaseQueryFormula(currentSpec());
      const chosen = nameInput.value.trim();
      if (!chosen) {
        errEl.textContent = uiT("ui.vbide.pq.dbWizard.emptyName");
        errEl.hidden = false;
        nameInput.focus();
        return;
      }
      if (existingNames.has(chosen.toLowerCase())) {
        errEl.textContent = uiT("ui.vbide.pq.dbWizard.duplicateName", { name: chosen });
        errEl.hidden = false;
        nameInput.focus();
        nameInput.select();
        return;
      }
      finish({ name: chosen, formula: built.formula, description: built.description });
      dlg.dismiss();
    };

    form.addEventListener("keydown", (ev) => {
      if (isImeComposing(ev) || ev.key !== "Enter") return;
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
    createBtn.textContent = uiT("ui.vbide.pq.dbWizard.createQuery");
    createBtn.addEventListener("click", submit);

    buttons.append(cancelBtn, createBtn);
    dlg.card.append(head, form, buttons);
    kindSelect.focus();
  });
}

export const TEMPLATES: readonly {
  id: string;
  label: string;
  labelKey: string;
  defaultName: string;
  formula: string;
  description: string;
  descriptionKey?: string;
}[] = [
  {
    id: "blank",
    label: "Blank Query",
    labelKey: "ui.vbide.pq.template.blank",
    defaultName: "Query1",
    formula: 'let\r\n    Source = ""\r\nin\r\n    Source',
    description: "",
  },
  {
    id: "table",
    label: "From Excel Table",
    labelKey: "ui.vbide.pq.template.table",
    defaultName: "TableQuery1",
    formula:
      'let\r\n    Source = Excel.CurrentWorkbook(){[Name="Table1"]}[Content]\r\nin\r\n    Source',
    description: "Loads an Excel table from the current workbook.",
    descriptionKey: "ui.vbide.pq.template.tableDesc",
  },
  {
    id: "parameter",
    label: "Parameter",
    labelKey: "ui.vbide.pq.template.parameter",
    defaultName: "Param1",
    formula: '"Value" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]',
    description: "Power Query parameter.",
    descriptionKey: "ui.vbide.pq.template.parameterDesc",
  },
  {
    id: "function",
    label: "Custom Function",
    labelKey: "ui.vbide.pq.template.function",
    defaultName: "fnTransform",
    formula:
      "(input as text) as text =>\r\nlet\r\n    Cleaned = Text.Trim(input)\r\nin\r\n    Cleaned",
    description: "Reusable M function.",
    descriptionKey: "ui.vbide.pq.template.functionDesc",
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
      label: uiT("ui.vbide.pq.delete.title", { name: queryName }),
      role: "alertdialog",
      closed: () => finish(false, false),
    });

    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = uiT("ui.vbide.pq.delete.title", { name: queryName });

    const desc = document.createElement("p");
    desc.id = "pq-delete-desc";
    desc.className = "pq-confirm-desc";
    desc.textContent = uiT("ui.vbide.pq.delete.desc");
    dlg.card.setAttribute("aria-describedby", desc.id);

    dlg.card.append(title, desc);

    if (isDirty) {
      const dirtyWarn = document.createElement("p");
      dirtyWarn.className = "pq-confirm-warn";
      dirtyWarn.textContent = uiT("ui.vbide.pq.delete.dirtyWarn");
      dlg.card.appendChild(dirtyWarn);
    }

    if (downstream.length > 0) {
      const depWarn = document.createElement("p");
      depWarn.className = "pq-confirm-warn";
      const listPreview =
        downstream.slice(0, 6).join(", ") +
        (downstream.length > 6
          ? `, ${uiT("ui.vbide.pq.delete.moreCount", { count: downstream.length - 6 })}`
          : "");
      depWarn.textContent =
        downstream.length === 1
          ? uiT("ui.vbide.pq.delete.downstreamOne", { queries: listPreview })
          : uiT("ui.vbide.pq.delete.downstreamMany", {
              count: downstream.length,
              queries: listPreview,
            });
      dlg.card.appendChild(depWarn);
    }

    const connLabel = document.createElement("label");
    connLabel.className = "pq-confirm-check";
    const connCheck = document.createElement("input");
    connCheck.type = "checkbox";
    connCheck.checked = true;
    const connText = document.createElement("span");
    connText.textContent = uiT("ui.vbide.pq.delete.removeConnection");
    connLabel.append(connCheck, connText);
    dlg.card.appendChild(connLabel);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "modal-button";
    cancelBtn.textContent = uiT("ui.vbide.common.cancel");
    cancelBtn.addEventListener("click", () => {
      finish(false, false);
      dlg.forceDismiss();
    });

    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "modal-button danger";
    delBtn.textContent = uiT("ui.vbide.pq.delete.confirm");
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

export function confirmCloseWithDirtyDrafts(
  host: PowerQueryModalHost,
  modal: OpenModal | null,
  flushPendingEditSync: () => void,
): boolean {
  const dirtyList = host.store.listDirtyDrafts();
  if (dirtyList.length === 0) {
    flushPendingEditSync();
    return true;
  }

  const dlg = openModal({
    backdropId: "pq-unsaved-backdrop",
    cardId: "pq-unsaved-card",
    label: uiT("ui.vbide.pq.unsaved.title"),
    role: "alertdialog",
  });

  const title = document.createElement("h3");
  title.className = "modal-title";
  title.textContent = uiT("ui.vbide.pq.unsaved.title");

  const desc = document.createElement("p");
  desc.id = "pq-unsaved-desc";
  desc.className = "pq-confirm-desc";
  const names = dirtyList
    .slice(0, 4)
    .map((d) => d.queryName)
    .join(", ");
  const namesDisplay = dirtyList.length > 4 ? `${names}, ...` : names;
  desc.textContent =
    dirtyList.length === 1
      ? uiT("ui.vbide.pq.unsaved.descOne", { names: namesDisplay })
      : uiT("ui.vbide.pq.unsaved.descMany", { count: dirtyList.length, names: namesDisplay });
  dlg.card.setAttribute("aria-describedby", desc.id);

  const buttons = document.createElement("div");
  buttons.className = "modal-buttons";

  const keepEditingBtn = document.createElement("button");
  keepEditingBtn.type = "button";
  keepEditingBtn.className = "modal-button";
  keepEditingBtn.textContent = uiT("ui.vbide.pq.unsaved.keepEditing");
  keepEditingBtn.addEventListener("click", () => dlg.forceDismiss());

  const discardCloseBtn = document.createElement("button");
  discardCloseBtn.type = "button";
  discardCloseBtn.className = "modal-button danger";
  discardCloseBtn.textContent = uiT("ui.vbide.pq.unsaved.discardClose");
  discardCloseBtn.addEventListener("click", () => {
    for (const item of dirtyList) {
      host.store.clearDraft(item.project, item.queryName);
      const saved = host.store.findQuery(item.project, item.queryName)?.query;
      if (saved) {
        host.syncOpenCodeModel(item.project, item.queryName, saved.formula);
        if (
          host.store.getDiagnosticsForFormula(item.project, item.queryName, saved.formula) === null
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
  keepDraftsCloseBtn.textContent = uiT("ui.vbide.pq.unsaved.keepDraftsClose");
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
}
