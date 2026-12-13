/*
 * Live Excel verification for Power Query: Workbook.Queries CRUD, Code View tab,
 * Monaco M IntelliSense & diagnostics, Explorer tree, Outline steps, full Modal Power Query
 * Explorer/Editor workbench, and COM wrapper leak hygiene.
 */
import { open, reporter, waitFor } from "./xlide-api.mjs";

const { check, done } = reporter();
const api = await open();

const queryA = "XlideProbeBase";
const queryB = "XlideProbeChild";
const queryARenamed = "XlideProbeBase Renamed";

const formulaA = 'let\r\n    Source = #table({"Id", "Amount"}, {{1, 100}, {2, 250}})\r\nin\r\n    Source';
const formulaB = 'let\r\n    Source = XlideProbeBase,\r\n    Filtered = Table.SelectRows(Source, each [Amount] > 120)\r\nin\r\n    Filtered';

const statsBefore = await api.stats();

try {
  // 1. List Power Queries on the live Excel workbook
  const initial = await api.powerQuery({ action: "list" });
  check("powerquery list succeeds in Excel", initial.ok === true && initial.supported === true, JSON.stringify(initial));
  const workbook = initial.workbooks?.[0];
  check("at least one Excel workbook is reported", Boolean(workbook?.display), JSON.stringify(initial));
  const project = workbook?.display;

  // Clean up any leftover probe queries from an interrupted run
  for (const stale of [queryA, queryB, queryARenamed]) {
    if (workbook?.queries?.some((q) => q.name.toLowerCase() === stale.toLowerCase())) {
      await api.powerQuery({ action: "close", project, name: stale }).catch(() => {});
      await api.powerQuery({ action: "delete", project, name: stale, deleteConnection: 1 });
    }
  }

  // 2. Create two linked Power Queries
  const createdA = await api.powerQuery({
    action: "create",
    project,
    body: { name: queryA, formula: formulaA, description: "Base probe table" },
  });
  check("create base query succeeds", createdA.ok === true, JSON.stringify(createdA));

  const createdB = await api.powerQuery({
    action: "create",
    project,
    body: { name: queryB, formula: formulaB, description: "Child probe query" },
  });
  check("create dependent query succeeds", createdB.ok === true, JSON.stringify(createdB));

  // 3. Verify list reads back both formulas and descriptions
  const listed = await api.powerQuery({ action: "list", project });
  const wbAfter = listed.workbooks?.find((w) => w.display === project);
  const foundA = wbAfter?.queries?.find((q) => q.name === queryA);
  const foundB = wbAfter?.queries?.find((q) => q.name === queryB);
  check("created queries appear in Workbook.Queries", Boolean(foundA && foundB), JSON.stringify(wbAfter?.queries?.map((q) => q.name)));
  check("description round-trips through WorkbookQuery.Description", foundA?.description === "Base probe table", foundA?.description ?? "(none)");

  // 4. Open query in Code View tab and verify tab strip, Monaco language, PqCodeBar, and Explorer tree
  const opened = await api.powerQuery({ action: "open", project, name: queryB });
  check("open Power Query code tab succeeds", opened.ok === true, JSON.stringify(opened));

  const pqTab = await waitFor(
    "Power Query tab in workspace strip",
    async () => {
      const ui = await api.ui();
      return ui.workspace?.groups?.flatMap((g) => g.tabs ?? []).find((t) => t.module === queryB && t.face === "pq") ?? null;
    },
    { budgetMs: 8000 },
  );
  check("Power Query tab appears in workspace strip with face 'pq'", Boolean(pqTab), JSON.stringify(pqTab));

  // Wait for the live Power Query formula to populate into the Monaco model and verify UI surfaces
  const surfaceState = await waitFor(
    "Power Query code view model, PqCodeBar, and Explorer tree",
    async () => {
      const probe = await api.eval(`(() => {
        const activeEd = window.xlideBridge?.workspace?.activeEditor?.();
        const model = activeEd?.getModel?.();
        const lang = model?.getLanguageId?.() ?? null;
        const text = model?.getValue?.() ?? "";
        const pqBarVisible = Boolean(document.querySelector(".pq-codebar:not([hidden])"));
        const treeQueryCount = document.querySelectorAll(".tree-pq-item").length;
        const treeHasChild = [...document.querySelectorAll(".tree-pq-item")].some((el) => (el.textContent ?? "").includes(${JSON.stringify(queryB)}));
        if (lang !== "powerquery" || !text.includes("Table.SelectRows") || !pqBarVisible || !treeHasChild) return null;
        return { lang, length: text.length, pqBarVisible, treeQueryCount, treeHasChild };
      })()`);
      return probe?.value ?? null;
    },
    { budgetMs: 8000 },
  );
  check("Code View tab uses Monaco 'powerquery' language with PqCodeBar and Explorer Power Query tree",
    surfaceState.lang === "powerquery" && surfaceState.pqBarVisible === true && surfaceState.treeHasChild === true,
    JSON.stringify(surfaceState));

  // 5. Switch to the Outline tab (beside Properties) and verify Power Query Applied Steps appear
  await api.eval(`(() => {
    const tab = document.querySelector('.panel-tab[data-panel="outline"]');
    if (tab) { tab.click(); return true; }
    window.xlideBridge?.shell?.paneVisibility?.().setOpen("outline", true);
    return true;
  })()`);
  const outlineSteps = await waitFor(
    "Power Query Applied Steps in Outline pane",
    async () => {
      const probe = await api.eval(`(() => {
        const names = [...document.querySelectorAll("#outline-list .outline-name")].map((el) => (el.textContent ?? "").trim());
        if (names.includes("Source") && names.includes("Filtered")) return names;
        return null;
      })()`);
      return probe?.value ?? null;
    },
    { budgetMs: 8000 },
  );
  check("Outline pane shows M Applied Steps (Source, Filtered)", Array.isArray(outlineSteps) && outlineSteps.includes("Source") && outlineSteps.includes("Filtered"), JSON.stringify(outlineSteps));

  // 5b. Verify live M diagnostics (squiggles) when editing in the Code View tab, then restore
  await api.eval(`(() => {
    const ed = window.xlideBridge?.workspace?.activeEditor?.();
    const m = ed?.getModel?.();
    if (!m) return false;
    m.setValue(m.getValue().replace("Table.SelectRows", "Table.SelectRow"));
    return true;
  })()`);
  const typoSquiggle = await waitFor(
    "Power Query M typo diagnostic PQ204 on Table.SelectRow",
    async () => {
      const at = await api.at("SelectRow");
      return at?.squiggles?.find((s) => s.code === "PQ204") ?? null;
    },
    { budgetMs: 5000 },
  );
  check("Live M diagnostics emit PQ204 squiggle suggesting Table.SelectRows",
    typoSquiggle?.code === "PQ204" && /Table\.SelectRows/.test(typoSquiggle?.message ?? ""),
    JSON.stringify(typoSquiggle));

  // Restore clean formula so tab is not dirty when closing
  await api.eval(`(() => {
    const ed = window.xlideBridge?.workspace?.activeEditor?.();
    const m = ed?.getModel?.();
    if (!m) return false;
    m.setValue(${JSON.stringify(formulaB)});
    return true;
  })()`);

  // 6. Open full Modal Power Query Explorer & Editor workbench via toolbar button and verify 3-pane modal
  const openModalAct = await api.act("toolbar", { command: "openPowerQuery" });
  check("toolbar openPowerQuery opens workbench modal", openModalAct.did === true, openModalAct.detail);

  const modalState = await waitFor(
    "Power Query modal workbench",
    async () => {
      const ui = await api.ui();
      const dlg = ui.dialogs?.find((d) => d.id === "pq-modal" || d.id === "pq-modal-backdrop");
      if (!dlg) return null;
      const domProbe = await api.eval(`(() => {
        const card = document.querySelector("#pq-modal");
        if (!card) return null;
        const rows = card.querySelectorAll(".pq-tree-row").length;
        const steps = card.querySelectorAll(".pq-step-row").length;
        const hasMonaco = Boolean(card.querySelector(".monaco-editor"));
        const nameVal = card.querySelector(".pq-name-input")?.value ?? "";
        return { rows, steps, hasMonaco, nameVal };
      })()`);
      const v = domProbe?.value;
      if (!v || !v.hasMonaco || v.rows < 2) return null;
      return { dlg, ...v };
    },
    { budgetMs: 8000 },
  );
  check("Modal Power Query workbench renders query tree, embedded Monaco editor, and steps",
    modalState.rows >= 2 && modalState.hasMonaco === true && modalState.steps >= 2,
    JSON.stringify(modalState));

  // Close the modal cleanly via Escape
  await api.act("key", { code: "Escape", key: "Escape", target: "document" });
  const modalClosed = await waitFor(
    "Power Query modal to close",
    async () => {
      const ui = await api.ui();
      return !ui.dialogs?.some((d) => d.id === "pq-modal" || d.id === "pq-modal-backdrop");
    },
    { budgetMs: 5000 },
  );
  check("Modal Power Query workbench closes cleanly on Escape", modalClosed === true);

  // 7. Rename base query with relatedUpdates rewriting child formula
  const renamed = await api.powerQuery({
    action: "update",
    project,
    name: queryA,
    body: {
      newName: queryARenamed,
      description: "Updated description",
      relatedUpdates: [
        {
          name: queryB,
          formula: formulaB.replace("XlideProbeBase", '#"XlideProbeBase Renamed"'),
        },
      ],
    },
  });
  check("rename with relatedUpdates succeeds", renamed.ok === true && renamed.updatedReferences === 1, JSON.stringify(renamed));

  // 8. Close code tab and delete both probe queries cleanly
  await api.powerQuery({ action: "close", project, name: queryB });
  const delB = await api.powerQuery({ action: "delete", project, name: queryB, deleteConnection: 1 });
  const delA = await api.powerQuery({ action: "delete", project, name: queryARenamed, deleteConnection: 1 });
  check("cleanup deletes both probe queries", delB.ok === true && delA.ok === true, `${delB.ok}/${delA.ok}`);

  // 9. Verify COM wrapper hygiene (no leaked DispatchObjects)
  const statsAfter = await api.stats();
  const leaked = (statsAfter.comWrappersLive ?? 0) - (statsBefore.comWrappersLive ?? 0);
  check("no COM wrapper leak across Power Query lifecycle", leaked <= 1, `before=${statsBefore.comWrappersLive}, after=${statsAfter.comWrappersLive}`);
} finally {
  // Best-effort cleanup if an assertion failed mid-run
  const listNow = await api.powerQuery({ action: "list" }).catch(() => null);
  const proj = listNow?.workbooks?.[0]?.display;
  if (proj) {
    for (const stale of [queryB, queryA, queryARenamed]) {
      await api.powerQuery({ action: "close", project: proj, name: stale }).catch(() => {});
      await api.powerQuery({ action: "delete", project: proj, name: stale, deleteConnection: 1 }).catch(() => {});
    }
  }
}

process.exitCode = done();
