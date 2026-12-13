/*
 * Live Excel verification for Power Query: Workbook.Queries CRUD, raw M body support,
 * get + analysis + outline + lineage + references + format + 856-symbol catalog API,
 * auto rewriteReferences=1 rename, load to worksheet / connectionOnly, Code View tab,
 * Monaco M IntelliSense & diagnostics, Explorer tree, Outline steps, full Modal Power Query
 * Explorer/Editor workbench, AgentGuide + Agent Card instructions, ui.powerQuery & act("powerQuery"),
 * and COM wrapper leak hygiene.
 */
import { open, reporter, waitFor } from "./xlide-api.mjs";

const { check, done } = reporter();
const api = await open();

const queryA = "XlideProbeBase";
const queryB = "XlideProbeChild";
const queryARenamed = "XlideProbeBase Renamed";
const loadSheetName = "XlidePqLoad";

const formulaA = 'let\r\n    Source = #table({"Id", "Amount"}, {{1, 100}, {2, 250}})\r\nin\r\n    Source';
const formulaBMessy = 'let Source = XlideProbeBase, Filtered = Table.SelectRows(Source, each [Amount] > 120) in Filtered';
const formulaB = 'let\r\n    Source = XlideProbeBase,\r\n    Filtered = Table.SelectRows(Source, each [Amount] > 120)\r\nin\r\n    Filtered';

const statsBefore = await api.stats();

try {
  // 0. Verify AgentGuide front door, route table, examples, and Agent Card instructions include Power Query
  const agentFront = await api.agent();
  check("GET agent mentions Power Query and advertises next.powerQuery breadcrumb",
    /Power Query/i.test(agentFront.what ?? "") && typeof agentFront.next?.powerQuery === "string",
    JSON.stringify({ what: agentFront.what, nextPq: agentFront.next?.powerQuery }));

  const pqRouteRow = await api.agentRoute("powerquery");
  check("GET agent/route?name=powerquery documents full API and insideDoor=open",
    pqRouteRow?.name === "powerquery"
      && pqRouteRow?.insideDoor === "open"
      && /catalog/.test(pqRouteRow?.args ?? "")
      && /rewriteReferences/.test(pqRouteRow?.args ?? ""),
    JSON.stringify(pqRouteRow));

  const agentExamples = await api.agentExamples();
  check("GET agent/examples includes Power Query recipes",
    Array.isArray(agentExamples?.examples) && agentExamples.examples.some((ex) => /Power Query/i.test(ex.goal ?? "")),
    JSON.stringify(agentExamples?.examples?.map((e) => e.goal)));

  // 1. Verify M Standard Library Catalog API (856 Excel symbols + enum values)
  const catSummary = await api.powerQuery({ action: "catalog" });
  check("powerquery catalog returns full Excel M stdlib inventory",
    catSummary.ok === true && catSummary.total >= 850 && catSummary.namespaces?.some((n) => n.name === "Excel"),
    `total=${catSummary.total}, functions=${catSummary.functionCount}`);

  const joinSym = await api.powerQuery({ action: "catalog", name: "Table.Join" });
  check("powerquery catalog name=Table.Join returns signature and JoinKind enum values",
    joinSym.found === true && joinSym.symbol?.parameters?.[4]?.enumValues?.includes("JoinKind.LeftOuter"),
    JSON.stringify(joinSym.symbol?.signature));

  // 2. Verify pure M analyze and format BEFORE creating any workbook queries
  const preAnalyze = await api.powerQuery({
    action: "analyze",
    body: 'let\r\n    Source = Table.SelectRow(#table({"A"}, {{1}}), each true)\r\nin\r\n    Source',
  });
  check("powerquery analyze validates raw M body and catches PQ204 typo",
    preAnalyze.ok === true && preAnalyze.errorCount >= 1 && preAnalyze.diagnostics?.some((d) => d.code === "PQ204"),
    JSON.stringify(preAnalyze.diagnostics));

  const preFormat = await api.powerQuery({ action: "format", body: formulaBMessy });
  check("powerquery format formats raw M body cleanly",
    preFormat.ok === true && preFormat.changed === true && preFormat.formatted === formulaB,
    JSON.stringify(preFormat));

  // 3. List Power Queries on the live Excel workbook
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

  // 4. Create base query with JSON body and dependent query with RAW M body
  const createdA = await api.powerQuery({
    action: "create",
    project,
    body: { name: queryA, formula: formulaA, description: "Base probe table" },
  });
  check("create base query via JSON body succeeds", createdA.ok === true, JSON.stringify(createdA));

  const createdB = await api.powerQuery({
    action: "create",
    project,
    name: queryB,
    description: "Child probe query",
    body: formulaBMessy,
  });
  check("create dependent query via raw M body succeeds", createdB.ok === true, JSON.stringify(createdB));

  // 5. Format dependent query in-place via action=format&apply=1
  const appliedFmt = await api.powerQuery({ action: "format", project, name: queryB, apply: 1 });
  check("powerquery format apply=1 writes formatted M back to Workbook.Queries",
    appliedFmt.ok === true, JSON.stringify(appliedFmt));

  // 6. Inspect single query via action=get (including M analysis + outline + lineage)
  const gotB = await api.powerQuery({ action: "get", project, name: queryB });
  check("powerquery get returns query, description, M outline steps, and lineage",
    gotB.ok === true
      && gotB.query?.description === "Child probe query"
      && gotB.query?.formula === formulaB
      && gotB.analysis?.outline?.length === 2
      && gotB.lineage?.edges?.some((e) => e.from === queryA && e.to === queryB),
    JSON.stringify({ desc: gotB.query?.description, outline: gotB.analysis?.outline?.length, edges: gotB.lineage?.edges }));

  // 7. Verify workbook lineage & references APIs
  const lin = await api.powerQuery({ action: "lineage", project });
  check("powerquery lineage reports Base -> Child dependency edge",
    lin.ok === true && lin.edges?.some((e) => e.from === queryA && e.to === queryB),
    JSON.stringify(lin.edges));

  const refs = await api.powerQuery({ action: "references", project, name: queryA });
  check("powerquery references finds Base reference inside Child query",
    refs.ok === true && refs.count === 1 && refs.references?.[0]?.queryName === queryB,
    JSON.stringify(refs));

  // 8. Open query in Code View tab and verify tab strip, Monaco language, PqCodeBar, Explorer tree, and ui.powerQuery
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

  const uiPq = await api.ui();
  check("ui.powerQuery reports activeTab and workbook query counts",
    uiPq.powerQuery?.supported === true
      && uiPq.powerQuery?.activeTab?.queryName === queryB
      && uiPq.powerQuery?.workbooks?.[0]?.queryCount >= 2,
    JSON.stringify(uiPq.powerQuery));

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

  // 9. Switch to Outline tab and verify M Applied Steps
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

  // 10. Verify live M diagnostics squiggle PQ204, then restore clean formula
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

  await api.eval(`(() => {
    const ed = window.xlideBridge?.workspace?.activeEditor?.();
    const m = ed?.getModel?.();
    if (!m) return false;
    m.setValue(${JSON.stringify(formulaB)});
    return true;
  })()`);

  // 11. Drive Modal Power Query workbench via act("powerQuery", ...) and verify 3-pane UI + close
  const openModalAct = await api.act("powerQuery", { press: "openModal", project, name: queryB });
  check("act('powerQuery', { press: 'openModal' }) opens workbench modal", openModalAct.did === true, openModalAct.detail);

  const modalState = await waitFor(
    "Power Query modal workbench",
    async () => {
      const ui = await api.ui();
      if (!ui.powerQuery?.modalOpen) return null;
      const domProbe = await api.eval(`(() => {
        const card = document.querySelector("#pq-modal");
        if (!card) return null;
        const rows = card.querySelectorAll(".pq-tree-row").length;
        const steps = card.querySelectorAll(".pq-step-row").length;
        const modalMonaco = card.querySelector(".monaco-editor");
        const mainMonaco = document.querySelector("#editor-area .monaco-editor");
        const modalBg = modalMonaco ? getComputedStyle(modalMonaco).backgroundColor : null;
        const mainBg = mainMonaco ? getComputedStyle(mainMonaco).backgroundColor : null;
        const hasMonaco = Boolean(modalMonaco);
        const nameVal = card.querySelector(".pq-name-input")?.value ?? "";
        return { rows, steps, hasMonaco, nameVal, modalBg, mainBg };
      })()`);
      const v = domProbe?.value;
      if (!v || !v.hasMonaco || v.rows < 2) return null;
      return v;
    },
    { budgetMs: 8000 },
  );
  check("Modal Power Query workbench renders query tree, embedded Monaco editor, and steps",
    modalState.rows >= 2 && modalState.hasMonaco === true && modalState.steps >= 2,
    JSON.stringify(modalState));
  check("Modal Power Query Monaco editor background matches the active editor theme",
    Boolean(modalState.modalBg) && modalState.modalBg === modalState.mainBg,
    `modalBg=${modalState.modalBg}, mainBg=${modalState.mainBg}`);

  const closeModalAct = await api.act("powerQuery", { press: "closeModal" });
  check("act('powerQuery', { press: 'closeModal' }) closes modal cleanly",
    closeModalAct.did === true && (await api.ui()).powerQuery?.modalOpen === false,
    closeModalAct.detail);

  // 12. Rename base query with AUTOMATIC rewriteReferences=1 (no manual relatedUpdates!)
  const renamed = await api.powerQuery({
    action: "update",
    project,
    name: queryA,
    newName: queryARenamed,
    description: "Updated description",
    rewriteReferences: 1,
  });
  const childAfterRename = renamed.state?.workbooks?.find((w) => w.display === project)
    ?.queries?.find((q) => q.name === queryB);
  check("rename with automatic rewriteReferences=1 rewrites child query with M quoting",
    renamed.ok === true
      && renamed.updatedReferences === 1
      && (childAfterRename?.formula ?? "").includes('#"XlideProbeBase Renamed"'),
    JSON.stringify({ updatedReferences: renamed.updatedReferences, childFormula: childAfterRename?.formula }));

  // 13. Load Child query to a worksheet table, verify loadTarget === 'worksheet', then unload to connectionOnly
  const loaded = await api.powerQuery({
    action: "load",
    project,
    name: queryB,
    target: "worksheet",
    sheet: loadSheetName,
    cell: "A1",
  });
  const childAfterLoad = loaded.state?.workbooks?.find((w) => w.display === project)
    ?.queries?.find((q) => q.name === queryB);
  check("powerquery load target=worksheet binds query to an Excel Table",
    loaded.ok === true && childAfterLoad?.connection?.loadTarget === "worksheet",
    JSON.stringify({ ok: loaded.ok, detail: loaded.detail, refusal: loaded.refusal, conn: childAfterLoad?.connection }));

  const unloaded = await api.powerQuery({
    action: "load",
    project,
    name: queryB,
    target: "connectionOnly",
  });
  const childAfterUnload = unloaded.state?.workbooks?.find((w) => w.display === project)
    ?.queries?.find((q) => q.name === queryB);
  check("powerquery load target=connectionOnly unloads worksheet table cleanly",
    unloaded.ok === true && childAfterUnload?.connection?.loadTarget === "connectionOnly",
    JSON.stringify({ ok: unloaded.ok, detail: unloaded.detail, conn: childAfterUnload?.connection }));

  // Delete the temporary probe worksheet cleanly via Immediate
  await api.immediate(`Application.DisplayAlerts = False: On Error Resume Next: Worksheets("${loadSheetName}").Delete: Application.DisplayAlerts = True`).catch(() => {});

  // 14. Close code tab and delete both probe queries cleanly
  await api.powerQuery({ action: "close", project, name: queryB });
  const delB = await api.powerQuery({ action: "delete", project, name: queryB, deleteConnection: 1 });
  const delA = await api.powerQuery({ action: "delete", project, name: queryARenamed, deleteConnection: 1 });
  check("cleanup deletes both probe queries", delB.ok === true && delA.ok === true, `${delB.ok}/${delA.ok}`);

  // 15. Verify COM wrapper hygiene (no leaked DispatchObjects)
  const statsAfter = await api.stats();
  const leaked = (statsAfter.comWrappersLive ?? 0) - (statsBefore.comWrappersLive ?? 0);
  check("no COM wrapper leak across full Power Query API lifecycle", leaked <= 1, `before=${statsBefore.comWrappersLive}, after=${statsAfter.comWrappersLive}`);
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
  await api.immediate(`Application.DisplayAlerts = False: On Error Resume Next: Worksheets("${loadSheetName}").Delete: Application.DisplayAlerts = True`).catch(() => {});
}

process.exitCode = done();
