/*
 * Live Excel verification for Power Query: Workbook.Queries CRUD, raw M body support (including
 * `{1, 2, 3}` M lists), strict explicit project= refusal, get + analysis + outline + lineage +
 * references + format + 853-symbol catalog API, auto rewriteReferences=1 rename, load to worksheet /
 * connectionOnly, Tier 1 instant worksheet preview, Tier 2 live Mashup preview (table, step time
 * travel, unsaved draft body, record + drillPath, list, scalar, function, query/cell error, scratch
 * cleanup), fastCombine, Code View tab, Monaco M IntelliSense & diagnostics, Explorer tree, Outline
 * steps, full Modal Power Query workbench + Preview pane + action=close&modal=1, AgentGuide, and
 * COM wrapper leak hygiene.
 */
import { open, reporter, waitFor } from "./xlide-api.mjs";

const { check, done } = reporter();
const api = await open();

const queryA = "XlideProbeBase";
const queryB = "XlideProbeChild";
const queryList = "XlideProbeList";
const queryARenamed = "XlideProbeBase Renamed";
const loadSheetName = "XlidePqLoad";

const formulaA = 'let\r\n    Source = #table(type table [Id = Int64.Type, Amount = number], {{1, 100}, {2, 250}})\r\nin\r\n    Source';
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
  check("powerquery analyze validates raw M body and catches pq-unknown-stdlib-member typo",
    preAnalyze.ok === true
      && preAnalyze.warningCount >= 1
      && preAnalyze.diagnostics?.some((d) => d.code === "pq-unknown-stdlib-member"
        && (/Table\.SelectRows/.test(d.message ?? "") || d.suggestion === "Table.SelectRows")),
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
  for (const stale of [queryA, queryB, queryList, queryARenamed]) {
    if (workbook?.queries?.some((q) => q.name.toLowerCase() === stale.toLowerCase())) {
      await api.powerQuery({ action: "close", project, name: stale }).catch(() => {});
      await api.powerQuery({ action: "delete", project, name: stale, deleteConnection: 1 });
    }
  }

  // 3b. Verify strict explicit project= targeting refuses nonexistent workbook cleanly
  const badProj = await api.powerQuery({ action: "list", project: "__NoSuchWorkbook_Xlide__.xlsx" });
  check("explicit nonexistent project= refuses cleanly instead of falling back",
    badProj.ok === false && /was not found/i.test(badProj.refusal ?? ""),
    JSON.stringify(badProj));

  // 3c. Verify fastCombine toggle sets and restores Workbook.Queries.FastCombine cleanly
  const initialFc = Boolean(workbook?.fastCombine);
  const fcToggle = await api.powerQuery({ action: "fastCombine", project, enabled: initialFc ? 0 : 1 });
  const fcRestore = await api.powerQuery({ action: "fastCombine", project, enabled: initialFc ? 1 : 0 });
  check("powerquery fastCombine toggles and restores Workbook.Queries.FastCombine",
    fcToggle.ok === true
      && fcRestore.ok === true
      && fcToggle.state?.workbooks?.find((w) => w.display === project)?.fastCombine === !initialFc
      && fcRestore.state?.workbooks?.find((w) => w.display === project)?.fastCombine === initialFc,
    JSON.stringify({ initialFc, toggleOk: fcToggle.ok, restoreOk: fcRestore.ok }));

  // 4. Create base query with JSON body, dependent query with RAW M body, and raw M list literal {1, 2, 3}
  const createdA = await api.powerQuery({
    action: "create",
    project,
    body: { name: queryA, formula: formulaA, description: "Base probe table" },
  });
  check("create base query via JSON body succeeds", createdA.ok === true, JSON.stringify(createdA));

  const createdList = await api.powerQuery({
    action: "create",
    project,
    name: queryList,
    body: "{10, 20, 30}",
  });
  check("create raw M list literal {10, 20, 30} does not get misparsed as JSON",
    createdList.ok === true, JSON.stringify(createdList));

  const createdB = await api.powerQuery({
    action: "create",
    project,
    name: queryB,
    description: "Child probe query",
    body: formulaBMessy,
  });
  check("create dependent query via raw M body succeeds", createdB.ok === true, JSON.stringify(createdB));

  // 5. Format dependent query in-place via action=format&apply=1, then verify idempotent no-op
  const appliedFmt = await api.powerQuery({ action: "format", project, name: queryB, apply: 1 });
  check("powerquery format apply=1 writes formatted M back to Workbook.Queries",
    appliedFmt.ok === true && appliedFmt.action === "update", JSON.stringify(appliedFmt));

  const noopFmt = await api.powerQuery({ action: "format", project, name: queryB, apply: 1 });
  check("powerquery format apply=1 on already-formatted query skips workbook write",
    noopFmt.ok === true && /already formatted/i.test(noopFmt.detail ?? ""), JSON.stringify(noopFmt));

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

  const pqSync = await api.inSync();
  check("api.inSync() agrees on active Power Query tab",
    pqSync.agreed === true && pqSync.face === "pq" && pqSync.surfaceModule === queryB,
    JSON.stringify(pqSync));

  // Verify Quick Open lists Power Queries cleanly
  const quickOpenHasPq = await api.eval(`(() => {
    window.xlideBridge?.workspace?.activeEditor?.()?.getAction?.("xlide.quickOpen")?.run?.();
    const rows = [...document.querySelectorAll("#quickopen-list .quickopen-row")].map((r) => (r.textContent ?? "").trim());
    const found = rows.some((t) => t.includes(${JSON.stringify(queryB)}) && t.includes("PQ"));
    document.querySelector("#quickopen-backdrop")?.dispatchEvent(new MouseEvent("pointerdown", { bubbles: true }));
    const closeBtn = document.querySelector("#quickopen-input");
    closeBtn?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    return { found, count: rows.length };
  })()`);
  check("Quick Open (Ctrl+P) includes Power Queries with PQ tag",
    quickOpenHasPq?.value?.found === true,
    JSON.stringify(quickOpenHasPq?.value));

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

  // 10. Verify live M diagnostics squiggle pq-unknown-stdlib-member, then restore clean formula
  await api.eval(`(() => {
    const ed = window.xlideBridge?.workspace?.activeEditor?.();
    const m = ed?.getModel?.();
    if (!m) return false;
    m.setValue(m.getValue().replace("Table.SelectRows", "Table.SelectRow"));
    return true;
  })()`);
  const typoSquiggle = await waitFor(
    "Power Query M typo diagnostic pq-unknown-stdlib-member on Table.SelectRow",
    async () => {
      const at = await api.at("SelectRow");
      return at?.squiggles?.find((s) => s.code === "pq-unknown-stdlib-member") ?? null;
    },
    { budgetMs: 5000 },
  );
  check("Live M diagnostics emit pq-unknown-stdlib-member squiggle suggesting Table.SelectRows",
    typoSquiggle?.code === "pq-unknown-stdlib-member"
      && (/Table\.SelectRows/.test(typoSquiggle?.message ?? "") || /Table\.SelectRows/.test(typoSquiggle?.suggestion ?? "")),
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

  const modalEnhancements = await api.eval(`(() => {
    const card = document.querySelector("#pq-modal");
    const backdrop = document.querySelector("#pq-modal-backdrop");
    const backdropZ = backdrop ? Number(getComputedStyle(backdrop).zIndex) : 0;
    const probeMenu = document.createElement("div");
    probeMenu.className = "menu-dropdown";
    probeMenu.dataset.sf = "xl-menu-dropdown";
    document.body.appendChild(probeMenu);
    const menuZ = Number(getComputedStyle(probeMenu).zIndex);
    probeMenu.remove();
    const census = window.xlideBridge?.modelCensus?.() ?? null;
    return {
      hasPreviewPane: Boolean(card?.querySelector(".pq-preview-pane")),
      hasStepEyeBtn: Boolean(card?.querySelector(".pq-step-preview-btn")),
      backdropZ,
      menuZ,
      census,
    };
  })()`);
  check("Modal Power Query workbench mounts Live Preview pane and Step Time Travel button",
    modalEnhancements?.value?.hasPreviewPane === true && modalEnhancements?.value?.hasStepEyeBtn === true,
    JSON.stringify(modalEnhancements?.value));
  check("Context menu layers above #pq-modal backdrop and modal model is excluded from modelCensus",
    modalEnhancements?.value?.menuZ > modalEnhancements?.value?.backdropZ
      && modalEnhancements?.value?.census?.models === modalEnhancements?.value?.census?.documents,
    JSON.stringify(modalEnhancements?.value));

  // Verify HTTP action=close&modal=1 closes the modal cleanly
  const closeViaHttp = await api.powerQuery({ action: "close", modal: 1 });
  const modalClosed = await waitFor(
    "Power Query modal closed via action=close&modal=1",
    async () => ((await api.ui()).powerQuery?.modalOpen === false ? true : null),
    { budgetMs: 5000 },
  );
  check("powerquery action=close&modal=1 closes workbench modal cleanly",
    closeViaHttp.ok === true && modalClosed === true,
    JSON.stringify({ closeViaHttp, modalClosed }));

  // 11b. Tier 2 Live Mashup Previews (table, step time travel, draft M, list, record + drillPath, scalar, function, error, cell error)
  const liveChild = await api.powerQuery({ action: "preview", project, name: queryB, mode: "live", maxRows: 25 });
  check("Tier 2 live Mashup preview returns real rows and exact M schema types for connection-only query",
    liveChild.ok === true
      && liveChild.source === "mashup"
      && liveChild.kind === "table"
      && liveChild.columns?.length === 2
      && liveChild.columns?.[0]?.typeName === "Int64.Type"
      && liveChild.rows?.length === 1
      && liveChild.rows?.[0]?.[0] === 2
      && liveChild.rows?.[0]?.[1] === 250,
    JSON.stringify(liveChild));

  const stepSource = await api.powerQuery({ action: "preview", project, name: queryB, mode: "live", step: "Source" });
  check("Step Time Travel preview (step=Source) returns unfiltered 2-row intermediate result",
    stepSource.ok === true
      && stepSource.step === "Source"
      && stepSource.kind === "table"
      && stepSource.rows?.length === 2,
    JSON.stringify({ ok: stepSource.ok, step: stepSource.step, rows: stepSource.rows }));

  const draftPrev = await api.powerQuery({
    action: "preview",
    project,
    mode: "live",
    body: '#table({"K", "V"}, {{"alpha", 10}, {"beta", 20}})',
  });
  check("Unsaved draft M body live preview evaluates without mutating workbook queries",
    draftPrev.ok === true
      && draftPrev.draft === true
      && draftPrev.kind === "table"
      && draftPrev.rows?.length === 2
      && draftPrev.rows?.[0]?.[0] === "alpha",
    JSON.stringify({ ok: draftPrev.ok, draft: draftPrev.draft, rows: draftPrev.rows }));

  const listPrev = await api.powerQuery({ action: "preview", project, name: queryList, mode: "live" });
  check("Live preview handles M list values ({10, 20, 30})",
    listPrev.ok === true && listPrev.kind === "list" && listPrev.items?.length === 3 && listPrev.items?.[2]?.value === 30,
    JSON.stringify({ ok: listPrev.ok, kind: listPrev.kind, items: listPrev.items }));

  const recordDrill = await api.powerQuery({
    action: "preview",
    project,
    mode: "live",
    body: {
      formula: '[Top = 1, Inner = [Answer = 42, Tag = "ok"]]',
      drillPath: [{ kind: "field", field: "Inner" }],
    },
  });
  check("Live preview supports nested record drillPath navigation",
    recordDrill.ok === true
      && recordDrill.kind === "record"
      && recordDrill.fields?.some((f) => f.name === "Answer" && f.value === 42),
    JSON.stringify({ ok: recordDrill.ok, kind: recordDrill.kind, fields: recordDrill.fields }));

  const scalarPrev = await api.powerQuery({ action: "preview", project, mode: "live", body: "42" });
  check("Live preview handles M scalar values",
    scalarPrev.ok === true && scalarPrev.kind === "scalar" && scalarPrev.value === 42,
    JSON.stringify(scalarPrev));

  const fnPrev = await api.powerQuery({
    action: "preview",
    project,
    mode: "live",
    body: "(x as number) as text => Number.ToText(x)",
  });
  check("Live preview handles M custom function values with parameter metadata",
    fnPrev.ok === true && fnPrev.kind === "function" && fnPrev.functionInfo?.parameters?.length === 1,
    JSON.stringify(fnPrev));

  const errPrev = await api.powerQuery({
    action: "preview",
    project,
    mode: "live",
    body: 'error Error.Record("Probe.Error", "Synthetic failure")',
  });
  check("Live preview catches query-level M errors cleanly without COM dialog",
    errPrev.ok === true && errPrev.kind === "error" && errPrev.evaluationError?.reason === "Probe.Error",
    JSON.stringify(errPrev));

  const cellErrPrev = await api.powerQuery({
    action: "preview",
    project,
    mode: "live",
    body: '#table({"Ok", "Bad"}, {{1, error Error.Record("Cell.Boom", "bad cell")}})',
  });
  check("Live preview isolates cell-level M errors inside table rows",
    cellErrPrev.ok === true
      && cellErrPrev.kind === "table"
      && cellErrPrev.rows?.[0]?.[0] === 1
      && cellErrPrev.rows?.[0]?.[1]?.__xlide === "error"
      && cellErrPrev.rows?.[0]?.[1]?.reason === "Cell.Boom",
    JSON.stringify({ ok: cellErrPrev.ok, rows: cellErrPrev.rows }));

  // Hardening refusals: malformed JSON body, out-of-bounds drillPath, and section doc
  const badJsonPreview = await api.powerQuery({
    action: "preview",
    project,
    name: queryB,
    mode: "live",
    body: '{"formula": 123',
  });
  check("Malformed JSON payload on preview refuses cleanly",
    badJsonPreview.ok === false && /json|invalid|malformed/i.test(badJsonPreview.refusal ?? ""),
    JSON.stringify(badJsonPreview));

  const badDrillPrev = await api.powerQuery({
    action: "preview",
    project,
    name: queryB,
    mode: "live",
    body: { drillPath: [{ kind: "cell", row: 200000, column: "Id" }] },
  });
  check("Out-of-bounds drillPath refuses cleanly",
    badDrillPrev.ok === false && /requires row in|range|invalid|exceed/i.test(badDrillPrev.refusal ?? ""),
    JSON.stringify(badDrillPrev));

  const sectionPrev = await api.powerQuery({
    action: "preview",
    project,
    mode: "live",
    body: "section Section1;\r\nshared Q = 1;",
  });
  check("Section document live preview refuses cleanly",
    sectionPrev.ok === false && /section/i.test(sectionPrev.refusal ?? ""),
    JSON.stringify(sectionPrev));

  const devPreviewAct = await api.act("powerQuery", { press: "preview", project, name: queryB, mode: "live", maxRows: 10 });
  check("act('powerQuery', { press: 'preview' }) runs live preview through devsurface",
    devPreviewAct.did === true && /previewed/i.test(devPreviewAct.detail ?? ""),
    JSON.stringify(devPreviewAct));

  // Verify zero leftover __xlide_prev_* scratch queries or sheets after all live previews
  const afterPreviews = await api.powerQuery({ action: "list", project });
  const leftoverScratch = afterPreviews.workbooks?.[0]?.queries?.filter((q) => q.name.startsWith("__xlide_prev_")) ?? [];
  check("Live Mashup preview leaves zero temporary __xlide_prev_* queries behind",
    leftoverScratch.length === 0, JSON.stringify(leftoverScratch));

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

  // 13. Load Child query to a worksheet table, verify Tier 1 instant worksheet preview, then unload to connectionOnly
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

  const tier1Sheet = await api.powerQuery({ action: "preview", project, name: queryB, mode: "auto", maxRows: 25 });
  check("Tier 1 auto preview reads loaded Worksheet ListObject instantaneously without Mashup mutation",
    tier1Sheet.ok === true
      && tier1Sheet.source === "worksheet"
      && tier1Sheet.kind === "table"
      && tier1Sheet.columns?.length === 2
      && tier1Sheet.rows?.length === 1
      && tier1Sheet.rows?.[0]?.[0] === 2
      && tier1Sheet.rows?.[0]?.[1] === 250,
    JSON.stringify(tier1Sheet));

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

  // 14. Close code tab and delete all probe queries cleanly
  await api.powerQuery({ action: "close", project, name: queryB });
  const delB = await api.powerQuery({ action: "delete", project, name: queryB, deleteConnection: 1 });
  const delList = await api.powerQuery({ action: "delete", project, name: queryList, deleteConnection: 1 });
  const delA = await api.powerQuery({ action: "delete", project, name: queryARenamed, deleteConnection: 1 });
  check("cleanup deletes all probe queries", delB.ok === true && delList.ok === true && delA.ok === true, `${delB.ok}/${delList.ok}/${delA.ok}`);

  // 15. Verify COM wrapper hygiene (no leaked DispatchObjects)
  const statsAfter = await api.stats();
  const leaked = (statsAfter.comWrappersLive ?? 0) - (statsBefore.comWrappersLive ?? 0);
  check("no COM wrapper leak across full Power Query API lifecycle", leaked <= 1, `before=${statsBefore.comWrappersLive}, after=${statsAfter.comWrappersLive}`);
} finally {
  // Best-effort cleanup if an assertion failed mid-run
  const listNow = await api.powerQuery({ action: "list" }).catch(() => null);
  const proj = listNow?.workbooks?.[0]?.display;
  if (proj) {
    for (const stale of [queryB, queryList, queryA, queryARenamed]) {
      await api.powerQuery({ action: "close", project: proj, name: stale }).catch(() => {});
      await api.powerQuery({ action: "delete", project: proj, name: stale, deleteConnection: 1 }).catch(() => {});
    }
  }
  await api.immediate(`Application.DisplayAlerts = False: On Error Resume Next: Worksheets("${loadSheetName}").Delete: Application.DisplayAlerts = True`).catch(() => {});
}

process.exitCode = done();
