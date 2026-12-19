/*
 * Find and Replace, across a scope wider than the module on screen.
 *
 * WHY THIS EXISTS. The find panel had no coverage of any kind, and the reason it went unnoticed is
 * the reason it is worth writing down: the driver and the observer failed in the SAME DIRECTION.
 *
 * `act("search", {query, scope: "project"})` typed the query and searched nothing, because typing
 * raises an `input` event and the only handler for it searches when the scope is "module". And the
 * field a probe would naturally check afterwards - `ui.search.matches` - is fed by the live
 * decorations in the current model, so it is structurally 0 for every scope but that one. An
 * action that did nothing and a count that could not move agreed with each other perfectly, and a
 * test written against them would have passed forever while the feature did nothing at all.
 *
 * REPLACE ALL is the reason this matters rather than merely being untidy. It rewrites text across
 * every module of a project through the host, it is the most destructive operation on this
 * surface, and until 2026-08-11 nothing could trigger it except a person with a mouse.
 *
 * THE TOKEN IS UNIQUE ON PURPOSE. A project-scope replace reaches every module in the workbook, so
 * a test that replaced a real word would rewrite the fixture. Everything here is done against a
 * nonsense token that exists only in a module this suite creates and removes.
 *
 *   node tools\harness\search-features.mjs
 */
import { open, reporter, waitFor } from "./xlide-api.mjs";

const api = await open();
const project = await api.project();
const name = `Seek${process.pid}`;
const TOKEN = `Zzq${process.pid}Marker`;

const { check, done } = reporter();

// Three occurrences, so a replace count has something to be wrong about.
const SOURCE = [
  "Option Explicit",
  "",
  `Public Sub ${TOKEN}One()`,
  `    Debug.Print "${TOKEN}"`,
  "End Sub",
  "",
  "Public Sub Caller()",
  `    ${TOKEN}One`,
  "End Sub",
  "",
].join("\r\n");

const searchState = async () => (await api.ui()).search;

let made = false;
try {
  await api.component("add", { kind: "module", name, project: project.projectId });
  made = true;
  await api.writeModule(name, SOURCE, project.projectId);
  await waitFor("the seed to reach the module", async () =>
    ((await api.readModule(name, project.projectId)).text ?? "").includes(TOKEN));

  await api.pane("open", { module: name, project: project.projectId });
  await waitFor("the module to be the one on screen", async () =>
    (await api.ui()).focus.model?.toLowerCase().endsWith(`/${name.toLowerCase()}`));

  // ---- module scope, which is the engine that always worked ----

  await api.act("search", { query: TOKEN, scope: "module" });
  await waitFor("the module search to count its matches", async () =>
    (await searchState()).matches === 3);

  const inModule = await searchState();
  check("a module search counts every occurrence", inModule.matches === 3,
    JSON.stringify(inModule));

  // ---- project scope: the half that did nothing and said it had ----

  const typed = await api.act("search", { query: TOKEN, scope: "project" });
  check("typing a project query is reported as typing, not as searching",
    typed.did && /nothing was run/.test(typed.detail ?? ""), JSON.stringify(typed));

  const beforeRun = await searchState();
  check("and nothing has been asked of the host yet",
    beforeRun.scopedMatches === -1,
    `scopedMatches is ${beforeRun.scopedMatches}; -1 means unasked, which is what typing leaves`);

  const ran = await api.act("search", { query: TOKEN, scope: "project", run: "findAll" });
  check("Find All runs the project search", ran.did, ran.detail);

  await waitFor("the host to answer the project search", async () =>
    (await searchState()).scopedMatches >= 0);

  const found = await searchState();
  check("the project search finds the occurrences the module holds",
    found.scopedMatches === 3,
    `scopedMatches ${found.scopedMatches}, matches ${found.matches} `
    + "(matches is module-scope only and is expected to be 0 here)");

  check("and the module-scope count is NOT what answers for a project search",
    found.matches === 0,
    `matches is ${found.matches}. If this ever becomes non-zero the two engines have been `
    + "confused, and the field a probe reads by habit would start looking right by accident");

  // ---- replace all, against a token nothing else in the workbook has ----

  const replaced = await api.act("search", {
    query: TOKEN,
    scope: "project",
    replacement: `${TOKEN}Done`,
    run: "replaceAll",
  });
  check("Replace All runs", replaced.did, replaced.detail);

  await waitFor("the replace to reach the module", async () =>
    ((await api.readModule(name, project.projectId)).text ?? "").includes(`${TOKEN}Done`));

  const after = (await api.readModule(name, project.projectId)).text ?? "";
  const remaining = after.split(`${TOKEN}Done`).length - 1;
  check("every occurrence was rewritten", remaining === 3,
    `${remaining} occurrence(s) of the replacement, expected 3`);

  check("and the replaced count is reported", (await searchState()).scopedReplaced === 3,
    JSON.stringify(await searchState()));

  // The workbook, the surface and the analyzer must agree after a host-driven rewrite - WAITED
  // for, not sampled. A replace across a project rewrites the module underneath the surface and
  // the two converge a beat later; asking once the instant the text lands catches them mid-hop
  // and reports a defect that is only a race in the asking.
  const sync = await waitFor("the three copies to agree after the replace",
    async () => {
      const seen = await api.inSync();
      return seen.agreed ? seen : null;
    },
    { budgetMs: 12000 }).catch(async () => api.inSync());

  check("the three copies agree after a project-wide replace", sync.agreed,
    JSON.stringify({
      contentAgrees: sync.contentAgrees,
      native: sync.nativeModule,
      surface: sync.surfaceModule,
      page: sync.pageModule,
      nativeLines: sync.nativeLines,
      surfaceLines: sync.surfaceLines,
    }));

  // ---- patterns and matches that span lines (#259) ----
  //
  // The engine is the one matcher for Project and All: it answers where each match starts and
  // ends and what it becomes, and the host writes those ranges. So what is checked here is the
  // module's text afterwards, which is the only place a wrong range or a wrong group shows.

  const moduleText = async () => ((await api.readModule(name, project.projectId)).text ?? "").replace(/\r\n/g, "\n");
  const agree = async (what) => {
    const seen = await waitFor(`the three copies to agree after ${what}`,
      async () => {
        const now = await api.inSync();
        return now.agreed ? now : null;
      },
      { budgetMs: 12000 }).catch(async () => api.inSync());
    check(`the three copies agree after ${what}`, seen.agreed,
      JSON.stringify({ contentAgrees: seen.contentAgrees, nativeLines: seen.nativeLines, surfaceLines: seen.surfaceLines }));
  };

  await api.act("search", { query: `${TOKEN}Done(One)?`, scope: "module", regex: 1 });
  await waitFor("the pattern to count its matches in the module", async () =>
    (await searchState()).matches === 3);
  const byPattern = await searchState();
  check("a pattern is matched in the module on screen", byPattern.matches === 3 && byPattern.regex && !byPattern.invalid,
    JSON.stringify(byPattern));

  await api.act("search", { query: `${TOKEN}(`, scope: "module", regex: 1 });
  await waitFor("the broken pattern to be read", async () => (await searchState()).invalid);
  const broken = await searchState();
  check("a pattern that does not parse is said to be invalid, in the module", broken.invalid && broken.matches === 0,
    JSON.stringify(broken));

  await api.act("search", { query: `${TOKEN}(`, scope: "project", regex: 1, replacement: "gone", run: "replaceAll" });
  const refused = await searchState();
  check("and across the project, where a Replace All with it changes nothing",
    refused.invalid && refused.scopedReplaced === 0 && (await moduleText()).includes(`"${TOKEN}Done"`),
    JSON.stringify(refused));

  // One line becomes two, and each names what the pattern captured.
  await api.act("search", {
    query: `Debug\\.Print "(${TOKEN})Done"`,
    scope: "project",
    regex: 1,
    replacement: `Debug.Print "$1"\\n    Debug.Print "$1 again"`,
    run: "replaceAll",
  });
  await waitFor("the pattern's replacement to reach the module", async () =>
    (await moduleText()).includes(`"${TOKEN} again"`));
  check("a pattern's replacement names its groups and may add a line",
    (await moduleText()).includes(`    Debug.Print "${TOKEN}"\n    Debug.Print "${TOKEN} again"\nEnd Sub`)
    && (await searchState()).scopedReplaced === 1,
    JSON.stringify({ text: await moduleText(), state: await searchState() }));
  await agree("a replace that added a line");

  // Two lines become one: a plain query typed over a line break, with no pattern at all.
  await api.act("search", {
    query: `    Debug.Print "${TOKEN} again"\nEnd Sub`,
    scope: "project",
    replacement: "End Sub",
    run: "replaceAll",
  });
  await waitFor("the two-line match to be replaced", async () =>
    !(await moduleText()).includes(`"${TOKEN} again"`));
  check("a plain query over two lines is matched and replaced by one",
    (await moduleText()).includes(`    Debug.Print "${TOKEN}"\nEnd Sub\n\nPublic Sub Caller()`)
    && (await searchState()).scopedReplaced === 1,
    JSON.stringify({ text: await moduleText(), state: await searchState() }));
  await agree("a replace that removed a line");

  // The same notation in the module on screen, where the page matches and one undo takes it back.
  await api.act("search", {
    query: `Public Sub Caller\\(\\)\\n\\s+(${TOKEN}\\w+)\\nEnd Sub`,
    scope: "module",
    regex: 1,
    replacement: "Public Sub Caller()\\n    Call $1\\nEnd Sub",
    run: "replaceAll",
  });
  await waitFor("the module replace to reach the module", async () =>
    (await moduleText()).includes(`    Call ${TOKEN}DoneOne\nEnd Sub`), { budgetMs: 12000 });
  check("a pattern over three lines is replaced in the module on screen, with its group",
    (await moduleText()).includes(`Public Sub Caller()\n    Call ${TOKEN}DoneOne\nEnd Sub`),
    await moduleText());
  await agree("a replace made in the page");

  // ---- a pattern that never comes back, and a replace past what the list shows ----

  const WIDE = 700;
  await api.writeModule(name, ["Option Explicit", "", "Public Sub Wide()",
    ...Array.from({ length: WIDE }, (_, row) =>
      `    Debug.Print "${TOKEN}Wide${row} of the running value of the ledger, carried forward and checked"`),
    "End Sub", ""].join("\r\n"), project.projectId);
  await agree("a write of seven hundred lines");

  await api.act("search", { query: `(.*)*${TOKEN}Never`, scope: "module", regex: 1 });
  await waitFor("the runaway pattern to be refused in the module", async () => (await searchState()).invalid, { budgetMs: 8000 });
  check("a pattern that never comes back is refused in the module, and the page still answers",
    (await searchState()).matches === 0, JSON.stringify(await searchState()));

  await api.act("search", { query: `${TOKEN}Wide\\d+`, scope: "module", regex: 1 });
  await waitFor("an ordinary pattern to match after it", async () => (await searchState()).matches === WIDE, { budgetMs: 8000 });
  check("and an ordinary pattern after it finds every match", !(await searchState()).invalid, JSON.stringify(await searchState()));

  await api.act("search", { query: `(.*)*${TOKEN}Never`, scope: "project", regex: 1, run: "findAll" });
  await waitFor("the runaway pattern to be refused across the project", async () => (await searchState()).invalid, { budgetMs: 20000 });
  check("across the project the engine stops it", (await searchState()).scopedMatches === 0, JSON.stringify(await searchState()));

  await api.act("search", { query: `${TOKEN}Wide`, scope: "project", run: "findAll" });
  await waitFor("the engine to answer the next search", async () => (await searchState()).scopedMatches > 0, { budgetMs: 20000 });
  const listed = await searchState();
  check("and answers the next search, whose list stops at its limit and says so",
    listed.scopedMatches === 500 && listed.scopedTruncated === true, JSON.stringify(listed));

  await api.act("search", { query: `${TOKEN}Wide`, scope: "project", replacement: `${TOKEN}Narrow`, run: "replaceAll" });
  await waitFor("the wide replace to be counted", async () => (await searchState()).scopedReplaced > 0, { budgetMs: 60000 });
  const wide = await moduleText();
  check("Replace All replaces past what the list shows",
    (await searchState()).scopedReplaced === WIDE && !wide.includes(`${TOKEN}Wide`) && wide.split(`${TOKEN}Narrow`).length - 1 === WIDE,
    `${(await searchState()).scopedReplaced} replaced, ${wide.split(`${TOKEN}Wide`).length - 1} left`);

  // ---- procedure scope, selection scope, codeOnly, and preserveCase (#439) ----

  const SCOPED_SRC = [
    "Option Explicit",                                            // 1
    `' ${TOKEN}Item in declarations comment`,                     // 2
    `Private ${TOKEN.toLowerCase()}item_decl As Long`,            // 3
    "",                                                           // 4
    "Public Sub Alpha()",                                         // 5
    `    Dim ${TOKEN}Item As Long`,                               // 6
    `    ${TOKEN}Item = 1 ' ${TOKEN}Item trailing comment`,       // 7
    `    ${TOKEN}Item = ${TOKEN}Item + 2`,                        // 8
    `    Debug.Print "${TOKEN}Item in string"`,                   // 9
    "End Sub",                                                    // 10
    "",                                                           // 11
    "Public Sub Beta()",                                          // 12
    `    Dim ${TOKEN.toUpperCase()}ITEM_BETA As Long`,            // 13
    `    ${TOKEN.toUpperCase()}ITEM_BETA = 10`,                   // 14
    `    ${TOKEN.toUpperCase()}ITEM_BETA = ${TOKEN.toUpperCase()}ITEM_BETA + 5`, // 15
    "End Sub",                                                    // 16
    "",
  ].join("\r\n");

  await api.writeModule(name, SCOPED_SRC, project.projectId);
  await agree("writing the scoped search fixture");

  // 1. Procedure scope inside Sub Alpha (with codeOnly=1: ignores comment on line 7 and string on line 9)
  await api.act("select", { clear: 1, line: 6 });
  await api.act("search", { query: `${TOKEN}Item`, scope: "procedure", codeOnly: 1 });
  await waitFor("procedure search in Alpha to count 4 code matches", async () => (await searchState()).matches === 4);
  const alphaState = await searchState();
  check("procedure + codeOnly in Sub Alpha finds 4 code hits and ignores comments/strings and Sub Beta",
    alphaState.matches === 4 && (alphaState.scopeLabel ?? "").startsWith("In Sub Alpha"),
    JSON.stringify(alphaState));

  await api.act("search", {
    query: `${TOKEN}Item`,
    scope: "procedure",
    codeOnly: 1,
    replacement: `${TOKEN}AlphaVal`,
    run: "replaceAll",
  });
  await agree("a procedure-scoped replaceAll in Sub Alpha");
  const afterProc = await moduleText();
  check("procedure-scoped replaceAll rewrites Sub Alpha code while preserving comments, strings, Declarations, and Sub Beta",
    afterProc.includes(`Dim ${TOKEN}AlphaVal As Long`)
      && afterProc.includes(`' ${TOKEN}Item trailing comment`)
      && afterProc.includes(`"${TOKEN}Item in string"`)
      && afterProc.includes(`Private ${TOKEN.toLowerCase()}item_decl As Long`)
      && afterProc.includes(`Dim ${TOKEN.toUpperCase()}ITEM_BETA As Long`),
    afterProc);

  // 2. Selection scope inside Sub Beta (lines 14-14 only, leaving lines 13 and 15 untouched)
  await api.act("search", { close: 1 });
  await api.act("select", { startLine: 14, endLine: 14 });
  await api.act("search", {
    query: `${TOKEN}Item`,
    scope: "selection",
    replacement: `${TOKEN}SelVal`,
    run: "replaceAll",
  });
  await agree("a selection-scoped replaceAll on line 14");
  const afterSel = await moduleText();
  check("selection-scoped replaceAll rewrites only the selected line in Sub Beta",
    afterSel.includes(`    ${TOKEN}SelVal_BETA = 10`)
      && afterSel.includes(`    Dim ${TOKEN.toUpperCase()}ITEM_BETA As Long`)
      && afterSel.includes(`    ${TOKEN.toUpperCase()}ITEM_BETA = ${TOKEN.toUpperCase()}ITEM_BETA + 5`),
    afterSel);

  // 3. Project-scope codeOnly + preserveCase through the host & engine RPC path
  // Use distinct VBA variable names (_a, _B, _C) so VBE7's project-wide identifier table does not
  // collapse identical identifiers to a single casing.
  const CASE_TOKEN = `ZzqCase`;
  const CASE_SRC = [
    "Option Explicit",
    `' ${CASE_TOKEN} in comment`,
    "Public Sub Demo()",
    `    Dim ${CASE_TOKEN.toLowerCase()}_a As Long`,
    `    Dim ${CASE_TOKEN.toUpperCase()}_B As Long`,
    `    Dim ${CASE_TOKEN}_C As Long`,
    `    Debug.Print "${CASE_TOKEN}"`,
    "End Sub",
    "",
  ].join("\r\n");
  await api.writeModule(name, CASE_SRC, project.projectId);
  await agree("writing the preserveCase fixture");

  await api.act("search", {
    query: CASE_TOKEN,
    scope: "project",
    codeOnly: 1,
    preserveCase: 1,
    replacement: "orderTotal",
    run: "replaceAll",
  });
  await waitFor("the project preserveCase replace to complete", async () => (await searchState()).scopedReplaced === 3);
  await agree("a project-wide codeOnly + preserveCase replace");
  const afterCase = await moduleText();
  check("project-scope codeOnly + preserveCase adapts ALL CAPS, lowercase, and PascalCase while leaving comments and strings untouched",
    afterCase.includes(`' ${CASE_TOKEN} in comment`)
      && afterCase.includes(`Debug.Print "${CASE_TOKEN}"`)
      && afterCase.includes("Dim ordertotal_a As Long")
      && afterCase.includes("Dim ORDERTOTAL_B As Long")
      && afterCase.includes("Dim OrderTotal_C As Long"),
    afterCase);

  await api.act("search", { close: 1 });
  check("the find box closes", !(await searchState()).open);
} finally {
  await api.act("search", { close: 1 }).catch(() => {});

  if (made) {
    await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
    await api.component("remove", { name, project: project.projectId }).catch(() => {});
  }

  process.exitCode = done();
}
