import { linesCanCarryBreakpoint } from "./breakpoints.js";
import type { HostLocation, HostMessage, HostSemanticToken, HostTransport } from "./bridgeTypes.js";
import type { ExplorerProject } from "./explorer.js";
import { isPseudolocaleEnabled } from "./i18n.js";
import type { MenuItem } from "./menubar.js";
import { currentSettings, DEFAULT_SETTINGS } from "./settings.js";

const DEMO_MODULE = `Attribute VB_Name = "Module1"
Option Explicit

' xlide demo module. The host is absent, so this text is local.
Private Const Banner As String = "he said ""hello"" and left"
Private Const Started As Date = #2026-01-31#
Private Const Mask As Long = &HFF00&
Private Const Bits As Integer = &O777

Public Sub Recalculate(ByVal sheetName As String, Optional ByVal force As Boolean = False)
    Dim rowIndex As Long
    Dim total As Double
    Dim values() As Variant

    ReDim values(1 To 10)

    If force Then
        Debug.Print Banner, Started, Mask, Bits
    ElseIf sheetName = vbNullString Then
        Exit Sub
    Else
        total = 1.5E-3 + 42 + 0.25
    End If

    For rowIndex = 1 To 10 Step 1
        total = total + _
            rowIndex * 2
    Next rowIndex

    Do While total > 0
        total = total - 1
    Loop

    Select Case sheetName
        Case "Sheet1"
            Rem legacy comment form
        Case Else
            With Application
                .Calculate
            End With
    End Select
End Sub

Public Function Describe(ByRef target As Object) As String
    If target Is Nothing Then
        Describe = "nothing"
    Else
        Describe = TypeName(target)
    End If
End Function
`;

const DEMO_MODULE_2 = `Attribute VB_Name = "Module2"
Option Explicit

' The demo's second document, so tab switching and split groups are exercisable here.
Public Sub Report(ByVal title As String)
    Dim total As Double
    total = 2.5

    Debug.Print title; total
End Sub
`;

/**
 * Loopback transport used when the page is opened outside WebView2. It logs everything the
 * page would have sent and replays a scripted set of host messages so the surface is testable
 * in a plain browser.
 */
export function demoTransport(): HostTransport {
  let deliver: ((message: HostMessage) => void) | null = null;

  const send = (message: HostMessage): void => {
    console.log("[xlide demo] host -> page", message);
    deliver?.(message);
  };

  // The demo's open tabs and which of them carry unsaved changes, so the close-confirm
  // loop is exercisable in a plain browser: a dirty close is answered with the question,
  // and the answer closes the tab the way the host would. The active tab follows
  // activateModule, so switching and splitting behave here the way they do in the host.
  const openModules = ["Module1", "Module2"];
  const dirtyModules = new Set(openModules);
  let activeModule: string | null = openModules[0] ?? null;
  const DEMO_PROJECT = "Book1.xlsm";
  const demoBreakpoints = new Map<string, Set<number>>([["Module1", new Set([17, 30])]]);
  const sendActiveBreakpoints = (clearAll = false): void => {
    if (!activeModule || activeFace !== null) {
      send({
        type: "setBreakpoints",
        lines: [],
        module: null,
        project: null,
        ...(clearAll ? { clearAll: true } : {}),
      });
      return;
    }
    const set = demoBreakpoints.get(activeModule);
    send({
      type: "setBreakpoints",
      lines: set ? [...set].sort((a, b) => a - b) : [],
      module: activeModule,
      project: DEMO_PROJECT,
      ...(clearAll ? { clearAll: true } : {}),
    });
  };

  // What the Properties panel was last aimed at, so a removal can empty it the way the host does.
  let propertiesComponent: string | null = null;

  // Every module the demo can show, by name, so activating one that is closed can re-open it
  // with its text - which is what the host does, and what a drag of a closed module's tree row
  // onto the editor relies on.
  const moduleTexts: Record<string, string> = { Module1: DEMO_MODULE, Module2: DEMO_MODULE_2 };

  // The demo's two modules both live in Book1.xlsm, which is what the tree says - so setModules
  // must say it too. The host always carries the project per open module; without it here the
  // tabs read project:null while the tree row reads Book1.xlsm, and the two cannot be recognised
  // as the same document. A tree-row drag of an OPEN module then found no tab to move (found
  // 2026-08-12 while building the drag targets, where the demo's own inconsistency masqueraded
  // as a feature bug).

  /*
   * A REPOSITORY ON REQUEST, with `?scm=1`.
   *
   * Without it the demo answers noGit, which is the truth of a plain browser. With it the demo
   * holds a small fake repository - two changed rows, a folder row, two commits, a blame - so
   * the Source Control pane, the past-version tab and the blame layer can be driven headless
   * without Excel or git. Past-version tabs ride the open list wearing their `history:<short>`
   * face exactly as the host lists them, because that is the plumbing worth exercising.
   */
  const scmDemo = new URLSearchParams(location.search).get("scm") === "1";
  // ?scm=noFolder: git is there and no folder has been chosen yet - the state that offers "Use
  // <folder>" - with a suggestion long enough that the button has to shorten it.
  const scmNoFolder = new URLSearchParams(location.search).get("scm") === "noFolder";
  const DEMO_SUGGESTED_FOLDER =
    "C:\\Users\\Demo Developer\\OneDrive - Contoso\\Documents\\Finance\\Quarterly Close\\Book1";
  const historyTabs: { module: string; short: string }[] = [];
  const designerTabs: { module: string; project: string }[] = [];
  let activeProjectName: string = DEMO_PROJECT;
  let activeFace: string | null = null;

  const sendModules = (): void => {
    const hasActiveDesigner =
      activeModule !== null &&
      activeFace === "design" &&
      designerTabs.some(
        (tab) =>
          tab.module.toLowerCase() === activeModule!.toLowerCase() &&
          tab.project.toLowerCase() === activeProjectName.toLowerCase(),
      );
    if (
      activeModule !== null &&
      !openModules.includes(activeModule) &&
      !hasActiveDesigner &&
      !historyTabs.some(
        (tab) => tab.module === activeModule && activeFace === `history:${tab.short}`,
      )
    ) {
      activeModule = openModules[0] ?? null;
      activeProjectName = DEMO_PROJECT;
      activeFace = null;
    }

    const modules = [
      ...openModules,
      ...designerTabs.map((tab) => tab.module),
      ...historyTabs.map((tab) => tab.module),
    ];
    const projects = [
      ...openModules.map(() => DEMO_PROJECT),
      ...designerTabs.map((tab) => tab.project),
      ...historyTabs.map(() => DEMO_PROJECT),
    ];
    const hasNonCodeFaces = designerTabs.length > 0 || historyTabs.length > 0;
    send({
      type: "setModules",
      modules,
      projects,
      active: activeModule,
      activeProject: activeModule === null ? null : activeProjectName,
      activeFace,
      dirty: [
        ...openModules.map((name) => dirtyModules.has(name)),
        ...designerTabs.map(() => false),
        ...historyTabs.map(() => false),
      ],
      ...(hasNonCodeFaces
        ? {
            faces: [
              ...openModules.map(() => null),
              ...designerTabs.map(() => "design"),
              ...historyTabs.map((tab) => `history:${tab.short}`),
            ],
          }
        : {}),
    });
  };

  let demoRows = [
    { module: "Module1", kind: "standard", file: "Module1.bas", status: "modified", from: null },
    { module: "Module2", kind: "standard", file: "Module2.bas", status: "added", from: null },
  ];
  let demoOutside = [
    { module: "Module2", kind: "standard", file: "Module2.bas", status: "folderNewer" },
  ];
  let demoBranch = "main";
  const demoCommits: Record<string, unknown>[] = [
    {
      hash: "b2c3d4e5f6a7b8c9d0e1f2a3b4c5d6e7f8a9b0c1",
      short: "b2c3d4e",
      author: "Demo Developer",
      email: "demo@example.com",
      when: "2026-09-07T10:00:00+10:00",
      subject: "Recalculate before describing",
      body: "",
      files: [{ module: "Module1", file: "Module1.bas", status: "M" }],
    },
    {
      hash: "a1b2c3d4e5f6a7b8c9d0e1f2a3b4c5d6e7f8a9b0",
      short: "a1b2c3d",
      author: "Demo Developer",
      email: "demo@example.com",
      when: "2026-09-01T09:00:00+10:00",
      subject: "Add the sales import",
      body: "The first cut.\n\nImports one sheet.",
      files: [{ module: "Module1", file: "Module1.bas", status: "A" }],
    },
  ];
  const demoStatus = (): Record<string, unknown> =>
    scmDemo
      ? {
          detail: "ready",
          project: DEMO_PROJECT,
          projectId: DEMO_PROJECT,
          state: "ready",
          folder: "C:\\Demo\\Book1",
          repository: "C:\\Demo\\Book1",
          gitVersion: "git version 2.55.0.windows.1",
          branch: demoBranch,
          upstream: "",
          ahead: 0,
          behind: 0,
          dirty: dirtyModules.size > 0,
          identity: { name: "Demo Developer", email: "demo@example.com" },
          rows: demoRows.map((row) => ({ ...row })),
          outside: demoOutside.map((row) => ({ ...row })),
          branches: [
            { name: "main", current: demoBranch === "main", upstream: null },
            { name: "feature", current: demoBranch === "feature", upstream: null },
          ],
          conflicts: [],
          lastCommit: demoCommits[0]
            ? {
                hash: demoCommits[0].hash,
                short: demoCommits[0].short,
                author: demoCommits[0].author,
                when: demoCommits[0].when,
                subject: demoCommits[0].subject,
              }
            : null,
          suggestedMessage: demoRows.length > 0 ? "developer: Written Module1, Added Module2" : "",
          covers: "the module code against the branch head; attributes and designs at commit time",
        }
      : {
          detail: scmNoFolder
            ? "choose the folder the modules are exported to"
            : "the demo page has no git behind it",
          project: DEMO_PROJECT,
          projectId: DEMO_PROJECT,
          state: scmNoFolder ? "noFolder" : "noGit",
          folder: "",
          repository: "",
          suggestedFolder: scmNoFolder ? DEMO_SUGGESTED_FOLDER : "",
          gitVersion: scmNoFolder ? "git version 2.55.0.windows.1" : "",
          branch: "",
          upstream: "",
          ahead: 0,
          behind: 0,
          dirty: false,
          identity: null,
          rows: [],
          outside: [],
          branches: [],
          conflicts: [],
          lastCommit: null,
          suggestedMessage: "",
          covers: "",
        };
  const demoDiffRows = (module: string): unknown[] => [
    {
      leftNumber: 1,
      rightNumber: 1,
      left: "Option Explicit",
      right: "Option Explicit",
      kind: "equal",
    },
    {
      leftNumber: 2,
      rightNumber: 2,
      left: `' ${module} as committed`,
      right: `' ${module} as it stands`,
      kind: "changed",
    },
    { leftNumber: null, rightNumber: 3, left: "", right: "Dim added As Long", kind: "added" },
  ];
  const demoScmAnswer = (
    message: { id: number; body: string } & Record<string, string | number>,
  ): Record<string, unknown> => {
    const action = String(message.action ?? "status");
    const module = String(message.module ?? "");
    const ref = String(message.ref ?? "HEAD");
    if (!scmDemo) {
      return action === "blame" ||
        action === "log" ||
        action === "diff" ||
        action === "show" ||
        action === "restore"
        ? { error: "the demo page has no git behind it" }
        : demoStatus();
    }

    switch (action) {
      case "log":
        return { detail: "listed", commits: demoCommits.map((commit) => ({ ...commit })) };
      case "diff":
        return { detail: "compared", module, ref, rows: demoDiffRows(module) };
      case "show":
        return {
          detail: "shown",
          module,
          ref,
          text: `' ${module} at ${ref.slice(0, 7)}\n${moduleTexts[module] ?? ""}`,
          rows: demoDiffRows(module),
        };
      case "open": {
        const short = ref.slice(0, 7);
        if (!historyTabs.some((tab) => tab.module === module && tab.short === short)) {
          historyTabs.push({ module, short });
        }
        activeModule = module;
        activeFace = `history:${short}`;
        sendModules();
        return demoStatus();
      }
      case "restore":
        return {
          detail: `restored ${module} from ${ref.slice(0, 7)}`,
          module,
          ref,
          did: "written",
          why: null,
        };
      case "blame":
        return {
          detail: "blamed",
          module,
          head: demoCommits[0]?.short ?? "",
          lines: [
            {
              line: 1,
              hash: "a1b2c3d4e5f6a7b8c9d0e1f2a3b4c5d6e7f8a9b0",
              short: "a1b2c3d",
              author: "Demo Developer",
              when: "2026-09-01T09:00:00+10:00",
              summary: "Add the sales import",
            },
            {
              line: 2,
              hash: "b2c3d4e5f6a7b8c9d0e1f2a3b4c5d6e7f8a9b0c1",
              short: "b2c3d4e",
              author: "Demo Developer",
              when: "2026-09-07T10:00:00+10:00",
              summary: "Recalculate before describing",
            },
          ],
          uncommitted: [3, 4],
        };
      case "commit": {
        const named = message.body
          .split("\n")
          .map((line) => line.trim().toLowerCase())
          .filter((line) => line.length > 0);
        const committed = demoRows.filter(
          (row) => named.length === 0 || named.includes(row.module.toLowerCase()),
        );
        if (committed.length === 0 || !String(message.message ?? "").trim()) {
          return { error: "nothing to commit: tick a row and type a message" };
        }
        demoRows = demoRows.filter((row) => !committed.includes(row));
        const hash = `c${Date.now().toString(16)}`.padEnd(40, "0").slice(0, 40);
        demoCommits.unshift({
          hash,
          short: hash.slice(0, 7),
          author: "Demo Developer",
          email: "demo@example.com",
          when: new Date().toISOString(),
          subject: String(message.message),
          body: "",
          files: committed.map((row) => ({
            module: row.module,
            file: row.file,
            status: row.status === "added" ? "A" : "M",
          })),
        });
        return {
          detail: `committed ${committed.length} module(s)`,
          hash,
          short: hash.slice(0, 7),
          committed: committed.map((row) => row.module),
          skipped: [],
          status: demoStatus(),
        };
      }
      case "import":
        demoOutside = [];
        return { detail: "imported", imported: ["Module2"], skipped: [], status: demoStatus() };
      case "checkout":
        if (dirtyModules.size > 0) {
          return { error: `the project has unsaved changes; save it before checking out ${ref}` };
        }
        demoBranch = ref;
        return demoStatus();
      default:
        return demoStatus();
    }
  };

  // The demo's tree, held rather than sent once, so removing a component can take it out of both
  // lists and republish - which is what the host does, and what makes the removal exercisable
  // here at all. Two projects, and a name that lives in only one of them.
  // Book1's modules carry folders, so the folder view has something to draw headless: a nested
  // path, two spellings of one folder, and two rows at the root.
  const demoProjects: ExplorerProject[] = [
    {
      name: "Book1.xlsm",
      components: [
        { name: "Sheet1", kind: 100 },
        { name: "ThisWorkbook", kind: 100 },
        { name: "Module1", kind: 1, folder: "Sales.Import" },
        { name: "SalesRow", kind: 2, folder: "sales" },
      ],
    },
    {
      name: "Book2.xlsm",
      components: [
        { name: "ThisWorkbook", kind: 100 },
        { name: "Helpers", kind: 1 },
      ],
    },
  ];

  /*
   * ONE PROJECT ON REQUEST, with `?books=1`.
   *
   * The tree behaves differently at one project than at several: closing the last tab folds the
   * projects away, unless there is only one, where folding the only row would hide the whole
   * project behind a click with one possible answer. Two branches, and the demo could only ever
   * reach the first, so the interesting one was verifiable against a real Excel and nowhere else.
   *
   * The demo exists to make the page drivable without a host, and a demo that cannot reach half
   * the states the page has is only half a demo.
   */
  const soleProject = new URLSearchParams(location.search).get("books") === "1";

  /*
   * THE HOST SAYS WHEN NOTHING IS OPEN, and the demo did not.
   *
   * Closing the last pane makes the real session send `clearDocuments`, which is what puts the
   * surface into its empty state and folds the tree back. The demo only ever republished a shorter
   * tab list, so a page driven here could never reach the empty workspace at all: every headless
   * check about what happens when the last tab closes was measuring a state the demo cannot enter,
   * and one of them passed for exactly that reason (2026-08-10).
   */
  const sendEmptyWhenNothingIsLeft = (): void => {
    if (openModules.length === 0) {
      send({ type: "clearDocuments" });
    }
  };

  const demoWatchesStopped = true;
  const demoWatchesContext: string | null = "VBAProject.Module1.Demo";
  let demoWatches = [
    { expression: "counter > 40", value: "True", kind: "Boolean", context: "Module1.Demo" },
    { expression: "label", value: '"hello"', kind: "String", context: "Module1.Demo" },
  ];

  const sendProjects = (): void => {
    const shown = soleProject ? demoProjects.slice(0, 1) : demoProjects;
    send({ type: "setProjects", projects: shown.map((one) => ({ ...one })) });
  };

  return {
    post(message) {
      console.log("[xlide demo] page -> host", message);
      if (message.type === "ready") {
        send({
          type: "openDocument",
          moduleName: "Module1",
          project: DEMO_PROJECT,
          text: DEMO_MODULE,
        });
        send({
          type: "openDocument",
          moduleName: "Module2",
          project: DEMO_PROJECT,
          text: DEMO_MODULE_2,
        });
        sendModules();
        const demoParams = new URLSearchParams(globalThis.location?.search ?? "");
        const welcomeParam = demoParams.get("welcome");
        const showLanguageWelcome = welcomeParam === "1" || welcomeParam === "all";
        const showCodeStyleWelcome = welcomeParam === "codestyle" || welcomeParam === "all";
        send({
          type: "setSettings",
          blockLayout: "comfy",
          continueCommentOnNewline: true,
          mirrorCommentSpacing: true,
          insertOptionExplicit: true,
          treeFollowsEditor: true,
          formatIndentSize: 4,
          language: demoParams.get("uiLang") ?? "",
          languageWelcomeDismissed: !showLanguageWelcome,
          codeStyleWelcomeDismissed: !showCodeStyleWelcome,
          detectedLanguage: demoParams.get("lang") ?? "en-US",
          suppressLanguageWelcome: !showLanguageWelcome && !showCodeStyleWelcome,
          editorFontFamily: "",
          installedMonospaceFonts: ["Cascadia Mono", "Consolas", "Courier New"],
        });
        send({
          type: "setLocals",
          stopped: true,
          context: "VBAProject.Module1.Demo",
          rows: [
            { expression: "counter", value: "42", kind: "Long" },
            { expression: "label", value: '"hello"', kind: "String" },
            { expression: "cells", value: "", kind: "Object/Range" },
          ],
        });
        send({
          type: "setWatches",
          stopped: demoWatchesStopped,
          context: demoWatchesContext,
          rows: demoWatches,
        });
        sendProjects();
        send({
          type: "setDiagnostics",
          moduleName: "Module1",
          project: DEMO_PROJECT,
          markers: [
            {
              startLine: 11,
              startColumn: 9,
              endLine: 11,
              endColumn: 17,
              severity: "warning",
              message: "Variable 'rowIndex' shadows an outer declaration.",
              code: "XL0101",
            },
          ],
        });
        // The same finding as the Problems pane lists it: the host publishes both, so the demo
        // does too, and the tab's count has something to count.
        send({
          type: "setFindings",
          findings: [
            {
              module: "Module1",
              project: "Book1.xlsm",
              line: 11,
              column: 9,
              severity: "warning",
              message: "Variable 'rowIndex' shadows an outer declaration.",
              code: "XL0101",
            },
          ],
        });
        sendActiveBreakpoints();
        send({ type: "setCurrentLine", line: 17 });
        send({ type: "revealLine", line: 17 });
        send({ type: "setDebugState", mode: "break" });
        send({
          type: "setProperties",
          component: "Module1",
          kind: "Module",
          properties: [{ name: "(Name)", value: "Module1", writable: true, boolean: false }],
        });
      }
      if (message.type === "activateModule") {
        if (message.face === "design") {
          const proj = message.project ?? DEMO_PROJECT;
          if (
            !designerTabs.some(
              (tab) =>
                tab.module.toLowerCase() === message.moduleName.toLowerCase() &&
                tab.project.toLowerCase() === proj.toLowerCase(),
            )
          ) {
            designerTabs.push({ module: message.moduleName, project: proj });
          }
          activeModule = message.moduleName;
          activeProjectName = proj;
          activeFace = "design";
          sendModules();
          sendActiveBreakpoints();
          send({
            type: "setProperties",
            component: message.moduleName,
            kind: "UserForm",
            properties: [
              { name: "(Name)", value: message.moduleName, writable: true, boolean: false },
              { name: "Caption", value: message.moduleName, writable: true, boolean: false },
            ],
          });
          return;
        }

        // Activating a CLOSED module opens it, the way the host does - it re-enters the open
        // list and its text is (re)sent - so a drag of a closed module's tree row lands a tab
        // that has content. A module the demo does not know is ignored rather than opened blank.
        if (!openModules.includes(message.moduleName) && moduleTexts[message.moduleName]) {
          openModules.push(message.moduleName);
          send({
            type: "openDocument",
            moduleName: message.moduleName,
            project: DEMO_PROJECT,
            text: moduleTexts[message.moduleName]!,
          });
        }

        // A past-version tab activates by its face; the code pane by its name alone.
        const wantedHistory =
          message.face && message.face.startsWith("history:")
            ? historyTabs.find(
                (tab) =>
                  tab.module === message.moduleName && `history:${tab.short}` === message.face,
              )
            : undefined;
        if (wantedHistory) {
          activeModule = message.moduleName;
          activeProjectName = DEMO_PROJECT;
          activeFace = message.face ?? null;
        } else if (openModules.includes(message.moduleName)) {
          activeModule = message.moduleName;
          activeProjectName = DEMO_PROJECT;
          activeFace = null;
        }
        sendModules();
        sendActiveBreakpoints();
      }
      if (message.type === "closeModule" && message.face === "design") {
        const proj = (message.project ?? DEMO_PROJECT).toLowerCase();
        const at = designerTabs.findIndex(
          (tab) =>
            tab.module.toLowerCase() === message.name.toLowerCase() &&
            tab.project.toLowerCase() === proj,
        );
        if (at >= 0) {
          designerTabs.splice(at, 1);
        }
        if (activeFace === "design" && activeModule?.toLowerCase() === message.name.toLowerCase()) {
          activeFace = null;
          activeModule = openModules[0] ?? null;
          activeProjectName = DEMO_PROJECT;
        }
        sendModules();
        sendEmptyWhenNothingIsLeft();
      } else if (
        message.type === "closeModule" &&
        message.face &&
        message.face.startsWith("history:")
      ) {
        const at = historyTabs.findIndex(
          (tab) => tab.module === message.name && `history:${tab.short}` === message.face,
        );
        if (at >= 0) {
          historyTabs.splice(at, 1);
        }
        if (activeFace === message.face) {
          activeFace = null;
          activeModule = openModules[0] ?? null;
        }
        sendModules();
        sendActiveBreakpoints();
      } else if (message.type === "closeModule") {
        if (!message.action && dirtyModules.has(message.name)) {
          // The host holds a dirty close and asks; the page's modal answers.
          send({ type: "confirmClose", name: message.name, project: message.project ?? null });
        } else {
          if (message.action === "save") {
            // Saving the project cleans every module in it, the way the editor saves.
            dirtyModules.clear();
          } else {
            dirtyModules.delete(message.name);
          }

          const at = openModules.indexOf(message.name);
          if (at >= 0) {
            openModules.splice(at, 1);
          }

          sendModules();
          if (openModules.length > 0) {
            sendActiveBreakpoints();
          }
          sendEmptyWhenNothingIsLeft();
        }
      }
      if (message.type === "removeComponent") {
        // What the host does, in the order it does it: the component leaves the project, its tab
        // leaves the strip, and both lists are republished. A document module is refused here too,
        // so the demo cannot be used to prove a removal the real host would never perform.
        const owner = message.project
          ? demoProjects.find((one) => one.name === message.project)
          : demoProjects.find((one) => one.components.some((part) => part.name === message.name));
        const doomed = owner?.components.find((part) => part.name === message.name);

        if (owner && doomed && doomed.kind !== 100) {
          owner.components = owner.components.filter((part) => part !== doomed);

          const at = openModules.indexOf(message.name);
          if (at >= 0) {
            openModules.splice(at, 1);
          }
          dirtyModules.delete(message.name);

          sendModules();
          sendProjects();

          // And the panel lets it go. The host publishes the properties of whatever is left on
          // every components change; here that is one message, sent for the same reason - a panel
          // still naming a removed component is the defect this mirrors.
          if (propertiesComponent === message.name) {
            propertiesComponent = null;
            send({ type: "setProperties", component: "", kind: "", properties: [] });
          }
        }
      }
      if (message.type === "selectComponent") {
        propertiesComponent = message.name;

        // A worksheet-shaped answer, so the boolean dropdowns and the header are reachable.
        send({
          type: "setProperties",
          component: message.name,
          kind: "Worksheet",
          properties: [
            { name: "(Name)", value: message.name, writable: true, boolean: false },
            { name: "Name", value: "Sheet1", writable: true, boolean: false },
            { name: "StandardWidth", value: "8.43", writable: true, boolean: false },
            { name: "EnableCalculation", value: "True", writable: true, boolean: true },
            { name: "Visible", value: "-1", writable: true, boolean: false },
            { name: "Parent", value: "[object]", writable: false, boolean: false },
          ],
        });
      }
      if (message.type === "editProperty") {
        send({ type: "notice", text: `${message.name} set to '${message.value}'` });
      }
      if (message.type === "navigate") {
        if (!openModules.includes(message.module) && moduleTexts[message.module]) {
          openModules.push(message.module);
          send({
            type: "openDocument",
            moduleName: message.module,
            project: DEMO_PROJECT,
            text: moduleTexts[message.module]!,
          });
        }
        if (openModules.includes(message.module)) {
          activeModule = message.module;
          activeProjectName = DEMO_PROJECT;
          activeFace = null;
          sendModules();
          sendActiveBreakpoints();
        }
      }
      if (message.type === "command" && message.name === "clearAllBreakpoints") {
        demoBreakpoints.clear();
        sendActiveBreakpoints(true);
      }
      if (message.type === "breakpointToggleRequested") {
        const mod = activeModule ?? "Module1";
        let set = demoBreakpoints.get(mod);
        if (!set) {
          set = new Set();
          demoBreakpoints.set(mod, set);
        }
        if (set.has(message.line)) {
          set.delete(message.line);
          sendActiveBreakpoints();
        } else {
          const src = mod === "Module2" ? DEMO_MODULE_2 : DEMO_MODULE;
          if (linesCanCarryBreakpoint(src.split("\n"), message.line)) {
            set.add(message.line);
            sendActiveBreakpoints();
          }
        }
      }
      if (message.type === "menu") {
        send({ type: "setMenu", path: message.path, items: demoMenuItems(message.path) });
      }
      if (message.type === "menuExecute") {
        send({ type: "notice", text: `menu [${message.path.join(", ")}] executed` });
      }
      if (message.type === "hover") {
        send({
          type: "hoverResult",
          id: message.id,
          hover: {
            signature: "ThisWorkbook As Workbook",
            details: ["Excel host global"],
            start: message.offset,
            end: message.offset,
          },
        });
      }
      if (message.type === "analysisRules") {
        const isJa = currentSettings().language === "ja";
        const demoTitle = isJa
          ? "外側の宣言をシャドウしている変数"
          : "Variable shadows outer declaration";
        send({
          type: "analysisRulesResult",
          id: message.id,
          rules: [
            {
              code: "XL0101",
              title: isPseudolocaleEnabled() ? `⟪${demoTitle}⟫` : demoTitle,
              category: "semantic",
              defaultSeverity: "warning",
              allowed: ["off"],
            },
          ],
          overrides: {},
        });
      }
      // One fix over the demo's one squiggle, so the lightbulb and its menu are exercisable in a
      // plain browser. The span is the marker's, which is how the real host answers: the fix
      // belongs to the finding, not to wherever the caret happened to be.
      if (message.type === "codeAction") {
        const shadowed = DEMO_MODULE.indexOf("rowIndex");
        const answers = message.start <= shadowed + "rowIndex".length && shadowed <= message.end;

        send({
          type: "codeActionResult",
          id: message.id,
          actions: answers
            ? [
                {
                  title: "Rename to 'outerRowIndex'",
                  isPreferred: true,
                  code: "XL0101",
                  start: shadowed,
                  end: shadowed + "rowIndex".length,
                  edits: [
                    { start: shadowed, end: shadowed + "rowIndex".length, text: "outerRowIndex" },
                  ],
                },
              ]
            : [],
        });
      }
      // The lightbulb's verdicts. The demo has no engine to ask, so it vouches for nothing: the
      // bulb here shows the one fix over the demo's squiggle and no refactoring, which is what an
      // unanswered question looks like on the real surface too.
      if (message.type === "refactorings") {
        send({
          type: "refactoringsResult",
          id: message.id,
          verdicts: message.candidates.map((one) => ({
            kind: one.kind,
            applies: false,
            refused: "The demo page has no engine to ask.",
          })),
        });
      }
      // The demo's own answers for both, so the peek windows and the context-menu entries are
      // exercisable in a plain browser: every mention of the word under the caret, in both
      // modules, which is what makes it a cross-module answer rather than a local one.
      if (message.type === "definition" || message.type === "references") {
        // The offset is into whichever module is host-active, so the word has to be read out of
        // THAT module's text. Reading it out of Module1's regardless answered about a word that
        // was not under the caret whenever Module2 was showing - and, because Module1 is searched
        // first, made an answer in another module impossible to produce here. That is the one case
        // the surface has now got wrong twice.
        const targetModule =
          message.type === "references" && message.module ? message.module : activeModule;
        const asked = targetModule === "Module2" ? DEMO_MODULE_2 : DEMO_MODULE;
        const at = asked.slice(0, message.offset).search(/[A-Za-z0-9_]*$/);
        const word = /^[A-Za-z0-9_]+/.exec(asked.slice(at))?.[0] ?? "";
        const locations: HostLocation[] = [];

        if (word.length > 1) {
          for (const [module, text] of [
            ["Module1", DEMO_MODULE],
            ["Module2", DEMO_MODULE_2],
          ] as const) {
            text.split("\n").forEach((line, index) => {
              const column = line.indexOf(word);
              if (column >= 0) {
                locations.push({
                  module,
                  project: DEMO_PROJECT,
                  line: index + 1,
                  column: column + 1,
                  length: word.length,
                  // The host sends the line with every location; the demo must too, or the
                  // references list looks empty here and correct everywhere else.
                  preview: line.trim(),
                });
              }
            });
          }
        }

        send({
          type: "navigationResult",
          id: message.id,
          // A definition is one place; references honour includeDeclaration.
          locations:
            message.type === "definition"
              ? locations.slice(0, 1)
              : message.includeDeclaration
                ? locations
                : locations.slice(1),
        });
      }
      // The demo's own colouring, so the legend, the delta encoding and the theme rules are
      // exercisable in a plain browser: the host globals the module names, plus its one type.
      // A lens's count, the demo's way: every mention of the word in both modules, less the one
      // that is its declaration. Enough for the lenses to be seen and pressed in a plain browser.
      if (message.type === "referenceCount") {
        const asked = message.module === "Module2" ? DEMO_MODULE_2 : DEMO_MODULE;
        const word = /^[A-Za-z0-9_]+/.exec(asked.slice(message.offset))?.[0] ?? "";
        let mentions = 0;
        if (word.length > 1) {
          for (const text of [DEMO_MODULE, DEMO_MODULE_2]) {
            mentions += text.split(word).length - 1;
          }
        }
        send({ type: "referenceCountResult", id: message.id, count: Math.max(0, mentions - 1) });
      }
      if (message.type === "referenceMap") {
        send({
          type: "referenceMapResult",
          id: message.id,
          map: {
            project: message.project ?? DEMO_PROJECT,
            modules: [
              { name: "Module1", kind: "standard" },
              { name: "Module2", kind: "standard" },
            ],
            procedures: [
              {
                module: "Module1",
                name: "Recalculate",
                kind: "Sub",
                visibility: "Public",
                line: 10,
                isEventHandler: false,
              },
              {
                module: "Module1",
                name: "Describe",
                kind: "Function",
                visibility: "Public",
                line: 44,
                isEventHandler: false,
              },
              {
                module: "Module2",
                name: "Report",
                kind: "Sub",
                visibility: "Public",
                line: 5,
                isEventHandler: false,
              },
            ],
            edges: [
              {
                fromModule: "Module2",
                fromProcedure: "Report",
                toModule: "Module1",
                toProcedure: "Describe",
                line: 9,
                crossModule: true,
              },
            ],
          },
        });
      }
      if (message.type === "semanticTokens") {
        const text = message.module === "Module2" ? DEMO_MODULE_2 : DEMO_MODULE;
        const tokens: HostSemanticToken[] = [];
        for (const [name, type, modifiers] of [
          ["Application", "variable", ["defaultLibrary"]],
          ["TypeName", "variable", ["defaultLibrary"]],
          ["Object", "class", []],
        ] as [string, string, string[]][]) {
          for (let at = text.indexOf(name); at >= 0; at = text.indexOf(name, at + 1)) {
            tokens.push({ start: at, end: at + name.length, type, modifiers });
          }
        }

        send({
          type: "semanticTokensResult",
          id: message.id,
          tokens: tokens.sort((left, right) => left.start - right.start),
        });
      }
      if (message.type === "signatureHelp") {
        send({
          type: "signatureHelpResult",
          id: message.id,
          signature: {
            label: "MsgBox(Prompt, [Buttons], [Title]) As VbMsgBoxResult",
            parameters: [{ label: "Prompt" }, { label: "[Buttons]" }, { label: "[Title]" }],
            activeParameter: 0,
          },
        });
      }
      // The demo persists nothing, so the echo IS the write: what the dialog asks for comes
      // straight back, which exercises the same applied-on-echo path the host uses.
      if (
        message.type === "search" ||
        message.type === "replaceAll" ||
        message.type === "replaceMatch"
      ) {
        if (message.type === "replaceMatch") {
          send({
            type: "searchResult",
            id: message.id,
            matches: [],
            truncated: false,
            replaced: 1,
            singleModule: message.targetModule,
            singleProject: message.targetProject ?? "Book1.xlsm",
          });
        } else if (
          message.type === "replaceAll" &&
          message.targets?.length === 1 &&
          message.targets[0]!.line <= 0
        ) {
          send({
            type: "searchResult",
            id: message.id,
            matches: [],
            truncated: false,
            replaced: 1,
            singleModule: message.targets[0]!.module,
            singleProject: message.targets[0]!.project ?? "Book1.xlsm",
          });
        } else {
          send({
            type: "searchResult",
            id: message.id,
            matches:
              message.type === "replaceAll"
                ? []
                : [
                    {
                      project: "Book1.xlsm",
                      module: "Module1",
                      line: 4,
                      column: 8,
                      length: message.query.length,
                      preview: "    Const Banner As String = (demo match)",
                    },
                    {
                      project: "Book1.xlsm",
                      module: "Module2",
                      line: 12,
                      column: 5,
                      length: message.query.length,
                      preview: "    total = total + 1 (demo match)",
                    },
                  ],
            truncated: false,
            replaced:
              message.type === "replaceAll"
                ? message.targets
                  ? message.targets.length
                  : Math.max(0, 2 - (message.excludeTargets?.length ?? 0))
                : 0,
          });
        }
      }
      // No git behind a plain browser, and the pane says so in its own empty state rather than
      // waiting out its budget: the demo answers noGit, or its fake repository under `?scm=1`.
      if (message.type === "scm") {
        send({ type: "scmResult", id: message.id, json: JSON.stringify(demoScmAnswer(message)) });
      }
      if (message.type === "powerQuery") {
        const pqEnabled =
          typeof window !== "undefined" &&
          new URLSearchParams(window.location.search).get("pq") === "1";
        send({
          type: "powerQueryResult",
          id: message.id,
          json: JSON.stringify(
            pqEnabled
              ? {
                  ok: true,
                  supported: true,
                  host: "excel",
                  stamp: 1,
                  workbooks: [
                    {
                      projectId: DEMO_PROJECT,
                      display: DEMO_PROJECT,
                      supported: true,
                      fastCombine: false,
                      groups: [],
                      queries: [],
                    },
                  ],
                }
              : { ok: true, supported: false, host: "demo", stamp: 0, workbooks: [] },
          ),
        });
      }
      if (message.type === "updateSettings") {
        // As the host does it: a field that was not sent stays as it is.
        const { type: _sent, ...changed } = message;
        send({ ...currentSettings(), ...changed, type: "setSettings" });
      }
      if (message.type === "resetAllSettings") {
        send({
          ...DEFAULT_SETTINGS,
          languageWelcomeDismissed: currentSettings().languageWelcomeDismissed,
          codeStyleWelcomeDismissed: currentSettings().codeStyleWelcomeDismissed,
          type: "setSettings",
        });
      }
      if (message.type === "openExternal") {
        console.info("[xlide demo] openExternal:", message.url);
      }
      if (message.type === "setLocalValue") {
        send({ type: "setLocalValueResult", id: message.id, ok: true });
      }
      // The demo has no engine; answering the recase requests empty keeps a keystroke an
      // ordinary keystroke. Smart Enter, Smart Tab, and loop sync are page-local and need no
      // answers at all, which also makes the demo the place they can be exercised without a host.
      if (message.type === "requestFormMarkup") {
        const proj = message.project ?? DEMO_PROJECT;
        send({
          type: "formMarkup",
          moduleName: message.module,
          project: proj,
          markup:
            `<Form ${message.module} 240x180 "${message.module}">\n` +
            `    <CommandButton cmdFind 156,12 72x24 "Find Next">\n`,
          reason: null,
          form: {
            caption: message.module,
            width: 240,
            height: 180,
            insideWidth: 234,
            insideHeight: 156,
          },
          controls: [
            {
              type: "CommandButton",
              name: "cmdFind",
              caption: "Find Next",
              left: 156,
              top: 12,
              width: 72,
              height: 24,
            },
          ],
        });
      }
      if (message.type === "requestFormMarkupVocabulary") {
        send({ type: "formMarkupVocabulary", kinds: [] });
      }
      if (message.type === "hostAction" && message.command === "deleteWatchRow") {
        const targetExpr = message.arguments[1] ?? "";
        const targetCtx = message.arguments[2] ?? "";
        demoWatches = demoWatches.filter(
          (w) => !(w.expression === targetExpr && (!targetCtx || w.context === targetCtx)),
        );
        send({
          type: "setWatches",
          stopped: demoWatchesStopped,
          context: demoWatchesContext,
          rows: demoWatches,
        });
      }
      if (message.type === "canonicalCase") {
        send({ type: "canonicalCaseResult", id: message.id, edits: [] });
      }
      if (message.type === "outline") {
        send({
          type: "outlineResult",
          id: message.id,
          procedures:
            message.module === "Module1"
              ? [
                  { name: "Recalculate", kind: "Sub", line: 10 },
                  { name: "Describe", kind: "Function", line: 44 },
                ]
              : [],
        });
      }
      if (message.type === "codeObjects") {
        send({
          type: "codeObjectsResult",
          id: message.id,
          objects:
            message.module === "Module1"
              ? [
                  {
                    name: "app",
                    events: [
                      { name: "NewWorkbook", params: "ByVal Wb As Workbook" },
                      { name: "SheetChange", params: "ByVal Sh As Object, ByVal Target As Range" },
                      { name: "WorkbookOpen", params: "ByVal Wb As Workbook" },
                    ],
                  },
                ]
              : [],
        });
      }
      if (message.type === "completion") {
        send({
          type: "completionResult",
          id: message.id,
          items: [
            { label: "Worksheets", kind: "property", detail: "Workbook.Worksheets As Sheets" },
            { label: "Range", kind: "property", detail: "Worksheet.Range As Range" },
            { label: "Application", kind: "global", detail: "Excel.Application" },
            { label: "MsgBox", kind: "runtime", detail: "MsgBox(Prompt, [Buttons], ...)" },
            {
              label: "If",
              kind: "keyword",
              detail: "If ... Then",
              insertText: "If ${1:condition} Then\n\t$0\nEnd If",
            },
          ],
        });
      }
    },
    subscribe(handler) {
      deliver = handler;
    },
  };
}

/** A menu tree shaped like the host's, so every rendering case is reachable in a browser. */
function demoMenuItems(path: number[]): MenuItem[] {
  const item = (index: number, caption: string, extra: Partial<MenuItem> = {}): MenuItem => ({
    index,
    caption,
    enabled: true,
    separator: false,
    popup: false,
    checked: false,
    ...extra,
  });

  if (path.length === 0) {
    return [
      "&File",
      "&Edit",
      "&View",
      "&Insert",
      "F&ormat",
      "&Debug",
      "&Run",
      "&Tools",
      "&Window",
      "&Help",
    ].map((caption, i) => item(i + 1, caption, { popup: true }));
  }

  if (path.length === 1) {
    return [
      item(1, "&Save Book1", { shortcut: "Ctrl+S" }),
      item(2, "&Import File...", { separator: true }),
      item(3, "&Export File...", { enabled: false }),
      item(4, "Print && Export", { popup: true, separator: true }),
      item(5, "&Toolbar", { checked: true }),
      item(6, "&Close and Return", { separator: true, shortcut: "Alt+Q" }),
    ];
  }

  return [item(1, "Deep &One"), item(2, "Deep &Two", { popup: path.length < 3 })];
}
